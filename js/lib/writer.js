'use strict';
// Repairs of ews-javascript-api, for ewsgraph's own services only: a program that also uses the
// original ExchangeService in the same process sees no change in it.
const { EwsServiceXmlWriter } = require('ews-javascript-api/js/Core/EwsServiceXmlWriter');
const { HangingServiceRequestBase } = require('ews-javascript-api/js/Core/Requests/HangingServiceRequestBase');
const { ItemAttachment } = require('ews-javascript-api/js/ComplexProperties/ItemAttachment');
const { ExtendedPropertyDefinition } = require('ews-javascript-api/js/PropertyDefinitions/ExtendedPropertyDefinition');
const { DefaultExtendedPropertySet } = require('ews-javascript-api/js/Enumerations/DefaultExtendedPropertySet');
const { MapiPropertyType } = require('ews-javascript-api/js/Enumerations/MapiPropertyType');
const { FolderPermission } = require('ews-javascript-api/js/ComplexProperties/FolderPermission');
const { FolderPermissionCollection } = require('ews-javascript-api/js/ComplexProperties/FolderPermissionCollection');
const { SearchFolderParameters } = require('ews-javascript-api/js/ComplexProperties/SearchFolderParameters');
const { SearchFolder } = require('ews-javascript-api/js/Core/ServiceObjects/Folders/SearchFolder');
const { FolderIdCollection } = require('ews-javascript-api/js/ComplexProperties/FolderIdCollection');
const { SearchFolderTraversal } = require('ews-javascript-api/js/Enumerations/SearchFolderTraversal');
const { XmlNamespace } = require('ews-javascript-api/js/Enumerations/XmlNamespace');
const { TimeZoneInfo } = require('ews-javascript-api/js/TimeZoneInfo');
const { DateTime } = require('ews-javascript-api/js/DateTime');
const { EwsUtilities } = require('ews-javascript-api/js/Core/EwsUtilities');
const { TimeZoneDefinition } = require('ews-javascript-api/js/ComplexProperties/TimeZones/TimeZoneDefinition');
const { RelativeDayOfMonthTransition } = require('ews-javascript-api/js/ComplexProperties/TimeZones/RelativeDayOfMonthTransition');
const { ItemCollection } = require('ews-javascript-api/js/ComplexProperties/ItemCollection');
const { VotingInformation } = require('ews-javascript-api/js/ComplexProperties/VotingInformation');
const { Contact } = require('ews-javascript-api/js/Core/ServiceObjects/Items/Contact');
const { escape, meant } = require('./xml');

const OURS = Symbol.for('ewsgraph.service');

function repair() {
  const writer = EwsServiceXmlWriter.prototype;
  if (writer[OURS]) return;
  Object.defineProperty(writer, OURS, { value: true });
  const isOurs = (self) => Boolean(self.Service && self.Service[OURS]);

  // The library writes text without escaping it: "Smith & Co" made a broken request.
  const { WriteValue, WriteAttributeString } = writer;
  writer.WriteValue = function writeValue(value, name) {
    return WriteValue.call(this, isOurs(this) && typeof value === 'string' ? escape(meant(value)) : value, name);
  };
  if (WriteAttributeString) {
    writer.WriteAttributeString = function writeAttributeString(...args) {
      if (isOurs(this) && typeof args[args.length - 1] === 'string') args.push(escape(meant(args.pop())));
      return WriteAttributeString.apply(this, args);
    };
  }

  // Extended properties failed on Node.js 23 and newer, which no longer has the util.isNullOrUndefined
  // that the library calls here.
  const extended = ExtendedPropertyDefinition.prototype;
  const { WriteAttributesToXml } = extended;
  extended.WriteAttributesToXml = function writeAttributesToXml(out) {
    if (!isOurs(out)) {
      WriteAttributesToXml.call(this, out);
      return;
    }
    const set = this.propertySet;
    const attributes = {
      DistinguishedPropertySetId: set === null || set === undefined ? null : DefaultExtendedPropertySet[set],
      PropertySetId: this.propertySetId && this.propertySetId.ToString(),
      PropertyTag: this.tag, PropertyName: this.name, PropertyId: this.id, PropertyType: MapiPropertyType[this.mapiType],
    };
    for (const [name, value] of Object.entries(attributes)) if (value) out.WriteAttributeValue(name, value);
  };

  // An attached item could not be loaded: before the request the library looked into the item it was
  // about to ask for.
  const attachment = ItemAttachment.prototype;
  const { Validate } = attachment;
  attachment.Validate = function validate(index) {
    return isOurs(this) && !this.Item ? undefined : Validate.call(this, index);
  };

  // A folder with one permission was read as a folder with none, and a level as the text "7", not 7.
  const permissions = FolderPermissionCollection.prototype;
  const { CreateFromXmlJsObjectCollection } = permissions;
  permissions.CreateFromXmlJsObjectCollection = function createFromXml(found, service) {
    const list = service && service[OURS] && found[this.InnerCollectionXmlElementName];
    if (!list) return CreateFromXmlJsObjectCollection.call(this, found, service);
    const name = this.CollectionItemXmlElementName;
    return CreateFromXmlJsObjectCollection.call(this, { ...found, [this.InnerCollectionXmlElementName]: { ...list, [name]: [].concat(list[name] || []) } }, service);
  };
  const permission = FolderPermission.prototype;
  const { LoadFromXmlJsObject } = permission;
  permission.LoadFromXmlJsObject = function loadFromXml(found, service) {
    LoadFromXmlJsObject.call(this, found, service);
    if (service && service[OURS]) this.permissionLevel = Number(this.permissionLevel);
  };

  searchFolders(isOurs);

  // The time zones of the server could not be read on a machine west of Greenwich, and their clocks
  // changed at midnight everywhere.
  const zone = TimeZoneDefinition.prototype;
  const { ToTimeZoneInfo } = zone;
  zone.ToTimeZoneInfo = function toTimeZoneInfo(service, ...rest) {
    if (service && service[OURS]) this[OURS] = true;
    return ToTimeZoneInfo.call(this, service, ...rest);
  };
  const yearly = RelativeDayOfMonthTransition.prototype;
  const { CreateTransitionTime } = yearly;
  yearly.CreateTransitionTime = function createTransitionTime() {
    if (!this.timeZoneDefinition[OURS]) return CreateTransitionTime.call(this);
    const { Hours, Minutes, Seconds } = this.TimeOffset;
    return TimeZoneInfo.TransitionTime.CreateFloatingDateRule(new DateTime(1, 1, 1, Hours, Minutes, Seconds), this.Month,
      Number(this.WeekIndex) === -1 ? 5 : this.WeekIndex, EwsUtilities.EwsToSystemDayOfWeek(this.DayOfTheWeek));
  };

  // The options of a vote were read one level too high, and came out without names.
  const vote = VotingInformation.prototype;
  const { LoadFromXmlJsObject: loadVote } = vote;
  vote.LoadFromXmlJsObject = function loadFromXml(found, service) {
    const options = service && service[OURS] && found.UserOptions;
    return loadVote.call(this, options ? { ...found, UserOptions: [].concat(options.VotingOptionData || []) } : found, service);
  };

  // Meetings beside an appointment were taken for one item of no kind.
  const beside = ItemCollection.prototype;
  const { LoadFromXmlJsObject: loadItems } = beside;
  beside.LoadFromXmlJsObject = function loadFromXml(found, service) {
    if (!(service && service[OURS]) || Array.isArray(found)) return loadItems.call(this, found, service);
    const list = Object.entries(found).filter(([name]) => !name.startsWith('__'));
    return loadItems.call(this, list.flatMap(([name, rows]) => [].concat(rows).map((row) => ({ __type: name, ...row }))), service);
  };

  // A new picture takes the place of the old one: Graph can replace it, not remove it.
  const contact = Contact.prototype;
  const { SetContactPicture } = contact;
  contact.SetContactPicture = function setContactPicture(content, name) {
    if (isOurs(this)) {
      const { Attachments: list } = this;
      const old = list.items.filter((entry) => entry.IsContactPhoto);
      SetContactPicture.call(this, content, name);
      list.removedItems = list.removedItems.filter((entry) => !old.includes(entry));
      return;
    }
    SetContactPicture.call(this, content, name);
  };

  // Closing one streaming connection did not say which: with two on a service, both ended.
  const hanging = HangingServiceRequestBase.prototype;
  const { ValidateAndEmitRequest, Disconnect } = hanging;
  hanging.ValidateAndEmitRequest = function validateAndEmitRequest(request, progress) {
    if (isOurs(this)) Object.defineProperty(request, OURS, { value: this, enumerable: false });
    return ValidateAndEmitRequest.call(this, request, progress);
  };
  hanging.Disconnect = function disconnect(reason, error) {
    if (!isOurs(this) || !this.IsConnected) return Disconnect.call(this, reason, error);
    this.Service.XHRApi.closing = this;
    try {
      return Disconnect.call(this, reason, error);
    } finally {
      this.Service.XHRApi.closing = null;
    }
  };
}

/** The library declares search folders but every method of their parameters only throws. Here they work. */
// What a search folder looks for: every method of it was "not implemented". One that belongs to our
// service becomes an OwnParameters, by which the library's class itself stays as it was.
const T = XmlNamespace.Types;
const parameters = new WeakMap();
const of = (self) => {
  if (!parameters.has(self)) {
    const folders = new FolderIdCollection();
    folders.OnChange.push(() => self.touched());
    parameters.set(self, { folders, traversal: SearchFolderTraversal.Shallow, filter: null, read: false });
  }
  return parameters.get(self);
};

class OwnParameters extends SearchFolderParameters {
  touched() { of(this).read = false; this.Changed(); }

  get RootFolderIds() { return of(this).folders; }

  get Traversal() { return of(this).traversal; }

  set Traversal(value) { of(this).traversal = value; this.touched(); }

  get SearchFilter() { return of(this).filter; }

  set SearchFilter(value) { of(this).filter = value; this.touched(); }

  Validate() {
    if (of(this).read) return; // as Graph gave it, and not to be written
    if (!this.RootFolderIds.Count) throw new Error('SearchParameters must contain at least one folder id.');
    if (!this.SearchFilter) throw new Error('SearchParameters must contain a SearchFilter.');
    this.SearchFilter.InternalValidate();
  }

  WriteAttributesToXml(writer) { writer.WriteAttributeValue('Traversal', SearchFolderTraversal[this.Traversal]); }

  WriteElementsToXml(writer) {
    if (this.SearchFilter) {
      writer.WriteStartElement(T, 'Restriction');
      this.SearchFilter.WriteToXml(writer);
      writer.WriteEndElement();
    }
    this.RootFolderIds.WriteToXml(writer, 'BaseFolderIds');
  }

  LoadFromXmlJsObject(found, service) {
    const mine = of(this);
    mine.traversal = SearchFolderTraversal[found.Traversal] || SearchFolderTraversal.Shallow;
    if (found.BaseFolderIds) mine.folders.CreateFromXmlJsObjectCollection([].concat(found.BaseFolderIds.FolderId || []), service);
    mine.read = true;
  }
}

function searchFolders(isOurs) {
  const { get } = Object.getOwnPropertyDescriptor(SearchFolder.prototype, 'SearchParameters');
  Object.defineProperty(SearchFolder.prototype, 'SearchParameters', {
    configurable: true,
    get() {
      const found = get.call(this);
      return found && isOurs(this) && !(found instanceof OwnParameters) ? Object.setPrototypeOf(found, OwnParameters.prototype) : found;
    },
  });
  const { LoadFromXmlJsObject } = SearchFolderParameters.prototype;
  SearchFolderParameters.prototype.LoadFromXmlJsObject = function loadFromXml(found, service) {
    if (!(service && service[OURS])) return LoadFromXmlJsObject.call(this, found, service);
    return Object.setPrototypeOf(this, OwnParameters.prototype).LoadFromXmlJsObject(found, service);
  };
}

module.exports = { repair, OURS };
