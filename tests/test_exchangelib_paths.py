"""exchangelib's import paths and exception names in ewsgraph. Offline.

The corpus check (tools/corpus) found scripts that stop at an import ewsgraph lacked:
``from exchangelib.queryset import Q``, ``from exchangelib.credentials import ...``,
``from exchangelib.errors import ErrorNonExistentMailbox``. The tests that compare with exchangelib
itself need it installed (.venv through the `live` extra) and are skipped without it.
"""

import importlib
import types

import pytest

from ewsgraph import errors
from ewsgraph.fields import EWSTimeZone

PATHS = {
    "ewsgraph.configuration": ["Version"],
    "ewsgraph.credentials": [
        "OAuth2Credentials",
        "OAuth2AuthorizationCodeCredentials",
        "BaseCredentials",
        "Credentials",
        "Identity",
        "ACCESS_TYPES",
        "DELEGATE",
    ],
    "ewsgraph.queryset": ["Q", "QuerySet", "DoesNotExist"],
    "ewsgraph.restriction": ["Q"],
    "ewsgraph.ewsdatetime": [
        "EWSDateTime",
        "EWSDate",
        "EWSTimeZone",
        "UTC",
        "UTC_NOW",
        "NaiveDateTimeNotAllowed",
    ],
    "ewsgraph.winzone": ["MS_TIMEZONE_TO_IANA_MAP", "IANA_TO_MS_TIMEZONE_MAP"],
    "ewsgraph.extended_properties": ["ExtendedProperty"],
    "ewsgraph.util": ["PrettyXmlHandler"],
    "ewsgraph.properties": ["Mailbox", "Body", "HTMLBody", "Attendee", "ItemId", "UID", "Room"],
    "ewsgraph.items": ["Item", "Persona", "DistributionList", "ID_ONLY", "SHALLOW", "ITEM_CLASSES"],
    "ewsgraph.items.calendar_item": ["CalendarItem", "OCCURRENCE", "EXCEPTION", "SINGLE", "RECURRING_MASTER"],
    "ewsgraph.items.message": ["Message", "ReplyToItem"],
    "ewsgraph.folders": ["Messages", "Inbox", "DeletedItems", "SyncIssues", "AllItems", "DEEP"],
    "ewsgraph.folders.base": ["BaseFolder", "Folder"],
    "ewsgraph.folders.collections": ["FolderCollection"],
    "ewsgraph.protocol": ["Protocol", "FaultTolerance", "FailFast"],
    "ewsgraph.account": ["Identity"],
    "ewsgraph.autodiscover": ["discover"],
}


@pytest.mark.parametrize("module", sorted(PATHS))
def test_exchangelib_module_paths_import(module):
    loaded = importlib.import_module(module)
    assert [name for name in PATHS[module] if not hasattr(loaded, name)] == []


def test_the_time_zone_map_is_the_one_ewsgraph_reads():
    from ewsgraph.winzone import MS_TIMEZONE_TO_IANA_MAP

    MS_TIMEZONE_TO_IANA_MAP["Customized Time Zone"] = (
        "Europe/Budapest"  # a Home Assistant integration does this
    )
    try:
        assert EWSTimeZone.from_ms_id("Customized Time Zone").key == "Europe/Budapest"
    finally:
        del MS_TIMEZONE_TO_IANA_MAP["Customized Time Zone"]


def test_item_is_the_base_of_every_item_and_is_not_created():
    from ewsgraph.items import CalendarItem, Contact, Item, MeetingRequest, Message

    assert all(issubclass(cls, Item) for cls in (Message, CalendarItem, Contact, MeetingRequest))
    assert isinstance(Message(), Item) and not isinstance("x", Item)
    with pytest.raises(errors.UnsupportedFeature, match="Message"):
        Item()


def test_every_exchangelib_exception_name_with_its_bases():
    exchangelib_errors = pytest.importorskip("exchangelib.errors")
    wrong = []
    for name, cls in vars(exchangelib_errors).items():
        if not (
            isinstance(cls, type)
            and issubclass(cls, BaseException)
            and cls.__module__ == "exchangelib.errors"
        ):
            continue
        ours = getattr(errors, name, None)
        if ours is None:
            wrong.append(name)
            continue
        for base in cls.__mro__[1:]:
            if base.__module__ == "exchangelib.errors" and not issubclass(
                ours, getattr(errors, base.__name__)
            ):
                wrong.append(f"{name} not a {base.__name__}")
    assert wrong == []


def test_every_top_level_name_also_imports_from_its_exchangelib_module():
    exchangelib = pytest.importorskip("exchangelib")
    missing = []
    for name in dir(exchangelib):
        obj = getattr(exchangelib, name)
        home = getattr(obj, "__module__", None)
        if (
            name.startswith("_")
            or isinstance(obj, types.ModuleType)
            or not str(home).startswith("exchangelib.")
        ):
            continue
        module = importlib.import_module("ewsgraph" + home[len("exchangelib") :])
        if not hasattr(module, name):
            missing.append(f"{home}.{name}")
    assert missing == []


def test_exchangelib_errors_keep_their_message_as_value():
    exc = errors.ErrorNonExistentMailbox("nobody@example.com")
    assert isinstance(exc, errors.ResponseMessageError) and isinstance(exc, errors.TransportError)
    assert exc.value == "nobody@example.com"
    assert issubclass(
        errors.ErrorItemNotFound, errors.ResponseMessageError
    )  # except ResponseMessageError works


def test_graph_codes_that_are_ews_codes_raise_that_class_too():
    body = {"error": {"code": "ErrorInvalidIdMalformed", "message": "Id is malformed."}}
    exc = errors.from_response(400, {}, body)
    assert isinstance(exc, errors.ErrorInvalidRequest) and isinstance(exc, errors.ErrorInvalidIdMalformed)
    assert (exc.status, exc.code, type(exc).__name__) == (
        400,
        "ErrorInvalidIdMalformed",
        "ErrorInvalidIdMalformed",
    )
    assert type(errors.from_response(400, {}, body)) is type(exc)  # one class per pair
    folder = errors.from_response(404, {}, {"error": {"code": "ErrorFolderNotFound", "message": "x"}})
    assert type(folder) is errors.ErrorFolderNotFound
    busy = errors.from_response(
        429, {"Retry-After": "3"}, {"error": {"code": "ErrorServerBusy", "message": "x"}}
    )
    assert type(busy) is errors.ErrorServerBusy and busy.back_off == 3.0
    other = errors.from_response(404, {}, {"error": {"code": "ResourceNotFound", "message": "x"}})
    assert type(other) is errors.ErrorItemNotFound  # not an EWS name: the status decides alone
