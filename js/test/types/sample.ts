// Only compiled, never run: a program written for ews-javascript-api, with the import changed.
import {
  Appointment, AutodiscoverService, DateTime, EmailMessage, EventType, ExchangeService, ExchangeVersion, FolderId, GraphCredentials, ImpersonatedUserId,
  ConnectingIdType, ItemView, MessageBody, OAuthCredentials, SearchFilter, EmailMessageSchema, SendInvitationsMode, StreamingSubscriptionConnection, WellKnownFolderName,
} from "ewsgraph";

export async function main(): Promise<number> {
  const service = new ExchangeService(ExchangeVersion.Exchange2016);
  service.Credentials = new OAuthCredentials("token");
  service.Credentials = new GraphCredentials({ tenantId: "t", clientId: "c", clientSecret: "s" });
  service.Credentials = new GraphCredentials({ getToken: async (scope) => ({ token: scope }), mailbox: "a@example.com" });
  service.Credentials = { getToken: async () => ({ token: "t" }) };
  service.GraphSettings = { pollInterval: 10000 };
  service.ImpersonatedUserId = new ImpersonatedUserId(ConnectingIdType.SmtpAddress, "a@example.com");
  const found = await service.FindItems(WellKnownFolderName.Inbox, new SearchFilter.IsEqualTo(EmailMessageSchema.IsRead, false), new ItemView(10));
  const message = new EmailMessage(service);
  message.Body = new MessageBody("text");
  await message.SendAndSaveCopy();
  const appointment = new Appointment(service);
  appointment.Start = new DateTime("2026-12-24T10:00:00Z");
  await appointment.Save(SendInvitationsMode.SendToNone);
  const connection = new StreamingSubscriptionConnection(service, 30);
  connection.AddSubscription(await service.SubscribeToStreamingNotifications([new FolderId(WellKnownFolderName.Inbox)], EventType.NewMail));
  const autodiscover = new AutodiscoverService("example.com");
  autodiscover.GraphSettings = { mailbox: null };
  // @ts-expect-error a secret alone is not enough
  new GraphCredentials({ clientSecret: "s" });
  // @ts-expect-error there is no such setting
  service.GraphSettings = { pollIntervall: 1 };
  return found.TotalCount;
}
