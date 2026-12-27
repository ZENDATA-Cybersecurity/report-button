// What we read from Outlook itself.
import { ReportError } from "./report.js";

/** @returns {import("./report.js").Original} */
export function readOriginal() {
  const item = /** @type {Office.MessageRead} */ (Office.context.mailbox.item);
  return {
    subject: item.subject,
    fromName: item.from && item.from.displayName,
    fromAddress: item.from && item.from.emailAddress,
    messageId: item.internetMessageId,
    received: item.dateTimeCreated,
  };
}

/** The opened email, byte for byte, as Outlook hands it over: base64. Computers only, not phones. */
export function originalAsBase64() {
  return new Promise((resolve, reject) => {
    const item = /** @type {Office.MessageRead} */ (Office.context.mailbox.item);
    item.getAsFileAsync({}, (result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded && result.value) resolve(result.value.replace(/\s+/g, ""));
      else reject(new ReportError("original", result.error && result.error.code));
    });
  });
}

/** The identifier Microsoft Graph understands. Phones already give this form. */
export function graphId() {
  const mailbox = Office.context.mailbox;
  const id = /** @type {Office.MessageRead} */ (mailbox.item).itemId;
  const phone = /iOS|Android/i.test(mailbox.diagnostics.hostName);
  return phone ? id : mailbox.convertToRestId(id, "v2.0");
}

/** For support, for example "OutlookWebApp 16.0.1". */
export function outlookName() {
  const { hostName, hostVersion } = Office.context.mailbox.diagnostics;
  return hostName + " " + hostVersion;
}

export function timeZone() {
  const profile = Office.context.mailbox.userProfile;
  return profile && profile.timeZone;
}
