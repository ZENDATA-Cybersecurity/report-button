// Exchange Server: read and send through the server itself (EWS). Nothing leaves it another way.
import { ReportError } from "./report.js";

/** Outlook carries at most 5 million characters each way, before version 2303 only 1 million (an email of about 700 KB). */
export const LARGEST_BASE64 = 4900000;

/** Safe inside XML. Everything outside ASCII becomes a number, so the encoding of the request does not matter. @param {string} text */
export function xml(text) {
  let out = "";
  for (const sign of text) {
    const c = /** @type {number} */ (sign.codePointAt(0));
    if (c > 0x7e || "&<>\"'".includes(sign)) out += "&#" + c + ";";
    else if (c >= 0x20 || c === 0x0a || c === 0x0d || c === 0x09) out += sign;
  }
  return out;
}

/** @param {string} operation */
const envelope = (operation) =>
  '<?xml version="1.0" encoding="utf-8"?>' +
  '<soap:Envelope xmlns:soap="http://schemas.xmlsoap.org/soap/envelope/"' +
  ' xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types"' +
  ' xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages">' +
  '<soap:Header><t:RequestServerVersion Version="Exchange2013" soap:mustUnderstand="0"/></soap:Header>' +
  "<soap:Body>" + operation + "</soap:Body></soap:Envelope>";

/** @param {string} id */
export const readRequest = (id) =>
  envelope(
    "<m:GetItem><m:ItemShape><t:BaseShape>IdOnly</t:BaseShape><t:IncludeMimeContent>true</t:IncludeMimeContent></m:ItemShape>" +
      '<m:ItemIds><t:ItemId Id="' + xml(id) + '"/></m:ItemIds></m:GetItem>',
  );

/** The same without the content: only for the change key. @param {string} id */
export const keyRequest = (id) =>
  envelope(
    "<m:GetItem><m:ItemShape><t:BaseShape>IdOnly</t:BaseShape></m:ItemShape>" +
      '<m:ItemIds><t:ItemId Id="' + xml(id) + '"/></m:ItemIds></m:GetItem>',
  );

/** The email stays on the server: only its number and our text travel. @param {import("./report.js").Report} report @param {string} id @param {string} changeKey */
export const forwardRequest = (report, id, changeKey) =>
  envelope(
    '<m:CreateItem MessageDisposition="SendOnly"><m:Items><t:ForwardItem>' +
      "<t:Subject>" + xml(report.subject) + "</t:Subject>" +
      "<t:ToRecipients><t:Mailbox><t:EmailAddress>" + xml(report.to) + "</t:EmailAddress></t:Mailbox></t:ToRecipients>" +
      '<t:ReferenceItemId Id="' + xml(id) + '" ChangeKey="' + xml(changeKey) + '"/>' +
      '<t:NewBodyContent BodyType="Text">' + xml(report.text) + "</t:NewBodyContent>" +
      "</t:ForwardItem></m:Items></m:CreateItem>",
  );

/** The order of the elements is fixed by Exchange. @param {import("./report.js").Report} report @param {string} base64 */
export const sendRequest = (report, base64) =>
  envelope(
    '<m:CreateItem MessageDisposition="SendOnly"><m:Items><t:Message>' +
      "<t:Subject>" + xml(report.subject) + "</t:Subject>" +
      '<t:Body BodyType="Text">' + xml(report.text) + "</t:Body>" +
      "<t:Attachments><t:FileAttachment><t:Name>" + xml(report.fileName) + "</t:Name>" +
      "<t:ContentType>message/rfc822</t:ContentType><t:Content>" + base64 + "</t:Content></t:FileAttachment></t:Attachments>" +
      (report.inReplyTo ? "<t:InReplyTo>" + xml(report.inReplyTo) + "</t:InReplyTo>" : "") +
      '<t:ExtendedProperty><t:ExtendedFieldURI DistinguishedPropertySetId="InternetHeaders" PropertyName="' +
      xml(report.header.name) + '" PropertyType="String"/><t:Value>' + xml(report.header.value) + "</t:Value></t:ExtendedProperty>" +
      "<t:ToRecipients><t:Mailbox><t:EmailAddress>" + xml(report.to) + "</t:EmailAddress></t:Mailbox></t:ToRecipients>" +
      (report.inReplyTo ? "<t:References>" + xml(report.inReplyTo) + "</t:References>" : "") +
      "</t:Message></m:Items></m:CreateItem>",
  );

/** One simple value of the server's answer. @param {string} answer @param {string} name */
export function valueOf(answer, name) {
  const found = new RegExp("<(?:\\w+:)?" + name + "(?:\\s[^>]*)?>([^<]*)<").exec(answer);
  return found ? found[1] : "";
}

/** @param {string} request @param {"original" | "send"} step @returns {Promise<string>} */
function ask(request, step) {
  return new Promise((resolve, reject) => {
    Office.context.mailbox.makeEwsRequestAsync(request, (result) => {
      if (result.status !== Office.AsyncResultStatus.Succeeded) return reject(new ReportError(step, result.error && result.error.code));
      const code = valueOf(String(result.value), "ResponseCode");
      if (code !== "NoError") return reject(new ReportError(step, code || "no answer"));
      resolve(String(result.value));
    });
  });
}

/** @returns {Promise<string>} base64 */
export async function download() {
  const item = /** @type {Office.MessageRead} */ (Office.context.mailbox.item);
  const base64 = valueOf(await ask(readRequest(item.itemId), "original"), "MimeContent").replace(/\s+/g, "");
  if (!base64) throw new ReportError("original", "empty");
  return base64;
}

/** @param {import("./report.js").Report} report @param {string} base64 */
export async function send(report, base64) {
  await ask(sendRequest(report, base64), "send");
}

/** Exchange forwards the email itself, whatever its size. @param {import("./report.js").Report} report */
export async function forward(report) {
  const id = /** @type {Office.MessageRead} */ (Office.context.mailbox.item).itemId;
  const changeKey = /<(?:\w+:)?ItemId\s[^>]*?ChangeKey="([^"]+)"/.exec(await ask(keyRequest(id), "original"));
  if (!changeKey) throw new ReportError("original", "no change key");
  await ask(forwardRequest(report, id, changeKey[1]), "send");
}
