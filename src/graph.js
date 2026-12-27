// Microsoft 365: read and send through Microsoft Graph, as the person who reports.
import { ReportError } from "./report.js";

const ME = "https://graph.microsoft.com/v1.0/me/";

/**
 * Microsoft Graph takes at most 4 MB in one request. A larger original would need the right to
 * change the person's mail, which we do not ask for.
 */
export const LARGEST_BASE64 = 3900000;

/** @param {string} token @param {string} path @param {object} [body] */
async function call(token, path, body) {
  /** @type {RequestInit} */
  const request = { method: body ? "POST" : "GET", headers: { Authorization: "Bearer " + token } };
  if (body) {
    request.headers = { Authorization: "Bearer " + token, "Content-Type": "application/json" };
    request.body = JSON.stringify(body);
  }
  let response = await fetch(ME + path, request);
  if (response.status === 429 || response.status === 503) {
    await new Promise((resolve) => setTimeout(resolve, 3000)); // busy: once more, not more often
    response = await fetch(ME + path, request);
  }
  return response;
}

/** @param {import("./report.js").Report} report */
const addressed = (report) => ({ subject: report.subject, toRecipients: [{ emailAddress: { address: report.to } }] });

/** @param {string} token @param {import("./report.js").Report} report @param {string} base64 */
export async function send(token, report, base64) {
  const response = await call(token, "sendMail", {
    message: {
      ...addressed(report),
      body: { contentType: "Text", content: report.text },
      internetMessageHeaders: [report.header],
      // Microsoft Graph has no field for the headers In-Reply-To (0x1042) and References (0x1039).
      singleValueExtendedProperties: report.inReplyTo
        ? ["String 0x1042", "String 0x1039"].map((id) => ({ id, value: report.inReplyTo }))
        : [],
      attachments: [
        {
          "@odata.type": "#microsoft.graph.fileAttachment",
          name: report.fileName,
          contentType: "message/rfc822",
          contentBytes: base64,
        },
      ],
    },
    saveToSentItems: false, // the dangerous email does not stay in Sent Items
  });
  if (response.status !== 202) throw new ReportError("send", response.status);
}

/** Too large to attach: Exchange forwards the email itself. @param {string} token @param {import("./report.js").Report} report @param {string} id */
export async function forward(token, report, id) {
  const response = await call(token, "messages/" + encodeURIComponent(id) + "/forward", {
    message: addressed(report),
    comment: report.text.replace(/[<>&]/g, " "),
  });
  if (response.status !== 202) throw new ReportError("large", response.status);
}

/** Phones do not hand over the original, Microsoft Graph does. @param {string} token @param {string} id @returns {Promise<string>} base64 */
export async function download(token, id) {
  const response = await call(token, "messages/" + encodeURIComponent(id) + "/$value");
  if (response.status !== 200) throw new ReportError("original", response.status);
  return toBase64(new Uint8Array(await response.arrayBuffer()));
}

/** @param {Uint8Array} bytes */
export function toBase64(bytes) {
  let text = "";
  for (let i = 0; i < bytes.length; i += 0x8000) {
    text += String.fromCharCode.apply(null, /** @type {any} */ (bytes.subarray(i, i + 0x8000)));
  }
  return btoa(text);
}
