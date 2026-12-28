// The report: one email to ZENDATA with the original attached, unchanged.
// This file is the only place that decides what a report looks like. No network, no Outlook.
import config from "../config.json" with { type: "json" };

/**
 * @typedef {object} Original  What Outlook knows about the email the person reports.
 * @property {string} [subject]
 * @property {string} [fromName]
 * @property {string} [fromAddress]
 * @property {string} [messageId]
 * @property {Date} [received]
 *
 * @typedef {object} Report
 * @property {string} to
 * @property {string} subject
 * @property {string} text
 * @property {{ name: string, value: string }} header  Read by our automation.
 * @property {string} inReplyTo  Message-ID of the original, "" when it has none.
 * @property {string} fileName
 */

const SUBJECT_MAX = 255; // Exchange's own limit
const COMMENT_MAX = 2000;

/** Control characters, and marks that make a text read in another order than it is written. @param {number} c */
function isHidden(c) {
  return (
    c < 0x20 || (c >= 0x7f && c <= 0x9f) || c === 0x061c || c === 0x200b || c === 0x200e || c === 0x200f ||
    (c >= 0x2028 && c <= 0x202e) || (c >= 0x2060 && c <= 0x2069) || c === 0xfeff
  );
}

/** Replaces hidden characters and broken pairs. The sender of a dangerous email chose this text. @param {unknown} value */
export function clean(value) {
  const text = String(value === undefined || value === null ? "" : value);
  let out = "";
  for (let i = 0; i < text.length; i++) {
    const c = text.charCodeAt(i);
    if (c >= 0xd800 && c <= 0xdfff) {
      const next = text.charCodeAt(i + 1);
      if (c < 0xdc00 && next >= 0xdc00 && next <= 0xdfff) out += text[i] + text[++i];
      else out += "\ufffd";
    } else if (isHidden(c)) out += " ";
    else out += text[i];
  }
  return out;
}

/** One clean line of at most `max` characters. @param {unknown} value @param {number} max */
export function oneLine(value, max) {
  const text = clean(value).replace(/\s+/g, " ").trim();
  if (text.length <= max) return text;
  let end = max - 3;
  const last = text.charCodeAt(end - 1);
  if (last >= 0xd800 && last <= 0xdbff) end--; // never half of a pair
  return text.slice(0, end) + "...";
}

/** No link in our text can be clicked by accident. @param {string} text */
function unlink(text) {
  return text.replace(/\bhttp(s?):/gi, "hxxp$1:");
}

/** The comment, each line behind "> ", so that it can never look like a part of the report. @param {unknown} comment */
function quote(comment) {
  const lines = String(comment === undefined || comment === null ? "" : comment)
    .slice(0, COMMENT_MAX)
    .split(/\r\n|\r|\n/)
    .map((line) => oneLine(line, COMMENT_MAX))
    .filter(Boolean);
  return lines.length ? lines.map((line) => "> " + unlink(line)) : ["> (none)"];
}

/** @param {Date | undefined} date */
function utc(date) {
  const time = date ? new Date(date).getTime() : NaN;
  return isNaN(time) ? "unknown" : new Date(time).toISOString().slice(0, 16).replace("T", " ") + " UTC";
}

/**
 * @param {object} input
 * @param {Original} input.original
 * @param {boolean} input.clicked  The person ticked "I clicked, opened a file or replied".
 * @param {string} [input.comment]
 * @param {string} [input.outlook]  Name and version of this Outlook, for support.
 * @param {boolean} [input.attached]  false: the original could not be attached, usually because it is too large.
 * @returns {Report}
 */
export function buildReport({ original, clicked, comment, outlook, attached = true }) {
  const messageId = oneLine(original.messageId, 900);
  const tags = "[Phish Alert] " + (clicked ? "[Clicked] " : "") + (attached ? "" : "[Large] ");
  const sender = [oneLine(original.fromName, 200), "<" + oneLine(original.fromAddress, 320) + ">"].join(" ").trim();

  const text = [
    "The person clicked a link, opened a file or replied: " + (clicked ? "YES" : "no"),
    "Comment:",
    ...quote(comment),
    "",
    "THE ORIGINAL EMAIL",
    "From: " + unlink(sender),
    "Subject: " + unlink(oneLine(original.subject, SUBJECT_MAX) || "(no subject)"),
    "Received: " + utc(original.received),
    "Message-ID: " + (messageId || "(none)"),
    attached
      ? "It is attached, unchanged. Do not open it on your computer."
      : "It could not be attached, usually because it is too large. Its text and files follow, without its headers. Do not open them on your computer.",
    "",
    "Sent with ZENDATA Report " + config.version + (outlook ? " from " + oneLine(outlook, 80) : ""),
  ].join("\r\n");

  return {
    to: config.reportTo,
    subject: oneLine(tags + (oneLine(original.subject, SUBJECT_MAX) || "(no subject)"), SUBJECT_MAX),
    text,
    header: { name: "X-ZENDATA-Report", value: `version=${config.version}; clicked=${clicked ? "yes" : "no"}` },
    inReplyTo: /^<[^<>\s]+>$/.test(messageId) ? messageId : "",
    fileName: "original.eml",
  };
}

/** Says why a report failed. Never holds text of an email or a token. */
export class ReportError extends Error {
  /** @param {"signin" | "original" | "large" | "send" | "timeout"} step @param {string | number} [detail] */
  constructor(step, detail) {
    super("ZENDATA Report: " + step + (detail === undefined ? "" : " " + detail));
    this.step = step;
  }
}

/**
 * Gives up after `ms`, so that a person never waits without an answer.
 * @template T @param {Promise<T>} promise @param {number} ms @returns {Promise<T>}
 */
export function within(promise, ms) {
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => reject(new ReportError("timeout")), ms);
    promise.then(
      (value) => { clearTimeout(timer); resolve(value); },
      (error) => { clearTimeout(timer); reject(error); },
    );
  });
}
