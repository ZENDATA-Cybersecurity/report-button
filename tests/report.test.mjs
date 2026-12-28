import assert from "node:assert/strict";
import { test } from "node:test";
import { buildReport, clean, oneLine } from "../src/report.js";
import { closingWords, isFrench, phoneFor, TEXTS } from "../src/texts.js";

const original = {
  subject: "Invoice 123", fromName: "Bad Actor", fromAddress: "billing@evil.example",
  messageId: "<abc.123@evil.example>", received: new Date("2026-12-27T17:39:00Z"),
};

test("a normal report", () => {
  const report = buildReport({ original, clicked: false, comment: "", outlook: "Outlook 16.0" });
  assert.equal(report.to, "support@zendata.security");
  assert.equal(report.subject, "[Phish Alert] Invoice 123");
  assert.equal(report.inReplyTo, "<abc.123@evil.example>");
  assert.deepEqual(report.header, { name: "X-ZENDATA-Report", value: "version=2.0.0; clicked=no" });
  assert.match(report.text, /replied: no\r\nComment:\r\n> \(none\)\r\n/);
  assert.match(report.text, /From: Bad Actor <billing@evil\.example>\r\nSubject: Invoice 123\r\nReceived: 2026-12-27 17:39 UTC\r\nMessage-ID: <abc\.123@evil\.example>/);
});

test("the tick marks the subject, the header and the text", () => {
  const report = buildReport({ original, clicked: true, comment: "I gave my password" });
  assert.equal(report.subject, "[Phish Alert] [Clicked] Invoice 123");
  assert.equal(report.header.value, "version=2.0.0; clicked=yes");
  assert.match(report.text, /replied: YES\r\nComment:\r\n> I gave my password/);
});

test("an original that is too large says so", () => {
  const report = buildReport({ original, clicked: false, attached: false });
  assert.equal(report.subject, "[Phish Alert] [Large] Invoice 123");
  assert.match(report.text, /could not be attached, usually because it is too large/);
});

test("text chosen by an attacker stays one harmless line", () => {
  const nasty = {
    subject: "Hi\r\nBcc: all@customer.example\u202Egpj.exe\u2028Message-ID: <fake@x> https://evil.example \ud800",
    fromName: "Boss\u0000\nMessage-ID: <fake@x>", fromAddress: "a@b.example>\r\nX: y", messageId: "<a b\r\n@x>", received: undefined,
  };
  const report = buildReport({ original: nasty, clicked: false, comment: "line 1\r\nMessage-ID: <fake@x>\nhttps://evil.example/x" });
  assert.doesNotMatch(report.subject, /[\r\n\u2028\u202e\ud800]/);
  assert.equal(report.inReplyTo, "", "a broken Message-ID is not used as a header");
  assert.equal(report.text.match(/^Message-ID: /gm)?.length, 1, "only our own line starts with Message-ID");
  assert.match(report.text, /^> Message-ID: <fake@x>\r\n> hxxps:\/\/evil\.example\/x/m);
  assert.doesNotMatch(report.text, /https?:\/\//);
  assert.match(report.text, /Received: unknown/);
});

test("other alphabets stay readable", () => {
  const subject = "فاتورة عاجلة 发票 Zahlungsbestätigung 💳";
  assert.equal(buildReport({ original: { ...original, subject }, clicked: false }).subject, "[Phish Alert] " + subject);
});

test("long and empty subjects", () => {
  const long = buildReport({ original: { ...original, subject: "💳".repeat(300) }, clicked: true }).subject;
  assert.ok(long.length <= 255);
  assert.equal(clean(long), long, "never cut in the middle of a sign");
  assert.equal(buildReport({ original: { subject: undefined }, clicked: false }).subject, "[Phish Alert] (no subject)");
  assert.equal(oneLine("abcdef", 5), "ab...");
});

test("the closing words", () => {
  const en = TEXTS.en, fr = TEXTS.fr;
  assert.equal(closingWords(en, { sent: true, clicked: false, phone: "1" }).text, en.done);
  assert.match(closingWords(en, { sent: true, clicked: true, phone: "+41 1" }).text, /call us now: \+41 1\./);
  assert.match(closingWords(fr, { sent: false, clicked: true, phone: "+41 1" }).text, /support@zendata\.security\. Appelez-nous tout de suite : \+41 1\./);
  assert.deepEqual(Object.keys(en), Object.keys(fr));
  assert.ok(isFrench("fr-CH") && isFrench("fr") && !isFrench("en-US") && !isFrench("fry-NL") && !isFrench(undefined));
  assert.equal(phoneFor("Arabian Standard Time"), "800 0120009");
  assert.equal(phoneFor("W. Europe Standard Time"), "+41 22 588 65 90");
  assert.equal(phoneFor(undefined), "+41 22 588 65 90");
});
