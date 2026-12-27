// The built event.js, as Outlook runs it.
import assert from "node:assert/strict";
import { test } from "node:test";
import { EML, EML_BASE64, REFUSED, office, pressReport } from "./fake-outlook.mjs";

const SENT = "https://graph.microsoft.com/v1.0/me/sendMail";

test("one report, the original unchanged, no copy left behind", async () => {
  const { completed, sent, asked, log } = await pressReport({ freeText: "Strange invoice" });
  assert.equal(sent.length, 1);
  assert.equal(sent[0].url, SENT);
  assert.equal(sent[0].headers.Authorization, "Bearer TOKEN-FOR-Mail.Send");
  const { message, saveToSentItems } = sent[0].body;
  assert.equal(saveToSentItems, false);
  assert.deepEqual(message.toRecipients, [{ emailAddress: { address: "support@zendata.security" } }]);
  assert.ok(!message.ccRecipients && !message.bccRecipients);
  assert.equal(message.subject, "[Phish Alert] Invoice 123");
  assert.equal(message.body.contentType, "Text");
  assert.match(message.body.content, /> Strange invoice/);
  assert.equal(message.attachments.length, 1);
  assert.equal(message.attachments[0].contentType, "message/rfc822");
  assert.equal(message.attachments[0].name, "original.eml");
  assert.equal(Buffer.from(message.attachments[0].contentBytes, "base64").toString("latin1"), EML, "byte for byte");
  assert.deepEqual(message.singleValueExtendedProperties, [
    { id: "String 0x1042", value: "<abc.123@evil.example>" },
    { id: "String 0x1039", value: "<abc.123@evil.example>" },
  ]);
  assert.deepEqual(completed, {
    moveItemTo: "deletedItemsFolder", onErrorDeleteItem: false,
    showPostProcessingDialog: { title: "Thank you", description: "Your report is on its way to ZENDATA. We answer you by email." },
  });
  assert.deepEqual(asked.map((request) => request.method), ["GetInitContext", "GetToken"], "never a sign-in window");
  assert.equal(asked[1].tokenParams.scope, "Mail.Send", "never the right to read or change mail");
  assert.equal(log, "");
});

test("the tick: subject, header and the call", async () => {
  const { completed, sent } = await pressReport({ options: [true], office: office({ zone: "Arabian Standard Time" }) });
  assert.equal(sent[0].body.message.subject, "[Phish Alert] [Clicked] Invoice 123");
  assert.deepEqual(sent[0].body.message.internetMessageHeaders, [{ name: "X-ZENDATA-Report", value: "version=2.0.0; clicked=yes" }]);
  assert.match(completed.showPostProcessingDialog.description, /Please call us now: 800 0120009\./);
});

test("French Outlook", async () => {
  const { completed } = await pressReport({ office: office({ language: "fr-CH" }) });
  assert.deepEqual(completed.showPostProcessingDialog, { title: "Merci", description: "Votre signalement est en route vers ZENDATA. Nous vous répondons par courriel." });
});

/** @type {[string, object, RegExp][]} */
const failures = [
  ["no approval", { signIn: () => REFUSED }, /signin/],
  ["Graph refuses", { answers: [403] }, /send 403/],
  ["Graph is down twice", { answers: [503], clock: 1000 }, /send 503/],
  ["no network", { answers: ["offline"] }, /unexpected TypeError/],
  ["no answer at all", { answers: ["silent"], clock: 2000 }, /timeout/],
  ["Outlook gives no original", { office: office({ original: "" }) }, /original 9018/],
];
for (const [name, input, reason] of failures) {
  test("not sent, and said so: " + name, async () => {
    const { completed, log } = await pressReport({ ...input, options: [true] });
    assert.equal(completed.moveItemTo, "noMove", "the email stays where it is");
    assert.equal(completed.showPostProcessingDialog.title, "Not sent");
    assert.match(completed.showPostProcessingDialog.description, /forward the email as an attachment to support@zendata\.security\. Please call us now: \+41 22 588 65 90\./);
    assert.match(log, reason);
    assert.doesNotMatch(log, /SECRET|TOKEN|Invoice|evil/, "nothing of the email or the sign-in in the log");
  });
}

test("Graph is busy once: sent at the second try", async () => {
  const { completed, sent } = await pressReport({ answers: [429, 202], clock: 1000 });
  assert.equal(sent.length, 2);
  assert.equal(completed.moveItemTo, "deletedItemsFolder");
});

test("too large to attach: Exchange forwards it, and the report says so", async () => {
  const { completed, sent } = await pressReport({ options: [true], office: office({ original: "A".repeat(3900004) }), freeText: "<b>&" });
  assert.equal(sent.length, 1);
  assert.equal(sent[0].url, "https://graph.microsoft.com/v1.0/me/messages/AAMk-Id_1%3D/forward");
  const { message, comment } = sent[0].body;
  assert.equal(message.subject, "[Phish Alert] [Clicked] [Large] Invoice 123");
  assert.deepEqual(Object.keys(message), ["subject", "toRecipients"], "Exchange adds the rest");
  assert.doesNotMatch(comment, /[<>&]/, "no markup in the comment");
  assert.equal(completed.moveItemTo, "deletedItemsFolder");
});

test("a line-wrapped original is still the same file", async () => {
  const wrapped = EML_BASE64.replace(/(.{76})/g, "$1\r\n");
  const { sent } = await pressReport({ office: office({ original: wrapped }) });
  assert.equal(sent[0].body.message.attachments[0].contentBytes, EML_BASE64);
});
