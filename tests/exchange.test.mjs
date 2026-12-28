// Exchange Server: the requests we hand to the server, and how we read its answers.
import assert from "node:assert/strict";
import { test } from "node:test";
import { buildReport } from "../src/report.js";
import { download, forward, readRequest, send, sendRequest, valueOf, xml } from "../src/exchange.js";
import { EML_BASE64, office } from "./fake-outlook.mjs";

const original = { subject: "Rechnung für Zoë & <Co> \"1\" 💳", fromName: "Bad", fromAddress: "x@evil.example", messageId: "<abc@evil.example>", received: new Date(0) };
const report = buildReport({ original, clicked: true, comment: "ça ]]> </t:Body><t:X/>" });

/** @param {string} code @param {string} [inside] */
const answer = (code, inside = "") =>
  `<?xml version="1.0"?><s:Envelope xmlns:s="http://schemas.xmlsoap.org/soap/envelope/"><s:Body><m:R xmlns:m="m" xmlns:t="t"><m:ResponseMessages><m:M ResponseClass="Success"><m:ResponseCode>${code}</m:ResponseCode>${inside}</m:M></m:ResponseMessages></m:R></s:Body></s:Envelope>`;

/** @param {(request: string) => any} reply */
function server(reply) {
  /** @type {string[]} */
  const asked = [];
  const outlook = office();
  // @ts-ignore
  outlook.context.mailbox.makeEwsRequestAsync = (/** @type {string} */ request, /** @type {Function} */ done) => {
    asked.push(request);
    done(reply(request));
  };
  // @ts-ignore
  globalThis.Office = outlook;
  return asked;
}

test("text cannot leave its place in the request", () => {
  assert.equal(xml(`a&<>"' é 💳\u0000`), "a&#38;&#60;&#62;&#34;&#39; &#233; &#128179;");
  const request = sendRequest(report, EML_BASE64);
  assert.match(request, /^[\x09\x0a\x0d\x20-\x7e]*$/, "plain ASCII, whatever the encoding");
  assert.equal(request.match(/<\/t:Body>/g)?.length, 1);
  assert.doesNotMatch(request, /<t:X\/>/);
});

test("one report, one attachment, nothing kept in Sent Items", () => {
  const request = sendRequest(report, EML_BASE64);
  assert.match(request, /<m:CreateItem MessageDisposition="SendOnly">/);
  assert.equal(request.match(/<t:FileAttachment>/g)?.length, 1);
  assert.equal(request.match(/<t:EmailAddress>/g)?.length, 1);
  assert.match(request, /<t:EmailAddress>support@zendata\.security<\/t:EmailAddress>/);
  assert.ok(request.includes(`<t:ContentType>message/rfc822</t:ContentType><t:Content>${EML_BASE64}</t:Content>`));
  assert.match(request, /<t:InReplyTo>&#60;abc@evil\.example&#62;<\/t:InReplyTo>/);
  assert.match(request, /PropertyName="X-ZENDATA-Report" PropertyType="String"\/><t:Value>version=2\.0\.0; clicked=yes</);
});

test("the elements stand in the order Exchange demands", () => {
  const order = ["t:Subject", "t:Body ", "t:Attachments", "t:InReplyTo", "t:ExtendedProperty", "t:ToRecipients", "t:References"];
  const places = order.map((name) => sendRequest(report, "").indexOf("<" + name));
  assert.deepEqual(places, [...places].sort((a, b) => a - b));
  assert.ok(places.every((place) => place > 0));
});

test("reads the original and sends the report", async () => {
  const wrapped = EML_BASE64.replace(/(.{60})/g, "$1\r\n");
  const asked = server((request) => ({ status: "succeeded", value: request.includes("GetItem") ? answer("NoError", `<t:MimeContent CharacterSet="UTF-8">${wrapped}</t:MimeContent>`) : answer("NoError") }));
  assert.equal(await download(), EML_BASE64);
  assert.equal(asked[0], readRequest("AAMk/Id+1="));
  await send(report, EML_BASE64);
  assert.equal(asked.length, 2);
});

test("too large for this Outlook: Exchange forwards the email itself", async () => {
  const large = buildReport({ original, clicked: true, comment: "ça", attached: false });
  const asked = server((request) => ({ status: "succeeded", value: request.includes("GetItem") ? answer("NoError", '<t:Items><t:Message><t:ItemId Id="AAMk" ChangeKey="CQ/A+b="/></t:Message></t:Items>') : answer("NoError") }));
  await forward(large);
  assert.equal(asked.length, 2);
  assert.doesNotMatch(asked[0], /MimeContent/, "the content is not asked for");
  assert.match(asked[1], /<t:ReferenceItemId Id="AAMk\/Id\+1=" ChangeKey="CQ\/A\+b="\/>/);
  assert.match(asked[1], /MessageDisposition="SendOnly"/);
  assert.match(asked[1], /<t:Subject>\[Phish Alert\] \[Clicked\] \[Large\] Rechnung/);
  assert.equal(asked[1].match(/<t:EmailAddress>/g)?.length, 1);
  assert.match(asked[1], /<t:EmailAddress>support@zendata\.security<\/t:EmailAddress>/);
  const places = ["t:Subject", "t:ToRecipients", "t:ReferenceItemId", "t:NewBodyContent"].map((name) => asked[1].indexOf("<" + name));
  assert.ok(places[0] > 0);
  assert.deepEqual(places, [...places].sort((a, b) => a - b), "the order Exchange demands");
  server(() => ({ status: "succeeded", value: answer("NoError") }));
  await assert.rejects(forward(large), /original no change key/);
});

test("every refusal of the server is a failure", async () => {
  server(() => ({ status: "succeeded", value: answer("ErrorSendAsDenied") }));
  await assert.rejects(send(report, ""), /send ErrorSendAsDenied/);
  server(() => ({ status: "failed", error: { code: 9020, message: "SECRET-DETAIL" } }));
  await assert.rejects(download(), (/** @type {Error} */ error) => /original 9020/.test(error.message) && !/SECRET/.test(error.message));
  server(() => ({ status: "succeeded", value: "<html>proxy</html>" }));
  await assert.rejects(send(report, ""), /send no answer/);
  server(() => ({ status: "succeeded", value: answer("NoError") }));
  await assert.rejects(download(), /original empty/);
  assert.equal(valueOf("<a:ResponseCode>X</a:ResponseCode>", "ResponseCode"), "X");
});
