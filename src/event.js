// The button on a computer (Microsoft 365). Outlook shows the window with the tick and the
// comment, runs this code after "Report", moves the email to Deleted Items and says thank you.
// Classic Outlook on Windows runs this file without a page: no document, no storage.
import { TEXTS, closingWords, isFrench, phoneFor } from "./texts.js";
import { ReportError, buildReport, within } from "./report.js";
import { graphId, originalAsBase64, outlookName, readOriginal, timeZone } from "./outlook.js";
import { getToken } from "./token.js";
import { LARGEST_BASE64, forward, send } from "./graph.js";

/** @param {boolean} clicked @param {string} comment */
async function report(clicked, comment) {
  const original = readOriginal();
  const [token, base64] = await Promise.all([getToken(["Mail.Send"], false), originalAsBase64()]);
  const facts = { original, clicked, comment, outlook: outlookName() };
  if (base64.length <= LARGEST_BASE64) await send(token, buildReport(facts), base64);
  else await forward(token, buildReport({ ...facts, attached: false }), graphId());
}

/** @param {any} event  Office.SpamReportingEventArgs with completed() */
function onReport(event) {
  const clicked = Boolean(event.options && event.options[0]);
  const words = isFrench(Office.context.displayLanguage) ? TEXTS.fr : TEXTS.en;

  /** @param {boolean} sent */
  const finish = (sent) => {
    const closing = closingWords(words, { sent, clicked, phone: phoneFor(timeZone()) });
    event.completed({
      moveItemTo: sent ? "deletedItemsFolder" : "noMove",
      onErrorDeleteItem: false,
      showPostProcessingDialog: { title: closing.title, description: closing.text },
    });
  };

  // Outlook itself stops us after five minutes, without a word that helps.
  within(report(clicked, event.freeText || ""), 120000).then(
    () => finish(true),
    (error) => {
      console.log(error instanceof ReportError ? error.message : "ZENDATA Report: unexpected " + (error && error.name));
      finish(false);
    },
  );
}

Office.onReady();
Office.actions.associate("onReport", onReport);
