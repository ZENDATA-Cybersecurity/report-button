// The panel: on phones (Microsoft 365) and on Exchange Server. Same words, same report.
import { TEXTS, closingWords, isFrench, phoneFor } from "./texts.js";
import { ReportError, buildReport, within } from "./report.js";
import { graphId, outlookName, readOriginal, timeZone } from "./outlook.js";
import { getToken } from "./token.js";
import * as graph from "./graph.js";
import * as exchange from "./exchange.js";

/** @param {string} id */
const byId = (id) => /** @type {HTMLElement} */ (document.getElementById(id));

const onExchangeServer = new URLSearchParams(location.search).get("server") === "exchange";

/** @param {boolean} clicked @param {string} comment */
async function report(clicked, comment) {
  const facts = { original: readOriginal(), clicked, comment, outlook: outlookName() };
  if (onExchangeServer) {
    try {
      const base64 = await exchange.download();
      if (base64.length > exchange.LARGEST_BASE64) throw new ReportError("large");
      return await exchange.send(buildReport(facts), base64);
    } catch (error) {
      // Mostly an email too large for this Outlook. If the server refuses us, it refuses this too.
      console.log(error instanceof ReportError ? error.message : "ZENDATA Report: unexpected");
      return exchange.forward(buildReport({ ...facts, attached: false }));
    }
  }
  const id = graphId();
  const token = await getToken(["Mail.Send", "Mail.Read"], true);
  const base64 = await graph.download(token, id);
  if (base64.length <= graph.LARGEST_BASE64) return graph.send(token, buildReport(facts), base64);
  return graph.forward(token, buildReport({ ...facts, attached: false }), id);
}

/** @param {"form" | "sending" | "closing"} name */
function show(name) {
  for (const part of ["form", "sending", "closing"]) byId(part).hidden = part !== name;
}

/** Text only. Our number in it can be tapped. @param {HTMLElement} element @param {string} text @param {string} phone */
function write(element, text, phone) {
  const [before, after] = text.split(phone);
  element.textContent = before;
  if (after === undefined) return;
  const call = document.createElement("a");
  call.href = "tel:" + phone.replace(/ /g, "");
  call.textContent = phone;
  element.append(call, after);
}

function start() {
  const french = isFrench(Office.context.displayLanguage);
  const words = french ? TEXTS.fr : TEXTS.en;
  document.documentElement.lang = french ? "fr" : "en";
  for (const element of document.querySelectorAll("[data-words]")) {
    element.textContent = /** @type {Record<string, string>} */ (words)[element.getAttribute("data-words") || ""];
  }
  if (french) byId("help").setAttribute("href", "help.html#fr");

  const tick = /** @type {HTMLInputElement} */ (byId("clicked"));
  const comment = /** @type {HTMLTextAreaElement} */ (byId("comment"));

  byId("form").addEventListener("submit", (submit) => {
    submit.preventDefault();
    const clicked = tick.checked;
    show("sending");
    /** @param {boolean} sent */
    const finish = (sent) => {
      const phone = phoneFor(timeZone());
      const closing = closingWords(words, { sent, clicked, phone });
      byId("closing-title").textContent = closing.title;
      write(byId("closing-text"), closing.text, phone);
      byId("can-delete").hidden = !sent;
      byId("again").hidden = sent;
      show("closing");
      byId("closing-title").focus();
    };
    // Longer than on a computer: the person may have to sign in first.
    within(report(clicked, comment.value), 240000).then(
      () => finish(true),
      (error) => {
        console.log(error instanceof ReportError ? error.message : "ZENDATA Report: unexpected " + (error && error.name));
        finish(false);
      },
    );
  });
  byId("again").addEventListener("click", () => show("form"));

  byId("by-hand").hidden = true;
  show("form");
}

Office.onReady((info) => {
  if (info.host === Office.HostType.Outlook) start(); // anywhere else the way by hand stays on the page
});
