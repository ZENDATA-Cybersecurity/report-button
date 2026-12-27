// Says whether Microsoft recorded the approval. Shows text only, stores nothing.
const answer = new URLSearchParams(location.search);
const approved = /^true$/i.test(answer.get("admin_consent") || "") && !answer.has("error");
/** @param {string} id */
const part = (id) => /** @type {HTMLElement} */ (document.getElementById(id));
part("yes").hidden = !approved;
part("no").hidden = approved;
if (!approved) part("reason").textContent = (answer.get("error") || "").replace(/[^a-z0-9_ ]/gi, "").slice(0, 60);
history.replaceState(null, "", location.pathname); // the answer names the customer's tenant
