/**
 * Setup popup. Asks the background to run the Outlook on the web sign-in,
 * then posts `tbsync-setup-completed`, which the provider base class turns
 * into a new TbSync account.
 */

import { ERR } from "../../vendor/tbsync/provider.mjs";

const setupToken = new URLSearchParams(location.search).get("setupToken");
const $ = (id) => document.getElementById(id);

function show(id, message) {
  for (const n of ["info", "error"]) $(n).classList.remove("visible");
  if (!message) return;
  $(id).textContent = message;
  $(id).classList.add("visible");
}

async function onSignIn() {
  if (!setupToken) {
    show("error", "Missing setup token. Open this window from TbSync.");
    return;
  }
  const btn = $("btn-sign-in");
  btn.disabled = true;
  show("info", "Waiting for you to sign in in the Outlook tab…");
  try {
    const reply = await browser.runtime.sendMessage({
      type: "owa.setup",
      owaUrl: $("owa-url").value,
      accountName: $("account-name").value,
    });
    if (!reply?.ok) {
      btn.disabled = false;
      if (reply?.code === ERR.CANCELLED) {
        show("error", reply.error);
        return;
      }
      throw new Error(reply?.error ?? "Sign-in failed.");
    }
    await browser.runtime.sendMessage({
      type: "tbsync-setup-completed",
      setupToken,
      accountName: reply.result.accountName,
      initialFolders: reply.result.initialFolders,
      custom: reply.result.custom,
    });
    window.close();
  } catch (err) {
    btn.disabled = false;
    show("error", err?.message ?? String(err));
  }
}

$("btn-cancel").addEventListener("click", () => window.close());
$("btn-sign-in").addEventListener("click", onSignIn);
document.addEventListener("keydown", (e) => {
  if (e.key === "Escape") window.close();
});
