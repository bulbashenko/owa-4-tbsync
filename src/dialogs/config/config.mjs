/**
 * Account settings popup. Opened by TbSync with `accountId` (and `readOnly`
 * while the account is connected - the name and directory settings stay
 * editable then, since none of them changes what is synced).
 */

const params = new URLSearchParams(location.search);
const accountId = params.get("accountId");
const $ = (id) => document.getElementById(id);

function show(id, message) {
  for (const n of ["info", "error"]) $(n).classList.remove("visible");
  if (!message) return;
  $(id).textContent = message;
  $(id).classList.add("visible");
}

async function call(type, extra = {}) {
  const reply = await browser.runtime.sendMessage({ type, accountId, ...extra });
  if (!reply?.ok) throw new Error(reply?.error ?? "Request failed.");
  return reply.result;
}

function describeStatus(status) {
  if (!status?.hasToken) return "Not signed in";
  const s = status.expiresInSeconds;
  if (s == null) return "Signed in";
  if (s <= 0) return "Expired - sign in again";
  const m = Math.round(s / 60);
  return m >= 60 ? `Valid for ${Math.floor(m / 60)} h ${m % 60} min` : `Valid for ${m} min`;
}

function render(acc) {
  $("email").textContent = acc.email || "(unknown)";
  $("owa-url").textContent = acc.owaUrl;
  $("status").textContent = describeStatus(acc.status);
  $("account-name").value = acc.accountName;
  $("gal").checked = acc.gal;
  $("gal-name").value = acc.galName;
  $("gal-name").disabled = !acc.gal;
}

async function load() {
  try {
    render(await call("owa.getAccount"));
  } catch (err) {
    show("error", err.message);
  }
}

async function onSave() {
  try {
    const acc = await call("owa.saveAccount", {
      patch: {
        accountName: $("account-name").value,
        gal: $("gal").checked,
        galName: $("gal-name").value,
      },
    });
    render(acc);
    show("info", "Saved.");
  } catch (err) {
    show("error", err.message);
  }
}

async function onSignIn() {
  const btn = $("btn-sign-in");
  btn.disabled = true;
  show("info", "Waiting for you to sign in in the Outlook tab…");
  try {
    render(await call("owa.signIn"));
    show("info", "Signed in.");
  } catch (err) {
    show("error", err.message);
  } finally {
    btn.disabled = false;
  }
}

$("gal").addEventListener("change", () => {
  $("gal-name").disabled = !$("gal").checked;
});
$("btn-save").addEventListener("click", onSave);
$("btn-sign-in").addEventListener("click", onSignIn);
$("btn-close").addEventListener("click", () => window.close());
document.addEventListener("keydown", (e) => {
  if (e.key === "Escape") window.close();
});
load();
