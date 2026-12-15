/* global Office, msal, APP_CONFIG */

const GRAPH_SCOPES = ["Sites.ReadWrite.All"];
let msalInstance;
let account;
let conversationId;
let currentSubject;
let allNotes = {}; // { [conversationId]: { subject, assignedTo, status, notes: [{author, text, ts}] } }

Office.onReady(() => {
  conversationId = Office.context.mailbox.item.conversationId;
  currentSubject = Office.context.mailbox.item.subject || "(no subject)";
  document.getElementById("subjectLine").textContent = currentSubject;

  msalInstance = new msal.PublicClientApplication({
    auth: {
      clientId: APP_CONFIG.clientId,
      authority: `https://login.microsoftonline.com/${APP_CONFIG.tenantId}`,
      redirectUri: window.location.origin + window.location.pathname,
    },
  });

  const accounts = msalInstance.getAllAccounts();
  if (accounts.length > 0) {
    account = accounts[0];
    showSignedIn();
    loadNotes();
  } else {
    showSignedOut();
  }

  document.getElementById("signInBtn").addEventListener("click", signIn);
  document.getElementById("addNoteBtn").addEventListener("click", addNote);
  document.getElementById("saveBtn").addEventListener("click", saveNotes);
  document.getElementById("refreshBtn").addEventListener("click", loadNotes);
});

function showSignedOut() {
  document.getElementById("status").classList.add("hidden");
  document.getElementById("signedOut").classList.remove("hidden");
  document.getElementById("signedIn").classList.add("hidden");
}

function showSignedIn() {
  document.getElementById("status").classList.add("hidden");
  document.getElementById("signedOut").classList.add("hidden");
  document.getElementById("signedIn").classList.remove("hidden");
}

async function signIn() {
  try {
    const result = await msalInstance.loginPopup({ scopes: GRAPH_SCOPES });
    account = result.account;
    showSignedIn();
    await loadNotes();
  } catch (err) {
    setStatus("Sign-in failed: " + err.message);
  }
}

async function getToken() {
  try {
    const result = await msalInstance.acquireTokenSilent({ scopes: GRAPH_SCOPES, account });
    return result.accessToken;
  } catch (err) {
    const result = await msalInstance.acquireTokenPopup({ scopes: GRAPH_SCOPES });
    return result.accessToken;
  }
}

function graphFileUrl() {
  return `https://graph.microsoft.com/v1.0/sites/${APP_CONFIG.siteId}/drive/root:/${APP_CONFIG.filePath}:/content`;
}

async function loadNotes() {
  setStatus("Loading…");
  try {
    const token = await getToken();
    const resp = await fetch(graphFileUrl(), {
      headers: { Authorization: `Bearer ${token}` },
    });

    if (resp.status === 404) {
      allNotes = {};
    } else if (resp.ok) {
      allNotes = await resp.json();
    } else {
      throw new Error(`Graph returned ${resp.status}`);
    }
    renderThread();
    setStatus("");
  } catch (err) {
    setStatus("Couldn't load notes: " + err.message);
  }
}

function renderThread() {
  const thread = allNotes[conversationId] || { subject: currentSubject, assignedTo: "", status: "New", notes: [] };
  document.getElementById("assignedTo").value = thread.assignedTo || "";
  document.getElementById("status2").value = thread.status || "New";

  const list = document.getElementById("notesList");
  list.innerHTML = "";
  (thread.notes || []).forEach((n) => {
    const div = document.createElement("div");
    div.className = "note";
    const when = new Date(n.ts).toLocaleString();
    div.innerHTML = `<div class="meta">${escapeHtml(n.author)} — ${when}</div>${escapeHtml(n.text)}`;
    list.appendChild(div);
  });
}

function addNote() {
  const textarea = document.getElementById("newNote");
  const text = textarea.value.trim();
  if (!text) return;

  const thread = allNotes[conversationId] || { subject: currentSubject, assignedTo: "", status: "New", notes: [] };
  thread.notes = thread.notes || [];
  thread.notes.push({
    author: account && account.username ? account.username : "unknown",
    text,
    ts: new Date().toISOString(),
  });
  allNotes[conversationId] = thread;
  textarea.value = "";
  renderThread();
}

async function saveNotes() {
  const thread = allNotes[conversationId] || { subject: currentSubject, notes: [] };
  thread.subject = currentSubject;
  thread.assignedTo = document.getElementById("assignedTo").value;
  thread.status = document.getElementById("status2").value;
  allNotes[conversationId] = thread;

  setStatus("Saving…");
  try {
    const token = await getToken();
    const resp = await fetch(graphFileUrl(), {
      method: "PUT",
      headers: {
        Authorization: `Bearer ${token}`,
        "Content-Type": "application/json",
      },
      body: JSON.stringify(allNotes, null, 2),
    });
    if (!resp.ok) throw new Error(`Graph returned ${resp.status}`);
    setStatus("");
    document.getElementById("savedAt").textContent = "Saved " + new Date().toLocaleTimeString();
  } catch (err) {
    setStatus("Couldn't save: " + err.message);
  }
}

function setStatus(msg) {
  const el = document.getElementById("status");
  if (!msg) {
    el.classList.add("hidden");
    return;
  }
  el.textContent = msg;
  el.classList.remove("hidden");
}

function escapeHtml(str) {
  const div = document.createElement("div");
  div.textContent = str;
  return div.innerHTML;
}
