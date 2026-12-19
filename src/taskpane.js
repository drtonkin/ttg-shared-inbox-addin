/* global Office, msal, APP_CONFIG */

const GRAPH_SCOPES = ["Sites.ReadWrite.All"];
const LAST_READ_KEY = "sharedInboxLastRead";
let msalInstance;
let account;
let conversationId;
let currentSubject;
let allThreads = {}; // { [conversationId]: { subject, messages: [{author, authorName, text, ts}] } }

// Per-device "have I seen this thread's latest message" tracking, kept out of
// the shared Graph file so marking something read never triggers a write
// that could collide with someone else's in-flight message.
function getLastReadMap() {
  try {
    return JSON.parse(localStorage.getItem(LAST_READ_KEY) || "{}");
  } catch (err) {
    return {};
  }
}

function getLastRead(convId) {
  return getLastReadMap()[convId] || null;
}

function setLastRead(convId, ts) {
  const map = getLastReadMap();
  map[convId] = ts;
  localStorage.setItem(LAST_READ_KEY, JSON.stringify(map));
}

function loadCurrentItem() {
  conversationId = Office.context.mailbox.item.conversationId;
  currentSubject = Office.context.mailbox.item.subject || "(no subject)";
  document.getElementById("subjectLine").textContent = currentSubject;
}

Office.onReady(() => {
  loadCurrentItem();

  // When the pane is pinned, Outlook keeps it open across emails and fires
  // ItemChanged instead of reloading the pane — swap in the new thread.
  Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, () => {
    loadCurrentItem();
    if (account) {
      loadThreads();
    }
  });

  msalInstance = new msal.PublicClientApplication({
    auth: {
      clientId: APP_CONFIG.clientId,
      authority: `https://login.microsoftonline.com/${APP_CONFIG.tenantId}`,
      redirectUri: window.location.origin + window.location.pathname,
    },
    cache: {
      // Outlook tears down and reloads the task pane on every email switch;
      // sessionStorage wouldn't survive that, so sign-in would be lost each time.
      cacheLocation: "localStorage",
      storeAuthStateInCookie: false,
    },
  });

  const accounts = msalInstance.getAllAccounts();
  if (accounts.length > 0) {
    account = accounts[0];
    showSignedIn();
    loadThreads();
  } else {
    showSignedOut();
  }

  document.getElementById("signInBtn").addEventListener("click", signIn);
  document.getElementById("sendBtn").addEventListener("click", sendMessage);
  document.getElementById("refreshBtn").addEventListener("click", loadThreads);
  document.getElementById("newMessage").addEventListener("keydown", (e) => {
    if (e.key === "Enter" && !e.shiftKey) {
      e.preventDefault();
      sendMessage();
    }
  });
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
    await loadThreads();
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

async function loadThreads() {
  setStatus("Loading…");
  try {
    const token = await getToken();
    const resp = await fetch(graphFileUrl(), {
      headers: { Authorization: `Bearer ${token}` },
    });

    if (resp.status === 404) {
      allThreads = {};
    } else if (resp.ok) {
      allThreads = await resp.json();
    } else {
      throw new Error(`Graph returned ${resp.status}`);
    }
    renderChat();
    setStatus("");
  } catch (err) {
    setStatus("Couldn't load: " + err.message);
  }
}

function currentThread() {
  return allThreads[conversationId] || { subject: currentSubject, messages: [] };
}

function renderChat() {
  const thread = currentThread();
  const me = account && account.username;
  const lastRead = getLastRead(conversationId);

  const list = document.getElementById("chatList");
  list.innerHTML = "";
  let unreadCount = 0;
  let latestTs = null;

  (thread.messages || []).forEach((m) => {
    const isMine = m.author === me;
    const isUnread = !isMine && (!lastRead || m.ts > lastRead);
    if (isUnread) unreadCount++;
    if (!latestTs || m.ts > latestTs) latestTs = m.ts;

    const div = document.createElement("div");
    div.className = "bubble " + (isMine ? "mine" : "theirs") + (isUnread ? " unread" : "");
    const when = new Date(m.ts).toLocaleString();
    const newBadge = isUnread ? '<span class="badge-new">NEW</span>' : "";
    div.innerHTML = `<div class="meta">${escapeHtml(m.authorName || m.author)} — ${when}${newBadge}</div>${escapeHtml(m.text)}`;
    list.appendChild(div);
  });
  list.scrollTop = list.scrollHeight;

  const banner = document.getElementById("unreadBanner");
  if (unreadCount > 0) {
    banner.textContent = unreadCount === 1 ? "1 new message" : `${unreadCount} new messages`;
    banner.classList.remove("hidden");
  } else {
    banner.classList.add("hidden");
  }

  // Now that unread ones have been shown highlighted once, mark the thread
  // caught-up so the same messages don't light up again next time it's opened.
  if (latestTs) setLastRead(conversationId, latestTs);
}

async function sendMessage() {
  const textarea = document.getElementById("newMessage");
  const text = textarea.value.trim();
  if (!text) return;

  const thread = currentThread();
  thread.subject = currentSubject;
  thread.messages = thread.messages || [];
  thread.messages.push({
    author: account && account.username ? account.username : "unknown",
    authorName: account && account.name ? account.name : "Unknown",
    text,
    ts: new Date().toISOString(),
  });
  allThreads[conversationId] = thread;
  textarea.value = "";
  renderChat();
  await saveThreads();
}

async function saveThreads() {
  setStatus("Sending…");
  try {
    const token = await getToken();
    const resp = await fetch(graphFileUrl(), {
      method: "PUT",
      headers: {
        Authorization: `Bearer ${token}`,
        "Content-Type": "application/json",
      },
      body: JSON.stringify(allThreads, null, 2),
    });
    if (!resp.ok) throw new Error(`Graph returned ${resp.status}`);
    setStatus("");
    document.getElementById("savedAt").textContent = "Last sent " + new Date().toLocaleTimeString();
  } catch (err) {
    setStatus("Couldn't send: " + err.message);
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
