const state = {
  context: "",
  chats: [],
  user: null,
  analysis: { summary: "", pending: [], followUps: [] },
  messages: []
};

const els = {
  openaiKey: document.querySelector("#openai-key"),
  teamsToken: document.querySelector("#teams-token"),
  chatLimit: document.querySelector("#chat-limit"),
  messageLimit: document.querySelector("#message-limit"),
  syncButton: document.querySelector("#sync-button"),
  analyzeButton: document.querySelector("#analyze-button"),
  refreshModels: document.querySelector("#refresh-models"),
  modelSelect: document.querySelector("#model-select"),
  syncStatus: document.querySelector("#sync-status"),
  chatCount: document.querySelector("#chat-count"),
  chatList: document.querySelector("#chat-list"),
  summaryText: document.querySelector("#summary-text"),
  pendingCount: document.querySelector("#pending-count"),
  pendingList: document.querySelector("#pending-list"),
  messages: document.querySelector("#messages"),
  chatForm: document.querySelector("#chat-form"),
  chatInput: document.querySelector("#chat-input"),
  pendingTemplate: document.querySelector("#pending-template")
};

function apiHeaders() {
  const headers = { "content-type": "application/json" };
  if (els.openaiKey.value.trim()) {
    headers["x-openai-api-key"] = els.openaiKey.value.trim();
  }
  return headers;
}

async function postJson(path, payload = {}) {
  const response = await fetch(path, {
    method: "POST",
    headers: apiHeaders(),
    body: JSON.stringify(payload)
  });
  const data = await response.json();
  if (!response.ok || data.error) {
    throw new Error(data.error || data.details || "Request failed");
  }
  return data;
}

function setBusy(element, busy, label) {
  element.classList.toggle("is-busy", busy);
  element.disabled = busy;
  if (label) element.textContent = label;
}

function addMessage(role, content) {
  state.messages.push({ role, content });
  const wrapper = document.createElement("div");
  wrapper.className = `message ${role}`;
  const bubble = document.createElement("div");
  bubble.className = "bubble";
  bubble.textContent = content;
  wrapper.append(bubble);
  els.messages.append(wrapper);
  els.messages.scrollTop = els.messages.scrollHeight;
}

function renderChats() {
  els.chatCount.textContent = String(state.chats.length);
  els.chatList.innerHTML = "";

  if (!state.chats.length) {
    const empty = document.createElement("p");
    empty.className = "muted";
    empty.textContent = "No chats synced yet.";
    els.chatList.append(empty);
    return;
  }

  for (const chat of state.chats) {
    const item = document.createElement("article");
    item.className = "chat-item";
    const title = document.createElement("strong");
    title.textContent = chat.title || "Teams chat";
    const meta = document.createElement("p");
    meta.textContent = `${chat.messages?.length || 0} messages - ${chat.lastUpdatedDateTime || "No date"}`;
    item.append(title, meta);
    els.chatList.append(item);
  }
}

function renderAnalysis() {
  els.summaryText.textContent =
    state.analysis.summary || "Run analysis to get a concise briefing from your Teams context.";
  const pending = Array.isArray(state.analysis.pending) ? state.analysis.pending : [];
  els.pendingCount.textContent = String(pending.length);
  els.pendingList.innerHTML = "";

  if (!pending.length) {
    const empty = document.createElement("li");
    empty.innerHTML = "<div></div><div><strong>No pending items found</strong><p>Try syncing more chats or messages.</p></div>";
    els.pendingList.append(empty);
    return;
  }

  for (const item of pending) {
    const row = els.pendingTemplate.content.firstElementChild.cloneNode(true);
    row.querySelector("strong").textContent = item.title || "Follow up";
    row.querySelector("p").textContent = item.evidence || item.source || "No evidence supplied.";
    row.querySelector("small").textContent = [item.source, item.due ? `Due: ${item.due}` : ""]
      .filter(Boolean)
      .join(" - ");
    row.querySelector("button").addEventListener("click", () => {
      row.classList.toggle("is-done");
    });
    els.pendingList.append(row);
  }
}

async function refreshModels() {
  setBusy(els.refreshModels, true, "...");
  try {
    const data = await postJson("/api/models");
    const preferred = localStorage.getItem("teams-agent-model");
    els.modelSelect.innerHTML = "";
    for (const model of data.models || []) {
      const option = document.createElement("option");
      option.value = model;
      option.textContent = model;
      els.modelSelect.append(option);
    }
    if (preferred && [...els.modelSelect.options].some((option) => option.value === preferred)) {
      els.modelSelect.value = preferred;
    } else if ([...els.modelSelect.options].some((option) => option.value === "gpt-4.1-mini")) {
      els.modelSelect.value = "gpt-4.1-mini";
    }
  } catch (error) {
    addMessage("assistant", `I could not load models: ${error.message}`);
  } finally {
    setBusy(els.refreshModels, false, "R");
  }
}

async function syncTeams() {
  const original = els.syncButton.textContent;
  setBusy(els.syncButton, true, "Syncing...");
  els.syncStatus.textContent = "Syncing";
  try {
    const data = await postJson("/api/teams/sync", {
      teamsAccessToken: els.teamsToken.value.trim(),
      chatLimit: Number(els.chatLimit.value || 15),
      messagesPerChat: Number(els.messageLimit.value || 25)
    });
    state.context = data.context;
    state.chats = data.chats || [];
    state.user = data.user;
    els.syncStatus.textContent = "Synced";
    renderChats();
    addMessage(
      "assistant",
      `Synced ${state.chats.length} Teams chats for ${state.user?.displayName || "you"}. Run analysis when you're ready.`
    );
  } catch (error) {
    els.syncStatus.textContent = "Error";
    addMessage("assistant", `Teams sync failed: ${error.message}`);
  } finally {
    setBusy(els.syncButton, false, original);
  }
}

async function analyzePending() {
  const original = els.analyzeButton.textContent;
  setBusy(els.analyzeButton, true, "Analyzing...");
  try {
    const data = await postJson("/api/analyze", {
      model: els.modelSelect.value,
      context: state.context
    });
    state.analysis = data.analysis || {};
    renderAnalysis();
    addMessage("assistant", "I updated the summary and pending-items list from the synced Teams context.");
  } catch (error) {
    addMessage("assistant", `Analysis failed: ${error.message}`);
  } finally {
    setBusy(els.analyzeButton, false, original);
  }
}

async function sendChat(event) {
  event.preventDefault();
  const prompt = els.chatInput.value.trim();
  if (!prompt) return;

  els.chatInput.value = "";
  addMessage("user", prompt);
  setBusy(els.chatForm, true);

  try {
    const data = await postJson("/api/agent", {
      model: els.modelSelect.value,
      context: state.context,
      analysis: state.analysis,
      messages: state.messages
    });
    addMessage("assistant", data.reply || "I did not get a response.");
  } catch (error) {
    addMessage("assistant", `Chat failed: ${error.message}`);
  } finally {
    setBusy(els.chatForm, false);
    els.chatInput.focus();
  }
}

els.syncButton.addEventListener("click", syncTeams);
els.analyzeButton.addEventListener("click", analyzePending);
els.refreshModels.addEventListener("click", refreshModels);
els.chatForm.addEventListener("submit", sendChat);
els.modelSelect.addEventListener("change", () => {
  localStorage.setItem("teams-agent-model", els.modelSelect.value);
});

renderChats();
renderAnalysis();
refreshModels();
