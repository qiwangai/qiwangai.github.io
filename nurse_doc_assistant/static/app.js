const loginPanel = document.querySelector("#loginPanel");
const appPanel = document.querySelector("#appPanel");
const loginForm = document.querySelector("#loginForm");
const chatForm = document.querySelector("#chatForm");
const messagesEl = document.querySelector("#messages");
const messageInput = document.querySelector("#messageInput");
const preview = document.querySelector("#preview");
const previewTitle = document.querySelector("#previewTitle");
const docxBtn = document.querySelector("#docxBtn");
const pdfBtn = document.querySelector("#pdfBtn");
const userLabel = document.querySelector("#userLabel");
const deptLabel = document.querySelector("#deptLabel");

let sessionId = "";
let currentDraft = null;

function addMessage(role, content) {
  const item = document.createElement("div");
  item.className = `message ${role}`;
  item.textContent = content;
  messagesEl.appendChild(item);
  messagesEl.scrollTop = messagesEl.scrollHeight;
}

function escapeHtml(value) {
  return String(value ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
}

function renderDraft(draft) {
  currentDraft = draft;
  preview.classList.remove("empty");
  previewTitle.textContent = draft.title || "护理文书草稿";
  docxBtn.disabled = false;
  pdfBtn.disabled = false;

  const sections = (draft.sections || [])
    .map((section) => {
      const bullets = (section.bullets || []).map((item) => `<li>${escapeHtml(item)}</li>`).join("");
      return `
        <section>
          <h3>${escapeHtml(section.title)}</h3>
          <p>${escapeHtml(section.content)}</p>
          ${bullets ? `<ul>${bullets}</ul>` : ""}
        </section>
      `;
    })
    .join("");

  const actions = (draft.action_items || [])
    .map(
      (item) => `
        <tr>
          <td>${escapeHtml(item.task)}</td>
          <td>${escapeHtml(item.owner)}</td>
          <td>${escapeHtml(item.deadline)}</td>
        </tr>
      `
    )
    .join("");

  preview.innerHTML = `
    <h1 class="doc-title">${escapeHtml(draft.title)}</h1>
    <div class="meta-grid">
      <div><span>文书类型</span><strong>${escapeHtml(draft.doc_type)}</strong></div>
      <div><span>科室</span><strong>${escapeHtml(draft.department)}</strong></div>
      <div><span>撰写人</span><strong>${escapeHtml(draft.author)}</strong></div>
      <div><span>日期</span><strong>${escapeHtml(draft.date)}</strong></div>
    </div>
    <p class="summary">${escapeHtml(draft.summary)}</p>
    ${sections}
    ${
      actions
        ? `<h3>后续行动</h3><table class="actions-table"><thead><tr><th>任务</th><th>负责人</th><th>期限</th></tr></thead><tbody>${actions}</tbody></table>`
        : ""
    }
    ${
      draft.risks && draft.risks.length
        ? `<p class="risk-note">注意事项：${draft.risks.map(escapeHtml).join("；")}</p>`
        : ""
    }
  `;
}

async function postJson(url, payload) {
  const response = await fetch(url, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });
  const data = await response.json();
  if (!response.ok) {
    throw new Error(data.error || "请求失败");
  }
  return data;
}

loginForm.addEventListener("submit", async (event) => {
  event.preventDefault();
  const name = document.querySelector("#nameInput").value.trim();
  const department = document.querySelector("#departmentInput").value;
  const data = await postJson("/api/login", { name, department });
  sessionId = data.session_id;
  userLabel.textContent = name || "护士";
  deptLabel.textContent = department;
  loginPanel.classList.add("hidden");
  appPanel.classList.remove("hidden");
  addMessage("assistant", "请告诉我你要生成哪类文书，以及关键数据、重点事件、存在问题和希望写入的整改措施。");
});

chatForm.addEventListener("submit", async (event) => {
  event.preventDefault();
  const message = messageInput.value.trim();
  if (!message) return;
  addMessage("user", message);
  messageInput.value = "";
  chatForm.querySelector("button").disabled = true;
  try {
    const data = await postJson("/api/chat", { session_id: sessionId, message });
    addMessage("assistant", data.message);
    renderDraft(data.draft);
  } catch (error) {
    addMessage("assistant", error.message);
  } finally {
    chatForm.querySelector("button").disabled = false;
    messageInput.focus();
  }
});

document.querySelectorAll("[data-prompt]").forEach((button) => {
  button.addEventListener("click", () => {
    messageInput.value = button.dataset.prompt;
    messageInput.focus();
  });
});

async function exportDraft(type) {
  if (!currentDraft) return;
  const button = type === "pdf" ? pdfBtn : docxBtn;
  button.disabled = true;
  try {
    const data = await postJson("/api/export", { session_id: sessionId, type });
    const link = document.createElement("a");
    link.href = data.url;
    link.download = data.filename;
    document.body.appendChild(link);
    link.click();
    link.remove();
    addMessage("assistant", `已生成文件：${data.filename}`);
  } catch (error) {
    addMessage("assistant", error.message);
  } finally {
    button.disabled = false;
  }
}

docxBtn.addEventListener("click", () => exportDraft("docx"));
pdfBtn.addEventListener("click", () => exportDraft("pdf"));

