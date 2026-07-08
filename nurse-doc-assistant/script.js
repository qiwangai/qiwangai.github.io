const docType = document.querySelector("#docType");
const department = document.querySelector("#department");
const notes = document.querySelector("#notes");
const generateBtn = document.querySelector("#generateBtn");
const demoType = document.querySelector("#demoType");
const preview = document.querySelector("#documentPreview");

const templates = {
  "护理总结": {
    titleSuffix: "护理总结",
    sectionOne: "一、工作概况",
    sectionTwo: "二、重点问题",
    sectionThree: "三、下月计划",
    plan: "完善重点风险登记表，组织专项培训，并由责任组长每周复盘整改闭环。",
  },
  "护理计划": {
    titleSuffix: "护理计划",
    sectionOne: "一、护理评估",
    sectionTwo: "二、护理目标",
    sectionThree: "三、护理措施",
    plan: "持续观察生命体征、疼痛、管路、皮肤和用药反应，异常情况及时上报并记录。",
  },
  "交班记录": {
    titleSuffix: "交班记录",
    sectionOne: "一、班次概况",
    sectionTwo: "二、重点交接",
    sectionThree: "三、待完成事项",
    plan: "接班人员优先复核重点患者风险、医嘱执行、检查安排和未完成护理记录。",
  },
  "质控整改报告": {
    titleSuffix: "质控整改报告",
    sectionOne: "一、质控概况",
    sectionTwo: "二、原因分析",
    sectionThree: "三、整改措施",
    plan: "建立问题清单，明确责任人、完成时限和复查方式，形成持续改进闭环。",
  },
};

function escapeHtml(value) {
  return String(value)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
}

function extractNumbers(text) {
  const matches = text.match(/\d+\s*(例|名|人|次|%)/g);
  return matches ? [...new Set(matches)] : ["待补充"];
}

function renderPreview() {
  const type = docType.value;
  const dept = department.value;
  const noteText = notes.value.trim() || "请补充护理工作要点、数据、风险和整改要求。";
  const numbers = extractNumbers(noteText);
  const template = templates[type];
  demoType.textContent = type;

  preview.innerHTML = `
    <header>
      <p>Document Preview</p>
      <h2>${escapeHtml(dept)}${escapeHtml(template.titleSuffix)}</h2>
    </header>
    <div class="meta">
      <span>科室：${escapeHtml(dept)}</span>
      <span>类型：${escapeHtml(type)}</span>
      <span>状态：待审核</span>
    </div>
    <section>
      <h3>${template.sectionOne}</h3>
      <p>${escapeHtml(dept)}围绕护理安全、服务质量和流程改进开展相关工作。已提供信息：${escapeHtml(noteText)}</p>
    </section>
    <section>
      <h3>${template.sectionTwo}</h3>
      <ul>
        <li>关键数据：${numbers.map(escapeHtml).join("、")}。</li>
        <li>需要继续强化风险识别、交接核查和记录完整性。</li>
        <li>涉及患者信息时应先脱敏，再进入正式文书流程。</li>
      </ul>
    </section>
    <section>
      <h3>${template.sectionThree}</h3>
      <p>${escapeHtml(template.plan)}</p>
    </section>
  `;
}

docType.addEventListener("change", renderPreview);
department.addEventListener("change", renderPreview);
generateBtn.addEventListener("click", renderPreview);

renderPreview();

