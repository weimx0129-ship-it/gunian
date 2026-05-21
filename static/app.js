const form = document.querySelector("#compareForm");
const fileA = document.querySelector("#fileA");
const fileB = document.querySelector("#fileB");
const nameA = document.querySelector("#nameA");
const nameB = document.querySelector("#nameB");
const compareBtn = document.querySelector("#compareBtn");
const statusEl = document.querySelector("#status");
const reportFrame = document.querySelector("#reportFrame");
const openReport = document.querySelector("#openReport");
const metrics = document.querySelector("#metrics");
const changes = document.querySelector("#changes");
const highRisk = document.querySelector("#highRisk");
const mediumRisk = document.querySelector("#mediumRisk");
const mode = document.querySelector("#mode");

function updateName(input, target) {
  target.textContent = input.files[0]?.name || "选择文件";
}

fileA.addEventListener("change", () => updateName(fileA, nameA));
fileB.addEventListener("change", () => updateName(fileB, nameB));

compareBtn.addEventListener("click", async () => {
  if (!fileA.files[0] || !fileB.files[0]) {
    statusEl.textContent = "请先上传两个文件。";
    return;
  }

  const body = new FormData(form);
  compareBtn.disabled = true;
  statusEl.textContent = "正在上传并生成报告...";
  openReport.classList.remove("ready");

  try {
    const response = await fetch("/compare", {
      method: "POST",
      body,
    });
    const result = await response.json();
    if (!response.ok || !result.ok) {
      throw new Error(result.error || "生成报告失败");
    }

    const reportUrl = `${result.reportUrl}?t=${Date.now()}`;
    reportFrame.src = reportUrl;
    openReport.href = reportUrl;
    openReport.classList.add("ready");
    document.body.classList.add("has-report");

    changes.textContent = result.summary.changes;
    highRisk.textContent = result.summary.highRisk;
    mediumRisk.textContent = result.summary.mediumRisk;
    mode.textContent = result.summary.mode;
    metrics.hidden = false;
    statusEl.textContent = "报告已生成。";
  } catch (error) {
    statusEl.textContent = error.message;
  } finally {
    compareBtn.disabled = false;
  }
});
