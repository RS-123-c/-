const pieDom = document.getElementById("carbonPie");
const weatherTbody = document.getElementById("weatherTbody");
const chatWindow = document.getElementById("chatWindow");
const chatForm = document.getElementById("chatForm");
const chatInput = document.getElementById("chatInput");
const adviceText = document.getElementById("adviceText");
const artifactPanel = document.getElementById("artifactPanel");
const quickButtons = document.querySelectorAll(".quick-btn");
const memoryPanel = document.getElementById("memoryPanel");
const memoryEnabled = document.getElementById("memoryEnabled");
const clearMemoryBtn = document.getElementById("clearMemoryBtn");

const pieChart = echarts.init(pieDom);

const fallbackConsumption = {
  labels: ["电视", "洗衣机", "空调", "其他"],
  values: [120.4, 82.2, 438.8, 155.1],
};

const fallbackWeatherRows = [
  { time: "2020-05-01 00:00", weather: "多云", temp: "27.0", humidity: "76%", windDir: "南风", windPower: "2级" },
  { time: "2020-05-02 12:00", weather: "晴", temp: "30.3", humidity: "63%", windDir: "东南风", windPower: "2级" },
  { time: "2020-05-05 16:00", weather: "阵雨", temp: "29.1", humidity: "84%", windDir: "西南风", windPower: "3级" },
  { time: "2020-05-08 09:00", weather: "多云", temp: "28.4", humidity: "71%", windDir: "东风", windPower: "2级" },
  { time: "2020-05-12 14:00", weather: "晴", temp: "32.0", humidity: "58%", windDir: "南风", windPower: "3级" },
];

const MEMORY_KEY = "szu_agent_short_memory_v1";
const MEMORY_LIMIT = 6;
const SESSION_KEY = "szu_agent_session_id_v1";

function getOrCreateSessionId() {
  const existing = localStorage.getItem(SESSION_KEY);
  if (existing) return existing;
  const sid = `s${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`;
  localStorage.setItem(SESSION_KEY, sid);
  return sid;
}

const sessionId = getOrCreateSessionId();

function loadMemoryState() {
  try {
    const raw = localStorage.getItem(MEMORY_KEY);
    if (!raw) return { enabled: true, turns: [] };
    const obj = JSON.parse(raw);
    return {
      enabled: obj?.enabled !== false,
      turns: Array.isArray(obj?.turns) ? obj.turns.slice(-MEMORY_LIMIT) : [],
    };
  } catch {
    return { enabled: true, turns: [] };
  }
}

let memoryState = loadMemoryState();

function saveMemoryState() {
  localStorage.setItem(MEMORY_KEY, JSON.stringify(memoryState));
}

function renderMemoryPanel() {
  if (!memoryState.turns.length) {
    memoryPanel.innerHTML = "<div>暂无记忆。</div>";
    return;
  }
  memoryPanel.innerHTML = memoryState.turns
    .slice()
    .reverse()
    .map(
      (x, i) =>
        `<div class="artifact-item"><strong>#${memoryState.turns.length - i}</strong> <code>${x.user}</code><br/>↳ ${x.summary}</div>`
    )
    .join("");
}

function renderPie(values = fallbackConsumption) {
  const seriesData = values.labels.map((name, idx) => ({
    name,
    value: values.values[idx] ?? 0,
  }));

  pieChart.setOption({
    backgroundColor: "transparent",
    tooltip: { trigger: "item", formatter: "{b}: {c} kWh ({d}%)" },
    legend: { bottom: 0, textStyle: { color: "#dbeeff" } },
    series: [
      {
        type: "pie",
        radius: ["36%", "66%"],
        center: ["50%", "44%"],
        avoidLabelOverlap: true,
        itemStyle: { borderColor: "rgba(8,20,38,0.85)", borderWidth: 2 },
        label: { color: "#ecf6ff", formatter: "{b}\n{d}%" },
        data: seriesData,
      },
    ],
  });
}

function renderWeatherTable(rows = fallbackWeatherRows) {
  weatherTbody.innerHTML = rows
    .map(
      (row) => `<tr>
        <td>${row.time ?? "-"}</td>
        <td>${row.weather ?? "-"}</td>
        <td>${row.temp ?? "-"}</td>
        <td>${row.humidity ?? "-"}</td>
        <td>${row.windDir ?? "-"}</td>
        <td>${row.windPower ?? "-"}</td>
      </tr>`
    )
    .join("");
}

function pushMessage(role, content) {
  const item = document.createElement("div");
  item.className = `msg ${role}`;
  item.innerHTML = `
    <div class="role">${role}</div>
    <div class="bubble">${content}</div>
  `;
  chatWindow.appendChild(item);
  chatWindow.scrollTop = chatWindow.scrollHeight;
}

function extractAdvice(payload, fallback = "已收到请求，暂未提取到建议文本。") {
  if (!payload || typeof payload !== "object") return fallback;
  return (
    payload?.structured_result?.advice_text ||
    payload?.structured_result?.advice_markdown ||
    payload?.assistant_text ||
    payload?.result ||
    fallback
  );
}

function applyScene1Data(payload) {
  const breakdown = payload?.structured_result?.visualization?.power_breakdown || [];
  if (Array.isArray(breakdown) && breakdown.length) {
    const labels = breakdown.map((x) => x.name ?? "-");
    const values = breakdown.map((x) => Number(x.value ?? 0));
    renderPie({ labels, values });
  }
}

function applyScene2Data(payload) {
  const rows = payload?.structured_result?.visualization?.weather_table || [];
  if (Array.isArray(rows) && rows.length) {
    renderWeatherTable(rows);
  }
}

function renderArtifacts(payload) {
  const sr = payload?.structured_result || {};
  const items = [];

  const reportPath = sr?.report_docx_path || sr?.carbon_docx_path;
  if (reportPath) items.push(`报告文件：<code>${reportPath}</code>`);

  const chartPaths = sr?.chart_paths || [];
  if (Array.isArray(chartPaths) && chartPaths.length) {
    chartPaths.forEach((p, idx) => items.push(`图表 ${idx + 1}：<code>${p}</code>`));
  }

  if (sr?.query_result) {
    const q = sr.query_result;
    items.push(
      `查询结果：<code>${q.period_start}</code> ~ <code>${q.period_end}</code>，` +
        `空调用电总量 ${q.airconditioner_kwh_total ?? "-"} kWh，记录 ${q.n_rows ?? "-"} 条`
    );
  }

  if (!items.length) {
    artifactPanel.innerHTML = "<div>暂无执行产物。</div>";
    return;
  }
  artifactPanel.innerHTML = items.map((x) => `<div class="artifact-item">${x}</div>`).join("");
}

function summarizeTurn(userText, payload) {
  const sr = payload?.structured_result || {};
  const scene = sr?.scene || "unknown";
  const reportPath = sr?.report_docx_path || sr?.carbon_docx_path || "";
  const chartCount = Array.isArray(sr?.chart_paths) ? sr.chart_paths.length : 0;
  const queryRows = sr?.query_result?.n_rows;
  const parts = [`scene=${scene}`];
  if (chartCount) parts.push(`charts=${chartCount}`);
  if (queryRows) parts.push(`rows=${queryRows}`);
  if (reportPath) parts.push(`docx=${reportPath}`);
  return {
    user: userText.slice(0, 80),
    summary: parts.join(" | "),
  };
}

function buildPromptWithMemory(text) {
  if (!memoryState.enabled || !memoryState.turns.length) return text;
  const t = (text || "").trim().toLowerCase();
  const smalltalk = ["你好", "您好", "hi", "hello", "在吗", "谢谢", "再见"];
  if (smalltalk.some((k) => t.includes(k))) return text;
  const context = memoryState.turns
    .slice(-MEMORY_LIMIT)
    .map((x, idx) => `${idx + 1}. 用户:${x.user}；结果:${x.summary}`)
    .join("\n");
  return `【短期记忆上下文】\n${context}\n\n【当前请求】\n${text}`;
}

async function runAgent(userInput) {
  const response = await fetch("/agent/run", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ user_input: userInput, session_id: sessionId }),
  });
  if (!response.ok) throw new Error(`HTTP ${response.status}`);
  return response.json();
}

async function submitPrompt(rawText) {
  const text = (rawText || "").trim();
  if (!text) return;

  pushMessage("user", text);
  chatInput.value = "";
  pushMessage("assistant", "正在调用 Agent，请稍候...");

  try {
    const sendText = buildPromptWithMemory(text);
    const data = await runAgent(sendText);
    const assistantReply = data?.assistant_text || "任务已执行完成。";
    chatWindow.lastElementChild?.querySelector(".bubble")?.replaceChildren(assistantReply);

    adviceText.textContent = extractAdvice(data);
    applyScene1Data(data);
    applyScene2Data(data);
    renderArtifacts(data);
    memoryState.turns.push(summarizeTurn(text, data));
    memoryState.turns = memoryState.turns.slice(-MEMORY_LIMIT);
    saveMemoryState();
    renderMemoryPanel();
  } catch (err) {
    const msg = `调用失败，已展示示例数据。错误：${err.message}`;
    chatWindow.lastElementChild?.querySelector(".bubble")?.replaceChildren(msg);
    adviceText.textContent = "建议生成失败，请检查后端服务是否已启动（demo.py / 8000端口）。";
    artifactPanel.innerHTML = "<div>调用失败，暂无产物路径。</div>";
    renderPie();
    renderWeatherTable();
  }
}

chatForm.addEventListener("submit", async (event) => {
  event.preventDefault();
  await submitPrompt(chatInput.value);
});

quickButtons.forEach((btn) => {
  btn.addEventListener("click", async () => {
    const prompt = btn.dataset.prompt || "";
    await submitPrompt(prompt);
  });
});

memoryEnabled.checked = memoryState.enabled;
memoryEnabled.addEventListener("change", () => {
  memoryState.enabled = memoryEnabled.checked;
  saveMemoryState();
});

clearMemoryBtn.addEventListener("click", () => {
  memoryState.turns = [];
  saveMemoryState();
  renderMemoryPanel();
});

window.addEventListener("resize", () => pieChart.resize());

renderPie();
renderWeatherTable();
renderMemoryPanel();
