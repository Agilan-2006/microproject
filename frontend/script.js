let role = "";
let globalAnalytics = [];
let chartInstance = null;

// ================= LOAD =================
window.onload = function () {
  const savedData = localStorage.getItem("analyticsData");

  if (savedData) {
    globalAnalytics = JSON.parse(savedData);
    displayResults(globalAnalytics);
    renderChart(globalAnalytics);
  }
};

// ================= LOGIN / LOGOUT =================
function login() {
  const roleSel = document.getElementById("role").value;
  const user = document.getElementById("username").value;
  const pass = document.getElementById("password").value;

  if (roleSel === "admin" && user === "admin" && pass === "admin123") {
    role = "admin";
  } else if (
    roleSel === "faculty" &&
    user === "faculty" &&
    pass === "faculty123"
  ) {
    role = "faculty";
  } else {
    alert("INVALID CREDENTIALS");
    return;
  }

  document.getElementById("loginSection").style.display = "none";
  document.getElementById("mainApp").style.display = "block";

  if (role === "faculty") {
    document.getElementById("uploadSection").style.display = "none";
  }
}

function logout() {
  role = "";
  document.getElementById("mainApp").style.display = "none";
  document.getElementById("loginSection").style.display = "block";
  document.getElementById("username").value = "";
  document.getElementById("password").value = "";
  document.getElementById("aiResponse").innerHTML = "";
}

// ================= UPLOAD =================
async function uploadExcel() {
  if (role !== "admin") {
    alert("SYS_ERROR: ONLY ADMIN CAN UPLOAD");
    return;
  }

  const file = document.getElementById("fileInput").files[0];
  const loader = document.getElementById("loader");

  if (!file) return alert("SYS_ERROR: SELECT FILE");

  loader.classList.remove("hidden");

  const reader = new FileReader();

  reader.onload = async function (e) {
    const data = new Uint8Array(e.target.result);

    const workbook = XLSX.read(data, { type: "array" });
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    const jsonData = XLSX.utils.sheet_to_json(sheet);

    const analytics = jsonData.map((s) => {
      const CO1 = s.Internal_Test;
      const CO2 = s.Assignment;
      const CO3 = s.Lab;
      const CO4 = s.End_Sem;

      const PO1 = (CO1 + CO2) / 2;
      const PO2 = (CO3 + CO4) / 2;
      const PSO1 = (CO1 + CO2 + CO3 + CO4) / 4;

      return { ...s, CO1, CO2, CO3, CO4, PO1, PO2, PSO1 };
    });

    globalAnalytics = analytics;

    // SAVE LOCAL
    localStorage.setItem("analyticsData", JSON.stringify(analytics));

    // 🔥 SEND TO AWS
    const ndjson = jsonData.map((obj) => JSON.stringify(obj)).join("\n");

    try {
      await fetch(
        "https://cy1hn06hc1.execute-api.us-east-1.amazonaws.com/prod/upload",
        {
          method: "POST",
          headers: { "Content-Type": "text/plain" },
          body: ndjson,
        },
      );

      console.log("SYS_LOG: UPLOADED TO AWS");
    } catch (err) {
      console.error("SYS_ERROR: AWS UPLOAD FAILED", err);
    }

    displayResults(analytics);
    renderChart(analytics);

    loader.classList.add("hidden");
  };

  reader.readAsArrayBuffer(file);
}

// ================= DISPLAY =================
function displayResults(data) {
  let html = `<table>
  <tr>
  <th>NAME</th><th>CO1</th><th>CO2</th><th>CO3</th><th>CO4</th>
  <th>PO1</th><th>PO2</th><th>PSO1</th>
  </tr>`;

  data.forEach((s) => {
    html += `<tr>
    <td>${s.Name}</td>
    <td>${s.CO1}</td>
    <td>${s.CO2}</td>
    <td>${s.CO3}</td>
    <td>${s.CO4}</td>
    <td>${s.PO1.toFixed(2)}</td>
    <td>${s.PO2.toFixed(2)}</td>
    <td>${s.PSO1.toFixed(2)}</td>
    </tr>`;
  });

  html += "</table>";
  document.getElementById("resultSection").innerHTML = html;
}

// ================= CHART =================
function renderChart(data) {
  if (!data || data.length === 0) return;
  const avg = (key) => data.reduce((s, d) => s + d[key], 0) / data.length;

  if (chartInstance) chartInstance.destroy();

  Chart.defaults.color = 'rgba(255, 255, 255, 0.8)';
  Chart.defaults.font.family = '-apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Helvetica, Arial, sans-serif';

  const averages = [avg("CO1"), avg("CO2"), avg("CO3"), avg("CO4")];
  const minAvg = Math.min(...averages);
  
  // Highlight weakest in a soft translucent glass pink/red, others in soft white
  const bgColors = averages.map(val => val === minAvg ? 'rgba(255, 80, 120, 0.7)' : 'rgba(255, 255, 255, 0.3)');
  const borderColors = averages.map(val => val === minAvg ? 'rgba(255, 80, 120, 1)' : 'rgba(255, 255, 255, 0.8)');

  chartInstance = new Chart(document.getElementById("chartCanvas"), {
    type: "bar",
    data: {
      labels: ["CO1", "CO2", "CO3", "CO4"],
      datasets: [
        {
          label: "Avg Attainment",
          data: averages,
          backgroundColor: bgColors,
          borderWidth: 1,
          borderColor: borderColors,
          borderRadius: 8,
          borderSkipped: false
        },
      ],
    },
    options: { 
      plugins: { legend: { display: false } },
      scales: {
        y: {
          grid: { color: 'rgba(255, 255, 255, 0.1)', borderDash: [5, 5] },
          beginAtZero: true
        },
        x: {
          grid: { display: false }
        }
      }
    },
  });
}

// ================= CHAT =================
function askPreset(q) {
  const input = document.getElementById("aiQuestion");
  input.value = q;
  askAI();
}

function askAI() {
  const input = document.getElementById("aiQuestion");
  const originalQ = input.value;
  const q = originalQ.toLowerCase().trim();
  if (!q) return;

  let data = globalAnalytics;
  if (!data || !data.length) return addMessage("SYS_ERROR: UPLOAD DATA FIRST", "ai");

  addMessage(originalQ, "user");

  // ALWAYS CALCULATE
  data = data.map((s) => {
    const CO1 = s.CO1 ?? s.Internal_Test ?? 0;
    const CO2 = s.CO2 ?? s.Assignment ?? 0;
    const CO3 = s.CO3 ?? s.Lab ?? 0;
    const CO4 = s.CO4 ?? s.End_Sem ?? 0;

    return {
      ...s,
      CO1,
      CO2,
      CO3,
      CO4,
      PO1: (CO1 + CO2) / 2,
      PO2: (CO3 + CO4) / 2,
      PSO1: (CO1 + CO2 + CO3 + CO4) / 4,
    };
  });

  const avg = (k) => data.reduce((s, d) => s + d[k], 0) / data.length;

  const so = [...data].sort((a, b) => b.PSO1 - a.PSO1);
  const top = so[0];
  const low = so[so.length - 1];
  const avgPSO = avg("PSO1");

  const coAvgs = {
    CO1: avg("CO1"),
    CO2: avg("CO2"),
    CO3: avg("CO3"),
    CO4: avg("CO4"),
  };
  const weakestCO = Object.entries(coAvgs).sort((a, b) => a[1] - b[1])[0];
  const strongestCO = Object.entries(coAvgs).sort((a, b) => b[1] - a[1])[0];

  let ans = "SYS_PROMPT: UNRECOGNIZED QUERY. PLEASE REFINE.";

  // 🎯 📊 GENERAL PERFORMANCE
  if (q.includes("overall class performance") || q.includes("summary of student performance") || q.includes("overall attainment level")) {
    ans = `[SUMMARY]: Class average PSO is ${avgPSO.toFixed(2)}. ${avgPSO >= 70 ? 'Performance is solid overall.' : 'General performance indicates need for improvement.'}`;
  } else if (q.includes("is the class performing well")) {
    ans = avgPSO >= 70 ? "YES. The class average is above 70%." : "NO. The class average is below 70%, intervention advised.";
  } else if (q.includes("average pso")) {
    ans = `[DATA]: Average PSO score is ${avgPSO.toFixed(2)}`;
  }
  
  // 🥇 TOP / LOW STUDENTS
  else if (q.includes("top student") || q.includes("highest pso")) {
    ans = `[TOP]: ${top.Name} with PSO ${top.PSO1.toFixed(2)}`;
  } else if (q.includes("lowest performer")) {
    ans = `[BOTTOM]: ${low.Name} with PSO ${low.PSO1.toFixed(2)}`;
  } else if (q.includes("high achievers") || q.includes("distinction")) {
    const distinction = data.filter(s => s.PSO1 >= 75).map(s => s.Name).join(", ");
    ans = distinction ? `[DISTINCTION]: ${distinction}` : "[DATA]: No students achieved distinction (>75).";
  }
  
  // 🔴 WEAK / AT-RISK STUDENTS
  else if (q.includes("need improvement") || q.includes("weak students") || q.includes("at risk") || q.includes("below the attainment threshold") || q.includes("require intervention")) {
    const weak = data.filter(s => s.PSO1 < 60).map(s => s.Name).join(", ");
    ans = weak ? `[AT RISK] (PSO < 60): ${weak}` : "[DATA]: Zero students are below the 60 threshold.";
  }
  
  // 📘 CO ANALYSIS
  else if (q.includes("underperforming") && q.includes("co") || q.includes("needs improvement") && q.includes("co") || q.includes("weakest course outcome")) {
    ans = `[WEAK CO]: ${weakestCO[0]} with avg ${weakestCO[1].toFixed(2)}`;
  } else if (q.includes("highest attainment") && q.includes("co")) {
    ans = `[STRONG CO]: ${strongestCO[0]} with avg ${strongestCO[1].toFixed(2)}`;
  } else if (q.includes("compare co")) {
    ans = `[CO STATS]: CO1: ${coAvgs.CO1.toFixed(2)} | CO2: ${coAvgs.CO2.toFixed(2)} | CO3: ${coAvgs.CO3.toFixed(2)} | CO4: ${coAvgs.CO4.toFixed(2)}`;
  }

  // 📗 PO ANALYSIS
  else if (q.includes("po is stronger") || q.includes("better attainment") && q.includes("po")) {
    ans = avg("PO1") > avg("PO2") ? `[PO]: PO1 (${avg("PO1").toFixed(2)}) > PO2 (${avg("PO2").toFixed(2)})` : `[PO]: PO2 (${avg("PO2").toFixed(2)}) > PO1 (${avg("PO1").toFixed(2)})`;
  } else if (q.includes("compare po1 and po2") || q.includes("po1 better than po2")) {
    ans = `[COMPARE]: PO1 Average: ${avg("PO1").toFixed(2)} | PO2 Average: ${avg("PO2").toFixed(2)}`;
  }

  // 📙 SUBJECT-WISE PERFORMANCE
  else if (q.includes("internal test")) {
    ans = `[TEST]: Average Internal Test is ${avg("CO1").toFixed(2)}`;
  } else if (q.includes("assignment score")) {
    ans = `[ASSIGNMENT]: Average Assignment score is ${avg("CO2").toFixed(2)}`;
  } else if (q.includes("lab performance")) {
    ans = `[LAB]: Average Lab score is ${avg("CO3").toFixed(2)}`;
  } else if (q.includes("end semester")) {
    ans = `[END SEM]: Average End Semester is ${avg("CO4").toFixed(2)}`;
  }

  // 📈 ADVANCED INSIGHTS
  else if (q.includes("performance trend")) {
    const drop = avg("CO4") < avg("CO1") ? "Decreasing end-sem performance compared to internals." : "Positive growth towards end-sem.";
    ans = `[TREND]: ${drop} Weakest area: ${weakestCO[0]}.`;
  } else if (q.includes("recommendations")) {
    ans = `[SYS]: 1) Focus faculty effort on ${weakestCO[0]}. 2) Monitor ${data.filter(s => s.PSO1 < 60).length} at-risk students closely.`;
  }

  setTimeout(() => addMessage(ans, "ai"), 300);
  input.value = "";
}

// ================= CHAT UI =================
function addMessage(text, sender) {
  const box = document.getElementById("aiResponse");
  const msg = document.createElement("div");

  msg.className = sender === "user" ? "user-msg" : "ai-msg";
  msg.innerText = text;

  box.appendChild(msg);
  box.scrollTop = box.scrollHeight;
}

// ENTER KEY
document.addEventListener("DOMContentLoaded", () => {
  const input = document.getElementById("aiQuestion");
  if(input) {
    input.addEventListener("keypress", (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        askAI();
      }
    });
  }
});
