// ============================================
// EMAILJS CONFIG — palitan mo ng credentials mo
// ============================================
const EMAILJS_PUBLIC_KEY = "YOUR_PUBLIC_KEY";
const EMAILJS_SERVICE_ID  = "YOUR_SERVICE_ID";
const EMAILJS_TEMPLATE_ID = "YOUR_TEMPLATE_ID";

// Initialize EmailJS
emailjs.init({ publicKey: EMAILJS_PUBLIC_KEY });

let projects = [];

// ---------- Excel Upload ----------
document.getElementById("fileInput").addEventListener("change", (e) => {
  const file = e.target.files[0];
  if (!file) return;

  const reader = new FileReader();
  reader.onload = (evt) => {
    const wb = XLSX.read(evt.target.result, { type: "array", cellDates: true });
    const sheet = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(sheet, { defval: "" });

    projects = rows
      .map((r) => {
        // tries common column names
        const name = r["Project Name"] || r["PROJECT NAME"] || r["Project"] || "";
        const area = r["Area"] || r["AREA"] || r["Location"] || "";
        const due  = r["Due Date"] || r["DUE DATE"] || r["Deadline"] || "";
        return {
          name: String(name).trim(),
          area: String(area).trim(),
          dueDate: parseDate(due),
        };
      })
      .filter((p) => p.name && p.dueDate);

    renderTable();
  };
  reader.readAsArrayBuffer(file);
});

function parseDate(val) {
  if (!val) return null;
  if (val instanceof Date) return val;
  const d = new Date(val);
  return isNaN(d) ? null : d;
}

function daysUntil(date) {
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const d = new Date(date);
  d.setHours(0, 0, 0, 0);
  return Math.round((d - today) / (1000 * 60 * 60 * 24));
}

function getStatus(days) {
  if (days < 0) return "overdue";
  if (days <= 3) return "due-soon";
  return "ok";
}

// ---------- Render Table ----------
function renderTable() {
  const tbody = document.querySelector("#projectsTable tbody");
  tbody.innerHTML = "";
  let overdue = 0, dueSoon = 0, ok = 0;

  projects.forEach((p) => {
    const days = daysUntil(p.dueDate);
    const status = getStatus(days);
    if (status === "overdue") overdue++;
    else if (status === "due-soon") dueSoon++;
    else ok++;

    const tr = document.createElement("tr");
    tr.className = `row-${status}`;
    tr.innerHTML = `
      <td>${p.name}</td>
      <td>${p.area}</td>
      <td>${p.dueDate.toLocaleDateString()}</td>
      <td>${days < 0 ? `${Math.abs(days)} days late` : `${days} days`}</td>
      <td><span class="badge ${status}">${status.toUpperCase()}</span></td>
    `;
    tbody.appendChild(tr);
  });

  document.getElementById("countOverdue").textContent = overdue;
  document.getElementById("countDueSoon").textContent = dueSoon;
  document.getElementById("countOk").textContent = ok;
}

// ---------- Send Email ----------
document.getElementById("sendBtn").addEventListener("click", async () => {
  const recipient = document.getElementById("recipientEmail").value.trim();
  const status = document.getElementById("status");
  const btn = document.getElementById("sendBtn");

  if (!recipient) {
    status.textContent = "⚠️ Mag-input muna ng email.";
    status.className = "status error";
    return;
  }

  const alerts = projects.filter((p) => {
    const d = daysUntil(p.dueDate);
    return d < 0 || d <= 3;
  });

  if (alerts.length === 0) {
    status.textContent = "✅ Walang due/overdue project ngayon.";
    status.className = "status success";
    return;
  }

  // Build email body
  const lines = alerts.map((p) => {
    const d = daysUntil(p.dueDate);
    const tag = d < 0 ? `OVERDUE (${Math.abs(d)} days late)` : `Due in ${d} day(s)`;
    return `• ${p.name} — ${p.area} — ${p.dueDate.toLocaleDateString()} [${tag}]`;
  });

  const params = {
    to_email: recipient,
    subject: `🚨 ${alerts.length} project(s) need your attention`,
    message: `Magandang araw!\n\nNarito ang mga project na due na o malapit nang mag-due:\n\n${lines.join("\n")}\n\n— Project Notifier`,
  };

  btn.disabled = true;
  status.textContent = "📤 Sending...";
  status.className = "status";

  try {
    await emailjs.send(EMAILJS_SERVICE_ID, EMAILJS_TEMPLATE_ID, params);
    status.textContent = `✅ Email sent to ${recipient}!`;
    status.className = "status success";
  } catch (err) {
    console.error(err);
    status.textContent = "❌ Error: " + (err.text || err.message);
    status.className = "status error";
  } finally {
    btn.disabled = false;
  }
});
