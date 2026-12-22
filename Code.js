/**
 * ============================================================
 * STUDENT GRADE PORTAL DASHBOARD + AUTO CLASSROOM SYNC
 * ============================================================
 * Each Period (PRELIM, MIDTERM, PRE-FINAL, FINAL) tracks:
 *   - Exam (30% of period)
 *   - Laboratories (30% of period)
 *   - Attendance / Quizzes (10% of period)
 *   - Project (30% overall, separate tab)
 *
 * Tab Naming Convention (auto-created by setupSheets or syncClassroomToSheet):
 *   - CP2 - PRELIM, CP2 - MIDTERM, CP2 - PRE-FINAL, CP2 - FINAL, CP2 - PROJECT
 *   - IPT101 - PRELIM, IPT101 - MIDTERM, etc.
 *
 * Releasing Grades Without Redeploying:
 *   Toggle checkboxes in the "SETTINGS" tab:
 *     A: Period      | B: Released? (Checkboxes TRUE / FALSE)
 *     PRELIM         | TRUE
 *     MIDTERM        | FALSE
 *     PRE-FINAL      | FALSE
 *     FINAL          | FALSE
 *     PROJECT        | FALSE
 * ============================================================
 */

const PERIODS = ["PRELIM", "MIDTERM", "PRE-FINAL", "FINAL", "PROJECT"];

// Overall Final Grade Weights (must total 1.00 = 100%)
const OVERALL_WEIGHTS = {
  EXAMS: 0.30,      // Major Exams across Prelim, Midterm, Pre-Final, Final
  LABS: 0.30,       // Laboratories across Prelim, Midterm, Pre-Final, Final
  ATTENDANCE: 0.10, // Attendance / Quizzes across Prelim, Midterm, Pre-Final, Final
  PROJECT: 0.30,    // Project (separate tab)
};

// Set false to show unreleased/unchecked periods as locked (🔒) pills instead of hiding them
const HIDE_UNCHECKED_SECTIONS = false;

// ---------------- SETTINGS HELPER ----------------

/**
 * Reads the "SETTINGS" tab to see which periods are released (TRUE/checked).
 * If the SETTINGS tab doesn't exist yet, defaults to releasing only PRELIM.
 */
function getReleasedPeriods(ss) {
  const settingsSheet = ss.getSheetByName("SETTINGS");
  if (!settingsSheet) return ["PRELIM"];

  const values = settingsSheet.getDataRange().getValues();
  const released = [];
  for (let i = 1; i < values.length; i++) {
    const period = String(values[i][0] || "").trim().toUpperCase();
    const isReleased =
      values[i][1] === true ||
      String(values[i][1]).trim().toUpperCase() === "TRUE";
    if (period && isReleased) released.push(period);
  }
  return released;
}

// ---------------- WEB APP (DASHBOARD UI) ----------------

function doGet() {
  return renderPage("Student Grade Portal", getLookupForm(""));
}

function lookupGrades(emailInput) {
  const userEmail = String(emailInput || "").trim().toLowerCase();

  if (!userEmail || !userEmail.includes("@")) {
    return getLookupForm("Please enter a valid email address.");
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const releasedPeriods = getReleasedPeriods(ss);
  const sheets = ss.getSheets();
  const coursesData = {};

  sheets.forEach((sheet) => {
    const rawTabName = sheet.getName().trim();
    if (rawTabName.toUpperCase() === "SETTINGS") return;

    const values = sheet.getDataRange().getValues();
    if (values.length < 2) return;

    const headers = values[0].map((h) => String(h || "").trim().toLowerCase());
    const emailIdx = headers.findIndex((h) => h.includes("email"));
    if (emailIdx === -1) return;

    const upperTab = rawTabName.toUpperCase();
    let period = PERIODS.find((p) => upperTab.includes(p)) || "PRELIM";
    if (upperTab.includes("PREFINAL")) period = "PRE-FINAL";

    let courseName = upperTab
      .replace(/\s*-\s*(PRELIM|MIDTERM|PRE-FINAL|PREFINAL|FINAL|PROJECT)/g, "")
      .trim();
    if (!courseName) courseName = upperTab;

    const nameIdx = headers.findIndex((h) => h.includes("student") || h.includes("name"));
    const examIdx = headers.findIndex((h) => h.includes("exam"));
    const labIdx = headers.findIndex((h) => h.includes("lab"));
    const attIdx = headers.findIndex((h) => h.includes("attendance") || h.includes("quiz"));
    const normIdx = headers.findIndex((h) => h.includes("normalized") || h.includes("score") || h.includes("grade"));
    const statusIdx = headers.findIndex((h) => h.includes("status"));

    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      const rowEmail = String(row[emailIdx] || "").trim().toLowerCase();
      if (rowEmail !== userEmail) continue;

      const exam = examIdx !== -1 ? Number(row[examIdx]) || 0 : 0;
      const lab = labIdx !== -1 ? Number(row[labIdx]) || 0 : 0;
      const att = attIdx !== -1 ? Number(row[attIdx]) || 0 : 0;
      const norm = normIdx !== -1 ? Number(row[normIdx]) || 0 : 0;

      const isChecked = exam > 0 || lab > 0 || att > 0 || norm > 0;
      const status =
        statusIdx !== -1 && row[statusIdx]
          ? String(row[statusIdx]).trim().toUpperCase()
          : norm >= 75
          ? "PASS"
          : "AT RISK";

      if (!coursesData[courseName]) {
        coursesData[courseName] = {
          studentName: nameIdx !== -1 ? String(row[nameIdx]) : userEmail,
          periods: {},
        };
      }

      coursesData[courseName].periods[period] = {
        exam,
        lab,
        att,
        norm,
        status,
        isChecked,
      };
      break;
    }
  });

  const courseKeys = Object.keys(coursesData);
  if (courseKeys.length === 0) {
    return getLookupForm(
      `No record matched "${escapeHtml(userEmail)}". Use the exact email you use in Google Classroom.`
    );
  }

  let html = "";

  courseKeys.forEach((courseName) => {
    const course = coursesData[courseName];
    const safeCourse = courseName.replace(/\W+/g, "_");
    const availablePeriods = PERIODS.filter(
      (p) =>
        course.periods[p] &&
        course.periods[p].isChecked &&
        releasedPeriods.includes(p)
    );

    html += `
      <div class="course-block">
        <div class="course-header">
          <p class="course-label">${escapeHtml(courseName)}</p>
          <h1>${escapeHtml(course.studentName)}</h1>
        </div>
        <div class="pill-bar">
    `;

    PERIODS.forEach((p) => {
      const pData = course.periods[p];
      const isReady =
        pData && pData.isChecked && releasedPeriods.includes(p);

      if (!isReady && HIDE_UNCHECKED_SECTIONS) return;

      const safeId = `${safeCourse}_${p.replace(/\W+/g, "_")}`;
      if (isReady) {
        const isActive = availablePeriods[0] === p ? "active" : "";
        html += `<button class="pill ${isActive}" onclick="switchTab('${safeId}', this)">${p}</button>`;
      } else {
        html += `<button class="pill locked" disabled title="Not yet released by teacher">🔒 ${p}</button>`;
      }
    });

    const canShowFinalCalc =
      availablePeriods.length >= 2 || availablePeriods.includes("FINAL");
    if (canShowFinalCalc) {
      html += `<button class="pill calc-pill" onclick="switchTab('${safeCourse}_FINAL_GRADE', this)">FINAL GRADE</button>`;
    }

    html += `</div>`;

    // Individual Period Cards (only rendered for checked + released periods)
    availablePeriods.forEach((p) => {
      const pData = course.periods[p];
      const safeId = `${safeCourse}_${p.replace(/\W+/g, "_")}`;
      const isHidden = availablePeriods[0] === p ? "" : "style='display:none;'";
      const badgeClass = pData.status === "PASS" ? "pass" : "risk";

      if (p === "PROJECT") {
        html += `
          <div class="card tab-panel" id="${safeId}" ${isHidden}>
            <p class="course">${escapeHtml(courseName)} • PROJECT (30%)</p>
            <div class="row total"><span>Project Score</span><span>${formatNum(pData.norm)}%</span></div>
            <span class="badge ${badgeClass}">${escapeHtml(pData.status)}</span>
          </div>
        `;
      } else {
        const partial70 = pData.exam * 0.30 + pData.lab * 0.30 + pData.att * 0.10;
        const norm100 = (partial70 / 70) * 100;
        html += `
          <div class="card tab-panel" id="${safeId}" ${isHidden}>
            <p class="course">${escapeHtml(courseName)} • ${p}</p>
            <div class="row"><span>${p} Exam (30%)</span><span>${formatNum(pData.exam)}%</span></div>
            <div class="row"><span>Laboratories (30%)</span><span>${formatNum(pData.lab)}%</span></div>
            <div class="row"><span>Attendance / Quizzes (10%)</span><span>${formatNum(pData.att)}%</span></div>
            <div class="row"><span>Partial Score (out of 70)</span><span>${formatNum(partial70)}</span></div>
            <div class="row total"><span>${p} Grade (out of 100)</span><span>${formatNum(norm100)}%</span></div>
            <span class="badge ${badgeClass}">${escapeHtml(pData.status)}</span>
          </div>
        `;
      }
    });

    // Final Grade Summary Panel (only counts released + checked terms)
    if (canShowFinalCalc) {
      const examPeriods = ["PRELIM", "MIDTERM", "PRE-FINAL", "FINAL"];
      const checkedTerms = examPeriods.filter(
        (p) =>
          course.periods[p] &&
          course.periods[p].isChecked &&
          releasedPeriods.includes(p)
      );

      const avg = (key) => {
        const vals = checkedTerms
          .map((p) => course.periods[p][key])
          .filter((v) => v > 0);
        return vals.length > 0
          ? vals.reduce((a, b) => a + b, 0) / vals.length
          : 0;
      };

      const avgExam = avg("exam");
      const avgLab = avg("lab");
      const avgAtt = avg("att");
      const projScore =
        course.periods["PROJECT"] &&
        course.periods["PROJECT"].isChecked &&
        releasedPeriods.includes("PROJECT")
          ? course.periods["PROJECT"].norm
          : 0;

      const wExam = avgExam * OVERALL_WEIGHTS.EXAMS;
      const wLab = avgLab * OVERALL_WEIGHTS.LABS;
      const wAtt = avgAtt * OVERALL_WEIGHTS.ATTENDANCE;
      const wProj = projScore * OVERALL_WEIGHTS.PROJECT;
      const finalGrade = wExam + wLab + wAtt + wProj;

      const isComplete = checkedTerms.length === 4 && projScore > 0;
      const finalStatus = finalGrade >= 75 ? "PASS" : "AT RISK";
      const badgeClass = isComplete
        ? finalStatus === "PASS"
          ? "pass"
          : "risk"
        : "pending";
      const badgeText = isComplete
        ? finalStatus
        : `PARTIAL (${checkedTerms.length}/4 TERMS${projScore > 0 ? " + PROJECT" : ""})`;

      html += `
        <div class="card tab-panel" id="${safeCourse}_FINAL_GRADE" style="display:none;">
          <p class="course">${escapeHtml(courseName)} • FINAL GRADE CALCULATION</p>
          <div class="row"><span>Major Exams Avg (30%)</span><span>${formatNum(avgExam)}% → <b>${formatNum(wExam)}</b></span></div>
          <div class="row"><span>Laboratories Avg (30%)</span><span>${formatNum(avgLab)}% → <b>${formatNum(wLab)}</b></span></div>
          <div class="row"><span>Attendance / Quizzes Avg (10%)</span><span>${formatNum(avgAtt)}% → <b>${formatNum(wAtt)}</b></span></div>
          <div class="row ${projScore > 0 ? "" : "muted"}"><span>Project (30%)</span><span>${projScore > 0 ? `${formatNum(projScore)}% → <b>${formatNum(wProj)}</b>` : "Pending"}</span></div>
          <div class="row total"><span>${isComplete ? "Final Grade" : "Running Weighted Total"}</span><span>${formatNum(finalGrade)}%</span></div>
          <span class="badge ${badgeClass}">${badgeText}</span>
        </div>
      `;
    }

    html += `</div>`;
  });

  html += `<p style="text-align:center; font-size:13px; color:#6b7280; margin-top:16px; font-weight:500;">Made by: Jonas B. Bareng, IT Staff/Teacher</p>`;
  return html;
}

function getLookupForm(errorMsg) {
  const errHtml = errorMsg ? `<p class="error">${errorMsg}</p>` : "";
  return `
    <div class="card">
      <p class="course">STUDENT GRADE PORTAL</p>
      <h1>Check Your Grades</h1>
      <p class="sub">Enter the Google Classroom email address you used to join the class.</p>
      <form onsubmit="handleSubmit(event)">
        <input type="email" id="emailInput" placeholder="yourname@gmail.com" required />
        <button type="submit" id="submitBtn">View My Dashboard</button>
      </form>
      ${errHtml}
    </div>
  `;
}

function formatNum(val) {
  const n = Number(val);
  return isNaN(n) ? "0.00" : n.toFixed(2);
}

function escapeHtml(text) {
  return String(text || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function renderPage(title, initialHtml) {
  const html = `<!DOCTYPE html>
  <html lang="en">
  <head>
    <meta charset="UTF-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1.0" />
    <title>${escapeHtml(title)}</title>
    <style>
      body { font-family: system-ui, -apple-system, sans-serif; background: #f4f6f9; margin: 0; padding: 24px; color: #1f2937; }
      .wrap { max-width: 560px; margin: 20px auto; }
      .course-block { margin-bottom: 28px; }
      .course-header { margin-bottom: 10px; }
      .course-label { font-size: 12px; font-weight: 700; text-transform: uppercase; letter-spacing: 0.06em; color: #2563eb; margin: 0; }
      h1 { font-size: 22px; margin: 4px 0 8px; }
      .pill-bar { display: flex; flex-wrap: wrap; gap: 8px; margin-bottom: 12px; }
      .pill { background: #e5e7eb; color: #374151; border: none; padding: 8px 14px; border-radius: 999px; font-size: 12px; font-weight: 600; cursor: pointer; transition: 0.15s; }
      .pill.active { background: #2563eb; color: #fff; }
      .pill.calc-pill.active { background: #0f766e; color: #fff; }
      .pill.locked { opacity: 0.5; cursor: not-allowed; }
      .card { background: #fff; border-radius: 12px; padding: 24px 26px; margin-bottom: 16px; box-shadow: 0 4px 16px rgba(0,0,0,0.08); }
      .course { font-size: 12px; font-weight: 600; text-transform: uppercase; letter-spacing: 0.06em; color: #6b7280; margin: 0 0 12px; }
      .sub { font-size: 14px; color: #4b5563; margin: 0 0 18px; }
      input[type="email"] { width: 100%; box-sizing: border-box; padding: 12px 14px; border: 1px solid #d1d5db; border-radius: 8px; font-size: 15px; margin-bottom: 12px; }
      button[type="submit"] { width: 100%; padding: 12px; background: #2563eb; color: #fff; border: none; border-radius: 8px; font-size: 15px; font-weight: 600; cursor: pointer; }
      button[type="submit"]:disabled { opacity: 0.6; cursor: not-allowed; }
      .error { color: #991b1b; background: #fee2e2; padding: 10px 12px; border-radius: 8px; font-size: 13px; margin: 12px 0 0; }
      .row { display: flex; justify-content: space-between; padding: 10px 0; border-bottom: 1px solid #e5e7eb; font-size: 15px; }
      .row.muted { color: #9ca3af; }
      .row.total { font-weight: 700; font-size: 17px; border-bottom: none; padding-top: 14px; }
      .badge { display: inline-block; margin-top: 16px; padding: 6px 14px; border-radius: 999px; font-weight: 600; font-size: 13px; }
      .pass { background: #dcfce7; color: #166534; }
      .risk { background: #fee2e2; color: #991b1b; }
      .pending { background: #fef3c7; color: #92400e; }
      .note { text-align: center; font-size: 12px; color: #6b7280; margin-top: 8px; }
    </style>
  </head>
  <body>
    <div class="wrap">
      <div id="content">${initialHtml}</div>
      <p class="note">Only checked and released periods from Google Classroom are displayed. Partial & unofficial until finalized.</p>
    </div>
    <script>
      function handleSubmit(e) {
        e.preventDefault();
        const email = document.getElementById("emailInput").value;
        const btn = document.getElementById("submitBtn");
        btn.disabled = true;
        btn.textContent = "Loading Dashboard...";
        google.script.run
          .withSuccessHandler(function(html) {
            document.getElementById("content").innerHTML = html;
          })
          .withFailureHandler(function(err) {
            btn.disabled = false;
            btn.textContent = "View My Dashboard";
            alert("Error: " + err.message);
          })
          .lookupGrades(email);
      }

      function switchTab(targetId, btnEl) {
        const block = btnEl.closest(".course-block");
        block.querySelectorAll(".tab-panel").forEach((el) => (el.style.display = "none"));
        block.querySelectorAll(".pill").forEach((el) => el.classList.remove("active"));
        const target = document.getElementById(targetId);
        if (target) target.style.display = "block";
        btnEl.classList.add("active");
      }
    </script>
  </body>
  </html>`;

  return HtmlService.createHtmlOutput(html)
    .setTitle(title)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

// ---------------- AUTO GOOGLE CLASSROOM SYNC ----------------

function syncClassroomToSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const coursesResponse = Classroom.Courses.list({ courseStates: ["ACTIVE"] });
  const courses = coursesResponse.courses || [];

  courses.forEach((course) => {
    const courseName = course.name || "";
    let baseName = "";
    if (
      courseName.toUpperCase().includes("PROGRAMMING 2") ||
      courseName.toUpperCase().includes("CP2")
    ) {
      baseName = "CP2";
    } else if (courseName.toUpperCase().includes("IPT")) {
      baseName = "IPT101";
    } else {
      return;
    }

    const students = Classroom.Courses.Students.list(course.id).students || [];
    const coursework = Classroom.Courses.CourseWork.list(course.id).courseWork || [];

    PERIODS.forEach((period) => {
      const periodWork = coursework.filter((cw) => {
        const title = (cw.title || "").toUpperCase();
        if (period === "PRE-FINAL") {
          return title.includes("PRE-FINAL") || title.includes("PREFINAL");
        }
        return title.includes(period);
      });

      if (periodWork.length === 0) return;

      const tabName = `${baseName} - ${period}`;
      let sheet = ss.getSheetByName(tabName);
      if (!sheet) sheet = ss.insertSheet(tabName);

      const scoreMap = {};
      students.forEach((st) => {
        const email = (st.profile.emailAddress || "").trim().toLowerCase();
        const name = st.profile.name ? st.profile.name.fullName : email;
        scoreMap[st.userId] = {
          email,
          name,
          exam: { e: 0, p: 0 },
          lab: { e: 0, p: 0 },
          att: { e: 0, p: 0 },
          project: { e: 0, p: 0 },
        };
      });

      periodWork.forEach((cw) => {
        const maxPts = cw.maxPoints || 0;
        if (maxPts === 0) return;
        const title = (cw.title || "").toUpperCase();

        let bucket = "att"; // Default: Attendance / Quizzes
        if (period === "PROJECT") bucket = "project";
        else if (title.includes("EXAM")) bucket = "exam";
        else if (title.includes("LAB")) bucket = "lab";

        const subs =
          Classroom.Courses.CourseWork.StudentSubmissions.list(course.id, cw.id)
            .studentSubmissions || [];
        subs.forEach((sub) => {
          if (scoreMap[sub.userId] && sub.assignedGrade !== undefined) {
            scoreMap[sub.userId][bucket].e += sub.assignedGrade;
            scoreMap[sub.userId][bucket].p += maxPts;
          }
        });
      });

      const pct = (b) => (b.p > 0 ? (b.e / b.p) * 100 : 0);

      const rows = [
        [
          "Email",
          "Student",
          `${period} Exam (30%)`,
          "Laboratories (30%)",
          "Attendance / Quizzes (10%)",
          "Partial / 70",
          "Normalized / 100",
          "Status",
        ],
      ];

      Object.values(scoreMap).forEach((s) => {
        if (period === "PROJECT") {
          const projPct = pct(s.project);
          const status = projPct >= 75 ? "PASS" : "AT RISK";
          rows.push([
            s.email,
            s.name,
            "0.00",
            "0.00",
            "0.00",
            "0.00",
            projPct.toFixed(2),
            status,
          ]);
        } else {
          const ePct = pct(s.exam);
          const lPct = pct(s.lab);
          const aPct = pct(s.att);
          const partial70 = ePct * 0.30 + lPct * 0.30 + aPct * 0.10;
          const norm100 = (partial70 / 70) * 100;
          const status = norm100 >= 75 ? "PASS" : "AT RISK";
          rows.push([
            s.email,
            s.name,
            ePct.toFixed(2),
            lPct.toFixed(2),
            aPct.toFixed(2),
            partial70.toFixed(2),
            norm100.toFixed(2),
            status,
          ]);
        }
      });

      sheet.clearContents();
      sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
    });
  });
}

// ---------------- ONE-CLICK SHEET SETUP ----------------

/**
 * Run this once to automatically create the SETTINGS tab (with checkboxes)
 * and all per-period tabs with matching headers.
 * Safe to re-run: it will NOT overwrite existing grades or SETTINGS rows.
 */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const courses = ["CP2", "IPT101"];

  // 1. Create & format SETTINGS tab if it doesn't exist
  let settings = ss.getSheetByName("SETTINGS");
  if (!settings) {
    settings = ss.insertSheet("SETTINGS", 0);
    const settingsData = [
      ["Period", "Released?"],
      ["PRELIM", true],
      ["MIDTERM", false],
      ["PRE-FINAL", false],
      ["FINAL", false],
      ["PROJECT", false],
    ];
    settings.getRange(1, 1, settingsData.length, 2).setValues(settingsData);
    settings.getRange("A1:B1").setFontWeight("bold");
    settings.getRange("B2:B6").insertCheckboxes();
    settings.autoResizeColumns(1, 2);
  }

  // 2. Create per-course, per-period tabs with headers if missing
  courses.forEach((course) => {
    PERIODS.forEach((period) => {
      const tabName = `${course} - ${period}`;
      if (ss.getSheetByName(tabName)) return; // Skip if already exists

      const sheet = ss.insertSheet(tabName);
      const headers = [
        "Email",
        "Student",
        `${period} Exam (30%)`,
        "Laboratories (30%)",
        "Attendance / Quizzes (10%)",
        "Partial / 70",
        "Normalized / 100",
        "Status",
      ];
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold");
      sheet.setFrozenRows(1);
    });
  });

  SpreadsheetApp.getUi().alert("Setup complete! All missing tabs and SETTINGS checkboxes are ready.");
}