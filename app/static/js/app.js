/**
 * CO-PO-PSO Excel Blueprint Generator — 7-Step Wizard Controller
 */

(() => {
  const TOTAL_STEPS = 7;
  let currentStep = 1;
  let lastDownloadUrl = null;

  const state = {
    num_cos: 6,
    course_outcomes: Array.from({ length: 6 }, (_, i) => ({
      co_number: i + 1,
      description: "",
      justification: "",
    })),
    mapping_mode: "syllabus_hours",
    direct_matrix: {
      CO1: Array(15).fill(0),
      CO2: Array(15).fill(0),
      CO3: Array(15).fill(0),
      CO4: Array(15).fill(0),
      CO5: Array(15).fill(0),
      CO6: Array(15).fill(0),
    },
    syllabus_topics: [
      {
        unit_or_subunit: "Unit 1",
        topic_title: "",
        load_type: "",
        hours: 0,
        is_unit_header: true,
        co_flags: [0, 0, 0, 0, 0, 0],
        po_pso_flags: Array(15).fill(0),
      },
      {
        unit_or_subunit: "1.1",
        topic_title: "",
        load_type: "Th",
        hours: 4,
        is_unit_header: false,
        co_flags: [1, 0, 0, 0, 0, 0],
        po_pso_flags: [1, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0],
      },
    ],
    midsem_questions: [
      { label: "Q.1", max_marks: 5, bloom_level: "Remember/Understand", mapped_co: 1 },
      { label: "Q.2", max_marks: 5, bloom_level: "Understand/Apply", mapped_co: 2 },
      { label: "Q.3", max_marks: 5, bloom_level: "Apply", mapped_co: 3 },
      { label: "Q.4", max_marks: 5, bloom_level: "Analyze", mapped_co: 4 },
      { label: "Q.5", max_marks: 5, bloom_level: "Analyze", mapped_co: 5 },
      { label: "Q.6", max_marks: 5, bloom_level: "Apply", mapped_co: 6 },
    ],
    lab_experiments: Array.from({ length: 10 }, (_, i) => ({
      label: `EXP${i + 1}`,
      max_marks: 10,
      mapped_co: Math.min(6, Math.floor(i / 2) + 1),
    })),
    assgn_co_percentages: [55, 30, 15, 0, 0, 0],
    viva_co_percentages: [15, 25, 25, 25, 5, 5],
    univ_co_percentages: [15, 25, 25, 25, 5, 5],
  };

  // DOM helpers
  const $ = (id) => document.getElementById(id);
  const showAlert = (msg) => {
    const el = $("step-alert");
    if (!msg) {
      el.classList.add("hidden");
      el.textContent = "";
      return;
    }
    el.textContent = msg;
    el.classList.remove("hidden");
    el.scrollIntoView({ behavior: "smooth", block: "nearest" });
  };

  function getPsoNames() {
    return [
      ($("pso1_name").value || "PSO1").trim(),
      ($("pso2_name").value || "PSO2").trim(),
      ($("pso3_name").value || "PSO3").trim(),
    ];
  }

  function computeHourDerivedMatrix() {
    // Mirrors Subject Details formulas: Hours * CO_flag * PO_flag -> column total -> threshold (>50=3, >25=2, >5=1)
    const k = state.num_cos;
    const hoursPerCoPo = Array.from({ length: k }, () => Array(15).fill(0));
    state.syllabus_topics.forEach((t) => {
      if (t.is_unit_header) return;
      const hrs = Number(t.hours) || 0;
      for (let ci = 0; ci < k; ci++) {
        if (!t.co_flags[ci]) continue;
        for (let pi = 0; pi < 15; pi++) {
          if (t.po_pso_flags[pi]) {
            hoursPerCoPo[ci][pi] += hrs;
          }
        }
      }
    });
    const colTotals = Array(15).fill(0);
    for (let pi = 0; pi < 15; pi++) {
      for (let ci = 0; ci < k; ci++) colTotals[pi] += hoursPerCoPo[ci][pi];
    }
    const matrix = {};
    for (let ci = 0; ci < k; ci++) {
      matrix[`CO${ci + 1}`] = Array.from({ length: 15 }, (_, pi) => {
        const tot = colTotals[pi];
        if (tot <= 0) return 0;
        const pct = (hoursPerCoPo[ci][pi] / tot) * 100;
        if (pct > 50) return 3;
        if (pct > 25) return 2;
        if (pct > 5) return 1;
        return 0;
      });
    }
    return matrix;
  }

  // Step 2: CO Inputs
  function renderCoInputs() {
    const container = $("co-list-container");
    container.innerHTML = "";
    for (let i = 0; i < state.num_cos; i++) {
      const co = state.course_outcomes[i];
      const card = document.createElement("div");
      card.className = "co-card";
      card.innerHTML = `
        <div class="co-card-title">CO${i + 1}</div>
        <div class="form-grid">
          <div class="form-group">
            <label>CO${i + 1} Description <span class="req">*</span></label>
            <textarea rows="2" data-co-desc="${i}" placeholder="Enter Course Outcome ${i + 1} statement...">${escapeHtml(co.description)}</textarea>
          </div>
          <div class="form-group">
            <label>CO${i + 1} Justification (Optional)</label>
            <textarea rows="2" data-co-just="${i}" placeholder="Defaults to CO description if left blank...">${escapeHtml(co.justification)}</textarea>
          </div>
        </div>
      `;
      container.appendChild(card);
    }
    container.querySelectorAll("[data-co-desc]").forEach((el) => {
      el.addEventListener("input", (e) => {
        state.course_outcomes[Number(e.target.dataset.coDesc)].description = e.target.value;
      });
    });
    container.querySelectorAll("[data-co-just]").forEach((el) => {
      el.addEventListener("input", (e) => {
        state.course_outcomes[Number(e.target.dataset.coJust)].justification = e.target.value;
      });
    });
  }

  // Step 3: CO-PO-PSO Matrix
  function renderMappingMatrix() {
    const psoNames = getPsoNames();
    $("th-pso1").textContent = psoNames[0];
    $("th-pso2").textContent = psoNames[1];
    $("th-pso3").textContent = psoNames[2];

    const isDirect = state.mapping_mode === "direct";
    $("mapping-mode-note").innerHTML = isDirect
      ? "<strong>Direct Mapping Mode:</strong> Select strength <code>0</code> (Not mapped), <code>1</code> (Low), <code>2</code> (Medium), or <code>3</code> (High) for each CO."
      : "<strong>Syllabus Topic Hours Mode:</strong> Preview below reflects your Step 4 syllabus hours using the reference thresholds (<code>&gt;50% = 3</code>, <code>&gt;25% = 2</code>, <code>&gt;5% = 1</code>).";

    const previewMatrix = isDirect ? state.direct_matrix : computeHourDerivedMatrix();
    const tbody = $("co-po-matrix-body");
    tbody.innerHTML = "";
    for (let ci = 0; ci < state.num_cos; ci++) {
      const coKey = `CO${ci + 1}`;
      const row = previewMatrix[coKey] || Array(15).fill(0);
      const tr = document.createElement("tr");
      let html = `<td><strong>${coKey}</strong></td>`;
      for (let pi = 0; pi < 15; pi++) {
        const val = row[pi] ?? 0;
        if (isDirect) {
          html += `
            <td>
              <select data-mat-co="${coKey}" data-mat-po="${pi}">
                <option value="0" ${val === 0 ? "selected" : ""}>0</option>
                <option value="1" ${val === 1 ? "selected" : ""}>1</option>
                <option value="2" ${val === 2 ? "selected" : ""}>2</option>
                <option value="3" ${val === 3 ? "selected" : ""}>3</option>
              </select>
            </td>`;
        } else {
          html += `<td>${val > 0 ? `<strong>${val}</strong>` : '<span class="muted">-</span>'}</td>`;
        }
      }
      tr.innerHTML = html;
      tbody.appendChild(tr);
    }
    if (isDirect) {
      tbody.querySelectorAll("select").forEach((sel) => {
        sel.addEventListener("change", (e) => {
          const coKey = e.target.dataset.matCo;
          const pi = Number(e.target.dataset.matPo);
          state.direct_matrix[coKey][pi] = Number(e.target.value);
        });
      });
    }
  }

  // Step 4: Syllabus Table
  function renderSyllabusTable() {
    const k = state.num_cos;
    $("th-syl-cos").colSpan = k;
    const subhead = $("syllabus-subhead");
    let subHtml = "<th></th><th></th><th></th><th></th>";
    for (let ci = 1; ci <= k; ci++) subHtml += `<th>CO${ci}</th>`;
    for (let pi = 1; pi <= 12; pi++) subHtml += `<th>P${pi}</th>`;
    for (let ps = 1; ps <= 3; ps++) subHtml += `<th class="pso-col">S${ps}</th>`;
    subHtml += "<th></th>";
    subhead.innerHTML = subHtml;

    const tbody = $("syllabus-body");
    tbody.innerHTML = "";
    let totalHours = 0;

    state.syllabus_topics.forEach((t, idx) => {
      if (!t.is_unit_header) totalHours += Number(t.hours) || 0;
      const tr = document.createElement("tr");
      if (t.is_unit_header) tr.className = "unit-row";

      let html = `
        <td><input type="text" value="${escapeHtml(t.unit_or_subunit)}" data-syl-idx="${idx}" data-field="unit_or_subunit" /></td>
        <td><input type="text" value="${escapeHtml(t.topic_title)}" data-syl-idx="${idx}" data-field="topic_title" placeholder="${t.is_unit_header ? 'Unit title (optional)' : 'Topic title'}" /></td>
      `;

      if (t.is_unit_header) {
        html += `<td colspan="${3 + k + 15}" style="text-align:left;color:#9a3412;font-weight:600;">Unit Separator Row</td>`;
      } else {
        html += `
          <td>
            <select data-syl-idx="${idx}" data-field="load_type">
              <option value="Th" ${t.load_type === "Th" ? "selected" : ""}>Th</option>
              <option value="Pr" ${t.load_type === "Pr" ? "selected" : ""}>Pr</option>
              <option value="Oth" ${t.load_type === "Oth" ? "selected" : ""}>Oth</option>
            </select>
          </td>
          <td><input type="number" min="0" step="0.5" value="${t.hours}" data-syl-idx="${idx}" data-field="hours" style="width:64px;" /></td>
        `;
        for (let ci = 0; ci < k; ci++) {
          html += `<td><input type="checkbox" ${t.co_flags[ci] ? "checked" : ""} data-syl-idx="${idx}" data-co-flag="${ci}" /></td>`;
        }
        for (let pi = 0; pi < 15; pi++) {
          html += `<td><input type="checkbox" ${t.po_pso_flags[pi] ? "checked" : ""} data-syl-idx="${idx}" data-po-flag="${pi}" /></td>`;
        }
      }
      html += `<td><button type="button" class="btn btn-danger-ghost" data-syl-del="${idx}">✕</button></td>`;
      tr.innerHTML = html;
      tbody.appendChild(tr);
    });

    $("total-syllabus-hours").textContent = totalHours.toFixed(1).replace(/\.0$/, "");

    tbody.querySelectorAll("[data-field]").forEach((el) => {
      el.addEventListener("input", (e) => {
        const idx = Number(e.target.dataset.sylIdx);
        const field = e.target.dataset.field;
        state.syllabus_topics[idx][field] = field === "hours" ? Math.max(0, Number(e.target.value) || 0) : e.target.value;
        if (field === "hours") {
          let sum = 0;
          state.syllabus_topics.forEach((r) => {
            if (!r.is_unit_header) sum += Number(r.hours) || 0;
          });
          $("total-syllabus-hours").textContent = sum.toFixed(1).replace(/\.0$/, "");
        }
      });
    });

    tbody.querySelectorAll("[data-co-flag]").forEach((el) => {
      el.addEventListener("change", (e) => {
        const idx = Number(e.target.dataset.sylIdx);
        const ci = Number(e.target.dataset.coFlag);
        state.syllabus_topics[idx].co_flags[ci] = e.target.checked ? 1 : 0;
      });
    });

    tbody.querySelectorAll("[data-po-flag]").forEach((el) => {
      el.addEventListener("change", (e) => {
        const idx = Number(e.target.dataset.sylIdx);
        const pi = Number(e.target.dataset.poFlag);
        state.syllabus_topics[idx].po_pso_flags[pi] = e.target.checked ? 1 : 0;
      });
    });

    tbody.querySelectorAll("[data-syl-del]").forEach((btn) => {
      btn.addEventListener("click", (e) => {
        state.syllabus_topics.splice(Number(e.target.dataset.sylDel), 1);
        renderSyllabusTable();
      });
    });
  }

  // Step 5: Assessments
  function renderAssessments() {
    const k = state.num_cos;

    // Midsem questions
    const qBody = $("midsem-questions-body");
    qBody.innerHTML = "";
    state.midsem_questions.forEach((q, idx) => {
      if (q.mapped_co > k) q.mapped_co = k;
      const tr = document.createElement("tr");
      let coOpts = "";
      for (let ci = 1; ci <= k; ci++) {
        coOpts += `<option value="${ci}" ${q.mapped_co === ci ? "selected" : ""}>CO${ci}</option>`;
      }
      tr.innerHTML = `
        <td><input type="text" value="${escapeHtml(q.label)}" data-q-idx="${idx}" data-q-field="label" /></td>
        <td><input type="number" min="0" step="0.5" value="${q.max_marks}" data-q-idx="${idx}" data-q-field="max_marks" /></td>
        <td><input type="text" value="${escapeHtml(q.bloom_level)}" data-q-idx="${idx}" data-q-field="bloom_level" placeholder="e.g., Apply" /></td>
        <td><select data-q-idx="${idx}" data-q-field="mapped_co">${coOpts}</select></td>
        <td><button type="button" class="btn btn-danger-ghost" data-q-del="${idx}">✕</button></td>
      `;
      qBody.appendChild(tr);
    });
    qBody.querySelectorAll("[data-q-field]").forEach((el) => {
      el.addEventListener("input", (e) => {
        const idx = Number(e.target.dataset.qIdx);
        const f = e.target.dataset.qField;
        let v = e.target.value;
        if (f === "max_marks") v = Math.max(0, Number(v) || 0);
        if (f === "mapped_co") v = Number(v);
        state.midsem_questions[idx][f] = v;
        updateAssessmentBadges();
      });
    });
    qBody.querySelectorAll("[data-q-del]").forEach((btn) => {
      btn.addEventListener("click", (e) => {
        if (state.midsem_questions.length <= 1) return;
        state.midsem_questions.splice(Number(e.target.dataset.qDel), 1);
        renderAssessments();
      });
    });

    // Lab experiments
    const expBody = $("lab-experiments-body");
    expBody.innerHTML = "";
    state.lab_experiments.forEach((exp, idx) => {
      if (exp.mapped_co > k) exp.mapped_co = k;
      const tr = document.createElement("tr");
      let coOpts = "";
      for (let ci = 1; ci <= k; ci++) {
        coOpts += `<option value="${ci}" ${exp.mapped_co === ci ? "selected" : ""}>CO${ci}</option>`;
      }
      tr.innerHTML = `
        <td><input type="text" value="${escapeHtml(exp.label)}" data-e-idx="${idx}" data-e-field="label" /></td>
        <td><input type="number" min="0" step="0.5" value="${exp.max_marks}" data-e-idx="${idx}" data-e-field="max_marks" /></td>
        <td><select data-e-idx="${idx}" data-e-field="mapped_co">${coOpts}</select></td>
        <td><button type="button" class="btn btn-danger-ghost" data-e-del="${idx}">✕</button></td>
      `;
      expBody.appendChild(tr);
    });
    expBody.querySelectorAll("[data-e-field]").forEach((el) => {
      el.addEventListener("input", (e) => {
        const idx = Number(e.target.dataset.eIdx);
        const f = e.target.dataset.eField;
        let v = e.target.value;
        if (f === "max_marks") v = Math.max(0, Number(v) || 0);
        if (f === "mapped_co") v = Number(v);
        state.lab_experiments[idx][f] = v;
        updateAssessmentBadges();
      });
    });
    expBody.querySelectorAll("[data-e-del]").forEach((btn) => {
      btn.addEventListener("click", (e) => {
        if (state.lab_experiments.length <= 1) return;
        state.lab_experiments.splice(Number(e.target.dataset.eDel), 1);
        renderAssessments();
      });
    });

    renderPctRow("assgn-co-pct-container", "assgn_co_percentages");
    renderPctRow("viva-co-pct-container", "viva_co_percentages");
    renderPctRow("univ-co-pct-container", "univ_co_percentages");
    updateAssessmentBadges();
  }

  function renderPctRow(containerId, stateKey) {
    const container = $(containerId);
    container.innerHTML = "";
    for (let i = 0; i < state.num_cos; i++) {
      const div = document.createElement("div");
      div.className = "form-group";
      div.innerHTML = `
        <label>CO${i + 1} (%)</label>
        <input type="number" min="0" max="100" step="0.5" value="${state[stateKey][i]}" data-pct-key="${stateKey}" data-pct-idx="${i}" />
      `;
      container.appendChild(div);
    }
    container.querySelectorAll("input").forEach((inp) => {
      inp.addEventListener("input", (e) => {
        state[e.target.dataset.pctKey][Number(e.target.dataset.pctIdx)] = Math.max(0, Number(e.target.value) || 0);
        updateAssessmentBadges();
      });
    });
  }

  function autoBalancePercentages(stateKey) {
    const k = state.num_cos;
    const base = Math.floor((100 / k) * 100) / 100;
    const arr = Array(6).fill(0);
    let running = 0;
    for (let i = 0; i < k - 1; i++) {
      arr[i] = base;
      running += base;
    }
    arr[k - 1] = Number((100 - running).toFixed(2));
    state[stateKey] = arr;
    renderAssessments();
  }

  function updateAssessmentBadges() {
    const wMid = Number($("w_midsem").value) || 0;
    const wAssgn = Number($("w_assignment").value) || 0;
    const wLab = Number($("w_lab_tw").value) || 0;
    const wViva = Number($("w_viva").value) || 0;
    const wUniv = Number($("w_univ_exam").value) || 0;
    const totalW = wMid + wAssgn + wLab + wViva + wUniv;

    $("total-weightage-badge").textContent = `Total: ${totalW}`;
    const warnEl = $("weightage-scheme-warning");
    if (Math.abs(totalW - 150) > 0.01) {
      warnEl.textContent = `Note: Total weightage is ${totalW} marks (reference GTU scheme is 150 marks: 30/0/20/30/70). Your custom scheme will be preserved.`;
      warnEl.classList.remove("hidden");
    } else {
      warnEl.classList.add("hidden");
    }

    const qSum = state.midsem_questions.reduce((s, q) => s + (Number(q.max_marks) || 0), 0);
    const qBadge = $("midsem-q-sum-badge");
    qBadge.textContent = `Marks Sum: ${qSum}`;
    qBadge.className = `badge ${Math.abs(qSum - wMid) <= 0.01 ? "ok" : ""}`;

    const expSum = state.lab_experiments.reduce((s, ex) => s + (Number(ex.max_marks) || 0), 0);
    $("lab-exp-sum-badge").textContent = `Raw Sum: ${expSum}`;

    const vivaSum = state.viva_co_percentages.slice(0, state.num_cos).reduce((a, b) => a + b, 0);
    const vivaBadge = $("viva-pct-badge");
    vivaBadge.textContent = `Total: ${vivaSum.toFixed(1).replace(/\.0$/, "")}%`;
    vivaBadge.className = `badge ${wViva === 0 || Math.abs(vivaSum - 100) <= 0.05 ? "ok" : "bad"}`;

    const univSum = state.univ_co_percentages.slice(0, state.num_cos).reduce((a, b) => a + b, 0);
    const univBadge = $("univ-pct-badge");
    univBadge.textContent = `Total: ${univSum.toFixed(1).replace(/\.0$/, "")}%`;
    univBadge.className = `badge ${wUniv === 0 || Math.abs(univSum - 100) <= 0.05 ? "ok" : "bad"}`;
  }

  // Step 6: Students
  function getParsedStudentsFromTextarea() {
    const raw = $("student_enrollments_text").value || "";
    return raw
      .split(/[\r\n,;]+/)
      .map((s) => s.trim())
      .filter(Boolean);
  }

  function updateStudentStats() {
    const list = getParsedStudentsFromTextarea();
    $("student-count-display").textContent = list.length;
    const seen = new Set();
    const dups = new Set();
    list.forEach((item) => {
      const k = item.toUpperCase();
      if (seen.has(k)) dups.add(item);
      seen.add(k);
    });
    const dupEl = $("student-dup-warning");
    if (dups.size > 0) {
      dupEl.textContent = `Duplicate enrollment(s) detected: ${Array.from(dups).slice(0, 3).join(", ")}`;
      dupEl.classList.remove("hidden");
    } else {
      dupEl.classList.add("hidden");
    }
  }

  // Build Payload matching Pydantic BlueprintConfig
  function buildPayload() {
    const studentMode = document.querySelector('input[name="student_mode"]:checked').value;
    const skipStudents = studentMode === "skip";
    const enrollments = skipStudents ? [] : getParsedStudentsFromTextarea();

    const activeDirectMatrix = {};
    for (let i = 1; i <= state.num_cos; i++) {
      const key = `CO${i}`;
      activeDirectMatrix[key] = state.direct_matrix[key] || Array(15).fill(0);
    }

    return {
      subject: {
        instructor_name: $("instructor_name").value.trim(),
        subject_name: $("subject_name").value.trim(),
        subject_code: $("subject_code").value.trim(),
        academic_term: $("academic_term").value,
        academic_year: $("academic_year").value.trim(),
        pso_names: getPsoNames(),
      },
      num_cos: state.num_cos,
      course_outcomes: state.course_outcomes.slice(0, state.num_cos).map((c, idx) => ({
        co_number: idx + 1,
        description: c.description.trim(),
        justification: c.justification.trim(),
      })),
      mapping: {
        mode: state.mapping_mode,
        direct_matrix: activeDirectMatrix,
      },
      syllabus_topics: state.syllabus_topics,
      weightage: {
        midsem: Number($("w_midsem").value) || 0,
        assignment: Number($("w_assignment").value) || 0,
        lab_tw: Number($("w_lab_tw").value) || 0,
        viva: Number($("w_viva").value) || 0,
        univ_exam: Number($("w_univ_exam").value) || 0,
      },
      midsem_questions: state.midsem_questions,
      assignment: {
        tool_name: $("assgn_tool_name").value.trim() || "GroupAssignment",
        activity_name: $("assgn_activity_name").value.trim() || "Assignment / Activity",
        max_marks: Number($("assgn_max_marks").value) || 0,
        co_percentages: state.assgn_co_percentages,
      },
      lab_experiments: state.lab_experiments,
      viva_co_percentages: state.viva_co_percentages,
      univ_co_percentages: state.univ_co_percentages,
      target_attainment: Number($("target_attainment").value) || 60,
      skip_students: skipStudents,
      student_enrollments: enrollments,
    };
  }

  // Client-side per-step validation before Next
  function validateStep(step) {
    showAlert(null);
    if (step === 1) {
      if (!$("subject_name").value.trim()) return "Please enter Subject Name.";
      if (!$("subject_code").value.trim()) return "Please enter Subject Code.";
      if (!$("academic_year").value.trim()) return "Please enter Academic Year.";
    } else if (step === 2) {
      for (let i = 0; i < state.num_cos; i++) {
        if (!state.course_outcomes[i].description.trim()) {
          return `Please enter a description for CO${i + 1}.`;
        }
      }
    } else if (step === 5) {
      const k = state.num_cos;
      const wViva = Number($("w_viva").value) || 0;
      const wUniv = Number($("w_univ_exam").value) || 0;
      const wAssgn = Number($("w_assignment").value) || 0;
      if (wViva > 0) {
        const sum = state.viva_co_percentages.slice(0, k).reduce((a, b) => a + b, 0);
        if (Math.abs(sum - 100) > 0.05) return `Viva active CO percentages must total 100% (currently ${sum.toFixed(1)}%).`;
      }
      if (wUniv > 0) {
        const sum = state.univ_co_percentages.slice(0, k).reduce((a, b) => a + b, 0);
        if (Math.abs(sum - 100) > 0.05) return `University Exam active CO percentages must total 100% (currently ${sum.toFixed(1)}%).`;
      }
      if (wAssgn > 0) {
        const sum = state.assgn_co_percentages.slice(0, k).reduce((a, b) => a + b, 0);
        if (Math.abs(sum - 100) > 0.05) return `Assignment active CO percentages must total 100% (currently ${sum.toFixed(1)}%).`;
      }
    } else if (step === 6) {
      const mode = document.querySelector('input[name="student_mode"]:checked').value;
      if (mode === "add") {
        const list = getParsedStudentsFromTextarea();
        const seen = new Set();
        for (const item of list) {
          if (seen.has(item.toUpperCase())) return `Duplicate student enrollment number: ${item}`;
          seen.add(item.toUpperCase());
        }
      }
    }
    return null;
  }

  // Step 7: Review + server /api/validate
  async function renderReviewStep() {
    const payload = buildPayload();
    const grid = $("review-summary-grid");
    const totalW =
      payload.weightage.midsem +
      payload.weightage.assignment +
      payload.weightage.lab_tw +
      payload.weightage.viva +
      payload.weightage.univ_exam;
    const totalTopicHrs = payload.syllabus_topics
      .filter((t) => !t.is_unit_header)
      .reduce((s, t) => s + (Number(t.hours) || 0), 0);

    grid.innerHTML = `
      <div class="review-card">
        <div class="review-card-head"><h4>1. Subject</h4><button type="button" class="btn btn-outline btn-sm" data-goto="1">Edit</button></div>
        <ul>
          <li><strong>Name:</strong> ${escapeHtml(payload.subject.subject_name || "—")}</li>
          <li><strong>Code:</strong> ${escapeHtml(payload.subject.subject_code || "—")}</li>
          <li><strong>Instructor:</strong> ${escapeHtml(payload.subject.instructor_name || "Not specified")}</li>
          <li><strong>Term:</strong> ${escapeHtml(payload.subject.academic_year)} (${escapeHtml(payload.subject.academic_term)})</li>
        </ul>
      </div>
      <div class="review-card">
        <div class="review-card-head"><h4>2–3. COs &amp; Mapping</h4><button type="button" class="btn btn-outline btn-sm" data-goto="2">Edit</button></div>
        <ul>
          <li><strong>Active COs:</strong> ${payload.num_cos} (CO1–CO${payload.num_cos})</li>
          <li><strong>Mapping Mode:</strong> ${payload.mapping.mode === "direct" ? "Direct Matrix (0–3)" : "Syllabus Topic Hours"}</li>
          <li><strong>PSOs:</strong> ${payload.subject.pso_names.map(escapeHtml).join(", ")}</li>
        </ul>
      </div>
      <div class="review-card">
        <div class="review-card-head"><h4>4. Syllabus</h4><button type="button" class="btn btn-outline btn-sm" data-goto="4">Edit</button></div>
        <ul>
          <li><strong>Rows:</strong> ${payload.syllabus_topics.length} (${payload.syllabus_topics.filter((t) => !t.is_unit_header).length} topics)</li>
          <li><strong>Total Hours:</strong> ${totalTopicHrs}</li>
        </ul>
      </div>
      <div class="review-card">
        <div class="review-card-head"><h4>5. Assessments</h4><button type="button" class="btn btn-outline btn-sm" data-goto="5">Edit</button></div>
        <ul>
          <li><strong>Total Weightage:</strong> ${totalW} (Mid ${payload.weightage.midsem}, Assgn ${payload.weightage.assignment}, Lab ${payload.weightage.lab_tw}, Viva ${payload.weightage.viva}, Univ ${payload.weightage.univ_exam})</li>
          <li><strong>Midsem Questions:</strong> ${payload.midsem_questions.length}</li>
          <li><strong>Lab Experiments:</strong> ${payload.lab_experiments.length}</li>
          <li><strong>Target Attainment:</strong> ${payload.target_attainment}%</li>
        </ul>
      </div>
      <div class="review-card">
        <div class="review-card-head"><h4>6. Student List</h4><button type="button" class="btn btn-outline btn-sm" data-goto="6">Edit</button></div>
        <ul>
          <li><strong>Mode:</strong> ${payload.skip_students ? "Skipped (180 blank rows)" : `${payload.student_enrollments.length} enrollment(s)`}</li>
        </ul>
      </div>
    `;

    grid.querySelectorAll("[data-goto]").forEach((btn) => {
      btn.addEventListener("click", () => goToStep(Number(btn.dataset.goto)));
    });

    const valBox = $("review-validation-box");
    valBox.innerHTML = '<div class="info-banner">Validating blueprint configuration...</div>';
    $("btn-generate-xlsx").disabled = true;

    try {
      const resp = await fetch("/api/validate", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload),
      });
      const data = await resp.json();
      if (!resp.ok) {
        const msg = extractErrorText(data);
        valBox.innerHTML = `<div class="alert alert-error"><strong>Validation Failed:</strong> ${escapeHtml(msg)}</div>`;
        return;
      }
      let html = "";
      if (data.errors && data.errors.length > 0) {
        html += `<div class="alert alert-error"><strong>Please resolve these issues:</strong><ul>${data.errors.map((e) => `<li>${escapeHtml(e)}</li>`).join("")}</ul></div>`;
      }
      if (data.warnings && data.warnings.length > 0) {
        html += `<div class="alert alert-warn"><strong>Academic Warnings:</strong><ul>${data.warnings.map((w) => `<li>${escapeHtml(w)}</li>`).join("")}</ul></div>`;
      }
      if ((!data.errors || data.errors.length === 0) && (!data.warnings || data.warnings.length === 0)) {
        html = '<div class="alert alert-success">All configuration checks passed. Ready to generate your Excel blueprint.</div>';
      }
      valBox.innerHTML = html;
      $("btn-generate-xlsx").disabled = !data.valid;
    } catch (err) {
      valBox.innerHTML = `<div class="alert alert-error">Could not reach validation server.</div>`;
    }
  }

  function goToStep(step) {
    if (step < 1 || step > TOTAL_STEPS) return;
    currentStep = step;
    showAlert(null);

    document.querySelectorAll(".wizard-step").forEach((sec) => {
      sec.classList.toggle("active", Number(sec.dataset.step) === currentStep);
    });
    document.querySelectorAll(".stepper-item").forEach((item) => {
      const s = Number(item.dataset.step);
      item.classList.toggle("active", s === currentStep);
      item.classList.toggle("completed", s < currentStep);
    });

    $("btn-prev").disabled = currentStep === 1;
    $("btn-next").classList.toggle("hidden", currentStep === TOTAL_STEPS);
    $("step-indicator-text").textContent = `Step ${currentStep} of ${TOTAL_STEPS}`;

    if (currentStep === 2) renderCoInputs();
    if (currentStep === 3) renderMappingMatrix();
    if (currentStep === 4) renderSyllabusTable();
    if (currentStep === 5) renderAssessments();
    if (currentStep === 7) renderReviewStep();
  }

  function escapeHtml(str) {
    return String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function extractErrorText(data) {
    if (typeof data.detail === "string") return data.detail;
    if (Array.isArray(data.detail)) {
      return data.detail.map((d) => `${(d.loc || []).slice(1).join(".")}: ${d.msg}`).join("; ");
    }
    if (data.detail && data.detail.errors) return data.detail.errors.join("; ");
    return "Invalid configuration input.";
  }

  // Event bindings
  $("btn-prev").addEventListener("click", () => goToStep(currentStep - 1));
  $("btn-next").addEventListener("click", () => {
    const err = validateStep(currentStep);
    if (err) {
      showAlert(err);
      return;
    }
    goToStep(currentStep + 1);
  });

  document.querySelectorAll(".stepper-item").forEach((item) => {
    item.addEventListener("click", () => {
      const target = Number(item.dataset.step);
      if (target > currentStep) {
        const err = validateStep(currentStep);
        if (err) {
          showAlert(err);
          return;
        }
      }
      goToStep(target);
    });
  });

  // CO count selector
  $("co-count-selector").querySelectorAll(".seg-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      state.num_cos = Number(btn.dataset.val);
      $("co-count-selector").querySelectorAll(".seg-btn").forEach((b) => b.classList.toggle("active", b === btn));
      renderCoInputs();
    });
  });

  // Mapping mode radio
  document.querySelectorAll('input[name="mapping_mode"]').forEach((rad) => {
    rad.addEventListener("change", (e) => {
      state.mapping_mode = e.target.value;
      renderMappingMatrix();
    });
  });

  // Syllabus add buttons
  $("btn-add-unit").addEventListener("click", () => {
    const unitCount = state.syllabus_topics.filter((t) => t.is_unit_header).length + 1;
    state.syllabus_topics.push({
      unit_or_subunit: `Unit ${unitCount}`,
      topic_title: "",
      load_type: "",
      hours: 0,
      is_unit_header: true,
      co_flags: [0, 0, 0, 0, 0, 0],
      po_pso_flags: Array(15).fill(0),
    });
    renderSyllabusTable();
  });

  $("btn-add-topic").addEventListener("click", () => {
    const topicCount = state.syllabus_topics.filter((t) => !t.is_unit_header).length + 1;
    state.syllabus_topics.push({
      unit_or_subunit: `T.${topicCount}`,
      topic_title: "",
      load_type: "Th",
      hours: 2,
      is_unit_header: false,
      co_flags: [1, 0, 0, 0, 0, 0],
      po_pso_flags: [1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0],
    });
    renderSyllabusTable();
  });

  // Assessment dynamic controls
  ["w_midsem", "w_assignment", "w_lab_tw", "w_viva", "w_univ_exam"].forEach((id) => {
    $(id).addEventListener("input", updateAssessmentBadges);
  });

  $("btn-add-question").addEventListener("click", () => {
    const idx = state.midsem_questions.length + 1;
    state.midsem_questions.push({
      label: `Q.${idx}`,
      max_marks: 5,
      bloom_level: "",
      mapped_co: Math.min(state.num_cos, idx),
    });
    renderAssessments();
  });

  $("btn-add-experiment").addEventListener("click", () => {
    const idx = state.lab_experiments.length + 1;
    state.lab_experiments.push({
      label: `EXP${idx}`,
      max_marks: 10,
      mapped_co: ((idx - 1) % state.num_cos) + 1,
    });
    renderAssessments();
  });

  $("btn-balance-viva").addEventListener("click", () => autoBalancePercentages("viva_co_percentages"));
  $("btn-balance-univ").addEventListener("click", () => autoBalancePercentages("univ_co_percentages"));

  // Student list mode & file upload
  document.querySelectorAll('input[name="student_mode"]').forEach((rad) => {
    rad.addEventListener("change", (e) => {
      $("student-input-panel").classList.toggle("hidden", e.target.value === "skip");
    });
  });
  $("student_enrollments_text").addEventListener("input", updateStudentStats);

  $("student_file_input").addEventListener("change", async (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const statusEl = $("upload-status");
    statusEl.textContent = "Parsing file...";
    const fd = new FormData();
    fd.append("file", file);
    try {
      const resp = await fetch("/api/parse-students", { method: "POST", body: fd });
      const data = await resp.json();
      if (!resp.ok) {
        statusEl.textContent = data.detail || "Upload failed.";
        return;
      }
      $("student_enrollments_text").value = data.enrollments.join("\n");
      updateStudentStats();
      statusEl.textContent = `Imported ${data.enrollments.length} enrollments from ${data.filename}` +
        (data.duplicates_removed ? ` (${data.duplicates_removed} duplicate(s) removed)` : "");
    } catch (err) {
      statusEl.textContent = "Error uploading file.";
    } finally {
      e.target.value = "";
    }
  });

  // Generate & Download XLSX
  $("btn-generate-xlsx").addEventListener("click", async () => {
    const btn = $("btn-generate-xlsx");
    const payload = buildPayload();
    btn.disabled = true;
    btn.textContent = "Generating Workbook...";
    $("generate-success-box").classList.add("hidden");

    try {
      const resp = await fetch("/api/generate", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload),
      });
      if (!resp.ok) {
        const errData = await resp.json().catch(() => ({}));
        showAlert(extractErrorText(errData));
        return;
      }
      const blob = await resp.blob();
      const disp = resp.headers.get("Content-Disposition") || "";
      const match = disp.match(/filename="?([^"]+)"?/i);
      const filename = match ? match[1] : `${payload.subject.subject_code || "CO_PO"}_Blueprint.xlsx`;

      if (lastDownloadUrl) URL.revokeObjectURL(lastDownloadUrl);
      lastDownloadUrl = URL.createObjectURL(blob);

      const link = $("manual-download-link");
      link.href = lastDownloadUrl;
      link.download = filename;

      const tempA = document.createElement("a");
      tempA.href = lastDownloadUrl;
      tempA.download = filename;
      document.body.appendChild(tempA);
      tempA.click();
      tempA.remove();

      $("generate-success-box").classList.remove("hidden");
    } catch (err) {
      showAlert("Network error while generating the Excel blueprint.");
    } finally {
      btn.disabled = false;
      btn.textContent = "Generate Excel Blueprint (.xlsx)";
    }
  });

  // Optional demo preset button
  $("btn-load-demo").addEventListener("click", () => {
    $("instructor_name").value = "Prof. A. K. Mehta";
    $("subject_code").value = "3140702";
    $("subject_name").value = "OPERATING SYSTEMS";
    $("academic_term").value = "EVEN";
    $("academic_year").value = "2025-26";
    state.num_cos = 4;
    $("co-count-selector").querySelectorAll(".seg-btn").forEach((b) => {
      b.classList.toggle("active", Number(b.dataset.val) === 4);
    });
    const sampleCos = [
      "Explain operating system architecture, system calls, and process states.",
      "Apply CPU scheduling algorithms and resolve process synchronization problems.",
      "Analyze deadlock handling and virtual memory page replacement strategies.",
      "Design file system allocation and disk scheduling mechanisms.",
    ];
    sampleCos.forEach((txt, i) => {
      state.course_outcomes[i].description = txt;
      state.course_outcomes[i].justification = txt;
    });
    state.syllabus_topics = [
      { unit_or_subunit: "Unit 1", topic_title: "", load_type: "", hours: 0, is_unit_header: true, co_flags: [0,0,0,0,0,0], po_pso_flags: Array(15).fill(0) },
      { unit_or_subunit: "1.1", topic_title: "OS Overview & Process Management", load_type: "Th", hours: 8, is_unit_header: false, co_flags: [1,0,0,0,0,0], po_pso_flags: [1,1,0,0,0,0,0,0,0,0,0,1,1,0,0] },
      { unit_or_subunit: "Unit 2", topic_title: "", load_type: "", hours: 0, is_unit_header: true, co_flags: [0,0,0,0,0,0], po_pso_flags: Array(15).fill(0) },
      { unit_or_subunit: "2.1", topic_title: "CPU Scheduling & Synchronization", load_type: "Th", hours: 10, is_unit_header: false, co_flags: [0,1,0,0,0,0], po_pso_flags: [1,1,1,0,0,0,0,0,0,0,0,0,1,0,0] },
      { unit_or_subunit: "Unit 3", topic_title: "", load_type: "", hours: 0, is_unit_header: true, co_flags: [0,0,0,0,0,0], po_pso_flags: Array(15).fill(0) },
      { unit_or_subunit: "3.1", topic_title: "Memory Management & Paging", load_type: "Th", hours: 10, is_unit_header: false, co_flags: [0,0,1,0,0,0], po_pso_flags: [1,1,1,1,0,0,0,0,0,0,0,0,0,1,0] },
      { unit_or_subunit: "Pr.1", topic_title: "Linux Shell & Process Forking Lab", load_type: "Pr", hours: 6, is_unit_header: false, co_flags: [0,0,0,1,0,0], po_pso_flags: [1,0,1,0,1,0,0,0,1,0,0,1,1,0,0] },
    ];
    state.midsem_questions = [
      { label: "Q.1", max_marks: 7.5, bloom_level: "Understand", mapped_co: 1 },
      { label: "Q.2", max_marks: 7.5, bloom_level: "Apply", mapped_co: 2 },
      { label: "Q.3", max_marks: 7.5, bloom_level: "Analyze", mapped_co: 3 },
      { label: "Q.4", max_marks: 7.5, bloom_level: "Apply", mapped_co: 4 },
    ];
    state.viva_co_percentages = [25, 25, 25, 25, 0, 0];
    state.univ_co_percentages = [25, 25, 25, 25, 0, 0];
    goToStep(currentStep);
  });

  // Initial render
  goToStep(1);
})();
