(function () {
  "use strict";

  const STORAGE_KEY = "vku_exam_schedule_selections_v1";

  const state = {
    workbook: null,
    fileName: "",
    sheetName: "",
    parsed: null,
    selections: new Map(), // subjectKey -> { classLabel, groupLabel }
    searchQuery: "",
    khoaFilter: "ALL",
    chipFilter: "all",
    applyJpUpdates: true,
    viewMode: "timeline" // 'timeline' | 'table'
  };

  const els = {
    btnLoadPreset: document.getElementById("btnLoadPreset"),
    btnClearSaved: document.getElementById("btnClearSaved"),
    chkApplyJpUpdates: document.getElementById("chkApplyJpUpdates"),
    jpSyncStatus: document.getElementById("jpSyncStatus"),
    sheetSelectorWrap: document.getElementById("sheetSelectorWrap"),
    sheetSelect: document.getElementById("sheetSelect"),
    dropZone: document.getElementById("dropZone"),
    fileInput: document.getElementById("fileInput"),
    btnBrowseFile: document.getElementById("btnBrowseFile"),
    fileStatusBar: document.getElementById("fileStatusBar"),
    fileStatusText: document.getElementById("fileStatusText"),
    fileStatsText: document.getElementById("fileStatsText"),
    workspaceGrid: document.getElementById("workspaceGrid"),
    subjectCountBadge: document.getElementById("subjectCountBadge"),
    searchInput: document.getElementById("searchInput"),
    khoaFilter: document.getElementById("khoaFilter"),
    selectedChipCount: document.getElementById("selectedChipCount"),
    subjectList: document.getElementById("subjectList"),
    summarySubtitle: document.getElementById("summarySubtitle"),
    btnViewToggle: document.getElementById("btnViewToggle"),
    btnCopyText: document.getElementById("btnCopyText"),
    btnExportIcs: document.getElementById("btnExportIcs"),
    btnPrint: document.getElementById("btnPrint"),
    conflictAlert: document.getElementById("conflictAlert"),
    summaryStats: document.getElementById("summaryStats"),
    summaryEmpty: document.getElementById("summaryEmpty"),
    timelineView: document.getElementById("timelineView"),
    tableView: document.getElementById("tableView"),
    unscheduledSection: document.getElementById("unscheduledSection"),
    toast: document.getElementById("toast")
  };

  let toastTimer = null;
  function showToast(msg) {
    els.toast.textContent = msg;
    els.toast.classList.remove("hidden");
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => {
      els.toast.classList.add("hidden");
    }, 2800);
  }

  function escapeHtml(str) {
    return String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function saveSelections() {
    try {
      const obj = {};
      for (const [k, v] of state.selections.entries()) {
        obj[k] = v;
      }
      localStorage.setItem(STORAGE_KEY, JSON.stringify(obj));
    } catch (_) {
      // Ignore storage errors
    }
  }

  function loadSavedSelections() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (!raw) return;
      const obj = JSON.parse(raw);
      state.selections.clear();
      for (const [k, v] of Object.entries(obj)) {
        if (v && typeof v.classLabel === "string") {
          state.selections.set(k, v);
        }
      }
    } catch (_) {
      // Ignore storage errors
    }
  }

  function reconcileSelectionsWithParsed() {
    if (!state.parsed) return;
    const validKeys = new Map(state.parsed.subjects.map((s) => [s.key, s]));
    for (const [key, sel] of Array.from(state.selections.entries())) {
      const subj = validKeys.get(key);
      if (!subj) {
        state.selections.delete(key);
        continue;
      }
      const cls = subj.classes.find((c) => c.label === sel.classLabel) || subj.classes[0];
      if (!cls) {
        state.selections.delete(key);
        continue;
      }
      const hasGroup =
        sel.groupLabel === "__ALL__" || cls.groups.some((g) => g.label === sel.groupLabel);
      const groupLabel = hasGroup ? sel.groupLabel : cls.groups[0]?.label || "__ALL__";
      state.selections.set(key, { classLabel: cls.label, groupLabel });
    }
    saveSelections();
  }

  function loadRowsIntoApp(rows, meta) {
    const parsed = window.ScheduleParser.parseScheduleRows(rows, meta);
    state.parsed = parsed;
    state.fileName = meta.fileName || "Lịch thi";
    state.sheetName = meta.sheetName || "";

    reconcileSelectionsWithParsed();
    populateKhoaFilter();
    updateFileStatusBar();
    updateJpSyncBanner();

    els.workspaceGrid.classList.remove("hidden");
    renderSubjectList();
    renderSummary();
  }

  function loadPresetSchedule() {
    if (!window.PRESET_SCHEDULE || !Array.isArray(window.PRESET_SCHEDULE.rows)) {
      showToast("Không tìm thấy dữ liệu preset.");
      return;
    }
    state.workbook = null;
    els.sheetSelectorWrap.classList.add("hidden");
    loadRowsIntoApp(window.PRESET_SCHEDULE.rows, {
      fileName: window.PRESET_SCHEDULE.title || "Lịch thi Google Sheets Đợt 1",
      sheetName: window.PRESET_SCHEDULE.sheetName || "1. LICH THI K2324_DOT 1",
      source: "Google Sheets"
    });
    showToast("Đã nạp lịch thi Đợt 1 từ Google Sheets!");
  }

  function handleFile(file) {
    if (!file) return;
    const ext = file.name.split(".").pop().toLowerCase();

    if (ext === "csv") {
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const rows = window.ScheduleParser.parseCsv(e.target.result);
          state.workbook = null;
          els.sheetSelectorWrap.classList.add("hidden");
          loadRowsIntoApp(rows, { fileName: file.name, sheetName: "CSV", source: "File tải lên" });
          showToast(`Đã đọc xong file ${file.name}`);
        } catch (err) {
          showToast(err.message || "Không đọc được file CSV.");
        }
      };
      reader.readAsText(file, "utf-8");
      return;
    }

    if (ext === "xlsx" || ext === "xls") {
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const wb = window.XLSX.read(new Uint8Array(e.target.result), { type: "array" });
          state.workbook = wb;
          populateSheetSelector(wb);
          // Prefer sheet containing "LICH THI" if present
          const preferred =
            wb.SheetNames.find((n) => window.ScheduleParser.foldHeader(n).includes("lich thi")) ||
            wb.SheetNames[0];
          els.sheetSelect.value = preferred;
          loadWorkbookSheet(preferred, file.name);
          showToast(`Đã đọc xong file ${file.name}`);
        } catch (err) {
          showToast(err.message || "Không đọc được file Excel.");
        }
      };
      reader.readAsArrayBuffer(file);
      return;
    }

    showToast("Vui lòng chọn file .xlsx, .xls hoặc .csv");
  }

  function populateSheetSelector(wb) {
    if (!wb || wb.SheetNames.length <= 1) {
      els.sheetSelectorWrap.classList.add("hidden");
      return;
    }
    els.sheetSelect.innerHTML = wb.SheetNames.map(
      (n) => `<option value="${escapeHtml(n)}">${escapeHtml(n)}</option>`
    ).join("");
    els.sheetSelectorWrap.classList.remove("hidden");
  }

  function loadWorkbookSheet(sheetName, fileName) {
    if (!state.workbook) return;
    const ws = state.workbook.Sheets[sheetName];
    if (!ws) return;
    try {
      const rows = window.ScheduleParser.sheetToRows(ws);
      loadRowsIntoApp(rows, { fileName: fileName || state.fileName, sheetName, source: "Excel" });
    } catch (err) {
      showToast(err.message || `Sheet "${sheetName}" không đúng định dạng lịch thi.`);
    }
  }

  function populateKhoaFilter() {
    if (!state.parsed) return;
    const khoaSet = new Set();
    for (const s of state.parsed.subjects) {
      s.khoas.forEach((k) => khoaSet.add(k));
    }
    const sorted = Array.from(khoaSet).sort((a, b) => a.localeCompare(b, "vi", { numeric: true }));
    els.khoaFilter.innerHTML =
      `<option value="ALL">Tất cả khóa</option>` +
      sorted.map((k) => `<option value="${escapeHtml(k)}">Khóa ${escapeHtml(k)}</option>`).join("");
  }

  function updateFileStatusBar() {
    if (!state.parsed) {
      els.fileStatusBar.classList.add("hidden");
      return;
    }
    const { subjects, exams } = state.parsed;
    const scheduledCount = exams.filter((e) => e.hasDate).length;
    els.fileStatusText.textContent = `${state.fileName}${state.sheetName ? " · Sheet: " + state.sheetName : ""}`;
    els.fileStatsText.textContent = `${subjects.length} môn học · ${scheduledCount} ca thi đã xếp lịch`;
    els.fileStatusBar.classList.remove("hidden");
  }

  function updateJpSyncBanner() {
    if (!state.parsed) {
      els.jpSyncStatus.textContent = "";
      return;
    }
    const statuses = state.parsed.jpStatus;
    const found = statuses.filter((s) => s.foundCount > 0);
    if (found.length === 0) {
      els.jpSyncStatus.textContent = "";
      return;
    }
    const mismatched = found.filter((s) => !s.allMatchDate);
    if (mismatched.length === 0) {
      els.jpSyncStatus.innerHTML = `✅ <strong>File hiện tại đã khớp 100%</strong> với các mốc ngày đổi lịch Tiếng Nhật (07/12, 14/12, 15/12, 17/12).`;
    } else {
      const list = mismatched.map((m) => m.label).join("; ");
      els.jpSyncStatus.innerHTML = `⚠️ File đang mở có ngày khác với thông báo mới ở: <strong>${escapeHtml(list)}</strong>. Bật tùy chọn bên trên để hiển thị ngày cập nhật mới.`;
    }
  }

  function getFilteredSubjects() {
    if (!state.parsed) return [];
    const q = window.ScheduleParser.foldHeader(state.searchQuery);
    return state.parsed.subjects.filter((s) => {
      if (state.chipFilter === "selected" && !state.selections.has(s.key)) return false;
      if (state.chipFilter === "jp" && !s.isJapanese) return false;
      if (state.khoaFilter !== "ALL" && !s.khoas.includes(state.khoaFilter)) return false;

      if (q) {
        const hay = window.ScheduleParser.foldHeader(
          `${s.mhp} ${s.name} ${s.teachers.join(" ")} ${s.classes.map((c) => c.label).join(" ")}`
        );
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }

  function renderSubjectList() {
    if (!state.parsed) return;
    const list = getFilteredSubjects();
    els.subjectCountBadge.textContent = `${list.length} / ${state.parsed.subjects.length} môn`;
    els.selectedChipCount.textContent = String(state.selections.size);

    if (list.length === 0) {
      els.subjectList.innerHTML = `<div class="empty-state" style="padding:28px 10px;"><p>Không tìm thấy môn nào phù hợp</p><span>Thử xóa bộ lọc hoặc từ khóa tìm kiếm.</span></div>`;
      return;
    }

    const html = list
      .map((s) => {
        const sel = state.selections.get(s.key);
        const isSelected = Boolean(sel);
        const totalSessions = s.classes.reduce((acc, c) => acc + c.groups.length, 0);
        const khoaText = s.khoas.length ? `Khóa ${s.khoas.join(", ")}` : "";
        const teacherText = s.teachers.slice(0, 2).join(", ") + (s.teachers.length > 2 ? "..." : "");

        let controlsHtml = "";
        if (isSelected) {
          const selectedClass =
            s.classes.find((c) => c.label === sel.classLabel) || s.classes[0];
          const classOptions = s.classes
            .map(
              (c) =>
                `<option value="${escapeHtml(c.label)}" ${
                  c.label === selectedClass.label ? "selected" : ""
                }>Lớp ${escapeHtml(c.label)}</option>`
            )
            .join("");

          const groups = selectedClass ? selectedClass.groups : [];
          const hasMultipleGroups = groups.length > 1;
          const groupOptions = [
            ...(hasMultipleGroups
              ? [
                  `<option value="__ALL__" ${
                    sel.groupLabel === "__ALL__" ? "selected" : ""
                  }>Tất cả nhóm (${groups.length})</option>`
                ]
              : []),
            ...groups.map((g) => {
              const firstExam = g.exams[0];
              const extra = firstExam?.phongThi ? ` — ${firstExam.phongThi}` : "";
              return `<option value="${escapeHtml(g.label)}" ${
                g.label === sel.groupLabel ? "selected" : ""
              }>${escapeHtml(g.label)}${escapeHtml(extra)}</option>`;
            })
          ].join("");

          const previewExams = getExamsForSelection(s, sel);
          const previewLines = previewExams
            .map((e) => {
              const effective = getEffectiveExam(e);
              if (!effective.hasDate) {
                return `<div class="preview-row"><span>⏳ Chưa có lịch cụ thể</span><span>${escapeHtml(effective.ghiChu || "Khoa xếp lịch")}</span></div>`;
              }
              return `<div class="preview-row"><span>📅 ${escapeHtml(effective.dateDisplay)} · ${escapeHtml(effective.thoiGianThi || effective.tgVaoPhong)} (${escapeHtml(effective.hinhThuc || "Thi")})</span><strong>${escapeHtml(effective.phongThi || "Chưa có phòng")}</strong></div>`;
            })
            .join("");

          controlsHtml = `
            <div class="subject-controls">
              <div class="control-grid">
                <div class="control-field">
                  <label>Lớp học phần</label>
                  <select class="sel-class" data-key="${escapeHtml(s.key)}">${classOptions}</select>
                </div>
                <div class="control-field">
                  <label>Nhóm thứ tự</label>
                  <select class="sel-group" data-key="${escapeHtml(s.key)}">${groupOptions}</select>
                </div>
              </div>
              <div class="selection-preview">${previewLines}</div>
            </div>
          `;
        }

        return `
          <div class="subject-item ${isSelected ? "selected" : ""}" data-subject-key="${escapeHtml(s.key)}">
            <label class="subject-top">
              <input type="checkbox" class="chk-subject" data-key="${escapeHtml(s.key)}" ${isSelected ? "checked" : ""} />
              <div class="subject-meta">
                <div class="subject-title-row">
                  ${s.mhp ? `<span class="mhp-tag">${escapeHtml(s.mhp)}</span>` : ""}
                  <span class="subject-name">${escapeHtml(s.name)}</span>
                  ${s.isJapanese ? `<span class="badge badge-amber">Tiếng Nhật</span>` : ""}
                </div>
                <div class="subject-sub">
                  ${s.classes.length} lớp (${totalSessions} nhóm/ca)${khoaText ? " · " + escapeHtml(khoaText) : ""}${teacherText ? " · GV: " + escapeHtml(teacherText) : ""}
                </div>
              </div>
            </label>
            ${controlsHtml}
          </div>
        `;
      })
      .join("");

    els.subjectList.innerHTML = html;
  }

  function getExamsForSelection(subject, sel) {
    if (!subject || !sel) return [];
    const cls = subject.classes.find((c) => c.label === sel.classLabel) || subject.classes[0];
    if (!cls) return [];
    if (sel.groupLabel === "__ALL__") {
      return cls.groups.flatMap((g) =>
        g.exams.map((e) => ({ ...e, _selectedSubject: subject.name, _selectedClass: cls.label, _selectedGroup: g.label }))
      );
    }
    const grp = cls.groups.find((g) => g.label === sel.groupLabel) || cls.groups[0];
    if (!grp) return [];
    return grp.exams.map((e) => ({
      ...e,
      _selectedSubject: subject.name,
      _selectedClass: cls.label,
      _selectedGroup: grp.label
    }));
  }

  function getEffectiveExam(exam) {
    if (!state.applyJpUpdates || !exam.jpUpdate) {
      return { ...exam, _jpOverriddenDate: false, _jpBadge: "" };
    }
    const upd = exam.jpUpdate;
    const dateChanged = exam.dateDisplay !== upd.expectedDate;
    const dateInfo = dateChanged
      ? window.ScheduleParser.parseExamDate(upd.expectedDate)
      : { iso: exam.dateIso, display: exam.dateDisplay, weekday: exam.weekday, valid: exam.hasDate };

    return {
      ...exam,
      dateIso: dateInfo.iso,
      dateDisplay: dateInfo.display,
      weekday: dateInfo.weekday,
      hasDate: dateInfo.valid,
      _jpOverriddenDate: dateChanged,
      _jpBadge: upd.badge
    };
  }

  function getSelectedExamEntries() {
    if (!state.parsed) return [];
    const seen = new Map();
    const subjectByKey = new Map(state.parsed.subjects.map((s) => [s.key, s]));

    for (const [key, sel] of state.selections.entries()) {
      const subj = subjectByKey.get(key);
      if (!subj) continue;
      const rawExams = getExamsForSelection(subj, sel);
      for (const raw of rawExams) {
        const eff = getEffectiveExam(raw);
        // Deduplicate if both parts of a combined subject row were selected
        const dedupeKey = `${eff.id}__${eff._selectedSubject}`;
        if (!seen.has(dedupeKey)) {
          seen.set(dedupeKey, eff);
        }
      }
    }

    return Array.from(seen.values());
  }

  function detectConflicts(scheduled) {
    const conflictIds = new Set();
    const messages = [];

    for (let i = 0; i < scheduled.length; i++) {
      for (let j = i + 1; j < scheduled.length; j++) {
        const a = scheduled[i];
        const b = scheduled[j];
        if (a.dateIso !== b.dateIso) continue;
        if (a.startMinutes === null || b.startMinutes === null) continue;
        const aEnd = a.startMinutes + a.durationMinutes;
        const bEnd = b.startMinutes + b.durationMinutes;
        if (a.startMinutes < bEnd && b.startMinutes < aEnd) {
          conflictIds.add(a.id);
          conflictIds.add(b.id);
          messages.push(
            `Ngày ${a.dateDisplay}: "${a._selectedSubject}" (${a.thoiGianThi || a.tgVaoPhong}) trùng/sát giờ với "${b._selectedSubject}" (${b.thoiGianThi || b.tgVaoPhong}).`
          );
        }
      }
    }

    return { conflictIds, messages };
  }

  function getCampusHint(room) {
    const r = (room || "").toUpperCase();
    if (r.startsWith("V.")) return "Khu V (Việt - Hàn)";
    if (r.startsWith("K.")) return "Khu K";
    if (r.startsWith("B.")) return "Khu B";
    return "";
  }

  function renderSummary() {
    if (!state.parsed) return;
    const entries = getSelectedExamEntries();
    const scheduled = entries
      .filter((e) => e.hasDate)
      .sort((a, b) => {
        if (a.dateIso !== b.dateIso) return a.dateIso.localeCompare(b.dateIso);
        const ta = a.startMinutes ?? 9999;
        const tb = b.startMinutes ?? 9999;
        if (ta !== tb) return ta - tb;
        return a._selectedSubject.localeCompare(b._selectedSubject, "vi");
      });

    const unscheduled = entries.filter((e) => !e.hasDate);
    const hasAny = entries.length > 0;

    els.btnCopyText.disabled = !hasAny;
    els.btnExportIcs.disabled = scheduled.length === 0;
    els.btnPrint.disabled = !hasAny;

    if (!hasAny) {
      els.summarySubtitle.textContent = "Chọn môn học và lớp/nhóm ở cột bên trái để tổng hợp";
      els.summaryEmpty.classList.remove("hidden");
      els.summaryStats.classList.add("hidden");
      els.conflictAlert.classList.add("hidden");
      els.timelineView.classList.add("hidden");
      els.tableView.classList.add("hidden");
      els.unscheduledSection.classList.add("hidden");
      return;
    }

    els.summaryEmpty.classList.add("hidden");
    const uniqueDays = new Set(scheduled.map((e) => e.dateIso)).size;
    els.summarySubtitle.textContent = `Đã chọn ${state.selections.size} môn · ${scheduled.length} buổi thi có lịch cố định`;

    const { conflictIds, messages } = detectConflicts(scheduled);
    if (messages.length > 0) {
      els.conflictAlert.innerHTML = `<strong>⚠️ Phát hiện ${messages.length} cặp trùng giờ thi:</strong>${messages
        .map((m) => `<div>• ${escapeHtml(m)}</div>`)
        .join("")}`;
      els.conflictAlert.classList.remove("hidden");
    } else {
      els.conflictAlert.classList.add("hidden");
    }

    const firstDay = scheduled[0]?.dateDisplay || "—";
    const lastDay = scheduled[scheduled.length - 1]?.dateDisplay || "—";
    els.summaryStats.innerHTML = `
      <div class="stat-box"><div class="stat-label">Số môn đã chọn</div><div class="stat-val">${state.selections.size}</div></div>
      <div class="stat-box"><div class="stat-label">Tổng buổi thi</div><div class="stat-val">${scheduled.length}</div></div>
      <div class="stat-box"><div class="stat-label">Số ngày đi thi</div><div class="stat-val">${uniqueDays}</div></div>
      <div class="stat-box"><div class="stat-label">Khoảng thời gian</div><div class="stat-val" style="font-size:0.95rem">${escapeHtml(firstDay)} → ${escapeHtml(lastDay)}</div></div>
    `;
    els.summaryStats.classList.remove("hidden");

    if (state.viewMode === "timeline") {
      renderTimelineView(scheduled, conflictIds);
      els.timelineView.classList.remove("hidden");
      els.tableView.classList.add("hidden");
      els.btnViewToggle.textContent = "Dạng bảng";
    } else {
      renderTableView(scheduled, conflictIds);
      els.tableView.classList.remove("hidden");
      els.timelineView.classList.add("hidden");
      els.btnViewToggle.textContent = "Dạng dòng thời gian";
    }

    if (unscheduled.length > 0) {
      els.unscheduledSection.innerHTML = `
        <h3>⏳ Học phần chưa có ngày/phòng cố định (${unscheduled.length})</h3>
        <div class="exam-card-list">
          ${unscheduled
            .map(
              (e) => `
            <div class="exam-card">
              <div class="exam-time-col">
                <span class="exam-time-main" style="font-size:0.95rem;color:#64748b">Chờ lịch khoa</span>
              </div>
              <div class="exam-info-col">
                <div class="exam-title-line">
                  ${e.mhp ? `<span class="mhp-tag">${escapeHtml(e.mhp)}</span>` : ""}
                  <span class="exam-subject-name">${escapeHtml(e._selectedSubject)}</span>
                </div>
                <div class="exam-details-grid">
                  <span>Lớp: <strong>${escapeHtml(e._selectedClass)}</strong></span>
                  ${e.giangVien ? `<span>GV/Khoa: <strong>${escapeHtml(e.giangVien.replace(/\n/g, ", "))}</strong></span>` : ""}
                </div>
                ${e.ghiChu ? `<div class="exam-note">${escapeHtml(e.ghiChu)}</div>` : ""}
              </div>
              <div class="exam-room-col"><span class="badge badge-amber">Hội đồng / Chờ lịch</span></div>
            </div>
          `
            )
            .join("")}
        </div>
      `;
      els.unscheduledSection.classList.remove("hidden");
    } else {
      els.unscheduledSection.classList.add("hidden");
    }
  }

  function renderTimelineView(scheduled, conflictIds) {
    if (scheduled.length === 0) {
      els.timelineView.innerHTML = "";
      return;
    }

    const byDay = [];
    for (const item of scheduled) {
      const last = byDay[byDay.length - 1];
      if (last && last.dateIso === item.dateIso) {
        last.items.push(item);
      } else {
        byDay.push({
          dateIso: item.dateIso,
          dateDisplay: item.dateDisplay,
          weekday: item.weekday,
          items: [item]
        });
      }
    }

    let html = "";
    for (let i = 0; i < byDay.length; i++) {
      const day = byDay[i];
      let gapText = "";
      if (i > 0) {
        const prev = new Date(byDay[i - 1].dateIso);
        const curr = new Date(day.dateIso);
        const diffDays = Math.round((curr - prev) / (1000 * 60 * 60 * 24));
        if (diffDays === 1) gapText = "Liên tiếp ngày hôm sau";
        else if (diffDays > 1) gapText = `Cách ${diffDays} ngày`;
      } else {
        gapText = "Ngày thi đầu tiên";
      }

      const cardsHtml = day.items
        .map((e) => {
          const isConflict = conflictIds.has(e.id);
          const campus = getCampusHint(e.phongThi);
          const badges = [];
          if (e.hinhThuc) badges.push(`<span class="badge badge-blue">${escapeHtml(e.hinhThuc)}</span>`);
          if (e._jpBadge) badges.push(`<span class="badge badge-amber">${escapeHtml(e._jpBadge)}</span>`);
          if (e.thiNghe) badges.push(`<span class="badge badge-purple">🎧 ${escapeHtml(e.thiNghe)}</span>`);
          if (isConflict) badges.push(`<span class="badge badge-red">⚠️ Trùng giờ</span>`);

          const noteParts = [];
          if (e._jpOverriddenDate) {
            noteParts.push(`Đã cập nhật theo thông báo mới (file gốc ghi: ${e.rawNgay || "chưa rõ"})`);
          }
          if (e.ghiChu) noteParts.push(e.ghiChu.replace(/\n+/g, " · "));

          return `
            <div class="exam-card ${isConflict ? "has-conflict" : ""}">
              <div class="exam-time-col">
                <div class="exam-time-main">${escapeHtml(e.thoiGianThi || e.tgVaoPhong || "—")}</div>
                ${e.tgVaoPhong ? `<div class="exam-time-sub">Vào phòng: <strong>${escapeHtml(e.tgVaoPhong)}</strong></div>` : ""}
                ${e.thoiLuong ? `<div class="exam-duration">⏱ ${escapeHtml(e.thoiLuong)}</div>` : ""}
              </div>
              <div class="exam-info-col">
                <div class="exam-title-line">
                  ${e.mhp ? `<span class="mhp-tag">${escapeHtml(e.mhp)}</span>` : ""}
                  <span class="exam-subject-name">${escapeHtml(e._selectedSubject)}</span>
                  ${badges.join("")}
                </div>
                <div class="exam-details-grid">
                  <span>Lớp: <strong>${escapeHtml(e._selectedClass)}</strong></span>
                  <span>Nhóm: <strong>${escapeHtml(e._selectedGroup)}</strong></span>
                  ${e.dsdThi ? `<span>DSD: <strong>${escapeHtml(e.dsdThi.replace(/\n+/g, " "))}</strong></span>` : ""}
                  ${e.giangVien ? `<span>GV: <strong>${escapeHtml(e.giangVien.replace(/\n+/g, ", "))}</strong></span>` : ""}
                </div>
                ${noteParts.length ? `<div class="exam-note">${escapeHtml(noteParts.join(" — "))}</div>` : ""}
              </div>
              <div class="exam-room-col">
                <div class="room-pill">${escapeHtml(e.phongThi || "Chưa có phòng")}</div>
                ${campus ? `<span class="campus-hint">${escapeHtml(campus)}</span>` : ""}
                ${e.svPhong ? `<span class="campus-hint">${escapeHtml(e.svPhong)} SV/phòng</span>` : ""}
              </div>
            </div>
          `;
        })
        .join("");

      html += `
        <div class="day-group">
          <div class="day-header">
            <span>📅 ${escapeHtml(day.weekday)}, ${escapeHtml(day.dateDisplay)} (${day.items.length} ca thi)</span>
            <span class="day-gap">${escapeHtml(gapText)}</span>
          </div>
          <div class="exam-card-list">${cardsHtml}</div>
        </div>
      `;
    }

    els.timelineView.innerHTML = html;
  }

  function renderTableView(scheduled, conflictIds) {
    const rowsHtml = scheduled
      .map((e, idx) => {
        const isConflict = conflictIds.has(e.id);
        return `
          <tr class="${isConflict ? "conflict-row" : ""}">
            <td>${idx + 1}</td>
            <td><strong>${escapeHtml(e.dateDisplay)}</strong><br><small>${escapeHtml(e.weekday)}</small></td>
            <td>Vào: ${escapeHtml(e.tgVaoPhong || "—")}<br><strong>Thi: ${escapeHtml(e.thoiGianThi || "—")}</strong><br><small>${escapeHtml(e.thoiLuong)}</small></td>
            <td><span class="room-pill" style="font-size:0.84rem;padding:4px 8px;">${escapeHtml(e.phongThi || "—")}</span></td>
            <td>${e.mhp ? `<span class="mhp-tag">${escapeHtml(e.mhp)}</span> ` : ""}<strong>${escapeHtml(e._selectedSubject)}</strong>${e._jpBadge ? ` <span class="badge badge-amber">${escapeHtml(e._jpBadge)}</span>` : ""}</td>
            <td>${escapeHtml(e._selectedClass)}<br><small>${escapeHtml(e._selectedGroup)} (${escapeHtml(e.dsdThi.replace(/\n+/g, " "))})</small></td>
            <td>${escapeHtml(e.hinhThuc)}${e.thiNghe ? `<br><small>🎧 ${escapeHtml(e.thiNghe)}</small>` : ""}</td>
            <td>${escapeHtml(e.ghiChu.replace(/\n+/g, " "))}</td>
          </tr>
        `;
      })
      .join("");

    els.tableView.innerHTML = `
      <table class="summary-table">
        <thead>
          <tr>
            <th>#</th>
            <th>Ngày thi</th>
            <th>Giờ thi</th>
            <th>Phòng thi</th>
            <th>Môn học</th>
            <th>Lớp / Nhóm</th>
            <th>Hình thức</th>
            <th>Ghi chú</th>
          </tr>
        </thead>
        <tbody>${rowsHtml}</tbody>
      </table>
    `;
  }

  function buildPlainTextSummary() {
    const entries = getSelectedExamEntries().sort((a, b) => {
      if (!a.hasDate && !b.hasDate) return 0;
      if (!a.hasDate) return 1;
      if (!b.hasDate) return -1;
      if (a.dateIso !== b.dateIso) return a.dateIso.localeCompare(b.dateIso);
      return (a.startMinutes ?? 9999) - (b.startMinutes ?? 9999);
    });

    const lines = ["LỊCH THI CHI TIẾT CỦA TÔI", "========================"];
    entries.forEach((e, idx) => {
      if (e.hasDate) {
        lines.push(
          `${idx + 1}. [${e.weekday}, ${e.dateDisplay}] ${e.thoiGianThi || e.tgVaoPhong} (vào phòng ${e.tgVaoPhong || "—"}) | Phòng: ${e.phongThi || "—"} | ${e._selectedSubject} - Lớp ${e._selectedClass} (${e._selectedGroup}) | ${e.hinhThuc}${e._jpBadge ? " [" + e._jpBadge + "]" : ""}${e.thiNghe ? " | " + e.thiNghe : ""}`
        );
      } else {
        lines.push(
          `${idx + 1}. [Chờ lịch] ${e._selectedSubject} - Lớp ${e._selectedClass} | ${e.ghiChu || "Khoa phối hợp lên lịch"}`
        );
      }
    });
    return lines.join("\n");
  }

  function exportIcs() {
    const scheduled = getSelectedExamEntries().filter((e) => e.hasDate);
    if (scheduled.length === 0) return;

    const pad2 = (n) => String(n).padStart(2, "0");
    const fmtDt = (iso, mins) => {
      const [y, m, d] = iso.split("-");
      const h = Math.floor(mins / 60);
      const min = mins % 60;
      return `${y}${m}${d}T${pad2(h)}${pad2(min)}00`;
    };

    const events = scheduled.map((e, idx) => {
      const start = e.startMinutes ?? 450;
      const end = start + (e.durationMinutes || 90);
      const desc = [
        `Mã HP: ${e.mhp}`,
        `Lớp: ${e._selectedClass} (${e._selectedGroup})`,
        `DSD: ${e.dsdThi.replace(/\n+/g, " ")}`,
        `Hình thức: ${e.hinhThuc}${e._jpBadge ? " - " + e._jpBadge : ""}`,
        e.tgVaoPhong ? `Giờ vào phòng: ${e.tgVaoPhong}` : "",
        e.ghiChu ? `Ghi chú: ${e.ghiChu.replace(/\n+/g, " ")}` : ""
      ]
        .filter(Boolean)
        .join("\\n");

      return [
        "BEGIN:VEVENT",
        `UID:exam-${e.dateIso}-${idx}@lichthi.local`,
        `DTSTART;TZID=Asia/Ho_Chi_Minh:${fmtDt(e.dateIso, start)}`,
        `DTEND;TZID=Asia/Ho_Chi_Minh:${fmtDt(e.dateIso, end)}`,
        `SUMMARY:Thi ${e._selectedSubject} (${e.phongThi || "Chưa có phòng"})`,
        `LOCATION:${(e.phongThi || "").replace(/,/g, "\\,")}`,
        `DESCRIPTION:${desc}`,
        "END:VEVENT"
      ].join("\r\n");
    });

    const ics = [
      "BEGIN:VCALENDAR",
      "VERSION:2.0",
      "PRODID:-//LichThiCaNhan//VI",
      ...events,
      "END:VCALENDAR"
    ].join("\r\n");

    const blob = new Blob([ics], { type: "text/calendar;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "lich_thi_ca_nhan.ics";
    a.click();
    URL.revokeObjectURL(url);
    showToast("Đã tải file lich_thi_ca_nhan.ics!");
  }

  // Event listeners
  els.btnLoadPreset.addEventListener("click", loadPresetSchedule);

  els.btnClearSaved.addEventListener("click", () => {
    state.selections.clear();
    saveSelections();
    renderSubjectList();
    renderSummary();
    showToast("Đã xóa toàn bộ môn học đã chọn.");
  });

  els.chkApplyJpUpdates.addEventListener("change", (e) => {
    state.applyJpUpdates = e.target.checked;
    renderSubjectList();
    renderSummary();
  });

  els.sheetSelect.addEventListener("change", (e) => {
    loadWorkbookSheet(e.target.value, state.fileName);
  });

  els.btnBrowseFile.addEventListener("click", (e) => {
    e.stopPropagation();
    els.fileInput.click();
  });

  els.dropZone.addEventListener("click", () => els.fileInput.click());
  els.dropZone.addEventListener("keydown", (e) => {
    if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      els.fileInput.click();
    }
  });

  els.fileInput.addEventListener("change", (e) => {
    if (e.target.files && e.target.files[0]) {
      handleFile(e.target.files[0]);
      e.target.value = "";
    }
  });

  els.dropZone.addEventListener("dragover", (e) => {
    e.preventDefault();
    els.dropZone.classList.add("drag-over");
  });
  els.dropZone.addEventListener("dragleave", () => {
    els.dropZone.classList.remove("drag-over");
  });
  els.dropZone.addEventListener("drop", (e) => {
    e.preventDefault();
    els.dropZone.classList.remove("drag-over");
    const file = e.dataTransfer?.files?.[0];
    if (file) handleFile(file);
  });

  els.searchInput.addEventListener("input", (e) => {
    state.searchQuery = e.target.value;
    renderSubjectList();
  });

  els.khoaFilter.addEventListener("change", (e) => {
    state.khoaFilter = e.target.value;
    renderSubjectList();
  });

  document.querySelectorAll(".chip").forEach((chip) => {
    chip.addEventListener("click", () => {
      document.querySelectorAll(".chip").forEach((c) => c.classList.remove("active"));
      chip.classList.add("active");
      state.chipFilter = chip.dataset.filter;
      renderSubjectList();
    });
  });

  els.subjectList.addEventListener("change", (e) => {
    const target = e.target;
    const key = target.dataset.key;
    if (!key || !state.parsed) return;
    const subj = state.parsed.subjects.find((s) => s.key === key);
    if (!subj) return;

    if (target.classList.contains("chk-subject")) {
      if (target.checked) {
        const firstClass = subj.classes[0];
        const firstGroup = firstClass?.groups[0]?.label || "__ALL__";
        state.selections.set(key, {
          classLabel: firstClass ? firstClass.label : "",
          groupLabel: firstGroup
        });
      } else {
        state.selections.delete(key);
      }
      saveSelections();
      renderSubjectList();
      renderSummary();
      return;
    }

    if (target.classList.contains("sel-class")) {
      const cls = subj.classes.find((c) => c.label === target.value) || subj.classes[0];
      const firstGroup = cls?.groups[0]?.label || "__ALL__";
      state.selections.set(key, {
        classLabel: cls ? cls.label : "",
        groupLabel: firstGroup
      });
      saveSelections();
      renderSubjectList();
      renderSummary();
      return;
    }

    if (target.classList.contains("sel-group")) {
      const existing = state.selections.get(key) || {
        classLabel: subj.classes[0]?.label || "",
        groupLabel: "__ALL__"
      };
      state.selections.set(key, {
        classLabel: existing.classLabel,
        groupLabel: target.value
      });
      saveSelections();
      renderSubjectList();
      renderSummary();
    }
  });

  els.btnViewToggle.addEventListener("click", () => {
    state.viewMode = state.viewMode === "timeline" ? "table" : "timeline";
    renderSummary();
  });

  els.btnCopyText.addEventListener("click", async () => {
    const text = buildPlainTextSummary();
    try {
      await navigator.clipboard.writeText(text);
      showToast("Đã sao chép lịch thi chi tiết vào clipboard!");
    } catch (_) {
      showToast("Trình duyệt không cho phép sao chép tự động.");
    }
  });

  els.btnExportIcs.addEventListener("click", exportIcs);
  els.btnPrint.addEventListener("click", () => window.print());

  // Initialize: restore saved selections and auto-load preset schedule so user can start right away
  loadSavedSelections();
  if (window.PRESET_SCHEDULE) {
    loadPresetSchedule();
  }
})();
