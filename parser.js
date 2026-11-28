(function (global) {
  "use strict";

  /**
   * Known Japanese exam updates announced by the user:
   * - 07/12/2026: TNNC1 & TNNC3 (đề JLPT)
   * - 14/12/2026: TN4 vấn đáp
   * - 15/12/2026: TNNC2 vấn đáp
   * - 17/12/2026: TN4 & TNNC2 (thi viết)
   */
  const JP_UPDATES = [
    {
      codePrefix: "TNNC1",
      mhp: "JP2005",
      matchForm: "written",
      expectedDate: "07/12/2026",
      badge: "Đề JLPT",
      notePrefix: "Đề JLPT (đổi lịch 7/12)",
      label: "07/12 — TNNC1 (đề JLPT)"
    },
    {
      codePrefix: "TNNC3",
      mhp: "JP2007",
      matchForm: "written",
      expectedDate: "07/12/2026",
      badge: "Đề JLPT",
      notePrefix: "Đề JLPT (đổi lịch 7/12)",
      label: "07/12 — TNNC3 (đề JLPT)"
    },
    {
      codePrefix: "TN4",
      mhp: "JP2004",
      matchForm: "oral",
      expectedDate: "14/12/2026",
      badge: "Vấn đáp",
      notePrefix: "TN4 vấn đáp (đổi lịch 14/12)",
      label: "14/12 — TN4 vấn đáp"
    },
    {
      codePrefix: "TNNC2",
      mhp: "JP2006",
      matchForm: "oral",
      expectedDate: "15/12/2026",
      badge: "Vấn đáp",
      notePrefix: "TNNC2 vấn đáp (đổi lịch 15/12)",
      label: "15/12 — TNNC2 vấn đáp"
    },
    {
      codePrefix: "TN4",
      mhp: "JP2004",
      matchForm: "written",
      expectedDate: "17/12/2026",
      badge: "Thi viết",
      notePrefix: "TN4 thi viết (đổi lịch 17/12)",
      label: "17/12 — TN4 thi viết"
    },
    {
      codePrefix: "TNNC2",
      mhp: "JP2006",
      matchForm: "written",
      expectedDate: "17/12/2026",
      badge: "Thi viết",
      notePrefix: "TNNC2 thi viết (đổi lịch 17/12)",
      label: "17/12 — TNNC2 thi viết"
    }
  ];

  function normalizeText(val) {
    if (val === null || val === undefined) return "";
    return String(val).replace(/\r\n/g, "\n").trim();
  }

  function foldHeader(val) {
    return normalizeText(val)
      .toLowerCase()
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .replace(/đ/g, "d")
      .replace(/\s+/g, " ")
      .trim();
  }

  function parseCsv(text) {
    const rows = [];
    let row = [];
    let cell = "";
    let inQuotes = false;

    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (inQuotes) {
        if (ch === '"') {
          if (text[i + 1] === '"') {
            cell += '"';
            i++;
          } else {
            inQuotes = false;
          }
        } else {
          cell += ch;
        }
      } else {
        if (ch === '"') {
          inQuotes = true;
        } else if (ch === ",") {
          row.push(cell);
          cell = "";
        } else if (ch === "\r") {
          if (text[i + 1] === "\n") i++;
          row.push(cell);
          rows.push(row);
          row = [];
          cell = "";
        } else if (ch === "\n") {
          row.push(cell);
          rows.push(row);
          row = [];
          cell = "";
        } else {
          cell += ch;
        }
      }
    }
    if (cell.length > 0 || row.length > 0) {
      row.push(cell);
      rows.push(row);
    }
    return rows;
  }

  /**
   * Convert an Excel workbook sheet into a 2D string array,
   * propagating merged cell text for vertical text merges (e.g. Ghi chú).
   */
  function sheetToRows(ws) {
    if (!global.XLSX) {
      throw new Error("Thiếu thư viện SheetJS (xlsx.full.min.js).");
    }
    const rows = global.XLSX.utils.sheet_to_json(ws, {
      header: 1,
      raw: false,
      defval: ""
    });

    const merges = ws["!merges"] || [];
    for (const m of merges) {
      const topRow = rows[m.s.r];
      if (!topRow) continue;
      const val = normalizeText(topRow[m.s.c]);
      if (!val) continue;
      // Propagate vertical merges in data area (avoid polluting numeric totals on single-row header merges)
      if (m.e.r > m.s.r && m.e.c === m.s.c) {
        for (let r = m.s.r + 1; r <= m.e.r; r++) {
          if (!rows[r]) rows[r] = [];
          if (!normalizeText(rows[r][m.s.c])) {
            rows[r][m.s.c] = val;
          }
        }
      }
    }

    return rows.map((r) => r.map((c) => normalizeText(c)));
  }

  function findHeaderRow(rows) {
    for (let r = 0; r < Math.min(rows.length, 30); r++) {
      const folded = rows[r].map(foldHeader);
      const hasTenHp = folded.some((c) => c === "ten hoc phan" || c.includes("ten hoc phan"));
      const hasLopHp = folded.some((c) => c.includes("ten lop") || c.includes("lop hoc phan"));
      const hasNgayThi = folded.some((c) => c.includes("ngay thi"));
      const hasMhp = folded.some((c) => c === "mhp" || c === "ma hp" || c === "ma hoc phan");
      if ((hasTenHp && hasLopHp) || (hasTenHp && hasNgayThi) || (hasMhp && hasTenHp)) {
        return r;
      }
    }
    return -1;
  }

  function mapColumns(headerRow) {
    const folded = headerRow.map(foldHeader);
    const findCol = (predicates) => {
      for (const pred of predicates) {
        const idx = folded.findIndex(pred);
        if (idx !== -1) return idx;
      }
      return -1;
    };

    return {
      stt: findCol([(c) => c === "stt"]),
      mhp: findCol([(c) => c === "mhp" || c === "ma hp" || c === "ma hoc phan"]),
      tenHp: findCol([(c) => c === "ten hoc phan", (c) => c.includes("ten hoc phan")]),
      tenLop: findCol([(c) => c === "ten lop hoc phan", (c) => c.includes("lop hoc phan")]),
      tc: findCol([(c) => c.includes("tong") && c.includes("tc"), (c) => c === "tc"]),
      hinhThuc: findCol([(c) => c.includes("hinh thuc thi")]),
      tgVaoPhong: findCol([(c) => c.includes("tg vao phong"), (c) => c.includes("vao phong")]),
      thoiGianThi: findCol([(c) => c === "thoi gian thi", (c) => c.includes("gio thi")]),
      ngayThi: findCol([(c) => c === "ngay thi", (c) => c.includes("ngay thi")]),
      thoiLuong: findCol([(c) => c.includes("thoi gian lam bai"), (c) => c.includes("thoi luong")]),
      phongThi: findCol([(c) => c === "phong thi", (c) => c.includes("phong thi")]),
      giangVien: findCol([(c) => c.includes("gv") || c.includes("giang vien")]),
      dsdThi: findCol([(c) => c.includes("dsd thi"), (c) => c.includes("nhom"), (c) => c.includes("ds thi")]),
      khoa: findCol([(c) => c === "khoa"]),
      svPhong: findCol([(c) => c.includes("sv/phong"), (c) => c.includes("sv phong")]),
      ghiChu: findCol([(c) => c === "ghi chu", (c) => c.includes("ghi chu")]),
      thiNghe: findCol([(c) => c.includes("thi nghe")])
    };
  }

  /**
   * Parse date like "07/12/2026" or "2026-12-07" or Excel m/d/yy into { iso, display, weekday }.
   */
  function parseExamDate(raw) {
    const s = normalizeText(raw);
    if (!s) return { iso: "", display: "", weekday: "", valid: false };

    let day, month, year;
    let m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$/);
    if (m) {
      day = parseInt(m[1], 10);
      month = parseInt(m[2], 10);
      year = parseInt(m[3], 10);
      if (year < 100) year += 2000;
      // SheetJS sometimes formats d/m/yy as m/d/yy when raw:false; if month > 12 swap
      if (month > 12 && day <= 12) {
        const tmp = day;
        day = month;
        month = tmp;
      }
    } else {
      m = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})$/);
      if (m) {
        year = parseInt(m[1], 10);
        month = parseInt(m[2], 10);
        day = parseInt(m[3], 10);
      }
    }

    if (!year || !month || !day) {
      return { iso: "", display: s, weekday: "", valid: false };
    }

    const dt = new Date(year, month - 1, day);
    const iso = `${String(year).padStart(4, "0")}-${String(month).padStart(2, "0")}-${String(day).padStart(2, "0")}`;
    const display = `${String(day).padStart(2, "0")}/${String(month).padStart(2, "0")}/${year}`;
    const weekdays = ["Chủ Nhật", "Thứ Hai", "Thứ Ba", "Thứ Tư", "Thứ Năm", "Thứ Sáu", "Thứ Bảy"];
    const weekday = weekdays[dt.getDay()] || "";
    return { iso, display, weekday, valid: true };
  }

  /**
   * Parse time like "07h45", "07:45", "7h00" -> minutes since midnight.
   */
  function parseTimeMinutes(raw) {
    const s = normalizeText(raw);
    if (!s) return null;
    const m = s.match(/(\d{1,2})\s*[hH:]\s*(\d{1,2})/);
    if (!m) return null;
    const h = parseInt(m[1], 10);
    const min = parseInt(m[2], 10);
    if (isNaN(h) || isNaN(min)) return null;
    return h * 60 + min;
  }

  function parseDurationMinutes(raw) {
    const s = normalizeText(raw);
    if (!s) return 90;
    const m = s.match(/(\d+)\s*ph[uú]t/i);
    if (m) return parseInt(m[1], 10);
    if (s.includes("1/2 buổi")) return 120;
    if (s.includes("1 buổi")) return 210;
    return 90;
  }

  /**
   * Extract class & group bindings from a row.
   * Handles single classes, split groups (Nhóm 1/2/3), combined classes (+),
   * and multi-subject combined rows (e.g. R493).
   */
  function extractBindings(rowObj) {
    const tenParts = rowObj.tenHp.split("+").map((s) => s.trim()).filter(Boolean);
    const lopClean = rowObj.tenLop.replace(/\n+/g, " ").trim();
    const dsdClean = rowObj.dsdThi.replace(/\n+/g, " ").trim();

    // Case 1: Multi-subject combined row like "Chủ nghĩa xã hội khoa học+Kinh doanh quốc tế"
    if (tenParts.length > 1) {
      const lopParts = lopClean.split("+").map((s) => s.trim());
      const dsdParts = dsdClean.split("+").map((s) => s.trim());
      const results = [];
      for (let i = 0; i < tenParts.length; i++) {
        const subjName = tenParts[i];
        const subLop = lopParts[i] || lopClean;
        const subDsd = dsdParts[i] || dsdClean;
        const subBindings = extractSingleSubjectBindings(subjName, subLop, subDsd);
        for (const b of subBindings) {
          results.push(b);
        }
      }
      return results;
    }

    return extractSingleSubjectBindings(rowObj.tenHp, lopClean, dsdClean);
  }

  function extractSingleSubjectBindings(subjectName, lopStr, dsdStr) {
    // Fix occasional typos like "THM-L6)+(9)_Nhóm 3" -> "THM-L(6)+(9)_Nhóm 3"
    const fixedDsd = (dsdStr || "").replace(/([A-Za-zÀ-ỹ\-])(\d+\))/g, "$1($2");

    // Extract class labels from Ten lop hoc phan (e.g., "(1)_TA", "(2)", "(3)_Mô phỏng mạch_TA")
    const lopChunks = (lopStr || "").split("+").map((s) => s.trim()).filter(Boolean);
    const lopMap = new Map();
    for (const chunk of lopChunks) {
      const m = chunk.match(/\((\d+)\)\s*(.*)$/);
      if (m) {
        const num = m[1];
        const suffix = m[2] ? m[2].trim() : "";
        // e.g. "(1)_TA" or "(1)" or "(3)_Thiết bị đo_TA"
        const label = suffix ? `(${num})${suffix.startsWith("_") ? suffix : "_" + suffix}` : `(${num})`;
        lopMap.set(num, label);
      }
    }

    // Parse DSD THI chunks right-to-left so "TANC2(1)+(2)_Nhóm 3+(5)_Nhóm 2"
    // assigns Nhóm 3 to (1) & (2), and Nhóm 2 to (5)
    const dsdChunks = fixedDsd.split("+").map((s) => s.trim()).filter(Boolean);
    const bindings = [];

    if (dsdChunks.length > 0) {
      let trailingGroup = null;
      const chunkResults = [];

      for (let i = dsdChunks.length - 1; i >= 0; i--) {
        const chunk = dsdChunks[i];
        const gm = chunk.match(/Nh[oó]m\s*(\d+)/i);
        let groupLabel;
        if (gm) {
          groupLabel = `Nhóm ${gm[1]}`;
          trailingGroup = groupLabel;
        } else if (trailingGroup) {
          groupLabel = trailingGroup;
        } else {
          groupLabel = "Nhóm duy nhất";
        }

        const classMatches = [...chunk.matchAll(/\((\d+)\)(?:_TA)?/gi)];
        if (classMatches.length > 0) {
          for (const cm of classMatches) {
            const num = cm[1];
            const classLabel = lopMap.get(num) || (cm[0].includes("_TA") ? `(${num})_TA` : `(${num})`);
            chunkResults.push({
              subjectName,
              classNum: num,
              classLabel,
              groupLabel,
              dsdChunk: chunk
            });
          }
        }
      }

      if (chunkResults.length > 0) {
        chunkResults.reverse();
        return chunkResults;
      }
    }

    // Fallback when DSD THI is empty or has no class number
    if (lopMap.size > 0) {
      for (const [num, label] of lopMap.entries()) {
        const gm = fixedDsd.match(/Nh[oó]m\s*(\d+)/i);
        bindings.push({
          subjectName,
          classNum: num,
          classLabel: label,
          groupLabel: gm ? `Nhóm ${gm[1]}` : "Nhóm duy nhất",
          dsdChunk: fixedDsd || label
        });
      }
      return bindings;
    }

    return [
      {
        subjectName,
        classNum: "0",
        classLabel: lopStr || "Lớp chung",
        groupLabel: "Nhóm duy nhất",
        dsdChunk: fixedDsd || lopStr
      }
    ];
  }

  function detectJapaneseUpdate(row) {
    const tenFold = foldHeader(row.tenHp);
    const dsdUpper = (row.dsdThi || "").toUpperCase();
    const formFold = foldHeader(row.hinhThuc);
    const isOral = formFold.includes("van dap");
    const isWritten = formFold.includes("tu luan") || formFold.includes("trac nghiem") || formFold.includes("viet");

    for (const upd of JP_UPDATES) {
      const matchesMhp = row.mhp && row.mhp.toUpperCase() === upd.mhp;
      const matchesDsd = dsdUpper.includes(upd.codePrefix + "(") || dsdUpper.startsWith(upd.codePrefix);
      const matchesName =
        (upd.codePrefix === "TNNC1" && tenFold.includes("tieng nhat nang cao 1")) ||
        (upd.codePrefix === "TNNC2" && tenFold.includes("tieng nhat nang cao 2")) ||
        (upd.codePrefix === "TNNC3" && tenFold.includes("tieng nhat nang cao 3")) ||
        (upd.codePrefix === "TN4" && /tieng nhat 4\b/.test(tenFold));

      if (!(matchesMhp || matchesDsd || matchesName)) continue;
      if (upd.matchForm === "oral" && isOral) return upd;
      if (upd.matchForm === "written" && isWritten) return upd;
    }
    return null;
  }

  /**
   * Main parser entry point for raw 2D rows.
   */
  function parseScheduleRows(rows, meta = {}) {
    const headerIdx = findHeaderRow(rows);
    if (headerIdx === -1) {
      throw new Error(
        "Không tìm thấy dòng tiêu đề hợp lệ (cần có cột 'Tên học phần' và 'Tên lớp học phần' hoặc 'Ngày thi')."
      );
    }

    const cols = mapColumns(rows[headerIdx]);
    const exams = [];
    const subjectMap = new Map(); // canonicalNameFold -> subject record
    const mhpBySubjectFold = new Map();

    // First pass: collect known MHP for each single-subject name (helps resolve combined rows like R493)
    for (let r = headerIdx + 1; r < rows.length; r++) {
      const row = rows[r];
      const ten = cols.tenHp !== -1 ? normalizeText(row[cols.tenHp]) : "";
      const mhp = cols.mhp !== -1 ? normalizeText(row[cols.mhp]) : "";
      if (ten && mhp && !ten.includes("+")) {
        mhpBySubjectFold.set(foldHeader(ten), mhp);
      }
    }

    for (let r = headerIdx + 1; r < rows.length; r++) {
      const raw = rows[r];
      const tenHp = cols.tenHp !== -1 ? normalizeText(raw[cols.tenHp]) : "";
      const tenLop = cols.tenLop !== -1 ? normalizeText(raw[cols.tenLop]) : "";
      if (!tenHp && !tenLop) continue;

      const mhp = cols.mhp !== -1 ? normalizeText(raw[cols.mhp]) : "";
      const rawNgay = cols.ngayThi !== -1 ? normalizeText(raw[cols.ngayThi]) : "";
      const dateInfo = parseExamDate(rawNgay);
      const tgVaoPhong = cols.tgVaoPhong !== -1 ? normalizeText(raw[cols.tgVaoPhong]) : "";
      const thoiGianThi = cols.thoiGianThi !== -1 ? normalizeText(raw[cols.thoiGianThi]) : "";
      const startMinutes = parseTimeMinutes(thoiGianThi) ?? parseTimeMinutes(tgVaoPhong);
      const inMinutes = parseTimeMinutes(tgVaoPhong) ?? startMinutes;
      const thoiLuong = cols.thoiLuong !== -1 ? normalizeText(raw[cols.thoiLuong]) : "";

      const exam = {
        id: `row_${r + 1}`,
        rowNumber: r + 1,
        stt: cols.stt !== -1 ? normalizeText(raw[cols.stt]) : "",
        mhp,
        tenHp,
        tenLop,
        tc: cols.tc !== -1 ? normalizeText(raw[cols.tc]) : "",
        hinhThuc: cols.hinhThuc !== -1 ? normalizeText(raw[cols.hinhThuc]) : "",
        tgVaoPhong,
        thoiGianThi,
        rawNgay,
        dateIso: dateInfo.iso,
        dateDisplay: dateInfo.display,
        weekday: dateInfo.weekday,
        hasDate: dateInfo.valid,
        startMinutes,
        inMinutes,
        durationMinutes: parseDurationMinutes(thoiLuong),
        thoiLuong,
        phongThi: cols.phongThi !== -1 ? normalizeText(raw[cols.phongThi]) : "",
        giangVien: cols.giangVien !== -1 ? normalizeText(raw[cols.giangVien]) : "",
        dsdThi: cols.dsdThi !== -1 ? normalizeText(raw[cols.dsdThi]) : "",
        khoa: cols.khoa !== -1 ? normalizeText(raw[cols.khoa]) : "",
        svPhong: cols.svPhong !== -1 ? normalizeText(raw[cols.svPhong]) : "",
        ghiChu: cols.ghiChu !== -1 ? normalizeText(raw[cols.ghiChu]) : "",
        thiNghe: cols.thiNghe !== -1 ? normalizeText(raw[cols.thiNghe]) : ""
      };

      exam.jpUpdate = detectJapaneseUpdate(exam);
      exams.push(exam);

      const bindings = extractBindings(exam);
      for (const b of bindings) {
        const sFold = foldHeader(b.subjectName);
        if (!sFold) continue;
        const resolvedMhp =
          (!tenHp.includes("+") && mhp) || mhpBySubjectFold.get(sFold) || mhp || "";

        const subjKey = resolvedMhp ? `${resolvedMhp}__${sFold}` : sFold;
        if (!subjectMap.has(subjKey)) {
          subjectMap.set(subjKey, {
            key: subjKey,
            mhp: resolvedMhp,
            name: b.subjectName,
            nameFold: sFold,
            isJapanese:
              resolvedMhp.toUpperCase().startsWith("JP") || sFold.includes("tieng nhat"),
            khoas: new Set(),
            teachers: new Set(),
            classes: new Map() // classLabel -> { label, classNum, groups: Map<groupLabel, Exam[]> }
          });
        }

        const subj = subjectMap.get(subjKey);
        if (exam.khoa) {
          exam.khoa.split(/[,;]+/).forEach((k) => {
            if (k.trim()) subj.khoas.add(k.trim());
          });
        }
        if (exam.giangVien) {
          exam.giangVien.split(/\n+/).forEach((t) => {
            if (t.trim()) subj.teachers.add(t.trim());
          });
        }

        if (!subj.classes.has(b.classLabel)) {
          subj.classes.set(b.classLabel, {
            label: b.classLabel,
            classNum: parseInt(b.classNum, 10) || 0,
            groups: new Map()
          });
        }
        const cls = subj.classes.get(b.classLabel);
        if (!cls.groups.has(b.groupLabel)) {
          cls.groups.set(b.groupLabel, []);
        }
        cls.groups.get(b.groupLabel).push(exam);
      }
    }

    const subjects = Array.from(subjectMap.values())
      .map((s) => {
        const classes = Array.from(s.classes.values())
          .sort((a, b) => a.classNum - b.classNum || a.label.localeCompare(b.label, "vi"))
          .map((c) => {
            const groups = Array.from(c.groups.entries())
              .sort((a, b) => a[0].localeCompare(b[0], "vi", { numeric: true }))
              .map(([groupLabel, groupExams]) => ({
                label: groupLabel,
                exams: groupExams
              }));
            return {
              label: c.label,
              classNum: c.classNum,
              groups
            };
          });

        return {
          key: s.key,
          mhp: s.mhp,
          name: s.name,
          nameFold: s.nameFold,
          isJapanese: s.isJapanese,
          khoas: Array.from(s.khoas).sort((a, b) => a.localeCompare(b, "vi", { numeric: true })),
          teachers: Array.from(s.teachers),
          classes
        };
      })
      .sort((a, b) => {
        if (a.isJapanese !== b.isJapanese) return a.isJapanese ? -1 : 1;
        return a.name.localeCompare(b.name, "vi");
      });

    // Check Japanese update sync status
    const jpStatus = JP_UPDATES.map((upd) => {
      const matched = exams.filter((e) => e.jpUpdate === upd);
      const allMatchDate =
        matched.length > 0 && matched.every((e) => e.dateDisplay === upd.expectedDate);
      return {
        ...upd,
        foundCount: matched.length,
        allMatchDate
      };
    });

    return {
      meta,
      exams,
      subjects,
      jpStatus
    };
  }

  global.ScheduleParser = {
    JP_UPDATES,
    parseCsv,
    sheetToRows,
    parseScheduleRows,
    parseExamDate,
    foldHeader
  };
})(window);
