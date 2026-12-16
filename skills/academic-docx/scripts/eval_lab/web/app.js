/* Ứng dụng giao diện 4 tab cho bàn làm việc kiểm định và hồi quy Thesis.
   Hỗ trợ đồng thời chế độ máy chủ (/api/*) và chế độ HTML độc lập (window.__PRELOADED_SUMMARY__).
   Toàn bộ nội dung động được tạo bằng DOM API và textContent để phòng tránh hoàn toàn XSS. */

(function () {
  "use strict";

  const THEME_STORAGE_KEY = "thesis-eval-color-scheme";
  const SVG_NS = "http://www.w3.org/2000/svg";

  const AXIS_LABELS = {
    intake_precision: "Nhận diện đầu vào",
    math_regression_integrity: "Toán học và hồi quy",
    structural_compliance: "Cấu trúc tài liệu",
    citation_and_verifiability: "Trích dẫn và kiểm chứng",
    prose_naturalness_de_ai: "Văn phong học thuật",
    forensic_and_pdf_hygiene: "Vệ sinh tệp và PDF",
  };

  const AXIS_ORDER = [
    "intake_precision",
    "math_regression_integrity",
    "structural_compliance",
    "citation_and_verifiability",
    "prose_naturalness_de_ai",
    "forensic_and_pdf_hygiene",
  ];

  const GENRE_LABELS = {
    thesis_capstone: "Khóa luận / Luận văn tốt nghiệp",
    essay_political_social: "Tiểu luận lý luận chính trị và xã hội",
    case_study_econ_biz: "Case Study Kinh tế / Quản trị / Luật",
    research_imrad: "Nghiên cứu khoa học (IMRaD)",
    literature_review: "Tổng quan tài liệu (PRISMA)",
    data_regression_report: "Phân tích dữ liệu, thống kê và hồi quy",
    software_project: "Đồ án phần mềm",
    lab_report: "Báo cáo thực hành / Lab",
    math_stem_solutions: "Bài giải Toán và STEM",
    network_exam: "Bài thi và Lab Mạng máy tính",
    internship_report: "Báo cáo thực tập",
    presentation_handout: "Tài liệu phát tay thuyết trình",
    exam_answer_sheet: "Phiếu trả lời bài thi viết",
    auto: "Tự động nhận diện",
    unknown: "Chưa xác định",
  };

  const AXIS_MAX_WEIGHTS = {
    intake_precision: 15,
    math_regression_integrity: 25,
    structural_compliance: 20,
    citation_and_verifiability: 15,
    prose_naturalness_de_ai: 15,
    forensic_and_pdf_hygiene: 10,
  };

  const STAGE_FALLBACK_LABELS = {
    discovery_and_intake: "Khám phá và tiếp nhận đầu vào",
    computation_and_regression: "Tính toán và hồi quy",
    document_synthesis: "Tổng hợp tài liệu DOCX",
    preflight_and_rubric_grading: "Kiểm định 12 cổng và chấm điểm",
    cross_trial_stability: "Ổn định đa lần thử",
  };

  const FALLBACK_STYLES = {
    huber: { label: "Huber", color: "var(--series-huber)", dash: "6 3" },
    ransac: { label: "RANSAC", color: "var(--series-ransac)", dash: "8 3 2 3" },
    ridge: { label: "Ridge", color: "var(--series-ridge)", dash: "3 3" },
  };

  const state = {
    summary: null,
    runs: [],
    serverAvailable: false,
    isRunning: false,
    activeTab: "pipeline",
    activeRegimeId: null,
    customBaselineSummary: null,
    customBaselineLabel: null,
    dialogScenario: null,
    dialogTrialIdx: 0,
    filters: {
      source: "all",
      genre: "all",
      query: "",
    },
  };

  /* -------------------- Tiện ích tạo DOM & định dạng số an toàn -------------------- */

  function $(id) {
    return document.getElementById(id);
  }

  function el(tag, attrs, children) {
    const node = document.createElement(tag);
    if (attrs) {
      for (const [key, value] of Object.entries(attrs)) {
        if (value === null || value === undefined || value === false) continue;
        if (key === "className") {
          node.className = String(value);
        } else if (key === "text") {
          node.textContent = String(value);
        } else if (key.startsWith("data-")) {
          node.setAttribute(key, String(value));
        } else if (key === "hidden" && value === true) {
          node.hidden = true;
        } else {
          node.setAttribute(key, String(value));
        }
      }
    }
    if (children !== undefined && children !== null) {
      const list = Array.isArray(children) ? children : [children];
      for (const child of list) {
        if (child === null || child === undefined || child === false) continue;
        if (typeof child === "string" || typeof child === "number") {
          node.appendChild(document.createTextNode(String(child)));
        } else {
          node.appendChild(child);
        }
      }
    }
    return node;
  }

  function svgEl(tag, attrs, textContent) {
    const node = document.createElementNS(SVG_NS, tag);
    if (attrs) {
      for (const [key, value] of Object.entries(attrs)) {
        if (value === null || value === undefined) continue;
        node.setAttribute(key, String(value));
      }
    }
    if (textContent !== undefined && textContent !== null) {
      node.textContent = String(textContent);
    }
    return node;
  }

  function isFiniteNum(v) {
    return typeof v === "number" && Number.isFinite(v);
  }

  function fmtNum(v, digits = 2, fallback = "Không áp dụng") {
    if (!isFiniteNum(v)) return fallback;
    return v.toFixed(digits);
  }

  function fmtCompact(v, fallback = "Không áp dụng") {
    if (!isFiniteNum(v)) return fallback;
    const abs = Math.abs(v);
    if (abs === 0) return "0";
    if (abs >= 1e5 || abs < 1e-3) return v.toExponential(2);
    if (abs >= 100) return v.toFixed(1);
    if (abs >= 10) return v.toFixed(2);
    return v.toFixed(4).replace(/\.?0+$/, "");
  }

  function fmtAxisTick(v) {
    if (!isFiniteNum(v)) return "";
    const abs = Math.abs(v);
    if (abs === 0) return "0";
    if (abs >= 1e5 || abs < 1e-3) return v.toExponential(1).replace("+", "");
    if (abs >= 100) return Math.round(v).toString();
    if (abs >= 10) return v.toFixed(1).replace(/\.0$/, "");
    return v.toFixed(2).replace(/\.?0+$/, "");
  }

  function fmtRate(v, fallback = "--") {
    if (!isFiniteNum(v)) return fallback;
    // Chuẩn hóa tỷ lệ dạng 0..1 hoặc 0..100 về phần trăm nhất quán
    const pct = v >= 0 && v <= 1 ? v * 100 : v;
    return `${pct.toFixed(1)}%`;
  }

  function fmtPercentDirect(v, fallback = "--") {
    if (!isFiniteNum(v)) return fallback;
    return `${v.toFixed(1)}%`;
  }

  function fmtMs(v) {
    if (!isFiniteNum(v)) return "--";
    if (v >= 1000) return `${(v / 1000).toFixed(2)} s`;
    return `${Math.round(v)} ms`;
  }

  function fmtDateTime(isoStr) {
    if (!isoStr || typeof isoStr !== "string") return "--";
    const parsed = new Date(isoStr);
    if (Number.isNaN(parsed.getTime())) return isoStr;
    try {
      return new Intl.DateTimeFormat("vi-VN", {
        year: "numeric",
        month: "2-digit",
        day: "2-digit",
        hour: "2-digit",
        minute: "2-digit",
      }).format(parsed);
    } catch (_) {
      return isoStr;
    }
  }

  function genreLabel(genreId) {
    if (!genreId) return "Chưa xác định";
    return GENRE_LABELS[genreId] || String(genreId);
  }

  function sourceLabelText(kind) {
    if (kind === "discovered") return "Mẫu tự tìm thấy";
    if (kind === "builtin") return "Kịch bản chuẩn";
    return kind ? String(kind) : "Khác";
  }

  function setLiveStatus(message, tone) {
    const box = $("live-status");
    if (!box) return;
    if (!message) {
      box.hidden = true;
      box.textContent = "";
      box.removeAttribute("data-tone");
      return;
    }
    box.hidden = false;
    box.textContent = message;
    if (tone) {
      box.setAttribute("data-tone", tone);
    } else {
      box.removeAttribute("data-tone");
    }
  }

  /* -------------------- Quản lý giao diện Sáng / Tối -------------------- */

  function getSystemScheme() {
    if (window.matchMedia && window.matchMedia("(prefers-color-scheme: dark)").matches) {
      return "dark";
    }
    return "light";
  }

  function getStoredScheme() {
    try {
      const val = localStorage.getItem(THEME_STORAGE_KEY);
      return val === "light" || val === "dark" ? val : null;
    } catch (_) {
      return null;
    }
  }

  function applyColorSchemeMeta(stored) {
    const meta = document.querySelector('meta[name="color-scheme"]');
    if (!meta) return;
    meta.content = stored === "light" || stored === "dark" ? stored : "light dark";
  }

  function toggleColorScheme() {
    // Theo chuẩn Modern Web Guidance dark-mode-toggle hai trạng thái:
    // Đảo chế độ đang hiển thị; nếu trùng hệ thống thì xóa lưu trữ để theo lại OS.
    const system = getSystemScheme();
    const currentRendered = getStoredScheme() || system;
    const target = currentRendered === "dark" ? "light" : "dark";
    if (target === system) {
      try {
        localStorage.removeItem(THEME_STORAGE_KEY);
      } catch (_) {}
      applyColorSchemeMeta(null);
    } else {
      try {
        localStorage.setItem(THEME_STORAGE_KEY, target);
      } catch (_) {}
      applyColorSchemeMeta(target);
    }
  }

  function initThemeToggle() {
    const btn = $("theme-toggle");
    if (btn) {
      btn.addEventListener("click", toggleColorScheme);
    }
    window.addEventListener("storage", (event) => {
      if (event.key === THEME_STORAGE_KEY) {
        applyColorSchemeMeta(getStoredScheme());
      }
    });
  }

  /* -------------------- Hệ thống 4 Tab chuẩn A11y & phím tắt -------------------- */

  const TAB_IDS = ["pipeline", "trials", "regression", "runner"];

  function getTabButton(tabName) {
    return $(`tab-${tabName}`);
  }

  function getTabPanel(tabName) {
    return $(`panel-${tabName}`);
  }

  function selectTab(tabName, options) {
    const opts = options || {};
    if (!TAB_IDS.includes(tabName)) return;
    state.activeTab = tabName;

    for (const id of TAB_IDS) {
      const btn = getTabButton(id);
      const panel = getTabPanel(id);
      const active = id === tabName;

      if (btn) {
        btn.setAttribute("aria-selected", active ? "true" : "false");
        btn.tabIndex = active ? 0 : -1;
        btn.toggleAttribute("focusgroupstart", active);
      }
      if (panel) {
        if (active) {
          panel.hidden = false;
        } else {
          panel.hidden = "until-found";
        }
      }
    }

    const activeBtn = getTabButton(tabName);
    if (activeBtn) {
      if (opts.focus) {
        activeBtn.focus();
      }
      try {
        activeBtn.scrollIntoView({
          block: "nearest",
          inline: "nearest",
          container: "nearest",
        });
      } catch (_) {
        activeBtn.scrollIntoView({ block: "nearest", inline: "nearest" });
      }
    }
  }

  function initTabsAndShortcuts() {
    const tablist = document.querySelector('[role="tablist"]');
    const nativeFocusGroup = Object.hasOwn(HTMLElement.prototype, "focusGroup");

    for (const id of TAB_IDS) {
      const btn = getTabButton(id);
      const panel = getTabPanel(id);
      if (btn) {
        btn.addEventListener("click", () => selectTab(id, { focus: false }));
        if (nativeFocusGroup) {
          // Khi trình duyệt hỗ trợ focusgroup, chọn tab ngay khi tiêu điểm di chuyển vào
          btn.addEventListener("focus", () => {
            if (state.activeTab !== id) selectTab(id, { focus: false });
          });
        }
      }
      if (panel) {
        // Đồng bộ tab khi người dùng dùng chức năng Tìm trong trang (Ctrl+F) vào panel ẩn
        panel.addEventListener("beforematch", () => {
          selectTab(id, { focus: false });
        });
      }
    }

    if (tablist && !nativeFocusGroup) {
      tablist.addEventListener("keydown", (event) => {
        const idx = TAB_IDS.indexOf(state.activeTab);
        if (idx === -1) return;
        let nextIdx = null;
        if (event.key === "ArrowRight") {
          nextIdx = (idx + 1) % TAB_IDS.length;
        } else if (event.key === "ArrowLeft") {
          nextIdx = (idx - 1 + TAB_IDS.length) % TAB_IDS.length;
        } else if (event.key === "Home") {
          nextIdx = 0;
        } else if (event.key === "End") {
          nextIdx = TAB_IDS.length - 1;
        }
        if (nextIdx !== null) {
          event.preventDefault();
          selectTab(TAB_IDS[nextIdx], { focus: true });
        }
      });
    }

    // Phím tắt toàn cục: 1-4 chuyển tab, T đổi nền Sáng/Tối
    document.addEventListener("keydown", (event) => {
      if (event.ctrlKey || event.metaKey || event.altKey) return;
      const dialog = $("trial-dialog");
      if (dialog && dialog.open) return;

      const target = event.target;
      if (
        target instanceof HTMLElement &&
        (target.tagName === "INPUT" ||
          target.tagName === "TEXTAREA" ||
          target.tagName === "SELECT" ||
          target.isContentEditable)
      ) {
        return;
      }

      if (event.key === "1") {
        event.preventDefault();
        selectTab("pipeline", { focus: true });
      } else if (event.key === "2") {
        event.preventDefault();
        selectTab("trials", { focus: true });
      } else if (event.key === "3") {
        event.preventDefault();
        selectTab("regression", { focus: true });
      } else if (event.key === "4") {
        event.preventDefault();
        selectTab("runner", { focus: true });
      } else if (event.key === "t" || event.key === "T") {
        event.preventDefault();
        toggleColorScheme();
      }
    });
  }

  /* -------------------- Hộp thoại <dialog> & dự phòng closedby -------------------- */

  function initTrialDialog() {
    const dialog = $("trial-dialog");
    if (!dialog) return;

    dialog.addEventListener("close", () => {
      // Đặt lại returnValue sau mỗi lần đóng theo hướng dẫn Modern Web Guidance
      dialog.returnValue = "";
    });

    // Dự phòng click ngoài vùng hộp thoại cho trình duyệt chưa hỗ trợ thuộc tính closedby="any"
    if (!("closedBy" in HTMLDialogElement.prototype)) {
      const isOutside = (event) => {
        const rect = dialog.getBoundingClientRect();
        return (
          event.clientX < rect.left ||
          event.clientX > rect.right ||
          event.clientY < rect.top ||
          event.clientY > rect.bottom
        );
      };
      let pressedOutside = false;
      dialog.addEventListener("pointerdown", (event) => {
        pressedOutside = isOutside(event);
      });
      dialog.addEventListener("pointerup", (event) => {
        if (pressedOutside && isOutside(event)) {
          dialog.close();
        }
        pressedOutside = false;
      });
    }
  }

  /* -------------------- Tab 1: Luồng kiểm định & 6 trục điểm -------------------- */

  function normalizeBaselineDiff(summary) {
    const raw = summary && summary.baseline_diff;
    if (!raw || typeof raw !== "object") return null;

    const rawStatus = String(
      raw.status || raw.overall_status || raw.verdict || ""
    ).toUpperCase();
    if (rawStatus === "NO_BASELINE") return null;

    let status = "STABLE";
    if (rawStatus.includes("REGRESS")) status = "REGRESSED";
    else if (rawStatus.includes("IMPROV")) status = "IMPROVED";
    else if (rawStatus.includes("STABLE")) status = "STABLE";

    const delta =
      isFiniteNum(raw.delta_mean)
        ? raw.delta_mean
        : isFiniteNum(raw.mean_delta)
          ? raw.mean_delta
          : isFiniteNum(raw.score_delta)
            ? raw.score_delta
            : isFiniteNum(raw.overall_delta)
              ? raw.overall_delta
              : isFiniteNum(raw.delta)
                ? raw.delta
                : null;

    if (!rawStatus && delta !== null) {
      if (delta <= -2.0) status = "REGRESSED";
      else if (delta >= 2.0) status = "IMPROVED";
    }

    const baseMean = isFiniteNum(raw.baseline_mean_score)
      ? raw.baseline_mean_score
      : isFiniteNum(raw.baseline_mean)
        ? raw.baseline_mean
        : null;
    const currMean = isFiniteNum(raw.current_mean_score)
      ? raw.current_mean_score
      : isFiniteNum(raw.current_mean)
        ? raw.current_mean
        : summary.overall && isFiniteNum(summary.overall.mean_score)
          ? summary.overall.mean_score
          : null;

    // Thu thập danh sách chênh lệch từng kịch bản từ nhiều định dạng khóa có thể gặp
    const rawRows =
      raw.scenario_diffs ||
      raw.scenarios ||
      raw.per_scenario ||
      raw.items ||
      raw.details ||
      [];
    const rows = [];
    if (Array.isArray(rawRows)) {
      for (const item of rawRows) {
        if (!item || typeof item !== "object") continue;
        const bScore = isFiniteNum(item.baseline_mean)
          ? item.baseline_mean
          : isFiniteNum(item.baseline_score)
            ? item.baseline_score
            : null;
        const cScore = isFiniteNum(item.current_mean)
          ? item.current_mean
          : isFiniteNum(item.current_score)
            ? item.current_score
            : null;
        const dVal = isFiniteNum(item.delta_mean)
          ? item.delta_mean
          : isFiniteNum(item.delta)
            ? item.delta
            : bScore !== null && cScore !== null
              ? cScore - bScore
              : null;
        const itemStatusRaw = String(item.status || "").toUpperCase();
        let itemStatus = "STABLE";
        if (itemStatusRaw.includes("REGRESS") || (itemStatusRaw === "" && dVal !== null && dVal <= -2.0)) {
          itemStatus = "REGRESSED";
        } else if (itemStatusRaw.includes("IMPROV") || (itemStatusRaw === "" && dVal !== null && dVal >= 2.0)) {
          itemStatus = "IMPROVED";
        }
        rows.push({
          id: item.scenario_id || item.id || "",
          title: item.title || item.scenario_id || item.id || "Kịch bản",
          baseline: bScore,
          current: cScore,
          delta: dVal,
          status: itemStatus,
        });
      }
    } else if (rawRows && typeof rawRows === "object") {
      for (const [k, item] of Object.entries(rawRows)) {
        if (!item || typeof item !== "object") continue;
        const bScore = isFiniteNum(item.baseline_mean)
          ? item.baseline_mean
          : isFiniteNum(item.baseline_score)
            ? item.baseline_score
            : null;
        const cScore = isFiniteNum(item.current_mean)
          ? item.current_mean
          : isFiniteNum(item.current_score)
            ? item.current_score
            : null;
        const dVal = isFiniteNum(item.delta_mean)
          ? item.delta_mean
          : isFiniteNum(item.delta)
            ? item.delta
            : bScore !== null && cScore !== null
              ? cScore - bScore
              : null;
        const itemStatusRaw = String(item.status || "").toUpperCase();
        let itemStatus = "STABLE";
        if (itemStatusRaw.includes("REGRESS") || (itemStatusRaw === "" && dVal !== null && dVal <= -2.0)) {
          itemStatus = "REGRESSED";
        } else if (itemStatusRaw.includes("IMPROV") || (itemStatusRaw === "" && dVal !== null && dVal >= 2.0)) {
          itemStatus = "IMPROVED";
        }
        rows.push({
          id: k,
          title: item.title || k,
          baseline: bScore,
          current: cScore,
          delta: dVal,
          status: itemStatus,
        });
      }
    }

    return {
      sourceLabel: raw.baseline_run_id || raw.baseline_path || "Chuẩn mặc định",
      status,
      delta,
      baselineMean: baseMean,
      currentMean: currMean,
      rows,
    };
  }

  function computeClientBaselineDiff(currentSummary, baselineSummary, label) {
    if (!currentSummary || !baselineSummary) return null;
    const currOverall = currentSummary.overall || {};
    const baseOverall = baselineSummary.overall || {};
    const currMean = isFiniteNum(currOverall.mean_score) ? currOverall.mean_score : null;
    const baseMean = isFiniteNum(baseOverall.mean_score) ? baseOverall.mean_score : null;
    const delta = currMean !== null && baseMean !== null ? currMean - baseMean : null;

    const baseMap = new Map();
    for (const sc of baselineSummary.scenarios || []) {
      baseMap.set(sc.scenario_id, sc);
    }

    const rows = [];
    let anyRegressed = false;
    let anyImproved = false;
    for (const sc of currentSummary.scenarios || []) {
      const baseSc = baseMap.get(sc.scenario_id);
      const bScore = baseSc && isFiniteNum(baseSc.mean_score) ? baseSc.mean_score : null;
      const cScore = isFiniteNum(sc.mean_score) ? sc.mean_score : null;
      const d = bScore !== null && cScore !== null ? cScore - bScore : null;
      let rowStatus = "STABLE";
      if (d !== null && d <= -2.0) {
        rowStatus = "REGRESSED";
        anyRegressed = true;
      } else if (d !== null && d >= 2.0) {
        rowStatus = "IMPROVED";
        anyImproved = true;
      }
      rows.push({
        id: sc.scenario_id,
        title: sc.title || sc.scenario_id,
        baseline: bScore,
        current: cScore,
        delta: d,
        status: rowStatus,
      });
    }

    let overallStatus = "STABLE";
    if ((delta !== null && delta <= -2.0) || anyRegressed) overallStatus = "REGRESSED";
    else if ((delta !== null && delta >= 2.0) || anyImproved) overallStatus = "IMPROVED";

    return {
      sourceLabel: label || baselineSummary.run_id || "Phiên lịch sử",
      status: overallStatus,
      delta,
      baselineMean: baseMean,
      currentMean: currMean,
      rows,
    };
  }

  function statusTagState(statusCode) {
    if (statusCode === "IMPROVED") return "improved";
    if (statusCode === "REGRESSED") return "regressed";
    return "stable";
  }

  function renderPipelineTab(summary) {
    const overall = (summary && summary.overall) || {};

    const meanEl = $("hero-mean-score");
    const stdEl = $("hero-std-score");
    const baseNoteEl = $("hero-baseline-note");
    const specsEl = $("hero-metrics-list");

    if (meanEl) {
      meanEl.textContent = isFiniteNum(overall.mean_score)
        ? overall.mean_score.toFixed(1)
        : "--";
    }
    if (stdEl) {
      const stdPart = isFiniteNum(overall.std_score)
        ? `± ${overall.std_score.toFixed(2)} / 100`
        : "/ 100";
      stdEl.textContent = stdPart;
    }

    const diff = state.customBaselineSummary
      ? computeClientBaselineDiff(summary, state.customBaselineSummary, state.customBaselineLabel)
      : normalizeBaselineDiff(summary);

    if (baseNoteEl) {
      baseNoteEl.replaceChildren();
      if (diff && diff.delta !== null) {
        const sign = diff.delta > 0 ? "+" : "";
        baseNoteEl.appendChild(
          el("span", {
            className: "state-tag",
            "data-state": statusTagState(diff.status),
            text: `[${diff.status}]`,
          })
        );
        baseNoteEl.appendChild(
          el("span", {
            text: `${sign}${diff.delta.toFixed(2)} điểm so với chuẩn`,
          })
        );
        baseNoteEl.hidden = false;
      } else {
        baseNoteEl.hidden = true;
      }
    }

    if (specsEl) {
      const ciText =
        isFiniteNum(overall.ci95_low) && isFiniteNum(overall.ci95_high)
          ? `[${overall.ci95_low.toFixed(1)}, ${overall.ci95_high.toFixed(1)}]`
          : "--";
      const specItems = [
        ["Hệ số biến thiên (CV)", fmtPercentDirect(overall.cv_percent)],
        ["Khoảng tin cậy 95%", ciText],
        ["Pass@1", fmtRate(overall.pass_at_1)],
        ["Pass@k", fmtRate(overall.pass_at_k)],
        ["Ổn định toàn bộ lần thử", fmtRate(overall.all_trials_consistent_rate)],
        ["Sạch 12 cổng DOCX", fmtRate(overall.strict_check_docx_pass_rate)],
      ];
      specsEl.replaceChildren(
        ...specItems.map(([label, val]) =>
          el("div", { className: "metric-spec-item" }, [
            el("dt", { text: label }),
            el("dd", { text: val }),
          ])
        )
      );
    }

    const scopeMeta = $("stages-scope-meta");
    if (scopeMeta) {
      const parts = [];
      if (isFiniteNum(overall.total_scenarios)) {
        const built = isFiniteNum(overall.builtin_scenarios_count)
          ? overall.builtin_scenarios_count
          : 0;
        const disc = isFiniteNum(overall.discovered_samples_count)
          ? overall.discovered_samples_count
          : 0;
        parts.push(`${overall.total_scenarios} kịch bản (${built} chuẩn, ${disc} tự tìm)`);
      }
      if (isFiniteNum(overall.total_trials)) {
        parts.push(`${overall.total_trials} lần thử`);
      }
      if (isFiniteNum(overall.duration_sec)) {
        parts.push(`${overall.duration_sec.toFixed(1)} s`);
      }
      scopeMeta.textContent = parts.join(", ");
    }

    // Sơ đồ 5 bước kiểm định
    const stagesHost = $("stages-flow");
    if (stagesHost) {
      const stages = Array.isArray(summary && summary.stages) ? summary.stages : [];
      if (stages.length === 0) {
        stagesHost.replaceChildren(
          el("li", { className: "stage-card", text: "Chưa có dữ liệu các bước kiểm định." })
        );
      } else {
        stagesHost.replaceChildren(
          ...stages.map((st, index) => {
            const rawRate = isFiniteNum(st.pass_rate) ? st.pass_rate : 0;
            const pct = rawRate >= 0 && rawRate <= 1 ? rawRate * 100 : rawRate;
            const clampedPct = Math.max(0, Math.min(100, pct));
            const tone = clampedPct >= 90 ? "pass" : clampedPct >= 70 ? "warn" : "fail";
            const noteId = `stage-note-${index}`;
            const noteText =
              Array.isArray(st.notes)
                ? st.notes.join("; ")
                : st.notes
                  ? String(st.notes)
                  : "Không có ghi chú bổ sung.";

            const noteEl = el("p", {
              id: noteId,
              className: "stage-note-body",
              text: noteText,
              hidden: true,
            });
            const toggleBtn = el("button", {
              type: "button",
              className: "stage-note-toggle",
              "aria-expanded": "false",
              "aria-controls": noteId,
              text: "Xem chú thích",
            });
            toggleBtn.addEventListener("click", () => {
              const expanded = toggleBtn.getAttribute("aria-expanded") === "true";
              toggleBtn.setAttribute("aria-expanded", expanded ? "false" : "true");
              toggleBtn.textContent = expanded ? "Xem chú thích" : "Ẩn chú thích";
              noteEl.hidden = expanded;
            });

            const fill = el("div", { className: "stage-fill", "data-tone": tone });
            fill.style.width = `${clampedPct.toFixed(1)}%`;

            return el("li", { className: "stage-card" }, [
              el("div", { className: "stage-top" }, [
                el("span", { className: "stage-step-num", text: `Bước ${index + 1}` }),
                el("span", { className: "stage-ms", text: fmtMs(st.mean_ms) }),
              ]),
              el("h3", {
                className: "stage-label",
                text: st.label || STAGE_FALLBACK_LABELS[st.stage_id] || st.stage_id || `Bước ${index + 1}`,
              }),
              el("div", { className: "stage-rate-row" }, [
                el("span", { text: "Tỷ lệ đạt" }),
                el("span", { text: `${clampedPct.toFixed(1)}%` }),
              ]),
              el("div", { className: "stage-track" }, [fill]),
              toggleBtn,
              noteEl,
            ]);
          })
        );
      }
    }

    // Biểu đồ thanh 6 trục chấm điểm
    const axesHost = $("axes-bars");
    if (axesHost) {
      const rawAxes = summary && summary.axes_summary;
      const entries = [];

      if (rawAxes && typeof rawAxes === "object" && !Array.isArray(rawAxes)) {
        const seen = new Set();
        for (const key of AXIS_ORDER) {
          if (Object.prototype.hasOwnProperty.call(rawAxes, key)) {
            entries.push([key, rawAxes[key]]);
            seen.add(key);
          }
        }
        for (const [k, v] of Object.entries(rawAxes)) {
          if (!seen.has(k)) entries.push([k, v]);
        }
      } else if (Array.isArray(rawAxes)) {
        for (const item of rawAxes) {
          if (item && typeof item === "object") {
            entries.push([item.axis_id || item.key || item.label || "Trục", item]);
          }
        }
      }

      if (entries.length === 0) {
        axesHost.replaceChildren(
          el("p", { className: "block-meta", text: "Chưa có dữ liệu 6 trục chấm điểm." })
        );
      } else {
        axesHost.replaceChildren(
          ...entries.map(([key, item]) => {
            const mean = item && isFiniteNum(item.mean) ? item.mean : 0;
            const max = item && isFiniteNum(item.max) && item.max > 0 ? item.max : 100;
            const pct = Math.max(0, Math.min(100, (mean / max) * 100));
            const label = (item && item.label) || AXIS_LABELS[key] || key;

            const fill = el("div", { className: "axis-bar-fill" });
            fill.style.width = `${pct.toFixed(1)}%`;

            return el("div", { className: "axis-row" }, [
              el("span", { className: "axis-name", text: label }),
              el("div", { className: "axis-bar-track" }, [fill]),
              el("span", {
                className: "axis-score",
                text: `${mean.toFixed(1)} / ${max}`,
              }),
            ]);
          })
        );
      }
    }
  }

  /* -------------------- Tab 2: Giả lập đa lần thử & Dialog chi tiết -------------------- */

  function populateGenreFilter(scenarios) {
    const select = $("filter-genre");
    if (!select) return;
    const prev = state.filters.genre;
    const genres = new Set();
    for (const sc of scenarios) {
      if (sc && sc.expected_genre) genres.add(sc.expected_genre);
    }
    const sorted = Array.from(genres).sort();
    select.replaceChildren(
      el("option", { value: "all", text: "Tất cả thể loại" }),
      ...sorted.map((g) => el("option", { value: g, text: genreLabel(g) }))
    );
    if (prev === "all" || sorted.includes(prev)) {
      select.value = prev;
    } else {
      state.filters.genre = "all";
      select.value = "all";
    }
  }

  function getFilteredScenarios(summary) {
    const scenarios = Array.isArray(summary && summary.scenarios) ? summary.scenarios : [];
    const q = state.filters.query.trim().toLowerCase();
    return scenarios.filter((sc) => {
      if (state.filters.source !== "all" && sc.source_kind !== state.filters.source) {
        return false;
      }
      if (state.filters.genre !== "all" && sc.expected_genre !== state.filters.genre) {
        return false;
      }
      if (q) {
        const hay = [
          sc.title,
          sc.scenario_id,
          sc.source_label,
          sc.expected_genre,
          genreLabel(sc.expected_genre),
        ]
          .filter(Boolean)
          .join(" ")
          .toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }

  function renderTrialsTab(summary) {
    const allScenarios = Array.isArray(summary && summary.scenarios) ? summary.scenarios : [];
    populateGenreFilter(allScenarios);
    const filtered = getFilteredScenarios(summary);

    const countEl = $("trials-count");
    if (countEl) {
      countEl.textContent = `${filtered.length} / ${allScenarios.length} kịch bản`;
    }

    const maxK = filtered.reduce((acc, sc) => {
      const len = Array.isArray(sc.trials) ? sc.trials.length : 0;
      return Math.max(acc, len);
    }, 0);
    const colsK = Math.max(maxK, 1);

    const thead = $("trials-thead");
    const tbody = $("trials-tbody");
    if (!thead || !tbody) return;

    const headerCells = [el("th", { scope: "col", text: "Kịch bản" })];
    for (let i = 0; i < colsK; i += 1) {
      headerCells.push(el("th", { scope: "col", className: "num-cell", text: `T${i + 1}` }));
    }
    headerCells.push(
      el("th", { scope: "col", className: "num-cell", text: "Trung bình" }),
      el("th", { scope: "col", className: "num-cell", text: "Độ lệch chuẩn" }),
      el("th", { scope: "col", className: "num-cell", text: "Sạch 12 cổng" }),
      el("th", { scope: "col", text: "Chi tiết" })
    );
    thead.replaceChildren(el("tr", null, headerCells));

    if (filtered.length === 0) {
      tbody.replaceChildren(
        el("tr", null, [
          el("td", {
            colspan: String(colsK + 5),
            className: "empty-cell",
            text: "Không có kịch bản nào khớp điều kiện lọc hiện tại.",
          }),
        ])
      );
      return;
    }

    tbody.replaceChildren(
      ...filtered.map((sc) => {
        const trials = Array.isArray(sc.trials) ? sc.trials : [];
        const cleanCount = trials.filter((t) => t && t.strict_issues_count === 0).length;
        const cleanText =
          trials.length > 0
            ? `${cleanCount}/${trials.length} (${((cleanCount / trials.length) * 100).toFixed(0)}%)`
            : "--";

        const titleBtn = el("button", {
          type: "button",
          className: "scenario-title-btn",
          text: sc.title || sc.scenario_id || "Kịch bản",
        });
        titleBtn.addEventListener("click", () => openTrialDialog(sc, 0));

        const subParts = [sourceLabelText(sc.source_kind), genreLabel(sc.expected_genre)];
        if (sc.source_label) subParts.push(sc.source_label);

        const rowHeader = el("th", { scope: "row" }, [
          titleBtn,
          el("span", { className: "scenario-sub", text: subParts.join(", ") }),
        ]);

        const trialTds = [];
        for (let i = 0; i < colsK; i += 1) {
          const trial = trials[i];
          if (!trial) {
            trialTds.push(
              el("td", {
                className: "num-cell",
                "data-label": `T${i + 1}`,
                text: "--",
              })
            );
          } else {
            const cellBtn = el("button", {
              type: "button",
              className: "trial-cell-btn",
              "data-passed": trial.passed ? "true" : "false",
              "aria-label": `Mở chi tiết lần thử ${i + 1} của ${sc.title || sc.scenario_id}`,
              text: isFiniteNum(trial.total_score) ? trial.total_score.toFixed(1) : "--",
            });
            cellBtn.addEventListener("click", () => openTrialDialog(sc, i));
            trialTds.push(
              el("td", { className: "num-cell", "data-label": `T${i + 1}` }, [cellBtn])
            );
          }
        }

        const stdText = isFiniteNum(sc.std_score)
          ? `± ${sc.std_score.toFixed(2)}`
          : "--";
        const inspectBtn = el("button", {
          type: "button",
          className: "btn-ghost btn-sm",
          text: "Mở chi tiết",
        });
        inspectBtn.addEventListener("click", () => openTrialDialog(sc, 0));

        return el("tr", null, [
          rowHeader,
          ...trialTds,
          el("td", {
            className: "num-cell",
            "data-label": "Trung bình",
            text: isFiniteNum(sc.mean_score) ? sc.mean_score.toFixed(1) : "--",
          }),
          el("td", {
            className: "num-cell",
            "data-label": "Độ lệch chuẩn",
            text: stdText,
          }),
          el("td", {
            className: "num-cell",
            "data-label": "Sạch 12 cổng",
            text: cleanText,
          }),
          el("td", { "data-label": "Chi tiết" }, [inspectBtn]),
        ]);
      })
    );
  }

  function renderDialogContent() {
    const sc = state.dialogScenario;
    if (!sc) return;
    const trials = Array.isArray(sc.trials) ? sc.trials : [];
    const safeIdx = Math.max(0, Math.min(state.dialogTrialIdx, Math.max(0, trials.length - 1)));
    state.dialogTrialIdx = safeIdx;
    const trial = trials[safeIdx];

    const titleEl = $("trial-dialog-title");
    const metaEl = $("trial-dialog-meta");
    const stripEl = $("dialog-trial-tabs");
    const bodyEl = $("dialog-body");
    if (!titleEl || !metaEl || !stripEl || !bodyEl) return;

    titleEl.textContent = sc.title || sc.scenario_id || "Chi tiết lần thử";
    metaEl.textContent = `${sc.scenario_id || ""} (${sourceLabelText(sc.source_kind)})`;

    stripEl.replaceChildren(
      ...trials.map((t, idx) => {
        const labelScore = isFiniteNum(t.total_score) ? t.total_score.toFixed(1) : "--";
        const btn = el("button", {
          type: "button",
          className: "dialog-trial-btn",
          "aria-pressed": idx === safeIdx ? "true" : "false",
          text: `T${idx + 1}: ${labelScore}`,
        });
        btn.addEventListener("click", () => {
          state.dialogTrialIdx = idx;
          renderDialogContent();
        });
        return btn;
      })
    );

    if (!trial) {
      bodyEl.replaceChildren(el("p", { text: "Kịch bản này chưa có dữ liệu lần thử." }));
      return;
    }

    const kvItems = [
      ["Biến thể", trial.perturbation || "baseline"],
      ["Tổng điểm", isFiniteNum(trial.total_score) ? `${trial.total_score.toFixed(1)} / 100` : "--"],
      ["Kết quả", trial.passed ? "Đạt" : "Chưa đạt"],
      [
        "Lỗi 12 cổng DOCX",
        isFiniteNum(trial.strict_issues_count) ? String(trial.strict_issues_count) : "--",
      ],
      ["Thể loại kỳ vọng", genreLabel(sc.expected_genre)],
      ["Thể loại nhận diện", genreLabel(trial.detected_genre)],
      [
        "Độ tin cậy nhận diện",
        isFiniteNum(trial.genre_confidence)
          ? trial.genre_tier
            ? `${fmtRate(trial.genre_confidence)} (${trial.genre_tier})`
            : fmtRate(trial.genre_confidence)
          : "--",
      ],
    ];

    const kvSection = el("section", null, [
      el("h2", { className: "dialog-section-title", text: "Tổng quan lần thử" }),
      el(
        "dl",
        { className: "dialog-kv-grid" },
        kvItems.map(([k, v]) => el("div", null, [el("dt", { text: k }), el("dd", { text: v })]))
      ),
    ]);

    const promptSection = el("section", null, [
      el("h2", { className: "dialog-section-title", text: "Câu lệnh giả lập người dùng" }),
      el("pre", {
        className: "prompt-box",
        text: trial.simulated_prompt || "Không có câu lệnh ghi nhận.",
      }),
    ]);

    // 6 trục chấm điểm của lần thử
    const axesObj = trial.axes && typeof trial.axes === "object" ? trial.axes : {};
    const axisKeys = [
      ...AXIS_ORDER.filter((k) => Object.prototype.hasOwnProperty.call(axesObj, k)),
      ...Object.keys(axesObj).filter((k) => !AXIS_ORDER.includes(k)),
    ];
    const axesSection = el("section", null, [
      el("h2", { className: "dialog-section-title", text: "Điểm 6 trục" }),
      el(
        "dl",
        { className: "dialog-kv-grid" },
        axisKeys.length === 0
          ? [el("div", null, [el("dt", { text: "Trạng thái" }), el("dd", { text: "Chưa có dữ liệu" })])]
          : axisKeys.map((k) => {
              const rawVal = axesObj[k];
              let textVal = "--";
              if (isFiniteNum(rawVal)) {
                const maxW = AXIS_MAX_WEIGHTS[k];
                textVal = isFiniteNum(maxW)
                  ? `${rawVal.toFixed(1)} / ${maxW}`
                  : rawVal.toFixed(1);
              } else if (rawVal && typeof rawVal === "object") {
                const scVal = isFiniteNum(rawVal.score)
                  ? rawVal.score
                  : isFiniteNum(rawVal.value)
                    ? rawVal.value
                    : null;
                const mxVal = isFiniteNum(rawVal.max) ? rawVal.max : null;
                if (scVal !== null && mxVal !== null) {
                  textVal = `${scVal.toFixed(1)} / ${mxVal}`;
                } else if (scVal !== null) {
                  textVal = scVal.toFixed(1);
                }
              }
              return el("div", null, [
                el("dt", { text: AXIS_LABELS[k] || k }),
                el("dd", { text: textVal }),
              ]);
            })
      ),
    ]);

    // Kết quả 5 bước trong lần thử
    const rawStages = trial.stages;
    const stageEntries = [];
    if (Array.isArray(rawStages)) {
      for (const st of rawStages) {
        if (st && typeof st === "object") stageEntries.push(st);
      }
    } else if (rawStages && typeof rawStages === "object") {
      for (const [sid, st] of Object.entries(rawStages)) {
        if (st && typeof st === "object") {
          stageEntries.push(Object.assign({ stage_id: sid }, st));
        }
      }
    }

    const stagesSection = el("section", null, [
      el("h2", { className: "dialog-section-title", text: "Kết quả 5 bước kiểm định" }),
      el(
        "ul",
        { className: "dialog-stage-list" },
        stageEntries.length === 0
          ? [el("li", { className: "dialog-stage-item", text: "Không có nhật ký từng bước." })]
          : stageEntries.map((st, idx) => {
              const stName =
                st.label || STAGE_FALLBACK_LABELS[st.stage_id] || st.stage_id || `Bước ${idx + 1}`;
              const passed = Boolean(st.passed);
              return el("li", { className: "dialog-stage-item" }, [
                el("div", { className: "dialog-stage-head" }, [
                  el("span", { className: "dialog-stage-name", text: stName }),
                  el("div", { className: "topbar-actions" }, [
                    el("span", { className: "block-meta", text: fmtMs(st.ms) }),
                    el("span", {
                      className: "state-tag",
                      "data-state": passed ? "pass" : "fail",
                      text: passed ? "Đạt" : "Lỗi",
                    }),
                  ]),
                ]),
                st.detail
                  ? el("p", { className: "dialog-stage-detail", text: String(st.detail) })
                  : null,
              ]);
            })
      ),
    ]);

    const warnings = Array.isArray(trial.warnings) ? trial.warnings : [];
    const warningsSection = el("section", null, [
      el("h2", { className: "dialog-section-title", text: "Cảnh báo" }),
      el(
        "ul",
        { className: "warnings-list" },
        warnings.length === 0
          ? [el("li", { className: "warnings-empty", text: "Không có cảnh báo." })]
          : warnings.map((w) => el("li", { text: String(w) }))
      ),
    ]);

    bodyEl.replaceChildren(
      kvSection,
      promptSection,
      axesSection,
      stagesSection,
      warningsSection
    );
  }

  function openTrialDialog(scenario, trialIdx) {
    const dialog = $("trial-dialog");
    if (!dialog) return;
    state.dialogScenario = scenario;
    state.dialogTrialIdx = trialIdx || 0;
    renderDialogContent();
    if (!dialog.open) {
      dialog.showModal();
    }
  }

  /* -------------------- Tab 3: Phòng thí nghiệm hồi quy & SVG tương tác -------------------- */

  function normalizeFallbackCurves(regime) {
    const raw = regime && regime.fallback_curves;
    const defaultX = Array.isArray(regime && regime.ols_curve_x) ? regime.ols_curve_x : [];
    const curves = [];

    if (Array.isArray(raw)) {
      for (const item of raw) {
        if (!item || typeof item !== "object") continue;
        const name = String(item.name || item.method || "Dự phòng");
        const xs = Array.isArray(item.x) ? item.x : defaultX;
        const ys = Array.isArray(item.y) ? item.y : [];
        if (xs.length > 0 && ys.length > 0) {
          curves.push({ key: name.toLowerCase(), name, x: xs, y: ys });
        }
      }
    } else if (raw && typeof raw === "object") {
      for (const [name, val] of Object.entries(raw)) {
        if (Array.isArray(val)) {
          if (defaultX.length > 0 && val.length > 0) {
            curves.push({ key: name.toLowerCase(), name, x: defaultX, y: val });
          }
        } else if (val && typeof val === "object") {
          const xs = Array.isArray(val.x) ? val.x : defaultX;
          const ys = Array.isArray(val.y) ? val.y : Array.isArray(val.y_pred) ? val.y_pred : [];
          if (xs.length > 0 && ys.length > 0) {
            curves.push({ key: name.toLowerCase(), name, x: xs, y: ys });
          }
        }
      }
    }
    return curves;
  }

  function computeNumericRange(values, padRatio) {
    const finite = values.filter(isFiniteNum);
    if (finite.length === 0) return [0, 1];
    let lo = Math.min(...finite);
    let hi = Math.max(...finite);
    if (hi === lo) {
      const span = Math.max(1e-6, Math.abs(lo) * 0.1 || 1);
      lo -= span;
      hi += span;
    } else {
      const pad = (hi - lo) * padRatio;
      lo -= pad;
      hi += pad;
    }
    return [lo, hi];
  }

  function buildPolylinePath(xs, ys, mapX, mapY) {
    const segments = [];
    let open = false;
    const n = Math.min(xs.length, ys.length);
    for (let i = 0; i < n; i += 1) {
      const xv = xs[i];
      const yv = ys[i];
      if (!isFiniteNum(xv) || !isFiniteNum(yv)) {
        open = false;
        continue;
      }
      const px = mapX(xv).toFixed(2);
      const py = mapY(yv).toFixed(2);
      segments.push(`${open ? "L" : "M"}${px},${py}`);
      open = true;
    }
    return segments.join(" ");
  }

  function lastFinitePoint(xs, ys) {
    const n = Math.min(xs.length, ys.length);
    for (let i = n - 1; i >= 0; i -= 1) {
      if (isFiniteNum(xs[i]) && isFiniteNum(ys[i])) {
        return { x: xs[i], y: ys[i] };
      }
    }
    return null;
  }

  function resolveDirectLabelPositions(labels, minY, maxY, minGap) {
    // Khử chồng lấn theo trục dọc để nhãn cuối đường (OLS, Huber, RANSAC, Ridge) luôn dễ đọc
    const sorted = labels
      .map((item) => Object.assign({}, item, { yPos: item.yTarget }))
      .sort((a, b) => a.yPos - b.yPos);

    for (let i = 0; i < sorted.length; i += 1) {
      if (i === 0) {
        sorted[i].yPos = Math.max(minY, sorted[i].yPos);
      } else {
        sorted[i].yPos = Math.max(sorted[i].yPos, sorted[i - 1].yPos + minGap);
      }
    }
    for (let i = sorted.length - 1; i >= 0; i -= 1) {
      if (i === sorted.length - 1) {
        sorted[i].yPos = Math.min(maxY, sorted[i].yPos);
      } else {
        sorted[i].yPos = Math.min(sorted[i].yPos, sorted[i + 1].yPos - minGap);
      }
    }
    return sorted;
  }

  function renderFitSvg(regime) {
    const host = $("fit-svg-host");
    const readout = $("fit-readout");
    if (!host) return;
    if (readout) readout.textContent = "";

    const xPlot = Array.isArray(regime.x_plot) ? regime.x_plot : [];
    const yPlot = Array.isArray(regime.y_plot) ? regime.y_plot : [];
    const olsX = Array.isArray(regime.ols_curve_x) ? regime.ols_curve_x : [];
    const olsY = Array.isArray(regime.ols_curve_y) ? regime.ols_curve_y : [];
    const ciLow = Array.isArray(regime.ci_low) ? regime.ci_low : [];
    const ciHigh = Array.isArray(regime.ci_high) ? regime.ci_high : [];
    const fallbacks = normalizeFallbackCurves(regime);

    const allX = [...xPlot, ...olsX];
    const allY = [...yPlot, ...olsY, ...ciLow, ...ciHigh];
    for (const fb of fallbacks) {
      allX.push(...fb.x);
      allY.push(...fb.y);
    }

    const W = 560;
    const H = 320;
    const padL = 62;
    const padR = 88;
    const padT = 18;
    const padB = 34;
    const plotW = W - padL - padR;
    const plotH = H - padT - padB;

    const svg = svgEl("svg", {
      class: "plot-svg",
      viewBox: `0 0 ${W} ${H}`,
      role: "img",
      "aria-label": `Đường khớp và dải tin cậy 95% của ${regime.title || regime.regime_id}`,
    });

    if (allX.filter(isFiniteNum).length === 0 || allY.filter(isFiniteNum).length === 0) {
      svg.appendChild(
        svgEl(
          "text",
          {
            x: W / 2,
            y: H / 2,
            "text-anchor": "middle",
            class: "plot-tick-label",
          },
          "Không có tọa độ hữu hạn để dựng đường khớp."
        )
      );
      host.replaceChildren(svg);
      return;
    }

    const [xMin, xMax] = computeNumericRange(allX, 0.04);
    const [yMin, yMax] = computeNumericRange(allY, 0.08);
    const mapX = (x) => padL + ((x - xMin) / (xMax - xMin)) * plotW;
    const mapY = (y) => padT + (1 - (y - yMin) / (yMax - yMin)) * plotH;

    // Lưới ngang mảnh (4 mốc) và nhãn trục Y
    const yTicks = 4;
    for (let i = 0; i <= yTicks; i += 1) {
      const val = yMin + ((yMax - yMin) * i) / yTicks;
      const py = mapY(val);
      svg.appendChild(
        svgEl("line", {
          class: "plot-gridline",
          x1: padL,
          x2: W - padR,
          y1: py.toFixed(2),
          y2: py.toFixed(2),
        })
      );
      svg.appendChild(
        svgEl(
          "text",
          {
            class: "plot-tick-label",
            x: padL - 8,
            y: (py + 3.5).toFixed(2),
            "text-anchor": "end",
          },
          fmtAxisTick(val)
        )
      );
    }

    // Trục đáy X và nhãn mốc X
    svg.appendChild(
      svgEl("line", {
        class: "plot-axis",
        x1: padL,
        x2: W - padR,
        y1: H - padB,
        y2: H - padB,
      })
    );
    const xTicks = 4;
    for (let i = 0; i <= xTicks; i += 1) {
      const val = xMin + ((xMax - xMin) * i) / xTicks;
      const px = mapX(val);
      svg.appendChild(
        svgEl(
          "text",
          {
            class: "plot-tick-label",
            x: px.toFixed(2),
            y: H - 12,
            "text-anchor": "middle",
          },
          fmtAxisTick(val)
        )
      );
    }

    // Dải tin cậy 95% CI
    const ciPtsUpper = [];
    const ciPtsLower = [];
    const ciLen = Math.min(olsX.length, ciLow.length, ciHigh.length);
    for (let i = 0; i < ciLen; i += 1) {
      if (isFiniteNum(olsX[i]) && isFiniteNum(ciLow[i]) && isFiniteNum(ciHigh[i])) {
        ciPtsUpper.push(`${mapX(olsX[i]).toFixed(2)},${mapY(ciHigh[i]).toFixed(2)}`);
        ciPtsLower.unshift(`${mapX(olsX[i]).toFixed(2)},${mapY(ciLow[i]).toFixed(2)}`);
      }
    }
    if (ciPtsUpper.length >= 2) {
      svg.appendChild(
        svgEl("polygon", {
          points: ciPtsUpper.concat(ciPtsLower).join(" "),
          fill: "var(--series-ci)",
          stroke: "none",
        })
      );
    }

    const directLabels = [];

    // Các đường dự phòng Huber / RANSAC / Ridge
    for (const fb of fallbacks) {
      const styleMeta = FALLBACK_STYLES[fb.key] || {
        label: fb.name,
        color: "var(--ink-secondary)",
        dash: "4 3",
      };
      const pathD = buildPolylinePath(fb.x, fb.y, mapX, mapY);
      if (!pathD) continue;
      svg.appendChild(
        svgEl("path", {
          d: pathD,
          fill: "none",
          stroke: styleMeta.color,
          "stroke-width": "1.9",
          "stroke-dasharray": styleMeta.dash,
        })
      );
      const endPt = lastFinitePoint(fb.x, fb.y);
      if (endPt) {
        directLabels.push({
          text: styleMeta.label,
          color: styleMeta.color,
          xEnd: mapX(endPt.x),
          yTarget: mapY(endPt.y),
        });
      }
    }

    // Đường khớp OLS chính
    const olsPathD = buildPolylinePath(olsX, olsY, mapX, mapY);
    if (olsPathD) {
      svg.appendChild(
        svgEl("path", {
          d: olsPathD,
          fill: "none",
          stroke: "var(--series-ols)",
          "stroke-width": "2.2",
        })
      );
      const endOls = lastFinitePoint(olsX, olsY);
      if (endOls) {
        directLabels.push({
          text: "OLS",
          color: "var(--series-ols)",
          xEnd: mapX(endOls.x),
          yTarget: mapY(endOls.y),
        });
      }
    }

    // Nhãn trực tiếp cuối đường (quy tắc U16, không cần hộp chú giải rời)
    const placedLabels = resolveDirectLabelPositions(
      directLabels,
      padT + 10,
      H - padB - 4,
      14
    );
    const labelX = W - padR + 8;
    for (const lbl of placedLabels) {
      if (Math.abs(lbl.yPos - lbl.yTarget) > 3) {
        svg.appendChild(
          svgEl("line", {
            x1: Math.min(lbl.xEnd + 2, labelX - 4).toFixed(2),
            y1: lbl.yTarget.toFixed(2),
            x2: (labelX - 3).toFixed(2),
            y2: (lbl.yPos - 3).toFixed(2),
            stroke: lbl.color,
            "stroke-width": "0.8",
            "stroke-opacity": "0.65",
          })
        );
      }
      svg.appendChild(
        svgEl(
          "text",
          {
            class: "plot-direct-label",
            x: labelX,
            y: lbl.yPos.toFixed(2),
            fill: lbl.color,
          },
          lbl.text
        )
      );
    }

    // Các điểm dữ liệu quan sát có tương tác chuột và bàn phím
    const nPts = Math.min(xPlot.length, yPlot.length);
    for (let i = 0; i < nPts; i += 1) {
      const xv = xPlot[i];
      const yv = yPlot[i];
      if (!isFiniteNum(xv) || !isFiniteNum(yv)) continue;
      const cx = mapX(xv).toFixed(2);
      const cy = mapY(yv).toFixed(2);
      const info = `#${i + 1}: x = ${fmtCompact(xv)}, y = ${fmtCompact(yv)}`;
      const pt = svgEl("circle", {
        class: "plot-point",
        cx,
        cy,
        r: "3.6",
        fill: "var(--series-point)",
        stroke: "var(--bg)",
        "stroke-width": "1",
        tabindex: "0",
        role: "img",
        "aria-label": info,
      });
      const showInfo = () => {
        if (readout) readout.textContent = info;
      };
      pt.addEventListener("mouseenter", showInfo);
      pt.addEventListener("focus", showInfo);
      svg.appendChild(pt);
    }

    host.replaceChildren(svg);
  }

  function renderResidualSvg(regime) {
    const host = $("resid-svg-host");
    const readout = $("resid-readout");
    if (!host) return;
    if (readout) readout.textContent = "";

    const fitted = Array.isArray(regime.fitted) ? regime.fitted : [];
    const residuals = Array.isArray(regime.residuals) ? regime.residuals : [];
    const pairs = [];
    const n = Math.min(fitted.length, residuals.length);
    for (let i = 0; i < n; i += 1) {
      if (isFiniteNum(fitted[i]) && isFiniteNum(residuals[i])) {
        pairs.push({ idx: i + 1, x: fitted[i], y: residuals[i] });
      }
    }

    const W = 560;
    const H = 320;
    const padL = 62;
    const padR = 24;
    const padT = 18;
    const padB = 34;
    const plotW = W - padL - padR;
    const plotH = H - padT - padB;

    const svg = svgEl("svg", {
      class: "plot-svg",
      viewBox: `0 0 ${W} ${H}`,
      role: "img",
      "aria-label": `Phần dư theo giá trị dự báo của ${regime.title || regime.regime_id}`,
    });

    if (pairs.length === 0) {
      svg.appendChild(
        svgEl(
          "text",
          {
            x: W / 2,
            y: H / 2,
            "text-anchor": "middle",
            class: "plot-tick-label",
          },
          "Không có dữ liệu phần dư hữu hạn."
        )
      );
      host.replaceChildren(svg);
      return;
    }

    const [xMin, xMax] = computeNumericRange(
      pairs.map((p) => p.x),
      0.06
    );
    // Luôn bao gồm mốc 0 trong miền trục tung; khi mọi phần dư bằng 0 thì lấy dải đối xứng nhỏ
    const residVals = pairs.map((p) => p.y).concat([0]);
    const maxAbsResid = Math.max(...residVals.map((v) => Math.abs(v)));
    let yMin;
    let yMax;
    if (maxAbsResid <= 1e-12) {
      yMin = -1e-6;
      yMax = 1e-6;
    } else {
      [yMin, yMax] = computeNumericRange(residVals, 0.12);
    }

    const mapX = (x) => padL + ((x - xMin) / (xMax - xMin)) * plotW;
    const mapY = (y) => padT + (1 - (y - yMin) / (yMax - yMin)) * plotH;

    const yTicks = 4;
    for (let i = 0; i <= yTicks; i += 1) {
      const val = yMin + ((yMax - yMin) * i) / yTicks;
      const py = mapY(val);
      svg.appendChild(
        svgEl("line", {
          class: "plot-gridline",
          x1: padL,
          x2: W - padR,
          y1: py.toFixed(2),
          y2: py.toFixed(2),
        })
      );
      svg.appendChild(
        svgEl(
          "text",
          {
            class: "plot-tick-label",
            x: padL - 8,
            y: (py + 3.5).toFixed(2),
            "text-anchor": "end",
          },
          fmtAxisTick(val)
        )
      );
    }

    // Đường tham chiếu y = 0
    const zeroY = mapY(0);
    svg.appendChild(
      svgEl("line", {
        class: "plot-zero-line",
        x1: padL,
        x2: W - padR,
        y1: zeroY.toFixed(2),
        y2: zeroY.toFixed(2),
      })
    );
    svg.appendChild(
      svgEl(
        "text",
        {
          class: "plot-tick-label",
          x: W - padR + 6,
          y: (zeroY + 3.5).toFixed(2),
        },
        "0"
      )
    );

    // Trục đáy X
    svg.appendChild(
      svgEl("line", {
        class: "plot-axis",
        x1: padL,
        x2: W - padR,
        y1: H - padB,
        y2: H - padB,
      })
    );
    const xTicks = 4;
    for (let i = 0; i <= xTicks; i += 1) {
      const val = xMin + ((xMax - xMin) * i) / xTicks;
      const px = mapX(val);
      svg.appendChild(
        svgEl(
          "text",
          {
            class: "plot-tick-label",
            x: px.toFixed(2),
            y: H - 12,
            "text-anchor": "middle",
          },
          fmtAxisTick(val)
        )
      );
    }

    for (const p of pairs) {
      const cx = mapX(p.x).toFixed(2);
      const cy = mapY(p.y).toFixed(2);
      const info = `#${p.idx}: dự báo = ${fmtCompact(p.x)}, phần dư = ${fmtCompact(p.y)}`;
      const pt = svgEl("circle", {
        class: "plot-point",
        cx,
        cy,
        r: "3.8",
        fill: "var(--series-ols)",
        stroke: "var(--bg)",
        "stroke-width": "1",
        tabindex: "0",
        role: "img",
        "aria-label": info,
      });
      const showInfo = () => {
        if (readout) readout.textContent = info;
      };
      pt.addEventListener("mouseenter", showInfo);
      pt.addEventListener("focus", showInfo);
      svg.appendChild(pt);
    }

    host.replaceChildren(svg);
  }

  function formatFallbackList(arr) {
    if (!Array.isArray(arr) || arr.length === 0) return "Không kích hoạt";
    return arr.join(", ");
  }

  function renderActiveRegime(regime) {
    const titleEl = $("regime-active-title");
    const metaEl = $("regime-active-meta");
    const tagEl = $("regime-status-tag");
    const metricsBody = $("regime-metrics-body");
    const fbList = $("regime-fallback-list");
    const warnList = $("regime-warnings-list");

    if (!regime) return;

    if (titleEl) titleEl.textContent = regime.title || regime.regime_id || "Chế độ hồi quy";
    if (metaEl) {
      const nText = isFiniteNum(regime.n) ? `n = ${regime.n}` : "";
      const degText = isFiniteNum(regime.degree) ? `bậc ${regime.degree}` : "";
      metaEl.textContent = [regime.regime_id, nText, degText].filter(Boolean).join(", ");
    }
    if (tagEl) {
      tagEl.setAttribute("data-state", regime.passed ? "pass" : "fail");
      tagEl.textContent = regime.passed ? "Đạt kỳ vọng" : "Cần kiểm tra";
    }

    renderFitSvg(regime);
    renderResidualSvg(regime);

    if (metricsBody) {
      const rows = [
        ["R²", fmtNum(regime.r2, 4), "Adj. R²", fmtNum(regime.adj_r2, 4)],
        ["RMSE", fmtCompact(regime.rmse), "LOOCV RMSE", fmtCompact(regime.loocv_rmse)],
        [
          "Sai số LOOCV (đóng vs rời)",
          fmtCompact(regime.loocv_exact_diff),
          "Cook's D cực đại",
          fmtCompact(regime.max_cooks_d),
        ],
        [
          "VIF cực đại",
          fmtCompact(regime.max_vif),
          "Cỡ mẫu / Bậc",
          `${isFiniteNum(regime.n) ? regime.n : "--"} / ${isFiniteNum(regime.degree) ? regime.degree : "--"}`,
        ],
      ];

      metricsBody.replaceChildren(
        ...rows.map(([k1, v1, k2, v2]) =>
          el("tr", null, [
            el("td", { className: "metric-k", text: k1 }),
            el("td", { className: "metric-v num-cell", text: v1 }),
            el("td", { className: "metric-k", text: k2 }),
            el("td", { className: "metric-v num-cell", text: v2 }),
          ])
        )
      );
    }

    if (fbList) {
      const triggered = Array.isArray(regime.fallbacks_triggered)
        ? regime.fallbacks_triggered
        : [];
      const expected = Array.isArray(regime.expected_fallbacks)
        ? regime.expected_fallbacks
        : [];
      const normSet = (items) =>
        Array.from(new Set(items.map((x) => String(x).toLowerCase()))).sort().join("|");
      const exactMatch =
        regime.checks && typeof regime.checks.fallbacks_ok === "boolean"
          ? regime.checks.fallbacks_ok
          : normSet(triggered) === normSet(expected);

      fbList.replaceChildren(
        el("div", { className: "inline-spec-row" }, [
          el("dt", { text: "Kích hoạt thực tế" }),
          el("dd", { text: formatFallbackList(triggered) }),
        ]),
        el("div", { className: "inline-spec-row" }, [
          el("dt", { text: "Kỳ vọng thiết kế" }),
          el("dd", { text: formatFallbackList(expected) }),
        ]),
        el("div", { className: "inline-spec-row" }, [
          el("dt", { text: "Đối chiếu" }),
          el("dd", null, [
            el("span", {
              className: "state-tag",
              "data-state": exactMatch ? "pass" : regime.passed ? "warn" : "fail",
              text: exactMatch ? "Khớp kỳ vọng" : "Khác danh sách kỳ vọng",
            }),
          ]),
        ])
      );
    }

    if (warnList) {
      const warnings = Array.isArray(regime.warnings) ? regime.warnings : [];
      warnList.replaceChildren(
        ...(warnings.length === 0
          ? [el("li", { className: "warnings-empty", text: "Không có cảnh báo." })]
          : warnings.map((w) => el("li", { text: String(w) })))
      );
    }
  }

  function renderRegressionTab(summary) {
    const regimes = Array.isArray(summary && summary.regression_regimes)
      ? summary.regression_regimes
      : [];
    const listHost = $("regime-list");
    if (!listHost) return;

    if (regimes.length === 0) {
      listHost.replaceChildren(
        el("p", { className: "block-meta", text: "Chưa có dữ liệu kiểm định hồi quy." })
      );
      return;
    }

    const exists = regimes.some((r) => r.regime_id === state.activeRegimeId);
    if (!exists) {
      state.activeRegimeId = regimes[0].regime_id;
    }

    listHost.replaceChildren(
      ...regimes.map((reg) => {
        const active = reg.regime_id === state.activeRegimeId;
        const btn = el(
          "button",
          {
            type: "button",
            className: "regime-item-btn",
            "aria-pressed": active ? "true" : "false",
          },
          [
            el("span", null, [
              el("span", { className: "regime-item-code", text: reg.regime_id || "" }),
              el("span", { className: "regime-item-title", text: reg.title || reg.regime_id || "" }),
            ]),
            el("span", {
              className: "state-tag",
              "data-state": reg.passed ? "pass" : "fail",
              text: reg.passed ? "Đạt" : "Lỗi",
            }),
          ]
        );
        btn.addEventListener("click", () => {
          state.activeRegimeId = reg.regime_id;
          renderRegressionTab(summary);
        });
        return btn;
      })
    );

    const activeRegime = regimes.find((r) => r.regime_id === state.activeRegimeId) || regimes[0];
    renderActiveRegime(activeRegime);
  }

  /* -------------------- Tab 4: Chạy thử, Lịch sử & Đối chiếu Baseline -------------------- */

  function renderHistoryRuns() {
    const select = $("select-history-run");
    const tbody = $("history-tbody");
    const runs = state.runs || [];

    if (select) {
      const prev = select.value;
      if (runs.length === 0) {
        select.replaceChildren(el("option", { value: "", text: "Chưa có phiên lịch sử" }));
      } else {
        select.replaceChildren(
          ...runs.map((r) => {
            const scoreStr = isFiniteNum(r.mean_score) ? r.mean_score.toFixed(1) : "--";
            return el("option", {
              value: r.id,
              text: `${r.id} (${scoreStr} điểm)`,
            });
          })
        );
        if (prev && runs.some((r) => r.id === prev)) {
          select.value = prev;
        }
      }
    }

    if (tbody) {
      if (runs.length === 0) {
        tbody.replaceChildren(
          el("tr", null, [
            el("td", {
              colspan: "4",
              className: "empty-cell",
              text: state.serverAvailable
                ? "Chưa có phiên chạy nào được lưu."
                : "Chế độ HTML độc lập không tải danh sách lịch sử từ máy chủ.",
            }),
          ])
        );
      } else {
        tbody.replaceChildren(
          ...runs.map((r) => {
            const btn = el("button", {
              type: "button",
              className: "scenario-title-btn",
              text: r.id,
            });
            btn.addEventListener("click", () => loadHistoricalRun(r.id));
            return el("tr", null, [
              el("th", { scope: "row" }, [btn]),
              el("td", { "data-label": "Thời điểm", text: fmtDateTime(r.created_at) }),
              el("td", {
                className: "num-cell",
                "data-label": "Điểm TB",
                text: isFiniteNum(r.mean_score) ? r.mean_score.toFixed(1) : "--",
              }),
              el("td", {
                className: "num-cell",
                "data-label": "Pass@k",
                text: fmtRate(r.pass_at_k),
              }),
            ]);
          })
        );
      }
    }

    const loadBtn = $("btn-load-run");
    const compareBtn = $("btn-compare-run");
    const hasRuns = state.serverAvailable && runs.length > 0;
    if (loadBtn) loadBtn.disabled = !hasRuns;
    if (compareBtn) compareBtn.disabled = !hasRuns;
  }

  function renderBaselineDiff(summary) {
    const overallTag = $("baseline-overall-tag");
    const sumEl = $("baseline-summary");
    const tbody = $("baseline-tbody");
    if (!sumEl || !tbody) return;

    const diff = state.customBaselineSummary
      ? computeClientBaselineDiff(summary, state.customBaselineSummary, state.customBaselineLabel)
      : normalizeBaselineDiff(summary);

    if (!diff) {
      if (overallTag) overallTag.hidden = true;
      sumEl.replaceChildren(
        el("span", {
          text: "Chưa có dữ liệu phiên chuẩn để so sánh. Chọn một phiên lịch sử phía trên hoặc chạy thêm một phiên mới.",
        })
      );
      tbody.replaceChildren(
        el("tr", null, [
          el("td", {
            colspan: "5",
            className: "empty-cell",
            text: "Chưa có bảng đối chiếu.",
          }),
        ])
      );
      return;
    }

    if (overallTag) {
      overallTag.hidden = false;
      overallTag.setAttribute("data-state", statusTagState(diff.status));
      overallTag.textContent = `[${diff.status}]`;
    }

    const deltaStr =
      diff.delta !== null
        ? `${diff.delta > 0 ? "+" : ""}${diff.delta.toFixed(2)}`
        : "--";

    sumEl.replaceChildren(
      el("span", null, [
        "Chuẩn đối chiếu:",
        el("span", { className: "baseline-stat-val", text: diff.sourceLabel }),
      ]),
      el("span", null, [
        "Điểm chuẩn:",
        el("span", {
          className: "baseline-stat-val",
          text: diff.baselineMean !== null ? diff.baselineMean.toFixed(1) : "--",
        }),
      ]),
      el("span", null, [
        "Điểm hiện tại:",
        el("span", {
          className: "baseline-stat-val",
          text: diff.currentMean !== null ? diff.currentMean.toFixed(1) : "--",
        }),
      ]),
      el("span", null, [
        "Chênh lệch:",
        el("span", { className: "baseline-stat-val", text: deltaStr }),
      ])
    );

    if (!diff.rows || diff.rows.length === 0) {
      tbody.replaceChildren(
        el("tr", null, [
          el("td", {
            colspan: "5",
            className: "empty-cell",
            text: "Không có chi tiết chênh lệch theo từng kịch bản.",
          }),
        ])
      );
      return;
    }

    tbody.replaceChildren(
      ...diff.rows.map((row) => {
        const dText =
          row.delta !== null
            ? `${row.delta > 0 ? "+" : ""}${row.delta.toFixed(2)}`
            : "--";
        return el("tr", null, [
          el("th", { scope: "row", text: row.title || row.id }),
          el("td", {
            className: "num-cell",
            "data-label": "Điểm chuẩn",
            text: row.baseline !== null ? row.baseline.toFixed(1) : "--",
          }),
          el("td", {
            className: "num-cell",
            "data-label": "Điểm hiện tại",
            text: row.current !== null ? row.current.toFixed(1) : "--",
          }),
          el("td", {
            className: "num-cell",
            "data-label": "Chênh lệch",
            text: dText,
          }),
          el("td", { "data-label": "Trạng thái" }, [
            el("span", {
              className: "state-tag",
              "data-state": statusTagState(row.status),
              text: `[${row.status}]`,
            }),
          ]),
        ]);
      })
    );
  }

  function updateServerControls() {
    const runBtn = $("btn-run-eval");
    const refreshBtn = $("btn-refresh-runs");
    const notice = $("runner-notice");

    if (runBtn) {
      runBtn.disabled = !state.serverAvailable || state.isRunning;
      runBtn.textContent = state.isRunning ? "Đang chạy kiểm định..." : "Chạy kiểm định";
    }
    if (refreshBtn) {
      refreshBtn.disabled = !state.serverAvailable || state.isRunning;
    }
    if (notice) {
      if (!state.serverAvailable) {
        notice.hidden = false;
        notice.textContent =
          "Đang mở tệp HTML độc lập. Khởi chạy python scripts/eval_lab/server.py để chạy kiểm định trực tiếp từ trình duyệt.";
      } else {
        notice.hidden = true;
        notice.textContent = "";
      }
    }
    renderHistoryRuns();
  }

  /* -------------------- Vẽ toàn bộ giao diện từ đối tượng summary -------------------- */

  function renderAll(summary) {
    state.summary = summary;

    const metaEl = $("active-run-meta");
    if (metaEl) {
      const rid = summary && summary.run_id ? String(summary.run_id) : "Chưa có mã phiên";
      metaEl.textContent = rid;
    }

    renderPipelineTab(summary);
    renderTrialsTab(summary);
    renderRegressionTab(summary);
    renderBaselineDiff(summary);
    updateServerControls();
  }

  /* -------------------- Giao tiếp REST API với server.py -------------------- */

  async function fetchJson(url, options) {
    const resp = await fetch(url, options);
    let data = null;
    try {
      data = await resp.json();
    } catch (_) {
      data = null;
    }
    if (!resp.ok) {
      const msg =
        (data && data.error) || `Máy chủ trả về mã lỗi HTTP ${resp.status}.`;
      throw new Error(msg);
    }
    return data;
  }

  async function refreshRunsList() {
    if (!state.serverAvailable) return;
    try {
      const data = await fetchJson("/api/runs");
      state.runs = Array.isArray(data) ? data : Array.isArray(data && data.runs) ? data.runs : [];
      renderHistoryRuns();
    } catch (err) {
      setLiveStatus(`Không thể tải danh sách phiên lịch sử: ${err.message}`, "error");
    }
  }

  async function loadHistoricalRun(runId) {
    if (!state.serverAvailable || !runId) return;
    setLiveStatus(`Đang tải phiên ${runId}...`);
    try {
      const data = await fetchJson(`/api/runs/${encodeURIComponent(runId)}`);
      state.customBaselineSummary = null;
      state.customBaselineLabel = null;
      renderAll(data);
      setLiveStatus(`Đã nạp dữ liệu phiên ${data.run_id || runId}.`, "success");
    } catch (err) {
      setLiveStatus(`Lỗi tải phiên ${runId}: ${err.message}`, "error");
    }
  }

  async function compareWithHistoricalRun(runId) {
    if (!state.serverAvailable || !runId || !state.summary) return;
    setLiveStatus(`Đang đối chiếu với phiên chuẩn ${runId}...`);
    try {
      const baseData = await fetchJson(`/api/runs/${encodeURIComponent(runId)}`);
      state.customBaselineSummary = baseData;
      state.customBaselineLabel = runId;
      renderPipelineTab(state.summary);
      renderBaselineDiff(state.summary);
      setLiveStatus(`Đã cập nhật bảng đối chiếu với phiên chuẩn ${runId}.`, "success");
    } catch (err) {
      setLiveStatus(`Không thể tải phiên chuẩn ${runId}: ${err.message}`, "error");
    }
  }

  async function handleRunSubmit(event) {
    event.preventDefault();
    if (!state.serverAvailable || state.isRunning) return;

    const scanInput = $("input-scan-dirs");
    const trialsInput = $("input-trials");
    const seedInput = $("input-seed");
    const builtinInput = $("input-only-builtin");

    const trials = Number.parseInt(trialsInput ? trialsInput.value : "3", 10);
    const seed = Number.parseInt(seedInput ? seedInput.value : "42", 10);
    if (!Number.isInteger(trials) || trials < 1 || trials > 10) {
      setLiveStatus("Số lần thử phải là số nguyên từ 1 đến 10.", "error");
      return;
    }
    if (!Number.isInteger(seed)) {
      setLiveStatus("Hạt giống ngẫu nhiên phải là số nguyên hợp lệ.", "error");
      return;
    }

    const rawScan = scanInput ? scanInput.value.trim() : "";
    const scanDirs = rawScan
      ? rawScan
          .split(/[,;\n]+/)
          .map((s) => s.trim())
          .filter(Boolean)
      : [];

    const payload = {
      scan_dirs: scanDirs,
      trials,
      only_builtin: Boolean(builtinInput && builtinInput.checked),
      seed,
    };

    state.isRunning = true;
    updateServerControls();
    setLiveStatus(`Đang chạy kiểm định với ${trials} lần thử...`);

    try {
      const newSummary = await fetchJson("/api/run", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload),
      });
      state.customBaselineSummary = null;
      state.customBaselineLabel = null;
      renderAll(newSummary);
      await refreshRunsList();
      const score =
        newSummary && newSummary.overall && isFiniteNum(newSummary.overall.mean_score)
          ? `${newSummary.overall.mean_score.toFixed(1)} / 100`
          : "--";
      setLiveStatus(
        `Hoàn tất phiên ${newSummary.run_id || "mới"}, điểm trung bình ${score}.`,
        "success"
      );
    } catch (err) {
      setLiveStatus(`Chạy kiểm định thất bại: ${err.message}`, "error");
    } finally {
      state.isRunning = false;
      updateServerControls();
    }
  }

  /* -------------------- Khởi tạo sự kiện và nạp dữ liệu ban đầu -------------------- */

  function bindInteractiveControls() {
    const sourceSel = $("filter-source");
    const genreSel = $("filter-genre");
    const searchInput = $("filter-search");
    const filterForm = $("trials-filter-form");

    if (filterForm) {
      filterForm.addEventListener("submit", (e) => e.preventDefault());
    }
    if (sourceSel) {
      sourceSel.addEventListener("change", () => {
        state.filters.source = sourceSel.value;
        if (state.summary) renderTrialsTab(state.summary);
      });
    }
    if (genreSel) {
      genreSel.addEventListener("change", () => {
        state.filters.genre = genreSel.value;
        if (state.summary) renderTrialsTab(state.summary);
      });
    }
    if (searchInput) {
      searchInput.addEventListener("input", () => {
        state.filters.query = searchInput.value;
        if (state.summary) renderTrialsTab(state.summary);
      });
    }

    const runForm = $("run-eval-form");
    if (runForm) {
      runForm.addEventListener("submit", handleRunSubmit);
    }

    const refreshBtn = $("btn-refresh-runs");
    if (refreshBtn) {
      refreshBtn.addEventListener("click", refreshRunsList);
    }

    const loadBtn = $("btn-load-run");
    if (loadBtn) {
      loadBtn.addEventListener("click", () => {
        const sel = $("select-history-run");
        if (sel && sel.value) loadHistoricalRun(sel.value);
      });
    }

    const compareBtn = $("btn-compare-run");
    if (compareBtn) {
      compareBtn.addEventListener("click", () => {
        const sel = $("select-history-run");
        if (sel && sel.value) compareWithHistoricalRun(sel.value);
      });
    }
  }

  async function bootstrap() {
    initThemeToggle();
    initTabsAndShortcuts();
    initTrialDialog();
    bindInteractiveControls();

    const hasPreloaded =
      typeof window.__PRELOADED_SUMMARY__ === "object" &&
      window.__PRELOADED_SUMMARY__ !== null;

    if (hasPreloaded) {
      state.serverAvailable = false;
      renderAll(window.__PRELOADED_SUMMARY__);
    }

    if (window.location.protocol === "file:") {
      if (!hasPreloaded) {
        setLiveStatus(
          "Không tìm thấy dữ liệu nhúng trong tệp HTML độc lập. Hãy chạy python scripts/eval_lab/server.py.",
          "error"
        );
      }
      return;
    }

    // Kiểm tra khả năng kết nối máy chủ HTTP
    try {
      const health = await fetchJson("/api/health");
      state.serverAvailable = Boolean(health && health.ok);
    } catch (_) {
      state.serverAvailable = false;
      updateServerControls();
      if (!hasPreloaded) {
        setLiveStatus(
          "Không kết nối được máy chủ kiểm định. Hãy kiểm tra tiến trình server.py.",
          "error"
        );
      }
      return;
    }

    if (!hasPreloaded) {
      setLiveStatus("Đang tải kết quả kiểm định mới nhất...");
      try {
        const latest = await fetchJson("/api/latest");
        renderAll(latest);
        setLiveStatus("");
      } catch (err) {
        setLiveStatus(`Không thể tải kết quả kiểm định: ${err.message}`, "error");
        updateServerControls();
      }
    } else {
      updateServerControls();
    }

    await refreshRunsList();
  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", bootstrap);
  } else {
    bootstrap();
  }
})();
