(() => {
  "use strict";

  const CONFIG = {
    spreadsheetId: "14U-2m2uKBaYq6tI42blFbhf-7ipvjtO06XSEcbVafmQ",
    gid: "0",
    range: "I103:L126",
    defaultIntervalMs: 10000,
    requestTimeoutMs: 12000,
    maxChangeHistory: 12,
  };

  const state = {
    rows: [],
    prevByName: new Map(),
    deltasByName: new Map(), // { performedDelta, totalDelta, percentDelta, changedAt }
    changeHistory: [],
    lastSig: null,
    lastSyncDate: null,
    syncCount: 0,
    intervalMs: CONFIG.defaultIntervalMs,
    secondsLeft: CONFIG.defaultIntervalMs / 1000,
    isFetching: false,
    chartSort: "desc", // 'desc' | 'sheet'
    tableSort: { key: "index", dir: "asc" },
    filter: "all", // 'all' | 'above' | 'below' | 'changed'
    search: "",
    kpiValues: {
      teachers: 0,
      performed: 0,
      total: 0,
      avgPercent: 0,
      maxPercent: 0,
      minPercent: 0,
    },
  };

  let barChart = null;
  let donutChart = null;
  let pollTimerId = null;
  let countdownTimerId = null;
  let callbackCounter = 0;

  // DOM helpers
  const $ = (id) => document.getElementById(id);

  const AVATAR_PALETTES = [
    { bg: "rgba(16,185,129,0.14)", fg: "#047857" },
    { bg: "rgba(79,70,229,0.14)", fg: "#4338ca" },
    { bg: "rgba(2,132,199,0.14)", fg: "#0369a1" },
    { bg: "rgba(217,119,6,0.14)", fg: "#b45309" },
    { bg: "rgba(219,39,119,0.14)", fg: "#be185d" },
    { bg: "rgba(124,58,237,0.14)", fg: "#6d28d9" },
  ];

  function getAvatarPalette(index) {
    return AVATAR_PALETTES[index % AVATAR_PALETTES.length];
  }

  function getTeacherInitials(name) {
    const cleaned = name.replace(/^ครู/, "").trim();
    return cleaned.slice(0, 2) || name.slice(0, 2) || "ค";
  }

  function formatNumber(num, decimals = 0) {
    if (!Number.isFinite(num)) return "--";
    return num.toLocaleString("th-TH", {
      minimumFractionDigits: decimals,
      maximumFractionDigits: decimals,
    });
  }

  function formatTime(date) {
    return date.toLocaleTimeString("th-TH", {
      hour: "2-digit",
      minute: "2-digit",
      second: "2-digit",
      hour12: false,
    });
  }

  function escapeHtml(str) {
    return String(str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function animateValue(el, from, to, decimals = 0, duration = 450) {
    if (!el) return;
    if (!Number.isFinite(from) || Math.abs(to - from) < 0.0001) {
      el.textContent = formatNumber(to, decimals);
      return;
    }
    const start = performance.now();
    function step(now) {
      const progress = Math.min((now - start) / duration, 1);
      const eased = 1 - Math.pow(1 - progress, 3);
      const current = from + (to - from) * eased;
      el.textContent = formatNumber(current, decimals);
      if (progress < 1) {
        requestAnimationFrame(step);
      } else {
        el.textContent = formatNumber(to, decimals);
      }
    }
    requestAnimationFrame(step);
  }

  function showToast(message, isError = false) {
    const container = $("toastContainer");
    const toast = document.createElement("div");
    toast.className = `toast${isError ? " toast-error" : ""}`;
    toast.textContent = message;
    container.appendChild(toast);
    setTimeout(() => {
      toast.style.opacity = "0";
      toast.style.transform = "translateY(8px)";
      toast.style.transition = "all 0.25s ease";
      setTimeout(() => toast.remove(), 260);
    }, 4500);
  }

  function setStatus(mode, label) {
    const statusEl = $("liveStatus");
    statusEl.classList.remove("online", "error", "paused");
    if (mode) statusEl.classList.add(mode);
    $("liveLabel").textContent = label;
  }

  /**
   * Fetches Google Sheet range via Google Visualization API (JSONP).
   * Works seamlessly from file://, localhost, or any hosted domain with zero CORS issues.
   */
  function fetchSheetGViz() {
    return new Promise((resolve, reject) => {
      callbackCounter += 1;
      const cbName = `__dutySheetGvizCb_${Date.now()}_${callbackCounter}`;
      const script = document.createElement("script");
      let settled = false;

      const cleanup = () => {
        if (script.parentNode) script.parentNode.removeChild(script);
        try {
          delete window[cbName];
        } catch {
          window[cbName] = undefined;
        }
      };

      const timeoutId = setTimeout(() => {
        if (settled) return;
        settled = true;
        cleanup();
        reject(new Error("หมดเวลาการเชื่อมต่อกับ Google Sheets"));
      }, CONFIG.requestTimeoutMs);

      window[cbName] = (response) => {
        if (settled) return;
        settled = true;
        clearTimeout(timeoutId);
        cleanup();
        if (!response || response.status !== "ok" || !response.table) {
          reject(new Error("ไม่สามารถอ่านข้อมูลจาก Google Sheets ได้"));
          return;
        }
        resolve(response);
      };

      script.onerror = () => {
        if (settled) return;
        settled = true;
        clearTimeout(timeoutId);
        cleanup();
        reject(new Error("เชื่อมต่อ Google Sheets ไม่สำเร็จ กรุณาตรวจสอบอินเทอร์เน็ตหรือสิทธิ์การแชร์"));
      };

      const params = new URLSearchParams({
        gid: CONFIG.gid,
        range: CONFIG.range,
        headers: "1",
        tqx: `out:json;responseHandler:${cbName}`,
        _ts: String(Date.now()),
      });

      script.src = `https://docs.google.com/spreadsheets/d/${CONFIG.spreadsheetId}/gviz/tq?${params.toString()}`;
      script.async = true;
      document.head.appendChild(script);
    });
  }

  function parseGVizResponse(response) {
    const rawRows = response.table.rows || [];
    const parsed = [];

    rawRows.forEach((row) => {
      const cells = row.c || [];
      const rawName = cells[0]?.v ?? cells[0]?.f ?? "";
      const name = String(rawName).trim();
      if (!name) return;

      const totalVal = Number(cells[1]?.v);
      const performedVal = Number(cells[2]?.v);
      const rawPctVal = Number(cells[3]?.v);

      const total = Number.isFinite(totalVal) ? totalVal : 0;
      const performed = Number.isFinite(performedVal) ? performedVal : 0;
      const percent = Number.isFinite(rawPctVal)
        ? rawPctVal
        : total > 0
        ? (performed / total) * 100
        : 0;
      const remaining = Math.max(0, total - performed);

      parsed.push({
        index: parsed.length + 1,
        name,
        total,
        performed,
        remaining,
        percent,
      });
    });

    return parsed;
  }

  function computeSummary(rows) {
    const count = rows.length;
    if (count === 0) {
      return {
        count: 0,
        totalQuota: 0,
        totalPerformed: 0,
        totalRemaining: 0,
        overallPercent: 0,
        avgPercent: 0,
        maxPercent: 0,
        minPercent: 0,
        maxTeachers: [],
        aboveCount: 0,
        belowCount: 0,
      };
    }

    const totalQuota = rows.reduce((sum, r) => sum + r.total, 0);
    const totalPerformed = rows.reduce((sum, r) => sum + r.performed, 0);
    const totalRemaining = Math.max(0, totalQuota - totalPerformed);
    const overallPercent = totalQuota > 0 ? (totalPerformed / totalQuota) * 100 : 0;
    const avgPercent = rows.reduce((sum, r) => sum + r.percent, 0) / count;

    let maxPercent = -Infinity;
    let minPercent = Infinity;
    rows.forEach((r) => {
      if (r.percent > maxPercent) maxPercent = r.percent;
      if (r.percent < minPercent) minPercent = r.percent;
    });

    const maxTeachers = rows
      .filter((r) => Math.abs(r.percent - maxPercent) < 0.005)
      .map((r) => r.name);

    const aboveCount = rows.filter((r) => r.percent >= avgPercent).length;
    const belowCount = count - aboveCount;

    return {
      count,
      totalQuota,
      totalPerformed,
      totalRemaining,
      overallPercent,
      avgPercent,
      maxPercent,
      minPercent,
      maxTeachers,
      aboveCount,
      belowCount,
    };
  }

  function getTier(percent, avgPercent) {
    const diff = percent - avgPercent;
    if (diff >= 0.5) return "high";
    if (diff <= -0.5) return "low";
    return "mid";
  }

  function detectChanges(newRows) {
    if (state.prevByName.size === 0) {
      const map = new Map();
      newRows.forEach((r) => map.set(r.name, { ...r }));
      state.prevByName = map;
      return [];
    }

    const now = new Date();
    const changes = [];
    const nextMap = new Map();

    newRows.forEach((row) => {
      const prev = state.prevByName.get(row.name);
      nextMap.set(row.name, { ...row });

      if (!prev) {
        changes.push({
          time: formatTime(now),
          name: row.name,
          detail: `เพิ่มรายชื่อใหม่ (${row.performed}/${row.total} • ${row.percent.toFixed(2)}%)`,
        });
        state.deltasByName.set(row.name, {
          performedDelta: row.performed,
          totalDelta: row.total,
          percentDelta: row.percent,
          changedAt: Date.now(),
        });
        return;
      }

      const performedDelta = row.performed - prev.performed;
      const totalDelta = row.total - prev.total;
      const percentDelta = row.percent - prev.percent;

      if (
        performedDelta !== 0 ||
        totalDelta !== 0 ||
        Math.abs(percentDelta) >= 0.005
      ) {
        const parts = [];
        if (performedDelta !== 0) {
          const sign = performedDelta > 0 ? "+" : "";
          parts.push(`ปฏิบัติ ${prev.performed} → ${row.performed} (${sign}${performedDelta})`);
        }
        if (totalDelta !== 0) {
          parts.push(`เต็ม ${prev.total} → ${row.total}`);
        }
        if (Math.abs(percentDelta) >= 0.005) {
          parts.push(`${prev.percent.toFixed(2)}% → ${row.percent.toFixed(2)}%`);
        }

        changes.push({
          time: formatTime(now),
          name: row.name,
          detail: parts.join(", "),
        });

        state.deltasByName.set(row.name, {
          performedDelta,
          totalDelta,
          percentDelta,
          changedAt: Date.now(),
        });
      }
    });

    state.prevByName = nextMap;
    return changes;
  }

  function renderChangeFeed() {
    const feedEl = $("changeFeed");
    const listEl = $("changeFeedList");

    if (state.changeHistory.length === 0) {
      feedEl.classList.add("hidden");
      return;
    }

    feedEl.classList.remove("hidden");
    listEl.innerHTML = state.changeHistory
      .map(
        (item) =>
          `<li><span class="cf-time">${escapeHtml(item.time)}</span><strong>${escapeHtml(item.name)}</strong>: ${escapeHtml(item.detail)}</li>`
      )
      .join("");
  }

  function flashCard(cardId) {
    const el = $(cardId);
    if (!el) return;
    el.classList.remove("flash-update");
    void el.offsetWidth;
    el.classList.add("flash-update");
  }

  function renderKPIs(summary, hadChanges) {
    const prev = state.kpiValues;

    animateValue($("kpiTeachers"), prev.teachers, summary.count, 0);
    $("kpiTeachersSub").textContent = `มีข้อมูลครบทั้ง ${summary.count} รายชื่อจาก Google Sheets`;

    animateValue($("kpiPerformed"), prev.performed, summary.totalPerformed, 0);
    $("kpiTotalQuota").textContent = formatNumber(summary.totalQuota, 0);
    $("kpiOverallProgress").style.width = `${Math.min(100, Math.max(0, summary.overallPercent)).toFixed(2)}%`;
    $("kpiRemainingText").textContent = `คงเหลือ ${formatNumber(summary.totalRemaining, 0)} ครั้ง (${(100 - summary.overallPercent).toFixed(2)}%)`;

    const perfDeltaEl = $("kpiPerformedDelta");
    if (hadChanges && summary.totalPerformed !== prev.performed) {
      const diff = summary.totalPerformed - prev.performed;
      perfDeltaEl.textContent = `${diff > 0 ? "+" : ""}${diff}`;
      perfDeltaEl.className = `delta-badge ${diff >= 0 ? "delta-up" : "delta-down"}`;
      flashCard("kpiPerformedCard");
    }

    animateValue($("kpiAvgPercent"), prev.avgPercent, summary.avgPercent, 2);
    $("kpiAvgSub").textContent = `สูงกว่า/เท่ากับเฉลี่ย ${summary.aboveCount} คน • ต่ำกว่า ${summary.belowCount} คน`;

    const avgDeltaEl = $("kpiAvgDelta");
    if (hadChanges && Math.abs(summary.avgPercent - prev.avgPercent) >= 0.005) {
      const diff = summary.avgPercent - prev.avgPercent;
      avgDeltaEl.textContent = `${diff > 0 ? "+" : ""}${diff.toFixed(2)}%`;
      avgDeltaEl.className = `delta-badge ${diff >= 0 ? "delta-up" : "delta-down"}`;
      flashCard("kpiAvgCard");
    }

    animateValue($("kpiMaxPercent"), prev.maxPercent, summary.maxPercent, 2);
    $("kpiMinPercent").textContent = `${summary.minPercent.toFixed(2)}%`;
    const maxNamesText =
      summary.maxTeachers.length > 0
        ? `สูงสุด (${summary.maxTeachers.length} คน): ${summary.maxTeachers.join(", ")}`
        : "สูงสุด: --";
    $("kpiMaxNames").textContent = maxNamesText;
    $("kpiMaxNames").title = maxNamesText;

    if (hadChanges && Math.abs(summary.maxPercent - prev.maxPercent) >= 0.005) {
      flashCard("kpiMaxMinCard");
    }

    state.kpiValues = {
      teachers: summary.count,
      performed: summary.totalPerformed,
      total: summary.totalQuota,
      avgPercent: summary.avgPercent,
      maxPercent: summary.maxPercent,
      minPercent: summary.minPercent,
    };
  }

  function getThemeColors() {
    const isDark = document.documentElement.getAttribute("data-theme") === "dark";
    return {
      text: isDark ? "#cbd5e1" : "#475569",
      grid: isDark ? "rgba(148, 163, 184, 0.12)" : "rgba(148, 163, 184, 0.22)",
      tooltipBg: isDark ? "#0f172a" : "#0f172a",
      remainSlice: isDark ? "#233252" : "#e2e8f0",
    };
  }

  // Chart.js plugin to draw average horizontal dashed reference line
  const avgLinePlugin = {
    id: "avgLinePlugin",
    afterDatasetsDraw(chart, _args, pluginOptions) {
      const avg = pluginOptions?.avg;
      if (!Number.isFinite(avg)) return;
      const {
        ctx,
        chartArea: { left, right },
        scales: { y },
      } = chart;
      const yPos = y.getPixelForValue(avg);
      if (!Number.isFinite(yPos)) return;

      ctx.save();
      ctx.beginPath();
      ctx.setLineDash([6, 5]);
      ctx.lineWidth = 2;
      ctx.strokeStyle = "#e11d48";
      ctx.moveTo(left, yPos);
      ctx.lineTo(right, yPos);
      ctx.stroke();

      ctx.setLineDash([]);
      const label = `เฉลี่ย ${avg.toFixed(2)}%`;
      ctx.font = "600 11px 'Noto Sans Thai', sans-serif";
      const padX = 7;
      const textWidth = ctx.measureText(label).width;
      const boxW = textWidth + padX * 2;
      const boxH = 20;
      const boxX = right - boxW - 4;
      const boxY = Math.max(chart.chartArea.top + 2, yPos - boxH - 4);

      ctx.fillStyle = "#e11d48";
      ctx.beginPath();
      ctx.roundRect(boxX, boxY, boxW, boxH, 6);
      ctx.fill();

      ctx.fillStyle = "#ffffff";
      ctx.textAlign = "left";
      ctx.textBaseline = "middle";
      ctx.fillText(label, boxX + padX, boxY + boxH / 2 + 0.5);
      ctx.restore();
    },
  };

  function renderCharts(rows, summary) {
    const theme = getThemeColors();
    $("legendAvgVal").textContent = `${summary.avgPercent.toFixed(2)}%`;

    const ordered = [...rows];
    if (state.chartSort === "desc") {
      ordered.sort((a, b) => b.percent - a.percent || b.performed - a.performed || a.index - b.index);
    } else {
      ordered.sort((a, b) => a.index - b.index);
    }

    const labels = ordered.map((r) => r.name.replace(/^ครู/, ""));
    const fullNames = ordered.map((r) => r.name);
    const dataValues = ordered.map((r) => Number(r.percent.toFixed(2)));
    const barColors = ordered.map((r) => {
      const tier = getTier(r.percent, summary.avgPercent);
      if (tier === "high") return "#10b981";
      if (tier === "low") return "#f59e0b";
      return "#0284c7";
    });

    const maxY = Math.max(20, Math.ceil((summary.maxPercent + 4) / 5) * 5);
    const clampedMaxY = Math.min(100, maxY);

    if (!barChart) {
      const ctx = $("barChart").getContext("2d");
      barChart = new Chart(ctx, {
        type: "bar",
        data: {
          labels,
          datasets: [
            {
              label: "ค่าร้อยละ (%)",
              data: dataValues,
              backgroundColor: barColors,
              borderRadius: 6,
              borderSkipped: false,
              maxBarThickness: 28,
            },
          ],
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          animation: { duration: 450 },
          interaction: { mode: "index", intersect: false },
          plugins: {
            legend: { display: false },
            avgLinePlugin: { avg: summary.avgPercent },
            tooltip: {
              backgroundColor: theme.tooltipBg,
              padding: 11,
              cornerRadius: 10,
              titleFont: { family: "'Noto Sans Thai', sans-serif", size: 13, weight: "700" },
              bodyFont: { family: "'Noto Sans Thai', sans-serif", size: 12 },
              callbacks: {
                title(items) {
                  const idx = items[0]?.dataIndex ?? 0;
                  return barChart.$orderedRows?.[idx]?.name || fullNames[idx] || "";
                },
                label(ctxItem) {
                  const row = barChart.$orderedRows?.[ctxItem.dataIndex];
                  if (!row) return `ค่าร้อยละ: ${ctxItem.formattedValue}%`;
                  return [
                    `ค่าร้อยละ: ${row.percent.toFixed(2)}%`,
                    `ปฏิบัติแล้ว: ${row.performed} / ${row.total} ครั้ง`,
                    `คงเหลือ: ${row.remaining} ครั้ง`,
                  ];
                },
              },
            },
          },
          scales: {
            x: {
              grid: { display: false },
              ticks: {
                color: theme.text,
                font: { family: "'Noto Sans Thai', sans-serif", size: 11 },
                maxRotation: 48,
                minRotation: 30,
                autoSkip: false,
              },
            },
            y: {
              beginAtZero: true,
              suggestedMax: clampedMaxY,
              grid: { color: theme.grid },
              ticks: {
                color: theme.text,
                font: { family: "'Plus Jakarta Sans', sans-serif", size: 11 },
                callback: (v) => `${v}%`,
              },
            },
          },
        },
        plugins: [avgLinePlugin],
      });
    } else {
      barChart.data.labels = labels;
      barChart.data.datasets[0].data = dataValues;
      barChart.data.datasets[0].backgroundColor = barColors;
      barChart.options.scales.y.suggestedMax = clampedMaxY;
      barChart.options.scales.x.ticks.color = theme.text;
      barChart.options.scales.y.ticks.color = theme.text;
      barChart.options.scales.y.grid.color = theme.grid;
      barChart.options.plugins.avgLinePlugin.avg = summary.avgPercent;
      barChart.update();
    }
    barChart.$orderedRows = ordered;

    // Donut chart
    $("donutCenterPct").textContent = `${summary.overallPercent.toFixed(2)}%`;
    $("donutDoneVal").textContent = `${formatNumber(summary.totalPerformed)} ครั้ง`;
    $("donutRemainVal").textContent = `${formatNumber(summary.totalRemaining)} ครั้ง`;

    if (!donutChart) {
      const dCtx = $("donutChart").getContext("2d");
      donutChart = new Chart(dCtx, {
        type: "doughnut",
        data: {
          labels: ["ปฏิบัติหน้าที่แล้ว", "คงเหลือตามตาราง"],
          datasets: [
            {
              data: [summary.totalPerformed, summary.totalRemaining],
              backgroundColor: ["#10b981", theme.remainSlice],
              borderWidth: 0,
              hoverOffset: 4,
            },
          ],
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          cutout: "74%",
          animation: { duration: 500 },
          plugins: {
            legend: { display: false },
            tooltip: {
              backgroundColor: theme.tooltipBg,
              padding: 10,
              cornerRadius: 8,
              bodyFont: { family: "'Noto Sans Thai', sans-serif", size: 12 },
              callbacks: {
                label(ctxItem) {
                  const val = ctxItem.raw;
                  const pct = summary.totalQuota > 0 ? ((val / summary.totalQuota) * 100).toFixed(2) : "0.00";
                  return `${ctxItem.label}: ${formatNumber(val)} ครั้ง (${pct}%)`;
                },
              },
            },
          },
        },
      });
    } else {
      donutChart.data.datasets[0].data = [summary.totalPerformed, summary.totalRemaining];
      donutChart.data.datasets[0].backgroundColor = ["#10b981", theme.remainSlice];
      donutChart.update();
    }
  }

  function renderLeaderboard(rows) {
    const listEl = $("leaderboardList");
    const top = [...rows]
      .sort((a, b) => b.percent - a.percent || b.performed - a.performed || a.index - b.index)
      .slice(0, 5);

    if (top.length === 0) {
      listEl.innerHTML = `<li class="skeleton-row">ยังไม่มีข้อมูล</li>`;
      return;
    }

    listEl.innerHTML = top
      .map((row, idx) => {
        const rank = idx + 1;
        const medalClass = rank <= 3 ? `lb-medal-${rank}` : "lb-medal-other";
        return `
          <li>
            <div class="lb-left">
              <span class="lb-medal ${medalClass}">${rank}</span>
              <span class="lb-name">${escapeHtml(row.name)}</span>
            </div>
            <div class="lb-score">
              ${row.percent.toFixed(2)}%
              <span class="lb-sub">(${row.performed}/${row.total})</span>
            </div>
          </li>
        `;
      })
      .join("");
  }

  function renderTable(rows, summary) {
    const tbody = $("tableBody");
    const tfoot = $("tableFoot");

    const q = state.search.trim().toLowerCase();
    let filtered = rows.filter((row) => {
      if (q && !row.name.toLowerCase().includes(q)) return false;
      if (state.filter === "above" && row.percent < summary.avgPercent) return false;
      if (state.filter === "below" && row.percent >= summary.avgPercent) return false;
      if (state.filter === "changed" && !state.deltasByName.has(row.name)) return false;
      return true;
    });

    const { key, dir } = state.tableSort;
    const mult = dir === "asc" ? 1 : -1;
    filtered.sort((a, b) => {
      if (key === "name") return a.name.localeCompare(b.name, "th") * mult;
      return (a[key] - b[key]) * mult || a.index - b.index;
    });

    $("visibleCount").textContent = String(filtered.length);
    $("totalCount").textContent = String(rows.length);

    // Update sort header visuals
    document.querySelectorAll(".data-table th.sortable").forEach((th) => {
      th.classList.remove("sorted-asc", "sorted-desc");
      if (th.dataset.sort === key) {
        th.classList.add(dir === "asc" ? "sorted-asc" : "sorted-desc");
      }
    });

    if (filtered.length === 0) {
      tbody.innerHTML = `<tr><td colspan="7" class="empty-cell">ไม่พบรายการที่ตรงกับเงื่อนไขการค้นหา</td></tr>`;
      tfoot.classList.add("hidden");
      return;
    }

    const now = Date.now();

    tbody.innerHTML = filtered
      .map((row) => {
        const tier = getTier(row.percent, summary.avgPercent);
        const palette = getAvatarPalette(row.index - 1);
        const delta = state.deltasByName.get(row.name);
        const isRecentChange = delta && now - delta.changedAt < 120000;

        let perfDeltaHtml = "";
        if (delta && delta.performedDelta !== 0) {
          const sign = delta.performedDelta > 0 ? "+" : "";
          const cls = delta.performedDelta > 0 ? "delta-up" : "delta-down";
          perfDeltaHtml = ` <span class="delta-badge ${cls}">${sign}${delta.performedDelta}</span>`;
        }

        const statusLabel =
          tier === "high"
            ? "สูงกว่าค่าเฉลี่ย"
            : tier === "low"
            ? "ต่ำกว่าค่าเฉลี่ย"
            : "ใกล้เคียงค่าเฉลี่ย";

        return `
          <tr class="${isRecentChange ? "row-updated" : ""}">
            <td class="rank-cell">${row.index}</td>
            <td>
              <div class="teacher-cell">
                <span class="avatar" style="background:${palette.bg};color:${palette.fg}">${escapeHtml(getTeacherInitials(row.name))}</span>
                <span class="teacher-name">${escapeHtml(row.name)}</span>
                ${isRecentChange ? `<span class="updated-tag">อัปเดต</span>` : ""}
              </div>
            </td>
            <td class="num-cell">${formatNumber(row.total)}</td>
            <td class="num-cell"><strong>${formatNumber(row.performed)}</strong>${perfDeltaHtml}</td>
            <td class="num-cell">${formatNumber(row.remaining)}</td>
            <td class="pct-cell">
              <div class="pct-wrap">
                <div class="pct-bar">
                  <div class="pct-fill tier-${tier}" style="width:${Math.min(100, Math.max(0, row.percent)).toFixed(2)}%"></div>
                </div>
                <span class="pct-num">${row.percent.toFixed(2)}%</span>
              </div>
            </td>
            <td><span class="status-badge status-${tier}">${statusLabel}</span></td>
          </tr>
        `;
      })
      .join("");

    // Footer totals for currently visible rows
    const visTotal = filtered.reduce((s, r) => s + r.total, 0);
    const visPerf = filtered.reduce((s, r) => s + r.performed, 0);
    const visRem = filtered.reduce((s, r) => s + r.remaining, 0);
    const visAvgPct = filtered.reduce((s, r) => s + r.percent, 0) / filtered.length;

    $("footTotal").textContent = formatNumber(visTotal);
    $("footPerformed").textContent = formatNumber(visPerf);
    $("footRemaining").textContent = formatNumber(visRem);
    $("footPercent").textContent = `เฉลี่ย ${visAvgPct.toFixed(2)}%`;
    tfoot.classList.remove("hidden");
  }

  function renderAll(hadChanges = false) {
    const summary = computeSummary(state.rows);
    renderKPIs(summary, hadChanges);
    renderCharts(state.rows, summary);
    renderLeaderboard(state.rows);
    renderTable(state.rows, summary);
    renderChangeFeed();
  }

  async function syncNow(isManual = false) {
    if (state.isFetching) return;
    state.isFetching = true;
    $("refreshIcon").classList.add("spinning");

    try {
      const response = await fetchSheetGViz();
      const rows = parseGVizResponse(response);

      if (rows.length === 0) {
        throw new Error("ไม่พบข้อมูลในช่วงเซลล์ I103:L126");
      }

      const changes = detectChanges(rows);
      const hadChanges = changes.length > 0;

      state.rows = rows;
      state.lastSig = response.sig || null;
      state.lastSyncDate = new Date();
      state.syncCount += 1;

      if (hadChanges) {
        state.changeHistory = [...changes, ...state.changeHistory].slice(0, CONFIG.maxChangeHistory);
        showToast(`อัปเดตข้อมูลใหม่ ${changes.length} รายการจาก Google Sheets`);
      } else if (isManual) {
        showToast("ซิงค์ข้อมูลล่าสุดเรียบร้อยแล้ว");
      }

      $("errorBanner").classList.add("hidden");
      setStatus(state.intervalMs > 0 ? "online" : "paused", state.intervalMs > 0 ? "LIVE • เชื่อมต่อแล้ว" : "หยุดอัตโนมัติ");
      $("liveTime").textContent = `อัปเดตล่าสุด ${formatTime(state.lastSyncDate)}`;
      $("syncStats").textContent = `ซิงค์สำเร็จ: ${formatNumber(state.syncCount)} ครั้ง • ล่าสุด ${formatTime(state.lastSyncDate)}`;

      renderAll(hadChanges);
    } catch (err) {
      $("errorMessage").textContent = err?.message || "ไม่สามารถเชื่อมต่อ Google Sheets ได้";
      $("errorBanner").classList.remove("hidden");
      setStatus("error", "เชื่อมต่อขัดข้อง");
      if (isManual) {
        showToast("ไม่สามารถดึงข้อมูลล่าสุดได้ กรุณาลองใหม่", true);
      }
    } finally {
      state.isFetching = false;
      $("refreshIcon").classList.remove("spinning");
      resetCountdown();
    }
  }

  function resetCountdown() {
    if (state.intervalMs <= 0) {
      $("countdownPill").textContent = "ปิด";
      return;
    }
    state.secondsLeft = Math.round(state.intervalMs / 1000);
    $("countdownPill").textContent = `${state.secondsLeft}s`;
  }

  function startScheduler() {
    stopScheduler();
    if (state.intervalMs <= 0) {
      setStatus("paused", "หยุดอัตโนมัติ");
      $("countdownPill").textContent = "ปิด";
      return;
    }

    resetCountdown();
    if (state.syncCount > 0) {
      setStatus("online", "LIVE • เชื่อมต่อแล้ว");
    }

    countdownTimerId = setInterval(() => {
      if (document.hidden || state.isFetching) return;
      state.secondsLeft = Math.max(0, state.secondsLeft - 1);
      $("countdownPill").textContent = `${state.secondsLeft}s`;
    }, 1000);

    pollTimerId = setInterval(() => {
      if (!document.hidden) {
        syncNow(false);
      }
    }, state.intervalMs);
  }

  function stopScheduler() {
    if (pollTimerId) clearInterval(pollTimerId);
    if (countdownTimerId) clearInterval(countdownTimerId);
    pollTimerId = null;
    countdownTimerId = null;
  }

  function exportCSV() {
    if (state.rows.length === 0) return;
    const header = ["ลำดับ", "รายชื่อครู", "จำนวนเต็ม", "จำนวนปฏิบัติ", "คงเหลือ", "ค่าร้อยละ"];
    const lines = [
      header.join(","),
      ...state.rows.map((r) =>
        [r.index, `"${r.name.replace(/"/g, '""')}"`, r.total, r.performed, r.remaining, r.percent.toFixed(2)].join(",")
      ),
    ];
    const bom = "\uFEFF";
    const blob = new Blob([bom + lines.join("\r\n")], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    const stamp = new Date().toISOString().slice(0, 10);
    a.href = url;
    a.download = `duty-report-${stamp}.csv`;
    a.click();
    URL.revokeObjectURL(url);
    showToast("ดาวน์โหลดไฟล์ CSV เรียบร้อยแล้ว");
  }

  function initTheme() {
    const saved = localStorage.getItem("duty-dashboard-theme");
    const theme = saved === "dark" ? "dark" : "light";
    document.documentElement.setAttribute("data-theme", theme);
  }

  function toggleTheme() {
    const current = document.documentElement.getAttribute("data-theme");
    const next = current === "dark" ? "light" : "dark";
    document.documentElement.setAttribute("data-theme", next);
    localStorage.setItem("duty-dashboard-theme", next);
    if (state.rows.length > 0) {
      const summary = computeSummary(state.rows);
      renderCharts(state.rows, summary);
    }
  }

  function bindEvents() {
    $("refreshBtn").addEventListener("click", () => {
      syncNow(true);
    });

    $("refreshInterval").addEventListener("change", (e) => {
      state.intervalMs = Number(e.target.value);
      startScheduler();
    });

    $("exportCsvBtn").addEventListener("click", exportCSV);
    $("themeToggleBtn").addEventListener("click", toggleTheme);

    $("fullscreenBtn").addEventListener("click", () => {
      if (!document.fullscreenElement) {
        document.documentElement.requestFullscreen?.().catch(() => {});
      } else {
        document.exitFullscreen?.().catch(() => {});
      }
    });

    $("clearChangesBtn").addEventListener("click", () => {
      state.changeHistory = [];
      state.deltasByName.clear();
      renderAll(false);
    });

    document.querySelectorAll("[data-chart-sort]").forEach((btn) => {
      btn.addEventListener("click", () => {
        document.querySelectorAll("[data-chart-sort]").forEach((b) => b.classList.remove("active"));
        btn.classList.add("active");
        state.chartSort = btn.dataset.chartSort;
        if (state.rows.length > 0) {
          renderCharts(state.rows, computeSummary(state.rows));
        }
      });
    });

    $("searchInput").addEventListener("input", (e) => {
      state.search = e.target.value;
      if (state.rows.length > 0) {
        renderTable(state.rows, computeSummary(state.rows));
      }
    });

    document.querySelectorAll(".pill[data-filter]").forEach((pill) => {
      pill.addEventListener("click", () => {
        document.querySelectorAll(".pill[data-filter]").forEach((p) => p.classList.remove("active"));
        pill.classList.add("active");
        state.filter = pill.dataset.filter;
        if (state.rows.length > 0) {
          renderTable(state.rows, computeSummary(state.rows));
        }
      });
    });

    document.querySelectorAll(".data-table th.sortable").forEach((th) => {
      th.addEventListener("click", () => {
        const key = th.dataset.sort;
        if (state.tableSort.key === key) {
          state.tableSort.dir = state.tableSort.dir === "asc" ? "desc" : "asc";
        } else {
          state.tableSort.key = key;
          state.tableSort.dir = key === "index" || key === "name" ? "asc" : "desc";
        }
        if (state.rows.length > 0) {
          renderTable(state.rows, computeSummary(state.rows));
        }
      });
    });

    // Immediately refresh when user switches back to this tab
    document.addEventListener("visibilitychange", () => {
      if (!document.hidden && state.intervalMs > 0) {
        syncNow(false);
      }
    });
  }

  // Bootstrap
  initTheme();
  bindEvents();
  startScheduler();
  syncNow(false);
})();
