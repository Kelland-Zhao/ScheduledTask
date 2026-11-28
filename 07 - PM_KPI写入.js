// V20261129.01 — PM KPI 数据写入（自动补齐缺失月份 A/B 骨架行，历史月幂等跳过，当前月支持刷新 C/D，E:J 为 ArrayFormula）

const PM_SOURCE_SS_ID = "1C7z16Ww22dfGxeqKRrBw27J-zmXXStAt2xoEYwL-V24";
const PM_DEST_SS_ID   = "1KYRwzlYZz9OK8NPAkndhc9MxGlLEILYsRbsMkSvcV_U";
const PM_KPI_SHEET    = "3.PM_KPI";
const PM_KPI_PROCESSES = ["AFT", "HSL+BOU", "ZAH", "TF", "PK", "IM"];

function _pmKpi_getCurrentYearMonth(now) {
  const d = now || new Date();
  if (typeof Utilities !== "undefined" && Utilities && typeof Utilities.formatDate === "function") {
    const tz = (typeof Session !== "undefined" && Session && typeof Session.getScriptTimeZone === "function")
      ? (Session.getScriptTimeZone() || "Asia/Shanghai")
      : "Asia/Shanghai";
    return Utilities.formatDate(d, tz, "yyyyMM");
  }
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, "0");
  return String(y) + m;
}

function _pmKpi_isBlank(val) {
  return val === "" || val === null || val === undefined;
}

/**
 * 规划 3.PM_KPI 需追加的 A/B 骨架行与需写入/刷新的 C/D 更新项（纯函数，便于单测）
 * @param {Array<Array<*>>} abcdVals 3.PM_KPI A:D 原始值（含表头）
 * @param {Object} groups Master Data 汇总 groups[ym][proc] = { total, valid }
 * @param {string} currentYm 当前自然月 YYYYMM（仅自动补齐 <= currentYm 的月份，且仅允许刷新 currentYm）
 * @returns {{ startAppendRow: number, rowsToAppend: Array<Array<*>>, updates: Array<{row: number, total: number, valid: number, key: string, isRefresh: boolean}> }}
 */
function _pmKpi_planUpdates(abcdVals, groups, currentYm) {
  const existingRows = {};
  let lastDataRow = 3; // 第 3 行为表头

  for (let i = 0; i < abcdVals.length; i++) {
    const a = String(abcdVals[i][0] || "").trim();
    const b = String(abcdVals[i][1] || "").trim();
    if (a || b) lastDataRow = Math.max(lastDataRow, i + 1);
    if (/^\d{6}$/.test(a) && b) {
      existingRows[a + "_" + b] = {
        row: i + 1,
        c: abcdVals[i][2],
        d: abcdVals[i][3]
      };
    }
  }

  // 1. 找出 Master Data 中已存在、<= currentYm、但 3.PM_KPI 尚未建行的 (YearMonth, Process)
  const validMonths = Object.keys(groups)
    .filter(function(ym) { return /^\d{6}$/.test(ym) && ym <= currentYm; })
    .sort();

  const startAppendRow = lastDataRow + 1;
  const rowsToAppend = [];
  const allRows = Object.assign({}, existingRows);
  let nextRow = startAppendRow;

  validMonths.forEach(function(ym) {
    const ymNum = Number(ym);
    PM_KPI_PROCESSES.forEach(function(proc) {
      const k = ym + "_" + proc;
      if (!allRows[k]) {
        rowsToAppend.push([ymNum, proc]);
        allRows[k] = { row: nextRow, c: "", d: "" };
        nextRow++;
      }
    });
  });

  // 2. 规划 C/D 写入与刷新：C 为空直接写入；当前自然月数值变化时刷新；历史月已有值跳过
  const updates = [];
  Object.keys(allRows).sort(function(k1, k2) { return allRows[k1].row - allRows[k2].row; }).forEach(function(k) {
    const ym   = k.substring(0, 6);
    const proc = k.substring(7);
    const g = groups[ym] && groups[ym][proc];
    if (!g) return;

    const info = allRows[k];
    if (_pmKpi_isBlank(info.c)) {
      updates.push({ row: info.row, total: g.total, valid: g.valid, key: k, isRefresh: false });
    } else if (ym === currentYm && (Number(info.c) !== g.total || Number(info.d) !== g.valid)) {
      updates.push({ row: info.row, total: g.total, valid: g.valid, key: k, isRefresh: true });
    }
  });

  return {
    startAppendRow: startAppendRow,
    rowsToAppend: rowsToAppend,
    updates: updates
  };
}

/** 从 Master Data 计算后，自动补齐缺失月份 A/B 行并写入/刷新 C/D 列（历史月已有值跳过） */
function writePMKPI(e) {
  const trigger = e ? "定时" : "手动";
  try {
    const srcSS  = SpreadsheetApp.openById(PM_SOURCE_SS_ID);
    const destSS = SpreadsheetApp.openById(PM_DEST_SS_ID);

    // 1. KPI排除条件：状态=启用 的 Workcenter 黑名单
    const excludeRows = srcSS.getSheetByName("KPI排除条件").getDataRange().getValues();
    const excluded = {};
    for (let i = 1; i < excludeRows.length; i++) {
      if (String(excludeRows[i][3]).trim() === "启用") {
        excluded[String(excludeRows[i][0]).trim()] = true;
      }
    }

    // 2. TF Machine Type：Workcenter → Machine Type_修正（SubProcess="TF" 时补充分类）
    const tfRows = srcSS.getSheetByName("TF Machine Type").getDataRange().getValues();
    const tfTypeMap = {};
    for (let i = 1; i < tfRows.length; i++) {
      tfTypeMap[String(tfRows[i][0]).trim()] = String(tfRows[i][2]).trim();
    }

    // 3. SubProcess → Process 映射
    function mapProcess(sub, key, wc) {
      if (key === "IM" || sub === "IM") return "IM";
      if (key === "PK" || sub === "PK") return "PK";
      if (sub === "AFT & USW")          return "AFT";
      if (sub === "HSL & Bou")          return "HSL+BOU";
      if (sub === "Zar")                return "ZAH";
      if (sub === "TF") {
        const t = tfTypeMap[wc] || "";
        if (t.indexOf("AFT") >= 0 || t.indexOf("USW") >= 0) return "AFT";
        if (t.indexOf("HSL") >= 0 || t.indexOf("Bou") >= 0) return "HSL+BOU";
        if (t.indexOf("Zar") >= 0) return "ZAH";
        return "_TF_OTHER";
      }
      return null;
    }

    // 4. 遍历 Master Data，按 (YearMonth, Process) 分组统计
    const masterRows = srcSS.getSheetByName("Master Data").getDataRange().getValues();
    const groups = {};

    for (let i = 1; i < masterRows.length; i++) {
      const r = masterRows[i];
      if (!r[0]) continue;
      const key = String(r[1]  || "").trim();  // B: KeyProcess
      const wc  = String(r[3]  || "").trim();  // D: Workcenter
      if (excluded[wc]) continue;
      const ym  = String(r[11] || "").trim();  // L: YearMonth
      if (!ym) continue;
      const prodStatus = String(r[13] || "").trim(); // N: 生产状态
      if (prodStatus !== "生产") continue;
      const sub  = String(r[12] || "").trim(); // M: SubProcess
      const perf = String(r[14] || "").trim(); // O: 绩效状态

      const proc = mapProcess(sub, key, wc);
      if (!proc) continue;

      const targets = [proc];
      if (proc === "AFT" || proc === "HSL+BOU" || proc === "ZAH" || proc === "_TF_OTHER") {
        targets.push("TF");
      }

      targets.forEach(function(p) {
        if (!groups[ym])    groups[ym]    = {};
        if (!groups[ym][p]) groups[ym][p] = { total: 0, valid: 0 };
        groups[ym][p].total++;
        if (perf === "好/Good") groups[ym][p].valid++;
      });
    }

    // 5. 读取 3.PM_KPI A:D，规划需补齐的骨架行与需写入/刷新的 C/D 行
    const kpiSheet  = destSS.getSheetByName(PM_KPI_SHEET);
    const abcdVals  = kpiSheet.getRange("A:D").getValues();
    const currentYm = _pmKpi_getCurrentYearMonth();
    const plan      = _pmKpi_planUpdates(abcdVals, groups, currentYm);

    if (plan.rowsToAppend.length === 0 && plan.updates.length === 0) {
      try { writeLog("writePMKPI", "跳过", "无待写入或更新行（历史月与当前月均已是最新）", trigger, ""); } catch (err) {}
      return;
    }

    // 6. 自动追加缺失月份的 A/B 骨架行（若超出网格行数则先扩表）
    if (plan.rowsToAppend.length > 0) {
      const neededLastRow = plan.startAppendRow + plan.rowsToAppend.length - 1;
      const maxRows = kpiSheet.getMaxRows();
      if (neededLastRow > maxRows) {
        kpiSheet.insertRowsAfter(maxRows, neededLastRow - maxRows);
      }
      kpiSheet.getRange(plan.startAppendRow, 1, plan.rowsToAppend.length, 2).setValues(plan.rowsToAppend);
    }

    // 7. 写入或刷新 C/D
    let writeCount = 0;
    let refreshCount = 0;
    plan.updates.forEach(function(u) {
      kpiSheet.getRange(u.row, 3, 1, 2).setValues([[u.total, u.valid]]);
      if (u.isRefresh) refreshCount++;
      else writeCount++;
    });

    const parts = [];
    if (plan.rowsToAppend.length > 0) parts.push("新增 " + plan.rowsToAppend.length + " 行骨架");
    if (writeCount > 0) parts.push("写入 " + writeCount + " 行");
    if (refreshCount > 0) parts.push("刷新当前月 " + refreshCount + " 行");
    try { writeLog("writePMKPI", "成功", parts.join("，") + "到 " + PM_KPI_SHEET, trigger, ""); } catch (err) {}
  } catch (err) {
    try { writeLog("writePMKPI", "失败", err.message, trigger, err.stack || ""); } catch (e) {}
    console.error(err.stack || err.message);
  }
}
