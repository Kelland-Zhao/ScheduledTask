// PME（Post-PM Effectiveness）计算任务
// 计算层与 Spreadsheet I/O 分离；内部函数统一使用 _pme_ 前缀。

var _pme_CONFIG = {
  mainSpreadsheetId: "1C7z16Ww22dfGxeqKRrBw27J-zmXXStAt2xoEYwL-V24",
  pmSheetName: "PM Data",
  masterDataSheetName: "Master Data",
  kpiSummarySheetName: "KPI Summary",
  exclusionSheetName: "KPI排除条件",
  tfTypeSheetName: "TF Machine Type",
  sourceSheetName: "SourceData",
  sourceChunkRows: 10000,
  // 滚动重算与防呆配置（可按需调整）
  rollingRecalcLockDay: 5,            // 每月 <= 5 日继续滚动重算上月 YearMonth；>= 6 日锁定上月，仅滚动重算当月/跨月活跃 YearMonth
  zeroOutputDeferDays: 3,             // AFTER PM 存在「Prod_Hours > 0 且 NetRuntime = 0」异常班次时，距今不足 3 天暂缓锁定
  aemCompletenessMinRatio: 0.4,       // 当前月已完成日期行数低于基准(75分位) 40% 时熔断中止写入，防 AEM 同步残缺；设为 0 关闭
  aemCompletenessMinDays: 3,          // 当前月至少有 3 个已完成日后才启用逐日完整性检查
  aemCompletenessMinBaselineRows: 100,// 基准日行数 >= 100 时启用完整性检查
  aemSourceLookbackDays: 150,         // 增量/定向重算按最早 PM_Date 向前预留的历史 AEM 回看天数，跳过更早季度工作簿
  highlightFlippedStatus: true,       // 重算导致 绩效状态（好/Good <-> 差/Bad）翻转时，对 O 列单元格标色提示
  flipHighlightColor: "#FFF2CC",      // 绩效状态翻转高亮底色（浅黄）
  dryRun: false,                      // 试跑开关：true 时只计算并写执行日志，不修改 Master Data / KPI Summary
  aemSources: [
    { label: "2025Q1", id: "1QFvpIVWS3yv11Ujoh56cYsrBffM-zaH6Bc3h8sPCdJA", start: "2025-01-01", end: "2025-03-31" },
    { label: "2025Q2", id: "1E-Rp9v_083LXJ5DbCW1jh9Wzuh4p5gPgQP2uOn4BRvg", start: "2025-04-01", end: "2025-06-30" },
    { label: "2025Q3", id: "1TSthgE2c4RiZYsw6MiMkPy535dXWNsJgj6zicg4-OZ0", start: "2025-07-01", end: "2025-09-30" },
    { label: "2025Q4", id: "1yCtPUp84XcaWxVfwIusgGg_LIB9RgtjZ_kmpQ1AhSXs", start: "2025-10-01", end: "2025-12-31" },
    { label: "2026Q1", id: "1_vWImIpjTvUfDVY-s9Ij5Ajg5h-ayQ8XUbGcN5sEO68", start: "2026-01-01", end: "2026-03-31" },
    { label: "2026Q2", id: "1yTkY1yz4zwiXCzSI8DiHSxWYu4CmBkzsQcKH1_2_Fv8", start: "2026-04-01", end: "2026-06-30" },
    { label: "2026Q3", id: "10o2yG9Fzvlo54e0l71KeAM-QobNvUVC3xPcBZHIinC4", start: "2026-07-01", end: "2026-09-30" },
    { label: "2026Q4", id: "1oqAUPihd5NzksKMigORCeYkns_7-QNIqBhCp7nuHPB4", start: "2026-10-01", end: "2026-12-31", dynamicEnd: "previousMonthEnd" },
    { label: "当前月", id: "1pKLCZfh8sKv6EcWuEsxH6jAIsjbWHU5_aAusEODnJ_o", start: "", end: "", dynamicStart: "currentMonthStart" },
  ],
};

var _pme_MASTER_HEADERS = [
  "序列号/ Serial No.",
  "工序/ KeyProcess",
  "保养日期/ PM_Date",
  "机台号/ Workcenter",
  "Production_AvailableTime_BEFORE PM",
  "Production_AvailableTime_AFTER PM",
  "AU_BEFORE PM",
  "AU_AFTER PM",
  "UPDT_BEFORE PM",
  "UPDT_AFTER PM",
  "UPDT Gap",
  "保养月份/ YearMonth",
  "子工序/ SubProcess",
  "生产状态/ Production Status",
  "绩效状态/ Performance Status",
];

var _pme_ARCHIVE_EXEMPT_HEADER = "豁免与否/ Exempt?";
var _pme_ARCHIVE_EXEMPT_REASON_HEADER = "豁免原因/ Exemption Reason";

var _pme_KPI_PROCESS_CONFIG = {
  "IM": { row2025: 2, row2026: 10 },
  "TF": { row2025: 3, row2026: 11 },
  "AFT & USW": { row2025: 4, row2026: 12 },
  "HSL & Bou": { row2025: 5, row2026: 13 },
  "Zar": { row2025: 6, row2026: 14 },
  "PK": { row2025: 7, row2026: 15 },
};

/**
 * 规范化机台号：去掉不影响设备身份的尾部括号后缀。
 * @param {*} value
 * @returns {string}
 */
function _pme_normalizeWorkcenter(value) {
  return String(value == null ? "" : value)
    .trim()
    .replace(/【[^】]*】\s*$/, "")
    .trim();
}

function _pme_hasSkippedWorkcenter(value) {
  var workcenter = String(value == null ? "" : value);
  return workcenter.indexOf("【SW】") !== -1 || workcenter.indexOf("【FPR】") !== -1;
}

/**
 * 按表头名称建立列索引；重复表头取第一列。
 * @param {Array<*>} headers
 * @returns {Object<string, number>}
 */
function _pme_headerIndex(headers) {
  var index = {};
  (headers || []).forEach(function (header, columnIndex) {
    var name = String(header == null ? "" : header).trim();
    if (name && index[name] === undefined) index[name] = columnIndex;
  });
  return index;
}

function _pme_requireHeaders(headers, required, sourceName) {
  var available = _pme_headerIndex(headers);
  var missing = (required || []).filter(function (name) { return available[name] === undefined; });
  if (missing.length > 0) {
    throw new Error(String(sourceName || "数据源") + " 缺少必需字段: " + missing.join(", "));
  }
  return available;
}

function _pme_validateSourceCoverage(sources) {
  var ranges = (sources || []).filter(function (source) {
    return source && source.start && source.end;
  }).slice().sort(function (a, b) {
    return String(a.start).localeCompare(String(b.start));
  });

  for (var index = 1; index < ranges.length; index++) {
    var previous = ranges[index - 1];
    var current = ranges[index];
    if (String(current.start) <= String(previous.end)) {
      throw new Error("AEM 来源日期范围重叠: " + previous.label + " / " + current.label);
    }
  }
  return true;
}

function _pme_formatUtcDateKey(date) {
  return [date.getUTCFullYear(), date.getUTCMonth() + 1, date.getUTCDate()]
    .map(function (part, index) {
      return index === 0 ? String(part) : String(part).padStart(2, "0");
    })
    .join("-");
}

/**
 * 返回指定日期所在月份的上一个月最后一天，格式 yyyy-MM-dd。
 * @param {*} value
 * @returns {string}
 */
function _pme_previousMonthEnd(value) {
  var dateKey = _pme_dateKey(value);
  var match = dateKey.match(/^(\d{4})-(\d{2})-\d{2}$/);
  if (!match) return "";
  return _pme_formatUtcDateKey(new Date(Date.UTC(Number(match[1]), Number(match[2]) - 1, 0)));
}

/**
 * 返回指定日期对应的开放滚动重算 YearMonth 集合：
 * - 始终包含当月日历月（calendarYM）与按 20 日切点归属的当期 PME 月（pmeYM），确保当月 21 日至月末仍持续同步当月 AEM 修订；
 * - 若日期 <= rollingRecalcLockDay（默认 5 日），额外包含上个日历月（previousCalendarYM），用于月结归档后的终稿同步；
 * - 超过锁定日后，上月 YearMonth 自动锁定不再滚动重算。
 * @param {*} asOfDate
 * @returns {{all: Set<string>, currentMonths: Set<string>, previousCalendarMonth: string, previousMonthEnd: string, includesPreviousMonth: boolean}}
 */
function _pme_getOpenRollingMonths(asOfDate) {
  var asOfKey = _pme_dateKey(asOfDate || _pme_getTodayDateKey());
  var match = asOfKey.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  var currentMonths = new Set();
  var all = new Set();
  var previousCalendarMonth = "";
  var previousMonthEnd = "";
  var includesPreviousMonth = false;
  if (!match) {
    return {
      all: all,
      currentMonths: currentMonths,
      previousCalendarMonth: previousCalendarMonth,
      previousMonthEnd: previousMonthEnd,
      includesPreviousMonth: includesPreviousMonth,
    };
  }

  var calendarYm = match[1] + match[2];
  var pmeYm = _pme_getYearMonth(asOfKey);
  var dayOfMonth = Number(match[3]);
  var lockDay = Math.max(0, Number(_pme_CONFIG.rollingRecalcLockDay || 0));

  currentMonths.add(calendarYm);
  all.add(calendarYm);
  if (pmeYm) {
    currentMonths.add(pmeYm);
    all.add(pmeYm);
  }

  previousMonthEnd = _pme_previousMonthEnd(asOfKey);
  if (previousMonthEnd) {
    previousCalendarMonth = previousMonthEnd.slice(0, 4) + previousMonthEnd.slice(5, 7);
  }
  if (lockDay > 0 && dayOfMonth <= lockDay && previousCalendarMonth) {
    all.add(previousCalendarMonth);
    includesPreviousMonth = true;
  }

  return {
    all: all,
    currentMonths: currentMonths,
    previousCalendarMonth: previousCalendarMonth,
    previousMonthEnd: previousMonthEnd,
    includesPreviousMonth: includesPreviousMonth,
  };
}

/**
 * 检查已读取的 AEM 数据是否已包含上个日历月月末数据（用于防月结剪切尚未完成时误覆盖已达生产记录）。
 * 优先使用按全源未筛机台统计的 maxDateByMonth；若未提供则回退扫描 aemRows。
 * @param {Array<Array<*>>} aemRows 含表头
 * @param {Object<string, number>} headerIndex
 * @param {string} previousMonthEnd yyyy-MM-dd
 * @param {Object<string, string>=} maxDateByMonth
 * @returns {boolean}
 */
function _pme_hasPreviousMonthArchiveData(aemRows, headerIndex, previousMonthEnd, maxDateByMonth) {
  if (!previousMonthEnd) return false;
  var endOrdinal = _pme_calendarDayOrdinal(previousMonthEnd);
  if (endOrdinal === null) return false;
  var prevYm = previousMonthEnd.slice(0, 4) + previousMonthEnd.slice(5, 7);

  if (maxDateByMonth && typeof maxDateByMonth === "object" && Object.keys(maxDateByMonth).length > 0) {
    var maxDate = maxDateByMonth[prevYm];
    var maxOrd = _pme_calendarDayOrdinal(maxDate);
    return maxOrd !== null && maxOrd >= endOrdinal - 6 && maxOrd <= endOrdinal;
  }

  if (!Array.isArray(aemRows) || aemRows.length <= 1) return false;
  var dateColumn = headerIndex && headerIndex.ProdDate;
  if (dateColumn === undefined) return false;

  for (var index = 1; index < aemRows.length; index++) {
    var dateKey = _pme_dateKey(aemRows[index] && aemRows[index][dateColumn]);
    var ordinal = _pme_calendarDayOrdinal(dateKey);
    if (ordinal !== null && ordinal >= endOrdinal - 6 && ordinal <= endOrdinal) {
      return true;
    }
  }
  return false;
}

function _pme_normalizeTargetYears(targetYear) {
  if (targetYear == null || targetYear === "") return null;
  var list = Array.isArray(targetYear) ? targetYear : [targetYear];
  var set = new Set();
  list.forEach(function (y) {
    var text = String(y == null ? "" : y).trim();
    if (/^\d{4}$/.test(text)) set.add(text);
  });
  return set.size > 0 ? set : null;
}

/**
 * 将 yyyy-MM-dd 日期按自然日偏移指定天数。
 * @param {string} dateKey
 * @param {number} deltaDays
 * @returns {string}
 */
function _pme_shiftDateKey(dateKey, deltaDays) {
  var key = _pme_dateKey(dateKey);
  var match = key.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!match) return "";
  var date = new Date(Date.UTC(Number(match[1]), Number(match[2]) - 1, Number(match[3]) + Number(deltaDays || 0)));
  return _pme_formatUtcDateKey(date);
}

/**
 * 检查当前月 AEM SourceData 的逐日完整性（月初至昨日的已完成日期）。
 * 若基准日行数（75 分位）达到阈值，且任一已完成日期的行数低于基准的 aemCompletenessMinRatio（默认 40%），
 * 返回 ok = false，供主流程熔断中止写入，防止 AEM 同步残缺造成误覆盖或假翻转。
 * @param {Object<string, number>} rowCountByDate
 * @param {*} asOfDate
 * @returns {{ok: boolean, checkedDays: number, baseline: number, threshold: number, incompleteDays: Array<{date: string, count: number}>}}
 */
function _pme_checkCurrentMonthCompleteness(rowCountByDate, asOfDate) {
  var minRatio = Number(_pme_CONFIG.aemCompletenessMinRatio || 0);
  var minDays = Math.max(1, Number(_pme_CONFIG.aemCompletenessMinDays || 3));
  var minBaseline = Math.max(1, Number(_pme_CONFIG.aemCompletenessMinBaselineRows || 100));
  if (minRatio <= 0 || !rowCountByDate || typeof rowCountByDate !== "object") {
    return { ok: true, checkedDays: 0, baseline: 0, threshold: 0, incompleteDays: [] };
  }

  var asOfKey = _pme_dateKey(asOfDate || _pme_getTodayDateKey());
  var match = asOfKey.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!match) return { ok: true, checkedDays: 0, baseline: 0, threshold: 0, incompleteDays: [] };

  var year = Number(match[1]);
  var month = Number(match[2]);
  var completedDayCount = Number(match[3]) - 1;
  if (completedDayCount < minDays) {
    return { ok: true, checkedDays: completedDayCount, baseline: 0, threshold: 0, incompleteDays: [] };
  }

  var ymPrefix = String(year) + "-" + String(month).padStart(2, "0") + "-";
  var dailyEntries = [];
  for (var day = 1; day <= completedDayCount; day++) {
    var dateKey = ymPrefix + String(day).padStart(2, "0");
    dailyEntries.push({ date: dateKey, count: Number(rowCountByDate[dateKey] || 0) });
  }

  var sortedCounts = dailyEntries.map(function (entry) { return entry.count; })
    .sort(function (a, b) { return a - b; });
  var baseline = sortedCounts[Math.floor((sortedCounts.length - 1) * 0.75)] || 0;
  if (baseline < minBaseline) {
    return { ok: true, checkedDays: completedDayCount, baseline: baseline, threshold: 0, incompleteDays: [] };
  }

  var threshold = Math.round(baseline * minRatio);
  var incompleteDays = dailyEntries.filter(function (entry) {
    return entry.count < threshold;
  });
  return {
    ok: incompleteDays.length === 0,
    checkedDays: completedDayCount,
    baseline: baseline,
    threshold: threshold,
    incompleteDays: incompleteDays,
  };
}

/**
 * 解析 AEM 来源的实际读取区间：
 * - 季度归档只读取到上个月最后一天（当前月完结后才会剪切进归档）
 * - 当前月快照从本月 1 日开始读取
 * 起止倒置的来源（例如季度首月尚无归档数据）会被跳过。
 * @param {*} asOfDate
 * @returns {Array<Object>}
 */
function _pme_resolveAemSources(asOfDate) {
  var asOfKey = _pme_dateKey(asOfDate || _pme_getTodayDateKey());
  var match = asOfKey.match(/^(\d{4})-(\d{2})-\d{2}$/);
  if (!match) return (_pme_CONFIG.aemSources || []).slice();

  var currentMonthStart = asOfKey.slice(0, 7) + "-01";
  var previousMonthEnd = _pme_previousMonthEnd(asOfKey);
  return (_pme_CONFIG.aemSources || []).map(function (source) {
    if (!source) return source;
    var resolved = {};
    Object.keys(source).forEach(function (key) {
      resolved[key] = source[key];
    });
    if (source.dynamicStart === "currentMonthStart") resolved.start = currentMonthStart;
    if (source.dynamicEnd === "previousMonthEnd") {
      resolved.end = source.end && source.end < previousMonthEnd ? source.end : previousMonthEnd;
    }
    return resolved;
  }).filter(function (source) {
    if (!source) return false;
    return !(source.start && source.end && source.start > source.end);
  });
}

/**
 * PM 计划工序映射。
 * @param {*} value
 * @returns {string}
 */
function _pme_mapProcess(value) {
  var process = String(value == null ? "" : value).trim().toUpperCase();
  return process === "INJ" ? "IM" : process;
}

/**
 * 日期值统一为 yyyy-MM-dd。计算层不依赖环境时区解析短日期字符串。
 * @param {*} value
 * @returns {string}
 */
function _pme_dateKey(value) {
  if (value instanceof Date) {
    if (isNaN(value.getTime())) return "";
    return [value.getFullYear(), value.getMonth() + 1, value.getDate()]
      .map(function (part, index) {
        return index === 0 ? String(part) : String(part).padStart(2, "0");
      })
      .join("-");
  }

  var text = String(value == null ? "" : value).trim();
  var iso = text.match(/^(\d{4})[-\/]([01]\d)[-\/]([0-3]\d)/);
  if (iso) return iso[1] + "-" + iso[2] + "-" + iso[3];

  var slash = text.match(/^([01]?\d)[-\/]([0-3]?\d)[-\/](\d{4})$/);
  if (slash) {
    return slash[3] + "-" + slash[1].padStart(2, "0") + "-" + slash[2].padStart(2, "0");
  }

  return text;
}

/**
 * 根据日期计算 ISO 8601 年周，格式 YYYY-Wnn。
 * 日期无效或为空时返回空字符串。
 * @param {*} value
 * @returns {string}
 */
function _pme_getIsoWeek(value) {
  var dateKey = _pme_dateKey(value);
  var match = dateKey.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!match) return "";

  var year = Number(match[1]);
  var month = Number(match[2]);
  var day = Number(match[3]);
  var date = new Date(Date.UTC(year, month - 1, day));
  if (date.getUTCFullYear() !== year || date.getUTCMonth() !== month - 1 || date.getUTCDate() !== day) {
    return "";
  }

  var isoDay = date.getUTCDay() || 7;
  date.setUTCDate(date.getUTCDate() + 4 - isoDay);
  var isoYear = date.getUTCFullYear();
  var yearStart = new Date(Date.UTC(isoYear, 0, 1));
  var week = Math.ceil((((date.getTime() - yearStart.getTime()) / 86400000) + 1) / 7);
  return String(isoYear) + "-W" + String(week).padStart(2, "0");
}

function _pme_getCell(row, headerIndex, name) {
  var columnIndex = headerIndex[name];
  return columnIndex === undefined ? "" : row[columnIndex];
}

/**
 * 筛选正式 PM 计划并转换成统一结构。
 * @param {Array<Array<*>>} rows 含表头行
 * @param {Object<string, number>} headerIndex
 * @returns {Array<Object>}
 */
function _pme_selectPmPlans(rows, headerIndex, targetYear, asOfDate) {
  if (!Array.isArray(rows) || rows.length <= 1) return [];

  var targetYearSet = _pme_normalizeTargetYears(targetYear);
  var asOfDateKey = _pme_dateKey(asOfDate || _pme_getTodayDateKey());
  var plans = [];
  for (var rowIndex = 1; rowIndex < rows.length; rowIndex++) {
    var row = rows[rowIndex] || [];
    var category = String(_pme_getCell(row, headerIndex, "类别") || "").trim();
    var status = String(_pme_getCell(row, headerIndex, "状态") || "").trim();
    if (category.indexOf("PM") === -1 || status === "取消") continue;

    var pmDate = _pme_dateKey(_pme_getCell(row, headerIndex, "开始日期"));
    var rawWorkcenter = String(_pme_getCell(row, headerIndex, "AEM#") || "").trim();
    if (_pme_hasSkippedWorkcenter(rawWorkcenter)) continue;
    if (!/^\d{4}-\d{2}-\d{2}$/.test(pmDate)) continue;
    if (targetYearSet && !targetYearSet.has(pmDate.slice(0, 4))) continue;
    if (asOfDateKey && /^\d{4}-\d{2}-\d{2}$/.test(asOfDateKey) && pmDate > asOfDateKey) continue;

    var workcenter = _pme_normalizeWorkcenter(rawWorkcenter);
    if (!pmDate || !workcenter) continue;

    var durationValue = Number(_pme_getCell(row, headerIndex, "保养时间"));
    var durationHours = Number.isFinite(durationValue) ? durationValue : 0;
    var startTime = String(_pme_getCell(row, headerIndex, "开始时间") || "").trim() || "08:00";
    var keyProcess = _pme_mapProcess(_pme_getCell(row, headerIndex, "工序"));

    plans.push({
      rowIndex: rowIndex + 1,
      serialNo: pmDate + workcenter,
      keyProcess: keyProcess,
      workcenter: workcenter,
      pmDate: pmDate,
      startTime: startTime,
      durationHours: durationHours,
      category: category,
      status: status,
      rawRow: row.slice(),
    });
  }
  return plans;
}

/**
 * 收集 PM Data 中已标记「状态 = 取消」的 PM 计划身份键，供增量模式同步清理残留行。
 * 若同日同机台同时存在有效未取消计划，则不视为取消。
 * @param {Array<Array<*>>} rows 含表头行
 * @param {Object<string, number>} headerIndex
 * @param {number=} targetYear
 * @param {Array<Object>=} activePlans
 * @returns {{keys: Set<string>, serials: Set<string>}}
 */
function _pme_selectCancelledPmPlans(rows, headerIndex, targetYear, activePlans) {
  var keys = new Set();
  var serials = new Set();
  if (!Array.isArray(rows) || rows.length <= 1) return { keys: keys, serials: serials };

  var activeKeys = new Set();
  (activePlans || []).forEach(function (plan) {
    var key = _pme_masterDataIdentityKey(plan && plan.pmDate, plan && plan.workcenter);
    if (key) activeKeys.add(key);
  });

  var targetYearSet = _pme_normalizeTargetYears(targetYear);
  for (var rowIndex = 1; rowIndex < rows.length; rowIndex++) {
    var row = rows[rowIndex] || [];
    var category = String(_pme_getCell(row, headerIndex, "类别") || "").trim();
    var status = String(_pme_getCell(row, headerIndex, "状态") || "").trim();
    if (category.indexOf("PM") === -1 || status !== "取消") continue;

    var pmDate = _pme_dateKey(_pme_getCell(row, headerIndex, "开始日期"));
    var rawWorkcenter = String(_pme_getCell(row, headerIndex, "AEM#") || "").trim();
    if (_pme_hasSkippedWorkcenter(rawWorkcenter)) continue;
    if (!/^\d{4}-\d{2}-\d{2}$/.test(pmDate)) continue;
    if (targetYearSet && !targetYearSet.has(pmDate.slice(0, 4))) continue;

    var workcenter = _pme_normalizeWorkcenter(rawWorkcenter);
    var identityKey = _pme_masterDataIdentityKey(pmDate, workcenter);
    if (!identityKey || activeKeys.has(identityKey)) continue;
    keys.add(identityKey);
    serials.add(pmDate + workcenter);
  }
  return { keys: keys, serials: serials };
}

function _pme_calendarDayOrdinal(dateKey) {
  var parts = String(dateKey || "").split("-").map(Number);
  if (parts.length !== 3 || parts.some(function (part) { return !Number.isFinite(part); })) return null;
  return Math.floor(Date.UTC(parts[0], parts[1] - 1, parts[2]) / 86400000);
}

function _pme_calendarDayDistance(leftDate, rightDate) {
  var left = _pme_calendarDayOrdinal(leftDate);
  var right = _pme_calendarDayOrdinal(rightDate);
  if (left === null || right === null) return null;
  return Math.abs(left - right);
}

/**
 * 将注塑 IM 中同一机台、日期连续的 PM 计划归并为一个内部 PM Event。
 * 不要求开始班次一致；日期出现间隔后开始新的 Event。
 * 该 Event 只供 KPI Summary 使用，不改变 Master Data 的明细粒度。
 * @param {Array<Object>} pmPlans
 * @returns {{plans: Array<Object>, events: Array<Object>}}
 */
function _pme_groupPmEvents(pmPlans) {
  var plans = Array.isArray(pmPlans) ? pmPlans : [];
  var ordered = plans.slice().sort(function (left, right) {
    var workcenterCompare = String(left.workcenter || "").localeCompare(String(right.workcenter || ""));
    if (workcenterCompare !== 0) return workcenterCompare;
    var dateCompare = String(left.pmDate || "").localeCompare(String(right.pmDate || ""));
    if (dateCompare !== 0) return dateCompare;
    return Number(left.rowIndex || 0) - Number(right.rowIndex || 0);
  });
  var events = [];
  var current = null;

  ordered.forEach(function (plan) {
    var process = String(plan && plan.keyProcess || "").trim().toUpperCase();
    if (process !== "IM" || !plan.workcenter || !/^\d{4}-\d{2}-\d{2}$/.test(String(plan.pmDate || ""))) {
      if (plan) plan.eventId = "";
      return;
    }
    var sameMachine = current && current.workcenter === plan.workcenter;
    var dateDistance = sameMachine ? _pme_calendarDayDistance(current.lastPmDate, plan.pmDate) : null;
    var isConsecutive = sameMachine && dateDistance !== null && dateDistance <= 1;
    if (!isConsecutive) {
      current = {
        eventId: String(plan.workcenter || "") + "|" + String(plan.pmDate || ""),
        workcenter: plan.workcenter || "",
        firstPmDate: plan.pmDate || "",
        lastPmDate: plan.pmDate || "",
        plans: [],
      };
      events.push(current);
    }
    plan.eventId = current.eventId;
    current.plans.push(plan);
    current.lastPmDate = plan.pmDate || current.lastPmDate;
  });

  return { plans: plans, events: events };
}

function _pme_getTodayDateKey() {
  var now = new Date();
  return String(now.getFullYear()) + "-" +
    String(now.getMonth() + 1).padStart(2, "0") + "-" +
    String(now.getDate()).padStart(2, "0");
}

/**
 * 按日期和班次排序。班次 1/2/3 的自然顺序由日期共同决定。
 * @param {{prodDate: string, shift: number}} a
 * @param {{prodDate: string, shift: number}} b
 * @returns {number}
 */
function _pme_compareShift(a, b) {
  var dateCompare = String(a.prodDate || "").localeCompare(String(b.prodDate || ""));
  if (dateCompare !== 0) return dateCompare;
  return Number(a.shift || 0) - Number(b.shift || 0);
}

function _pme_number(value) {
  var number = Number(value);
  return Number.isFinite(number) ? number : 0;
}

function _pme_shiftKey(prodDate, shift) {
  return _pme_dateKey(prodDate) + "-" + Number(shift);
}

function _pme_shiftKeyParts(shiftKey) {
  var match = String(shiftKey || "").match(/^(\d{4}-\d{2}-\d{2})-(\d+)$/);
  if (!match) return null;
  return { prodDate: match[1], shift: Number(match[2]) };
}

function _pme_shiftOrdinal(shiftKey) {
  var parts = _pme_shiftKeyParts(shiftKey);
  if (!parts || ![1, 2, 3].includes(parts.shift)) return null;
  var dateParts = parts.prodDate.split("-").map(Number);
  var day = Math.floor(Date.UTC(dateParts[0], dateParts[1] - 1, dateParts[2]) / 86400000);
  return day * 3 + parts.shift - 1;
}

function _pme_shiftKeyFromOrdinal(ordinal) {
  var day = Math.floor(ordinal / 3);
  var slot = ordinal - day * 3;
  var date = new Date(Date.UTC(1970, 0, 1) + day * 86400000);
  var dateKey = [date.getUTCFullYear(), date.getUTCMonth() + 1, date.getUTCDate()]
    .map(function (part, index) {
      return index === 0 ? String(part) : String(part).padStart(2, "0");
    })
    .join("-");
  return dateKey + "-" + (slot + 1);
}

function _pme_shiftNumberFromTime(value) {
  var match = String(value || "08:00").trim().match(/^(\d{1,2})(?::(\d{2}))?/);
  var hour = match ? Number(match[1]) : 8;
  if (hour < 8) return 1;
  if (hour < 16) return 2;
  return 3;
}

function _pme_compareShiftKey(a, b) {
  var aParts = _pme_shiftKeyParts(a);
  var bParts = _pme_shiftKeyParts(b);
  return _pme_compareShift(aParts || {}, bParts || {});
}

/**
 * 按 Workcenter + ProdDate + Shift 聚合 AEM 分段。
 * @param {Array<Array<*>>} rows 含表头行
 * @param {Object<string, number>} headerIndex
 * @returns {Array<Object>}
 */
function _pme_aggregateAemShifts(rows, headerIndex) {
  if (!Array.isArray(rows) || rows.length <= 1) return [];
  var grouped = {};

  for (var rowIndex = 1; rowIndex < rows.length; rowIndex++) {
    var row = rows[rowIndex] || [];
    var prodDate = _pme_dateKey(_pme_getCell(row, headerIndex, "ProdDate"));
    var workcenter = _pme_normalizeWorkcenter(_pme_getCell(row, headerIndex, "Workcenter"));
    var shift = Number(_pme_getCell(row, headerIndex, "Shift"));
    if (!prodDate || !workcenter || ![1, 2, 3].includes(shift)) continue;

    var key = workcenter + "|" + _pme_shiftKey(prodDate, shift);
    if (!grouped[key]) {
      grouped[key] = {
        shiftKey: _pme_shiftKey(prodDate, shift),
        prodDate: prodDate,
        workcenter: workcenter,
        shift: shift,
        prodHours: 0,
        netRuntime: 0,
        plantAvailableTime: 0,
        co: 0,
        hasCO: false,
        rawRows: [],
      };
    }

    var result = grouped[key];
    result.prodHours += _pme_number(_pme_getCell(row, headerIndex, "Prod_Hours"));
    result.netRuntime += _pme_number(_pme_getCell(row, headerIndex, "NetRuntime"));
    result.plantAvailableTime += _pme_number(_pme_getCell(row, headerIndex, "PlantAvailableTime"));
    result.co += _pme_number(_pme_getCell(row, headerIndex, "CO"));
    if (_pme_number(_pme_getCell(row, headerIndex, "CO")) > 0) result.hasCO = true;
    result.rawRows.push(row.slice());
  }

  return Object.keys(grouped).map(function (key) { return grouped[key]; })
    .sort(_pme_compareShift);
}

/**
 * 根据计划开始班次和连续保养时长计算窗口。
 * @param {{pmDate: string, startTime: string, durationHours: number}} plan
 * @returns {{startShiftKey: string, endShiftKey: string, afterStartShiftKey: string}}
 */
function _pme_getMaintenanceWindow(plan) {
  var startShift = _pme_shiftNumberFromTime(plan.startTime || "08:00");
  var startShiftKey = _pme_shiftKey(plan.pmDate, startShift);
  var startOrdinal = _pme_shiftOrdinal(startShiftKey);
  var shiftCount = Math.max(1, Math.ceil(_pme_number(plan.durationHours) / 8));
  var endShiftKey = _pme_shiftKeyFromOrdinal(startOrdinal + shiftCount - 1);
  var afterStartShiftKey = _pme_shiftKeyFromOrdinal(startOrdinal + shiftCount);
  return {
    startShiftKey: startShiftKey,
    endShiftKey: endShiftKey,
    afterStartShiftKey: afterStartShiftKey,
  };
}

/**
 * 选择 BEFORE PM 的有效班次。
 * IM 按整班应用保养前结存轮空；TF/PK 不应用该规则。
 * @param {string} process
 * @param {Array<Object>} shifts
 * @param {string} pmStartShiftKey
 * @returns {Array<Object>}
 */
function _pme_selectBeforeShifts(process, shifts, pmStartShiftKey) {
  var before = (shifts || [])
    .filter(function (shift) { return _pme_compareShiftKey(shift.shiftKey, pmStartShiftKey) < 0; })
    .sort(_pme_compareShift);

  var positive = before.filter(function (shift) { return shift.prodHours > 0; });
  var skipped = {};
  if (String(process || "").toUpperCase() === "IM") {
    if (positive.length > 0) skipped[positive[positive.length - 1].shiftKey] = true;

    for (var index = 1; index < before.length; index++) {
      var previous = before[index - 1];
      var current = before[index];
      if (previous.prodHours > 0 && current.prodHours === 0) {
        skipped[previous.shiftKey] = true;
      }
    }
  }

  positive = positive.filter(function (shift) { return !skipped[shift.shiftKey]; });

  // 与 AFTER PM 对称：从 PM 前最近的有效班次向前累计，
  // 首次达到或超过 144 小时后停止，最终恢复为时间正序。
  var selected = [];
  var totalProdHours = 0;
  for (var positiveIndex = positive.length - 1; positiveIndex >= 0; positiveIndex--) {
    var shift = positive[positiveIndex];
    selected.unshift(shift);
    totalProdHours += _pme_number(shift.prodHours);
    if (totalProdHours >= 144) break;
  }
  return selected;
}

/**
 * 从 AFTER PM 起点累计至首次达到或超过 144 小时。
 * @param {string} process 保留参数，便于后续工序策略扩展；当前 TF/PK 不做 CO 筛选
 * @param {Array<Object>} shifts
 * @param {string} afterStartShiftKey
 * @returns {{rows: Array<Object>, status: string, totalProdHours: number}}
 */
function _pme_selectAfterWindow(process, shifts, afterStartShiftKey) {
  var selected = [];
  var totalProdHours = 0;
  var ordered = (shifts || [])
    .filter(function (shift) { return _pme_compareShiftKey(shift.shiftKey, afterStartShiftKey) >= 0; })
    .sort(_pme_compareShift);

  for (var index = 0; index < ordered.length; index++) {
    var shift = ordered[index];
    selected.push(shift);
    totalProdHours += _pme_number(shift.prodHours);
    if (totalProdHours >= 144) {
      return { rows: selected, status: "生产", totalProdHours: totalProdHours };
    }
  }

  return { rows: selected, status: "未达144", totalProdHours: totalProdHours };
}

/**
 * 检测 AFTER PM 窗口内是否存在「有工时、零产出（Prod_Hours > 0 且 NetRuntime = 0）」的疑似未录完班次。
 * 若最晚一条异常班次距 asOfDate 不足 zeroOutputDeferDays（默认 3 天），返回 shouldDefer = true 暂缓锁定；
 * 超过宽限期仍为零产出则自动放行，避免永久卡在未达144。
 * @param {Array<Object>} afterShifts
 * @param {*} asOfDate
 * @returns {{shouldDefer: boolean, suspiciousShifts: Array<string>}}
 */
function _pme_checkZeroOutputDeferral(afterShifts, asOfDate) {
  var deferDays = Math.max(0, Number(_pme_CONFIG.zeroOutputDeferDays || 0));
  if (deferDays <= 0 || !Array.isArray(afterShifts) || afterShifts.length === 0) {
    return { shouldDefer: false, suspiciousShifts: [] };
  }

  var suspicious = afterShifts.filter(function (shift) {
    return _pme_number(shift && shift.prodHours) > 0 && _pme_number(shift && shift.netRuntime) <= 0;
  });
  if (suspicious.length === 0) {
    return { shouldDefer: false, suspiciousShifts: [] };
  }

  var asOfOrdinal = _pme_calendarDayOrdinal(_pme_dateKey(asOfDate || _pme_getTodayDateKey()));
  if (asOfOrdinal === null) {
    return { shouldDefer: false, suspiciousShifts: [] };
  }

  var latestSuspiciousOrdinal = null;
  suspicious.forEach(function (shift) {
    var ord = _pme_calendarDayOrdinal(_pme_dateKey(shift.prodDate));
    if (ord !== null && (latestSuspiciousOrdinal === null || ord > latestSuspiciousOrdinal)) {
      latestSuspiciousOrdinal = ord;
    }
  });

  var daysElapsed = latestSuspiciousOrdinal === null ? deferDays : (asOfOrdinal - latestSuspiciousOrdinal);
  return {
    shouldDefer: daysElapsed < deferDays,
    suspiciousShifts: suspicious.map(function (shift) { return shift.shiftKey; }),
  };
}

function _pme_sumShiftValues(shifts) {
  return (shifts || []).reduce(function (result, shift) {
    result.prodHours += _pme_number(shift.prodHours);
    result.netRuntime += _pme_number(shift.netRuntime);
    result.plantAvailableTime += _pme_number(shift.plantAvailableTime);
    return result;
  }, { prodHours: 0, netRuntime: 0, plantAvailableTime: 0 });
}

function _pme_ratio(numerator, denominator) {
  return denominator > 0 ? numerator / denominator : null;
}

function _pme_metricValue(value) {
  return value === null || value === undefined || !Number.isFinite(value) ? null : value;
}

/**
 * 计算 Before/After 的累计时间、AU、UPDT 和最终状态。
 * @param {Array<Object>} beforeShifts
 * @param {Array<Object>} afterShifts
 * @param {{asOfDate?: string, checkZeroOutput?: boolean}=} options
 * @returns {Object}
 */
function _pme_calculateMetrics(beforeShifts, afterShifts, options) {
  var before = _pme_sumShiftValues(beforeShifts);
  var after = _pme_sumShiftValues(afterShifts);
  var beforeAU = _pme_ratio(before.netRuntime, before.plantAvailableTime);
  var afterAU = _pme_ratio(after.netRuntime, after.plantAvailableTime);
  var beforeUPDT = _pme_ratio(before.prodHours - before.netRuntime, before.prodHours);
  var afterUPDT = _pme_ratio(after.prodHours - after.netRuntime, after.prodHours);
  var productionStatus = after.prodHours >= 144 ? "生产" : "未达144";
  var updtGap = beforeUPDT !== null && afterUPDT !== null ? afterUPDT - beforeUPDT : null;
  var performanceStatus = "";
  var deferredZeroOutputShifts = [];

  if (productionStatus === "生产" && options && options.checkZeroOutput) {
    var deferral = _pme_checkZeroOutputDeferral(afterShifts, options.asOfDate);
    if (deferral.shouldDefer) {
      productionStatus = "未达144";
      deferredZeroOutputShifts = deferral.suspiciousShifts;
    }
  }

  if (productionStatus === "生产" && beforeUPDT !== null && afterUPDT !== null) {
    performanceStatus = afterUPDT <= beforeUPDT ? "好/Good" : "差/Bad";
  }

  return {
    beforeProductionAvailableTime: before.prodHours,
    afterProductionAvailableTime: after.prodHours,
    beforeAU: _pme_metricValue(beforeAU),
    afterAU: _pme_metricValue(afterAU),
    beforeUPDT: _pme_metricValue(beforeUPDT),
    afterUPDT: _pme_metricValue(afterUPDT),
    updtGap: _pme_metricValue(updtGap),
    productionStatus: productionStatus,
    performanceStatus: performanceStatus,
    deferredZeroOutputShifts: deferredZeroOutputShifts,
  };
}

/**
 * 按 PM 开始日期的 20 日切点生成 PME YearMonth。
 * @param {*} pmDate
 * @returns {string}
 */
function _pme_getYearMonth(pmDate) {
  var dateKey = _pme_dateKey(pmDate);
  var parts = dateKey.split("-").map(Number);
  if (parts.length !== 3 || parts.some(function (part) { return !Number.isFinite(part); })) return "";

  var date = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2]));
  if (parts[2] > 20) date.setUTCDate(date.getUTCDate() + 11);
  return String(date.getUTCFullYear()) + String(date.getUTCMonth() + 1).padStart(2, "0");
}

/**
 * 判断记录是否不纳入最终 KPI。
 * @param {{keyProcess: string, workcenter: string, durationHours: number}} plan
 * @param {Array<{workcenter: string, duration: number, status?: string}>} exclusionRules
 * @returns {boolean}
 */
function _pme_isKpiExcluded(plan, exclusionRules) {
  var process = String(plan && plan.keyProcess || "").trim().toUpperCase();
  var workcenter = _pme_normalizeWorkcenter(plan && plan.workcenter);
  var durationHours = _pme_number(plan && plan.durationHours);

  if (/^S1DP000[1-4]$/.test(workcenter)) return true;
  if (process === "PK" && /^PK[SF]/.test(workcenter.toUpperCase())) return true;

  return (exclusionRules || []).some(function (rule) {
    var status = String(rule.status == null ? "启用" : rule.status).trim();
    if (status !== "启用") return false;
    return _pme_normalizeWorkcenter(rule.workcenter) === workcenter &&
      _pme_number(rule.duration) === durationHours;
  });
}

/**
 * 判断计划是否完全不生成 Master Data 明细。
 * Master Data 与 KPI 使用同一套排除条件；被排除计划不生成明细。
 * @param {{workcenter: string}=} plan
 * @param {Array<Object>=} exclusionRules
 * @returns {boolean}
 */
function _pme_isMasterDataExcluded(plan, exclusionRules) {
  return _pme_isKpiExcluded(plan, exclusionRules || []);
}

function _pme_getSubprocess(plan, tfTypeMap) {
  var process = String(plan && plan.keyProcess || "").trim().toUpperCase();
  if (process === "TF") return String((tfTypeMap || {})[plan.workcenter] || "");
  if (process === "IM" || process === "PK") return process;
  return "";
}

/**
 * Master Data 的 15 列标准行。
 * @param {Object} plan
 * @param {Object} metrics
 * @param {string} subprocess
 * @param {Object} exclusionInfo 保留参数，用于调用方记录排除原因；不新增输出列
 * @returns {Array<*>}
 */
function _pme_buildMasterRow(plan, metrics, subprocess, exclusionInfo) {
  void exclusionInfo;
  return [
    plan.serialNo || "",
    plan.keyProcess || "",
    plan.pmDate || "",
    plan.workcenter || "",
    Math.round(_pme_number(metrics.beforeProductionAvailableTime)),
    Math.round(_pme_number(metrics.afterProductionAvailableTime)),
    metrics.beforeAU,
    metrics.afterAU,
    metrics.beforeUPDT,
    metrics.afterUPDT,
    metrics.updtGap,
    _pme_getYearMonth(plan.pmDate),
    subprocess || "",
    metrics.productionStatus || "",
    metrics.performanceStatus || "",
  ];
}

/**
 * 判断 Master Data 行是否具备 Good/Bad KPI 资格。
 * 排除规则由 _pme_isKpiExcluded 在计划层单独处理。
 * @param {Array<*>} row
 * @returns {boolean}
 */
function _pme_calculateKpiEligibility(row) {
  if (!Array.isArray(row)) return false;
  return row[13] === "生产" && (row[14] === "好/Good" || row[14] === "差/Bad");
}

function _pme_emptyKpiBucket() {
  return { good: 0, bad: 0, total: 0 };
}

function _pme_normalizeKpiMonths(months) {
  return Array.from(new Set((months || []).map(function (month) {
    return String(month == null ? "" : month).trim();
  }).filter(function (month) {
    return /^\d{6}$/.test(month);
  })));
}

function _pme_isDirectKpiExcludedRow(row) {
  if (!Array.isArray(row)) return false;
  var process = String(row[1] == null ? "" : row[1]).trim().toUpperCase();
  var workcenter = _pme_normalizeWorkcenter(row[3]);
  if (/^S1DP000[1-4]$/.test(workcenter)) return true;
  return process === "PK" && /^PK[SF]/.test(workcenter.toUpperCase());
}

function _pme_incrementKpiBucket(summary, process, yearMonth, performanceStatus) {
  if (!summary[process] || !summary[process][yearMonth]) return;
  var bucket = summary[process][yearMonth];
  if (performanceStatus === "好/Good") bucket.good++;
  if (performanceStatus === "差/Bad") bucket.bad++;
  bucket.total = bucket.good + bucket.bad;
}

function _pme_incrementKpiResult(summary, keyProcess, yearMonth, performanceStatus, subprocess) {
  var process = String(keyProcess == null ? "" : keyProcess).trim();
  var month = String(yearMonth == null ? "" : yearMonth).trim();
  if (!_pme_KPI_PROCESS_CONFIG[process]) return;

  _pme_incrementKpiBucket(summary, process, month, performanceStatus);
  if (process === "TF") {
    var tfSubprocess = String(subprocess == null ? "" : subprocess).trim();
    if (_pme_KPI_PROCESS_CONFIG[tfSubprocess]) {
      _pme_incrementKpiBucket(summary, tfSubprocess, month, performanceStatus);
    }
  }
}

function _pme_getLatestMasterRow(rows) {
  return (rows || []).slice().sort(function (left, right) {
    return String(right[2] == null ? "" : right[2]).localeCompare(String(left[2] == null ? "" : left[2]));
  })[0] || null;
}

/**
 * 汇总 Master Data 的 PME 结果。传入的 Master Data 行不含表头。
 * @param {Array<Array<*>>} masterRows
 * @param {Array<string>} months
 * @param {Set<string>=} excludedSerials
 * @param {Array<Object>=} eventResults 已计算的 PM Event KPI 结果
 * @param {Array<Object>=} allPmPlans 用于将 Master Data 明细映射到 PM Event
 * @returns {Object<string, Object<string, {good:number,bad:number,total:number}>>}
 */
function _pme_calculateKpiSummary(masterRows, months, excludedSerials, eventResults, allPmPlans) {
  var selectedMonths = _pme_normalizeKpiMonths(months);
  var summary = {};
  Object.keys(_pme_KPI_PROCESS_CONFIG).forEach(function (process) {
    summary[process] = {};
    selectedMonths.forEach(function (month) {
      summary[process][month] = _pme_emptyKpiBucket();
    });
  });

  var eventMode = Array.isArray(eventResults) && Array.isArray(allPmPlans);
  var eventResultById = {};
  (eventResults || []).forEach(function (eventResult) {
    if (eventResult && eventResult.eventId) eventResultById[eventResult.eventId] = eventResult;
  });
  var eventIdBySerial = {};
  var rowsByEvent = {};
  if (eventMode) {
    _pme_groupPmEvents(allPmPlans).plans.forEach(function (plan) {
      var serialNo = String(plan && plan.serialNo != null ? plan.serialNo : "").trim();
      if (serialNo && plan.eventId) eventIdBySerial[serialNo] = plan.eventId;
    });
  }

  var countMasterRow = function (row) {
    if (!_pme_calculateKpiEligibility(row)) return;
    var yearMonth = String(row[11] == null ? "" : row[11]).trim();
    var keyProcess = String(row[1] == null ? "" : row[1]).trim();
    var serialNo = String(row[0] == null ? "" : row[0]).trim();
    if (selectedMonths.indexOf(yearMonth) === -1) return;
    if (excludedSerials && typeof excludedSerials.has === "function" && excludedSerials.has(serialNo)) return;
    if (_pme_isDirectKpiExcludedRow(row)) return;
    if (!_pme_KPI_PROCESS_CONFIG[keyProcess]) return;

    _pme_incrementKpiResult(summary, keyProcess, yearMonth, row[14], row[12]);
  };

  (masterRows || []).forEach(function (row) {
    if (!eventMode) {
      countMasterRow(row);
      return;
    }
    var serialNo = String(row && row[0] != null ? row[0] : "").trim();
    var eventId = eventIdBySerial[serialNo];
    if (!eventId) {
      countMasterRow(row);
      return;
    }
    if (!rowsByEvent[eventId]) rowsByEvent[eventId] = [];
    rowsByEvent[eventId].push(row);
  });

  if (eventMode) {
    Object.keys(rowsByEvent).forEach(function (eventId) {
      var eventResult = eventResultById[eventId];
      if (eventResult) {
        if (!eventResult.eligible) return;
        if (selectedMonths.indexOf(String(eventResult.yearMonth || "")) === -1) return;
        _pme_incrementKpiResult(
          summary,
          eventResult.keyProcess,
          eventResult.yearMonth,
          eventResult.performanceStatus,
          eventResult.subprocess,
        );
        return;
      }

      // 增量运行没有重算的 Event 保留现有明细的最新一条作为代表，避免重复计数。
      // 下一次该 Event 出现新增或未达144记录时，会由增量选择器整组重算。
      countMasterRow(_pme_getLatestMasterRow(rowsByEvent[eventId]));
    });
  }

  return summary;
}

function _pme_formatKpiPercentage(value) {
  if (typeof value !== "number" || !Number.isFinite(value)) return "0.0%";
  return (value * 100).toFixed(1).replace(/\.0$/, "") + "%";
}

function _pme_parseKpiGoal(value) {
  if (typeof value === "string") {
    var text = value.trim();
    if (!text) return 0;
    var parsedText = parseFloat(text.replace("%", ""));
    return Number.isFinite(parsedText) ? parsedText : 0;
  }
  if (typeof value === "number" && Number.isFinite(value)) return value < 1 ? value * 100 : value;
  return 0;
}

function _pme_getKpiRow(process, year) {
  var config = _pme_KPI_PROCESS_CONFIG[process];
  if (!config) return null;
  return year === 2025 ? config.row2025 : year === 2026 ? config.row2026 : null;
}

function _pme_getKpiMonthColumn(yearMonth) {
  var text = String(yearMonth || "");
  if (!/^\d{6}$/.test(text)) return null;
  var month = Number(text.slice(4, 6));
  return month >= 1 && month <= 12 ? month + 3 : null;
}

function _pme_writeKpiCell(sheet, row, column, bucket, goal) {
  var value = bucket && bucket.total > 0
    ? _pme_formatKpiPercentage(bucket.good / bucket.total)
    : "-";
  var range = sheet.getRange(row, column);
  range.setValue(value);
  if (value === "-") {
    range.setBackground(null);
    return value;
  }

  var actual = parseFloat(value.replace("%", ""));
  range.setBackground(actual >= goal ? "#90EE90" : "#FFB6C1");
  return value;
}

/**
 * 将 PME 汇总写入既有 KPI Summary 布局。
 * @param {Object} summary
 * @param {Array<string>} months
 * @param {Object} sheet
 */
function _pme_writeKpiSummary(summary, months, sheet) {
  if (!sheet) throw new Error("KPI Summary Sheet 不存在");
  var selectedMonths = _pme_normalizeKpiMonths(months);
  var years = Array.from(new Set(selectedMonths.map(function (month) { return Number(month.slice(0, 4)); })));

  years.forEach(function (year) {
    Object.keys(_pme_KPI_PROCESS_CONFIG).forEach(function (process) {
      var row = _pme_getKpiRow(process, year);
      if (!row) return;
      var goal = _pme_parseKpiGoal(sheet.getRange(row, 3).getValue());

      selectedMonths.filter(function (month) { return Number(month.slice(0, 4)) === year; })
        .forEach(function (month) {
          var column = _pme_getKpiMonthColumn(month);
          if (!column) return;
          _pme_writeKpiCell(sheet, row, column,
            summary[process] && summary[process][month], goal);
        });

      var ytd = _pme_emptyKpiBucket();
      selectedMonths.filter(function (month) { return Number(month.slice(0, 4)) === year; })
        .forEach(function (month) {
          var bucket = summary[process] && summary[process][month];
          if (!bucket) return;
          ytd.good += bucket.good;
          ytd.bad += bucket.bad;
          ytd.total += bucket.total;
        });
      _pme_writeKpiCell(sheet, row, 16, ytd, goal);
    });
  });
}

function _pme_processMatches(planProcess, aemProcess) {
  return String(planProcess || "").trim().toUpperCase() ===
    String(aemProcess || "").trim().toUpperCase();
}

function _pme_aemPlanIndexKey(workcenter) {
  return _pme_normalizeWorkcenter(workcenter);
}

/**
 * 只遍历一次 AEM，建立机台号索引，避免每条 PM 计划重复扫描全量 AEM。
 * @param {Array<Array<*>>} aemRows 含表头行
 * @param {Object<string, number>} headerIndex
 * @param {Set<string>=} eligibleWorkcenters 有效 PM Plan 涉及的机台号
 * @returns {Object<string, Array<Array<*>>>}
 */
function _pme_buildAemPlanIndex(aemRows, headerIndex, eligibleWorkcenters) {
  var index = {};
  if (!Array.isArray(aemRows)) return index;

  for (var rowIndex = 1; rowIndex < aemRows.length; rowIndex++) {
    var row = aemRows[rowIndex] || [];
    var rawWorkcenter = String(_pme_getCell(row, headerIndex, "Workcenter") || "").trim();
    if (_pme_hasSkippedWorkcenter(rawWorkcenter)) continue;
    var workcenter = _pme_normalizeWorkcenter(rawWorkcenter);
    var process = String(_pme_getCell(row, headerIndex, "process") || "").trim().toUpperCase();
    var workcenterGroup = String(_pme_getCell(row, headerIndex, "WorkcenterGroup") || "").trim();
    if (!workcenter || !process) continue;
    if (eligibleWorkcenters && typeof eligibleWorkcenters.has === "function" &&
        !eligibleWorkcenters.has(workcenter)) continue;
    if (process === "IM" && (workcenterGroup === "OPK" || workcenterGroup === "Dummy")) continue;

    var key = _pme_aemPlanIndexKey(workcenter);
    if (!index[key]) index[key] = [];
    index[key].push(row);
  }
  return index;
}

function _pme_getAemRowsForPlan(plan, aemPlanIndex, headerRow, headerIndex) {
  var key = _pme_aemPlanIndexKey(plan.workcenter);
  var rows = aemPlanIndex && aemPlanIndex[key] ? aemPlanIndex[key] : [];
  if (headerIndex && headerIndex.process !== undefined) {
    rows = rows.filter(function (row) {
      return _pme_processMatches(plan.keyProcess, _pme_getCell(row, headerIndex, "process"));
    });
  }
  return [headerRow].concat(rows);
}

function _pme_findAemPmRecord(plan, aemRows, headerIndex) {
  if (!Array.isArray(aemRows)) return null;
  for (var rowIndex = 1; rowIndex < aemRows.length; rowIndex++) {
    var row = aemRows[rowIndex] || [];
    var rowDate = _pme_dateKey(_pme_getCell(row, headerIndex, "ProdDate"));
    var rowWorkcenter = _pme_normalizeWorkcenter(_pme_getCell(row, headerIndex, "Workcenter"));
    var rowProcess = _pme_getCell(row, headerIndex, "process");
    if (rowDate === plan.pmDate && rowWorkcenter === plan.workcenter &&
        _pme_processMatches(plan.keyProcess, rowProcess) &&
        _pme_number(_pme_getCell(row, headerIndex, "PM")) > 0) {
      return row;
    }
  }
  return null;
}

function _pme_filterAemRowsForPlan(plan, aemRows, headerIndex) {
  var filtered = [aemRows[0]];
  for (var rowIndex = 1; rowIndex < aemRows.length; rowIndex++) {
    var row = aemRows[rowIndex] || [];
    var workcenter = _pme_normalizeWorkcenter(_pme_getCell(row, headerIndex, "Workcenter"));
    var process = _pme_getCell(row, headerIndex, "process");
    var workcenterGroup = String(_pme_getCell(row, headerIndex, "WorkcenterGroup") || "").trim();
    if (workcenter !== plan.workcenter || !_pme_processMatches(plan.keyProcess, process)) continue;
    if (plan.keyProcess === "IM" && (workcenterGroup === "OPK" || workcenterGroup === "Dummy")) continue;
    filtered.push(row);
  }
  return filtered;
}

function _pme_calculateKpiEvent(event, source, aemPlanIndex, headerRow, headerIndex) {
  var activePlans = (event && event.plans || []).filter(function (plan) {
    return !_pme_isMasterDataExcluded(plan, source.exclusionRules || []);
  });
  var eventResult = {
    eventId: event && event.eventId || "",
    eligible: activePlans.length > 0,
    keyProcess: activePlans.length > 0 ? activePlans[0].keyProcess : "",
    subprocess: activePlans.length > 0 ? _pme_getSubprocess(activePlans[0], source.tfTypeMap || {}) : "",
    yearMonth: activePlans.length > 0 ? _pme_getYearMonth(activePlans[0].pmDate) : "",
    performanceStatus: "",
  };
  if (!eventResult.eligible) return eventResult;

  var firstPlan = activePlans[0];
  var lastPlan = activePlans[activePlans.length - 1];
  var firstRows = _pme_getAemRowsForPlan(firstPlan, aemPlanIndex, headerRow, headerIndex);
  for (var index = 0; index < activePlans.length; index++) {
    var plan = activePlans[index];
    var planRows = _pme_getAemRowsForPlan(plan, aemPlanIndex, headerRow, headerIndex);
    if (!_pme_findAemPmRecord(plan, planRows, headerIndex)) {
      eventResult.eligible = false;
      return eventResult;
    }
  }

  var shifts = _pme_aggregateAemShifts(firstRows, headerIndex);
  var firstWindow = _pme_getMaintenanceWindow(firstPlan);
  var lastWindow = _pme_getMaintenanceWindow(lastPlan);
  var beforeShifts = _pme_selectBeforeShifts(firstPlan.keyProcess, shifts, firstWindow.startShiftKey);
  var afterWindow = _pme_selectAfterWindow(lastPlan.keyProcess, shifts, lastWindow.afterStartShiftKey);
  var metrics = _pme_calculateMetrics(beforeShifts, afterWindow.rows, {
    asOfDate: source && source.asOfDate,
    checkZeroOutput: true,
  });
  Object.keys(metrics).forEach(function (name) {
    eventResult[name] = metrics[name];
  });
  eventResult.productionStatus = metrics.productionStatus;
  eventResult.performanceStatus = metrics.performanceStatus;
  return eventResult;
}

/**
 * 判断计划日期是否落在 AEM 来源覆盖区间内。
 * 未提供覆盖区间时返回 true，保持旧调用方行为；
 * 提供空区间时返回 false，避免在来源整体缺失时清空已有指标。
 * @param {*} dateKey
 * @param {Array<{start: string, end: string}>=} coverage
 * @returns {boolean}
 */
function _pme_isDateCoveredBySources(dateKey, coverage) {
  if (!Array.isArray(coverage)) return true;
  if (coverage.length === 0) return false;

  var key = _pme_dateKey(dateKey);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(key)) return true;
  return coverage.some(function (range) {
    if (!range) return false;
    var start = _pme_dateKey(range.start || "");
    var end = _pme_dateKey(range.end || "");
    if (start && key < start) return false;
    if (end && key > end) return false;
    return true;
  });
}

/**
 * 根据已读取的标准化来源计算 Master Data 行。
 * 返回数组本身，并在数组属性 warnings 中附带数据质量告警，保持接口为 Array<Array>。
 * @param {{pmPlans: Array<Object>, aemRows: Array<Array<*>>, aemHeaderIndex: Object, aemCoverage?: Array<{start: string, end: string}>, exclusionRules: Array<Object>, tfTypeMap: Object, asOfDate?: string}} source
 * @returns {Array<Array<*>>}
 */
function _pme_calculateMasterRows(source) {
  var result = [];
  var warnings = (source && Array.isArray(source.loadWarnings) ? source.loadWarnings.slice() : []);
  var deferredSerials = [];
  var unmatchedPlanSerials = [];
  var aemRows = source && source.aemRows || [];
  var headerIndex = source && source.aemHeaderIndex || _pme_headerIndex(aemRows[0] || []);
  var aemPlanIndex = source && source.aemPlanIndex || _pme_buildAemPlanIndex(aemRows, headerIndex);
  var headerRow = aemRows[0] || [];
  var asOfDate = source && source.asOfDate || _pme_getTodayDateKey();

  (source && source.pmPlans || []).forEach(function (plan) {
    if (_pme_isMasterDataExcluded(plan, source.exclusionRules || [])) return;

    var planRows = _pme_getAemRowsForPlan(plan, aemPlanIndex, headerRow, headerIndex);
    if (!_pme_findAemPmRecord(plan, planRows, headerIndex)) {
      warnings.push("未找到对应 AEM PM 记录: " + plan.serialNo);
      if (!plan.rollingRecalcOnly && _pme_isDateCoveredBySources(plan.pmDate, source && source.aemCoverage)) {
        unmatchedPlanSerials.push(plan.serialNo);
      }
      return;
    }

    var shifts = _pme_aggregateAemShifts(planRows, headerIndex);
    var window = _pme_getMaintenanceWindow(plan);
    var beforeShifts = _pme_selectBeforeShifts(plan.keyProcess, shifts, window.startShiftKey);
    var afterWindow = _pme_selectAfterWindow(plan.keyProcess, shifts, window.afterStartShiftKey);
    var metrics = _pme_calculateMetrics(beforeShifts, afterWindow.rows, {
      asOfDate: asOfDate,
      checkZeroOutput: true,
    });
    if (metrics.deferredZeroOutputShifts && metrics.deferredZeroOutputShifts.length > 0) {
      deferredSerials.push(plan.serialNo);
      warnings.push(
        "疑似未录完班次（有工时零产出）暂缓锁定: " + plan.serialNo +
          " [" + metrics.deferredZeroOutputShifts.join(", ") + "]",
      );
    }
    var subprocess = _pme_getSubprocess(plan, source.tfTypeMap || {});
    var excluded = _pme_isKpiExcluded(plan, source.exclusionRules || []);
    result.push(_pme_buildMasterRow(plan, metrics, subprocess, { excluded: excluded }));
  });

  var eventGroups = source && source.pmEvents;
  if (!Array.isArray(eventGroups)) {
    eventGroups = _pme_groupPmEvents(source && source.pmPlans || []).events;
  }
  var candidateEventIds = new Set((source && source.pmPlans || []).map(function (plan) {
    return plan && plan.eventId;
  }).filter(Boolean));
  var eventResults = [];
  eventGroups.forEach(function (event) {
    if (!candidateEventIds.has(event.eventId)) return;
    eventResults.push(_pme_calculateKpiEvent(event, source, aemPlanIndex, headerRow, headerIndex));
  });

  result.warnings = warnings;
  result.deferredSerials = deferredSerials;
  result.unmatchedPlanSerials = unmatchedPlanSerials;
  result.kpiEvents = eventResults;
  return result;
}

/**
 * 增量运行选择待计算计划：
 * 1) 归属未关账滚动窗口（或更晚月份）的新计划；已锁定历史月中从未写入 Master Data 的空记录跳过（可用按月重算手工补跑）；
 * 2) Master Data 中尚未完成生产窗口（状态非「生产」）的存量记录（若已锁定且已人工勾选豁免则跳过）；
 * 3) 归属未关账滚动窗口（当月日历月、当期 PME 月，及关账锁定日前的上月）的已达「生产」计划，随最新 AEM 滚动重算；
 * 4) 与上述计划同属一个 IM 连续保养 Event 的关联计划。
 * @param {Array<Object>} pmPlans 当前执行年份的有效 PM Plan
 * @param {Array<Array<*>>} existingRows Master Data（含表头）
 * @param {*=} asOfDate
 * @returns {Array<Object>}
 */
function _pme_selectIncrementalPmPlans(pmPlans, existingRows, asOfDate) {
  var rows = Array.isArray(existingRows) ? existingRows : [];
  var headerIndex = _pme_headerIndex(rows[0] || []);
  var serialColumn = headerIndex["序列号/ Serial No."];
  var productionStatusColumn = headerIndex["生产状态/ Production Status"];
  if (serialColumn === undefined || productionStatusColumn === undefined) return (pmPlans || []).slice();

  var exemptColumn = headerIndex[_pme_ARCHIVE_EXEMPT_HEADER];
  var reasonColumn = headerIndex[_pme_ARCHIVE_EXEMPT_REASON_HEADER];
  var statusBySerial = {};
  var waivedBySerial = {};
  rows.slice(1).forEach(function (row) {
    var serialNo = String(row[serialColumn] == null ? "" : row[serialColumn]).trim();
    if (!serialNo) return;
    var productionStatus = String(row[productionStatusColumn] == null ? "" : row[productionStatusColumn]).trim();
    if (statusBySerial[serialNo] === undefined || productionStatus !== "生产") {
      statusBySerial[serialNo] = productionStatus;
    }
    if (exemptColumn !== undefined && reasonColumn !== undefined) {
      var reasonText = String(row[reasonColumn] == null ? "" : row[reasonColumn]).trim();
      if (_pme_isCheckedCheckboxValue(row[exemptColumn]) && reasonText !== "" && reasonText.toUpperCase() !== "NA") {
        waivedBySerial[serialNo] = true;
      }
    }
  });

  var openMonths = _pme_getOpenRollingMonths(asOfDate);
  var earliestOpenMonth = Array.from(openMonths.all).sort()[0] || "";
  _pme_groupPmEvents(pmPlans || []);
  var affectedEventIds = new Set();
  var selectedDirectly = new Set();

  (pmPlans || []).forEach(function (plan) {
    var serialNo = String(plan && plan.serialNo != null ? plan.serialNo : "").trim();
    var planYm = _pme_getYearMonth(plan && plan.pmDate);
    var existingStatus = serialNo ? statusBySerial[serialNo] : undefined;
    var isAlreadyProd = existingStatus === "生产";
    var inOpenWindow = Boolean(planYm && openMonths.all.has(planYm));
    var inRollingWindow = isAlreadyProd && inOpenWindow;
    plan.rollingRecalcOnly = Boolean(inRollingWindow);
    plan.rollingRecalcYearMonth = planYm;

    var shouldSelect = false;
    if (!serialNo) {
      shouldSelect = true;
    } else if (existingStatus === undefined) {
      // 未写入 Master Data 的计划：仅处理未关账滚动窗口及以后月份，跳过已锁定历史月的无效空计划
      shouldSelect = !earliestOpenMonth || !planYm || planYm >= earliestOpenMonth;
    } else if (isAlreadyProd) {
      shouldSelect = inRollingWindow;
    } else {
      // 存量非「生产」行（如 未达144）：未豁免则持续跟进；已锁定且已人工豁免的行不再每日重复扫描
      shouldSelect = inOpenWindow || !waivedBySerial[serialNo];
    }

    if (shouldSelect) {
      selectedDirectly.add(serialNo);
      if (plan && plan.eventId) affectedEventIds.add(plan.eventId);
    }
  });

  return (pmPlans || []).filter(function (plan) {
    var serialNo = String(plan && plan.serialNo != null ? plan.serialNo : "").trim();
    return !serialNo || selectedDirectly.has(serialNo) || (plan && plan.eventId && affectedEventIds.has(plan.eventId));
  });
}

/**
 * 方案 C（手工重算）：按指定序列号列表或指定 YearMonth 列表筛选待重算计划。
 * @param {Array<Object>} pmPlans
 * @param {{selectedSerials?: Array<string>, recalcYearMonths?: Array<string>}} targetOptions
 * @returns {Array<Object>}
 */
function _pme_selectTargetedPmPlans(pmPlans, targetOptions) {
  var opts = targetOptions || {};
  var serialSet = new Set((opts.selectedSerials || []).map(function (s) {
    return String(s == null ? "" : s).trim();
  }).filter(Boolean));
  var monthSet = new Set(_pme_normalizeKpiMonths(opts.recalcYearMonths || []));

  _pme_groupPmEvents(pmPlans || []);
  var affectedEventIds = new Set();
  var directlySelected = new Set();
  (pmPlans || []).forEach(function (plan) {
    var serialNo = String(plan && plan.serialNo != null ? plan.serialNo : "").trim();
    var planYm = _pme_getYearMonth(plan && plan.pmDate);
    var matched = serialSet.size > 0
      ? serialSet.has(serialNo)
      : (monthSet.size > 0 && Boolean(planYm) && monthSet.has(planYm));
    if (matched) {
      directlySelected.add(serialNo);
      if (plan && plan.eventId) affectedEventIds.add(plan.eventId);
    }
  });

  return (pmPlans || []).filter(function (plan) {
    var serialNo = String(plan && plan.serialNo != null ? plan.serialNo : "").trim();
    return directlySelected.has(serialNo) || (plan && plan.eventId && affectedEventIds.has(plan.eventId));
  });
}

/**
 * 判断扩展人工列（P 列及以后，排除自动生成的周次列及默认 NA/false 豁免占位）是否已有人工填写内容。
 * @param {Array<*>} row
 * @param {Array<number>} manualColumns
 * @param {Object<string, number>} headerIndex
 * @returns {boolean}
 */
function _pme_hasManualContent(row, manualColumns, headerIndex) {
  if (!Array.isArray(row)) return false;
  var exemptColumn = headerIndex && headerIndex[_pme_ARCHIVE_EXEMPT_HEADER];
  var reasonColumn = headerIndex && headerIndex[_pme_ARCHIVE_EXEMPT_REASON_HEADER];
  var headers = Object.keys(headerIndex || {});
  var weekColumns = new Set();
  headers.forEach(function (name) {
    if (_pme_isWeekHeader(name)) weekColumns.add(headerIndex[name]);
  });

  for (var index = 0; index < (manualColumns || []).length; index++) {
    var col = manualColumns[index];
    if (weekColumns.has(col)) continue;
    var val = row[col];
    var text = String(val == null ? "" : val).trim();
    if (col === exemptColumn) {
      if (_pme_isCheckedCheckboxValue(val)) return true;
      continue;
    }
    if (col === reasonColumn) {
      if (text !== "" && text.toUpperCase() !== "NA") return true;
      continue;
    }
    if (text !== "") return true;
  }
  return false;
}

/**
 * 按序列号幂等更新 Master Data。输入和输出均含表头行。
 * @param {Array<Array<*>>} existingRows
 * @param {Array<Array<*>>} calculatedRows 不含表头
 * @param {Array<Object>=} pmPlans 当前执行年份的有效 PM Plan
 * @param {number=} targetYear 当前执行年份；仅清理该年份的失效 Master Data 行
 * @param {Array<string>=} unmatchedPlanSerials 当前有效计划中未匹配到 AEM PM 记录的序列号
 * @param {Array<Object>=} exclusionRules 启用的 KPI 排除条件
 * @param {{mode?: string, cancelledPlans?: {keys: Set<string>, serials: Set<string>}, warnings?: Array<string>}=} options
 * @returns {Array<Array<*>>}
 */
function _pme_upsertMasterData(existingRows, calculatedRows, pmPlans, targetYear, unmatchedPlanSerials, exclusionRules, options) {
  var current = Array.isArray(existingRows) && existingRows.length > 0
    ? existingRows.map(function (row) { return row.slice(); })
    : [_pme_MASTER_HEADERS.slice()];
  var mode = options && options.mode ? options.mode : "full";
  var incrementalLikeMode = mode === "incremental" || mode === "targeted";
  var header = current[0] || [];
  _pme_validateMasterDataHeaders(header);
  var width = header.length;
  var masterHeaderIndex = _pme_headerIndex(header);
  var serialColumn = masterHeaderIndex["序列号/ Serial No."];
  var pmDateColumn = masterHeaderIndex["保养日期/ PM_Date"];
  var workcenterColumn = masterHeaderIndex["机台号/ Workcenter"];
  var initialSerials = new Set();
  var initialIdentityKeys = new Set();
  current.slice(1).forEach(function (row) {
    var serial = String(row[serialColumn] == null ? "" : row[serialColumn]).trim();
    if (serial) initialSerials.add(serial);
    var identityKey = _pme_masterDataIdentityKey(
      pmDateColumn === undefined ? "" : row[pmDateColumn],
      workcenterColumn === undefined ? "" : row[workcenterColumn],
    );
    if (identityKey) initialIdentityKeys.add(identityKey);
  });
  var manualColumns = [];
  for (var manualColumn = _pme_MASTER_HEADERS.length; manualColumn < width; manualColumn++) {
    manualColumns.push(manualColumn);
  }
  var pendingTechnicianRows = {};
  var cancelledPlans = options && options.cancelledPlans || { keys: new Set(), serials: new Set() };
  var upsertWarnings = options && Array.isArray(options.warnings) ? options.warnings : null;

  if (targetYear != null && Array.isArray(pmPlans)) {
    var targetYearSet = _pme_normalizeTargetYears(targetYear);
    var activePlanKeys = new Set();
    var activePlanKeysBySerial = {};
    var excludedPlanKeys = new Set();
    var excludedPlanSerials = new Set();
    pmPlans.forEach(function (plan) {
      var planDate = _pme_dateKey(plan && plan.pmDate);
      if (!/^\d{4}-\d{2}-\d{2}$/.test(planDate)) {
        planDate = _pme_dateKey(String(plan && plan.serialNo || "").slice(0, 10));
      }
      var normalizedWorkcenter = _pme_normalizeWorkcenter(plan && plan.workcenter);
      var planKey = _pme_masterDataIdentityKey(planDate, normalizedWorkcenter);
      if (planKey) {
        var canonicalSerial = planDate + normalizedWorkcenter;
        if (_pme_isMasterDataExcluded(plan, exclusionRules || [])) {
          excludedPlanKeys.add(planKey);
          excludedPlanSerials.add(canonicalSerial);
          return;
        }
        activePlanKeys.add(planKey);
        activePlanKeysBySerial[canonicalSerial] = planKey;
      }
    });

    if (incrementalLikeMode) {
      var incrementalRows = [current[0]];
      var incrementalRowIndexByKey = {};
      current.slice(1).forEach(function (row) {
        var pmDate = _pme_dateKey(row[pmDateColumn]);
        var workcenter = workcenterColumn === undefined ? "" : row[workcenterColumn];
        var identityKey = _pme_masterDataIdentityKey(pmDate, workcenter);
        var rowSerial = String(row[serialColumn] || "").trim();
        var inTargetYear = !targetYearSet || (/^\d{4}-/.test(pmDate) && targetYearSet.has(pmDate.slice(0, 4)));
        if (inTargetYear &&
            (excludedPlanKeys.has(identityKey) || excludedPlanSerials.has(rowSerial))) return;

        // 增量模式下同步清理 PM Data 中已改为「取消」的残留行；若已有人工填写则保留并告警。
        if (mode === "incremental" && inTargetYear &&
            !activePlanKeys.has(identityKey) &&
            (cancelledPlans.keys.has(identityKey) || cancelledPlans.serials.has(rowSerial))) {
          if (!_pme_hasManualContent(row, manualColumns, masterHeaderIndex)) {
            return;
          }
          if (upsertWarnings) {
            upsertWarnings.push("PM计划已取消但存在人工填写内容，保留原行待确认: " + rowSerial);
          }
        }
        var dedupKey = identityKey || rowSerial;
        if (dedupKey) {
          if (incrementalRowIndexByKey[dedupKey] === undefined) {
            incrementalRowIndexByKey[dedupKey] = incrementalRows.length;
            incrementalRows.push(row);
          } else {
            _pme_mergeManualFields(
              incrementalRows[incrementalRowIndexByKey[dedupKey]],
              row,
              manualColumns,
              masterHeaderIndex,
            );
            if (upsertWarnings) {
              upsertWarnings.push("Master Data 增量去重合并冗余行: " + (rowSerial || dedupKey));
            }
          }
        } else {
          incrementalRows.push(row);
        }
      });
      current = incrementalRows;
    } else {
      var retainedRows = [current[0]];
      var rowIndexByIdentity = {};
      current.slice(1).forEach(function (row) {
        var pmDate = _pme_dateKey(row[pmDateColumn]);
        if (targetYearSet && (!/^\d{4}-/.test(pmDate) || !targetYearSet.has(pmDate.slice(0, 4)))) {
          retainedRows.push(row);
          return;
        }

        var workcenter = workcenterColumn === undefined ? "" : row[workcenterColumn];
        var identityKey = _pme_masterDataIdentityKey(pmDate, workcenter);
        var rowSerial = String(row[serialColumn] || "").trim();
        if (excludedPlanKeys.has(identityKey) || excludedPlanSerials.has(rowSerial)) return;
        if (!identityKey || !activePlanKeys.has(identityKey)) {
          var activeKeyForSerial = activePlanKeysBySerial[rowSerial];
          if (activeKeyForSerial) {
            if (!pendingTechnicianRows[activeKeyForSerial]) {
              pendingTechnicianRows[activeKeyForSerial] = row.slice();
            } else {
              _pme_mergeManualFields(
                pendingTechnicianRows[activeKeyForSerial],
                row,
                manualColumns,
                masterHeaderIndex,
              );
            }
          }
          return;
        }

        var normalizedWorkcenter = _pme_normalizeWorkcenter(workcenter);
        row[serialColumn] = pmDate + normalizedWorkcenter;
        if (pendingTechnicianRows[identityKey]) {
          _pme_mergeManualFields(row, pendingTechnicianRows[identityKey], manualColumns, masterHeaderIndex);
          delete pendingTechnicianRows[identityKey];
        }
        if (rowIndexByIdentity[identityKey] === undefined) {
          rowIndexByIdentity[identityKey] = retainedRows.length;
          retainedRows.push(row);
        } else {
          _pme_mergeManualFields(
            retainedRows[rowIndexByIdentity[identityKey]],
            row,
            manualColumns,
            masterHeaderIndex,
          );
        }
      });
      current = retainedRows;
    }
  }

  var unmatchedSerialSet = new Set(unmatchedPlanSerials || []);
  var metricColumnsToClear = [
    "Production_AvailableTime_BEFORE PM",
    "Production_AvailableTime_AFTER PM",
    "AU_BEFORE PM",
    "AU_AFTER PM",
    "UPDT_BEFORE PM",
    "UPDT_AFTER PM",
    "UPDT Gap",
    "子工序/ SubProcess",
    "绩效状态/ Performance Status",
  ].map(function (name) { return masterHeaderIndex[name]; })
    .filter(function (column) { return column !== undefined; });
  var productionStatusColumn = masterHeaderIndex["生产状态/ Production Status"];
  if (productionStatusColumn !== undefined && unmatchedSerialSet.size > 0) {
    for (var unmatchedRowIndex = 1; unmatchedRowIndex < current.length; unmatchedRowIndex++) {
      var unmatchedSerial = String(current[unmatchedRowIndex][serialColumn] || "").trim();
      if (unmatchedSerialSet.has(unmatchedSerial)) {
        metricColumnsToClear.forEach(function (column) {
          current[unmatchedRowIndex][column] = "";
        });
        current[unmatchedRowIndex][productionStatusColumn] = "未匹配到保养记录";
      }
    }
  }

  var rowIndexBySerial = {};
  var rowIndexByIdentity = {};
  for (var rowIndex = 1; rowIndex < current.length; rowIndex++) {
    var serialNo = String(current[rowIndex][serialColumn] || "").trim();
    if (serialNo && rowIndexBySerial[serialNo] === undefined) rowIndexBySerial[serialNo] = rowIndex;
    var identityKey = _pme_masterDataIdentityKey(
      pmDateColumn === undefined ? "" : current[rowIndex][pmDateColumn],
      workcenterColumn === undefined ? "" : current[rowIndex][workcenterColumn],
    );
    if (identityKey && rowIndexByIdentity[identityKey] === undefined) {
      rowIndexByIdentity[identityKey] = rowIndex;
    }
  }

  (calculatedRows || []).forEach(function (row) {
    var serialNo = String(row && row[0] || "").trim();
    if (!serialNo) return;
    var newIdentityKey = _pme_masterDataIdentityKey(row[2], row[3]);
    var existedAtStart = initialSerials.has(serialNo) ||
      (newIdentityKey && initialIdentityKeys.has(newIdentityKey));
    var matchedRowIndex = rowIndexBySerial[serialNo];
    if (matchedRowIndex === undefined && newIdentityKey) {
      matchedRowIndex = rowIndexByIdentity[newIdentityKey];
    }

    if (matchedRowIndex === undefined) {
      matchedRowIndex = current.length;
      var newRow = _pme_mergeMasterDataRow(row, null, width);
      var priorIdentityRow = pendingTechnicianRows[newIdentityKey] || null;
      if (priorIdentityRow) {
        _pme_mergeManualFields(newRow, priorIdentityRow, manualColumns, masterHeaderIndex);
        delete pendingTechnicianRows[newIdentityKey];
      }
      _pme_applyArchiveFieldValues(newRow, priorIdentityRow, masterHeaderIndex, !existedAtStart);
      current.push(newRow);
    } else {
      var identityRowIndex = newIdentityKey ? rowIndexByIdentity[newIdentityKey] : undefined;
      if (identityRowIndex !== undefined && identityRowIndex !== matchedRowIndex) {
        _pme_mergeManualFields(
          current[matchedRowIndex],
          current[identityRowIndex],
          manualColumns,
          masterHeaderIndex,
        );
      }
      if (pendingTechnicianRows[newIdentityKey]) {
        _pme_mergeManualFields(
          current[matchedRowIndex],
          pendingTechnicianRows[newIdentityKey],
          manualColumns,
          masterHeaderIndex,
        );
        delete pendingTechnicianRows[newIdentityKey];
      }
      var existingRow = current[matchedRowIndex];
      var updatedRow = _pme_mergeMasterDataRow(row, existingRow, width);
      _pme_applyArchiveFieldValues(updatedRow, existingRow, masterHeaderIndex, !existedAtStart);
      current[matchedRowIndex] = updatedRow;
    }
    rowIndexBySerial[serialNo] = matchedRowIndex;
    if (newIdentityKey) rowIndexByIdentity[newIdentityKey] = matchedRowIndex;
  });
  return current;
}

function _pme_validateMasterDataHeaders(headers) {
  if (!Array.isArray(headers) || headers.length < _pme_MASTER_HEADERS.length ||
      _pme_MASTER_HEADERS.some(function (name, index) { return headers[index] !== name; })) {
    throw new Error("Master Data 表头前 15 列与 PME 结构不一致");
  }
  _pme_requireHeaders(
    headers,
    [_pme_ARCHIVE_EXEMPT_HEADER, _pme_ARCHIVE_EXEMPT_REASON_HEADER],
    "Master Data",
  );
  return true;
}

function _pme_isCheckedCheckboxValue(value) {
  if (value === true) return true;
  return String(value == null ? "" : value).trim().toLowerCase() === "true";
}

function _pme_applyArchiveFieldValues(targetRow, existingRow, headerIndex, isNew) {
  var exemptColumn = headerIndex[_pme_ARCHIVE_EXEMPT_HEADER];
  var reasonColumn = headerIndex[_pme_ARCHIVE_EXEMPT_REASON_HEADER];
  var statusColumn = headerIndex["生产状态/ Production Status"];
  if (exemptColumn === undefined || reasonColumn === undefined || statusColumn === undefined) {
    throw new Error("Master Data 缺少归档豁免字段或生产状态字段");
  }

  if (isNew) {
    targetRow[exemptColumn] = false;
    targetRow[reasonColumn] = "";
    return targetRow;
  }

  var oldExempt = existingRow && existingRow[exemptColumn];
  var oldReason = existingRow && existingRow[reasonColumn];
  var oldReasonText = String(oldReason == null ? "" : oldReason).trim();
  var hasManualWaiver = _pme_isCheckedCheckboxValue(oldExempt) && oldReasonText !== "" && oldReasonText.toUpperCase() !== "NA";

  var productionStatus = String(targetRow[statusColumn] == null ? "" : targetRow[statusColumn]).trim();
  if (productionStatus === "生产") {
    // 滚动重算时若原行已有人工豁免记录，保留不覆写
    if (hasManualWaiver) {
      targetRow[exemptColumn] = oldExempt;
      targetRow[reasonColumn] = oldReason;
    } else {
      targetRow[exemptColumn] = "NA";
      targetRow[reasonColumn] = "NA";
    }
  } else if (productionStatus === "未达144") {
    if (hasManualWaiver) {
      targetRow[exemptColumn] = oldExempt;
      targetRow[reasonColumn] = oldReason;
    } else {
      targetRow[exemptColumn] = false;
      targetRow[reasonColumn] = "";
    }
  }
  return targetRow;
}

function _pme_masterDataIdentityKey(pmDate, workcenter) {
  var dateKey = _pme_dateKey(pmDate);
  var normalizedWorkcenter = _pme_normalizeWorkcenter(workcenter);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dateKey) || !normalizedWorkcenter) return "";
  return dateKey + "\u0001" + normalizedWorkcenter;
}

/** 将同一条 PME 记录的扩展人工字段合并到目标行。 */
function _pme_mergeManualFields(target, source, columns, headerIndex) {
  var exemptColumn = headerIndex && headerIndex[_pme_ARCHIVE_EXEMPT_HEADER];
  var reasonColumn = headerIndex && headerIndex[_pme_ARCHIVE_EXEMPT_REASON_HEADER];
  (columns || []).forEach(function (column) {
    if (column === exemptColumn || column === reasonColumn) return;
    if (String(target[column] == null ? "" : target[column]).trim() === "" &&
        String(source[column] == null ? "" : source[column]).trim() !== "") {
      target[column] = source[column];
    }
  });

  if (exemptColumn !== undefined && reasonColumn !== undefined) {
    var sourceReason = String(!source || source[reasonColumn] == null ? "" : source[reasonColumn]).trim();
    var targetReason = String(!target || target[reasonColumn] == null ? "" : target[reasonColumn]).trim();
    var sourceHasWaiver = _pme_isCheckedCheckboxValue(source && source[exemptColumn]) && sourceReason !== "";
    var targetHasWaiver = _pme_isCheckedCheckboxValue(target && target[exemptColumn]) && targetReason !== "";
    if (sourceHasWaiver && !targetHasWaiver) {
      target[exemptColumn] = source[exemptColumn];
      target[reasonColumn] = source[reasonColumn];
    } else if (!targetHasWaiver &&
        String(target[exemptColumn] == null ? "" : target[exemptColumn]).trim() === "" &&
        targetReason === "") {
      target[exemptColumn] = source && source[exemptColumn] !== undefined ? source[exemptColumn] : "";
      target[reasonColumn] = source && source[reasonColumn] !== undefined ? source[reasonColumn] : "";
    }
  }
  return target;
}

function _pme_mergeMasterDataRow(calculatedRow, existingRow, width) {
  var merged = (calculatedRow || []).slice(0, _pme_MASTER_HEADERS.length);
  while (merged.length < _pme_MASTER_HEADERS.length) merged.push("");
  for (var column = _pme_MASTER_HEADERS.length; column < width; column++) {
    merged.push(existingRow && existingRow[column] !== undefined ? existingRow[column] : "");
  }
  return merged;
}

/**
 * 识别重算前后「绩效状态（好/Good <-> 差/Bad）」发生翻转的记录。
 * @param {Array<Array<*>>} existingRows 含表头
 * @param {Array<Array<*>>} mergedRows 含表头
 * @returns {Array<{serialNo: string, from: string, to: string, targetRow: number}>}
 */
function _pme_detectPerformanceFlips(existingRows, mergedRows) {
  var oldStatusBySerial = {};
  (existingRows || []).slice(1).forEach(function (row) {
    var serialNo = String(row && row[0] != null ? row[0] : "").trim();
    var perf = String(row && row[14] != null ? row[14] : "").trim();
    if (serialNo && (perf === "好/Good" || perf === "差/Bad")) {
      oldStatusBySerial[serialNo] = perf;
    }
  });

  var flips = [];
  (mergedRows || []).slice(1).forEach(function (row, index) {
    var serialNo = String(row && row[0] != null ? row[0] : "").trim();
    var nextPerf = String(row && row[14] != null ? row[14] : "").trim();
    var prevPerf = oldStatusBySerial[serialNo];
    if (prevPerf && (nextPerf === "好/Good" || nextPerf === "差/Bad") && prevPerf !== nextPerf) {
      flips.push({
        serialNo: serialNo,
        from: prevPerf,
        to: nextPerf,
        targetRow: index + 2,
      });
    }
  });
  return flips;
}

/**
 * 对发生绩效状态翻转的 O 列单元格标色提示。
 * @param {Object} sheet
 * @param {Array<{serialNo: string, from: string, to: string, targetRow: number}>} flips
 */
function _pme_highlightPerformanceFlips(sheet, flips) {
  if (!sheet || !_pme_CONFIG.highlightFlippedStatus || !Array.isArray(flips) || flips.length === 0) return;
  var color = _pme_CONFIG.flipHighlightColor || "#FFF2CC";
  flips.forEach(function (flip) {
    if (flip && flip.targetRow >= 2 && typeof sheet.getRange === "function") {
      sheet.getRange(flip.targetRow, 15).setBackground(color);
    }
  });
}

/**
 * 追加大量行时使用逐行 push，避免将整批行展开为函数参数导致栈溢出。
 * @param {Array<Array<*>>} target
 * @param {Array<Array<*>>} additions
 */
function _pme_appendRows(target, additions) {
  if (!Array.isArray(target) || !Array.isArray(additions)) return target;
  for (var index = 0; index < additions.length; index++) {
    target.push(additions[index]);
  }
  return target;
}

function _pme_readSheetRows(sheet, chunkRows) {
  if (!sheet) throw new Error("目标 Sheet 不存在");
  var lastRow = sheet.getLastRow();
  var lastColumn = sheet.getLastColumn();
  if (lastRow < 1 || lastColumn < 1) return [];

  var header = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
  var rows = [header];
  var size = chunkRows || _pme_CONFIG.sourceChunkRows;
  for (var startRow = 2; startRow <= lastRow; startRow += size) {
    var count = Math.min(size, lastRow - startRow + 1);
    var chunk = sheet.getRange(startRow, 1, count, lastColumn).getValues();
    _pme_appendRows(rows, chunk);
  }
  return rows;
}

/**
 * 只读取必需字段覆盖的最小连续列范围，降低 AEM 的传输和内存开销。
 * @param {Object} sheet
 * @param {Array<string>} requiredHeaders
 * @param {string} sourceName
 * @returns {Array<Array<*>>}
 */
function _pme_readSheetRowsByHeaders(sheet, requiredHeaders, sourceName) {
  if (!sheet) throw new Error("目标 Sheet 不存在");
  var lastRow = sheet.getLastRow();
  var lastColumn = sheet.getLastColumn();
  if (lastRow < 1 || lastColumn < 1) return [];

  var fullHeader = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
  var fullHeaderIndex = _pme_requireHeaders(fullHeader, requiredHeaders, sourceName || "数据源");
  var requiredColumns = (requiredHeaders || []).map(function (name) { return fullHeaderIndex[name]; });
  var firstColumn = Math.min.apply(null, requiredColumns);
  var lastRequiredColumn = Math.max.apply(null, requiredColumns);
  var width = lastRequiredColumn - firstColumn + 1;
  var header = fullHeader.slice(firstColumn, lastRequiredColumn + 1);
  var rows = [header];
  var size = _pme_CONFIG.sourceChunkRows;
  for (var startRow = 2; startRow <= lastRow; startRow += size) {
    var count = Math.min(size, lastRow - startRow + 1);
    var chunk = sheet.getRange(startRow, firstColumn + 1, count, width).getValues();
    _pme_appendRows(rows, chunk);
  }
  return rows;
}

function _pme_filterAemRowsBySourceRange(rows, headerIndex, source, maxDateByMonth, rowCountByDate, options) {
  if (!Array.isArray(rows) || rows.length === 0) {
    throw new Error("AEM " + String(source && source.label || "来源") + " SourceData 为空");
  }

  var opts = options || {};
  var excludeDates = opts.excludeDates;
  var rowCountStartDate = opts.rowCountStartDate ? _pme_dateKey(opts.rowCountStartDate) : "";
  var seenDates = opts.seenDates;
  var monthRanges = opts.monthRanges;
  var fallbackBeforeDate = opts.fallbackBeforeDate ? _pme_dateKey(opts.fallbackBeforeDate) : "";
  var stats = opts.stats;

  var start = _pme_dateKey(source && source.start);
  var end = source && source.end ? _pme_dateKey(source.end) : "";
  var dateColumn = headerIndex && headerIndex.ProdDate;
  var filtered = rows.slice(1).filter(function (row) {
    var dateKey = _pme_dateKey(dateColumn === undefined ? "" : row[dateColumn]);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(dateKey)) return false;
    if (start && dateKey < start) return false;
    if (end && dateKey > end) return false;
    if (excludeDates && typeof excludeDates.has === "function" && excludeDates.has(dateKey)) {
      return false;
    }

    var ym = dateKey.slice(0, 4) + dateKey.slice(5, 7);
    if (maxDateByMonth) {
      if (!maxDateByMonth[ym] || dateKey > maxDateByMonth[ym]) {
        maxDateByMonth[ym] = dateKey;
      }
    }
    if (rowCountByDate && (!rowCountStartDate || dateKey >= rowCountStartDate)) {
      rowCountByDate[dateKey] = (rowCountByDate[dateKey] || 0) + 1;
    }
    if (seenDates && typeof seenDates.add === "function") {
      seenDates.add(dateKey);
    }
    if (monthRanges) {
      if (!monthRanges[ym]) {
        monthRanges[ym] = { start: dateKey, end: dateKey };
      } else {
        if (dateKey < monthRanges[ym].start) monthRanges[ym].start = dateKey;
        if (dateKey > monthRanges[ym].end) monthRanges[ym].end = dateKey;
      }
    }
    if (stats && fallbackBeforeDate && dateKey < fallbackBeforeDate) {
      stats.fallbackRows = (stats.fallbackRows || 0) + 1;
    }
    return true;
  });

  if (filtered.length === 0) {
    throw new Error("AEM " + String(source && source.label || "来源") + " 在配置日期范围内没有有效数据");
  }
  return [rows[0]].concat(filtered);
}

function _pme_filterAemRowsByWorkcenters(rows, headerIndex, eligibleWorkcenters) {
  if (!Array.isArray(rows) || rows.length === 0) return [];
  if (!eligibleWorkcenters || typeof eligibleWorkcenters.has !== "function") return rows;

  var filtered = rows.slice(1).filter(function (row) {
    var rawWorkcenter = String(_pme_getCell(row, headerIndex, "Workcenter") || "").trim();
    if (_pme_hasSkippedWorkcenter(rawWorkcenter)) return false;
    var workcenter = _pme_normalizeWorkcenter(rawWorkcenter);
    return workcenter && eligibleWorkcenters.has(workcenter);
  });
  return [rows[0]].concat(filtered);
}

function _pme_loadExclusionRules(mainSpreadsheet) {
  var sheet = mainSpreadsheet.getSheetByName(_pme_CONFIG.exclusionSheetName);
  if (!sheet || sheet.getLastRow() < 1) return [];
  var rows = _pme_readSheetRows(sheet);
  var index = _pme_requireHeaders(rows[0], ["机台号/Workcenter", "排除的保养时间(h)", "状态"], "KPI排除条件");
  return rows.slice(1).filter(function (row) {
    return String(row[index["状态"]] || "").trim() === "启用";
  }).map(function (row) {
    return {
      workcenter: _pme_normalizeWorkcenter(row[index["机台号/Workcenter"]]),
      duration: _pme_number(row[index["排除的保养时间(h)"]]),
      status: "启用",
    };
  }).filter(function (rule) { return rule.workcenter && rule.duration >= 0; });
}

function _pme_loadTfTypeMap(mainSpreadsheet) {
  var sheet = mainSpreadsheet.getSheetByName(_pme_CONFIG.tfTypeSheetName);
  if (!sheet || sheet.getLastRow() < 1) return {};
  var rows = _pme_readSheetRows(sheet);
  var headers = rows[0] || [];
  var index = _pme_headerIndex(headers);
  var workcenterColumn = index.Workcenter;
  if (workcenterColumn === undefined) workcenterColumn = index["机台号"];
  var typeColumn = index["Machine Type_修正"];
  if (typeColumn === undefined) typeColumn = index["Machine Type"];
  if (workcenterColumn === undefined || typeColumn === undefined) return {};

  var result = {};
  rows.slice(1).forEach(function (row) {
    var workcenter = _pme_normalizeWorkcenter(row[workcenterColumn]);
    if (workcenter) result[workcenter] = String(row[typeColumn] || "").trim();
  });
  return result;
}

function _pme_readAemSources(eligibleWorkcenters, asOfDate, readOptions) {
  var opts = readOptions || {};
  var allResolvedSources = _pme_resolveAemSources(asOfDate);
  _pme_validateSourceCoverage(allResolvedSources);
  var lookbackDays = Math.max(0, Number(_pme_CONFIG.aemSourceLookbackDays || 0));
  var minRequiredDate = opts.minRequiredDate ? _pme_dateKey(opts.minRequiredDate) : "";
  var sources = allResolvedSources.filter(function (source) {
    if (!minRequiredDate) return true;
    if (!source || !source.end) return true;
    return _pme_dateKey(source.end) >= minRequiredDate;
  });

  var allRows = [];
  var sourceHeaders = null;
  var coverage = [];
  var readSourceCount = 0;
  var archivedDates = new Set();
  var readWarnings = [];
  var asOfKey = _pme_dateKey(asOfDate || _pme_getTodayDateKey());
  var prevMonthEnd = _pme_previousMonthEnd(asOfKey);
  var prevMonthStart = prevMonthEnd ? prevMonthEnd.slice(0, 7) + "-01" : "";
  var prevYm = prevMonthEnd ? prevMonthEnd.slice(0, 4) + prevMonthEnd.slice(5, 7) : "";
  var maxDateByMonth = {};
  var currentMonthRowCountByDate = null;
  var requiredHeaders = [
    "ProdDate", "Workcenter", "Shift", "Prod_Hours", "NetRuntime",
    "PlantAvailableTime", "PM", "process", "WorkcenterGroup", "CO",
  ];

  sources.forEach(function (source) {
    // 按单个来源日期范围计算该来源实际涉及的机台集合，避免把近期机台带入早期季度表占用内存
    var sourceWorkcenters = eligibleWorkcenters;
    if (Array.isArray(opts.pmPlans) && opts.pmPlans.length > 0 && lookbackDays > 0 && source.end) {
      var sourceEndKey = _pme_dateKey(source.end);
      var scoped = new Set();
      opts.pmPlans.forEach(function (plan) {
        var earliestNeeded = _pme_shiftDateKey(plan && plan.pmDate, -lookbackDays);
        if (!earliestNeeded || earliestNeeded <= sourceEndKey) {
          var wc = _pme_normalizeWorkcenter(plan && plan.workcenter);
          if (wc) scoped.add(wc);
        }
      });
      if (scoped.size === 0) return;
      sourceWorkcenters = scoped;
    }

    var spreadsheet = SpreadsheetApp.openById(source.id);
    var sheet = spreadsheet.getSheetByName(_pme_CONFIG.sourceSheetName);
    if (!sheet) throw new Error("AEM 来源缺少 SourceData: " + source.label);
    var rows = _pme_readSheetRowsByHeaders(sheet, requiredHeaders, "AEM " + source.label + " SourceData");
    if (rows.length === 0) throw new Error("AEM " + source.label + " SourceData 为空");

    var headerIndex = _pme_requireHeaders(rows[0], requiredHeaders, "AEM " + source.label + " SourceData");
    var isCurrentMonthSource = source.dynamicStart === "currentMonthStart";
    var countByDate = null;
    if (isCurrentMonthSource) {
      currentMonthRowCountByDate = {};
      countByDate = currentMonthRowCountByDate;
    }

    var sourceMonthRanges = {};
    var filterStats = { fallbackRows: 0 };
    var effectiveSource = source;
    var filterOptions = {
      monthRanges: sourceMonthRanges,
    };

    if (isCurrentMonthSource) {
      filterOptions.rowCountStartDate = source.start;
      var prevMonthArchiveComplete = Boolean(prevYm && maxDateByMonth[prevYm] && maxDateByMonth[prevYm] >= prevMonthEnd);
      if (prevYm && prevMonthStart && !prevMonthArchiveComplete) {
        effectiveSource = {};
        Object.keys(source).forEach(function (key) {
          effectiveSource[key] = source[key];
        });
        effectiveSource.start = prevMonthStart;
        filterOptions.excludeDates = archivedDates;
        filterOptions.fallbackBeforeDate = source.start;
        filterOptions.stats = filterStats;
      }
    } else {
      filterOptions.seenDates = archivedDates;
    }

    var sourceRows = _pme_filterAemRowsBySourceRange(
      rows,
      headerIndex,
      effectiveSource,
      maxDateByMonth,
      countByDate,
      filterOptions,
    );
    sourceRows = _pme_filterAemRowsByWorkcenters(sourceRows, headerIndex, sourceWorkcenters);
    readSourceCount++;

    if (isCurrentMonthSource && filterStats.fallbackRows > 0) {
      readWarnings.push(
        "上月(" + prevYm + ")尚未完整切入季度归档，已自动从当前月表兜底读取 " + filterStats.fallbackRows + " 行",
      );
    }

    Object.keys(sourceMonthRanges).sort().forEach(function (ym) {
      coverage.push({
        start: sourceMonthRanges[ym].start,
        end: sourceMonthRanges[ym].end,
      });
    });

    if (!sourceHeaders) {
      sourceHeaders = rows[0].slice();
      allRows.push(sourceHeaders);
    } else if (rows[0].length !== sourceHeaders.length ||
               rows[0].some(function (name, index) { return name !== sourceHeaders[index]; })) {
      throw new Error("AEM 来源表头不一致: " + source.label);
    }
    void headerIndex;
    _pme_appendRows(allRows, sourceRows.slice(1));
  });

  return {
    rows: allRows,
    headerIndex: _pme_headerIndex(sourceHeaders || []),
    coverage: coverage,
    maxDateByMonth: maxDateByMonth,
    currentMonthRowCountByDate: currentMonthRowCountByDate,
    readWarnings: readWarnings,
    readSourceCount: readSourceCount,
    totalSourceCount: allResolvedSources.length,
  };
}

/**
 * 读取 PME 计算所需的全部来源。
 * @returns {Object}
 */
function _pme_buildEligibleWorkcenters(pmPlans) {
  var workcenters = new Set();
  (pmPlans || []).forEach(function (plan) {
    var workcenter = _pme_normalizeWorkcenter(plan && plan.workcenter);
    if (workcenter) workcenters.add(workcenter);
  });
  return workcenters;
}

function _pme_loadSourceData(targetYear, asOfDate, options) {
  var loadOptions = options || {};
  var resolvedAsOfDate = _pme_dateKey(asOfDate || _pme_getTodayDateKey());
  var mainSpreadsheet = SpreadsheetApp.openById(_pme_CONFIG.mainSpreadsheetId);
  var pmSheet = mainSpreadsheet.getSheetByName(_pme_CONFIG.pmSheetName);
  var pmRows = _pme_readSheetRows(pmSheet);
  var pmHeaderIndex = _pme_requireHeaders(
    pmRows[0] || [],
    ["类别", "状态", "开始日期", "开始时间", "AEM#", "保养时间", "工序"],
    "PM Data",
  );
  var groupedPmPlans = _pme_groupPmEvents(
    _pme_selectPmPlans(pmRows, pmHeaderIndex, targetYear, resolvedAsOfDate),
  );
  var allPmPlans = groupedPmPlans.plans;
  var cancelledPlans = _pme_selectCancelledPmPlans(pmRows, pmHeaderIndex, targetYear, allPmPlans);
  var exclusionRules = _pme_loadExclusionRules(mainSpreadsheet);
  var tfTypeMap = _pme_loadTfTypeMap(mainSpreadsheet);

  var pmPlans;
  if (loadOptions.mode === "incremental") {
    pmPlans = _pme_selectIncrementalPmPlans(allPmPlans, loadOptions.existingRows, resolvedAsOfDate);
  } else if (loadOptions.mode === "targeted") {
    pmPlans = _pme_selectTargetedPmPlans(allPmPlans, loadOptions);
  } else {
    pmPlans = allPmPlans;
  }

  // 在读取 AEM 前先过滤已被排除的计划，减少无效机台和历史工作簿读取
  if (loadOptions.mode === "incremental" || loadOptions.mode === "targeted") {
    pmPlans = pmPlans.filter(function (plan) {
      return !_pme_isMasterDataExcluded(plan, exclusionRules);
    });
  }
  var loadWarnings = [];

  if (pmPlans.length === 0) {
    return {
      pmPlans: pmPlans,
      allPmPlans: allPmPlans,
      cancelledPlans: cancelledPlans,
      pmEvents: groupedPmPlans.events,
      aemRows: [],
      aemHeaderIndex: {},
      aemCoverage: [],
      exclusionRules: exclusionRules,
      tfTypeMap: tfTypeMap,
      asOfDate: resolvedAsOfDate,
      loadWarnings: loadWarnings,
      completenessCheck: { ok: true, checkedDays: 0, baseline: 0, threshold: 0, incompleteDays: [] },
      readSourceCount: 0,
      totalSourceCount: 0,
    };
  }

  var readOptions = null;
  var lookbackDays = Math.max(0, Number(_pme_CONFIG.aemSourceLookbackDays || 0));
  if ((loadOptions.mode === "incremental" || loadOptions.mode === "targeted") && lookbackDays > 0) {
    var minPmDate = "";
    pmPlans.forEach(function (plan) {
      var d = _pme_dateKey(plan && plan.pmDate);
      if (/^\d{4}-\d{2}-\d{2}$/.test(d) && (!minPmDate || d < minPmDate)) {
        minPmDate = d;
      }
    });
    if (minPmDate) {
      readOptions = {
        minRequiredDate: _pme_shiftDateKey(minPmDate, -lookbackDays),
        pmPlans: pmPlans,
      };
    }
  }

  var eligibleWorkcenters = _pme_buildEligibleWorkcenters(pmPlans);
  var aem = _pme_readAemSources(eligibleWorkcenters, resolvedAsOfDate, readOptions);
  if (Array.isArray(aem.readWarnings) && aem.readWarnings.length > 0) {
    loadWarnings = loadWarnings.concat(aem.readWarnings);
  }
  var completenessCheck = _pme_checkCurrentMonthCompleteness(aem.currentMonthRowCountByDate, resolvedAsOfDate);

  // 月初月结防呆：若处于关账锁定日前（如 1–5 日），但上月归档尚未切入季度表，跳过所有已达生产记录的滚动重算，避免误降级
  if (loadOptions.mode === "incremental") {
    var openMonths = _pme_getOpenRollingMonths(resolvedAsOfDate);
    if (openMonths.includesPreviousMonth &&
        !_pme_hasPreviousMonthArchiveData(aem.rows, aem.headerIndex, openMonths.previousMonthEnd, aem.maxDateByMonth)) {
      var skippedRollingCount = 0;
      pmPlans = pmPlans.filter(function (plan) {
        if (plan.rollingRecalcOnly) {
          skippedRollingCount++;
          return false;
        }
        return true;
      });
      if (skippedRollingCount > 0) {
        loadWarnings.push(
          "上月(" + openMonths.previousCalendarMonth + ")归档数据尚未完整切入，已暂缓 " +
            skippedRollingCount + " 条已达生产记录的滚动重算",
        );
      }
    }
  }

  return {
    pmPlans: pmPlans,
    allPmPlans: allPmPlans,
    cancelledPlans: cancelledPlans,
    pmEvents: groupedPmPlans.events,
    aemRows: aem.rows,
    aemHeaderIndex: aem.headerIndex,
    aemCoverage: aem.coverage,
    exclusionRules: exclusionRules,
    tfTypeMap: tfTypeMap,
    asOfDate: resolvedAsOfDate,
    loadWarnings: loadWarnings,
    completenessCheck: completenessCheck,
    readSourceCount: aem.readSourceCount,
    totalSourceCount: aem.totalSourceCount,
  };
}

function _pme_writeMasterDataRows(sheet, rows) {
  if (!sheet) throw new Error("Master Data Sheet 不存在");
  _pme_validateMasterDataHeaders(rows[0] || []);
  var width = Math.max(_pme_MASTER_HEADERS.length, (rows[0] || []).length);
  var values = (rows || []).map(function (row) {
    return _pme_rowToWidth(row, width);
  });
  var existingLastRow = typeof sheet.getLastRow === "function" ? sheet.getLastRow() : values.length;
  if (existingLastRow > values.length && typeof sheet.deleteRows === "function") {
    var activeFilter = typeof sheet.getFilter === "function" ? sheet.getFilter() : null;
    if (activeFilter && typeof activeFilter.remove === "function") {
      activeFilter.remove();
    }
    sheet.deleteRows(values.length + 1, existingLastRow - values.length);
  }
  _pme_ensureMasterDataSheetCapacity(sheet, values.length, width);
  _pme_syncArchiveCheckboxValidation(sheet, values.slice(1), 2, _pme_headerIndex(values[0]));
  sheet.getRange(1, 1, values.length, width).setValues(values);
  _pme_syncArchiveCheckboxValidation(sheet, values.slice(1), 2, _pme_headerIndex(values[0]));
  var dataRowCount = values.length - 1;
  if (dataRowCount > 0) {
    sheet.getRange(2, 5, dataRowCount, 2).setNumberFormat("0");
    sheet.getRange(2, 11, dataRowCount, 1).setNumberFormat("0.00%");
  }
}

function _pme_cellValuesEqual(left, right) {
  var leftEmpty = left === null || left === undefined || left === "";
  var rightEmpty = right === null || right === undefined || right === "";
  if (leftEmpty && rightEmpty) return true;
  if (leftEmpty || rightEmpty) return false;

  if (typeof left === "boolean" || typeof right === "boolean") {
    return left === right;
  }

  var leftIsDate = left instanceof Date || Object.prototype.toString.call(left) === "[object Date]";
  var rightIsDate = right instanceof Date || Object.prototype.toString.call(right) === "[object Date]";
  if (leftIsDate || rightIsDate) {
    var leftDate = _pme_dateKey(left);
    var rightDate = _pme_dateKey(right);
    if (/^\d{4}-\d{2}-\d{2}$/.test(leftDate) && /^\d{4}-\d{2}-\d{2}$/.test(rightDate)) {
      return leftDate === rightDate;
    }
    return String(left) === String(right);
  }

  var leftIsNum = typeof left === "number" && Number.isFinite(left);
  var rightIsNum = typeof right === "number" && Number.isFinite(right);
  if (leftIsNum && rightIsNum) {
    return Math.abs(left - right) <= 1e-9;
  }
  if (leftIsNum && typeof right === "string") {
    var rightTrim = right.trim();
    if (/^-?\d+(?:\.\d+)?$/.test(rightTrim) && !/^-?0\d/.test(rightTrim)) {
      return Math.abs(left - Number(rightTrim)) <= 1e-9;
    }
  }
  if (rightIsNum && typeof left === "string") {
    var leftTrim = left.trim();
    if (/^-?\d+(?:\.\d+)?$/.test(leftTrim) && !/^-?0\d/.test(leftTrim)) {
      return Math.abs(Number(leftTrim) - right) <= 1e-9;
    }
  }

  return left === right;
}

function _pme_valuesEqual(left, right) {
  if (Array.isArray(left) && Array.isArray(right)) {
    if (left.length !== right.length) return false;
    for (var i = 0; i < left.length; i++) {
      if (!_pme_cellValuesEqual(left[i], right[i])) return false;
    }
    return true;
  }
  return _pme_cellValuesEqual(left, right);
}

function _pme_rowToWidth(row, width) {
  var values = (row || []).slice(0, width);
  while (values.length < width) values.push("");
  return values;
}

/**
 * 写入 Master Data 前扩展网格，避免新增行列超出工作表尺寸。
 * @param {Object} sheet
 * @param {number} requiredRows
 * @param {number} requiredColumns
 */
function _pme_ensureMasterDataSheetCapacity(sheet, requiredRows, requiredColumns) {
  var maxRows = sheet.getMaxRows();
  var maxColumns = sheet.getMaxColumns();
  var rowCount = Math.max(1, Number(requiredRows) || 1);
  var columnCount = Math.max(1, Number(requiredColumns) || 1);

  if (maxRows < rowCount) {
    sheet.insertRowsAfter(maxRows, rowCount - maxRows);
  }
  if (maxColumns < columnCount) {
    sheet.insertColumnsAfter(maxColumns, columnCount - maxColumns);
  }
}

function _pme_isWeekHeader(value) {
  var normalized = String(value == null ? "" : value).trim().toLowerCase().replace(/\s+/g, "");
  return normalized === "周次" || normalized === "周次/weeknum" || normalized === "weeknum";
}

/**
 * 在 Master Data 末尾确保存在「周次」列，并按保养日期回填全部记录。
 * @param {Array<Array<*>>} rows 含表头行
 * @returns {Array<Array<*>>}
 */
function _pme_populateWeekColumn(rows) {
  if (!Array.isArray(rows) || rows.length === 0) return rows;

  var headers = rows[0] || [];
  var weekColumns = [];
  headers.forEach(function (header, columnIndex) {
    if (_pme_isWeekHeader(header)) weekColumns.push(columnIndex);
  });
  var weekColumn = weekColumns.length > 0 ? weekColumns[0] : undefined;
  if (weekColumn === undefined) {
    weekColumn = headers.length;
    headers.push("周次");
  }

  var headerIndex = _pme_headerIndex(headers);
  var pmDateColumn = headerIndex["保养日期/ PM_Date"];
  if (pmDateColumn === undefined) {
    throw new Error("Master Data 缺少字段: 保养日期/ PM_Date");
  }

  rows.slice(1).forEach(function (row) {
    while (row.length <= weekColumn) row.push("");
    row[weekColumn] = _pme_getIsoWeek(row[pmDateColumn]);
  });
  return rows;
}

/**
 * 构造增量 Master Data 写入计划。现有行按序列号匹配，比较并携带整行字段。
 * @param {Array<Array<*>>} existingRows
 * @param {Array<Array<*>>} mergedRows
 * @returns {{width: number, deleteRows: Array<number>, updateBlocks: Array<Object>, appendRows: Array<Array<*>>, deletedCount: number, updatedCount: number, addedCount: number}}
 */
function _pme_buildIncrementalMasterDataWritePlan(existingRows, mergedRows) {
  var existingData = (existingRows || []).slice(1);
  var mergedData = (mergedRows || []).slice(1);
  var width = Math.max(
    _pme_MASTER_HEADERS.length,
    (existingRows && existingRows[0] || []).length,
    (mergedRows && mergedRows[0] || []).length,
  );
  var queues = {};
  existingData.forEach(function (row, index) {
    var serialNo = String(row && row[0] != null ? row[0] : "").trim();
    var key = serialNo || "__EMPTY_EXISTING_" + index;
    if (!queues[key]) queues[key] = [];
    queues[key].push(index);
  });

  var matched = new Array(existingData.length).fill(false);
  var updates = [];
  var appendRows = [];
  mergedData.forEach(function (row) {
    var serialNo = String(row && row[0] != null ? row[0] : "").trim();
    var key = serialNo;
    var queue = queues[key] || [];
    var existingIndex = queue.shift();
    if (existingIndex === undefined) {
      appendRows.push(_pme_rowToWidth(row, width));
      return;
    }

    matched[existingIndex] = true;
    var currentValues = _pme_rowToWidth(existingData[existingIndex], width);
    var nextValues = _pme_rowToWidth(row, width);
    if (!_pme_valuesEqual(currentValues, nextValues)) {
      updates.push({ originalIndex: existingIndex, values: nextValues });
    }
  });

  var deleteRows = [];
  matched.forEach(function (isMatched, index) {
    if (!isMatched) deleteRows.push(index + 2);
  });

  var updateRecords = updates.map(function (update) {
    var deletedBefore = deleteRows.filter(function (rowNumber) {
      return rowNumber < update.originalIndex + 2;
    }).length;
    return {
      row: update.originalIndex + 2 - deletedBefore,
      values: update.values,
    };
  }).sort(function (left, right) { return left.row - right.row; });

  var updateBlocks = [];
  updateRecords.forEach(function (record) {
    var previous = updateBlocks[updateBlocks.length - 1];
    if (previous && previous.startRow + previous.values.length === record.row) {
      previous.values.push(record.values);
    } else {
      updateBlocks.push({ startRow: record.row, values: [record.values] });
    }
  });

  return {
    width: width,
    deleteRows: deleteRows,
    updateBlocks: updateBlocks,
    appendRows: appendRows,
    deletedCount: deleteRows.length,
    updatedCount: updates.length,
    addedCount: appendRows.length,
  };
}

function _pme_applyMasterDataNumberFormats(sheet, startRow, rowCount) {
  if (!sheet || rowCount <= 0 || typeof sheet.getRange !== "function") return;
  sheet.getRange(startRow, 5, rowCount, 2).setNumberFormat("0");
  sheet.getRange(startRow, 11, rowCount, 1).setNumberFormat("0.00%");
}

function _pme_syncArchiveCheckboxValidation(sheet, rows, startRow, headerIndex) {
  if (!sheet || !Array.isArray(rows) || rows.length === 0) return;
  var exemptColumn = headerIndex[_pme_ARCHIVE_EXEMPT_HEADER];
  if (exemptColumn === undefined) throw new Error("Master Data 缺少字段: " + _pme_ARCHIVE_EXEMPT_HEADER);

  var checkboxValidation = SpreadsheetApp.newDataValidation().requireCheckbox().build();
  var getUsesCheckbox = function (row) {
    var value = row[exemptColumn];
    if (String(value == null ? "" : value).trim() === "NA") return false;
    if (value === true || value === false) return true;
    var text = String(value == null ? "" : value).trim().toLowerCase();
    if (text === "true" || text === "false") return true;
    return null;
  };
  var groupStart = 0;
  var groupUsesCheckbox = getUsesCheckbox(rows[0]);
  var applyGroup = function (startIndex, endIndex, usesCheckbox) {
    var range = sheet.getRange(startRow + startIndex, exemptColumn + 1, endIndex - startIndex + 1, 1);
    if (usesCheckbox) range.setDataValidation(checkboxValidation);
    else range.clearDataValidations();
  };

  for (var index = 1; index <= rows.length; index++) {
    var nextUsesCheckbox = index < rows.length ? getUsesCheckbox(rows[index]) : null;
    if (index === rows.length || nextUsesCheckbox !== groupUsesCheckbox) {
      if (groupUsesCheckbox !== null) applyGroup(groupStart, index - 1, groupUsesCheckbox);
      groupStart = index;
      groupUsesCheckbox = nextUsesCheckbox;
    }
  }
}

/**
 * 增量写入 Master Data：删除排除/取消行，按行身份写入所有 PME 与人工字段。
 * @param {Object} sheet
 * @param {Array<Array<*>>} existingRows
 * @param {Array<Array<*>>} mergedRows
 * @returns {{deletedCount: number, updatedCount: number, addedCount: number}}
 */
function _pme_writeMasterDataIncremental(sheet, existingRows, mergedRows) {
  if (!sheet) throw new Error("Master Data Sheet 不存在");
  _pme_validateMasterDataHeaders((mergedRows || [])[0] || (existingRows || [])[0] || []);
  var plan = _pme_buildIncrementalMasterDataWritePlan(existingRows, mergedRows);
  var existingHeaders = (existingRows || [])[0] || [];
  var mergedHeaders = (mergedRows || [])[0] || [];
  _pme_ensureMasterDataSheetCapacity(sheet, 1, plan.width);
  if (!_pme_valuesEqual(existingHeaders, mergedHeaders)) {
    sheet.getRange(1, 1, 1, plan.width).setValues([_pme_rowToWidth(mergedHeaders, plan.width)]);
  }

  var deleteRows = plan.deleteRows.slice().sort(function (left, right) { return right - left; });
  var deleteStart = null;
  var deleteCount = 0;
  var flushDeleteRange = function () {
    if (deleteStart !== null && typeof sheet.deleteRows === "function") {
      sheet.deleteRows(deleteStart, deleteCount);
    }
    deleteStart = null;
    deleteCount = 0;
  };
  var rowCountBeforeDelete = null;
  if (plan.deletedCount > 0) {
    var activeFilter = typeof sheet.getFilter === "function" ? sheet.getFilter() : null;
    if (activeFilter && typeof activeFilter.remove === "function") {
      activeFilter.remove();
      if (typeof SpreadsheetApp !== "undefined" && typeof SpreadsheetApp.flush === "function") {
        SpreadsheetApp.flush();
      }
    }
    rowCountBeforeDelete = typeof sheet.getLastRow === "function" ? sheet.getLastRow() : null;
  }
  deleteRows.forEach(function (rowNumber) {
    if (deleteStart === null) {
      deleteStart = rowNumber;
      deleteCount = 1;
    } else if (rowNumber === deleteStart - 1) {
      deleteStart = rowNumber;
      deleteCount++;
    } else {
      flushDeleteRange();
      deleteStart = rowNumber;
      deleteCount = 1;
    }
  });
  flushDeleteRange();
  if (plan.deletedCount > 0) {
    if (typeof SpreadsheetApp !== "undefined" && typeof SpreadsheetApp.flush === "function") {
      SpreadsheetApp.flush();
    }
    if (rowCountBeforeDelete !== null && typeof sheet.getLastRow === "function") {
      var rowCountAfterDelete = sheet.getLastRow();
      if (rowCountBeforeDelete - rowCountAfterDelete !== plan.deletedCount) {
        throw new Error(
          "Master Data 增量删行校验失败：预期删除 " + plan.deletedCount +
          " 行，实际减少 " + (rowCountBeforeDelete - rowCountAfterDelete) +
          " 行，已中止写入以防行号错位"
        );
      }
    }
  }

  var requiredRows = (existingRows || []).length - plan.deletedCount + plan.appendRows.length;
  _pme_ensureMasterDataSheetCapacity(sheet, requiredRows, plan.width);

  plan.updateBlocks.forEach(function (block) {
    _pme_syncArchiveCheckboxValidation(sheet, block.values, block.startRow, _pme_headerIndex(mergedRows[0]));
    sheet.getRange(block.startRow, 1, block.values.length, plan.width).setValues(block.values);
    _pme_applyMasterDataNumberFormats(sheet, block.startRow, block.values.length);
  });

  if (plan.appendRows.length > 0) {
    var appendStartRow = (existingRows || []).length - plan.deletedCount + 1;
    _pme_syncArchiveCheckboxValidation(sheet, plan.appendRows, appendStartRow, _pme_headerIndex(mergedRows[0]));
    sheet.getRange(appendStartRow, 1, plan.appendRows.length, plan.width)
      .setValues(plan.appendRows);
    _pme_applyMasterDataNumberFormats(sheet, appendStartRow, plan.appendRows.length);
  }
  _pme_syncArchiveCheckboxValidation(
    sheet,
    (mergedRows || []).slice(1),
    2,
    _pme_headerIndex((mergedRows || [])[0] || []),
  );
  return {
    deletedCount: plan.deletedCount,
    updatedCount: plan.updatedCount,
    addedCount: plan.addedCount,
  };
}

function _pme_buildExcludedSerials(pmPlans, exclusionRules) {
  var excluded = new Set();
  (pmPlans || []).forEach(function (plan) {
    if (_pme_isKpiExcluded(plan, exclusionRules || [])) excluded.add(plan.serialNo);
  });
  return excluded;
}

function _pme_generateCurrentMonths(targetYear, asOfDate) {
  var refKey = _pme_dateKey(asOfDate || _pme_getTodayDateKey());
  var match = refKey.match(/^(\d{4})-(\d{2})-\d{2}$/);
  var currentYear = match ? Number(match[1]) : new Date().getFullYear();
  var currentMonth = match ? Number(match[2]) : (new Date().getMonth() + 1);
  var year = targetYear || currentYear;
  var endMonth = year < currentYear ? 12 : year > currentYear ? 0 : currentMonth;
  var months = [];
  for (var month = 1; month <= endMonth; month++) {
    months.push(String(year) + String(month).padStart(2, "0"));
  }
  return months;
}

function _pme_getExecutionMonths(event, targetYear, asOfDate) {
  if (event && Array.isArray(event.months) && event.months.length > 0) {
    return _pme_normalizeKpiMonths(event.months);
  }
  var extra = [];
  if (event && Array.isArray(event.recalcYearMonths)) extra = extra.concat(event.recalcYearMonths);
  if (event && Array.isArray(event.extraKpiMonths)) extra = extra.concat(event.extraKpiMonths);
  var normalizedExtra = _pme_normalizeKpiMonths(extra);

  var years = new Set();
  if (normalizedExtra.length > 0) {
    normalizedExtra.forEach(function (ym) {
      years.add(Number(ym.slice(0, 4)));
    });
  } else {
    var targetYearSet = _pme_normalizeTargetYears(targetYear);
    if (targetYearSet) {
      targetYearSet.forEach(function (y) { years.add(Number(y)); });
    } else {
      var refKey = _pme_dateKey(asOfDate || _pme_getTodayDateKey());
      years.add(/^\d{4}-/.test(refKey) ? Number(refKey.slice(0, 4)) : new Date().getFullYear());
    }
  }

  // 确保涉及的每个年份都包含完整 01..当月 列表，防止 KPI Summary 的 YTD 列被单月覆写
  var combined = [];
  years.forEach(function (y) {
    combined = combined.concat(_pme_generateCurrentMonths(y, asOfDate));
  });
  combined = combined.concat(normalizedExtra);
  return _pme_normalizeKpiMonths(combined);
}

function _pme_getExecutionYear(event) {
  var requestedYear = event && event.targetYear;
  if (Array.isArray(requestedYear)) {
    var valid = requestedYear.map(function (y) { return Number(y); }).filter(function (y) {
      return /^\d{4}$/.test(String(y));
    });
    if (valid.length > 0) return valid;
  }
  if (/^\d{4}$/.test(String(requestedYear == null ? "" : requestedYear).trim())) {
    return Number(requestedYear);
  }
  if (event && event.asOfDate) {
    var asOfKey = _pme_dateKey(event.asOfDate);
    if (/^\d{4}-/.test(asOfKey)) return Number(asOfKey.slice(0, 4));
  }
  return new Date().getFullYear();
}

function _pme_normalizeTriggerLabel(trigger) {
  var raw = trigger == null ? "" : String(trigger);
  if (raw === "scheduled" || raw === "定时") return "定时";
  if (raw === "manual" || raw === "手动" || raw === "") return "手动";
  return raw;
}

function _pme_writeExecutionLog(status, detail, trigger, functionName) {
  if (typeof writeLog !== "function") return;
  try {
    writeLog(functionName || "executePMECalculation", status, detail, _pme_normalizeTriggerLabel(trigger), "");
  } catch (error) {
    console.warn("PME 写入 Log 失败: " + error.message);
  }
}

function _pme_formatExecutionDuration(durationMs) {
  var milliseconds = Math.max(0, Math.round(Number(durationMs) || 0));
  return "执行时长: " + milliseconds + " ms (" + (milliseconds / 1000).toFixed(2) + " s)";
}

function _pme_formatFlipsSummary(flips) {
  if (!Array.isArray(flips) || flips.length === 0) return "";
  var items = flips.map(function (f) {
    return f.serialNo + "(" + f.from + "→" + f.to + ")";
  });
  return "状态翻转 " + flips.length + " 条[" + items.join(", ") + "]；";
}

/**
 * PME 统一执行器。
 * @param {{triggerType?: string, targetYear?: number, months?: Array<string>, asOfDate?: string, dryRun?: boolean, selectedSerials?: Array<string>, recalcYearMonths?: Array<string>, functionName?: string}=} event
 * @param {string} mode full、incremental 或 targeted
 * @returns {Object}
 */
function _pme_runCalculation(event, mode) {
  var trigger = _pme_normalizeTriggerLabel(event && event.triggerType ? String(event.triggerType) : "manual");
  var startedAt = new Date().getTime();
  var executionMode = mode === "incremental" ? "incremental" : mode === "targeted" ? "targeted" : "full";
  var dryRun = Boolean((event && event.dryRun !== undefined) ? event.dryRun : _pme_CONFIG.dryRun);
  var functionName = (event && event.functionName) ||
    (executionMode === "incremental"
      ? "executePMEIncrementalCalculation"
      : executionMode === "targeted"
        ? "executePMETargetedRecalculation"
        : "executePMECalculation");
  var modeLabel = executionMode === "incremental" ? "增量" : executionMode === "targeted" ? "定向重算" : "全量";
  var executionLock = LockService.getScriptLock();
  if (!executionLock.tryLock(30000)) {
    var lockError = new Error("无法取得 PME Master Data 共享锁；归档或其他 PME 计算正在运行");
    _pme_writeExecutionLog("失败", lockError.message, trigger, functionName);
    throw lockError;
  }
  try {
    var targetYear = _pme_getExecutionYear(event);
    var asOfDate = event && event.asOfDate ? _pme_dateKey(event.asOfDate) : undefined;
    var mainSpreadsheet = SpreadsheetApp.openById(_pme_CONFIG.mainSpreadsheetId);
    var masterDataSheet = mainSpreadsheet.getSheetByName(_pme_CONFIG.masterDataSheetName);
    var kpiSummarySheet = mainSpreadsheet.getSheetByName(_pme_CONFIG.kpiSummarySheetName);
    if (!masterDataSheet) throw new Error("Master Data Sheet 不存在");
    if (!kpiSummarySheet) throw new Error("KPI Summary Sheet 不存在");

    var existingRows = _pme_readSheetRows(masterDataSheet);
    var source = _pme_loadSourceData(targetYear, asOfDate, {
      mode: executionMode,
      existingRows: existingRows,
      selectedSerials: event && event.selectedSerials,
      recalcYearMonths: event && event.recalcYearMonths,
    });

    // 当前月 AEM 逐日完整性熔断：防同步残缺导致误清空未达144记录或产生假翻转
    var completeness = source && source.completenessCheck;
    if (completeness && !completeness.ok && !(event && event.ignoreCompletenessCheck)) {
      var openSet = _pme_getOpenRollingMonths(source.asOfDate).all;
      var affectsCurrentMonth = executionMode !== "targeted" || (source.pmPlans || []).some(function (plan) {
        var ym = _pme_getYearMonth(plan && plan.pmDate);
        return ym && openSet.has(ym);
      });
      if (affectsCurrentMonth) {
        var badDesc = completeness.incompleteDays.map(function (d) {
          return d.date + "(" + d.count + "行)";
        }).join(", ");
        var abortMessage = "AEM 当前月 SourceData 存在日期残缺（基准约 " + completeness.baseline +
          " 行/日，阈值 " + completeness.threshold + " 行/日）：" + badDesc +
          "；疑似同步未完成，已中止本次写入以防误覆盖";
        _pme_writeExecutionLog(
          dryRun ? "试跑告警" : "告警",
          (dryRun ? "[DRY_RUN] " : "") + "模式 " + modeLabel + "；" + abortMessage + "；" +
            _pme_formatExecutionDuration(new Date().getTime() - startedAt),
          trigger,
          functionName,
        );
        return {
          aborted: true,
          abortReason: "incomplete_current_month_aem",
          abortMessage: abortMessage,
          dryRun: dryRun,
          trigger: trigger,
          planCount: source.pmPlans.length,
          calculatedCount: 0,
          warningCount: 1,
          warnings: [abortMessage],
          incompleteDays: completeness.incompleteDays,
          deferredSerials: [],
          flips: [],
          writeStats: { deletedCount: 0, updatedCount: 0, addedCount: 0 },
        };
      }
    }

    var calculatedRows = _pme_calculateMasterRows(source);
    var upsertWarnings = (calculatedRows.warnings || []).slice();
    var mergedRows = _pme_upsertMasterData(
      existingRows,
      calculatedRows,
      source.allPmPlans || source.pmPlans,
      targetYear,
      calculatedRows.unmatchedPlanSerials,
      source.exclusionRules,
      {
        mode: executionMode,
        cancelledPlans: source.cancelledPlans,
        warnings: upsertWarnings,
      },
    );
    mergedRows = _pme_populateWeekColumn(mergedRows);
    var months = _pme_getExecutionMonths(event, targetYear, asOfDate);
    var excludedSerials = _pme_buildExcludedSerials(source.allPmPlans || source.pmPlans, source.exclusionRules);
    var flips = _pme_detectPerformanceFlips(existingRows, mergedRows);
    var writePlan = _pme_buildIncrementalMasterDataWritePlan(existingRows, mergedRows);
    var masterDataHeaderChanged = !_pme_valuesEqual(existingRows[0] || [], mergedRows[0] || []);

    var flipSummary = _pme_formatFlipsSummary(flips);
    var deferSummary = (calculatedRows.deferredSerials && calculatedRows.deferredSerials.length > 0)
      ? "零产出暂缓 " + calculatedRows.deferredSerials.length + " 条[" + calculatedRows.deferredSerials.join(", ") + "]；"
      : "";

    if (dryRun) {
      var dryResult = {
        dryRun: true,
        trigger: trigger,
        planCount: source.pmPlans.length,
        calculatedCount: calculatedRows.length,
        warningCount: upsertWarnings.length,
        warnings: upsertWarnings,
        deferredSerials: calculatedRows.deferredSerials || [],
        flips: flips,
        plannedChanges: {
          addedCount: writePlan.addedCount,
          updatedCount: writePlan.updatedCount,
          deletedCount: writePlan.deletedCount,
        },
        months: months,
      };
      var sourceStatText = source.totalSourceCount
        ? "读取 AEM 来源 " + source.readSourceCount + "/" + source.totalSourceCount + " 个(" +
          Math.max(0, (source.aemRows || []).length - 1) + "行)；"
        : "";
      _pme_writeExecutionLog(
        "试跑成功",
        "[DRY_RUN] 模式 " + modeLabel + "；未写入表格；计划 " + dryResult.planCount +
          " 条，计算 " + dryResult.calculatedCount + " 条，告警 " + dryResult.warningCount + " 条；" +
          sourceStatText +
          "拟新增 " + writePlan.addedCount + " 条，拟更新 " + writePlan.updatedCount +
          " 条，拟删除 " + writePlan.deletedCount + " 条；" +
          flipSummary + deferSummary +
          _pme_formatExecutionDuration(new Date().getTime() - startedAt),
        trigger,
        functionName,
      );
      return dryResult;
    }

    var writeStats = { deletedCount: 0, updatedCount: 0, addedCount: 0 };
    if (executionMode === "incremental" || executionMode === "targeted") {
      if (executionMode === "incremental" &&
          writePlan.deletedCount === 0 && writePlan.updatedCount === 0 &&
          writePlan.addedCount === 0 && !masterDataHeaderChanged) {
        _pme_syncArchiveCheckboxValidation(
          masterDataSheet,
          mergedRows.slice(1),
          2,
          _pme_headerIndex(mergedRows[0] || []),
        );
        var noOpResult = {
          trigger: trigger,
          planCount: source.pmPlans.length,
          calculatedCount: calculatedRows.length,
          warningCount: upsertWarnings.length,
          warnings: upsertWarnings,
          deferredSerials: calculatedRows.deferredSerials || [],
          flips: flips,
          writeStats: writeStats,
          months: months,
        };
        _pme_writeExecutionLog(
          "成功",
          "模式 " + modeLabel + "；无待写入变化，跳过后续写入；候选计划 " + source.pmPlans.length +
            " 条，跳过计划 " + Math.max(0, source.allPmPlans.length - source.pmPlans.length) +
            " 条，AEM读取 " + Math.max(0, (source.aemRows || []).length - 1) + " 行；" +
            deferSummary +
            _pme_formatExecutionDuration(new Date().getTime() - startedAt),
          trigger,
          functionName,
        );
        return noOpResult;
      }
      writeStats = _pme_writeMasterDataIncremental(masterDataSheet, existingRows, mergedRows);
    } else {
      _pme_writeMasterDataRows(masterDataSheet, mergedRows);
    }

    _pme_highlightPerformanceFlips(masterDataSheet, flips);

    var summary = _pme_calculateKpiSummary(
      mergedRows.slice(1),
      months,
      excludedSerials,
      calculatedRows.kpiEvents,
      source.allPmPlans || source.pmPlans,
    );

    _pme_writeKpiSummary(summary, months, kpiSummarySheet);

    var result = {
      trigger: trigger,
      planCount: source.pmPlans.length,
      calculatedCount: calculatedRows.length,
      warningCount: upsertWarnings.length,
      warnings: upsertWarnings,
      deferredSerials: calculatedRows.deferredSerials || [],
      flips: flips,
      writeStats: writeStats,
      months: months,
    };
    var writeDetail = (executionMode === "incremental" || executionMode === "targeted")
      ? "新增 " + writeStats.addedCount + " 条，更新 " + writeStats.updatedCount + " 条，删除 " + writeStats.deletedCount + " 条；"
      : "Master Data 全量写回；";
    _pme_writeExecutionLog(
      "成功",
      "模式 " + modeLabel + "；计划 " + result.planCount +
        " 条，计算 " + result.calculatedCount + " 条，告警 " + result.warningCount + " 条；" +
        "跳过 " + Math.max(0, (source.allPmPlans || source.pmPlans).length - source.pmPlans.length) +
        " 条，AEM读取 " + Math.max(0, (source.aemRows || []).length - 1) + " 行，" +
        writeDetail + flipSummary + deferSummary +
        _pme_formatExecutionDuration(new Date().getTime() - startedAt),
      trigger,
      functionName,
    );
    return result;
  } catch (error) {
    _pme_writeExecutionLog(
      "失败",
      error.message + "；" + _pme_formatExecutionDuration(new Date().getTime() - startedAt),
      trigger,
      functionName,
    );
    throw error;
  } finally {
    executionLock.releaseLock();
  }
}

/**
 * PME 全量入口：保留用于初始化、逻辑变更后的重算和异常恢复。
 * @param {{triggerType?: string}=} event
 */
function executePMECalculation(event) {
  return _pme_runCalculation(event, "full");
}

/**
 * PME 增量入口：日常定时运行，更新新增、未达144、未匹配记录，并对未关账月份已达生产记录滚动重算。
 * @param {{triggerType?: string}=} event
 */
function executePMEIncrementalCalculation(event) {
  return _pme_runCalculation(event, "incremental");
}

/**
 * PME 增量试跑入口（只算不写）：用于上线前在日志中核对拟变更记录，不会修改任何单元格。
 * @param {{triggerType?: string, asOfDate?: string}=} event
 */
function executePMEIncrementalDryRun(event) {
  var opts = {};
  if (event && typeof event === "object") {
    Object.keys(event).forEach(function (k) { opts[k] = event[k]; });
  }
  opts.dryRun = true;
  opts.functionName = "executePMEIncrementalDryRun";
  return _pme_runCalculation(opts, "incremental");
}

function _pme_formatManualRecalcAlert(title, res) {
  if (res && res.aborted) {
    return "已中止重算（未写入表格）：\n" + String(res.abortMessage || res.abortReason || "数据源校验未通过");
  }
  var counts = res && res.dryRun ? res.plannedChanges : res && res.writeStats;
  var prefix = res && res.dryRun ? "[试跑模式，未写入] " : "";
  var msg = prefix + title + "：\n" +
    "- 匹配计划：" + (res ? res.planCount : 0) + " 条\n" +
    "- " + (res && res.dryRun ? "拟更新行数" : "更新行数") + "：" + (counts ? counts.updatedCount : 0) + " 条\n" +
    "- 状态翻转：" + (res && res.flips ? res.flips.length : 0) + " 条";
  if (res && res.flips && res.flips.length > 0) {
    msg += "\n" + res.flips.map(function (f) { return "  · " + f.serialNo + ": " + f.from + " → " + f.to; }).join("\n");
  }
  if (res && res.deferredSerials && res.deferredSerials.length > 0) {
    msg += "\n- 零产出暂缓：" + res.deferredSerials.join(", ");
  }
  return msg;
}

/**
 * 方案 C 手工兜底入口 1：按输入的序列号（支持单个或多个，逗号/空格/换行分隔）精准重算 PME，
 * 保护人工列并同步 KPI Summary。适用于独立脚本（ScheduledTask）的「专项菜单」调用。
 */
function executePMERecalculateSerials() {
  var ui = SpreadsheetApp.getUi();
  var prompt = ui.prompt(
    "按序列号重算 PME",
    "请输入要重算的序列号/ Serial No.（多个用逗号、空格或换行分隔，例如 2026-10-29T1GR0313）：",
    ui.ButtonSet.OK_CANCEL,
  );
  if (prompt.getSelectedButton() !== ui.Button.OK) return null;

  var rawText = String(prompt.getResponseText() || "").trim();
  var serials = Array.from(new Set(rawText.split(/[\s,，;；]+/).map(function (s) {
    return s.trim();
  }).filter(Boolean)));
  if (serials.length === 0) {
    ui.alert("未输入有效的序列号。");
    return null;
  }

  var years = new Set();
  var yearMonths = new Set();
  var invalid = [];
  serials.forEach(function (serial) {
    var m = serial.match(/^(\d{4}-\d{2}-\d{2})/);
    if (!m) {
      invalid.push(serial);
      return;
    }
    var pmDate = m[1];
    years.add(Number(pmDate.slice(0, 4)));
    var ym = _pme_getYearMonth(pmDate);
    if (/^\d{6}$/.test(ym)) yearMonths.add(ym);
  });
  if (invalid.length > 0) {
    ui.alert("以下序列号格式不正确（应以 YYYY-MM-DD 开头，如 2026-10-29T1GR0313）：\n" + invalid.join(", "));
    return null;
  }

  var targetYears = years.size > 0 ? Array.from(years) : [new Date().getFullYear()];
  var res = _pme_runCalculation({
    triggerType: "manual",
    targetYear: targetYears.length === 1 ? targetYears[0] : targetYears,
    selectedSerials: serials,
    extraKpiMonths: Array.from(yearMonths),
    functionName: "executePMERecalculateSerials",
  }, "targeted");

  ui.alert(_pme_formatManualRecalcAlert("指定序列号重算完成", res));
  return res;
}

/**
 * 方案 C 手工兜底入口 1（兼容入口）：若当前激活表为 Master Data，则直接重算选中行；
 * 若在独立配置表（ScheduledTask「专项菜单」）中调用，则自动弹窗按序列号输入重算。
 */
function executePMERecalculateSelectedRows() {
  var ui = SpreadsheetApp.getUi();
  var activeSheet = null;
  try {
    activeSheet = SpreadsheetApp.getActiveSheet();
  } catch (e) {
    activeSheet = null;
  }
  if (!activeSheet || activeSheet.getName() !== _pme_CONFIG.masterDataSheetName) {
    return executePMERecalculateSerials();
  }

  var range = activeSheet.getActiveRange();
  if (!range) {
    ui.alert("未检测到选中单元格。");
    return null;
  }
  var startRow = Math.max(2, range.getRow());
  var endRow = range.getLastRow();
  if (endRow < 2) {
    ui.alert("请选中第 2 行及以下的数据行（不能只选表头）。");
    return null;
  }

  var rowValues = activeSheet.getRange(startRow, 1, endRow - startRow + 1, 12).getValues();
  var serials = [];
  var years = new Set();
  var yearMonths = new Set();
  rowValues.forEach(function (r) {
    var serial = String(r[0] == null ? "" : r[0]).trim();
    var pmDate = _pme_dateKey(r[2]);
    var ym = String(r[11] == null ? "" : r[11]).trim();
    if (serial) serials.push(serial);
    if (/^\d{4}-/.test(pmDate)) years.add(Number(pmDate.slice(0, 4)));
    if (/^\d{6}$/.test(ym)) yearMonths.add(ym);
  });

  if (serials.length === 0) {
    ui.alert("选中行中没有有效的序列号。");
    return null;
  }

  var targetYears = years.size > 0 ? Array.from(years) : [new Date().getFullYear()];
  var res = _pme_runCalculation({
    triggerType: "manual",
    targetYear: targetYears.length === 1 ? targetYears[0] : targetYears,
    selectedSerials: serials,
    extraKpiMonths: Array.from(yearMonths),
    functionName: "executePMERecalculateSelectedRows",
  }, "targeted");

  ui.alert(_pme_formatManualRecalcAlert("选中行重算完成", res));
  return res;
}

/**
 * 方案 C 手工兜底入口 2：按输入的保养月份 YearMonth（格式 YYYYMM，如 202611）重算该月全部记录。
 * 可直接配置到「菜单设置」页供人工调用。
 */
function executePMERecalculateMonth() {
  var ui = SpreadsheetApp.getUi();
  var prompt = ui.prompt(
    "按保养月份重算 PME",
    "请输入要重算的保养月份 YearMonth（6位数字，例如 202611）：",
    ui.ButtonSet.OK_CANCEL,
  );
  if (prompt.getSelectedButton() !== ui.Button.OK) return null;

  var ym = String(prompt.getResponseText() || "").trim();
  if (!/^\d{6}$/.test(ym)) {
    ui.alert("格式不正确，请输入 6 位数字月份（例如 202611）。");
    return null;
  }

  var ymYear = Number(ym.slice(0, 4));
  var ymMonth = Number(ym.slice(4, 6));
  if (ymMonth < 1 || ymMonth > 12) {
    ui.alert("月份数值无效，请输入 01–12 之间的月份（例如 202611）。");
    return null;
  }
  // 01 月按 20 日切点包含上年 12/21–12/31 保养计划，需同时纳入上年与当年计划
  var targetYear = ymMonth === 1 ? [ymYear - 1, ymYear] : ymYear;
  var res = _pme_runCalculation({
    triggerType: "manual",
    targetYear: targetYear,
    recalcYearMonths: [ym],
    functionName: "executePMERecalculateMonth",
  }, "targeted");

  ui.alert(_pme_formatManualRecalcAlert("月份 " + ym + " 重算完成", res));
  return res;
}
