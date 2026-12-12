// V20261212.01 — 周期低下限 RCA 响应超期自动催办提醒
// 入口：sendCycleLowLimitOverdueReminder（每日 08:30 定时 or 手动）
// 试跑：sendCycleLowLimitOverdueReminderDryRun（只扫描汇总与写 Log，不发送邮件）
// 逻辑：读取《班组QA记录表》《EDS_Closeloop》《EDS_Config》及 userID 权限表，
//       筛选 Status = 待处理 且自然日响应超期（> ResponseOverdueDays，默认 3 天）的记录，
//       按责任人聚合发送 HTML 催办邮件（未指派按车间默认路由，超期即抄送审核人）。

const CLL_OVERDUE_FUNC_NAME = "sendCycleLowLimitOverdueReminder";
const CLL_OVERDUE_DRYRUN_FUNC_NAME = "sendCycleLowLimitOverdueReminderDryRun";

const CLL_OVERDUE_CONFIG = {
  DATA_SS_ID: "12cIXDb8HXrjnnohakO61Jwg0y7JliaLknX3awkFiYVA",
  QA_SHEET_NAME: "班组QA记录表",
  CLOSELOOP_SHEET_NAME: "EDS_Closeloop",
  CONFIG_SHEET_NAME: "EDS_Config",
  PERMISSION_SS_ID: typeof PERMISSION_SPREADSHEET_ID !== "undefined"
    ? PERMISSION_SPREADSHEET_ID
    : "1F7G3WOY5xM4fEYZ1s5RKulY4kJhqCZ9HefthmiVkraM",
  PERMISSION_SHEET_NAME: typeof PERMISSION_SHEET_NAME !== "undefined"
    ? PERMISSION_SHEET_NAME
    : "userID",
  EDS_WEB_APP_URL: "https://script.google.com/a/colpal.com/macros/s/AKfycbyaQjG5yFGYxU825DrODhSLl2bdfbYKpqAH4qOIzKoTJ4b-5qU/exec",
  DEFAULT_RESPONSE_OVERDUE_DAYS: 3,
  DEFAULT_REVIEWER_EMAILS: ["kelland_zhao@colpal.com"],
  DEFAULT_WORKSHOP_OWNERS: {
    TB1: { name: "季勇", email: "yong_ji@colpal.com" },
    TB2: { name: "卢少辉", email: "andy_lu@colpal.com" }
  },
  SENDER_NAME: "周期低下限超期提醒系统"
};

// ==================== 纯辅助函数（支持 Node vm 单测） ====================

function _cll_normalizeHeader_(h) {
  return String(h || "").replace(/\r\n?/g, "\n").replace(/\s+/g, "").trim();
}

function _cll_buildHeaderMap_(headers) {
  var map = Object.create(null);
  (headers || []).forEach(function (h, idx) {
    var exact = String(h || "").replace(/\r\n?/g, "\n").trim();
    var norm = _cll_normalizeHeader_(h);
    if (exact && map[exact] === undefined) map[exact] = idx;
    if (norm && map[norm] === undefined) map[norm] = idx;
  });
  return map;
}

function _cll_getField_(row, headerMap, candidates) {
  for (var i = 0; i < candidates.length; i++) {
    var key = candidates[i];
    var idx = headerMap[key];
    if (idx === undefined) idx = headerMap[_cll_normalizeHeader_(key)];
    if (idx !== undefined) return row[idx] == null ? "" : String(row[idx]).trim();
  }
  return "";
}

function _cll_parse20MoldMinActual_(actualStr) {
  var nums = String(actualStr || "")
    .split(/[,，\s]+/)
    .map(function (s) { return s.trim(); })
    .filter(function (s) { return s !== ""; })
    .map(function (s) { return Number(s); })
    .filter(function (n) { return !isNaN(n) && isFinite(n); });
  return nums.length ? Math.min.apply(null, nums) : null;
}

function _cll_parseYmdUtcMs_(ymd) {
  var m = String(ymd || "").trim().match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
  if (!m) return null;
  var year = Number(m[1]);
  var month = Number(m[2]);
  var day = Number(m[3]);
  if (month < 1 || month > 12 || day < 1 || day > 31) return null;
  return Date.UTC(year, month - 1, day);
}

function _cll_computeResponseOverdue_(alarmDateStr, status, todayYmd, responseOverdueDays) {
  var threshold = CLL_OVERDUE_CONFIG.DEFAULT_RESPONSE_OVERDUE_DAYS;
  if (responseOverdueDays !== "" && responseOverdueDays !== null && responseOverdueDays !== undefined) {
    var parsedThreshold = Number(responseOverdueDays);
    if (!isNaN(parsedThreshold) && isFinite(parsedThreshold) && parsedThreshold >= 0) {
      threshold = parsedThreshold;
    }
  }

  var todayMs = _cll_parseYmdUtcMs_(todayYmd);
  var alarmMs = _cll_parseYmdUtcMs_(alarmDateStr);
  var daysSinceAlarm = (todayMs !== null && alarmMs !== null)
    ? Math.floor((todayMs - alarmMs) / 86400000)
    : null;

  var st = String(status || "").trim() || "待处理";
  var responseOverdue = (st === "待处理" && daysSinceAlarm !== null && daysSinceAlarm > threshold);

  return {
    responseOverdue: responseOverdue,
    daysSinceAlarm: daysSinceAlarm,
    threshold: threshold,
    status: st
  };
}

function _cll_stripDisplayEmail_(val) {
  return String(val || "").replace(/\s*【[^】]*】\s*$/, "").trim();
}

function _cll_cloneDefaultWorkshopOwners_() {
  var out = Object.create(null);
  var src = CLL_OVERDUE_CONFIG.DEFAULT_WORKSHOP_OWNERS;
  Object.keys(src).forEach(function (k) {
    out[k] = { name: src[k].name, email: String(src[k].email || "").trim().toLowerCase() };
  });
  return out;
}

function _cll_parseConfigRows_(values) {
  var cfg = {
    reviewerEmails: CLL_OVERDUE_CONFIG.DEFAULT_REVIEWER_EMAILS.slice(),
    responseOverdueDays: CLL_OVERDUE_CONFIG.DEFAULT_RESPONSE_OVERDUE_DAYS,
    workshopDefaultOwners: _cll_cloneDefaultWorkshopOwners_()
  };
  if (!Array.isArray(values) || values.length < 2) return cfg;

  var kv = Object.create(null);
  for (var i = 1; i < values.length; i++) {
    var k = String((values[i] && values[i][0]) || "").trim();
    var v = String((values[i] && values[i][1]) || "").trim();
    if (k) kv[k] = v;
  }

  if (kv.ReviewerEmails) {
    var emails = [];
    var seen = Object.create(null);
    kv.ReviewerEmails.split(/[,;，；\s]+/).forEach(function (raw) {
      var em = String(raw || "").trim().toLowerCase();
      if (em && em.indexOf("@") !== -1 && !seen[em]) {
        seen[em] = true;
        emails.push(em);
      }
    });
    if (emails.length > 0) cfg.reviewerEmails = emails;
  }

  if (kv.ResponseOverdueDays !== undefined && kv.ResponseOverdueDays !== "") {
    var num = Number(kv.ResponseOverdueDays);
    if (!isNaN(num) && isFinite(num) && num >= 0) {
      cfg.responseOverdueDays = num;
    }
  }

  if (kv.WorkshopDefaultOwners) {
    kv.WorkshopDefaultOwners.split(/[,;，；]+/).forEach(function (entry) {
      var text = String(entry || "").trim();
      if (!text) return;
      var sepIdx = text.search(/[:：]/);
      if (sepIdx <= 0) return;
      var wsKey = text.slice(0, sepIdx).trim().toUpperCase();
      var target = text.slice(sepIdx + 1).trim();
      if (!wsKey || !target) return;

      var email = "";
      var bracketMatch = target.match(/【([^】]+)】/);
      if (bracketMatch && bracketMatch[1].indexOf("@") !== -1) {
        email = bracketMatch[1].trim().toLowerCase();
      } else if (target.indexOf("@") !== -1) {
        email = target.toLowerCase();
      }
      if (!email) return;

      var name = _cll_stripDisplayEmail_(target);
      if (!name || name.indexOf("@") !== -1) {
        name = (cfg.workshopDefaultOwners[wsKey] && cfg.workshopDefaultOwners[wsKey].name) || wsKey;
      }
      cfg.workshopDefaultOwners[wsKey] = { name: name, email: email };
    });
  }

  return cfg;
}

function _cll_buildNameToEmailMap_(values) {
  var map = Object.create(null);
  if (!Array.isArray(values)) return map;
  for (var i = 2; i < values.length; i++) {
    var row = values[i] || [];
    var name = String(row[1] || "").trim();
    var email = String(row[9] || "").trim().toLowerCase();
    if (!name || !email || email.indexOf("@") === -1) continue;
    if (!map[name]) {
      map[name] = email;
    }
  }
  return map;
}

function _cll_resolveEmailFromOwner_(ownerStr, nameToEmailMap) {
  var raw = String(ownerStr || "").trim();
  if (!raw) return "";
  var bracketMatch = raw.match(/【([^】]+)】/);
  if (bracketMatch && bracketMatch[1].indexOf("@") !== -1) {
    return bracketMatch[1].trim().toLowerCase();
  }
  if (raw.indexOf("@") !== -1) return raw.toLowerCase();

  var cleanName = _cll_stripDisplayEmail_(raw);
  if (nameToEmailMap && cleanName && nameToEmailMap[cleanName]) {
    return String(nameToEmailMap[cleanName]).trim().toLowerCase();
  }
  return "";
}

function _cll_readQARowsFromValues_(values) {
  if (!Array.isArray(values) || values.length < 2) return [];
  var hMap = _cll_buildHeaderMap_(values[0]);
  var rows = [];
  for (var i = 1; i < values.length; i++) {
    var r = values[i] || [];
    var alarmId = _cll_getField_(r, hMap, ["报警编号"]);
    if (!alarmId) continue;
    var actualStr = _cll_getField_(r, hMap, ["实际值"]);
    rows.push({
      alarmId: alarmId,
      workshop: _cll_getField_(r, hMap, ["车间"]),
      shift: _cll_getField_(r, hMap, ["班次"]),
      date: _cll_getField_(r, hMap, ["日期"]),
      alarmTime: _cll_getField_(r, hMap, ["报警时间"]),
      productName: _cll_getField_(r, hMap, ["产品名称"]),
      sku: _cll_getField_(r, hMap, ["SKU"]),
      machineNo: _cll_getField_(r, hMap, ["机台号"]),
      standardVal: _cll_getField_(r, hMap, ["标准值"]),
      minActual: _cll_parse20MoldMinActual_(actualStr),
      qaDisposition: _cll_getField_(r, hMap, ["处置"]),
      follower: _cll_getField_(r, hMap, ["跟进人"]),
      isStopped: _cll_getField_(r, hMap, ["是否停机"]),
      freezeReason: _cll_getField_(r, hMap, ["冻结原因"])
    });
  }
  return rows;
}

function _cll_readCloseloopMapFromValues_(values) {
  var map = Object.create(null);
  if (!Array.isArray(values) || values.length < 2) return map;
  var hMap = _cll_buildHeaderMap_(values[0]);
  for (var i = 1; i < values.length; i++) {
    var r = values[i] || [];
    var alarmId = _cll_getField_(r, hMap, ["AlarmID"]);
    if (!alarmId) continue;
    map[alarmId] = {
      AlarmID: alarmId,
      Status: _cll_getField_(r, hMap, ["Status"]),
      Owner: _cll_getField_(r, hMap, ["Owner"]),
      RR: _cll_getField_(r, hMap, ["RR"]),
      RCACategory: _cll_getField_(r, hMap, ["RCACategory"]),
      RejectReason: _cll_getField_(r, hMap, ["RejectReason"])
    };
  }
  return map;
}

function _cll_collectAndGroupOverdue_(qaRows, closeloopMap, config, nameToEmailMap, todayYmd) {
  var cfg = config || {
    reviewerEmails: CLL_OVERDUE_CONFIG.DEFAULT_REVIEWER_EMAILS.slice(),
    responseOverdueDays: CLL_OVERDUE_CONFIG.DEFAULT_RESPONSE_OVERDUE_DAYS,
    workshopDefaultOwners: _cll_cloneDefaultWorkshopOwners_()
  };
  var reviewerEmails = Array.isArray(cfg.reviewerEmails) && cfg.reviewerEmails.length > 0
    ? cfg.reviewerEmails
    : CLL_OVERDUE_CONFIG.DEFAULT_REVIEWER_EMAILS.slice();
  var primaryReviewer = String(reviewerEmails[0] || CLL_OVERDUE_CONFIG.DEFAULT_REVIEWER_EMAILS[0]).trim().toLowerCase();

  var groupsByEmail = Object.create(null);
  var totalOverdue = 0;
  var scrapTotal = 0;

  (qaRows || []).forEach(function (qa) {
    var cl = (closeloopMap && closeloopMap[qa.alarmId]) || {};
    var status = cl.Status || "待处理";
    var overdue = _cll_computeResponseOverdue_(qa.date, status, todayYmd, cfg.responseOverdueDays);
    if (!overdue.responseOverdue) return;

    totalOverdue += 1;
    var isScrap = String(qa.qaDisposition || "").trim() === "报废";
    if (isScrap) scrapTotal += 1;

    var rawOwner = String(cl.Owner || "").trim();
    var toEmail = "";
    var recipientName = "";
    var routeType = "";
    var routeLabel = "";

    if (rawOwner) {
      var resolvedEmail = _cll_resolveEmailFromOwner_(rawOwner, nameToEmailMap);
      var ownerDisplayName = _cll_stripDisplayEmail_(rawOwner) || rawOwner;
      if (resolvedEmail) {
        toEmail = resolvedEmail;
        recipientName = ownerDisplayName;
        routeType = "assigned";
        routeLabel = "已指派责任人";
      } else {
        toEmail = primaryReviewer;
        recipientName = "审核人";
        routeType = "reviewer_fallback";
        routeLabel = "责任人邮箱未匹配(" + ownerDisplayName + ")";
      }
    } else {
      var wsKey = String(qa.workshop || "").trim().toUpperCase();
      var wsOwner = cfg.workshopDefaultOwners && cfg.workshopDefaultOwners[wsKey];
      if (wsOwner && wsOwner.email) {
        toEmail = String(wsOwner.email).trim().toLowerCase();
        recipientName = wsOwner.name || wsKey;
        routeType = "workshop_default";
        routeLabel = "待指派 · 按车间(" + wsKey + ")默认路由";
      } else {
        toEmail = primaryReviewer;
        recipientName = "审核人";
        routeType = "reviewer_fallback";
        routeLabel = "未指派且车间(" + (wsKey || "-") + ")未配置默认责任人";
      }
    }

    if (!groupsByEmail[toEmail]) {
      var ccEmails = [];
      var ccSeen = Object.create(null);
      reviewerEmails.forEach(function (em) {
        var low = String(em || "").trim().toLowerCase();
        if (low && low !== toEmail && !ccSeen[low]) {
          ccSeen[low] = true;
          ccEmails.push(low);
        }
      });
      groupsByEmail[toEmail] = {
        toEmail: toEmail,
        recipientName: recipientName,
        ccEmails: ccEmails,
        items: [],
        scrapCount: 0,
        maxOverdueDays: 0
      };
    }

    var group = groupsByEmail[toEmail];
    if (isScrap) group.scrapCount += 1;
    if (overdue.daysSinceAlarm > group.maxOverdueDays) {
      group.maxOverdueDays = overdue.daysSinceAlarm;
    }

    group.items.push({
      alarmId: qa.alarmId,
      date: qa.date || "",
      shift: qa.shift || "",
      alarmTime: qa.alarmTime || "",
      workshop: qa.workshop || "",
      machineNo: qa.machineNo || "",
      sku: qa.sku || "",
      productName: qa.productName || "",
      standardVal: qa.standardVal || "",
      minActual: qa.minActual,
      qaDisposition: qa.qaDisposition || "",
      isScrap: isScrap,
      daysSinceAlarm: overdue.daysSinceAlarm,
      ownerRaw: rawOwner,
      routeType: routeType,
      routeLabel: routeLabel,
      rejectReason: cl.RejectReason || "",
      deepLink: CLL_OVERDUE_CONFIG.EDS_WEB_APP_URL + "?v=CycleLowLimitCloseloop&alarmId=" + encodeURIComponent(qa.alarmId)
    });
  });

  var groups = Object.keys(groupsByEmail).map(function (em) {
    var g = groupsByEmail[em];
    g.items.sort(function (a, b) {
      if (a.isScrap !== b.isScrap) return a.isScrap ? -1 : 1;
      if (b.daysSinceAlarm !== a.daysSinceAlarm) return b.daysSinceAlarm - a.daysSinceAlarm;
      var da = String(a.date || "");
      var db = String(b.date || "");
      if (da !== db) return da.localeCompare(db);
      return String(a.alarmId || "").localeCompare(String(b.alarmId || ""));
    });
    return g;
  });

  groups.sort(function (a, b) {
    if (b.scrapCount !== a.scrapCount) return b.scrapCount - a.scrapCount;
    if (b.maxOverdueDays !== a.maxOverdueDays) return b.maxOverdueDays - a.maxOverdueDays;
    return a.toEmail.localeCompare(b.toEmail);
  });

  return {
    totalOverdue: totalOverdue,
    scrapTotal: scrapTotal,
    threshold: cfg.responseOverdueDays,
    todayYmd: todayYmd,
    groups: groups
  };
}

function _cll_escapeHtml_(str) {
  return String(str == null ? "" : str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function _cll_buildOverdueEmailHtml_(group, meta) {
  var items = (group && group.items) || [];
  var threshold = (meta && meta.threshold != null) ? meta.threshold : CLL_OVERDUE_CONFIG.DEFAULT_RESPONSE_OVERDUE_DAYS;
  var todayYmd = (meta && meta.todayYmd) || "";
  var scrapCount = group.scrapCount || 0;

  var scrapBannerHtml = scrapCount > 0
    ? '<span style="color:#E60012;font-weight:700;">（含 ' + scrapCount + ' 条 QA 报废，请优先闭环）</span>'
    : "";

  var tableRows = items.map(function (item, idx) {
    var rowBg = item.isScrap ? "#fff5f5" : (idx % 2 === 1 ? "#f8f9fa" : "#ffffff");
    var dateShift = [item.date || "-", item.shift ? item.shift + "班" : ""].filter(Boolean).join(" / ");
    var wsMachine = [item.workshop || "-", item.machineNo || "-"].join(" / ");
    var skuProd = [item.sku, item.productName].filter(Boolean).join(" / ") || "-";
    var stdText = item.standardVal ? item.standardVal + "s" : "-";
    var minText = item.minActual !== null && item.minActual !== undefined ? item.minActual + "s" : "-";
    var cycleCompare = _cll_escapeHtml_(stdText) + ' / <span style="color:#d32f2f;font-weight:700;">' + _cll_escapeHtml_(minText) + "</span>";

    var qaCell;
    if (item.isScrap) {
      qaCell = '<span style="display:inline-block;padding:3px 8px;border-radius:4px;background:#E60012;color:#ffffff;font-weight:700;font-size:12px;">报废</span>';
    } else if (item.qaDisposition) {
      qaCell = '<span style="display:inline-block;padding:3px 8px;border-radius:4px;background:#f1f3f5;color:#2c3e50;font-size:12px;">' + _cll_escapeHtml_(item.qaDisposition) + "</span>";
    } else {
      qaCell = '<span style="display:inline-block;padding:3px 8px;border-radius:4px;background:#fff8e1;color:#b7791f;border:1px solid #f6e05e;font-size:12px;">QA未处置</span>';
    }

    var daysBadge = '<span style="display:inline-block;padding:4px 10px;border-radius:16px;' +
      'background:linear-gradient(135deg,#e74c3c,#c0392b);color:#ffffff;font-weight:700;font-size:12px;">' +
      '已超 ' + item.daysSinceAlarm + " 天</span>";

    var routeHtml = '<span style="color:#34495e;font-size:12px;">' + _cll_escapeHtml_(item.routeLabel) + "</span>";
    if (item.rejectReason) {
      routeHtml += '<div style="margin-top:4px;color:#d32f2f;font-size:11px;">驳回原因：' + _cll_escapeHtml_(item.rejectReason) + "</div>";
    }

    var actionBtn = '<a href="' + _cll_escapeHtml_(item.deepLink) + '" ' +
      'style="display:inline-block;padding:6px 12px;background:#E60012;color:#ffffff;' +
      'text-decoration:none;border-radius:4px;font-size:12px;font-weight:600;white-space:nowrap;">处理 / 填RCA</a>';

    return '<tr style="background-color:' + rowBg + ';">' +
      '<td style="padding:10px 8px;border-bottom:1px solid #e9ecef;text-align:left;color:#2c3e50;font-weight:600;white-space:nowrap;">' + _cll_escapeHtml_(item.alarmId) + "</td>" +
      '<td style="padding:10px 8px;border-bottom:1px solid #e9ecef;text-align:center;color:#34495e;white-space:nowrap;">' + _cll_escapeHtml_(dateShift) + "</td>" +
      '<td style="padding:10px 8px;border-bottom:1px solid #e9ecef;text-align:center;color:#34495e;white-space:nowrap;">' + _cll_escapeHtml_(wsMachine) + "</td>" +
      '<td style="padding:10px 8px;border-bottom:1px solid #e9ecef;text-align:left;color:#34495e;max-width:200px;word-wrap:break-word;">' + _cll_escapeHtml_(skuProd) + "</td>" +
      '<td style="padding:10px 8px;border-bottom:1px solid #e9ecef;text-align:center;white-space:nowrap;">' + cycleCompare + "</td>" +
      '<td style="padding:10px 8px;border-bottom:1px solid #e9ecef;text-align:center;white-space:nowrap;">' + qaCell + "</td>" +
      '<td style="padding:10px 8px;border-bottom:1px solid #e9ecef;text-align:center;white-space:nowrap;">' + daysBadge + "</td>" +
      '<td style="padding:10px 8px;border-bottom:1px solid #e9ecef;text-align:left;min-width:140px;">' + routeHtml + "</td>" +
      '<td style="padding:10px 8px;border-bottom:1px solid #e9ecef;text-align:center;white-space:nowrap;">' + actionBtn + "</td>" +
      "</tr>";
  }).join("");

  var listPageUrl = CLL_OVERDUE_CONFIG.EDS_WEB_APP_URL + "?v=CycleLowLimitCloseloop";
  var ccNote = (group.ccEmails && group.ccEmails.length > 0)
    ? "（本邮件已同步抄送审核人：" + _cll_escapeHtml_(group.ccEmails.join(", ")) + "）"
    : "";

  return '<!DOCTYPE html><html><head><meta http-equiv="Content-Type" content="text/html; charset=UTF-8"></head><body>' +
    '<div style="font-family:Arial,\'Microsoft YaHei\',\'Helvetica Neue\',sans-serif;max-width:960px;margin:0 auto;">' +

    // 模式 C：提醒卡片头部
    '<div style="background:#ffebee;border-radius:8px;box-shadow:0 2px 10px rgba(0,0,0,0.08);' +
    'padding:24px 28px;margin-bottom:20px;border-left:5px solid #f44336;">' +
    '<h2 style="color:#d32f2f;margin:0 0 8px 0;font-size:20px;">【周期低下限 RCA 超期提醒】' + items.length + ' 条报警响应超期</h2>' +
    '<p style="color:#c62828;margin:0;font-size:13px;">' +
    'Cycle Low-Limit RCA Overdue Alert · 扫描日期：' + _cll_escapeHtml_(todayYmd) +
    ' · 判定标准：待处理 &gt; ' + _cll_escapeHtml_(threshold) + ' 天 ' + scrapBannerHtml +
    "</p></div>" +

    // 正文卡片
    '<div style="background:#ffffff;border-radius:8px;box-shadow:0 2px 10px rgba(0,0,0,0.08);' +
    'padding:24px 28px;margin-bottom:20px;">' +
    '<p style="font-size:14px;color:#34495e;line-height:1.7;margin-top:0;">' +
    '您好 <b>' + _cll_escapeHtml_(group.recipientName || group.toEmail) + '</b>，以下注塑周期低下限报警仍处于<b>待处理</b>状态且响应超期（&gt; ' + _cll_escapeHtml_(threshold) + ' 天），请尽快完成 RCA 原因分析与提交闭环' + ccNote + '：<br>' +
    '<span style="font-size:12px;color:#7f8c8d;">The following Cycle Low-Limit alarms are still Pending and overdue for RCA (&gt; ' + _cll_escapeHtml_(threshold) + ' days). Please complete RCA and submit for review promptly.</span>' +
    "</p>" +

    '<div style="overflow-x:auto;margin:20px 0;">' +
    '<table style="width:100%;border-collapse:collapse;border-radius:8px;overflow:hidden;box-shadow:0 1px 3px rgba(0,0,0,0.1);font-size:13px;">' +
    '<thead><tr style="background:linear-gradient(135deg,#f44336,#d32f2f);color:#ffffff;">' +
    '<th style="padding:10px 8px;text-align:left;font-weight:600;white-space:nowrap;">报警编号<br><span style="font-size:11px;opacity:0.85;font-weight:400;">Alarm ID</span></th>' +
    '<th style="padding:10px 8px;text-align:center;font-weight:600;white-space:nowrap;">日期 / 班次<br><span style="font-size:11px;opacity:0.85;font-weight:400;">Date / Shift</span></th>' +
    '<th style="padding:10px 8px;text-align:center;font-weight:600;white-space:nowrap;">车间 / 机台<br><span style="font-size:11px;opacity:0.85;font-weight:400;">Shop / Machine</span></th>' +
    '<th style="padding:10px 8px;text-align:left;font-weight:600;">SKU / 产品<br><span style="font-size:11px;opacity:0.85;font-weight:400;">SKU / Product</span></th>' +
    '<th style="padding:10px 8px;text-align:center;font-weight:600;white-space:nowrap;">标准 vs 最低<br><span style="font-size:11px;opacity:0.85;font-weight:400;">Std vs Min</span></th>' +
    '<th style="padding:10px 8px;text-align:center;font-weight:600;white-space:nowrap;">QA 处置<br><span style="font-size:11px;opacity:0.85;font-weight:400;">QA Disp.</span></th>' +
    '<th style="padding:10px 8px;text-align:center;font-weight:600;white-space:nowrap;">超期天数<br><span style="font-size:11px;opacity:0.85;font-weight:400;">Overdue</span></th>' +
    '<th style="padding:10px 8px;text-align:left;font-weight:600;">路由说明<br><span style="font-size:11px;opacity:0.85;font-weight:400;">Routing</span></th>' +
    '<th style="padding:10px 8px;text-align:center;font-weight:600;white-space:nowrap;">操作<br><span style="font-size:11px;opacity:0.85;font-weight:400;">Action</span></th>' +
    "</tr></thead><tbody>" + tableRows + "</tbody></table></div>" +

    '<p style="margin-top:20px;margin-bottom:8px;font-size:13px;color:#34495e;">' +
    '您也可进入周期低下限闭环主页统一查看全部待处理记录：' +
    "</p>" +
    '<a href="' + _cll_escapeHtml_(listPageUrl) + '" ' +
    'style="display:inline-block;padding:10px 20px;background:#E60012;color:#ffffff;' +
    'text-decoration:none;border-radius:4px;font-size:13px;font-weight:600;">' +
    "进入 EDS 周期低下限闭环主页 / Open Cycle Low-Limit Closeloop</a></div>" +

    // 尾部
    '<div style="text-align:center;color:#7f8c8d;font-size:12px;line-height:1.6;">' +
    '<p style="margin:0 0 6px 0;">请及时核查并提交 RCA，审核通过后系统将自动停止催办。<br>' +
    '<span style="opacity:0.8;">Reminders stop automatically once RCA is submitted and approved.</span></p>' +
    '<p style="margin:0;font-style:italic;color:#95a5a6;">此邮件由周期低下限超期提醒系统自动发送，请勿直接回复。<br>' +
    '<span style="opacity:0.8;">This email is automatically sent by the Cycle Low-Limit Overdue Reminder System.</span></p>' +
    "</div></div></body></html>";
}

// ==================== GAS 服务端执行入口 ====================

function _cll_loadNameToEmailMap_() {
  try {
    var ws = SpreadsheetApp.openById(CLL_OVERDUE_CONFIG.PERMISSION_SS_ID)
      .getSheetByName(CLL_OVERDUE_CONFIG.PERMISSION_SHEET_NAME);
    if (!ws) return Object.create(null);
    return _cll_buildNameToEmailMap_(ws.getDataRange().getValues());
  } catch (e) {
    console.warn("_cll_loadNameToEmailMap_ error:", e);
    return Object.create(null);
  }
}

function _cll_runOverdueScan_(options) {
  var opts = options || {};
  var dryRun = Boolean(opts.dryRun);
  var trigger = opts.trigger || "手动";
  var funcName = opts.funcName || (dryRun ? CLL_OVERDUE_DRYRUN_FUNC_NAME : CLL_OVERDUE_FUNC_NAME);
  var startMs = Date.now();

  try {
    var ss = SpreadsheetApp.openById(CLL_OVERDUE_CONFIG.DATA_SS_ID);
    var qaWs = ss.getSheetByName(CLL_OVERDUE_CONFIG.QA_SHEET_NAME);
    if (!qaWs) {
      throw new Error("未找到工作表: " + CLL_OVERDUE_CONFIG.QA_SHEET_NAME);
    }

    var cfgWs = ss.getSheetByName(CLL_OVERDUE_CONFIG.CONFIG_SHEET_NAME);
    var cfgValues = cfgWs ? cfgWs.getDataRange().getDisplayValues() : [];
    var config = _cll_parseConfigRows_(cfgValues);

    var qaValues = qaWs.getDataRange().getDisplayValues();
    var qaRows = _cll_readQARowsFromValues_(qaValues);

    var clWs = ss.getSheetByName(CLL_OVERDUE_CONFIG.CLOSELOOP_SHEET_NAME);
    var clValues = clWs ? clWs.getDataRange().getDisplayValues() : [];
    var closeloopMap = _cll_readCloseloopMapFromValues_(clValues);

    var nameToEmailMap = _cll_loadNameToEmailMap_();
    var tz = (typeof currentTimeZone !== "undefined" && currentTimeZone)
      ? currentTimeZone
      : (Session.getScriptTimeZone() || "Asia/Shanghai");
    var todayYmd = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");

    var summary = _cll_collectAndGroupOverdue_(qaRows, closeloopMap, config, nameToEmailMap, todayYmd);

    if (summary.totalOverdue === 0) {
      writeLog(funcName, "成功", "扫描完成（阈值>" + summary.threshold + "天）：当前无响应超期未完成 RCA 记录，跳过发送", trigger, "");
      return {
        dryRun: dryRun,
        totalOverdue: 0,
        scrapTotal: 0,
        sentCount: 0,
        failedCount: 0,
        groups: []
      };
    }

    if (dryRun) {
      var previewParts = summary.groups.map(function (g) {
        var ids = g.items.map(function (it) { return it.alarmId; }).join(",");
        return g.toEmail + "(CC:" + (g.ccEmails.join(";") || "无") + ", " + g.items.length + "条: " + ids + ")";
      });
      writeLog(
        funcName,
        "成功",
        "[DryRun] 命中 " + summary.totalOverdue + " 条响应超期（报废 " + summary.scrapTotal + " 条），拟发 " +
          summary.groups.length + " 封：" + previewParts.join(" | "),
        trigger,
        "DryRun未发送邮件"
      );
      return {
        dryRun: true,
        totalOverdue: summary.totalOverdue,
        scrapTotal: summary.scrapTotal,
        sentCount: 0,
        failedCount: 0,
        groups: summary.groups
      };
    }

    var sentCount = 0;
    var failedCount = 0;

    summary.groups.forEach(function (group) {
      var scrapTag = group.scrapCount > 0 ? "【含报废" + group.scrapCount + "条】" : "";
      var subject = "【周期低下限RCA超期】" + scrapTag + group.items.length + " 条待处理（最长超期" + group.maxOverdueDays + "天）";
      var htmlBody = _cll_buildOverdueEmailHtml_(group, summary);
      var plainFallback = "您有 " + group.items.length + " 条周期低下限报警 RCA 响应超期，请使用支持 HTML 的邮件客户端查看并前往 EDS 处理。";

      var mailOpts = {
        htmlBody: htmlBody,
        name: CLL_OVERDUE_CONFIG.SENDER_NAME
      };
      if (group.ccEmails.length > 0) {
        mailOpts.cc = group.ccEmails.join(",");
      }

      try {
        GmailApp.sendEmail(group.toEmail, subject, plainFallback, mailOpts);
        sentCount += 1;
        writeLog(
          funcName,
          "成功",
          "已发送至 " + group.toEmail + (mailOpts.cc ? " (CC: " + mailOpts.cc + ")" : "") +
            " — " + group.items.length + " 条：" + group.items.map(function (it) { return it.alarmId; }).join(","),
          trigger,
          ""
        );
      } catch (mailErr) {
        failedCount += 1;
        writeLog(funcName, "失败", "发送至 " + group.toEmail + " 失败: " + (mailErr.message || String(mailErr)), trigger, "");
      }
    });

    var durationSec = ((Date.now() - startMs) / 1000).toFixed(1);
    writeLog(
      funcName,
      failedCount > 0 ? "异常" : "成功",
      "扫描完成，共 " + summary.totalOverdue + " 条超期（报废 " + summary.scrapTotal + " 条），发送成功 " +
        sentCount + " 封，失败 " + failedCount + " 封，耗时 " + durationSec + " 秒",
      trigger,
      ""
    );

    return {
      dryRun: false,
      totalOverdue: summary.totalOverdue,
      scrapTotal: summary.scrapTotal,
      sentCount: sentCount,
      failedCount: failedCount,
      groups: summary.groups
    };
  } catch (err) {
    writeLog(funcName, "失败", err.message || String(err), trigger, err.stack || "");
    throw err;
  }
}

/** 正式入口：每日 08:30 定时调度或专项菜单手动执行 */
function sendCycleLowLimitOverdueReminder(e) {
  var trigger = e ? "定时" : "手动";
  return _cll_runOverdueScan_({
    dryRun: false,
    trigger: trigger,
    funcName: CLL_OVERDUE_FUNC_NAME
  });
}

/** 试跑入口：仅扫描、统计并写入 Log，不发送任何邮件 */
function sendCycleLowLimitOverdueReminderDryRun() {
  return _cll_runOverdueScan_({
    dryRun: true,
    trigger: "手动",
    funcName: CLL_OVERDUE_DRYRUN_FUNC_NAME
  });
}
