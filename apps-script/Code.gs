/**
 * המטבח שלנו לשבת — Google Apps Script Backend (v2.0)
 * ----------------------------------------------------
 * מטפל ב:
 * 1. התראות תזכורות לפני שבת, תזכורות קבועות ורעיונות "דברים שרוצים להכין" -> נשלחות כ-Priority 3 (הודעה רגילה).
 * 2. התראות טיימרים שנגמרים -> נשלחות כ-Priority 5 (חירום / צלצול רציף ב-ntfy) כולל אופציית פולסים חוזרים וביטול.
 * 3. שליפת תוכן מיוטיוב ומאתרי מתכונים עבור ייבוא AI.
 *
 * הוראות פריסה חד-פעמית:
 * 1. הדבק קוד זה ב-Code.gs ב-script.google.com ושמור.
 * 2. הרץ פעם אחת את הפונקציה setupTriggers() מהעורך כדי לאשר הרשאות ולהתקין טריגר אוטומטי כל 5 דקות.
 * 3. Deploy -> Manage deployments -> Edit -> New version (או New deployment -> Web app -> Execute as: Me, Who has access: Anyone).
 */

const SCRIPT_VERSION = 'v2.0';
const PROP_KEY_CONFIG = 'SHABBAT_KITCHEN_CONFIG_V2';
const PROP_KEY_SENT_LOG = 'SHABBAT_KITCHEN_SENT_LOG_V2';
const PROP_KEY_HEBCAL_CACHE = 'SHABBAT_KITCHEN_HEBCAL_CACHE_V2';
const PROP_KEY_WISHLIST_STATE = 'SHABBAT_KITCHEN_WISHLIST_STATE_V2';

function doGet(e) {
  return jsonOut({
    ok: true,
    version: SCRIPT_VERSION,
    triggersCount: countReminderTriggers_(),
    message: 'Shabbat Kitchen Apps Script is running'
  });
}

function doPost(e) {
  try {
    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    var body = JSON.parse(raw);
    var action = String(body.action || '').trim();

    if (action === 'ping') {
      return jsonOut(handlePing_());
    }
    if (action === 'sync') {
      return jsonOut(handleSync_(body));
    }
    if (action === 'testPush') {
      return jsonOut(handleTestPush_(body));
    }
    if (action === 'scheduleTimer') {
      return jsonOut(handleScheduleTimer_(body));
    }
    if (action === 'cancelTimer') {
      return jsonOut(handleCancelTimer_(body));
    }
    if (action === 'fetchYoutube') {
      return jsonOut(handleFetchYoutube_(body));
    }
    if (action === 'fetchWebRecipe') {
      return jsonOut(handleFetchWebRecipe_(body));
    }

    return jsonOut({ ok: false, version: SCRIPT_VERSION, error: 'פעולה לא מוכרת: ' + action });
  } catch (err) {
    return jsonOut({
      ok: false,
      version: SCRIPT_VERSION,
      error: String(err && err.message ? err.message : err)
    });
  }
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * הרצה ידנית חד-פעמית (או אוטומטית דרך sync) להתקנת טריגר בדיקת תזכורות כל 5 דקות.
 */
function setupTriggers() {
  var ensured = ensureReminderTrigger_();
  return { ok: true, version: SCRIPT_VERSION, triggerActive: ensured };
}

function countReminderTriggers_() {
  try {
    return ScriptApp.getProjectTriggers().filter(function(t) {
      return t.getHandlerFunction() === 'checkScheduledReminders';
    }).length;
  } catch (e) {
    return -1;
  }
}

function ensureReminderTrigger_() {
  try {
    var existing = ScriptApp.getProjectTriggers().filter(function(t) {
      return t.getHandlerFunction() === 'checkScheduledReminders';
    });
    if (existing.length > 0) return true;
    ScriptApp.newTrigger('checkScheduledReminders')
      .timeBased()
      .everyMinutes(5)
      .create();
    return true;
  } catch (e) {
    return false;
  }
}

function cleanTopic_(raw) {
  return String(raw || '')
    .trim()
    .replace(/^https?:\/\/ntfy\.sh\//i, '')
    .replace(/^\/+|\/+$/g, '')
    .replace(/\s+/g, '');
}

function cleanToken_(raw) {
  return String(raw || '').trim().replace(/^Bearer\s+/i, '');
}

/**
 * שליחה בטוחה ל-ntfy.sh באמצעות JSON (תומכת מלא בעברית ובאימוג'י בלי שגיאות HTTP Header!)
 */
function publishToNtfyJson_(opts) {
  var topic = cleanTopic_(opts.topic);
  if (!topic) return { ok: false, status: 0, body: 'ערוץ ntfy ריק' };

  var payload = {
    topic: topic,
    title: String(opts.title || 'המטבח שלנו לשבת'),
    message: String(opts.message || ''),
    priority: Number(opts.priority) || 3
  };
  if (Array.isArray(opts.tags) && opts.tags.length) payload.tags = opts.tags;
  if (opts.click) payload.click = String(opts.click);
  if (opts.delay) payload.delay = String(opts.delay);
  if (Array.isArray(opts.actions) && opts.actions.length) payload.actions = opts.actions;

  var headers = {};
  var token = cleanToken_(opts.token);
  if (token) headers['Authorization'] = 'Bearer ' + token;

  try {
    var res = UrlFetchApp.fetch('https://ntfy.sh/', {
      method: 'post',
      contentType: 'application/json; charset=utf-8',
      headers: headers,
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
    var code = res.getResponseCode();
    var text = res.getContentText() || '';
    var parsed = null;
    try { parsed = JSON.parse(text); } catch (e) {}
    return {
      ok: code >= 200 && code < 300,
      status: code,
      id: parsed && parsed.id ? String(parsed.id) : '',
      body: text.slice(0, 220)
    };
  } catch (err) {
    return {
      ok: false,
      status: 0,
      id: '',
      body: String(err && err.message ? err.message : err)
    };
  }
}

function cancelNtfyMessage_(topic, token, messageId) {
  var cleanT = cleanTopic_(topic);
  var cleanId = String(messageId || '').trim();
  if (!cleanT || !cleanId) return { ok: false, status: 0 };

  var headers = {};
  var tok = cleanToken_(token);
  if (tok) headers['Authorization'] = 'Bearer ' + tok;

  try {
    var res = UrlFetchApp.fetch(
      'https://ntfy.sh/' + encodeURIComponent(cleanT) + '/' + encodeURIComponent(cleanId),
      { method: 'delete', headers: headers, muteHttpExceptions: true }
    );
    var code = res.getResponseCode();
    return { ok: code >= 200 && code < 300, status: code };
  } catch (e) {
    return { ok: false, status: 0 };
  }
}

function getTargetsForRecipient_(cfg, recipient) {
  var rec = String(recipient || 'both');
  var list = [];
  var tN = cleanTopic_(cfg.ntfyTopicNachman || cfg.ntfyTopic);
  var tR = cleanTopic_(cfg.ntfyTopicRuti);
  if ((rec === 'both' || rec === 'nachman') && tN) {
    list.push({ recipient: 'נחמן', topic: tN });
  }
  if ((rec === 'both' || rec === 'ruti') && tR && tR !== tN) {
    list.push({ recipient: 'רותי', topic: tR });
  } else if (rec === 'ruti' && tR) {
    list.push({ recipient: 'רותי', topic: tR });
  }
  return list;
}

function handlePing_() {
  var props = PropertiesService.getScriptProperties();
  var cfg = null;
  try { cfg = JSON.parse(props.getProperty(PROP_KEY_CONFIG) || 'null'); } catch (e) {}
  var triggersCount = countReminderTriggers_();
  return {
    ok: true,
    version: SCRIPT_VERSION,
    triggerActive: triggersCount > 0,
    triggersCount: triggersCount,
    syncedAt: cfg ? cfg.syncedAt : null,
    syncedCount: cfg && Array.isArray(cfg.reminders) ? cfg.reminders.length : 0,
    wishlistCount: cfg && Array.isArray(cfg.wishlistRecipes) ? cfg.wishlistRecipes.length : 0,
    topicNachman: Boolean(cfg && cfg.ntfyTopicNachman),
    topicRuti: Boolean(cfg && cfg.ntfyTopicRuti)
  };
}

function handleSync_(body) {
  var topicN = cleanTopic_(body.ntfyTopicNachman || body.ntfyTopic);
  var topicR = cleanTopic_(body.ntfyTopicRuti);
  var token = cleanToken_(body.ntfyToken);
  var reminders = Array.isArray(body.reminders) ? body.reminders : [];
  var wishlistRecipes = Array.isArray(body.wishlistRecipes) ? body.wishlistRecipes : [];

  var cfg = {
    ntfyTopic: topicN,
    ntfyTopicNachman: topicN,
    ntfyTopicRuti: topicR,
    ntfyToken: token,
    city: body.city || { name: 'בית שמש', lat: 31.747, lng: 34.9881, elev: 350, b: 40, manualOffsetMinutes: 0 },
    appUrl: String(body.appUrl || '').trim(),
    reminders: reminders,
    wishlistEnabled: body.wishlistEnabled !== false,
    wishlistRecipient: String(body.wishlistRecipient || 'both'),
    wishlistRecipes: wishlistRecipes,
    syncedAt: Date.now()
  };

  PropertiesService.getScriptProperties().setProperty(PROP_KEY_CONFIG, JSON.stringify(cfg));
  var triggerOk = ensureReminderTrigger_();

  return {
    ok: true,
    version: SCRIPT_VERSION,
    triggerActive: triggerOk,
    syncedCount: reminders.length,
    wishlistCount: wishlistRecipes.length,
    topicNachman: Boolean(topicN),
    topicRuti: Boolean(topicR)
  };
}

function handleTestPush_(body) {
  var mode = String(body.mode || 'reminder'); // 'reminder' (Priority 3) | 'timer' (Priority 5)
  var target = String(body.target || 'both');
  var cfg = {
    ntfyTopicNachman: cleanTopic_(body.ntfyTopicNachman || body.ntfyTopic),
    ntfyTopicRuti: cleanTopic_(body.ntfyTopicRuti),
    ntfyToken: cleanToken_(body.ntfyToken)
  };
  var targets = getTargetsForRecipient_(cfg, target);
  if (!targets.length) {
    return { ok: false, version: SCRIPT_VERSION, error: 'לא נמצא ערוץ ntfy תקין לשליחה' };
  }

  var appUrl = String(body.appUrl || '').trim();
  var isTimer = mode === 'timer';
  var title = isTimer ? '⏰ בדיקת צלצול טיימר — המטבח לשבת!' : '💬 בדיקת תזכורת — המטבח לשבת';
  var message = isTimer
    ? 'כך תגיע התראת טיימר שנגמר (Priority 5 / חירום). אם הגדרת ב-ntfy צלצול רציף ל-Max priority, הטלפון יצלצל עד שתעצור!'
    : 'כך תגיע תזכורת לפני שבת או רעיון למתכון (Priority 3 — כמו הודעה רגילה).';
  var clickUrl = isTimer && appUrl
    ? appUrl + (appUrl.indexOf('?') >= 0 ? '&' : '?') + 'alarm=' + encodeURIComponent('בדיקת טיימר')
    : appUrl;

  var results = [];
  var allOk = true;
  targets.forEach(function(t) {
    var r = publishToNtfyJson_({
      topic: t.topic,
      token: cfg.ntfyToken,
      title: title,
      message: message,
      priority: isTimer ? 5 : 3,
      tags: isTimer ? ['rotating_light', 'alarm_clock'] : ['bell', 'speech_balloon'],
      click: clickUrl
    });
    if (!r.ok) allOk = false;
    results.push({
      recipient: t.recipient,
      topic: t.topic,
      ok: r.ok,
      status: r.status,
      id: r.id,
      body: r.body
    });
  });

  return {
    ok: allOk,
    version: SCRIPT_VERSION,
    mode: mode,
    results: results,
    error: allOk ? '' : 'חלק מההתראות או כולן נכשלו — בדוק ערוץ וטוקן'
  };
}

/**
 * תזמון התראת טיימר דחופה (Priority 5) דרך ntfy delay, כולל פולסים חוזרים (ברירת מחדל 3 פולסים כל 15 שנ')
 * כדי שהטלפון יצלצל שוב ושוב גם אם "Keep alerting for max priority" לא הופעל באפליקציית ntfy.
 */
function handleScheduleTimer_(body) {
  var topic = cleanTopic_(body.ntfyTopic);
  var token = cleanToken_(body.ntfyToken);
  var label = String(body.label || 'טיימר מטבח').trim();
  var endAtMs = Number(body.endAtMs) || 0;
  var appUrl = String(body.appUrl || '').trim();
  var repeatPulses = Math.max(1, Math.min(5, Number(body.repeatPulses) || 3));
  var intervalSec = Math.max(10, Math.min(30, Number(body.repeatIntervalSec) || 15));

  if (!topic) return { ok: false, version: SCRIPT_VERSION, error: 'חסר ערוץ ntfy' };
  var nowSec = Math.floor(Date.now() / 1000);
  var targetSec = Math.floor(endAtMs / 1000);
  if (targetSec - nowSec < 10) {
    return { ok: false, version: SCRIPT_VERSION, error: 'זמן הטיימר קצר מ-10 שניות' };
  }

  var clickUrl = appUrl
    ? appUrl + (appUrl.indexOf('?') >= 0 ? '&' : '?') + 'alarm=' + encodeURIComponent(label)
    : '';

  var messageIds = [];
  var errors = [];
  for (var i = 0; i < repeatPulses; i++) {
    var fireAt = targetSec + (i * intervalSec);
    var suffix = i === 0 ? '' : ' (תזכורת חוזרת ' + (i + 1) + ')';
    var res = publishToNtfyJson_({
      topic: topic,
      token: token,
      title: '⏰ הטיימר הסתיים: ' + label,
      message: 'הזמן של "' + label + '" נגמר!' + suffix + ' — לחץ לכיבוי או נודניק.',
      priority: 5,
      tags: ['rotating_light', 'alarm_clock'],
      click: clickUrl,
      delay: String(fireAt)
    });
    if (res.ok && res.id) {
      messageIds.push(res.id);
    } else if (!res.ok) {
      errors.push('pulse ' + (i + 1) + ': HTTP ' + res.status + ' ' + res.body);
    }
  }

  return {
    ok: messageIds.length > 0,
    version: SCRIPT_VERSION,
    scheduledCount: messageIds.length,
    messageIds: messageIds,
    error: errors.length ? errors.join(' | ') : ''
  };
}

function handleCancelTimer_(body) {
  var topic = cleanTopic_(body.ntfyTopic);
  var token = cleanToken_(body.ntfyToken);
  var ids = Array.isArray(body.messageIds) ? body.messageIds : [];
  var cancelled = 0;
  ids.forEach(function(id) {
    var r = cancelNtfyMessage_(topic, token, id);
    if (r.ok) cancelled++;
  });
  return { ok: true, version: SCRIPT_VERSION, cancelled: cancelled };
}

/**
 * רץ אוטומטית כל 5 דקות (באמצעות הטריגר של Apps Script) ושולח:
 * 1. תזכורות לפני שבת (before_shabbat) — Priority 3 (כמו הודעה)
 * 2. תזכורות ביום ושעה קבועים (fixed) — Priority 3 (כמו הודעה)
 * 3. הצעות רנדומליות מ"דברים שרוצים להכין" — Priority 3 (כמו הודעה)
 */
function checkScheduledReminders() {
  var props = PropertiesService.getScriptProperties();
  var cfgRaw = props.getProperty(PROP_KEY_CONFIG);
  if (!cfgRaw) return;

  var cfg = null;
  try { cfg = JSON.parse(cfgRaw); } catch (e) { return; }
  if (!cfg || (!cfg.ntfyTopicNachman && !cfg.ntfyTopicRuti && !cfg.ntfyTopic)) return;

  var now = new Date();
  var tz = 'Asia/Jerusalem';
  var weekKey = Utilities.formatDate(now, tz, "yyyy-'W'ww");
  var dayOfWeek = getIsraelDayOfWeek_(now); // 0=Sunday ... 6=Saturday
  var hhmm = Utilities.formatDate(now, tz, 'HH:mm');
  var nowMinsOfDay = parseHHMM_(hhmm);

  var sentLog = {};
  try { sentLog = JSON.parse(props.getProperty(PROP_KEY_SENT_LOG) || '{}'); } catch (e) { sentLog = {}; }
  if (sentLog._week !== weekKey) {
    sentLog = { _week: weekKey };
  }

  var candleInfo = getShabbatCandleDate_(cfg.city);
  var reminders = Array.isArray(cfg.reminders) ? cfg.reminders : [];
  var dirtyLog = false;

  reminders.forEach(function(rem) {
    if (!rem || rem.enabled === false) return;
    var dedupKey = 'rem_' + rem.id + '_' + weekKey;
    if (sentLog[dedupKey]) return;

    var shouldSend = false;
    var subtitle = '';

    if (rem.mode === 'before_shabbat') {
      if (candleInfo && candleInfo.candleMs) {
        var offsetMins = Number(rem.offsetMinutes) || 60;
        var fireMs = candleInfo.candleMs - (offsetMins * 60000);
        var diffMs = now.getTime() - fireMs;
        // חלון שליחה של 0 עד 12 דקות (מותאם לטריגר של כל 5 דקות)
        if (diffMs >= -60000 && diffMs <= 12 * 60000) {
          shouldSend = true;
          subtitle = 'כניסת שבת (' + (candleInfo.parasha || 'שבת קודש') + ') בשעה ' + candleInfo.candleHHMM;
        }
      }
    } else {
      // תזכורת ביום ושעה קבועים
      var targetDay = Number(rem.fixedDay);
      var targetMins = parseHHMM_(rem.fixedTime || '20:00');
      if (dayOfWeek === targetDay) {
        var diffM = nowMinsOfDay - targetMins;
        if (diffM >= 0 && diffM <= 12) {
          shouldSend = true;
          subtitle = 'תזכורת שבועית קבועה';
        }
      }
    }

    if (shouldSend) {
      var targets = getTargetsForRecipient_(cfg, rem.recipient || 'both');
      var anyOk = false;
      targets.forEach(function(t) {
        var res = publishToNtfyJson_({
          topic: t.topic,
          token: cfg.ntfyToken,
          title: '🕯️ ' + String(rem.title || 'תזכורת לשבת'),
          message: subtitle || 'תזכורת מהמטבח שלנו לשבת',
          priority: 3, // הודעה רגילה!
          tags: ['bell'],
          click: cfg.appUrl || ''
        });
        if (res.ok) anyOk = true;
      });
      if (anyOk) {
        sentLog[dedupKey] = now.getTime();
        dirtyLog = true;
      }
    }
  });

  if (dirtyLog) {
    props.setProperty(PROP_KEY_SENT_LOG, JSON.stringify(sentLog));
  }

  // תזכורות רנדומליות: "דברים שרוצים להכין"
  maybeSendWishlistSuggestion_(cfg, now, dayOfWeek, nowMinsOfDay, props);
}

function maybeSendWishlistSuggestion_(cfg, now, dayOfWeek, nowMinsOfDay, props) {
  if (cfg.wishlistEnabled === false) return;
  var list = Array.isArray(cfg.wishlistRecipes) ? cfg.wishlistRecipes : [];
  if (!list.length) return;

  // מותר בין 09:00 ל-21:30, ולא מחמישי 19:00 עד מוצ"ש 21:00
  if (nowMinsOfDay < 9 * 60 || nowMinsOfDay > 21 * 60 + 30) return;
  if (dayOfWeek === 4 && nowMinsOfDay >= 19 * 60) return;
  if (dayOfWeek === 5) return;
  if (dayOfWeek === 6 && nowMinsOfDay < 21 * 60) return;

  var wState = {};
  try { wState = JSON.parse(props.getProperty(PROP_KEY_WISHLIST_STATE) || '{}'); } catch (e) { wState = {}; }
  var nextDue = Number(wState.nextDueMs) || 0;
  if (!nextDue) {
    // אתחול ראשוני: בין 3 ל-6 ימים מעכשיו
    var initDays = 3 + Math.floor(Math.random() * 4);
    wState.nextDueMs = now.getTime() + initDays * 86400000;
    props.setProperty(PROP_KEY_WISHLIST_STATE, JSON.stringify(wState));
    return;
  }
  if (now.getTime() < nextDue) return;

  var pick = list[Math.floor(Math.random() * list.length)];
  if (!pick || !pick.title) return;

  var clickUrl = cfg.appUrl
    ? cfg.appUrl + (cfg.appUrl.indexOf('?') >= 0 ? '&' : '?') + 'recipe=' + encodeURIComponent(pick.id)
    : '';
  var targets = getTargetsForRecipient_(cfg, cfg.wishlistRecipient || 'both');
  var anyOk = false;
  targets.forEach(function(t) {
    var res = publishToNtfyJson_({
      topic: t.topic,
      token: cfg.ntfyToken,
      title: '💡 רעיון למתכון: ' + pick.title,
      message: 'שמרתם את זה ב"דברים שרוצים להכין" — אולי נכין השבוע? לחצו לפתיחת המתכון.',
      priority: 3, // הודעה רגילה!
      tags: ['bulb'],
      click: clickUrl
    });
    if (res.ok) anyOk = true;
  });

  if (anyOk) {
    var daysGap = 5 + Math.floor(Math.random() * 6); // 5-10 ימים
    wState.lastSentMs = now.getTime();
    wState.nextDueMs = now.getTime() + daysGap * 86400000;
    props.setProperty(PROP_KEY_WISHLIST_STATE, JSON.stringify(wState));
  }
}

function getIsraelDayOfWeek_(date) {
  // Utilities.formatDate עם 'u': 1=Monday ... 6=Saturday, 7=Sunday
  var iso = Number(Utilities.formatDate(date, 'Asia/Jerusalem', 'u'));
  return iso === 7 ? 0 : iso;
}

function parseHHMM_(hhmm) {
  var parts = String(hhmm || '00:00').split(':');
  return (parseInt(parts[0], 10) || 0) * 60 + (parseInt(parts[1], 10) || 0);
}

function getShabbatCandleDate_(city) {
  var c = city || { lat: 31.747, lng: 34.9881, elev: 350, b: 40, manualOffsetMinutes: 0 };
  var props = PropertiesService.getScriptProperties();
  var weekKey = Utilities.formatDate(new Date(), 'Asia/Jerusalem', "yyyy-'W'ww");
  var cacheKey = weekKey + '_' + c.lat + '_' + c.lng + '_' + c.b + '_' + (c.manualOffsetMinutes || 0);

  try {
    var cached = JSON.parse(props.getProperty(PROP_KEY_HEBCAL_CACHE) || 'null');
    if (cached && cached.cacheKey === cacheKey && cached.candleMs) return cached;
  } catch (e) {}

  try {
    var url = 'https://www.hebcal.com/shabbat?cfg=json&geo=pos&latitude=' + encodeURIComponent(c.lat) +
      '&longitude=' + encodeURIComponent(c.lng) +
      '&tzid=Asia/Jerusalem&b=' + encodeURIComponent(c.b || 40);
    if (Number(c.elev) > 0) url += '&elev=' + encodeURIComponent(c.elev);

    var res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return null;
    var data = JSON.parse(res.getContentText());
    var items = data.items || [];
    var candle = null, parasha = null;
    for (var i = 0; i < items.length; i++) {
      if (items[i].category === 'candles' && !candle) candle = items[i];
      if (items[i].category === 'parashat' && !parasha) parasha = items[i];
    }
    if (!candle || !candle.date) return null;
    var baseMs = new Date(candle.date).getTime();
    var adjustedMs = baseMs + (Number(c.manualOffsetMinutes) || 0) * 60000;
    var out = {
      cacheKey: cacheKey,
      candleMs: adjustedMs,
      candleHHMM: Utilities.formatDate(new Date(adjustedMs), 'Asia/Jerusalem', 'HH:mm'),
      parasha: parasha ? (parasha.hebrew || '') : ''
    };
    props.setProperty(PROP_KEY_HEBCAL_CACHE, JSON.stringify(out));
    return out;
  } catch (e) {
    return null;
  }
}

// =========================================================================
// שליפת מטא-דאטה ותוכן מיוטיוב ומאתרי מתכונים (לשימור ייבוא מתכונים ב-AI)
// =========================================================================
function handleFetchYoutube_(body) {
  var ytUrl = String(body.url || '').trim();
  var m = ytUrl.match(/(?:youtube\.com\/(?:watch\?v=|shorts\/|embed\/)|youtu\.be\/)([A-Za-z0-9_-]{11})/);
  if (!m) return { ok: false, error: 'קישור יוטיוב לא תקין' };
  var vid = m[1];
  var watchUrl = 'https://www.youtube.com/watch?v=' + vid;
  var fallbackThumb = 'https://i.ytimg.com/vi/' + vid + '/hqdefault.jpg';

  var title = '', author = '', description = '', transcript = '', transcriptLang = '';
  try {
    var html = UrlFetchApp.fetch(watchUrl, {
      headers: { 'Accept-Language': 'he-IL,he;q=0.9,en;q=0.8' },
      muteHttpExceptions: true
    }).getContentText();

    var prMatch = html.match(/ytInitialPlayerResponse\s*=\s*(\{[\s\S]*?\});/);
    if (prMatch) {
      var pr = JSON.parse(prMatch[1]);
      var vd = pr.videoDetails || {};
      title = vd.title || '';
      author = vd.author || '';
      description = vd.shortDescription || '';

      var tracks = pr.captions && pr.captions.playerCaptionsTracklistRenderer && pr.captions.playerCaptionsTracklistRenderer.captionTracks;
      if (Array.isArray(tracks) && tracks.length) {
        var picked = tracks.filter(function(t) { return /^he/i.test(t.languageCode || ''); })[0] || tracks[0];
        if (picked && picked.baseUrl) {
          transcriptLang = picked.languageCode || '';
          var capXml = UrlFetchApp.fetch(picked.baseUrl, { muteHttpExceptions: true }).getContentText();
          transcript = capXml
            .replace(/<[^>]+>/g, ' ')
            .replace(/&amp;/g, '&').replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>')
            .replace(/\s+/g, ' ').trim();
        }
      }
    }
  } catch (e) {}

  return {
    ok: true,
    title: title,
    author: author,
    description: description,
    transcript: transcript,
    transcriptLang: transcriptLang,
    thumbnail: fallbackThumb
  };
}

function handleFetchWebRecipe_(body) {
  var webUrl = String(body.url || '').trim();
  if (!/^https?:\/\//i.test(webUrl)) return { ok: false, error: 'כתובת לא תקינה' };

  var res = UrlFetchApp.fetch(webUrl, {
    headers: { 'User-Agent': 'Mozilla/5.0 (compatible; ShabbatKitchenBot/2.0)' },
    followRedirects: true,
    muteHttpExceptions: true
  });
  if (res.getResponseCode() >= 400) {
    return { ok: false, error: 'האתר החזיר שגיאה HTTP ' + res.getResponseCode() };
  }
  var html = res.getContentText();
  var titleM = html.match(/<title[^>]*>([\s\S]*?)<\/title>/i);
  var title = titleM ? decodeHtmlEntities_(titleM[1].replace(/\s+/g, ' ').trim()) : '';
  var ogImgM = html.match(/<meta[^>]+property=["']og:image["'][^>]+content=["']([^"']+)["']/i) ||
               html.match(/<meta[^>]+content=["']([^"']+)["'][^>]+property=["']og:image["']/i);
  var image = ogImgM ? ogImgM[1] : '';

  var structuredRecipe = extractJsonLdRecipe_(html);
  var pageText = html
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<[^>]+>/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, 14000);

  return {
    ok: true,
    title: title,
    description: structuredRecipe && structuredRecipe.description ? structuredRecipe.description : '',
    image: (structuredRecipe && structuredRecipe.image) || image,
    structuredRecipe: structuredRecipe,
    pageText: pageText
  };
}

function extractJsonLdRecipe_(html) {
  var re = /<script[^>]*type=["']application\/ld\+json["'][^>]*>([\s\S]*?)<\/script>/gi;
  var m;
  while ((m = re.exec(html)) !== null) {
    try {
      var data = JSON.parse(m[1].trim());
      var found = findRecipeNode_(data);
      if (found) {
        var img = '';
        if (typeof found.image === 'string') img = found.image;
        else if (Array.isArray(found.image) && found.image.length) img = typeof found.image[0] === 'string' ? found.image[0] : (found.image[0].url || '');
        else if (found.image && found.image.url) img = found.image.url;

        var steps = [];
        var inst = found.recipeInstructions || [];
        if (typeof inst === 'string') {
          steps = inst.split(/\n+/).map(function(s) { return s.trim(); }).filter(Boolean);
        } else if (Array.isArray(inst)) {
          inst.forEach(function(item) {
            if (typeof item === 'string') steps.push(item.trim());
            else if (item && item.itemListElement && Array.isArray(item.itemListElement)) {
              var sec = item.name ? (String(item.name).trim() + ':: ') : '';
              item.itemListElement.forEach(function(sub) {
                var txt = typeof sub === 'string' ? sub : (sub.text || sub.name || '');
                if (txt) steps.push(sec + String(txt).trim());
              });
            } else if (item && (item.text || item.name)) {
              steps.push(String(item.text || item.name).trim());
            }
          });
        }

        return {
          name: found.name || '',
          description: found.description || '',
          prepTime: found.totalTime || found.prepTime || '',
          image: img,
          ingredients: Array.isArray(found.recipeIngredient) ? found.recipeIngredient : [],
          steps: steps
        };
      }
    } catch (e) {}
  }
  return null;
}

function findRecipeNode_(node) {
  if (!node) return null;
  if (Array.isArray(node)) {
    for (var i = 0; i < node.length; i++) {
      var r = findRecipeNode_(node[i]);
      if (r) return r;
    }
    return null;
  }
  if (typeof node === 'object') {
    var t = node['@type'];
    if (t === 'Recipe' || (Array.isArray(t) && t.indexOf('Recipe') >= 0)) return node;
    if (Array.isArray(node['@graph'])) return findRecipeNode_(node['@graph']);
  }
  return null;
}

function decodeHtmlEntities_(str) {
  return String(str || '')
    .replace(/&amp;/g, '&')
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>');
}
