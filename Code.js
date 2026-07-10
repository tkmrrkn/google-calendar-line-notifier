// ============================================================
// Configuration
// ============================================================

const CONFIG = (() => {
  const properties = PropertiesService.getScriptProperties();

  function requireProperty(key) {
    const value = properties.getProperty(key);
    if (!value) {
      throw new Error(`Script Property '${key}' が設定されていません`);
    }
    return value;
  }

  return {
    calendarId: requireProperty('CALENDAR_ID'),
    lineChannelAccessToken: requireProperty('LINE_CHANNEL_ACCESS_TOKEN'),
    syncTokenPropertyKey: 'CALENDAR_SYNC_TOKEN',
    eventCachePropertyKey: 'CALENDAR_EVENT_CACHE',
  };
})();


// ============================================================
// Initialization
// ============================================================

function initializeCalendarSync() {
  const scriptProperties = PropertiesService.getScriptProperties();
  const eventCache = {};
  let params = { showDeleted: true, maxResults: 2500 };

  do {
    const response = Calendar.Events.list(CONFIG.calendarId, params);

    (response.items || []).forEach(event => {
      eventCache[event.id] = { updated: event.updated };
    });

    if (response.nextSyncToken) {
      scriptProperties.setProperty(CONFIG.syncTokenPropertyKey, response.nextSyncToken);
    }

    params = response.nextPageToken
      ? { pageToken: response.nextPageToken, showDeleted: true, maxResults: 2500 }
      : null;
  } while (params);

  saveEventCache(eventCache);
  Logger.log('Calendar synchronization initialized.');
}


// ============================================================
// Main
// ============================================================

function checkCalendarUpdates() {
  const scriptProperties = PropertiesService.getScriptProperties();
  const syncToken = scriptProperties.getProperty(CONFIG.syncTokenPropertyKey);

  if (!syncToken) {
    throw new Error('initializeCalendarSync() を実行してください。');
  }

  const eventCache = loadEventCache();

  try {
    let params = { syncToken, showDeleted: true };

    do {
      const response = Calendar.Events.list(CONFIG.calendarId, params);

      (response.items || []).forEach(event => {
        if (event.status === 'cancelled') {
          // キャッシュに存在する（＝これまで把握していた）予定だけを削除として通知する。
          // 繰り返し予定の1回分キャンセルや辞退した招待なども status:'cancelled' で
          // 流れてくるため、未把握のものを通知すると「削除していないのに削除通知」が頻発する。
          if (eventCache[event.id]) {
            sendDeletedEventNotification(event);
            delete eventCache[event.id];
          }
          return;
        }

        const notificationType = eventCache[event.id] ? '予定変更' : '予定追加';
        sendEventNotification(event, notificationType);
        eventCache[event.id] = { updated: event.updated };
      });

      if (response.nextSyncToken) {
        scriptProperties.setProperty(CONFIG.syncTokenPropertyKey, response.nextSyncToken);
      }

      params = response.nextPageToken
        ? { pageToken: response.nextPageToken, showDeleted: true }
        : null;
    } while (params);

    saveEventCache(eventCache);

  } catch (error) {
    if (String(error).includes('410')) {
      scriptProperties.deleteProperty(CONFIG.syncTokenPropertyKey);
      throw new Error('SyncTokenが失効しました。initializeCalendarSync() を再実行してください。');
    }
    throw error;
  }
}


// ============================================================
// LINE Webhook
// ============================================================

const LINE_USER_IDS_KEY = 'LINE_USER_IDS';

function doPost(e) {
  const body = JSON.parse(e.postData.contents);

  body.events.forEach(event => {
    switch (event.type) {
      case 'follow':
        registerUser(event.source.userId);
        break;
      case 'unfollow':
        unregisterUser(event.source.userId);
        break;
    }
  });

  return ContentService
    .createTextOutput(JSON.stringify({ status: 'ok' }))
    .setMimeType(ContentService.MimeType.JSON);
}

function registerUser(userId) {
  const users = getRegisteredUserIds();
  if (users.includes(userId)) return;
  users.push(userId);
  PropertiesService
    .getScriptProperties()
    .setProperty(LINE_USER_IDS_KEY, users.join(','));
}

function unregisterUser(userId) {
  const users = getRegisteredUserIds().filter(id => id !== userId);
  PropertiesService
    .getScriptProperties()
    .setProperty(LINE_USER_IDS_KEY, users.join(','));
}

function getRegisteredUserIds() {
  const value = PropertiesService
    .getScriptProperties()
    .getProperty(LINE_USER_IDS_KEY);
  if (!value) return [];
  return value.split(',').map(id => id.trim()).filter(Boolean);
}


// ============================================================
// Notification
// ============================================================

function sendEventNotification(event, notificationTitle) {
  const isAllDay = event.start?.date && !event.start?.dateTime;
  const startDateTime = isAllDay
    ? formatAllDayRange(event.start.date, event.end.date)
    : formatEventDateTime(event.start);
  const endDateTime = isAllDay ? null : formatEventDateTime(event.end);

  const location = event.location || '';
  const description = event.description || '';

  const contents = [
    ...buildCommonBodyItems(notificationTitle, event, formatTimestamp(event.updated)),
    {
      type: 'box',
      layout: 'vertical',
      margin: 'lg',
      spacing: 'sm',
      contents: isAllDay
        ? [createInfoRow('日程', startDateTime)]
        : [createInfoRow('開始', startDateTime), createInfoRow('終了', endDateTime)],
    },
  ];

  if (location) {
    contents.push({
      type: 'box',
      layout: 'vertical',
      margin: 'lg',
      contents: [
        { type: 'text', text: '場所', size: 'xs', color: '#999999' },
        { type: 'text', text: location, size: 'md', wrap: true, margin: 'xs' },
      ],
    });
  }

  if (description) {
    contents.push({
      type: 'box',
      layout: 'vertical',
      margin: 'lg',
      contents: [
        { type: 'text', text: '説明', size: 'xs', color: '#999999' },
        { type: 'text', text: description.substring(0, 500), wrap: true, margin: 'xs', size: 'md' },
      ],
    });
  }

  sendLineMessage({
    type: 'flex',
    altText: `${notificationTitle}: ${event.summary || '(タイトルなし)'}`,
    contents: {
      type: 'bubble',
      body: { type: 'box', layout: 'vertical', contents },
      footer: {
        type: 'box',
        layout: 'vertical',
        contents: [
          {
            type: 'button',
            style: 'primary',
            action: { type: 'uri', label: 'Googleカレンダーで開く', uri: event.htmlLink },
          },
        ],
      },
    },
  });
}


function sendDeletedEventNotification(event) {
  sendLineMessage({
    type: 'flex',
    altText: `予定削除: ${event.summary || '(タイトルなし)'}`,
    contents: {
      type: 'bubble',
      body: {
        type: 'box',
        layout: 'vertical',
        contents: buildCommonBodyItems('予定削除', event, formatTimestamp(event.updated)),
      },
    },
  });
}


// ============================================================
// LINE
// ============================================================

function sendLineMessage(message) {
  getRegisteredUserIds().forEach(userId => {
    try {
      UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
        method: 'post',
        contentType: 'application/json',
        headers: { Authorization: `Bearer ${CONFIG.lineChannelAccessToken}` },
        payload: JSON.stringify({ to: userId, messages: [message] }),
      });
    } catch (error) {
      Logger.log(`LINE送信失敗 [userId=${userId}]: ${error}`);
    }
  });
}


// ============================================================
// Flex Components
// ============================================================

function buildCommonBodyItems(title, event, timestamp) {
  return [
    { type: 'text', text: title, weight: 'bold', size: 'xl' },
    { type: 'separator', margin: 'md' },
    { type: 'text', text: event.summary || '(タイトルなし)', weight: 'bold', size: 'lg', wrap: true, margin: 'lg' },
    { type: 'text', text: timestamp, size: 'xs', color: '#999999', margin: 'md' },
    { type: 'text', text: event.id, size: 'xs', color: '#999999', wrap: true, margin: 'xs' },
  ];
}

function createInfoRow(label, value) {
  return {
    type: 'box',
    layout: 'baseline',
    contents: [
      { type: 'text', text: label, color: '#999999', size: 'sm', flex: 1 },
      { type: 'text', text: value || '-', size: 'md', flex: 5, wrap: true },
    ],
  };
}


// ============================================================
// Cache
// ============================================================

function loadEventCache() {
  const cacheJson = PropertiesService
    .getScriptProperties()
    .getProperty(CONFIG.eventCachePropertyKey);
  return cacheJson ? JSON.parse(cacheJson) : {};
}

function saveEventCache(cache) {
  PropertiesService
    .getScriptProperties()
    .setProperty(CONFIG.eventCachePropertyKey, JSON.stringify(cache));
}


// ============================================================
// Date Utilities
// ============================================================

function formatEventDateTime(eventDate) {
  if (!eventDate) return '';
  const value = eventDate.dateTime || eventDate.date;
  if (!value) return '';
  return Utilities.formatDate(new Date(value), Session.getScriptTimeZone(), 'yyyy/MM/dd HH:mm');
}

function formatTimestamp(timestamp) {
  return Utilities.formatDate(new Date(timestamp), Session.getScriptTimeZone(), 'yyyy/MM/dd HH:mm:ss');
}

function formatAllDayRange(start, end) {
  const startDate = new Date(start);
  const endDate = new Date(end);

  // Google仕様：endは「翌日（非包含）」なので1日戻す
  endDate.setDate(endDate.getDate() - 1);

  const format = d => Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy/MM/dd');
  const startStr = format(startDate);
  const endStr = format(endDate);

  return startStr === endStr ? `${startStr}（終日）` : `${startStr} 〜 ${endStr}`;
}


// ============================================================
// Test
// ============================================================

function testNotification() {
  sendEventNotification(
    {
      id: 'id',
      summary: '定例ミーティング',
      updated: new Date().toISOString(),
      location: 'location',
      description: 'description',
      htmlLink: 'https://calendar.google.com/',
      start: { dateTime: new Date().toISOString() },
      end: { dateTime: new Date(Date.now() + 3600000).toISOString() },
    },
    '予定追加'
  );
}
