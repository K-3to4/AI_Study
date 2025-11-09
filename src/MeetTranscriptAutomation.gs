/**
 * Google Apps Script to summarize Google Meet transcripts, store summaries,
 * recommend connectors, and notify Slack.
 *
 * Configure the constants in CONFIG to match your environment.
 */
const CONFIG = {
  transcriptFolderId: 'PUT_DRIVE_FOLDER_ID_HERE',
  summarySheetId: 'PUT_SUMMARY_SHEET_ID_HERE',
  summarySheetName: 'Summaries',
  candidatesSheetId: 'PUT_CANDIDATES_SHEET_ID_HERE',
  candidatesSheetName: 'Candidates',
  slackWebhookUrl: 'https://hooks.slack.com/services/...',
  geminiApiKey: 'PUT_GEMINI_API_KEY_HERE',
  geminiModel: 'gemini-pro',
  summaryHeaders: ['Timestamp', 'Speaker', 'Summary', 'KeyPoints', 'ActionItems']
};

/**
 * Triggered when a transcript file is added to the Drive folder via a
 * Google Drive "on file create" installable trigger.
 *
 * @param {Object} event Google Apps Script event payload
 */
function onMeetTranscriptCreated(event) {
  try {
    const fileId = extractFileId_(event);
    if (!fileId) {
      console.warn('Could not determine fileId from event', JSON.stringify(event));
      return;
    }

    if (!isFileInConfiguredFolder_(fileId)) {
      console.log('Ignoring file outside configured folder', fileId);
      return;
    }

    const transcriptText = downloadTranscript_(fileId);
    const summary = summarizeTranscript_(transcriptText);
    const summaryRow = saveSummaryToSheet_(summary);
    const recommended = findRecommendedContact_(summary);
    const introduction = generateIntroduction_(summary, recommended);
    postToSlack_(summaryRow, recommended, introduction);
  } catch (error) {
    console.error('Failed to process transcript', error);
    notifySlackOfError_(error);
    throw error;
  }
}

/**
 * Extracts a Drive fileId from a Drive trigger event payload.
 * @param {Object} event
 * @return {string|null}
 */
function extractFileId_(event) {
  if (event && event.drive && event.drive.activeId) {
    return event.drive.activeId;
  }
  if (event && event.resource && event.resource.id) {
    return event.resource.id;
  }
  return null;
}

/**
 * Validates that the file exists within the configured transcript folder.
 * @param {string} fileId
 * @return {boolean}
 */
function isFileInConfiguredFolder_(fileId) {
  if (!CONFIG.transcriptFolderId) {
    return true;
  }
  const file = DriveApp.getFileById(fileId);
  const folders = file.getParents();
  while (folders.hasNext()) {
    if (folders.next().getId() === CONFIG.transcriptFolderId) {
      return true;
    }
  }
  return false;
}

/**
 * Downloads the transcript text from Drive, assuming a text-based format.
 * @param {string} fileId
 * @return {string}
 */
function downloadTranscript_(fileId) {
  const file = DriveApp.getFileById(fileId);
  const blob = file.getBlob();
  const charset = blob.getDataAsString('utf-8');
  return charset.trim();
}

/**
 * Summarizes the transcript with Gemini.
 * @param {string} transcriptText
 * @return {{timestamp: string, speaker: string, summary: string, keyPoints: string, actionItems: string}}
 */
function summarizeTranscript_(transcriptText) {
  const prompt = 'You are an assistant that creates structured meeting summaries.' +
    '\nReturn a JSON object with the keys: timestamp (ISO8601), speaker, summary, keyPoints (array), actionItems (array).' +
    '\nFocus on the main attendee that should receive an introduction.' +
    '\nTranscript:\n' + transcriptText;
  const response = callGeminiText_(prompt);
  const data = parseGeminiJson_(response, ['timestamp', 'speaker', 'summary', 'keyPoints', 'actionItems']);
  return {
    timestamp: data.timestamp || new Date().toISOString(),
    speaker: data.speaker || 'Unknown',
    summary: data.summary || '',
    keyPoints: Array.isArray(data.keyPoints) ? data.keyPoints.join('\n') : String(data.keyPoints || ''),
    actionItems: Array.isArray(data.actionItems) ? data.actionItems.join('\n') : String(data.actionItems || '')
  };
}

/**
 * Saves the summary to the configured spreadsheet.
 * @param {Object} summary
 * @return {Object} The row data that was inserted.
 */
function saveSummaryToSheet_(summary) {
  const sheet = getSheet_(CONFIG.summarySheetId, CONFIG.summarySheetName);
  const header = CONFIG.summaryHeaders;
  if (!validateSheetHeader_(sheet, header)) {
    sheet.getRange(1, 1, 1, header.length).setValues([header]);
  }
  const row = [summary.timestamp, summary.speaker, summary.summary, summary.keyPoints, summary.actionItems];
  sheet.appendRow(row);
  return {
    timestamp: summary.timestamp,
    speaker: summary.speaker,
    summary: summary.summary,
    keyPoints: summary.keyPoints,
    actionItems: summary.actionItems,
    rowNumber: sheet.getLastRow()
  };
}

/**
 * Finds a recommended contact from the candidates sheet based on keyword overlap.
 * @param {Object} summary
 * @return {{name: string, profile: string, keywords: string[]}|null}
 */
function findRecommendedContact_(summary) {
  const sheet = getSheet_(CONFIG.candidatesSheetId, CONFIG.candidatesSheetName);
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) {
    return null;
  }
  const headers = values[0];
  const nameIdx = headers.indexOf('Name');
  const profileIdx = headers.indexOf('Profile');
  const keywordIdx = headers.indexOf('Keywords');
  if (nameIdx === -1 || profileIdx === -1 || keywordIdx === -1) {
    throw new Error('Candidates sheet must contain Name, Profile, Keywords columns.');
  }

  const summaryText = [summary.summary, summary.keyPoints, summary.actionItems].join(' ').toLowerCase();
  let best = null;
  let bestScore = -1;
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const keywords = String(row[keywordIdx] || '').toLowerCase().split(/[,\s]+/).filter(Boolean);
    if (!keywords.length) {
      continue;
    }
    const score = keywords.reduce((acc, keyword) => acc + (summaryText.includes(keyword) ? 1 : 0), 0);
    if (score > bestScore) {
      bestScore = score;
      best = {
        name: row[nameIdx],
        profile: row[profileIdx],
        keywords: keywords
      };
    }
  }
  return best;
}

/**
 * Generates an introduction text tailored to the recommended contact.
 * @param {Object} summary
 * @param {Object} contact
 * @return {string}
 */
function generateIntroduction_(summary, contact) {
  if (!contact) {
    return '該当する候補者が見つかりませんでした。';
  }
  const prompt = '次の情報に基づいて、Slackで共有する他己紹介文を日本語で200字以内に作成してください。' +
    '\n- 会話の要約: ' + summary.summary +
    '\n- キーポイント: ' + summary.keyPoints +
    '\n- 推薦対象者: ' + contact.name +
    '\n- プロフィール: ' + contact.profile +
    '\n- キーワード: ' + contact.keywords.join(', ') +
    '\n紹介文は親しみやすく、行動提案を含めてください。';
  const response = callGeminiText_(prompt);
  const text = parseGeminiText_(response);
  return text.trim();
}

/**
 * Posts a message to Slack summarizing the result.
 * @param {Object} summaryRow
 * @param {Object} contact
 * @param {string} introduction
 */
function postToSlack_(summaryRow, contact, introduction) {
  if (!CONFIG.slackWebhookUrl || CONFIG.slackWebhookUrl.indexOf('hooks.slack.com') === -1) {
    console.warn('Slack webhook URL is not configured.');
    return;
  }
  const blocks = [
    {
      type: 'section',
      text: {
        type: 'mrkdwn',
        text: `*新しいGoogle Meetのサマリーが追加されました*\n*担当者:* ${summaryRow.speaker}\n*要約:* ${summaryRow.summary}`
      }
    },
    {
      type: 'section',
      text: {
        type: 'mrkdwn',
        text: `*推奨コネクタ:* ${contact ? contact.name : 'なし'}\n${introduction}`
      }
    }
  ];
  const payload = JSON.stringify({ blocks: blocks });
  UrlFetchApp.fetch(CONFIG.slackWebhookUrl, {
    method: 'post',
    contentType: 'application/json; charset=utf-8',
    payload: payload,
    muteHttpExceptions: true
  });
}

/**
 * Notifies Slack about an error (optional).
 * @param {Error} error
 */
function notifySlackOfError_(error) {
  if (!CONFIG.slackWebhookUrl || CONFIG.slackWebhookUrl.indexOf('hooks.slack.com') === -1) {
    return;
  }
  const payload = JSON.stringify({
    text: `Google Meet transcript processing failed: ${error && error.message ? error.message : error}`
  });
  UrlFetchApp.fetch(CONFIG.slackWebhookUrl, {
    method: 'post',
    contentType: 'application/json; charset=utf-8',
    payload: payload,
    muteHttpExceptions: true
  });
}

/**
 * Retrieves a sheet by ID and name, creating the sheet if missing.
 * @param {string} spreadsheetId
 * @param {string} sheetName
 * @return {GoogleAppsScript.Spreadsheet.Sheet}
 */
function getSheet_(spreadsheetId, sheetName) {
  const ss = SpreadsheetApp.openById(spreadsheetId);
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }
  return sheet;
}

/**
 * Validates that the sheet header matches the expected header.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {string[]} header
 * @return {boolean}
 */
function validateSheetHeader_(sheet, header) {
  const currentHeader = sheet.getRange(1, 1, 1, header.length).getValues()[0];
  return header.every((value, index) => currentHeader[index] === value);
}

/**
 * Calls the Gemini API with a text prompt and returns the parsed JSON.
 * @param {string} prompt
 * @return {Object}
 */
function callGeminiText_(prompt) {
  const url = `https://generativelanguage.googleapis.com/v1beta/models/${CONFIG.geminiModel}:generateContent`;
  const payload = {
    contents: [{
      role: 'user',
      parts: [{ text: prompt }]
    }]
  };
  const response = UrlFetchApp.fetch(url + '?key=' + encodeURIComponent(CONFIG.geminiApiKey), {
    method: 'post',
    contentType: 'application/json; charset=utf-8',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  if (response.getResponseCode() >= 300) {
    throw new Error('Gemini API error: ' + response.getContentText());
  }
  return JSON.parse(response.getContentText());
}

/**
 * Parses Gemini JSON response expecting a text part containing JSON.
 * @param {Object} response
 * @param {string[]} keys
 * @return {Object}
 */
function parseGeminiJson_(response, keys) {
  const text = parseGeminiText_(response);
  try {
    const data = JSON.parse(text);
    const filtered = {};
    keys.forEach(key => {
      filtered[key] = data[key];
    });
    return filtered;
  } catch (err) {
    throw new Error('Failed to parse JSON from Gemini response: ' + text);
  }
}

/**
 * Extracts the first text part from a Gemini response.
 * @param {Object} response
 * @return {string}
 */
function parseGeminiText_(response) {
  const candidates = response && response.candidates;
  if (!candidates || !candidates.length) {
    throw new Error('Gemini response missing candidates');
  }
  const parts = candidates[0].content && candidates[0].content.parts;
  if (!parts || !parts.length || !parts[0].text) {
    throw new Error('Gemini response missing text parts');
  }
  return parts[0].text;
}
