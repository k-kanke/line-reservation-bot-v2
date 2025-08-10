const SHEET_NAME = "conversation_logs";
const DIFY_API_URL = PropertiesService.getScriptProperties().getProperty("DIFY_API_URL");
const DIFY_API_KEY = PropertiesService.getScriptProperties().getProperty("DIFY_API_KEY");
const HOTPEPPER_API_KEY = PropertiesService.getScriptProperties().getProperty("HOTPEPPER_API_KEY");
const LINE_CHANNEL_ACCESS_TOKEN = PropertiesService.getScriptProperties().getProperty("LINE_CHANNEL_ACCESS_TOKEN");
const SHEET_NAME2 = "log";
const PARAM_SHEET = "session_params";
const SESSION_INDEX_SHEET = "session_index";

/**
 * 会話履歴保存
 * @param {string} sessionId
 * @param {string} role - "user" or "assistant"
 * @param {string} message
 */
function saveMessage(sessionId, role, message) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error(`シートが見つかりません: ${SHEET_NAME}`);
  const timestamp = new Date();
  sheet.appendRow([sessionId, role, message, timestamp]);
}

/**
 * 指定sessionIdのユーザー発言だけ取得
 * @param {string} sessionId
 * @return {Array<{role:string,content:string}>}
 */
function getUserMessages(sessionId) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error(`シートが見つかりません: ${SHEET_NAME}`);
  const data = sheet.getDataRange().getValues();
  const userMessages = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (row[0] === sessionId && row[1] === "user") {
      userMessages.push({ role: "user", content: row[2] });
    }
  }
  return userMessages;
}

/**
 * Dify ワークフローAPI呼び出し
 * @param {Array<{role:string,content:string}>} conversation
 * @param {string} userId
 * @return {object} Difyレスポンスのパース済JSON
 */
function callDify(conversation, userId) {
  const conversationText = buildConversationText(conversation);

  const payload = JSON.stringify({
    inputs: {
      conversation_logs: conversationText
    },
    response_mode: "blocking",
    user: String(userId || "anonymous")
  });
  
  const options = {
    method: "post",
    contentType: "application/json",
    payload,
    headers: {
      Authorization: `Bearer ${DIFY_API_KEY}`,
    },
    muteHttpExceptions: true,
  };

  const response = UrlFetchApp.fetch(DIFY_API_URL, options);
  if (response.getResponseCode() !== 200) {
    // saveLogs(`DifyError: ${response.getResponseCode()} ${response.getContentText()}`);
    throw new Error("Dify API エラー: " + response.getContentText());
  }
  const json = JSON.parse(response.getContentText());
  // saveLogs(`DifyOK: ${JSON.stringify(json)}`);
  return json;
}

function buildConversationText(conversation) {
  if (!Array.isArray(conversation)) return String(conversation);
  return conversation.map(m => `${m.content}`).join('\n');
}

/**
 * LINEなどからのメッセージ受付メイン関数例
 * @param {string} sessionId
 * @param {string} message
 * @return {string} ユーザーに返すメッセージテキスト
 */
function handleIncomingMessage(sessionId, message, scopeKey) {
  // トリガー「@bot」: セッション初期化＆案内メッセージ
  if (message === '@bot') {
    const { newSid } = finishCurrentSession(scopeKey) 
    return "飲食店アシスタントへようこそ！検索したい時は『@do』と送ってYo!";
  }

  if (message === '@fin') {
    const { oldSid, newSid } = finishCurrentSession(scopeKey);
    return "予約セッションを完了してリセット完了！";
  }

  // トリガー「@do」: 条件が揃っていれば検索、なければ促す
  if (message === '@do') {
    const saved = getParams(sessionId);
    const hpParams = toHotpepperParams(saved);
    // 最低限、何かしらの条件があるか判定（なければ促す）
    if (!hpParams.large_area && !hpParams.genre && !hpParams.keyword) {
      return "検索条件がまだ揃っていないよ。場所やジャンルを教えて！";
    }
    const hotpepperResult = callHotpepper(hpParams);
    const replyText = formatHotpepperResults(hotpepperResult);
    saveMessage(sessionId, "assistant", replyText);
    return replyText;
  }

  // それ以外は通常の会話フロー
  saveMessage(sessionId, "user", message);

  // ユーザー発言だけを抽出してDifyへ渡す
  const conversation = getUserMessages(sessionId);
  // saveLogs(`conversationForDify length=${conversation.length}`);

  // Difyに会話履歴を渡して解析・返答をもらう
  const difyResp = callDify(conversation, sessionId);

  // Difyからのレスポンスから現在の条件パラメータを保存する
  const params = extractSearchParamsFromDify(difyResp);
  if (params) setParams(sessionId, {...getParams(sessionId), ...params});
  // saveLogs("savedParams="+JSON.stringify(params))

  const replyTextRaw = extractReplyFromDify(difyResp);
  // saveLogs(replyTextRaw)
  const replyText = (replyTextRaw && String(replyTextRaw).trim()) ? String(replyTextRaw) : "（応答が空でした）";
  // saveLogs(replyText)

  // LINEの1メッセージは最大2000文字なので念のため切る
  const replyForLine = replyText.length > 2000 ? replyText.slice(0, 2000) : replyText;

  // DifyからのBot返答を保存
  saveMessage(sessionId, "assistant", replyForLine);

  // Difyのbot_resを返す
  return replyForLine;
}

function extractReplyFromDify(resp) {
  return (
    resp?.data?.outputs?.structured_output?.bot_res ||
    resp?.data?.outputs?.reply ||
    resp?.data?.outputs?.text ||
    ""
  );
}

/**
 * Hotpepperの検索結果を簡単に文字列整形する例
 * @param {object} hotpepperResult
 * @return {string}
 */
function formatHotpepperResults(hotpepperResult) {
  if (!hotpepperResult.results || !hotpepperResult.results.shop) {
    return "申し訳ありません。条件に合うお店が見つかりませんでした。";
  }
  const shops = hotpepperResult.results.shop;
  let text = `検索結果：${shops.length}件見つかりました。\n`;
  shops.slice(0, 5).forEach((shop, i) => {
    text += `\n${i + 1}. ${shop.name} (${shop.address})\n${shop.urls.pc}\n`;
  });
  return text;
}


/**
 * Webhookエントリポイント（doPost）
 * LINEのPOSTリクエストを受けて処理し、返信を返す
 */
function doPost(e) {
  try {
    const json = JSON.parse(e.postData.contents);
    const events = json.events;
    if (!events || events.length === 0) return;

    for (const event of events) {
      if (event.type === "message" && event.message.type === "text") {
        const scopeKey = getSessionIdFromEventSource(event.source);
        const sessionId = getActiveSessionId(scopeKey);
        const userMessage = event.message.text;

        // 会話処理して返信テキストを得る
        let replyText = "";
        try {
          replyText = handleIncomingMessage(sessionId, userMessage, scopeKey);
        } catch (innerErr) {
          console.error("handleIncomingMessage error:", innerErr);
          replyText = "ごめん！今うまく処理できなかった。もう一度送ってくれる？";
        }

        // LINEへ返信
        replyToLine(event.replyToken, replyText);
      }
    }
  } catch (err) {
    console.error("Webhook処理エラー: " + err);
  }

  return ContentService.createTextOutput("ok");
}

function getSessionIdFromEventSource(source) {
  return source.groupId || source.roomId || source.userId;
}

/**
 * LINEへ返信メッセージを送る
 * @param {string} replyToken
 * @param {string} message
 */
function replyToLine(replyToken, message) {
  const url = "https://api.line.me/v2/bot/message/reply";
  const payload = JSON.stringify({
    replyToken: replyToken,
    messages: [{ type: "text", text: message }],
  });

  const options = {
    method: "post",
    contentType: "application/json",
    payload: payload,
    headers: {
      Authorization: "Bearer " + LINE_CHANNEL_ACCESS_TOKEN,
    },
    muteHttpExceptions: true,
  };

  const response = UrlFetchApp.fetch(url, options);
  if (response.getResponseCode() !== 200) {
    console.error("LINE返信エラー: " + response.getContentText());
  }
}

/**
 * Hotpepper API呼び出し
 * @param {object} parameters - Difyから受け取った検索パラメータ
 * @return {object} Hotpepper APIのパース済レスポンス
 */
function callHotpepper(parameters) {
  const baseUrl = "https://webservice.recruit.co.jp/hotpepper/gourmet/v1/";
  const queryParams = {
    key: HOTPEPPER_API_KEY,
    format: "json",
    middle_area: parameters.location || "",
    genre: parameters.genre || "",
    keyword: parameters.keyword || "",
    // peopleやbudgetはAPIに応じてパラメータ設定。例としてparamsコメント
    // budget_max: parameters.budget || "",
    // party: parameters.people || "",
  };

  const queryString = Object.entries(queryParams)
    .filter(([_, v]) => v !== "")
    .map(([k, v]) => `${encodeURIComponent(k)}=${encodeURIComponent(v)}`)
    .join("&");

  const url = `${baseUrl}?${queryString}`;
  const response = UrlFetchApp.fetch(url);
  if (response.getResponseCode() !== 200) {
    throw new Error("Hotpepper API エラー: " + response.getContentText());
  }
  return JSON.parse(response.getContentText());
}

// Difyのレスポンスから検索に必要なパラメータを抽出
function extractSearchParamsFromDify(resp) {
  const p = resp?.data?.outputs?.structured_output?.parameters;
  if (!p) return null;

  const norm = v => {
    if (v == null) return "";
    const s = String(v).trim();
    return (s === "未指定" || s === "undefined" || s === "null") ? "" : s;
  };

  return {
    location:      norm(p.location),
    genre:         norm(p.genre),
    people:        p.people ?? null,
    budget:        p.budget ?? null,
  };
}

function ensureParamSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(PARAM_SHEET);
  if (!sh) {
    sh = ss.insertSheet(PARAM_SHEET);
    sh.appendRow(["sessionId", "json", "updatedAt"]);
  }
  return sh;
}

function setParams(sessionId, paramsObj) {
  const sh = ensureParamSheet_();
  const last = sh.getLastRow();
  // 既存検索
  let row = -1;
  if (last >= 2) {
    const vals = sh.getRange(2, 1, last - 1, 1).getValues(); // sessionId列
    for (let i = 0; i < vals.length; i++) {
      if (vals[i][0] === sessionId) { row = i + 2; break; }
    }
  }
  const json = JSON.stringify(paramsObj);
  if (row === -1) {
    sh.appendRow([sessionId, json, new Date()]);
  } else {
    sh.getRange(row, 2).setValue(json);
    sh.getRange(row, 3).setValue(new Date());
  }
}

function getParams(sessionId) {
  const sh = ensureParamSheet_();
  const last = sh.getLastRow();
  if (last < 2) return {};
  const vals = sh.getRange(2, 1, last - 1, 2).getValues(); // sessionId, json
  for (let i = 0; i < vals.length; i++) {
    if (vals[i][0] === sessionId) {
      try { return JSON.parse(vals[i][1] || "{}"); } catch (_) { return {}; }
    }
  }
  return {};
}

function toHotpepperParams(p) {
  const out = {};
  if (!p || typeof p !== "object") return out;

  // コードがあれば優先
  if (p.large_area_code) out.large_area = p.large_area_code;
  if (p.genre_code) out.genre = p.genre_code;

  // コードが無い場合はキーワードで検索
  const kw = [];
  if (p.location) kw.push(p.location);
  if (p.genre && !p.genre_code) kw.push(p.genre);
  if (p.keyword) kw.push(p.keyword);
  if (kw.length) out.keyword = kw.join(" ");

  return out;
}

function ensureSessionIndex_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SESSION_INDEX_SHEET);
  if (!sh) {
    sh = ss.insertSheet(SESSION_INDEX_SHEET);
    sh.appendRow(["scopeKey", "activeSessionId", "updatedAt"]);
  }
  return sh;
}

function scopeKeyFromSource(source) {
  return source.groupId || source.roomId || source.userId;
}

function getActiveSessionId(scopeKey) {
  const sh = ensureSessionIndex_();
  const last = sh.getLastRow();
  if (last >= 2) {
    const vals = sh.getRange(2,1,last-1,2).getValues(); // scopeKey, activeSessionId
    for (let i=0; i<vals.length; i++) {
      if (vals[i][0] === scopeKey) return vals[i][1];
    }
  }
  const sid = `${scopeKey}#${Utilities.getUuid().slice(0,8)}`;
  sh.appendRow([scopeKey, sid, new Date()]);
  return sid;
}

function finishCurrentSession(scopeKey) {
  const sh = ensureSessionIndex_();
  const last = sh.getLastRow();
  let row = -1, oldSid = null;
  if (last >= 2) {
    const vals = sh.getRange(2,1,last-1,2).getValues(); // scopeKey, activeSessionId
    for (let i=0;i<vals.length;i++){
      if (vals[i][0] === scopeKey) { row = i+2; oldSid = vals[i][1]; break; }
    }
  }
  const newSid = `${scopeKey}#${Utilities.getUuid().slice(0,8)}`;
  if (row === -1) {
    sh.appendRow([scopeKey, newSid, new Date()]);
  } else {
    sh.getRange(row,2).setValue(newSid);
    sh.getRange(row,3).setValue(new Date());
  }

  // 旧セッションのパラメータを削除（会話ログも消したいなら同様に実装）
  if (oldSid) deleteParams(oldSid);
  // deleteConversationLogs(oldSid); // 任意で実装

  return { oldSid, newSid };
}

// 旧セッションのパラメータ行を削除
function deleteParams(sessionId) {
  const sh = ensureParamSheet_(); // 以前の関数そのまま利用
  const last = sh.getLastRow();
  for (let r = last; r >= 2; r--) {
    if (sh.getRange(r,1).getValue() === sessionId) {
      sh.deleteRow(r);
      break;
    }
  }
}



// debug log
function saveLogs(message) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME2);
    if (!sheet) {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const newSheet = ss.insertSheet(SHEET_NAME2);
      newSheet.getRange(1,1).setValue("message");
    }
    const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME2);

    let text;
    if (typeof message === "string") {
      text = message;
    } else {
      try {
        text = JSON.stringify(message);
      } catch (e) {
        text = String(message);
      }
    }
    s.appendRow([text]);
  } catch (e) {
    console.error("saveLogs failed:", e);
  }
}