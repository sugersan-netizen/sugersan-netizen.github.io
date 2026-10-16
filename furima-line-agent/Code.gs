/**
 * フリマ夜間コメント返信案エージェント（Google Apps Script）
 *
 * 18:00〜翌6:00 の間、Gmail に届いたフリマサイトの「コメント通知メール」を検知し、
 * Claude が返信案を作成して LINE に送ります。実際の返信はご自身で行ってください。
 *
 * 必要なスクリプトプロパティ（プロジェクトの設定 → スクリプト プロパティ）:
 *   ANTHROPIC_API_KEY   … Claude API キー
 *   LINE_CHANNEL_TOKEN  … LINE Messaging API のチャネルアクセストークン（長期）
 *   LINE_USER_ID        … 送信先（あなた）の LINE ユーザーID（U から始まる）
 */

const CONFIG = {
  // 通知メールを探す Gmail 検索条件。届いた通知メールの差出人・件名に合わせて調整してください。
  GMAIL_QUERY: '(from:mercari OR from:fril OR from:rakuma) subject:コメント newer_than:2d',
  NIGHT_START_HOUR: 18, // この時刻以降（18:00〜）
  NIGHT_END_HOUR: 6,    // この時刻より前（〜5:59）
  TIME_ZONE: 'Asia/Tokyo',
  MODEL: 'claude-opus-5-5',
  ITEM_SHEET: '商品情報',
  LOG_SHEET: 'ログ',
  MAX_BODY_CHARS: 6000, // 通知メール末尾の定型文が長い場合に備えた上限
};

const SELLER_RULES = `あなたはフリマアプリの出品者のアシスタントです。購入希望者からのコメントに対する返信案を作ります。
ルール:
- 丁寧でやわらかい、フリマで一般的な口調。冒頭は「コメントありがとうございます。」など。200文字以内。
- 商品情報に書かれている事実だけを使う。情報がない質問には推測で答えず「確認して改めてご連絡いたします」とする。
- 値下げ交渉は「値下げ下限」を絶対に下回らない。下限が空欄なら金額を約束せず「検討してご連絡いたします」とする。
- 取り置き・専用出品・他サイトでの取引・連絡先交換の依頼は承諾しない。必要なら urgent を true にする。
- 返信案は出品者がそのままコピーして送れる文面だけにする（説明や注釈を混ぜない）。
- メールがコメント通知でない場合は is_comment を false にする。`;

const RESULT_SCHEMA = {
  type: 'object',
  properties: {
    is_comment: { type: 'boolean' },
    item_name: { type: 'string' },
    item_url: { type: 'string' },
    commenter: { type: 'string' },
    comment: { type: 'string' },
    category: { type: 'string', enum: ['質問', '値下げ交渉', '購入希望', '取り置き・専用', 'その他'] },
    urgent: { type: 'boolean' },
    reply: { type: 'string' },
    note_for_seller: { type: 'string' },
  },
  required: ['is_comment', 'item_name', 'item_url', 'commenter', 'comment', 'category', 'urgent', 'reply', 'note_for_seller'],
  additionalProperties: false,
};

/** 10分おきのトリガーから呼ばれるメイン処理 */
function checkComments() {
  if (!isNightTime_()) return;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30 * 1000)) return;
  try {
    const done = loadProcessedIds_();
    const itemsText = loadItemsText_();
    const threads = GmailApp.search(CONFIG.GMAIL_QUERY, 0, 20);

    threads.forEach(function (thread) {
      thread.getMessages().forEach(function (msg) {
        const id = msg.getId();
        if (done.has(id)) return;

        let result;
        try {
          result = draftReply_(msg, itemsText);
        } catch (e) {
          // 失敗したメールは記録しないので、次回のトリガーで再挑戦します
          console.error('返信案の作成に失敗: ' + id + ' ' + e);
          return;
        }

        if (result.is_comment) pushLine_(buildLineMessages_(result));
        appendLog_(id, msg, result);
        done.add(id);
      });
    });
  } finally {
    lock.releaseLock();
  }
}

function isNightTime_() {
  const hour = Number(Utilities.formatDate(new Date(), CONFIG.TIME_ZONE, 'H'));
  return hour >= CONFIG.NIGHT_START_HOUR || hour < CONFIG.NIGHT_END_HOUR;
}

/** Claude に通知メールを読ませて、コメント内容の抽出と返信案の作成を行う */
function draftReply_(msg, itemsText) {
  const body = msg.getPlainBody().slice(0, CONFIG.MAX_BODY_CHARS);
  const payload = {
    model: CONFIG.MODEL,
    max_tokens: 8000,
    fallbacks: 'default',
    output_config: {
      effort: 'low',
      format: { type: 'json_schema', schema: RESULT_SCHEMA },
    },
    system: SELLER_RULES + '\n\n# 出品中の商品情報\n' + itemsText,
    messages: [{
      role: 'user',
      content: '以下はフリマサイトから届いた通知メールです。\n\n件名: ' + msg.getSubject() + '\n\n本文:\n' + body,
    }],
  };

  const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post',
    contentType: 'application/json',
    headers: {
      'x-api-key': getProp_('ANTHROPIC_API_KEY'),
      'anthropic-version': '2023-06-01',
      'anthropic-beta': 'server-side-fallback-2026-07-01',
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true,
  });

  const code = res.getResponseCode();
  if (code !== 200) throw new Error('Claude API エラー ' + code + ': ' + res.getContentText());

  const data = JSON.parse(res.getContentText());
  if (data.stop_reason === 'refusal') throw new Error('Claude が応答を拒否しました');
  const text = data.content.filter(function (b) { return b.type === 'text'; }).map(function (b) { return b.text; }).join('');
  return JSON.parse(text);
}

/** LINE に送るメッセージ（情報 + コピー用の返信案）を作る */
function buildLineMessages_(r) {
  const head = (r.urgent ? '⚠️要確認 ' : '') + '💬 新しいコメント【' + r.category + '】';
  const lines = [
    head,
    '商品: ' + r.item_name,
    r.commenter ? '相手: ' + r.commenter : '',
    'コメント: ' + r.comment,
    r.note_for_seller ? 'メモ: ' + r.note_for_seller : '',
    r.item_url,
  ].filter(Boolean);
  lines.push('', '↓次のメッセージが返信案です（長押しでコピー）');
  return [lines.join('\n'), r.reply];
}

/** LINE Messaging API のプッシュメッセージで自分に送る */
function pushLine_(texts) {
  const messages = texts.map(function (t) { return { type: 'text', text: t.slice(0, 5000) }; });
  const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + getProp_('LINE_CHANNEL_TOKEN') },
    payload: JSON.stringify({ to: getProp_('LINE_USER_ID'), messages: messages }),
    muteHttpExceptions: true,
  });
  if (res.getResponseCode() !== 200) {
    throw new Error('LINE 送信エラー ' + res.getResponseCode() + ': ' + res.getContentText());
  }
}

// ---------- スプレッドシート ----------

function loadItemsText_() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(CONFIG.ITEM_SHEET);
  const rows = sheet.getDataRange().getValues();
  const header = rows.shift();
  return rows
    .filter(function (row) { return row[0] !== ''; })
    .map(function (row) {
      return '- ' + header.map(function (h, i) { return h + ': ' + row[i]; }).join(' / ');
    })
    .join('\n') || '（登録なし）';
}

function loadProcessedIds_() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(CONFIG.LOG_SHEET);
  const last = sheet.getLastRow();
  if (last < 2) return new Set();
  return new Set(sheet.getRange(2, 1, last - 1, 1).getValues().map(function (r) { return String(r[0]); }));
}

function appendLog_(id, msg, r) {
  SpreadsheetApp.getActive().getSheetByName(CONFIG.LOG_SHEET).appendRow([
    id, new Date(), msg.getSubject(), r.is_comment ? '通知済み' : '対象外',
    r.item_name, r.category, r.comment, r.reply,
  ]);
}

function getProp_(key) {
  const v = PropertiesService.getScriptProperties().getProperty(key);
  if (!v) throw new Error('スクリプトプロパティ ' + key + ' が未設定です');
  return v;
}

// ---------- 初期設定・テスト用（エディタから手動で実行） ----------

/** シートの作成と、10分おきのトリガー登録を行う */
function setup() {
  const ss = SpreadsheetApp.getActive();
  if (!ss.getSheetByName(CONFIG.ITEM_SHEET)) {
    ss.insertSheet(CONFIG.ITEM_SHEET).appendRow(['商品名', '出品価格', '状態', '値下げ下限', '発送目安', 'サイズ・補足']);
  }
  if (!ss.getSheetByName(CONFIG.LOG_SHEET)) {
    ss.insertSheet(CONFIG.LOG_SHEET).appendRow(['メールID', '処理日時', '件名', '結果', '商品', '種類', 'コメント', '返信案']);
  }
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'checkComments') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('checkComments').timeBased().everyMinutes(10).create();
}

/** LINE に届くか確認する */
function testLine() {
  pushLine_(['✅ フリマ返信エージェントのテスト送信です']);
}

/** 架空のコメントで返信案の作成から LINE 送信まで試す（時間帯の制限なし） */
function testDraft() {
  const fakeMsg = {
    getSubject: function () { return '【テスト】商品にコメントがつきました'; },
    getPlainBody: function () {
      return 'あなたの出品した商品「' + firstItemName_() + '」にコメントがつきました。\n\n' +
        'はなこ さん: はじめまして。こちら500円お値下げしていただくことは可能でしょうか？';
    },
  };
  const result = draftReply_(fakeMsg, loadItemsText_());
  console.log(JSON.stringify(result, null, 2));
  pushLine_(buildLineMessages_(result));
}

function firstItemName_() {
  const v = SpreadsheetApp.getActive().getSheetByName(CONFIG.ITEM_SHEET).getRange(2, 1).getValue();
  return v || 'テスト商品';
}
