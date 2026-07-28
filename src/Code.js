// ============================================================
// 🧰 EC注文・入金管理 v22（段階1: 発送日の手入力シート生成のみ）
//  v22-1: 複数明細の注文を「📝 発送日の手入力」に明細ごとに書き出す
//         既存の手入力（発送日）は保持し、新規注文だけ追記
//         予約+通常混在 or 再送系を🔴ハイライト
//         ※この段階では集計には未反映（見た目と使い勝手の確認用）
// ============================================================
let FY_START = new Date(2026, 2, 1);
let FY_END   = new Date(2027, 1, 28);

const SH_ORDERS  = '📋 元データ貼付';
const SH_PAY_SP  = '💰 Shopify入金貼付';
const SH_PAY_KM  = '💰 KOMOJU入金貼付';
const SH_MASTER  = '📦 商品基礎データ';
const SH_DETAIL  = '📑 注文明細';
const SH_COUNT   = '📊 個数集計';
const SH_BREAK   = '🔍 発送内訳';
const SH_CHECK   = '⚠️ 要確認リスト';
const SH_SETTINGS = '⚙️ 設定';
const SH_LOG     = '📜 更新ログ';
const SH_SHIPDATE = '📝 発送日の手入力';

const COLOR_MULTI  = '#fde9d9';
const COLOR_NEWPRD = '#fff2a8';
const COLOR_REDROW = '#fce8e6';
const HEADER_BG = '#3d5a99', HEADER_FG = '#ffffff';
const STRIPE_BG = '#f4f7fb', FEE_BG = '#e3eefc';
const STATUS_COLORS = { '✅': '#e6f4ea', '🔴': '#fce8e6', '🟡': '#fef7e0', '🟠': '#fce5cd', '❌': '#ececec', '🔵': '#e8f0fe' };
const KEY_SEP = '｜';
const SCHED_RE = /(順次)?(出荷|発送|お届け)|^\d{4}年\d{1,2}月|^\d{1,2}月(上旬|中旬|下旬)?|^\d{1,2}\/\d{1,2}/;
const SIZE_RE  = /^(XS|S|M|L|XL|XXL|2XL|3XL|\d{2,3}\s*(cm|㎝|センチ))\s*(サイズ)?$/i;
// 予約系・再送系の検出(手入力シートの抽出用。広めに取る)
const RESV_RE   = /発送予定|順次|お届け|発送分|上旬|中旬|下旬|\d{1,2}\/\d{1,2}|\d{1,2}月|予約|〜発送|～発送|以降|頃|週発送/;
const RESHIP_RE = /再配送|再送/;

const DEFAULT_FEE_NAMES = ['送料','再送料','再配送料','再配送','再送料（ヤマト運輸）','返送手数料','佐川返送時徴収金','佐川再送料','追加送料'];
let FEE_SET = {};
let SPECIAL_LABELS_RT = [];

const CHEERS = [
  '今日もおつかれさまです、無理しないでね 🍵',
  '毎月の集計、頑張っててえらい!! 🌸',
  'コツコツ処理、ちゃんと積み上がってます ✨',
  'ここまでのチェックお見事です 👏',
  'おつかれさまです、何か飲んでくださいね〜 ☕',
  '今月もきっちり締めていきましょう 💪',
];

const SEED_MASTER = [
  ['送料', 0, 0, '送料系'],
  ['再送料', 450, 0, '送料系'],
  ['再配送料', 1500, 0, '送料系'],
  ['再配送', 1500, 0, '送料系'],
  ['再送料（ヤマト運輸）', 800, 0, '送料系'],
  ['返送手数料', 150, 0, '送料系'],
  ['佐川返送時徴収金', 970, 0, '送料系'],
  ['佐川再送料', 700, 0, '送料系'],
  ['追加送料', 250, 0, '送料系'],
  ['出汁の地図（30包入り）', 3380, 0.08, '商品'],
  ['出汁の地図（30包入り）', 3680, 0.08, '商品'],
  ['出汁の里（30包入り）', 3380, 0.08, '商品'],
];

function onOpen() {
  SpreadsheetApp.getUi().createMenu('🧰 業務ツール')
    .addItem('🔄 全シート更新', 'refreshAll')
    .addItem('📸 個数集計スナップショット保存', 'saveSnapshot')
    .addItem('📖 使い方', 'showUsage')
    .addToUi();
}

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const defs = [
    [SH_ORDERS, ['(Shopify注文エクスポートを全期間で貼り付け)'], '#4285f4'],
    [SH_PAY_SP, ['(Shopify財務>トランザクションのエクスポートをそのまま貼り付け)'], '#34a853'],
    [SH_PAY_KM, ['(KOMOJU精算>レポートを貼り付け。振込確定後にDL)'], '#34a853'],
    [SH_MASTER, ['商品名', '税込単価', '税率', '区分'], '#fbbc04'],
    [SH_DETAIL, [], '#a142f4'],
    [SH_COUNT,  [], '#a142f4'],
    [SH_BREAK,  [], '#a142f4'],
    [SH_CHECK,  [], '#ea4335'],
    [SH_SHIPDATE, [], '#ff6d00'],
  ];
  for (const [name, hdr, color] of defs) {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (hdr.length && sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, hdr.length).setValues([hdr]).setFontWeight('bold');
    }
    sh.setTabColor(color);
  }
  setupSettings_(ss);
  ensureLogSheet_(ss);
  applyMasterValidation_(ss.getSheetByName(SH_MASTER));
}

function setupSettings_(ss) {
  let sh = ss.getSheetByName(SH_SETTINGS);
  if (!sh) sh = ss.insertSheet(SH_SETTINGS);
  sh.setTabColor('#9aa0a6');
  if (sh.getLastRow() === 0) {
    sh.getRange('A1').setValue('⚙️ 設定(経理向け: この画面の値を変えるだけで反映されます)').setFontWeight('bold');
    sh.getRange('A2').setValue('年度開始日');
    sh.getRange('B2').setValue(new Date(2026, 2, 1));
    sh.getRange('A3').setValue('年度終了日');
    sh.getRange('B3').setValue(new Date(2027, 1, 28));
    sh.getRange('A5').setValue('【特別表記ルール】商品名と税込単価が一致したら「追加表記」を商品名の後ろに付けます').setFontWeight('bold');
    sh.getRange('A6:C6').setValues([['商品名', '税込単価', '追加表記']]).setFontWeight('bold').setBackground('#f1f3f4');
    sh.getRange('A7:C7').setValues([['九九 - 和包丁 - 2本セット', 99000, '※サブスク会員限定']]);
    sh.getRange('B2:B3').setNumberFormat('yyyy/mm/dd');
    sh.getRange('B7:B100').setNumberFormat('¥#,##0');
    sh.setColumnWidth(1, 320);
  }
}

function ensureLogSheet_(ss) {
  let sh = ss.getSheetByName(SH_LOG);
  if (!sh) {
    sh = ss.insertSheet(SH_LOG);
    sh.setTabColor('#9aa0a6');
    const hdr = ['実行日時','元データ行数','最新注文日','Shopify入金行数','Shopify最新振込日',
                 'KOMOJU入金行数','KOMOJU最新振込日','明細行数','🔴売掛','🟠一部入金','🟡前受','🔵対象外',
                 '🆕新商品','年度合計数量','送料年度合計','整合性チェック','⚠️警告・メモ'];
    styleHeader_(sh.getRange(1, 1, 1, hdr.length).setValues([hdr]));
    sh.setFrozenRows(1);
    sh.setColumnWidth(17, 400);
  }
  return sh;
}

function seedMaster() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shM = ss.getSheetByName(SH_MASTER);
  if (!shM) { setup(); return seedMaster(); }
  if (shM.getLastRow() > 1) {
    const res = ui.alert('📦 マスタ初期投入',
      '商品基礎データを初期値で置き換えますか?(手入力した税率・並び順・追加商品は消えます)', ui.ButtonSet.YES_NO);
    if (res !== ui.Button.YES) return;
    shM.getRange(2, 1, shM.getMaxRows() - 1, 4).clearContent().setBackground(null);
  }
  shM.getRange(1, 1, 1, 4).setValues([['商品名', '税込単価', '税率', '区分']]);
  shM.getRange(2, 1, SEED_MASTER.length, 4).setValues(SEED_MASTER);
  styleHeader_(shM.getRange(1, 1, 1, 4));
  shM.getRange(2, 2, SEED_MASTER.length, 1).setNumberFormat('¥#,##0');
  shM.getRange(2, 3, SEED_MASTER.length, 1).setNumberFormat('0%');
  applyMasterValidation_(shM);
}

function applyMasterValidation_(shM) {
  if (!shM) return;
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['商品', '送料系'], true).setAllowInvalid(true).build();
  shM.getRange(2, 4, Math.max(shM.getMaxRows() - 1, 1), 1).setDataValidation(rule);
}

function loadSettings_(ss) {
  SPECIAL_LABELS_RT = [{ name: '九九 - 和包丁 - 2本セット', price: 99000, label: '※サブスク会員限定' }];
  const sh = ss.getSheetByName(SH_SETTINGS);
  if (!sh) return;
  const d1 = toDate_(sh.getRange('B2').getValue());
  const d2 = toDate_(sh.getRange('B3').getValue());
  if (d1 && d2 && d1 < d2) { FY_START = d1; FY_END = d2; }
  const last = sh.getLastRow();
  if (last >= 7) {
    const rows = sh.getRange(7, 1, last - 6, 3).getValues();
    const labels = [];
    for (const r of rows) {
      if (!isBlank_(r[0]) && !isBlank_(r[2])) {
        labels.push({ name: String(r[0]).trim(), price: Number(r[1]) || 0, label: String(r[2]).trim() });
      }
    }
    if (labels.length) SPECIAL_LABELS_RT = labels;
  }
}

function saveSnapshot() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const src = ss.getSheetByName(SH_COUNT);
  if (!src || src.getLastRow() < 2) {
    SpreadsheetApp.getUi().alert('📊 個数集計にデータがありません。先に「🔄 全シート更新」を実行してください。');
    return;
  }
  const base = '📸 個数集計_' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
  let name = base, i = 2;
  while (ss.getSheetByName(name)) { name = base + '(' + i + ')'; i++; }
  const copy = src.copyTo(ss).setName(name);
  const rng = copy.getDataRange();
  rng.setValues(rng.getValues());
  copy.setTabColor('#f9ab00');
  ss.setActiveSheet(copy);
  fancyDialog_('📸 スナップショット保存', [
    ['🗓', '保存名', name.replace('📸 ', '')],
  ], ['このシートは自動更新されません。締め時点の記録として残ります']);
}

// ---- 新商品の税率入力ダイアログ ----
function promptTaxRates_(newItems) {
  if (!newItems || !newItems.length) return;
  const rowsHtml = newItems.map((it, i) =>
    '<tr>' +
    '<td style="padding:6px 8px;border-bottom:1px solid #eee;font-size:12px;">' + escapeHtml_(it.name) + '</td>' +
    '<td style="padding:6px 8px;border-bottom:1px solid #eee;text-align:right;font-size:12px;">¥' + Number(it.price).toLocaleString() + '</td>' +
    '<td style="padding:6px 8px;border-bottom:1px solid #eee;text-align:center;">' +
    '<select id="t' + i + '" style="font-size:12px;padding:3px;border-radius:6px;">' +
    '<option value="">未設定</option>' +
    '<option value="0.08">8%</option>' +
    '<option value="0.1">10%</option>' +
    '</select></td></tr>'
  ).join('');
  const html =
    '<div style="font-family:\'Hiragino Sans\',Meiryo,sans-serif;padding:6px;">' +
    '<div style="background:linear-gradient(135deg,#3d5a99,#7b9ce8);color:#fff;border-radius:10px;padding:12px;text-align:center;font-size:15px;font-weight:bold;">🆕 新しい商品の税率を設定</div>' +
    '<div style="font-size:12px;color:#555;margin:10px 2px;">下記は今回はじめて登場した商品です。税率を選んで「保存」を押してください。<br>あとで設定する場合は「未設定」のままでOK(商品基礎データの黄色い行で後から入力できます)。</div>' +
    '<table style="width:100%;border-collapse:collapse;"><tr style="background:#f1f3f4;">' +
    '<th style="padding:6px 8px;text-align:left;font-size:11px;">商品名</th>' +
    '<th style="padding:6px 8px;text-align:right;font-size:11px;">税込単価</th>' +
    '<th style="padding:6px 8px;text-align:center;font-size:11px;">税率</th></tr>' +
    rowsHtml + '</table>' +
    '<div style="text-align:center;margin-top:14px;">' +
    '<button onclick="save()" style="background:#3d5a99;color:#fff;border:none;border-radius:20px;padding:9px 28px;font-size:13px;cursor:pointer;margin-right:8px;">保存</button>' +
    '<button onclick="skip()" style="background:#e0e0e0;color:#333;border:none;border-radius:20px;padding:9px 22px;font-size:13px;cursor:pointer;">全部あとで</button>' +
    '</div>' +
    '<script>' +
    'var N=' + newItems.length + ';' +
    'function save(){var out=[];for(var i=0;i<N;i++){out.push(document.getElementById("t"+i).value);}' +
    'google.script.run.withSuccessHandler(function(){google.script.host.close();}).saveTaxRates_(out);}' +
    'function skip(){google.script.host.close();}' +
    '</script></div>';
  const ui = SpreadsheetApp.getUi();
  const out = HtmlService.createHtmlOutput(html).setWidth(520).setHeight(120 + Math.min(newItems.length, 12) * 34 + 80);
  PropertiesService.getDocumentProperties().setProperty('PENDING_NEW_ITEMS', JSON.stringify(newItems));
  ui.showModalDialog(out, '新商品の税率設定');
}

function saveTaxRates_(values) {
  const props = PropertiesService.getDocumentProperties();
  const raw = props.getProperty('PENDING_NEW_ITEMS');
  if (!raw) return;
  const items = JSON.parse(raw);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shM = ss.getSheetByName(SH_MASTER);
  const mv = shM.getDataRange().getValues();
  for (let i = 0; i < items.length; i++) {
    const rate = values[i];
    if (rate === '' || rate == null) continue;
    for (let r = 1; r < mv.length; r++) {
      if (String(mv[r][0]).trim() === items[i].name && Number(mv[r][1]) === Number(items[i].price)) {
        shM.getRange(r + 1, 3).setValue(Number(rate)).setNumberFormat('0%');
        break;
      }
    }
  }
  props.deleteProperty('PENDING_NEW_ITEMS');
}

// ---------------- 見た目ヘルパー ----------------
function escapeHtml_(s) {
  return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
}
function styleHeader_(rng) {
  rng.setBackground(HEADER_BG).setFontColor(HEADER_FG).setFontWeight('bold')
     .setHorizontalAlignment('center').setVerticalAlignment('middle');
  return rng;
}
function fancyDialog_(title, cards, notes) {
  const cheer = CHEERS[Math.floor(Math.random() * CHEERS.length)];
  const cardHtml = cards.map(c =>
    '<div style="flex:1;min-width:110px;background:#fff;border-radius:12px;padding:12px 8px;text-align:center;box-shadow:0 1px 4px rgba(0,0,0,.12);">' +
    '<div style="font-size:26px;">' + c[0] + '</div>' +
    '<div style="font-size:11px;color:#666;margin:4px 0;">' + c[1] + '</div>' +
    '<div style="font-size:18px;font-weight:bold;color:#3d5a99;">' + c[2] + '</div></div>'
  ).join('');
  const noteHtml = (notes && notes.length)
    ? '<div style="margin-top:14px;background:#fff8e1;border-left:4px solid #fbbc04;border-radius:6px;padding:10px 12px;font-size:12px;line-height:1.7;">' +
      notes.map(n => '・' + n).join('<br>') + '</div>'
    : '';
  const html = HtmlService.createHtmlOutput(
    '<div style="font-family:\'Hiragino Sans\',Meiryo,sans-serif;padding:6px 4px;">' +
    '<div style="background:linear-gradient(135deg,#3d5a99,#7b9ce8);color:#fff;border-radius:12px;padding:14px;text-align:center;font-size:17px;font-weight:bold;letter-spacing:1px;">' + title + '</div>' +
    '<div style="margin-top:10px;text-align:center;font-size:13px;color:#7b6b3a;background:#fdf6e3;border-radius:8px;padding:9px;">💌 ' + cheer + '</div>' +
    '<div style="display:flex;gap:10px;margin-top:12px;flex-wrap:wrap;">' + cardHtml + '</div>' +
    noteHtml +
    '<div style="text-align:center;margin-top:14px;"><button onclick="google.script.host.close()" style="background:#3d5a99;color:#fff;border:none;border-radius:20px;padding:8px 30px;font-size:13px;cursor:pointer;">OK</button></div>' +
    '</div>'
  ).setWidth(460).setHeight(400);
  SpreadsheetApp.getUi().showModalDialog(html, title);
}

function showUsage() {
  const css =
    '<style>' +
    'body{font-family:"Hiragino Sans",Meiryo,sans-serif;font-size:12px;line-height:1.8;color:#333;margin:0;padding:10px;}' +
    'h2{background:linear-gradient(135deg,#3d5a99,#7b9ce8);color:#fff;border-radius:10px;padding:10px;text-align:center;font-size:14px;margin:0 0 10px;}' +
    'details{background:#fff;border:1px solid #e0e4ec;border-radius:10px;margin-bottom:8px;padding:8px 10px;}' +
    'summary{font-weight:bold;cursor:pointer;color:#3d5a99;font-size:12.5px;}' +
    'table{border-collapse:collapse;width:100%;font-size:11px;margin-top:6px;}' +
    'td,th{border:1px solid #e0e4ec;padding:4px 6px;vertical-align:top;}' +
    'th{background:#f1f3f4;}' +
    '.b{display:inline-block;border-radius:8px;padding:0 6px;font-size:11px;margin-right:2px;}' +
    'ol{padding-left:18px;margin:6px 0;} li{margin-bottom:6px;}' +
    '.tip{background:#fdf6e3;border-radius:8px;padding:6px 8px;margin-top:6px;font-size:11px;}' +
    '</style>';
  const html =
    '<h2>📖 使い方ガイド</h2>' +
    '<details open><summary>🗓 毎月の作業</summary><ol>' +
    '<li><b>データを3つダウンロード（3つとも同じ期間で全量）</b><br>' +
    '期間はいずれも <b>年度初めの2ヶ月前 〜 今日</b><br>' +
    '① Shopify → 注文管理 → エクスポート<br>' +
    '② Shopify → 財務 → トランザクションをエクスポート<br>' +
    '③ KOMOJU → 精算 → レポート → 日付指定<br>' +
    '<span class="tip">💡 ②③は加工せずそのまま貼ってOK（列名が違っても自動で読みます）</span><br>' +
    '<span class="tip">💡 KOMOJUは月末振込の翌営業日以降にDL（早いと振込日が空になります）</span></li>' +
    '<li><b>3つの貼付シートに丸ごと貼り直す</b>（前のデータは消して全期間を貼り直し）</li>' +
    '<li><b>🧰 業務ツール → 🔄 全シート更新</b> を押す</li>' +
    '<li>新商品があれば税率設定の画面が出るので選ぶ（あとで設定も可）</li>' +
    '<li><b>📝 発送日の手入力</b>で🔴の注文を確認し、正しい発送日を入れる</li>' +
    '<li>月次の締めのときは <b>📸 スナップショット保存</b> も押す</li>' +
    '</ol></details>' +
    '<details><summary>📝 発送日の手入力について</summary>' +
    '<div style="font-size:11px;line-height:1.9;">1つの注文に複数の商品があり、商品ごとに発送日が違う場合（予約商品や再配送など）、Shopifyのデータでは最後に発送した日付で上書きされてしまいます。<br>' +
    'このシートには複数商品の注文が並びます。特に<b>🔴の行</b>は発送日がバラける可能性が高いので、Shopify管理画面で実際の発送日を確認し、<b>✏️正しい発送日</b>の列に入力してください。<br>' +
    '一度入れた日付は翌月以降も保持されます（毎月ゼロからやり直す必要はありません）。</div></details>' +
    '<details><summary>🗂 シートの役割一覧</summary><table>' +
    '<tr><th>シート</th><th>なに?</th><th>さわる?</th></tr>' +
    '<tr><td>📋 元データ貼付</td><td>Shopify注文データ</td><td>毎月貼る</td></tr>' +
    '<tr><td>💰 Shopify入金貼付</td><td>Shopifyの入金記録</td><td>毎月貼る</td></tr>' +
    '<tr><td>💰 KOMOJU入金貼付</td><td>KOMOJUの入金記録</td><td>毎月貼る</td></tr>' +
    '<tr><td>📊 個数集計</td><td><b>メインの総集計</b>(発送月別)</td><td>見るだけ</td></tr>' +
    '<tr><td>📝 発送日の手入力</td><td>複数商品注文の発送日調整</td><td>🔴を入力</td></tr>' +
    '<tr><td>⚠️ 要確認リスト</td><td>売掛・前受・一部入金</td><td>見るだけ</td></tr>' +
    '<tr><td>📑 注文明細</td><td>全注文の一覧</td><td>見るだけ(検索用)</td></tr>' +
    '<tr><td>🔍 発送内訳</td><td>注文月×発送月の分解</td><td>調査のとき</td></tr>' +
    '<tr><td>📦 商品基礎データ</td><td>商品と単価・税率・並び順</td><td>新商品の税率入力時</td></tr>' +
    '<tr><td>⚙️ 設定</td><td>年度・特別表記</td><td>年度替わりだけ</td></tr>' +
    '<tr><td>📜 更新ログ</td><td>実行履歴</td><td>数字が変?のとき</td></tr>' +
    '</table></details>' +
    '<details><summary>🎨 区分マークの意味</summary><table>' +
    '<tr><td><span class="b" style="background:#e6f4ea">✅ 完了</span></td><td>発送済み+全額入金確認済み</td></tr>' +
    '<tr><td><span class="b" style="background:#fce8e6">🔴 売掛</span></td><td>発送済みなのに入金が見つからない</td></tr>' +
    '<tr><td><span class="b" style="background:#fce5cd">🟠 一部入金</span></td><td>入金はあるが未回収額が残る</td></tr>' +
    '<tr><td><span class="b" style="background:#fef7e0">🟡 前受</span></td><td>入金済みでまだ未発送(予約商品など)</td></tr>' +
    '<tr><td><span class="b" style="background:#e8f0fe">🔵 対象外</span></td><td>AmazonPay等、自動照合できない決済(明細の区分列でフィルタ)</td></tr>' +
    '<tr><td><span class="b" style="background:#ececec">❌ 返金</span></td><td>返金/キャンセル(集計から除外)</td></tr>' +
    '<tr><td><span class="b">⚪ 未発送・未入金</span></td><td>注文だけの状態</td></tr>' +
    '</table>' +
    '<div class="tip">💡 同じ商品名が2行以上並ぶのは、お客様が1個ずつカートに入れた正常な注文です（数量は正しく合算されます）</div>' +
    '</details>' +
    '<div class="tip">💌 このパネルは開いたままシートを操作できます。閉じるのは右上の✕。</div>';
  SpreadsheetApp.getUi().showSidebar(
    HtmlService.createHtmlOutput(css + html).setTitle('📖 使い方ガイド')
  );
}

// ---------------- ロジックヘルパー ----------------
function findCol_(hdr, candidates) {
  const H = hdr.map(h => String(h).trim().toLowerCase());
  for (const c of candidates) { const i = H.indexOf(c.toLowerCase()); if (i >= 0) return i; }
  for (const c of candidates) { const i = H.findIndex(h => h.indexOf(c.toLowerCase()) >= 0); if (i >= 0) return i; }
  return -1;
}
function toDate_(v) {
  if (v === '' || v == null) return null;
  if (v instanceof Date) return isNaN(v) ? null : v;
  const s = String(v).trim().replace(/\//g, '-');
  const m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : null;
}
const fmtDate_ = d => d ? Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy/MM/dd') : '';
const fmtYen_ = n => '¥' + String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, ',');
const monthKey_ = d => d.getFullYear() + '年' + (d.getMonth() + 1) + '月';
const isBlank_ = v => v === '' || v == null;
const isFee_ = name => !!FEE_SET[String(name).trim()];
const prdKey_ = (item, price) => {
  const nm = String(item).trim();
  return isFee_(nm) ? nm + KEY_SEP + 'FEE' : nm + KEY_SEP + (Number(price) || 0);
};
const inFY_ = d => d && d >= FY_START && d <= FY_END;
const normSp_ = s => String(s).replace(/\s+/g, '');

function fyMonths_() {
  const out = [];
  const d = new Date(FY_START.getFullYear(), FY_START.getMonth(), 1);
  while (d <= FY_END) { out.push(monthKey_(d)); d.setMonth(d.getMonth() + 1); }
  return out;
}

function normalizeItem_(raw) {
  const segs = String(raw).trim().split(' - ').map(s => s.trim());
  const removed = [];
  const isNoise = (s, base) =>
    normSp_(s) === normSp_(base) || SCHED_RE.test(s) || SIZE_RE.test(s);
  while (segs.length > 1) {
    const last = segs[segs.length - 1];
    if (last === '') { segs.pop(); continue; }
    if (last.indexOf(' / ') >= 0) {
      const subs = last.split(' / ').map(s => s.trim());
      const keep = subs.filter(s => s !== '' && !isNoise(s, segs[0]));
      if (keep.length !== subs.length) {
        subs.forEach(s => { if (s !== '' && isNoise(s, segs[0])) removed.unshift(s); });
        if (keep.length) { segs[segs.length - 1] = keep.join(' / '); continue; }
        segs.pop(); continue;
      }
    }
    if (normSp_(last) === normSp_(segs[0])) { removed.unshift(last); segs.pop(); continue; }
    if (SCHED_RE.test(last)) { removed.unshift(last); segs.pop(); continue; }
    const ci = last.search(/[：:]/);
    if (ci >= 0) {
      const tail = last.slice(ci + 1).trim();
      if (SIZE_RE.test(tail)) { removed.unshift(tail); segs[segs.length - 1] = last.slice(0, ci).trim(); continue; }
    }
    if (SIZE_RE.test(last)) { removed.unshift(last); segs.pop(); continue; }
    break;
  }
  return { base: segs[0], variant: segs.slice(1).join(' - '), removed: removed.join(' / ') };
}
function finalName_(n, variantSets) {
  if (!n.variant) return n.base;
  const set = variantSets[n.base] || {};
  return (Object.keys(set).length <= 1 && n.variant.indexOf(' - ') < 0) ? n.base : n.base + ' - ' + n.variant;
}
function applyLabel_(name, price) {
  for (const s of SPECIAL_LABELS_RT) {
    if (name === s.name && Number(price) === s.price) return name + ' ' + s.label;
  }
  return name;
}

// ★★ v22段階1: 発送日の手入力シートを生成/更新 ★★
// 複数明細の注文を明細ごとに書き出す。既存の手入力(E列)は保持して新規のみ追加。
function buildShipDateSheet_(ss, oVals, col) {
  const sh = ss.getSheetByName(SH_SHIPDATE) || ss.insertSheet(SH_SHIPDATE);
  sh.setTabColor('#ff6d00');

  // 1) 既存の手入力を退避(キー: 注文番号+KEY_SEP+商品名(生) → 入力日付)
  const prevInput = {};
  if (sh.getLastRow() > 1) {
    const pv = sh.getDataRange().getValues();
    // 列: A注文番号 B商品名(生) C予約表記 D参考発送日 E手入力 F状態
    for (let r = 1; r < pv.length; r++) {
      const nm = String(pv[r][0]).trim();
      const item = String(pv[r][1]).trim();
      const inp = pv[r][4];
      if (nm && item && !isBlank_(inp)) prevInput[nm + KEY_SEP + item] = inp;
    }
  }

  // 2) 注文ごとに明細をまとめる(生の商品名で、複数明細判定)
  const orderLines = {};   // 注文番号 -> [{rawItem, fulAt}]
  const orderMeta  = {};   // 注文番号 -> {createdAt}
  for (let r = 1; r < oVals.length; r++) {
    const nm = oVals[r][col.name];
    if (isBlank_(nm)) continue;
    const rawItem = oVals[r][col.item];
    if (isBlank_(rawItem)) continue;
    (orderLines[nm] = orderLines[nm] || []).push({
      rawItem: String(rawItem).trim(),
      fulAt: col.fulAt >= 0 ? oVals[r][col.fulAt] : '',
    });
  }

  // 3) 複数明細の注文だけ対象。行を組み立てる
  const rows = [];
  const redFlags = [];  // 各行が🔴か
  const orderNames = Object.keys(orderLines);
  for (const nm of orderNames) {
    const lines = orderLines[nm];
    if (lines.length <= 1) continue;  // 複数明細のみ

    // 🔴条件: 予約明細と通常明細が混在 or 再送系を含む
    const hasResv   = lines.some(l => RESV_RE.test(l.rawItem));
    const hasReship = lines.some(l => RESHIP_RE.test(l.rawItem));
    const hasNormal = lines.some(l => !RESV_RE.test(l.rawItem) && !RESHIP_RE.test(l.rawItem));
    const isRed = (hasResv && hasNormal) || hasReship;

    for (const l of lines) {
      // 予約表記の抽出(商品名の「 - 」以降や予約っぽい部分)
      let resvNote = '';
      const parts = l.rawItem.split(/ - | \/ /);
      for (const p of parts) {
        if (RESV_RE.test(p)) { resvNote = resvNote ? resvNote + ' / ' + p.trim() : p.trim(); }
      }
      const refDate = toDate_(l.fulAt);
      const key = nm + KEY_SEP + l.rawItem;
      const kept = prevInput[key] || '';   // 既存の手入力を引き継ぐ
      rows.push([
        nm,
        l.rawItem,
        resvNote,
        refDate ? fmtDate_(refDate) : '',
        kept,
        isRed ? '🔴 要確認' : '',
      ]);
      redFlags.push(isRed);
    }
  }

  // 4) 書き出し
  sh.clear();
  const hdr = ['注文番号', '商品名', '予約・発送予定の表記', '参考:発送日(Shopify ※上書きの可能性あり)', '✏️ 正しい発送日(手入力)', '状態'];
  styleHeader_(sh.getRange(1, 1, 1, hdr.length).setValues([hdr]));
  if (rows.length) {
    sh.getRange(2, 1, rows.length, hdr.length).setValues(rows);
    // 🔴行を薄赤に
    const bgs = redFlags.map(red => new Array(hdr.length).fill(red ? COLOR_REDROW : '#ffffff'));
    sh.getRange(2, 1, rows.length, hdr.length).setBackgrounds(bgs);
    // E列(手入力)を黄色で目立たせ、日付書式に
    sh.getRange(2, 5, rows.length, 1).setNumberFormat('yyyy/mm/dd');
  }
  sh.setFrozenRows(1);
  sh.setColumnWidth(2, 320);
  sh.setColumnWidth(3, 200);
  sh.autoResizeColumns(1, 1);
  sh.autoResizeColumns(4, 3);

  return { count: rows.length, red: redFlags.filter(Boolean).length };
}

// ---------------- 🔄 全シート更新 ----------------
function refreshAll() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const warn = [];
  const info = [];
  loadSettings_(ss);

  ss.toast('注文データを読み込み中…', '⏳ 更新 1/7', 30);
  const shO = ss.getSheetByName(SH_ORDERS);
  if (!shO || shO.getLastRow() < 2) { ui.alert('🛑 「' + SH_ORDERS + '」にデータがありません。\nShopifyの注文エクスポートを貼り付けてから実行してください。'); return; }
  const oVals = shO.getDataRange().getValues();
  const oh = oVals[0];
  const col = {
    name: findCol_(oh, ['Name']), finSt: findCol_(oh, ['Financial Status']),
    paidAt: findCol_(oh, ['Paid at']), createdAt: findCol_(oh, ['Created at']),
    fulSt: findCol_(oh, ['Fulfillment Status']), fulAt: findCol_(oh, ['Fulfilled at']),
    qty: findCol_(oh, ['Lineitem quantity']), item: findCol_(oh, ['Lineitem name']),
    price: findCol_(oh, ['Lineitem price']),
    liFulSt: findCol_(oh, ['Lineitem fulfillment status']),
    payM: findCol_(oh, ['Payment Method']), payId: findCol_(oh, ['Payment ID']),
    shipFee: findCol_(oh, ['Shipping']), total: findCol_(oh, ['Total']),
  };
  for (const k of ['name','qty','item']) {
    if (col[k] < 0) { ui.alert('🛑 「' + SH_ORDERS + '」に必要な列が見つかりません: ' + k + '\nShopifyの注文エクスポート(CSV)をそのまま貼り付けてください。'); return; }
  }
  if (col.total < 0) warn.push('元データ貼付にTotal列がありません → 入金判定が名前ベースの簡易版になります。標準の注文エクスポートを貼ってください');

  let badQty = 0, badFulAt = 0, latestOrder = null;
  for (let r = 1; r < oVals.length; r++) {
    if (isBlank_(oVals[r][col.name])) continue;
    if (!isBlank_(oVals[r][col.item]) && isNaN(Number(oVals[r][col.qty]))) badQty++;
    if (col.fulAt >= 0 && !isBlank_(oVals[r][col.fulAt]) && !toDate_(oVals[r][col.fulAt])) badFulAt++;
    const od = toDate_(oVals[r][col.paidAt]) || toDate_(oVals[r][col.createdAt]);
    if (od && (!latestOrder || od > latestOrder)) latestOrder = od;
  }
  if (badQty) warn.push('数量が数値として読めない行が ' + badQty + ' 行あります → 元データ貼付の該当行を確認してください');
  if (badFulAt) warn.push('発送日(Fulfilled at)が日付として読めない行が ' + badFulAt + ' 行あります → 貼り付け時に形式が崩れていないか確認してください');
  info.push('ℹ️ 元データの最新注文日: ' + (latestOrder ? fmtDate_(latestOrder) : '不明'));

  const shM = ss.getSheetByName(SH_MASTER);

  FEE_SET = {};
  DEFAULT_FEE_NAMES.forEach(n => FEE_SET[n] = 1);
  {
    const mv = shM.getDataRange().getValues();
    for (let r = 1; r < mv.length; r++) {
      if (!isBlank_(mv[r][0]) && String(mv[r][3] || '').trim() === '送料系') {
        FEE_SET[String(mv[r][0]).trim()] = 1;
      }
    }
  }

  const variantSets = {};
  const addVariant = raw => {
    const n = normalizeItem_(raw);
    if (n.variant) (variantSets[n.base] = variantSets[n.base] || {})[n.variant] = 1;
  };
  for (let r = 1; r < oVals.length; r++) {
    if (!isBlank_(oVals[r][col.item])) addVariant(oVals[r][col.item]);
  }
  {
    const mv = shM.getDataRange().getValues();
    for (let r = 1; r < mv.length; r++) {
      if (!isBlank_(mv[r][0])) addVariant(mv[r][0]);
    }
  }

  ss.toast('商品マスタを整理中…', '⏳ 更新 2/7', 30);
  let mergedCnt = 0;
  {
    const vals = shM.getDataRange().getValues();
    if (vals.length > 1) {
      const out = [], idx = {};
      let changed = false;
      for (let r = 1; r < vals.length; r++) {
        const rawName = vals[r][0];
        if (isBlank_(rawName)) continue;
        let nm = finalName_(normalizeItem_(rawName), variantSets);
        nm = applyLabel_(nm, vals[r][1]);
        if (nm !== String(rawName).trim()) changed = true;
        const price = vals[r][1], tax = vals[r][2];
        const kubun = String(vals[r][3] || '').trim() || (isFee_(nm) ? '送料系' : '商品');
        const k = prdKey_(nm, price);
        if (k in idx) {
          mergedCnt++; changed = true;
          if (isBlank_(out[idx[k]][2]) && !isBlank_(tax)) out[idx[k]][2] = tax;
        } else { idx[k] = out.length; out.push([nm, price, tax, kubun]); }
      }
      if (changed) {
        const last = shM.getMaxRows();
        if (last > 1) shM.getRange(2, 1, last - 1, 4).clearContent().setBackground(null);
        if (out.length) shM.getRange(2, 1, out.length, 4).setValues(out);
      }
    }
    styleHeader_(shM.getRange(1, 1, 1, 4));
    applyMasterValidation_(shM);
  }

  ss.toast('入金データを読み込み中…', '⏳ 更新 3/7', 30);
  const payShopify = {};
  const payKomoju = {};
  let spDupSkipped = 0, kmNoDate = 0, latestSp = null, latestKm = null, spRows = 0, kmRows = 0;
  const shS = ss.getSheetByName(SH_PAY_SP);
  if (shS && shS.getLastRow() > 1) {
    const v = shS.getDataRange().getValues();
    const io = findCol_(v[0], ['Order', '注文番号']);
    const id = findCol_(v[0], ['Payout Date', '振込日']);
    const ia = findCol_(v[0], ['Amount', '決済金額']);
    const it = findCol_(v[0], ['Transaction Date', '取引日']);
    const ick = findCol_(v[0], ['Checkout']);
    if (io < 0 || id < 0) warn.push('Shopify入金貼付: Order列/振込日列が見つからず未反映 → Shopifyの決済取引エクスポートを貼ってください');
    else {
      const seenRow = {};
      for (let r = 1; r < v.length; r++) {
        const k = String(v[r][io]).trim(), d = toDate_(v[r][id]);
        if (!k || !d) continue;
        spRows++;
        if (!latestSp || d > latestSp) latestSp = d;
        const amt = ia >= 0 ? (Number(v[r][ia]) || 0) : 0;
        const chk = ick >= 0 ? String(v[r][ick]).trim() : '';
        const rowKey = k + '|' + chk + '|' + String(v[r][1] || '') + '|' + amt;
        if (seenRow[rowKey]) { spDupSkipped++; continue; }
        seenRow[rowKey] = 1;
        const e = payShopify[k] || (payShopify[k] = { sum: 0, latest: null, txs: [] });
        e.sum += amt;
        if (!e.latest || d > e.latest) e.latest = d;
        e.txs.push({ amt: amt, tx: it >= 0 ? toDate_(v[r][it]) : null });
      }
      if (ia < 0) warn.push('Shopify入金貼付に決済金額列がありません → 金額判定が概算になります');
      if (spDupSkipped) info.push('ℹ️ Shopify入金の重複行 ' + spDupSkipped + ' 行を自動スキップしました');
    }
  } else warn.push('Shopify入金貼付が空です → Shopify決済の注文はすべて未入金(売掛)扱いになります');
  const shK = ss.getSheetByName(SH_PAY_KM);
  if (shK && shK.getLastRow() > 1) {
    const v = shK.getDataRange().getValues();
    const io = findCol_(v[0], ['振込番号']);
    const id = findCol_(v[0], ['振込日']);
    const ia = findCol_(v[0], ['決済金額']);
    const ic = findCol_(v[0], ['Created at', '日時']);
    if (io < 0 || id < 0) warn.push('KOMOJU入金貼付: 振込番号列/振込日列が見つからず未反映 → KOMOJUの精算レポートを貼ってください');
    else {
      for (let r = 1; r < v.length; r++) {
        const k = String(v[r][io]).trim();
        if (!k) continue;
        const d = toDate_(v[r][id]);
        if (!d) { kmNoDate++; continue; }
        kmRows++;
        if (!latestKm || d > latestKm) latestKm = d;
        if (!payKomoju[k]) payKomoju[k] = {
          amt: ia >= 0 ? (Number(v[r][ia]) || 0) : 0,
          date: d,
          created: ic >= 0 ? toDate_(v[r][ic]) : null,
        };
      }
      if (ia < 0) warn.push('KOMOJU入金貼付に決済金額列がありません → 金額判定が概算になります');
      if (kmNoDate) warn.push('KOMOJUの振込日が空欄の行が ' + kmNoDate + ' 行あります → 振込確定前のレポートの可能性。振込確定後に再ダウンロードして貼り直してください');
    }
  } else warn.push('KOMOJU入金貼付が空です → KOMOJU決済の注文はすべて未入金(売掛)扱いになります');
  info.push('ℹ️ Shopify入金: ' + spRows + '行(最新振込日 ' + (latestSp ? fmtDate_(latestSp) : 'なし') + ') / KOMOJU入金: ' + kmRows + '行(最新振込日 ' + (latestKm ? fmtDate_(latestKm) : 'なし') + ')');

  ss.toast('注文情報を補完中…', '⏳ 更新 4/7', 30);
  const orders = {}, lineCount = {};
  for (let r = 1; r < oVals.length; r++) {
    const nm = oVals[r][col.name];
    if (isBlank_(nm)) continue;
    lineCount[nm] = (lineCount[nm] || 0) + 1;
    const o = orders[nm] || (orders[nm] = {});
    const take = (key, ci) => { if (ci >= 0 && o[key] == null && !isBlank_(oVals[r][ci])) o[key] = oVals[r][ci]; };
    take('finSt', col.finSt); take('paidAt', col.paidAt); take('createdAt', col.createdAt);
    take('fulSt', col.fulSt); take('fulAt', col.fulAt);
    take('payM', col.payM); take('payId', col.payId);
    take('shipFee', col.shipFee); take('total', col.total);
  }

  function lookupPay_(nm, o) {
    const payM = String(o.payM || '');
    const sp = /shopify/i.test(payM), km = /komoju/i.test(payM), am = /amazon/i.test(payM);
    if (!sp && !km) {
      if (am) return { date: null, via: 'AmazonPay', manual: true, partial: false };
      if (payM) return { date: null, via: 'その他(' + payM + ')', manual: true, partial: false };
      return { date: null, via: '(決済方法不明)', manual: true, partial: false };
    }
    let paid = 0, latest = null, anyFound = false, anyMissing = false;
    if (sp) {
      const e = payShopify[String(nm).trim()];
      if (e) { paid += e.sum; anyFound = true; if (!latest || e.latest > latest) latest = e.latest; }
      else anyMissing = true;
    }
    if (km) {
      const ids = String(o.payId || '').split('+').map(s => s.trim()).filter(s => /^r/.test(s));
      if (!ids.length) anyMissing = true;
      for (const id of ids) {
        const e = payKomoju[id];
        if (e) { paid += e.amt; anyFound = true; if (!latest || e.date > latest) latest = e.date; }
        else anyMissing = true;
      }
    }
    const via = (sp && km) ? 'Shopify+KOMOJU' : (sp ? 'Shopify' : 'KOMOJU');
    if (!anyFound) return { date: null, via: via, manual: false, partial: false };
    const total = Number(o.total);
    if (col.total >= 0 && !isNaN(total) && total > 0) {
      if (paid >= total - 0.5) return { date: latest, via: via, manual: false, partial: false };
      return { date: latest, via: via + '（未回収 ' + fmtYen_(total - paid) + '）', manual: false, partial: true };
    }
    if (!anyMissing) return { date: latest, via: via, manual: false, partial: false };
    return { date: latest, via: via + '（未回収分あり）', manual: false, partial: true };
  }

  function feeChargeDate_(nm, o, feeTotal) {
    const ids = String(o.payId || '').split('+').map(s => s.trim()).filter(s => /^r/.test(s));
    for (const id of ids) {
      const e = payKomoju[id];
      if (e && Math.abs(e.amt - feeTotal) < 0.5 && e.created) return e.created;
    }
    const es = payShopify[String(nm).trim()];
    if (es) {
      for (const t of es.txs) {
        if (Math.abs(t.amt - feeTotal) < 0.5 && t.tx) return t.tx;
      }
    }
    return null;
  }

  ss.toast('注文明細を作成中…', '⏳ 更新 5/7', 60);
  const months = fyMonths_();
  const detail = [], multiRows = [], countMap = {}, pendingMap = {}, products = {};
  const checkUri = [], checkMae = [], checkManual = [], checkPartial = [];
  const feeShipByMonth = {};
  const breakMap = {};
  let outOfFY = 0;

  for (const nm in orders) {
    const o = orders[nm];
    const fin = String(o.finSt || '').toLowerCase();
    if (fin.indexOf('refunded') >= 0 || fin.indexOf('voided') >= 0) continue;
    if (String(o.fulSt || '').toLowerCase() !== 'fulfilled') continue;
    const sd = toDate_(o.fulAt);
    if (!inFY_(sd)) continue;
    const fee = Number(o.shipFee) || 0;
    if (fee) feeShipByMonth[monthKey_(sd)] = (feeShipByMonth[monthKey_(sd)] || 0) + fee;
  }

  for (let r = 1; r < oVals.length; r++) {
    const nm = oVals[r][col.name];
    if (isBlank_(nm)) continue;
    const rawItem = oVals[r][col.item];
    if (isBlank_(rawItem)) continue;
    const n = normalizeItem_(rawItem);
    const price = col.price >= 0 ? (Number(oVals[r][col.price]) || 0) : 0;
    const itemName = applyLabel_(finalName_(n, variantSets), price);
    const o = orders[nm] || {};
    const qty = Number(oVals[r][col.qty]) || 0;
    const pk = prdKey_(itemName, price);
    const orderDate = toDate_(o.paidAt) || toDate_(o.createdAt);
    const finSt = String(o.finSt || '').toLowerCase();
    const cancelled = finSt.indexOf('refunded') >= 0 || finSt.indexOf('voided') >= 0;
    const liSt = col.liFulSt >= 0 ? String(oVals[r][col.liFulSt] || '').toLowerCase() : '';
    const shipped = liSt === 'fulfilled' || (liSt === '' && String(o.fulSt || '').toLowerCase() === 'fulfilled');
    let shipDate = shipped ? toDate_(o.fulAt) : null;
    let feeNote = '';

    if (shipped && isFee_(itemName)) {
      const cd = feeChargeDate_(nm, o, price * qty);
      if (cd && shipDate && (cd.getFullYear() !== shipDate.getFullYear() || cd.getMonth() !== shipDate.getMonth())) {
        shipDate = cd;
        feeNote = '💴計上=決済日ベース(' + fmtDate_(cd) + ')';
      }
    }

    const shipInFY = shipped && inFY_(shipDate);

    const pay = lookupPay_(nm, o);
    const payDate = pay.date;

    let status;
    if (cancelled) status = '❌ 返金/キャンセル';
    else if (shipped && payDate && pay.partial) status = '🟠 一部入金（未回収あり）';
    else if (shipped && payDate) status = '✅ 完了';
    else if (shipped && !payDate && pay.manual) status = '🔵 入金確認対象外（手動確認）';
    else if (shipped && !payDate) status = '🔴 売掛（発送済・未入金）';
    else if (!shipped && payDate) status = '🟡 前受（入金済・未発送）';
    else status = '⚪ 未発送・未入金';
    if (shipped && !shipInFY) { status += '（期間外発送）'; outOfFY++; }

    const removedNote = feeNote ? (n.removed ? n.removed + ' / ' + feeNote : feeNote) : n.removed;
    detail.push([nm, fmtDate_(orderDate), itemName, removedNote, price, qty,
      shipped ? '発送済' : '未発送', fmtDate_(shipDate),
      String(o.payM || ''), pay.via, fmtDate_(payDate), status,
      lineCount[nm] > 1 ? '複数(' + lineCount[nm] + '行)' : '']);
    if (lineCount[nm] > 1) multiRows.push(detail.length);

    if (!cancelled) {
      const omKey = orderDate ? monthKey_(orderDate) : '不明';
      if (shipInFY) {
        products[pk] = { item: itemName, price: price };
        const mk = monthKey_(shipDate);
        (countMap[pk] = countMap[pk] || {})[mk] = ((countMap[pk] || {})[mk] || 0) + qty;
        const bo = ((breakMap[pk] = breakMap[pk] || {})[omKey] = (breakMap[pk][omKey] || {}));
        bo[mk] = (bo[mk] || 0) + qty;
        if (!payDate && !pay.manual) checkUri.push([nm, fmtDate_(orderDate), itemName, qty, fmtDate_(shipDate), '', String(o.payM || ''), String(o.payId || '')]);
        if (!payDate && pay.manual) checkManual.push([nm, fmtDate_(orderDate), itemName, qty, fmtDate_(shipDate), '', pay.via, String(o.payId || '')]);
        if (payDate && pay.partial) checkPartial.push([nm, fmtDate_(orderDate), itemName, qty, fmtDate_(shipDate), fmtDate_(payDate), pay.via, String(o.payId || '')]);
      } else if (!shipped) {
        products[pk] = products[pk] || { item: itemName, price: price };
        pendingMap[pk] = (pendingMap[pk] || 0) + qty;
        const bo = ((breakMap[pk] = breakMap[pk] || {})[omKey] = (breakMap[pk][omKey] || {}));
        bo['未発送'] = (bo['未発送'] || 0) + qty;
        if (payDate) checkMae.push([nm, fmtDate_(orderDate), itemName, qty, '', fmtDate_(payDate), String(o.payM || ''), String(o.payId || '')]);
      }
    }
  }

  const shD = ss.getSheetByName(SH_DETAIL);
  shD.clear();
  const dHdr = ['注文番号','注文日','商品名','除去した表記(発送予定等)','単価','数量','発送状況','発送日','決済方法','入金経路','入金日','区分','複数商品注文'];
  styleHeader_(shD.getRange(1,1,1,dHdr.length).setValues([dHdr]));
  if (detail.length) {
    shD.getRange(2,1,detail.length,dHdr.length).setValues(detail);
    shD.getRange(2,5,detail.length,1).setNumberFormat('¥#,##0');
    let i = 0;
    while (i < multiRows.length) {
      let j = i;
      while (j + 1 < multiRows.length && multiRows[j + 1] === multiRows[j] + 1) j++;
      shD.getRange(multiRows[i] + 1, 1, multiRows[j] - multiRows[i] + 1, dHdr.length).setBackground(COLOR_MULTI);
      i = j + 1;
    }
    const stBgs = detail.map(row => [STATUS_COLORS[String(row[11]).charAt(0)] || null]);
    shD.getRange(2, 12, detail.length, 1).setBackgrounds(stBgs);
  }
  shD.setFrozenRows(1);

  const mVals = shM.getDataRange().getValues();
  const known = {};
  let taxMissing = 0;
  for (let r = 1; r < mVals.length; r++) {
    if (!isBlank_(mVals[r][0])) {
      known[prdKey_(mVals[r][0], mVals[r][1])] = true;
      if (isBlank_(mVals[r][2])) taxMissing++;
    }
  }
  const newKeys = Object.keys(products).filter(k => !known[k]).sort();
  const newItemsForDialog = [];
  if (newKeys.length) {
    let lastRow = 1;
    for (let r = mVals.length - 1; r >= 1; r--) {
      if (!isBlank_(mVals[r][0]) || !isBlank_(mVals[r][1]) || !isBlank_(mVals[r][2]) || !isBlank_(mVals[r][3])) { lastRow = r + 1; break; }
    }
    const start = lastRow + 1;
    shM.getRange(start, 1, newKeys.length, 4)
       .setValues(newKeys.map(k => [products[k].item, products[k].price, '', '商品']));
    shM.getRange(start, 1, newKeys.length, 4).setBackground(COLOR_NEWPRD);
    taxMissing += newKeys.length;
    newKeys.forEach(k => newItemsForDialog.push({ name: products[k].item, price: products[k].price }));
  }

  ss.toast('個数集計を作成中…', '⏳ 更新 6/7', 30);
  const order = [], seen = {}, rowInfo = {};
  const mVals2 = shM.getDataRange().getValues();
  for (let r = 1; r < mVals2.length; r++) {
    if (isBlank_(mVals2[r][0])) continue;
    const k = prdKey_(mVals2[r][0], mVals2[r][1]);
    if (!seen[k]) { order.push(k); seen[k] = 1; rowInfo[k] = { item: mVals2[r][0], price: mVals2[r][1] }; }
  }
  Object.keys(products).forEach(k => {
    if (!seen[k]) { order.push(k); seen[k] = 1; rowInfo[k] = products[k]; }
  });

  const shC = ss.getSheetByName(SH_COUNT);
  shC.clear();
  const cHdr = ['商品名', '税込単価', '年度合計(発送済)', '未発送(前受含む)', ...months];
  styleHeader_(shC.getRange(1,1,1,cHdr.length).setValues([cHdr]));
  let feeRowIdx = -1;
  const cRows = order.map((k, i) => {
    const name = String(rowInfo[k].item);
    if (name === '送料') {
      feeRowIdx = i;
      const mv = months.map(m => feeShipByMonth[m] || 0);
      return [name, rowInfo[k].price, mv.reduce((a,b)=>a+b,0), '', ...mv];
    }
    const byM = countMap[k] || {};
    const mv = months.map(m => byM[m] || 0);
    return [name, rowInfo[k].price, mv.reduce((a,b)=>a+b,0), pendingMap[k] || 0, ...mv];
  });
  if (cRows.length) {
    shC.getRange(2,1,cRows.length,cHdr.length).setValues(cRows);
    shC.getRange(2,2,cRows.length,1).setNumberFormat('¥#,##0');
    if (feeRowIdx >= 0) shC.getRange(2 + feeRowIdx, 3, 1, cHdr.length - 2).setNumberFormat('¥#,##0');
    const bgs = cRows.map((row, i) => {
      const isFeeRow = isFee_(row[0]);
      return new Array(cHdr.length).fill(isFeeRow ? FEE_BG : (i % 2 ? STRIPE_BG : '#ffffff'));
    });
    shC.getRange(2,1,cRows.length,cHdr.length).setBackgrounds(bgs);
    shC.getRange(2,3,cRows.length,1).setFontWeight('bold');
  }
  shC.setFrozenRows(1); shC.setFrozenColumns(2);
  shC.autoResizeColumns(1, 1);

  ss.toast('発送内訳を作成中…', '⏳ 更新 7/7', 30);
  const shB = ss.getSheetByName(SH_BREAK) || ss.insertSheet(SH_BREAK);
  shB.clear();
  const bHdr = ['商品名', '税込単価', '注文月', '合計(発送済)', '未発送', ...months];
  styleHeader_(shB.getRange(1,1,1,bHdr.length).setValues([bHdr]));
  const bRows = [], bBgs = [];
  let stripe = false;
  for (const k of order) {
    const bm = breakMap[k];
    if (!bm) continue;
    stripe = !stripe;
    for (const om of Object.keys(bm).sort()) {
      const bo = bm[om];
      const mv = months.map(m => bo[m] || 0);
      const shippedTotal = mv.reduce((a,b)=>a+b,0);
      const pend = bo['未発送'] || 0;
      if (!shippedTotal && !pend) continue;
      bRows.push([rowInfo[k].item, rowInfo[k].price, om, shippedTotal, pend, ...mv]);
      bBgs.push(new Array(bHdr.length).fill(stripe ? STRIPE_BG : '#ffffff'));
    }
  }
  if (bRows.length) {
    shB.getRange(2,1,bRows.length,bHdr.length).setValues(bRows);
    shB.getRange(2,2,bRows.length,1).setNumberFormat('¥#,##0');
    shB.getRange(2,1,bRows.length,bHdr.length).setBackgrounds(bBgs);
  }
  shB.setFrozenRows(1); shB.setFrozenColumns(3);
  shB.setTabColor('#a142f4');

  let qtyFromCount = 0;
  Object.keys(countMap).forEach(k => {
    if (String(rowInfo[k] && rowInfo[k].item) === '送料') return;
    Object.keys(countMap[k]).forEach(m => qtyFromCount += countMap[k][m]);
  });
  let qtyFromSheet = 0;
  cRows.forEach((row, i) => {
    if (i === feeRowIdx) return;
    for (let c = 4; c < row.length; c++) qtyFromSheet += Number(row[c]) || 0;
  });
  let qtyFromBreak = 0;
  bRows.forEach(row => qtyFromBreak += Number(row[3]) || 0);
  const feeCalc = Object.keys(feeShipByMonth).reduce((a, m) => a + feeShipByMonth[m], 0);
  const feeSheet = feeRowIdx >= 0 ? Number(cRows[feeRowIdx][2]) || 0 : 0;
  let checkResult;
  if (qtyFromCount === qtyFromSheet && qtyFromCount === qtyFromBreak && Math.abs(feeCalc - feeSheet) < 0.5) {
    checkResult = '✅ 一致（明細=' + qtyFromCount + '個 / 集計=' + qtyFromSheet + '個 / 内訳=' + qtyFromBreak + '個 / 送料' + fmtYen_(feeSheet) + '）';
  } else {
    checkResult = '🛑 不一致！（明細=' + qtyFromCount + ' / 集計=' + qtyFromSheet + ' / 内訳=' + qtyFromBreak + ' / 送料 計算' + fmtYen_(feeCalc) + ' vs 表示' + fmtYen_(feeSheet) + '）→ このまま使わず、更新ログを添えて相談してください';
    warn.unshift(checkResult);
  }

  const shX = ss.getSheetByName(SH_CHECK);
  shX.clear();
  let row = 1;
  const block = (title, cnt, hdr, rows, bannerBg, bannerFg) => {
    const needRows = row + rows.length + 2;
    if (shX.getMaxRows() < needRows) shX.insertRowsAfter(shX.getMaxRows(), needRows - shX.getMaxRows());
    if (shX.getMaxColumns() < hdr.length) shX.insertColumnsAfter(shX.getMaxColumns(), hdr.length - shX.getMaxColumns());
    shX.getRange(row,1,1,hdr.length).merge()
       .setValue(title + '（' + cnt + '件）')
       .setFontWeight('bold').setFontSize(12)
       .setBackground(bannerBg).setFontColor(bannerFg)
       .setVerticalAlignment('middle');
    shX.setRowHeight(row, 32); row++;
    shX.getRange(row,1,1,hdr.length).setValues([hdr]).setFontWeight('bold').setBackground('#f1f3f4'); row++;
    if (rows.length) { shX.getRange(row,1,rows.length,hdr.length).setValues(rows); row += rows.length; }
    row++;
  };
  const chkHdr = ['注文番号','注文日','商品名','数量','発送日','入金日','決済方法/未回収','Payment ID(振込番号)'];
  block('🔴 売掛：発送済みなのに入金が確認できない注文', checkUri.length, chkHdr, checkUri, '#d93025', '#ffffff');
  block('🟠 一部入金：入金はあるが未回収分が残る注文', checkPartial.length, chkHdr, checkPartial, '#e8710a', '#ffffff');
  block('🟡 前受：入金済みでまだ発送していない注文', checkMae.length, chkHdr, checkMae, '#f9ab00', '#ffffff');

  // ★ v22段階1: 発送日の手入力シートを生成/更新(集計には未反映)
  ss.toast('発送日の手入力シートを更新中…', '⏳ 仕上げ', 30);
  const shipInfo = buildShipDateSheet_(ss, oVals, col);

  const shL = ensureLogSheet_(ss);
  shL.appendRow([
    Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm'),
    oVals.length - 1, latestOrder ? fmtDate_(latestOrder) : '',
    spRows, latestSp ? fmtDate_(latestSp) : '',
    kmRows, latestKm ? fmtDate_(latestKm) : '',
    detail.length, checkUri.length, checkPartial.length, checkMae.length, checkManual.length,
    newKeys.length, qtyFromSheet, feeSheet,
    checkResult,
    warn.concat(info).join(' ／ '),
  ]);

  ss.toast('完了!', '✅ 更新', 5);
  const notes = warn.concat(info);
  if (outOfFY) notes.push('📅 期間外発送(集計対象外): ' + outOfFY + '行');
  if (mergedCnt) notes.push('🧹 商品マスタの重複 ' + mergedCnt + '行を自動統合');
  if (newKeys.length) notes.push('🆕 新商品 ' + newKeys.length + '件を追加(黄色マーク)');
  if (taxMissing) notes.push('⚠️ 税率が未入力の商品が ' + taxMissing + '件(商品基礎データを確認)');
  notes.push('📝 発送日の手入力: ' + shipInfo.count + '行(うち🔴要確認 ' + shipInfo.red + '件)');
  fancyDialog_('✅ 更新完了　' + (checkResult.charAt(0) === '✅' ? '🧪整合性OK' : '🛑整合性NG'), [
    ['🔴', '売掛(未入金)', checkUri.length + '件'],
    ['🟠', '一部入金', checkPartial.length + '件'],
    ['🟡', '前受(未発送)', checkMae.length + '件'],
    ['📝', '発送日確認', shipInfo.red + '件'],
  ], notes);

  if (newItemsForDialog.length) promptTaxRates_(newItemsForDialog);
}
