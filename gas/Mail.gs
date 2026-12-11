/**
 * おりーぶ庵 車両管理表：期限のお知らせメール（Apps Script）
 * 車両アプリやAI-OSを開いていなくても、期限が近づいたらメールで知らせます。
 *
 * ■ 入れ方（1回だけ）※いまの「コード.gs（Code.gs）」はそのまま。さわりません
 *   1) 車両管理表 → 拡張機能 → Apps Script
 *   2) 左の「ファイル」の ＋ →「スクリプト」→ 名前を「Mail」にする
 *   3) 中身をすべて消して、このファイルを貼る
 *   4) 下の AIOS_MAIL_TO の 'ここに送り先' を、送り先のメールアドレスに書きかえる
 *        何人かに送るときは、カンマで区切ります（例：'a@example.com, b@example.com'）
 *   5) 保存（💾）→ 上の関数の選択で「aiosMailSetup」を選んで ▶実行
 *        許可の画面が出たら、ご自分のアカウントで許可（メールを送る・毎朝動かすための許可です）
 *   6) すぐに「お知らせメールの設定ができました」というメールが届けば完了。あとは毎朝自動です
 *
 * ■ 届く日（毎日同じメールが届かないように）
 *   ・お知らせを始める日（車検などは90日前、自動車税は30日前、次回点検は14日前）
 *   ・60日前・30日前・14日前・7日前・3日前・前日・当日
 *   ・過ぎてしまったもの（自動車税をのぞく）は、毎週月曜日
 *   その日に届くメールには、そのとき近づいている期限をまとめて全部のせます
 *
 * ■ 止めるとき：関数の選択で「aiosMailStop」を選んで ▶実行
 * ■ 試しに今すぐ送るとき：「aiosMailTest」を ▶実行
 *
 * ■ 守っていること
 *   ・スプレッドシートは読むだけです。書きこみ・書式の変更はしません
 *   ・送り先のアドレスは、このApps Scriptの中だけに書きます（GitHubなど公開の場所には書きません）
 */
const AIOS_MAIL_TO = 'ここに送り先';
const AIOS_MAIL_HOUR = 8;                    // 毎朝この時（8時台）に調べます
const AIOS_APP_URL = 'https://olive-an.github.io/olive-sharyou/';
// お知らせを始める日数（車両アプリの⚙のはじめの値と同じ）
const AIOS_WARN = { '車検': 90, '自賠責': 90, '任意保険': 90, 'リース満了': 90, '自動車税': 30, '次回点検': 14 };
const AIOS_MILESTONES = [60, 30, 14, 7, 3, 1, 0];

/* ---------- 設定・停止・ためし ---------- */
function aiosMailSetup() {
  const to = aiosMailTo_();
  aiosMailStop();
  ScriptApp.newTrigger('aiosDailyMail').timeBased().everyDays(1).atHour(AIOS_MAIL_HOUR).create();
  const list = aiosDeadlines_(aiosToday_());
  MailApp.sendEmail({
    to: to,
    subject: '【車両】お知らせメールの設定ができました',
    body: 'これから毎朝' + AIOS_MAIL_HOUR + '時台に車両管理表を調べて、期限が近づいたときにお知らせします。\n\n' +
      aiosText_(list, 'いま近づいている期限') + '\n車両アプリ：' + AIOS_APP_URL + '#期限\n',
    htmlBody: '<p>これから毎朝' + AIOS_MAIL_HOUR + '時台に車両管理表を調べて、期限が近づいたときにお知らせします。</p>' +
      aiosHtml_(list, 'いま近づいている期限')
  });
  return '設定しました（送り先 ' + to.split(',').length + '件）';
}
function aiosMailStop() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'aiosDailyMail') ScriptApp.deleteTrigger(t);
  });
}
function aiosMailTest() { return aiosDailyMail(true); }

/* ---------- 毎朝動く本体 ---------- */
function aiosDailyMail(force) {
  const today = aiosToday_();
  const list = aiosDeadlines_(today);
  const monday = today.getDay() === 1;
  const hit = list.filter(function (x) {
    if (x.d < 0) return monday && x.kind !== '自動車税';
    return x.d === x.warn || AIOS_MILESTONES.indexOf(x.d) >= 0;
  });
  if (!hit.length && force !== true) return '今日は送りません';
  const md = (today.getMonth() + 1) + '/' + today.getDate();
  const subject = list.length
    ? '【車両】期限のお知らせ ' + list.length + '件（' + md + '）' + (list.some(function (x) { return x.d <= 7; }) ? '　※7日以内あり' : '')
    : '【車両】いま近づいている期限はありません（' + md + '）';
  MailApp.sendEmail({
    to: aiosMailTo_(), subject: subject,
    body: aiosText_(list, '近づいている期限') + '\n車両アプリ：' + AIOS_APP_URL + '#期限\n' +
      '（このメールは車両管理表のApps Scriptから自動で送っています）\n',
    htmlBody: aiosHtml_(list, '近づいている期限') +
      '<p style="color:#6B7280;font-size:12px">このメールは車両管理表のApps Scriptから自動で送っています。</p>'
  });
  return '送りました（' + list.length + '件）';
}

/* ---------- 期限を集める ---------- */
function aiosMailTo_() {
  const to = String(AIOS_MAIL_TO || '').split(/[,、，;\s]+/).filter(function (x) { return /.+@.+\..+/.test(x); });
  if (!to.length || AIOS_MAIL_TO === 'ここに送り先') throw new Error('AIOS_MAIL_TO に送り先のメールアドレスを入れてください');
  return to.join(',');
}
function aiosToday_() { const n = new Date(); return new Date(n.getFullYear(), n.getMonth(), n.getDate()); }
// 「2026/09/05」「2026-9-5」「2026年9月5日」→ 日付
function aiosDate_(s) {
  const m = String(s == null ? '' : s).match(/(\d{4})\s*[\/\-年.]\s*(\d{1,2})\s*[\/\-月.]\s*(\d{1,2})/);
  return m ? new Date(+m[1], +m[2] - 1, +m[3]) : null;
}
function aiosDays_(d, today) { return Math.round((d - today) / 86400000); }
function aiosFmt_(d) { return d.getFullYear() + '/' + (d.getMonth() + 1) + '/' + d.getDate(); }
function aiosRows_(k) {
  const t = read_(k);
  return t.rows.map(function (r) { const h = {}; t.heads.forEach(function (hd, i) { if (hd) h[hd] = r.v[i]; }); return h; });
}
function aiosDeadlines_(today) {
  const out = [];
  const add = function (car, kind, date) {
    if (!date) return;
    const d = aiosDays_(date, today);
    if (d > AIOS_WARN[kind]) return;
    out.push({ car: car, kind: kind, date: date, d: d, warn: AIOS_WARN[kind] });
  };
  const names = {};
  aiosRows_('cars').forEach(function (h) {
    const car = [h['メーカー'], h['車種名'] || h['車名']].filter(Boolean).join(' ') + (h['ナンバー'] ? '（' + h['ナンバー'] + '）' : '');
    if (!car) return;
    if (h['管理No']) names[h['管理No']] = car;
    add(car, '車検', aiosDate_(h['車検満了日']));
    add(car, '自賠責', aiosDate_(h['自賠責満了日']));
    add(car, '任意保険', aiosDate_(h['任意保険満了日']));
    add(car, 'リース満了', aiosDate_(h['リース満了日']));
    // 自動車税：自己所有か、納付月が入っている車だけ。納付月の月末が目安（空なら5月）
    const tm = String(h['自動車税納付月'] || '').trim();
    if (tm || /自己/.test(String(h['所有区分'] || ''))) {
      const n = parseInt(tm.replace(/[^0-9]/g, ''), 10), m = (n >= 1 && n <= 12) ? n : 5;
      let due = new Date(today.getFullYear(), m, 0);
      if (due < today) due = new Date(today.getFullYear() + 1, m, 0);
      add(car, '自動車税', due);
    }
  });
  // 次回点検：車ごとに、いちばん新しい「次回予定日」だけ
  try {
    const last = {};
    aiosRows_('repairs').forEach(function (h) {
      const nx = aiosDate_(h['次回予定日']); if (!nx) return;
      const key = h['管理No'] || h['車種名'] || '';
      if (!last[key] || last[key].nx < nx) last[key] = { nx: nx, car: names[h['管理No']] || h['車種名'] || '（車名なし）' };
    });
    Object.keys(last).forEach(function (k) { add(last[k].car, '次回点検', last[k].nx); });
  } catch (e) { /* 点検・修理記録のシートがなくても、ほかは送ります */ }
  return out.sort(function (a, b) { return a.d - b.d; });
}

/* ---------- メールの中身 ---------- */
function aiosWhen_(x) {
  if (x.d < 0) return x.kind === '自動車税' ? '過去' : (-x.d) + '日超過';
  return x.d === 0 ? '今日' : 'あと' + x.d + '日';
}
function aiosMark_(x) { return x.d < 0 ? '🔴' : x.d <= 30 ? '🟠' : '🟡'; }
function aiosText_(list, title) {
  if (!list.length) return title + '：ありません\n';
  return '■ ' + title + '（' + list.length + '件）\n' + list.map(function (x) {
    return aiosMark_(x) + ' ' + aiosWhen_(x) + '　' + x.car + '　' + x.kind + '　' + aiosFmt_(x.date) + (x.kind === '自動車税' ? '（月末の目安）' : '');
  }).join('\n') + '\n';
}
function aiosEsc_(s) { return String(s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
function aiosHtml_(list, title) {
  if (!list.length) return '<p>' + aiosEsc_(title) + '：ありません</p>';
  const rows = list.map(function (x) {
    const bg = x.d < 0 ? '#B42318' : x.d <= 30 ? '#C2410C' : '#A16207';
    return '<tr><td style="padding:6px 8px;border-bottom:1px solid #E5E7EB"><span style="background:' + bg +
      ';color:#fff;border-radius:999px;padding:2px 8px;font-size:12px;white-space:nowrap">' + aiosEsc_(aiosWhen_(x)) + '</span></td>' +
      '<td style="padding:6px 8px;border-bottom:1px solid #E5E7EB">' + aiosEsc_(x.car) + '</td>' +
      '<td style="padding:6px 8px;border-bottom:1px solid #E5E7EB;white-space:nowrap"><b>' + aiosEsc_(x.kind) + '</b></td>' +
      '<td style="padding:6px 8px;border-bottom:1px solid #E5E7EB;white-space:nowrap">' + aiosFmt_(x.date) +
      (x.kind === '自動車税' ? '<br><span style="font-size:11px;color:#6B7280">月末の目安</span>' : '') + '</td></tr>';
  }).join('');
  return '<p style="font-size:15px"><b>' + aiosEsc_(title) + '（' + list.length + '件）</b></p>' +
    '<table style="border-collapse:collapse;font-size:14px">' + rows + '</table>' +
    '<p><a href="' + AIOS_APP_URL + '#期限" style="display:inline-block;background:#155AA0;color:#fff;text-decoration:none;' +
    'border-radius:8px;padding:8px 14px;font-weight:bold">車両アプリで期限を見る</a></p>';
}
