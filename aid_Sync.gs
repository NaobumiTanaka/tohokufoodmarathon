/**
 * 東北風土マラソン2027 エイド運営管理アプリ ― 運営計画スプレッドシートとの連動
 *
 * 「TFM2027_6000人想定_運営計画」（Googleスプレッドシート）で計算した数字を、
 * エイド運営管理アプリのシート（aids / menu / checklist / settings）に反映します。
 *
 * ===== 使い方 =====
 * 1. エイド運営管理API（Apps Script）に、このファイルを「ファイルを追加 → スクリプト」で貼り付ける
 * 2. コード.gs の MENU_TARGETS に 'lap1' を足す（1行だけ）:
 *      const MENU_TARGETS = ['all', 'lap1', 'full', 'full1', 'full2', 'half'];
 * 3. 関数 syncFromPlan を選んで実行（初回は運営計画スプレッドシートを読む権限の承認が出る）
 * 4. 関数 installPlanSyncTrigger を1回実行すると、以後1時間ごとに自動で反映される
 * 5. デプロイを管理 → 鉛筆 → 新バージョン → デプロイ（URLは変わらない）
 *
 * 運営計画スプレッドシートを作り直してIDが変わったら、setPlanSheetId('新しいID') を実行する。
 *
 * ===== 上書きのルール =====
 * - 計画で決める数字（活動予定人数・エイド食の数量・水/スポドリ/紙コップ/氷などの数量・申込人数）は毎回上書き
 * - リーダー名は、アプリ側が空欄のときだけ入れる（現場で書き換えた名前は消さない）
 * - チェック状態（checked）や、アプリで手入力した品目はそのまま残す
 * - 連動で入れた提供エイドには memo に「[計画連動]」が付く。これが付いた行だけ更新・削除する
 */

const PLAN_SHEET_ID_DEFAULT = '1M3puB841GnFzKAADnk3z4GUyDcj8it9DqjEMKw4wzs0';
const PLAN_TAG = '[計画連動]';

function setPlanSheetId(id) {
  PropertiesService.getScriptProperties().setProperty('PLAN_SHEET_ID', id);
}

function planSS_() {
  const id = PropertiesService.getScriptProperties().getProperty('PLAN_SHEET_ID') || PLAN_SHEET_ID_DEFAULT;
  return SpreadsheetApp.openById(id);
}

/** 計画シートの値を2次元配列で取得（表示値ではなく計算済みの値） */
function planValues_(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh) throw new Error('運営計画にシートがありません: ' + name);
  return sh.getDataRange().getValues();
}

/** A列が「エイドN」の行を { 'A1': row, ... } で返す */
function rowsByAid_(values) {
  const out = {};
  values.forEach(function (r) {
    const m = String(r[0]).match(/^エイド(\d+)$/);
    if (m) out['A' + m[1]] = r;
  });
  return out;
}

// エイド計画の見出し行（A列が「エイド」の行）から、必要な列の位置を探す。
// 同じ見出しが2回ある列（提供元・2027数量）は、左から1つ目が1周目、2つ目が2周目。
function planAidCols_(values) {
  const head = values.filter(function (r) { return String(r[0]).trim() === 'エイド'; })[0] || [];
  const norm = function (v) { return String(v).replace(/\s/g, ''); };
  const pos = function (label, nth) {
    let seen = 0;
    for (let i = 0; i < head.length; i++) {
      if (norm(head[i]) === label) { if (seen === nth) return i; seen++; }
    }
    throw new Error('エイド計画に見出し「' + label + '」が見つかりません');
  };
  return {
    km: pos('km（1周目）', 0), p1: pos('1周目提供品', 0), s1: pos('提供元', 0), q1: pos('2027数量', 0),
    p2: pos('2周目（フル専用）提供品', 0), s2: pos('提供元', 1), q2: pos('2027数量', 1), staff: pos('2027採用人数', 0)
  };
}

function n_(v) { const x = Number(v); return isNaN(x) ? 0 : x; }

function installPlanSyncTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'syncFromPlan') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('syncFromPlan').timeBased().everyHours(1).create();
}

function syncFromPlan() {
  return withLock(function () { return syncFromPlan_(); });
}

function syncFromPlan_() {
  const plan = planSS_();
  const now = new Date().toISOString();
  const report = [];

  // ---------- 1. 申込人数（settings） ----------
  const pre = planValues_(plan, '前提条件');
  let full = 0, half = 0;
  pre.forEach(function (r) {
    if (r[0] === 'フル') full = n_(r[3]);
    if (r[0] === 'ハーフ合計') half = n_(r[3]);
  });
  if (full && half) {
    const st = sheet('settings');
    const rows = readObjects(st);
    [['full_entries', full], ['half_entries', half]].forEach(function (kv) {
      const r = rows.filter(function (x) { return x.key === kv[0]; })[0];
      if (r) st.getRange(r._row, 2).setNumberFormat('@').setValue(String(kv[1]));
      else st.appendRow([kv[0], String(kv[1])]);
    });
    report.push('申込人数 フル' + full + ' / ハーフ' + half);
  }

  // ---------- 2. エイド（aids）: 活動予定人数・リーダー ----------
  // エイド計画は列の位置ではなく見出し名で読む（列を足したり動かしたりしても連動が崩れないように）
  const planAidValues = planValues_(plan, 'エイド計画');
  const AC = planAidCols_(planAidValues);
  const plan_aid = rowsByAid_(planAidValues);
  const plan_team = rowsByAid_(planValues_(plan, 'エイド体制（リーダー）')); // D:エリアマネ E:補佐 F:リーダー案
  const plan_water = rowsByAid_(planValues_(plan, '給水・コップ エイド別'));  // H:水ケース I:スポドリケース J:水カップ K:スポドリカップ N:タンク O:保冷バッグ P:コンテナ R:保冷剤
  const iceTotal = (function () {
    let v = 0;
    planValues_(plan, '飲料・氷').forEach(function (r) { if (r[0] === '氷') v = n_(r[1]); });
    return v;
  })();

  const aidSheet = sheet('aids');
  let aids = readObjects(aidSheet);
  // アプリにないエイド（例: エイド10）を追加。座標は空欄（地図には出ない。アプリの編集画面で入れてください）
  Object.keys(plan_aid).forEach(function (id) {
    if (aids.some(function (a) { return String(a.id) === id; })) return;
    const no = Number(id.slice(1));
    const r = plan_aid[id];
    aidSheet.appendRow([id, no, 'エイド' + no, '', '', n_(r[AC.km]), '', '', '', '', 0, '水・スポーツドリンク', 'preparing', '', now]);
    report.push(id + ' を追加（座標は未設定）');
  });
  aids = readObjects(aidSheet);

  aids.forEach(function (a) {
    const id = String(a.id);
    const pa = plan_aid[id];
    if (!pa) return;
    const f = { volunteers_planned: n_(pa[AC.staff]), updated_at: now };
    const pw = plan_water[id];
    if (pw) f.water = n_(pw[8]) > 0 ? '水・スポーツドリンク' : '水のみ';
    const pt = plan_team[id];
    if (pt && String(a.leader || '') === '') {
      const leader = String(pt[5] || '');
      // 「（リーダー名は…記載なし）」のような未確定の文言は入れない
      if (leader && leader.indexOf('記載なし') === -1) f.leader = leader;
    }
    if (pt && String(a.sub_leader || '') === '' && pt[3]) {
      f.sub_leader = 'エリアマネ ' + pt[3] + (pt[4] ? ' / 補佐 ' + pt[4] : '');
    }
    setFields('aids', id, f);
  });
  report.push('活動予定人数・リーダーを反映');

  // ---------- 3. 提供エイド（menu） ----------
  const menuSheet = sheet('menu');
  const menu = readObjects(menuSheet);
  const want = [];  // [aid_id, item, provider, qty, target]
  Object.keys(plan_aid).forEach(function (id) {
    const r = plan_aid[id];
    const lap2qty = n_(r[AC.q2]);
    if (r[AC.p1]) want.push([id, String(r[AC.p1]), String(r[AC.s1] || ''), n_(r[AC.q1]), lap2qty > 0 ? 'lap1' : 'all']);
    if (lap2qty > 0 && r[AC.p2]) want.push([id, String(r[AC.p2]), String(r[AC.s2] || ''), lap2qty, 'full2']);
  });
  const keyOf = function (aid, target) { return aid + '|' + target; };
  const wantKeys = {};
  want.forEach(function (w) { wantKeys[keyOf(w[0], w[4])] = w; });
  // 既存の連動行を更新 / 不要になった連動行を削除（下の行から消す）
  const toDelete = [];
  menu.forEach(function (m) {
    if (String(m.memo || '').indexOf(PLAN_TAG) === -1) return;
    const w = wantKeys[keyOf(String(m.aid_id), String(m.target))];
    if (w) {
      menuSheet.getRange(m._row, 3, 1, 4).setValues([[w[1], w[2], w[3], '食']]);
      menuSheet.getRange(m._row, 9).setValue(now);
      delete wantKeys[keyOf(w[0], w[4])];
    } else {
      toDelete.push(m._row);
    }
  });
  toDelete.sort(function (a, b) { return b - a; }).forEach(function (row) { menuSheet.deleteRow(row); });
  Object.keys(wantKeys).forEach(function (k) {
    const w = wantKeys[k];
    menuSheet.appendRow([newId('m'), w[0], w[1], w[2], w[3], '食', w[4], PLAN_TAG + ' 運営計画の数量', now]);
  });
  report.push('提供エイド ' + want.length + '品目');

  // ---------- 4. 備品チェックリスト（checklist）の数量 ----------
  const chk = sheet('checklist');
  let checks = readObjects(chk);
  const perAidIce = iceTotal ? Math.ceil(iceTotal / 14) : '';
  let added = 0, updated = 0;
  Object.keys(plan_water).forEach(function (id) {
    if (!aids.some(function (a) { return String(a.id) === id; })) return;
    const w = plan_water[id];
    const items = [
      ['水(2L)', n_(w[7]) * 6, '本'],
      ['スポーツドリンク', n_(w[8]) * 6, '本'],
      ['紙コップ', n_(w[9]) + n_(w[10]), '個'],
      ['氷', perAidIce, 'kg'],
      ['ウォータータンク（アイリス協賛）', n_(w[13]), '個'],
      ['保冷バッグ（アイリス協賛）', n_(w[14]), '個'],
      ['折りたたみコンテナ（アイリス協賛）', n_(w[15]), '個'],
      ['保冷剤（アイリス協賛）', n_(w[17]), '個']
    ];
    items.forEach(function (it) {
      if (it[1] === 0 && it[0] !== '水(2L)') return;   // 0個の品目は追加しない（スポドリなしのエイドなど）
      const c = checks.filter(function (x) { return String(x.aid_id) === id && String(x.item) === it[0]; })[0];
      if (c) {
        if (String(c.qty) !== String(it[1])) { chk.getRange(c._row, 4).setValue(it[1]); updated++; }
      } else {
        chk.appendRow([newId('c'), id, it[0], it[1], it[2], false, '', '', 500 + added]);
        added++;
      }
    });
  });
  report.push('備品数量 更新' + updated + '件・追加' + added + '件');

  writeLog('syncFromPlan', report.join(' / '));
  Logger.log(report.join('\n'));
  return { success: true, report: report };
}
