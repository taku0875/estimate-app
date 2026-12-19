// せしゅらくの画面。
// 流れ: 物件情報を入力 → 工事(大項目)と水回りの範囲を選ぶ → 内訳に数量を入力 → Excel を出力
// web/build.py がこのファイルを単体HTML版に組み込む。そのとき「Excelを出力」から「起動」の手前までは
// web/export_xlsx.js に差し替わるので、両方で使う処理はそれより前に置く。

const API = (window.APP_CONFIG && window.APP_CONFIG.API_BASE || "").replace(/\/$/, "");
const STRUCT = { wood: "木造", steel: "鉄骨造", rc: "RC造" };
const FLOOR_LABEL = { 1: "平屋", 2: "2階建て", 3: "3階建て" };
// Excelの形式(見本のExcelに合わせた2種類)。工事名の初期値も形式ごとに持つ
const FORMATS = {
  renovation: { name: "リノベーション工事", title: "リノベーション工事" },
  mizumawari: { name: "水回りリフォーム", title: "水回り工事" },
  exterior: { name: "外装工事", title: "外装工事" },
  interior: { name: "内装工事", title: "内装工事" },
  landscape: { name: "外構工事", title: "外構工事" },
};
const $ = (s, r = document) => r.querySelector(s);
const esc = s => String(s ?? "").replace(/[&<>"']/g, m => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[m]));

// ---- 画面の状態 ----
let catalog = [];           // 大項目の一覧 [{id, name, items: [...]}]。items の形は backend/catalog.json を参照
let presets = [];           // 工事の種類ごとの大項目 [{name, ids, format}]
let plumbing = { fixtures: [] }; // 水回りの設備(キッチン等)
const selected = new Set(); // 選択中の大項目 id
const openCats = new Set(); // 内訳で開いている大項目 id
const fixturesOn = new Set(); // 水回りで選択中の設備のキー(kitchen など)
let structure = "wood";     // 構造(STRUCT のキー)
let floors = 2;             // 階数
const COMPANY = "株式会社石丸ハウスセンター";
// 工事の種類(複数選択)。リノベーション工事は建物全体の概念で、水回り・内装・外装がすべて入った状態
const TYPE_ORDER = ["mizumawari", "interior", "exterior", "landscape"];
const TYPE_NAME = { mizumawari: "水回り", interior: "内装", exterior: "外装", landscape: "外構" };
const TRIO = ["mizumawari", "interior", "exterior"];
const types = new Set(TRIO);   // 選択中の工事の種類
const variantSel = {};         // 種類ごとに選んだ範囲の番号の集合(外装: 屋根/外壁、内装: 張り替え/塗り替え/上張り)。水回りの範囲と同じく、複数選べる
let custom = false;            // 大項目のカードを個別に変えたか
const isTrio = () => TRIO.every(t => types.has(t));
const preset = f => presets.find(p => p.format === f);
// その種類だけを選んだときは、solo_variants(標準見積書に合わせた範囲)があればそれを使う
const typeVariants = f => { const p = preset(f) || {}; return (types.size === 1 && p.solo_variants) ? p.solo_variants : (p.variants || []); };

// 構造・階数・水回りの範囲に合う項目だけを表示・出力する。fixtures を持つ項目は、そのどれかが選ばれていれば出す
// 項目の scopes(例: "exterior:roof")は、その種類を選んでいて、その範囲にチェックがあるときだけ出す。
// 水回りには内装の項目も入るので、水回りを選んでいるときは、内装の項目はすべて出す
const scopeOk = it => !it.scopes || it.scopes.some(tag => {
  const [t, key] = tag.split(":"), i = typeVariants(t).findIndex(v => v.key === key);
  if (i < 0 || (t === "interior" && types.has("mizumawari"))) return true;
  return types.has(t) && variantSel[t].has(i);
});
// 水回りだけを選んだときは、水回りの標準見積書の項目(sets)だけを出す。それ以外のときは、水回り専用の項目(only)は出さない
const mizuOnly = () => types.size === 1 && types.has("mizumawari");
const setOk = it => mizuOnly() ? (it.sets || []).includes("mizumawari") : it.only !== "mizumawari";
const visible = it =>
  setOk(it) &&
  scopeOk(it) &&
  (!it.minFloors || it.minFloors <= floors) &&
  (!it.structures || it.structures.includes(structure)) &&
  (!it.fixtures || it.fixtures.some(f => fixturesOn.has(f)));
const visibleItems = c => c.items.filter(i => !i.group && visible(i));
const selectedCats = () => catalog.filter(c => selected.has(c.id));
const structLabel = () => `${STRUCT[structure]}・${FLOOR_LABEL[floors]}`;

// 数量は案件ごとに手で入力する。未入力(空)の項目は内訳で黄色にして、サマリに件数を出す
const needsQty = it => !it.group && (it.qty == null || it.qty === "");

// 工事の種類に「水回り」(リノベーション工事を含む)があり、選択中の工事に水回りの項目が含まれるときだけ、設備の選択を出す。他の種類では設備はすべて対象
const hasFixtureItems = () => types.has("mizumawari") && selectedCats().some(c => c.items.some(i => i.fixtures && (!i.minFloors || i.minFloors <= floors)));
const plumbingLabel = () => {
  if (!hasFixtureItems()) return "";
  const names = plumbing.fixtures.filter(f => fixturesOn.has(f.key)).map(f => f.name);
  return names.length ? names.join("＋") : "なし";
};

// ---- 描画 ----
const ICONS = {
  1: '<path d="M14 4l6 6-3 3-6-6zM12 8L4 16l4 4 8-8"/>',
  2: '<path d="M3 8l9-4 9 4-9 4zM3 13l9 4 9-4M3 17l9 4 9-4"/>',
  3: '<path d="M4 20V8l8-4 8 4v12M9 20v-6h6v6M4 12h16"/>',
  4: '<path d="M2 12l10-8 10 8M5 10v10h14V10"/>',
  5: '<rect x="4" y="4" width="16" height="16" rx="1"/><path d="M4 12h16M12 4v8M8 12v8M16 12v8"/>',
  6: '<rect x="5" y="3" width="14" height="18" rx="1"/><path d="M12 3v18M5 12h14"/>',
  7: '<path d="M4 4h12v6H4zM16 7h4v6h-8v3M10 16h4v5h-4z"/>',
  8: '<path d="M13 2L5 14h6l-1 8 8-12h-6z"/>',
  9: '<path d="M12 3s6 6.5 6 11a6 6 0 0 1-12 0c0-4.5 6-11 6-11z"/>',
  10: '<path d="M3 12h18v3a5 5 0 0 1-5 5H8a5 5 0 0 1-5-5zM6 12V6a2 2 0 0 1 4 0M5 20l-1 2M19 20l1 2"/>',
  11: '<path d="M5 3v18M19 3v18M5 7h14M5 12h14M5 17h14"/>',
  12: '<path d="M6 3h12v18l-3-2-3 2-3-2-3 2zM9 8h6M9 12h6"/>',
  13: '<path d="M3 20h18M5 20l4-8 3 4 3-6 4 10"/>',
  14: '<path d="M3 6h18v4H3zM3 14h8v4H3zM13 14h8v4h-8z"/>',
  15: '<path d="M3 17h18M5 17l2-8h10l2 8M9 13h6"/>',
  16: '<path d="M7 20V8h10v12M5 8h14M9 12h6"/>',
  17: '<path d="M3 8h18M5 8v12M19 8v12M3 8l3-4h12l3 4"/>',
};
// 大項目のアイコン(ICONS の番号)。画面の表示名は、末尾の「工事」と「（工事分類外）」を省く。Excelには正式名で出す
const ICON_OF = { 31: 4, 32: 5, 33: 11, 34: 12, 35: 3, 36: 14, 37: 12, 1: 11, 2: 1, 3: 2, 4: 3, 5: 4, 6: 5, 7: 2, 8: 3, 9: 6, 10: 6, 11: 7, 12: 5, 13: 7, 14: 8, 15: 8, 16: 9, 17: 10, 18: 14, 19: 9, 20: 12, 21: 3, 22: 12, 23: 12, 24: 13, 25: 14, 26: 15, 27: 16, 28: 17 };
const icon = id => `<svg viewBox="0 0 24 24" aria-hidden="true">${ICONS[ICON_OF[id]] || ICONS[12]}</svg>`;
const disp = name => name.replace(/（工事分類外）$/, "").replace(/木工事$/, "木工").replace(/工事$/, "");

const sameSet = (a, b) => a.size === b.size && [...a].every(x => b.has(x));

// 選んだ種類・区分から、選択する大項目を決める。リノベーション工事(水回り＋内装＋外装)は、基礎・鋼製建具なども含めた全体
function recompute() {
  selected.clear();
  for (const t of TYPE_ORDER) if (types.has(t)) {
    const vs = typeVariants(t);
    if (vs.length) vs.forEach((v, i) => variantSel[t].has(i) && v.ids.forEach(id => selected.add(id)));
    else {
      const p = preset(t) || { ids: [] };
      (types.size === 1 && p.solo_ids ? p.solo_ids : p.ids).forEach(id => selected.add(id)); // その種類だけのときは、標準見積書の大項目
    }
  }
  if (isTrio() && preset("renovation")) { // 3つの種類に入らない大項目(基礎・鋼製建具など)は、リノベーション工事のときに足す
    const covered = new Set(TRIO.flatMap(t => (preset(t) || { ids: [] }).ids));
    preset("renovation").ids.filter(id => !covered.has(id)).forEach(id => selected.add(id));
  }
  custom = false;
}

// 種類を切り替える。選ぶ大項目を決め直し、水回りの設備はすべて対象に戻す
function changeTypes() {
  plumbing.fixtures.forEach(f => fixturesOn.add(f.key));
  recompute();
  rerender();
}

// 書き出す形: すべて1枚の見積書(8列)。工事名は選んだ種類から作る
const exportFormat = () => (types.size === 1 && !mizuOnly() ? [...types][0] : "renovation"); // 水回りだけも、標準見積書(8列)
const typeLabel = () => {
  if (!types.size) return "未選択";
  if (types.size === 1) return FORMATS[[...types][0]].name;
  if (isTrio()) return "リノベーション工事" + (types.has("landscape") ? "＋外構" : "");
  return TYPE_ORDER.filter(t => types.has(t)).map(t => TYPE_NAME[t]).join("＋");
};
const typeTitle = () => {
  if (!types.size) return "";
  if (types.size === 1) return FORMATS[[...types][0]].title;
  if (isTrio()) return types.has("landscape") ? "リノベーション・外構工事" : "リノベーション工事";
  return TYPE_ORDER.filter(t => types.has(t)).map(t => TYPE_NAME[t]).join("・") + "工事";
};
const variantLabel = (sep = " / ") => TYPE_ORDER.filter(t => types.has(t) && typeVariants(t).length)
  .map(t => `${TYPE_NAME[t]}: ${typeVariants(t).filter((v, i) => variantSel[t].has(i)).map(v => v.name).join("＋") || "なし"}`).join(sep);

// 水回りの設備(水回りを含むときだけ表示)のチェックボックス
function renderPlumbing() {
  const box = $("#plumbing");
  box.hidden = !hasFixtureItems();
  if (box.hidden) return;
  $("#fixtures").innerHTML = plumbing.fixtures.map(f =>
    `<label><input type="checkbox" data-key="${f.key}" ${fixturesOn.has(f.key) ? "checked" : ""}>${esc(f.name)}</label>`).join("");
}

// 工事の種類のボタン(複数選択)。先頭のリノベーション工事は、水回り・内装・外装をまとめて選ぶ
function renderFormats() {
  // 狭い幅では、短い名前(リノベ・水回り・内装・外装・外構)にして、1段に収める
  const chip = (k, name, short, on) => `<button type="button" data-t="${k}" class="${on ? "on" : ""}"><span class="full">${name}</span><span class="short">${short}</span></button>`;
  $("#formats").innerHTML = chip("renovation", FORMATS.renovation.name, "リノベ", isTrio()) +
    TYPE_ORDER.map(t => chip(t, FORMATS[t].name, TYPE_NAME[t], types.has(t))).join("");
}

// 外装・内装の範囲(水回りの範囲と同じ形のチェック)。選んだ種類ごとに出す
function renderVariants() {
  const ts = TYPE_ORDER.filter(t => types.has(t) && typeVariants(t).length);
  $("#variants").hidden = !ts.length;
  $("#variants").innerHTML = ts.map(t => `<div class="plumb"><div class="plumb-h"><b>${TYPE_NAME[t]}の範囲</b></div><div class="fx">` +
    typeVariants(t).map((v, i) => `<label><input type="checkbox" data-t="${t}" data-v="${i}" ${variantSel[t].has(i) ? "checked" : ""}>${esc(v.name)}</label>`).join("") +
    `</div></div>`).join("");
}

// 工事(大項目)の選択カード
function renderCats() {
  renderFormats();
  renderVariants();
  renderPlumbing();
  $("#cats").innerHTML = catalog.map(c => `
    <label class="cat ${selected.has(c.id) ? "on" : ""}">
      <input type="checkbox" data-id="${c.id}" ${selected.has(c.id) ? "checked" : ""}>
      <span class="ico">${icon(c.id)}</span>
      ${esc(disp(c.name))}<small>${visibleItems(c).length}項目</small>
    </label>`).join("");
}

// 内訳の表の1行。i は大項目の items 内の位置
function itemRow(it, i) {
  const cls = [it.group ? "group" : "", needsQty(it) ? "todo" : ""].join(" ");
  const cells = it.group ? `<td colspan="4"></td>` : `
    <td class="n"><textarea class="fit" rows="1" data-f="spec" placeholder="仕様を記入">${esc(it.spec)}</textarea></td>
    <td class="q"><input data-f="qty" type="number" step="any" inputmode="decimal" placeholder="数量" value="${esc(it.qty)}"></td>
    <td class="u"><input data-f="unit" value="${esc(it.unit)}"></td>
    <td class="n"><textarea class="fit" rows="1" data-f="note" placeholder="摘要">${esc(it.note)}</textarea></td>`;
  return `
    <tr class="${cls}" data-i="${i}">
      <td><input data-f="name" value="${esc(it.name)}"></td>${cells}
      <td class="ac"><button class="mini" data-act="del" title="削除">✕</button><button class="mini" data-act="up" title="上へ">↑</button><button class="mini" data-act="down" title="下へ">↓</button></td>
    </tr>`;
}

// 仕様・摘要の欄は、長い文字は折り返して、欄の高さを文字に合わせる(開いている表だけ。閉じていると高さが測れない)
const fit = el => { if (el.scrollHeight) { el.style.height = "auto"; el.style.height = (el.scrollHeight + el.offsetHeight - el.clientHeight) + "px"; } }; // 枠線の分も足す
const fitAll = root => root.querySelectorAll("textarea.fit").forEach(fit);

// 内訳(選択中の大項目ごとの表)
function renderDetail() {
  const cats = selectedCats();
  $("#detailBody").innerHTML = cats.length ? cats.map(c => `
    <details ${openCats.has(c.id) ? "open" : ""} data-cat="${c.id}">
      <summary><span class="no">${c.no || c.id}</span>${esc(disp(c.name))}<small>${visibleItems(c).length}項目</small></summary>
      <div class="tbl"><table>
        <thead><tr><th>名称</th><th>仕様</th><th>数量</th><th>単位</th><th>摘要</th><th></th></tr></thead>
        <tbody>${c.items.map((it, i) => visible(it) ? itemRow(it, i) : "").join("")}</tbody>
      </table></div>
      <div class="tools"><button class="mini" data-act="add">＋ 項目を追加</button><button class="mini" data-act="addg">＋ 見出し(【 】)を追加</button></div>
    </details>`).join("") : `<p class="empty">「工事の種類」を選ぶと、内訳がここに表示されます。</p>`;
  renderSummary(cats);
  fitAll($("#detailBody"));
}

// 右側の「出力の内容」と左ナビの補足
function renderSummary(cats) {
  const items = cats.flatMap(visibleItems);
  const todo = items.filter(needsQty).length;
  const pl = plumbingLabel();
  $("#sType").textContent = typeLabel();
  $("#sFixRow").hidden = !types.has("mizumawari"); // 水回りを含むときだけ、選んだ設備を出す
  $("#sPlumb").textContent = pl || "なし";
  // 内装・外装の範囲は、水回りの設備と同じ形で、その種類を選んだときだけ出す
  document.querySelectorAll("#summary .varrow").forEach(e => e.remove());
  TYPE_ORDER.filter(t => types.has(t) && typeVariants(t).length).forEach(t => {
    const names = typeVariants(t).filter((v, i) => variantSel[t].has(i)).map(v => v.name).join("＋") || "なし";
    const row = document.createElement("div");
    row.className = "fixrow varrow";
    row.innerHTML = `<dt>${TYPE_NAME[t]}の範囲</dt><dd>${esc(names)}</dd>`;
    $("#sWorks").parentElement.before(row);
  });
  $("#sWorks").textContent = `${cats.length}種`;
  $("#sItems").textContent = `${items.length}項目`;
  $("#sTodo").textContent = todo ? `${todo}項目` : "なし";
  $("#sTodo").className = todo ? "warn" : "ok";
}

function rerender() { renderCats(); renderDetail(); }

// ---- イベント: 物件情報 ----
// (構造・階数の選択は画面から外してある。復活用は docs/復活用ストック.md)

// ---- イベント: 工事の種類 ----
$("#formats").addEventListener("click", e => {
  const k = e.target.dataset.t; if (!k) return;
  if (k === "renovation") TRIO.forEach(t => (isTrio() ? types.delete(t) : types.add(t))); // リノベーション工事: 3つをまとめて入り切り
  else types.has(k) ? types.delete(k) : types.add(k);
  changeTypes();
});
$("#variants").addEventListener("change", e => {
  const t = e.target.dataset.t, v = e.target.dataset.v; if (!t || v == null) return;
  e.target.checked ? variantSel[t].add(+v) : variantSel[t].delete(+v);
  recompute();
  rerender();
});

$("#cats").addEventListener("change", e => {
  const id = +e.target.dataset.id;
  e.target.checked ? selected.add(id) : selected.delete(id);
  custom = true;
  rerender();
});

// 水回り: 設備のチェックで、給排水設備工事・住宅設備工事などの内訳が変わる
$("#fixtures").addEventListener("change", e => {
  const k = e.target.dataset.key;
  e.target.checked ? fixturesOn.add(k) : fixturesOn.delete(k);
  rerender();
});

// ---- イベント: 内訳の編集 ----
const catOf = el => catalog.find(c => c.id === +el.closest("details").dataset.cat);

$("#detailBody").addEventListener("keydown", e => { if (e.key === "Enter" && e.target.classList.contains("fit")) e.preventDefault(); }); // 欄の中で改行しない
$("#detailBody").addEventListener("input", e => {
  const tr = e.target.closest("tr"); if (!tr) return;
  if (e.target.classList.contains("fit")) fit(e.target);
  const it = catOf(e.target).items[+tr.dataset.i], f = e.target.dataset.f;
  if (f === "qty") {
    it.qty = e.target.value === "" ? null : +e.target.value;
    tr.classList.toggle("todo", needsQty(it)); // 入力のたびに表を作り直すとカーソルが外れるので、行の印と件数だけ更新する
    renderSummary(selectedCats());
  } else it[f] = e.target.value;
});

$("#detailBody").addEventListener("toggle", e => {
  const id = +e.target.dataset.cat;
  e.target.open ? openCats.add(id) : openCats.delete(id);
  if (e.target.open) fitAll(e.target);
}, true);

$("#detailBody").addEventListener("click", e => {
  const act = e.target.dataset.act; if (!act) return;
  const items = catOf(e.target).items;
  const i = +(e.target.closest("tr")?.dataset.i ?? -1);
  if (act === "del") items.splice(i, 1);
  if (act === "up") {
    // 画面に出ている1つ上の項目と入れ替える(構造・階数などで隠れている項目は飛ばす)
    let j = i - 1;
    while (j >= 0 && !visible(items[j])) j--;
    if (j >= 0) [items[j], items[i]] = [items[i], items[j]];
  }
  if (act === "down") {
    // 画面に出ている1つ下の項目と入れ替える
    let j = i + 1;
    while (j < items.length && !visible(items[j])) j++;
    if (j < items.length) [items[j], items[i]] = [items[i], items[j]];
  }
  if (act === "add") items.push({ name: "", spec: "", qty: null, unit: "式" });
  if (act === "addg") items.push({ name: "【】", group: true });
  renderDetail();
});

// ---- 左ナビ: 表示中のセクションを強調 ----
const navLinks = [...document.querySelectorAll("#nav a")];
["property", "works", "detail"].forEach(id => {
  new IntersectionObserver(es => es.forEach(en => en.isIntersecting &&
    navLinks.forEach(a => a.classList.toggle("on", a.getAttribute("href") === "#" + id))),
  { rootMargin: "-20% 0px -65% 0px" }).observe(document.getElementById(id));
});

// ---- 出力するデータ(バックエンドの ExportRequest と同じ形) ----
function propertyData() {
  const p = {};
  document.querySelectorAll("[data-k]").forEach(el => (p[el.dataset.k] = el.value));
  p.company_name = COMPANY; // 依頼元(自社名)は画面では入力しない
  p.plumbing = plumbingLabel();
  p.variant = variantLabel(" / ");
  p.title = typeTitle();
  p.format = exportFormat();
  return p;
}

function exportData() {
  return {
    property: propertyData(),
    categories: selectedCats().map(c => ({
      name: c.name,
      no: c.no || "",
      header: c.header !== false,
      items: c.items.filter(i => i.name.trim() && visible(i)).map(i => ({
        name: i.name, spec: i.spec || "", qty: i.group ? null : i.qty, unit: i.unit || "", note: i.note || "", group: !!i.group,
      })),
    })),
  };
}

// ---- Excelを出力・ひな形として保存(サーバー版) ----
$("#export").addEventListener("click", async () => {
  if (!selected.size) return alert("出力する工事を選択してください。");
  const btn = $("#export"); btn.disabled = true; btn.textContent = "作成中…";
  try {
    const res = await fetch(API + "/api/export", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(exportData()) });
    if (!res.ok) throw new Error(res.status === 422 ? "入力が長すぎるか、数値が正しくありません。" : `サーバーエラー(${res.status})`);
    const blob = await res.blob();
    const name = decodeURIComponent((res.headers.get("Content-Disposition") || "").split("''")[1] || "見積依頼書.xlsx");
    const a = Object.assign(document.createElement("a"), { href: URL.createObjectURL(blob), download: name });
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 4000);
  } catch (err) { alert("出力に失敗しました: " + err.message); }
  finally { btn.disabled = false; btn.textContent = "Excelを出力"; }
});

$("#saveCatalog").addEventListener("click", async () => {
  if (!confirm("現在の項目構成をひな形として保存します。よろしいですか？")) return;
  const clean = catalog.map(c => ({ ...c, items: c.items.map(({ manual, ...r }) => r) })); // 画面用の印(manual)は保存しない
  try {
    const res = await fetch(API + "/api/catalog", { method: "PUT", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ categories: clean, presets, plumbing }) });
    alert(res.ok ? "保存しました。" : res.status === 403 ? "このサーバーではひな形の保存が無効になっています。" : "保存に失敗しました。");
  } catch (err) { alert("保存に失敗しました: " + err.message); }
});

// ---- 起動 ----
(async () => {
  let cat;
  try {
    const res = await fetch(API + "/api/catalog");
    if (!res.ok) throw new Error(res.status);
    cat = await res.json();
  } catch (err) {
    $("#detailBody").innerHTML = `<p class="empty">工事項目を読み込めませんでした。サーバーの起動と config.js の API_BASE を確認してください。</p>`;
    return;
  }
  catalog = cat.categories; presets = cat.presets || []; plumbing = cat.plumbing || plumbing;
  // ひな形に残っている別案件の数量は使わない。数量は案件ごとに手で入力する(「式」だけは 1)
  for (const c of catalog) for (const it of c.items) if (!it.group) it.qty = it.unit === "式" ? 1 : null;
  for (const t of TYPE_ORDER) { // 範囲の初期値は、すべて選んだ状態(水回りの設備と同じ)
    const vs = typeVariants(t);
    if (vs.length) variantSel[t] = new Set(vs.map((v, i) => i));
  }
  recompute(); // 初期は「リノベーション工事」(水回り＋内装＋外装)
  plumbing.fixtures.forEach(f => fixturesOn.add(f.key)); // 初期は設備すべて
  rerender();
})();
