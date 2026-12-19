import type { Category, ExcelFormat, Item, Plumbing, Preset, Structure, Floors } from "./types";

export const API = (process.env.NEXT_PUBLIC_API_BASE ?? "").replace(/\/$/, "");
export const STRUCT: Record<Structure, string> = { wood: "木造", steel: "鉄骨造", rc: "RC造" };
export const FLOOR_LABEL: Record<Floors, string> = { 1: "平屋", 2: "2階建て", 3: "3階建て" };
// 工事の種類(=Excelの形式)。工事名の初期値も種類ごとに持つ
export const FORMATS: Record<ExcelFormat, { name: string; title: string }> = {
  renovation: { name: "リノベーション工事", title: "リノベーション工事" },
  mizumawari: { name: "水回りリフォーム", title: "水回り工事" },
  exterior: { name: "外装工事", title: "外装工事" },
  interior: { name: "内装工事", title: "内装工事" },
  landscape: { name: "外構工事", title: "外構工事" },
};

export type Cond = { structure: Structure; floors: Floors; fixturesOn: Set<string>; scopeOk?: (scopes?: string[]) => boolean; mizuOnly?: boolean };

// 構造・階数・水回りの範囲に合う項目だけを表示・出力する
export const visible = (it: Item, c: Cond) =>
  // 水回りだけを選んだときは、水回りの標準見積書の項目(sets)だけを出す。それ以外のときは、水回り専用の項目(only)は出さない
  (c.mizuOnly ? (it.sets ?? []).includes("mizumawari") : it.only !== "mizumawari") &&
  (!c.scopeOk || c.scopeOk(it.scopes)) &&
  (!it.minFloors || it.minFloors <= c.floors) &&
  (!it.structures || it.structures.includes(c.structure)) &&
  (!it.fixtures || it.fixtures.some(f => c.fixturesOn.has(f)));
export const visibleItems = (cat: Category, c: Cond) => cat.items.filter(i => !i.group && visible(i, c));
export const needsQty = (it: Item) => !it.group && (it.qty == null || (it.qty as unknown) === "");
export const sameSet = (a: Set<unknown>, b: Set<unknown>) => a.size === b.size && [...a].every(x => b.has(x));

export const hasFixtureItems = (cats: Category[], floors: Floors, withMizu: boolean) =>
  withMizu && cats.some(c => c.items.some(i => i.fixtures && (!i.minFloors || i.minFloors <= floors)));
export const plumbingLabel = (cats: Category[], pl: Plumbing, c: Cond, withMizu: boolean) => {
  if (!hasFixtureItems(cats, c.floors, withMizu)) return "";
  const names = pl.fixtures.filter(f => c.fixturesOn.has(f.key)).map(f => f.name);
  return names.length ? names.join("＋") : "なし";
};

// 大項目のアイコン(ICONS の番号)。画面の表示名は、末尾の「工事」と「（工事分類外）」を省く。Excelには正式名で出す
export const ICON_OF: Record<number, number> = { 31: 4, 32: 5, 33: 11, 34: 12, 35: 3, 36: 14, 37: 12, 1: 11, 2: 1, 3: 2, 4: 3, 5: 4, 6: 5, 7: 2, 8: 3, 9: 6, 10: 6, 11: 7, 12: 5, 13: 7, 14: 8, 15: 8, 16: 9, 17: 10, 18: 14, 19: 9, 20: 12, 21: 3, 22: 12, 23: 12, 24: 13, 25: 14, 26: 15, 27: 16, 28: 17 };
export const disp = (name: string) => name.replace(/（工事分類外）$/, "").replace(/木工事$/, "木工").replace(/工事$/, "");
export const ICONS: Record<number, string> = {
  13: "M3 20h18M5 20l4-8 3 4 3-6 4 10",
  14: "M3 6h18v4H3zM3 14h8v4H3zM13 14h8v4h-8z",
  15: "M3 17h18M5 17l2-8h10l2 8M9 13h6",
  16: "M7 20V8h10v12M5 8h14M9 12h6",
  17: "M3 8h18M5 8v12M19 8v12M3 8l3-4h12l3 4",
  1: "M14 4l6 6-3 3-6-6zM12 8L4 16l4 4 8-8",
  2: "M3 8l9-4 9 4-9 4zM3 13l9 4 9-4M3 17l9 4 9-4",
  3: "M4 20V8l8-4 8 4v12M9 20v-6h6v6M4 12h16",
  4: "M2 12l10-8 10 8M5 10v10h14V10",
  5: "M4 4h16v16H4zM4 12h16M12 4v8M8 12v8M16 12v8",
  6: "M5 3h14v18H5zM12 3v18M5 12h14",
  7: "M4 4h12v6H4zM16 7h4v6h-8v3M10 16h4v5h-4z",
  8: "M13 2L5 14h6l-1 8 8-12h-6z",
  9: "M12 3s6 6.5 6 11a6 6 0 0 1-12 0c0-4.5 6-11 6-11z",
  10: "M3 12h18v3a5 5 0 0 1-5 5H8a5 5 0 0 1-5-5zM6 12V6a2 2 0 0 1 4 0M5 20l-1 2M19 20l1 2",
  11: "M5 3v18M19 3v18M5 7h14M5 12h14M5 17h14",
  12: "M6 3h12v18l-3-2-3 2-3-2-3 2zM9 8h6M9 12h6",
};

// ---- 工事の種類(複数選択)。リノベーション工事は建物全体の概念で、水回り・内装・外装がすべて入った状態 ----
export type TypeKey = Exclude<ExcelFormat, "renovation">;
export const TYPE_ORDER: TypeKey[] = ["mizumawari", "interior", "exterior", "landscape"];
export const TYPE_NAME: Record<TypeKey, string> = { mizumawari: "水回り", interior: "内装", exterior: "外装", landscape: "外構" };
export const TRIO: TypeKey[] = ["mizumawari", "interior", "exterior"];
export type Types = Set<TypeKey>;
export type VariantSel = Partial<Record<TypeKey, number[]>>; // 種類ごとに選んだ範囲の番号(水回りの範囲と同じく複数選べる)
export const isTrio = (t: Types) => TRIO.every(k => t.has(k));
export const presetOf = (presets: Preset[], f: ExcelFormat) => presets.find(p => p.format === f);
// その種類だけを選んだときは、solo_variants(標準見積書に合わせた範囲)があればそれを使う
export const variantsOf = (presets: Preset[], t: ExcelFormat, types: Types) => {
  const p = presetOf(presets, t);
  return types.size === 1 && p?.solo_variants ? p.solo_variants : p?.variants ?? [];
};

// 選んだ種類・区分から、選択する大項目の id を決める(リノベーション工事は、基礎・鋼製建具なども含めた全体)
export const computeSelected = (presets: Preset[], types: Types, vsel: VariantSel): Set<number> => {
  const ids = new Set<number>();
  for (const t of TYPE_ORDER) if (types.has(t)) {
    const p = presetOf(presets, t), vs = variantsOf(presets, t, types);
    if (vs.length) vs.forEach((v, i) => vsel[t]?.includes(i) && v.ids.forEach(id => ids.add(id)));
    else (types.size === 1 && p?.solo_ids ? p.solo_ids : p?.ids ?? []).forEach(id => ids.add(id)); // その種類だけのときは、標準見積書の大項目
  }
  if (isTrio(types)) { // 3つの種類に入らない大項目(基礎・鋼製建具など)は、リノベーション工事のときに足す
    const covered = new Set(TRIO.flatMap(t => presetOf(presets, t)?.ids ?? []));
    presetOf(presets, "renovation")?.ids.filter(id => !covered.has(id)).forEach(id => ids.add(id));
  }
  return ids;
};
// 範囲の初期値は、すべて選んだ状態(水回りの設備と同じ)
export const defaultVariants = (presets: Preset[]): VariantSel => {
  const r: VariantSel = {};
  for (const t of TYPE_ORDER) {
    const vs = presetOf(presets, t)?.variants ?? [];
    if (vs.length) r[t] = vs.map((_, i) => i);
  }
  return r;
};
// 項目の scopes(例: "exterior:roof")は、その種類を選んでいて、その範囲にチェックがあるときだけ出す。
// 水回りには内装の項目も入るので、水回りを選んでいるときは、内装の項目はすべて出す
export const makeScopeOk = (presets: Preset[], types: Types, vsel: VariantSel) => (scopes?: string[]) =>
  !scopes || scopes.some(tag => {
    const [t, key] = tag.split(":") as [TypeKey, string];
    const i = variantsOf(presets, t, types).findIndex(v => v.key === key);
    if (i < 0 || (t === "interior" && types.has("mizumawari"))) return true;
    return types.has(t) && (vsel[t]?.includes(i) ?? false);
  });
// 書き出す形: 水回りだけなら「表紙＋内訳」、それ以外は1枚の見積書
export const exportFormat = (t: Types): ExcelFormat => (t.size === 1 && !t.has("mizumawari") ? [...t][0] : "renovation"); // 水回りだけも、標準見積書(8列)
export const typeLabel = (t: Types) => {
  if (!t.size) return "未選択";
  if (t.size === 1) return FORMATS[[...t][0]].name;
  if (isTrio(t)) return "リノベーション工事" + (t.has("landscape") ? "＋外構" : "");
  return TYPE_ORDER.filter(k => t.has(k)).map(k => TYPE_NAME[k]).join("＋");
};
export const typeTitle = (t: Types) => {
  if (!t.size) return "";
  if (t.size === 1) return FORMATS[[...t][0]].title;
  if (isTrio(t)) return t.has("landscape") ? "リノベーション・外構工事" : "リノベーション工事";
  return TYPE_ORDER.filter(k => t.has(k)).map(k => TYPE_NAME[k]).join("・") + "工事";
};
export const variantLabel = (presets: Preset[], t: Types, vsel: VariantSel, sep = " / ") =>
  TYPE_ORDER.filter(k => t.has(k) && variantsOf(presets, k, t).length)
    .map(k => `${TYPE_NAME[k]}: ${variantsOf(presets, k, t).filter((_, i) => vsel[k]?.includes(i)).map(v => v.name).join("＋") || "なし"}`).join(sep);
