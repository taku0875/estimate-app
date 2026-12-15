export type Item = {
  name: string; spec?: string; qty?: number | null; unit?: string; note?: string;
  group?: boolean; minFloors?: number; structures?: string[]; fixtures?: string[]; scopes?: string[]; sets?: string[]; only?: string;
};
export type Category = { id: number; name: string; no?: string; header?: boolean; items: Item[] };
export type ExcelFormat = "renovation" | "mizumawari" | "exterior" | "interior" | "landscape";
export type Variant = { key?: string; name: string; ids: number[] };
export type Preset = { name: string; ids: number[]; format?: ExcelFormat; variants?: Variant[]; solo_variants?: Variant[]; solo_ids?: number[] };
export type Fixture = { key: string; name: string };
export type Pattern = { name: string; fixtures: string[] };
export type Plumbing = { fixtures: Fixture[]; patterns?: Pattern[] };
export type CatalogData = { categories: Category[]; presets?: Preset[]; plumbing?: Plumbing };
export type Structure = "wood" | "steel" | "rc";
export type Floors = 1 | 2 | 3;
export type Prop = {
  customer_company: string; customer_name: string; address: string; start_date: string; end_date: string;
  work_period: string; due_date: string; remarks: string;
};
