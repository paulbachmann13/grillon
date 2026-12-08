/**
 * Tableau croisé dynamique (version simple) : champs en lignes, en colonnes, valeurs
 * (somme, moyenne, nombre, min, max) et filtres ; totaux et total général.
 * Le résultat est une grille de cellules écrite dans une feuille (disposition tabulaire).
 */
import { CellValueType, type ICellData } from '../model/univer-types';
import { cellText, cellValue, compareKey, type Grid } from './cells';

export type PivotFunction = 'sum' | 'average' | 'count' | 'min' | 'max';

export type PivotShowAs = 'normal' | 'percentOfTotal' | 'percentOfRow' | 'percentOfCol';

export type PivotDateUnit = 'years' | 'quarters' | 'months' | 'days';

export interface PivotDateGroup {
  col: number;
  /** Unités dans l'ordre years, quarters, months, days (au moins une). */
  units: PivotDateUnit[];
}

export interface PivotValueField {
  col: number;
  fn: PivotFunction;
  show?: PivotShowAs;
}

export interface PivotFilter {
  col: number;
  /** Valeurs (texte affiché) retenues. */
  include: string[];
}

export interface PivotConfig {
  rows: number[];
  columns: number[];
  values: PivotValueField[];
  filters: PivotFilter[];
  dateGroups?: PivotDateGroup[];
}

/** Tableau croisé enregistré dans une feuille (métadonnées custom.grillon.pivot). */
export interface PivotDefinition {
  sourceSheet: string;
  sourceRange: string;
  config: PivotConfig;
  /** Taille de la dernière sortie (pour l'effacer avant d'actualiser). */
  outRows: number;
  outCols: number;
  /** Coin haut gauche de la sortie (par défaut A3, la ligne 1 décrivant la source). */
  outRow?: number;
  outCol?: number;
  /** Nom du tableau croisé (dans le .xlsx). */
  name?: string;
  /** Colonnes source dont le filtre est posé par un segment ou une chronologie. */
  slicerCols?: number[];
}

export interface PivotLabels {
  rowLabels: string;
  grandTotal: string;
  total: (label: string) => string;
  empty: string;
  fn: Record<PivotFunction, string>;
}

export const FR_PIVOT_LABELS: PivotLabels = {
  rowLabels: 'Étiquettes de lignes',
  grandTotal: 'Total général',
  total: (l) => `Total ${l}`,
  empty: '(vide)',
  fn: { sum: 'Somme de', average: 'Moyenne de', count: 'Nombre de', min: 'Min de', max: 'Max de' },
};

interface Acc {
  sum: number;
  count: number;
  numbers: number;
  min: number;
  max: number;
}

const newAcc = (): Acc => ({ sum: 0, count: 0, numbers: 0, min: Infinity, max: -Infinity });

function add(acc: Acc, v: ReturnType<typeof cellValue>): void {
  if (v === null) return;
  acc.count++;
  const n = typeof v === 'number' ? v : typeof v === 'boolean' ? null : Number.isFinite(Number(String(v).replace(',', '.'))) && String(v).trim() !== '' ? Number(String(v).replace(',', '.')) : null;
  if (n === null) return;
  acc.numbers++;
  acc.sum += n;
  acc.min = Math.min(acc.min, n);
  acc.max = Math.max(acc.max, n);
}

function result(acc: Acc | undefined, fn: PivotFunction): number | null {
  if (!acc) return null;
  switch (fn) {
    case 'count':
      return acc.count || null;
    case 'sum':
      return acc.numbers ? acc.sum : acc.count ? 0 : null;
    case 'average':
      return acc.numbers ? acc.sum / acc.numbers : null;
    case 'min':
      return acc.numbers ? acc.min : null;
    case 'max':
      return acc.numbers ? acc.max : null;
  }
}

export interface ExcelDateParts {
  year: number;
  month: number;
  day: number;
}

const MONTHS_FR = ['janv', 'févr', 'mars', 'avr', 'mai', 'juin', 'juil', 'août', 'sept', 'oct', 'nov', 'déc'];
const DATE_UNIT_LABELS: Record<PivotDateUnit, string> = {
  years: 'Années',
  quarters: 'Trimestres',
  months: 'Mois',
  days: 'Jours',
};

/** Convertit un numéro de série Excel (système 1900, avec le faux 29/02/1900) en { year, month, day }. */
export function excelSerialToDate(serial: number): ExcelDateParts {
  const s = Math.floor(serial);
  if (s === 60) return { year: 1900, month: 2, day: 29 };
  const adj = s < 60 ? s + 1 : s;
  const d = new Date(Date.UTC(1899, 11, 30) + adj * 86_400_000);
  return { year: d.getUTCFullYear(), month: d.getUTCMonth() + 1, day: d.getUTCDate() };
}

type FieldPart = { key: string; label: string; sort: string | number };

/** Libellé et clé de tri d'une date Excel regroupée selon une unité. */
function datePartOf(cell: ICellData | null | undefined, unit: PivotDateUnit, labels: PivotLabels): FieldPart {
  const v = cellValue(cell);
  if (typeof v !== 'number' || !Number.isFinite(v) || v < 1) return keyOf(cell, labels);
  const { year, month, day } = excelSerialToDate(v);
  switch (unit) {
    case 'years':
      return { key: `y:${year}`, label: String(year), sort: year };
    case 'quarters': {
      const q = Math.ceil(month / 3);
      return { key: `q:${q}`, label: `Trim${q}`, sort: q };
    }
    case 'months':
      return { key: `m:${month}`, label: MONTHS_FR[month - 1]!, sort: month };
    case 'days':
      return { key: `d:${month}-${day}`, label: `${String(day).padStart(2, '0')}-${MONTHS_FR[month - 1]!}`, sort: month * 100 + day };
  }
}

/** Libellé et clé de tri d'une valeur de champ. */
function keyOf(cell: ICellData | null | undefined, labels: PivotLabels): { key: string; label: string; sort: string | number } {
  const v = cellValue(cell);
  if (v === null) return { key: '∅', label: labels.empty, sort: '￿' };
  return { key: compareKey(cell), label: cellText(cell), sort: typeof v === 'number' ? v : String(v).toLocaleLowerCase('fr') };
}

function compareSort(a: string | number, b: string | number): number {
  if (typeof a === 'number' && typeof b === 'number') return a - b;
  if (typeof a === 'number') return -1;
  if (typeof b === 'number') return 1;
  return a.localeCompare(b, 'fr');
}

const num = (v: number | null, bold = false, percent = false): ICellData | null => {
  if (v === null) return null;
  const s = percent ? (bold ? { bl: 1, n: { pattern: '0.00%' } } : { n: { pattern: '0.00%' } }) : bold ? { bl: 1 } : undefined;
  return s ? { v, t: CellValueType.NUMBER, s } : { v, t: CellValueType.NUMBER };
};
const txt = (v: string, bold = false): ICellData => ({ v, t: CellValueType.STRING, ...(bold ? { s: { bl: 1 } } : {}) });

/** Valeurs distinctes d'une colonne (pour la liste des filtres). */
export function distinctValues(grid: Grid, col: number, labels: PivotLabels = FR_PIVOT_LABELS): string[] {
  const seen = new Map<string, { label: string; sort: string | number }>();
  for (const row of grid.slice(1)) {
    const k = keyOf(row[col], labels);
    if (!seen.has(k.key)) seen.set(k.key, k);
  }
  return [...seen.values()].sort((a, b) => compareSort(a.sort, b.sort)).map((k) => k.label);
}

export function computePivot(grid: Grid, config: PivotConfig, labels: PivotLabels = FR_PIVOT_LABELS): Grid {
  const [header = [], ...data] = grid;
  const name = (c: number) => cellText(header[c]) || `Colonne ${c + 1}`;
  const values = config.values.length ? config.values : [];
  // Filtres (toujours sur la valeur brute).
  const rows = data.filter((row) => config.filters.every((f) => f.include.includes(keyOf(row[f.col], labels).label)));

  // Niveaux effectifs (déploiement des champs de dates groupés).
  interface Level {
    col: number;
    unit?: PivotDateUnit;
    header: string;
  }
  const dateGroupMap = new Map((config.dateGroups ?? []).map((g) => [g.col, g.units]));
  const expand = (cols: number[]): Level[] =>
    cols.flatMap((col) => {
      const units = dateGroupMap.get(col);
      if (!units?.length) return [{ col, header: name(col) }];
      return units.map((unit, i) => ({ col, unit, header: i === units.length - 1 ? name(col) : DATE_UNIT_LABELS[unit] }));
    });
  const rowLevels = expand(config.rows);
  const colLevels = expand(config.columns);
  const partOf = (row: (ICellData | null | undefined)[], lvl: Level) => (lvl.unit ? datePartOf(row[lvl.col], lvl.unit, labels) : keyOf(row[lvl.col], labels));

  // Clés de lignes et de colonnes (combinaisons des niveaux), triées.
  type Key = { id: string; parts: { label: string; sort: string | number }[] };
  const collect = (levels: Level[]) => {
    const map = new Map<string, Key>();
    for (const row of rows) {
      const parts = levels.map((lvl) => partOf(row, lvl));
      const id = parts.map((p) => p.key).join('\u0001');
      if (!map.has(id)) map.set(id, { id, parts });
    }
    return [...map.values()].sort((a, b) => {
      for (let i = 0; i < a.parts.length; i++) {
        const d = compareSort(a.parts[i].sort, b.parts[i].sort);
        if (d) return d;
      }
      return 0;
    });
  };
  const rowKeys = rowLevels.length ? collect(rowLevels) : [{ id: '', parts: [] }];
  const colKeys = colLevels.length ? collect(colLevels) : [{ id: '', parts: [] }];

  // Agrégats : cellule (ligne, colonne), totaux de ligne, totaux de colonne, total général.
  const cells = new Map<string, Acc[]>();
  const get = (k: string) => {
    let a = cells.get(k);
    if (!a) cells.set(k, (a = values.map(newAcc)));
    return a;
  };
  for (const row of rows) {
    const rk = rowLevels.map((lvl) => partOf(row, lvl).key).join('\u0001');
    const ck = colLevels.map((lvl) => partOf(row, lvl).key).join('\u0001');
    for (const k of [`${rk}|${ck}`, `${rk}|*`, `*|${ck}`, '*|*']) {
      const accs = get(k);
      values.forEach((v, i) => add(accs[i], cellValue(row[v.col])));
    }
  }

  const out: Grid = [];
  const multiValue = values.length > 1;
  const valueName = (v: PivotValueField) => `${labels.fn[v.fn]} ${name(v.col)}`;
  const nRowFields = Math.max(1, rowLevels.length);
  // En-têtes : ligne des champs de colonnes (si présents), puis ligne des libellés.
  if (colLevels.length) {
    const h1: (ICellData | null)[] = [txt(multiValue ? '' : valueName(values[0] ?? { col: 0, fn: 'count' }), true)];
    for (let i = 1; i < nRowFields; i++) h1.push(null);
    for (const ck of colKeys) for (let v = 0; v < Math.max(1, values.length); v++) h1.push(v === 0 ? txt(ck.parts.map((p) => p.label).join(' - '), true) : null);
    out.push(h1);
  }
  const h2: (ICellData | null)[] = [];
  if (rowLevels.length) rowLevels.forEach((lvl, i) => h2.push(txt(i === 0 && rowLevels.length === 1 ? labels.rowLabels : lvl.header, true)));
  else h2.push(txt('', true));
  for (let k = 0; k < colKeys.length; k++) {
    for (const v of values) h2.push(txt(colLevels.length ? (multiValue ? valueName(v) : '') : valueName(v), true));
  }
  if (colLevels.length) for (const v of values) h2.push(txt(multiValue ? `${labels.grandTotal} - ${valueName(v)}` : labels.grandTotal, true));
  out.push(h2);

  const cellValueFor = (rk: string, ck: string, v: PivotValueField, i: number, bold: boolean): ICellData | null => {
    const raw = result(cells.get(`${rk}|${ck}`)?.[i], v.fn);
    const show = v.show ?? 'normal';
    if (show === 'normal') return num(raw, bold, false);
    if (raw === null) return null;
    const denomKey = show === 'percentOfTotal' ? '*|*' : show === 'percentOfRow' ? `${rk}|*` : `*|${ck}`;
    const denom = result(cells.get(denomKey)?.[i], v.fn);
    if (denom === null || denom === 0) return null;
    return num(raw / denom, bold, true);
  };

  const line = (rk: string, label: (ICellData | null)[], bold = false) => {
    const r: (ICellData | null)[] = [...label];
    for (const ck of colKeys) {
      const ckKey = colLevels.length ? ck.id : '*';
      values.forEach((v, i) => r.push(cellValueFor(rk, ckKey, v, i, bold)));
    }
    if (colLevels.length) {
      values.forEach((v, i) => r.push(cellValueFor(rk, '*', v, i, true)));
    }
    out.push(r);
  };

  if (rowLevels.length) {
    for (const rk of rowKeys) line(rk.id, rk.parts.map((p) => txt(p.label)));
  }
  const totalLabel: (ICellData | null)[] = [txt(labels.grandTotal, true)];
  for (let i = 1; i < nRowFields; i++) totalLabel.push(null);
  line('*', totalLabel, true);
  return out;
}
