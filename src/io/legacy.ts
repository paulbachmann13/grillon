/**
 * Anciens formats et faux classeurs : .xls (Excel 97-2003), .ods (LibreOffice), XML 2003, et les
 * « .xls » qui sont en réalité une page HTML ou un texte CSV (exports de banques, de fournisseurs…).
 * La conversion passe par SheetJS (édition communautaire, Apache-2.0) vers un .xlsx que Grillon
 * ouvre ensuite normalement. Sans DOM ni Univer.
 */

import type { WorkSheet } from 'xlsx';
import { decodeCsvBytes, parseCsvValue } from './csv';

/** Ce que contient vraiment un fichier, quelle que soit son extension. */
export type SpreadsheetKind = 'xlsx' | 'ods' | 'xls' | 'xml2003' | 'html' | 'text' | 'unknown';

const startsWith = (b: Uint8Array, sig: number[]) => sig.every((x, i) => b[i] === x);

/** Début du fichier en texte (sans BOM ni espaces), pour reconnaître HTML et XML. */
function head(bytes: Uint8Array, n = 4096): string {
  let s = new TextDecoder('utf-8', { fatal: false }).decode(bytes.subarray(0, n));
  if (s.charCodeAt(0) === 0xfeff) s = s.slice(1);
  // UTF-16 (certains exports Windows) : décodé comme tel pour lire les balises.
  if (bytes[0] === 0xff && bytes[1] === 0xfe) s = new TextDecoder('utf-16le').decode(bytes.subarray(2, n));
  return s.trimStart();
}

export function sniffSpreadsheet(bytes: Uint8Array): SpreadsheetKind {
  if (bytes.length < 4) return bytes.length ? 'text' : 'unknown';
  if (startsWith(bytes, [0x50, 0x4b, 0x03, 0x04])) {
    // Un .ods commence en principe par l'entrée « mimetype » ; certains logiciels ne la mettent pas en tête :
    // on regarde aussi les noms de parties du répertoire central (fin du fichier).
    const latin = (a: number, b: number) => new TextDecoder('latin1').decode(bytes.subarray(a, b));
    if (latin(0, 120).includes('mimetypeapplication/vnd.oasis.opendocument.spreadsheet')) return 'ods';
    const tail = latin(Math.max(0, bytes.length - 65536), bytes.length);
    return !tail.includes('[Content_Types].xml') && tail.includes('content.xml') && tail.includes('META-INF/manifest.xml') ? 'ods' : 'xlsx';
  }
  // Conteneur OLE2 (BIFF8, .xls d'Excel 97-2003) ; BIFF2 à 5 ont d'autres débuts, gérés par SheetJS.
  if (startsWith(bytes, [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1])) return 'xls';
  if (startsWith(bytes, [0x09, 0x08]) || startsWith(bytes, [0x09, 0x04]) || startsWith(bytes, [0x09, 0x02])) return 'xls';
  const text = head(bytes).toLowerCase();
  if (text.startsWith('<?xml') && text.includes('urn:schemas-microsoft-com:office:spreadsheet')) return 'xml2003';
  if (/^<(?:!doctype html|html|table|meta|head|body)\b/.test(text) || (text.startsWith('<') && text.includes('<table'))) return 'html';
  // Texte lisible (CSV, TSV) : peu de caractères de contrôle.
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return 'text';
  const sample = bytes.subarray(0, 2048);
  let control = 0;
  for (const b of sample) if (b < 9 || (b > 13 && b < 32)) control++;
  return control <= sample.length / 100 ? 'text' : 'unknown';
}

/** Formats convertis par SheetJS (le texte passe par l'import CSV de Grillon, avec son aperçu). */
export const isLegacyKind = (k: SpreadsheetKind): boolean => k === 'xls' || k === 'ods' || k === 'xml2003' || k === 'html';

/** Entités des pages françaises que SheetJS laisse telles quelles. */
const ENTITIES: Record<string, string> = {
  euro: '€', nbsp: '\u00a0', eacute: 'é', egrave: 'è', ecirc: 'ê', agrave: 'à', acirc: 'â', ccedil: 'ç', icirc: 'î', iuml: 'ï',
  ocirc: 'ô', ucirc: 'û', ugrave: 'ù', Eacute: 'É', Egrave: 'È', Agrave: 'À', Ccedil: 'Ç', deg: '°', rsquo: '’', oelig: 'œ', minus: '−',
};

const frenchEntities = (html: string): string => html.replace(/&([A-Za-z]+);/g, (whole, name: string) => ENTITIES[name] ?? whole);

/** Texte d'une page HTML, dans l'encodage qu'elle annonce (les banques écrivent souvent en Windows-1252). */
function decodeHtml(bytes: Uint8Array): string {
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder('utf-16le').decode(bytes.subarray(2));
  const declared = /charset\s*=\s*["']?([\w-]+)/i.exec(new TextDecoder('latin1').decode(bytes.subarray(0, 4096)))?.[1];
  if (declared) {
    try {
      return new TextDecoder(declared).decode(bytes);
    } catch {
      /* nom d'encodage inconnu : détection ci-dessous */
    }
  }
  return decodeCsvBytes(bytes).text;
}

/**
 * Une page HTML ne dit pas le type de ses cellules, et SheetJS les lit à l'américaine (« 45,20 » → 4520).
 * On les garde en texte puis on les lit avec les règles françaises de l'import CSV.
 */
function typeHtmlCells(sheets: WorkSheet[]): void {
  const cells = sheets.flatMap((ws) => Object.entries(ws).filter(([k]) => k[0] !== '!').map(([, c]) => c as { t: string; v?: unknown; z?: string; w?: string }));
  const texts = cells.map((c) => (c.t === 's' ? String(c.v).trim() : ''));
  // Virgule décimale (français) sauf si la page n'écrit que des « 1.5 ».
  const decimal = texts.some((s) => /\d,\d{1,2}(?!\d)/.test(s)) || !texts.some((s) => /^-?\d+\.\d+$/.test(s)) ? ',' : '.';
  cells.forEach((cell, i) => {
    let s = texts[i];
    if (!s || s.startsWith('=')) return; // jamais de formule venue d'une page web
    const euro = /\s*(€|EUR)$/.test(s);
    if (euro) s = s.replace(/\s*(€|EUR)$/, '');
    const parsed = parseCsvValue(s.replace(/\u2212/g, '-'), decimal);
    if (!parsed || parsed.t !== 2 || typeof parsed.v !== 'number') return;
    const pattern = (parsed.s as { n?: { pattern: string } } | undefined)?.n?.pattern;
    cell.t = 'n';
    cell.v = parsed.v;
    delete cell.w;
    if (euro) cell.z = '#,##0.00 €';
    else if (pattern) cell.z = pattern;
  });
}

/** Convertit un ancien classeur en .xlsx (valeurs, formules, formats de nombre, fusions, largeurs). */
export async function legacyToXlsx(bytes: Uint8Array): Promise<Uint8Array> {
  const XLSX = await import('xlsx');
  // dense : moins de mémoire ; cellNF garde les formats de nombre (dates comprises) ; cellDates
  // désactivé : les dates restent des numéros de série, comme dans Excel.
  const html = sniffSpreadsheet(bytes) === 'html';
  const wb = html
    ? XLSX.read(frenchEntities(decodeHtml(bytes)), { type: 'string', raw: true })
    : XLSX.read(bytes, { type: 'array', cellFormula: true, cellNF: true, cellDates: false, dense: true });
  if (!wb.SheetNames.length) throw new Error('empty');
  if (html) typeHtmlCells(wb.SheetNames.map((n) => wb.Sheets[n]));
  const out = XLSX.write(wb, { type: 'array', bookType: 'xlsx', compression: true }) as ArrayBuffer;
  return new Uint8Array(out);
}
