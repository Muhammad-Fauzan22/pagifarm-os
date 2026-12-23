import { z } from 'zod';
import type { InvoiceDocument, InvoiceDocumentKind } from '@/domain/invoiceDocument';
import { formatCurrency } from '@/utils/format';

/**
 * Invoice Builder: tata letak tersimpan terpisah dari nilai transaksi.
 * Angka, nomor, total, dan pembayaran selalu dibaca dari InvoiceDocument (data resmi);
 * tata letak hanya mengatur kolom, baris keterangan, fasilitas, dan catatan tambahan.
 */
export const COLUMN_KEYS = ['no', 'item', 'unit', 'quantity', 'unitPrice', 'subtotal'] as const;
export type ColumnKey = typeof COLUMN_KEYS[number];
/** Kolom wajib: nama item dan subtotal resmi tidak boleh disembunyikan. */
export const REQUIRED_COLUMNS: ColumnKey[] = ['item', 'subtotal'];
export const KIND_LABELS: Record<InvoiceDocumentKind, string> = { PENJUALAN: 'Penjualan', GABUNGAN: 'Gabungan', PEMESANAN: 'Pemesanan', DP: 'Uang muka (DP)', PELUNASAN: 'Pelunasan' };

const text = (max: number) => z.string().max(max);
export const layoutColumnSchema = z.strictObject({
  key: z.enum(COLUMN_KEYS),
  label: z.string().trim().min(1, 'Judul kolom tidak boleh kosong.').max(30),
  visible: z.boolean(),
  /** Lebar dalam milimeter pada A4 (lebar isi 180 mm). Kolom item mengisi sisa. */
  width: z.number().min(8).max(120),
});
export const extraCellSchema = z.strictObject({ text: text(300), span: z.number().int().min(1).max(6) });
export const extraRowSchema = z.strictObject({
  id: z.string().min(1).max(40),
  cells: z.array(extraCellSchema).min(1).max(6),
  /** band = baris judul berwarna, normal = baris keterangan biasa. */
  style: z.enum(['normal', 'band']),
});
export const invoiceLayoutSchema = z.strictObject({
  columns: z.array(layoutColumnSchema).length(COLUMN_KEYS.length),
  extraRows: z.array(extraRowSchema).max(40),
  /** null = ikuti fasilitas dari pemesanan. */
  benefits: z.array(text(160)).max(30).nullable(),
  showBenefits: z.boolean(),
  extraNotes: z.array(text(400)).max(10),
  showSignature: z.boolean(),
}).superRefine((layout, ctx) => {
  const keys = layout.columns.map(c => c.key);
  if (new Set(keys).size !== keys.length) ctx.addIssue({ code: 'custom', message: 'Kolom ganda.' });
  for (const key of REQUIRED_COLUMNS) if (!layout.columns.find(c => c.key === key)?.visible) ctx.addIssue({ code: 'custom', message: 'Kolom item dan subtotal wajib tampil.' });
});
export type LayoutColumn = z.infer<typeof layoutColumnSchema>;
export type ExtraCell = z.infer<typeof extraCellSchema>;
export type ExtraRow = z.infer<typeof extraRowSchema>;
export type InvoiceLayout = z.infer<typeof invoiceLayoutSchema>;

export const invoiceTemplateSchema = z.strictObject({
  id: z.string().min(1).max(60),
  name: z.string().trim().min(2, 'Isi nama template.').max(60),
  version: z.number().int().min(1),
  /** Jenis invoice yang memakai template ini secara bawaan; kosong = tidak menjadi bawaan. */
  defaultFor: z.array(z.enum(['PENJUALAN', 'GABUNGAN', 'PEMESANAN', 'DP', 'PELUNASAN'])).max(5),
  layout: invoiceLayoutSchema,
  updatedAt: z.string().max(40),
  updatedBy: z.string().max(80),
});
export type InvoiceTemplate = z.infer<typeof invoiceTemplateSchema>;
export const invoiceLayoutDraftSchema = z.strictObject({
  layout: invoiceLayoutSchema,
  templateId: z.string().max(60).optional(),
  templateVersion: z.number().int().min(1).optional(),
  updatedAt: z.string().max(40),
  updatedBy: z.string().max(80),
});
export type InvoiceLayoutDraft = z.infer<typeof invoiceLayoutDraftSchema>;
export const MAX_TEMPLATES = 20, MAX_DRAFTS = 300;

export const DEFAULT_COLUMNS: LayoutColumn[] = [
  { key: 'no', label: 'No', visible: true, width: 11 },
  { key: 'item', label: 'Item', visible: true, width: 64 },
  { key: 'unit', label: 'Satuan', visible: true, width: 25 },
  { key: 'quantity', label: 'Qty', visible: true, width: 19 },
  { key: 'unitPrice', label: 'Harga', visible: true, width: 29 },
  { key: 'subtotal', label: 'Subtotal', visible: true, width: 32 },
];
export function defaultLayout(): InvoiceLayout {
  return { columns: DEFAULT_COLUMNS.map(c => ({ ...c })), extraRows: [], benefits: null, showBenefits: true, extraNotes: [], showSignature: true };
}

export const visibleColumns = (layout: InvoiceLayout) => layout.columns.filter(c => c.visible);
const NUMERIC: ColumnKey[] = ['quantity', 'unitPrice', 'subtotal'];
export const columnAlign = (key: ColumnKey): 'left' | 'center' | 'right' => key === 'no' ? 'center' : NUMERIC.includes(key) ? 'right' : 'left';

/** Rentang sel tetap sama dengan jumlah kolom yang tampil, setelah kolom disembunyikan atau ditampilkan. */
export function fitCells(cells: ExtraCell[], count: number): ExtraCell[] {
  const out: ExtraCell[] = [];
  let used = 0;
  for (const cell of cells) {
    if (used >= count) { if (cell.text.trim() && out.length) out[out.length - 1] = { ...out[out.length - 1], text: [out[out.length - 1].text, cell.text].filter(Boolean).join(' ') }; continue; }
    const span = Math.min(cell.span, count - used);
    out.push({ text: cell.text, span }); used += span;
  }
  while (used < count) { out.push({ text: '', span: 1 }); used++; }
  return out;
}

export interface TableCell { text: string; span: number; align: 'left' | 'center' | 'right'; bold?: boolean }
export interface TableRow { kind: 'item' | 'band' | 'extra' | 'empty'; cells: TableCell[] }
export interface InvoiceTable { head: { key: ColumnKey; label: string; width: number; align: 'left' | 'center' | 'right' }[]; body: TableRow[] }

/** Satu tabel untuk pratinjau, PDF, dan Word, supaya isi ketiganya selalu sama. */
export function buildInvoiceTable(doc: InvoiceDocument, layout: InvoiceLayout, contentWidth = 180): InvoiceTable {
  const cols = visibleColumns(layout);
  const fixed = cols.filter(c => c.key !== 'item').reduce((n, c) => n + c.width, 0);
  const head = cols.map(c => ({ key: c.key, label: c.label, align: columnAlign(c.key), width: c.key === 'item' ? Math.max(30, contentWidth - fixed) : c.width }));
  const n = cols.length, body: TableRow[] = [];
  const full = (textValue: string, align: TableCell['align'], kind: TableRow['kind'], bold = true): TableRow => ({ kind, cells: [{ text: textValue, span: n, align, bold }] });
  let no = 0;
  for (const section of doc.sections) {
    if (section.heading) body.push(full(section.heading, 'left', 'band'));
    for (const row of section.rows) {
      no++;
      const values: Record<ColumnKey, string> = { no: String(no), item: row.detail ? row.name + '\n' + row.detail : row.name, unit: row.unit, quantity: row.quantity, unitPrice: row.unitPrice, subtotal: row.subtotal };
      body.push({ kind: 'item', cells: cols.map(c => ({ text: values[c.key], span: 1, align: columnAlign(c.key) })) });
    }
    if (section.subtotalIdr !== undefined) body.push(full('Total pesanan ' + formatCurrency(section.subtotalIdr), 'right', 'band'));
  }
  if (!no) body.push(full('Rincian item tidak tersedia untuk faktur ini.', 'center', 'empty', false));
  for (const row of layout.extraRows) {
    const cells = fitCells(row.cells, n);
    let at = 0;
    body.push({ kind: row.style === 'band' ? 'band' : 'extra', cells: cells.map(cell => { const align = cell.span === 1 ? columnAlign(cols[at].key) : 'left'; at += cell.span; return { text: cell.text, span: cell.span, align, bold: row.style === 'band' }; }) });
  }
  return { head, body };
}

/** Fasilitas dan catatan yang dicetak, setelah tata letak diterapkan. */
export function layoutBenefits(doc: InvoiceDocument, layout: InvoiceLayout): string[] {
  if (!layout.showBenefits) return [];
  return (layout.benefits ?? doc.benefits).map(b => b.trim()).filter(Boolean);
}
export function layoutNotes(doc: InvoiceDocument, layout: InvoiceLayout): string[] {
  return [...doc.notes, ...layout.extraNotes.map(n => n.trim()).filter(Boolean)];
}

// Perubahan baris dan sel. Semua fungsi murni sehingga mudah diurungkan.
let counter = 0;
export const newRowId = () => 'r' + Date.now().toString(36) + (counter++).toString(36);
export function addExtraRow(layout: InvoiceLayout, style: ExtraRow['style'] = 'normal', at = layout.extraRows.length): InvoiceLayout {
  const n = visibleColumns(layout).length;
  const cells = style === 'band' ? [{ text: '', span: n }] : Array.from({ length: n }, () => ({ text: '', span: 1 }));
  const rows = [...layout.extraRows]; rows.splice(at, 0, { id: newRowId(), cells, style });
  return { ...layout, extraRows: rows };
}
export function duplicateRow(layout: InvoiceLayout, index: number): InvoiceLayout {
  const row = layout.extraRows[index]; if (!row) return layout;
  const rows = [...layout.extraRows]; rows.splice(index + 1, 0, { ...row, id: newRowId(), cells: row.cells.map(c => ({ ...c })) });
  return { ...layout, extraRows: rows };
}
export function removeRow(layout: InvoiceLayout, index: number): InvoiceLayout {
  return { ...layout, extraRows: layout.extraRows.filter((_, i) => i !== index) };
}
export function moveRow(layout: InvoiceLayout, index: number, delta: -1 | 1): InvoiceLayout {
  const to = index + delta; if (to < 0 || to >= layout.extraRows.length) return layout;
  const rows = [...layout.extraRows]; [rows[index], rows[to]] = [rows[to], rows[index]];
  return { ...layout, extraRows: rows };
}
const withRow = (layout: InvoiceLayout, index: number, change: (row: ExtraRow, n: number) => ExtraRow): InvoiceLayout => {
  const n = visibleColumns(layout).length;
  return { ...layout, extraRows: layout.extraRows.map((row, i) => i === index ? change({ ...row, cells: fitCells(row.cells, n) }, n) : row) };
};
export function setCellText(layout: InvoiceLayout, rowIndex: number, cellIndex: number, value: string): InvoiceLayout {
  return withRow(layout, rowIndex, row => ({ ...row, cells: row.cells.map((c, i) => i === cellIndex ? { ...c, text: value } : c) }));
}
/** Gabungkan sel dengan sel di kanannya. Teks keduanya dipertahankan. */
export function mergeRight(layout: InvoiceLayout, rowIndex: number, cellIndex: number): InvoiceLayout {
  return withRow(layout, rowIndex, row => {
    const a = row.cells[cellIndex], b = row.cells[cellIndex + 1];
    if (!a || !b) return row;
    const cells = [...row.cells]; cells.splice(cellIndex, 2, { text: [a.text, b.text].filter(t => t.trim()).join(' '), span: a.span + b.span });
    return { ...row, cells };
  });
}
/** Pisahkan sel gabungan menjadi sel-sel tunggal; teks tetap di sel pertama. */
export function splitCell(layout: InvoiceLayout, rowIndex: number, cellIndex: number): InvoiceLayout {
  return withRow(layout, rowIndex, row => {
    const a = row.cells[cellIndex];
    if (!a || a.span < 2) return row;
    const cells = [...row.cells]; cells.splice(cellIndex, 1, { text: a.text, span: 1 }, ...Array.from({ length: a.span - 1 }, () => ({ text: '', span: 1 })));
    return { ...row, cells };
  });
}
export function setColumn(layout: InvoiceLayout, key: ColumnKey, patch: Partial<Omit<LayoutColumn, 'key'>>): InvoiceLayout {
  if (patch.visible === false && REQUIRED_COLUMNS.includes(key)) return layout;
  const next = { ...layout, columns: layout.columns.map(c => c.key === key ? { ...c, ...patch } : c) };
  const n = visibleColumns(next).length;
  return { ...next, extraRows: next.extraRows.map(row => ({ ...row, cells: fitCells(row.cells, n) })) };
}
export function moveColumn(layout: InvoiceLayout, key: ColumnKey, delta: -1 | 1): InvoiceLayout {
  const i = layout.columns.findIndex(c => c.key === key), to = i + delta;
  if (i < 0 || to < 0 || to >= layout.columns.length) return layout;
  const columns = [...layout.columns]; [columns[i], columns[to]] = [columns[to], columns[i]];
  return { ...layout, columns };
}

/** Tata letak yang dipakai saat unduh cepat: draf invoice, lalu template bawaan jenisnya, lalu bawaan aplikasi. */
export function resolveLayout(kind: InvoiceDocumentKind, invoiceId: string, templates: InvoiceTemplate[] = [], drafts: Record<string, InvoiceLayoutDraft> = {}): { layout: InvoiceLayout; source: string } {
  const draft = drafts[invoiceId];
  if (draft && invoiceLayoutSchema.safeParse(draft.layout).success) return { layout: draft.layout, source: 'Draf invoice ini' };
  const template = templates.find(t => t.defaultFor.includes(kind));
  if (template) return { layout: template.layout, source: `Template ${template.name} v${template.version}` };
  return { layout: defaultLayout(), source: 'Tata letak bawaan' };
}

/** Riwayat sederhana untuk tombol Urungkan. */
export interface LayoutHistory { past: InvoiceLayout[]; present: InvoiceLayout }
export const historyOf = (present: InvoiceLayout): LayoutHistory => ({ past: [], present });
export function pushHistory(h: LayoutHistory, next: InvoiceLayout): LayoutHistory {
  if (JSON.stringify(next) === JSON.stringify(h.present)) return h;
  return { past: [...h.past.slice(-49), h.present], present: next };
}
export function undoHistory(h: LayoutHistory): LayoutHistory {
  if (!h.past.length) return h;
  return { past: h.past.slice(0, -1), present: h.past[h.past.length - 1] };
}
