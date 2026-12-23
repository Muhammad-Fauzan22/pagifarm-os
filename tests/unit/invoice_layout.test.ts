import 'fake-indexeddb/auto';
import { beforeEach, describe, expect, it } from 'vitest';
import { unzipSync, strFromU8 } from 'fflate';
import { INVOICE_PAYMENT, invoicePaymentLines } from '@/domain/invoicePayment';
import { buildInvoiceDocument } from '@/domain/invoiceDocument';
import {
  addExtraRow, buildInvoiceTable, defaultLayout, duplicateRow, historyOf, invoiceLayoutSchema, layoutBenefits, mergeRight, moveRow, pushHistory,
  removeRow, resolveLayout, setCellText, setColumn, splitCell, undoHistory, type InvoiceTemplate,
} from '@/domain/invoiceLayout';
import { renderInvoiceDocx } from '@/services/reporting/invoiceDocx';
import { renderInvoicePdf } from '@/services/reporting/invoicePdf';
import { saveInvoiceLayoutTx } from '@/repositories/local/commercialWorkflowEngine';
import { db } from '@/repositories/local/db';
import { formatCurrency } from '@/utils/format';
import type { AppSettings, StaffProfile } from '@/types/entities';
import { grouped, invoice, manyItems, sale, training } from '../fixtures/invoices';

const withNotes = (layout = defaultLayout()) => {
  let l = addExtraRow(layout, 'normal');
  l = setCellText(l, 0, 1, 'Pengiriman pagi');
  l = mergeRight(l, 0, 1);
  return l;
};

describe('Invoice Builder: tata letak', () => {
  it('tata letak bawaan sama dengan tabel sebelumnya dan memakai angka resmi', () => {
    const model = buildInvoiceDocument(sale());
    const table = buildInvoiceTable(model, defaultLayout());
    expect(table.head.map(h => h.label)).toEqual(['No', 'Item', 'Satuan', 'Qty', 'Harga', 'Subtotal']);
    expect(table.head.reduce((n, h) => n + h.width, 0)).toBe(180);
    const row = table.body.find(r => r.kind === 'item')!;
    expect(row.cells.map(c => c.text)).toEqual(['1', 'Bayam Hijau\nBerat total 20,75 kg', 'pack 250 g', '83', formatCurrency(4500), formatCurrency(373500)]);
    expect(model.totals.find(t => t.label === 'Sisa tagihan')?.amountIdr).toBe(73500);
  });

  it('menggabungkan, memisahkan, menduplikat, memindah, dan menghapus baris keterangan', () => {
    let l = withNotes();
    expect(l.extraRows[0].cells.map(c => c.span)).toEqual([1, 2, 1, 1, 1]);
    expect(l.extraRows[0].cells[1].text).toBe('Pengiriman pagi');
    l = splitCell(l, 0, 1);
    expect(l.extraRows[0].cells.map(c => c.span)).toEqual([1, 1, 1, 1, 1, 1]);
    expect(l.extraRows[0].cells[1].text).toBe('Pengiriman pagi');
    l = duplicateRow(l, 0); l = setCellText(l, 1, 0, 'B');
    expect(l.extraRows).toHaveLength(2); expect(l.extraRows[0].id).not.toBe(l.extraRows[1].id);
    l = moveRow(l, 1, -1); expect(l.extraRows[0].cells[0].text).toBe('B');
    l = removeRow(l, 0); expect(l.extraRows).toHaveLength(1);
    expect(invoiceLayoutSchema.safeParse(l).success).toBe(true);
  });

  it('menyesuaikan sel gabungan saat kolom disembunyikan, dan kolom wajib tidak bisa disembunyikan', () => {
    let l = withNotes();
    l = setColumn(l, 'unit', { visible: false }); l = setColumn(l, 'no', { visible: false });
    const model = buildInvoiceDocument(sale());
    const table = buildInvoiceTable(model, l);
    expect(table.head.map(h => h.key)).toEqual(['item', 'quantity', 'unitPrice', 'subtotal']);
    for (const row of table.body) expect(row.cells.reduce((n, c) => n + c.span, 0)).toBe(4);
    expect(setColumn(l, 'subtotal', { visible: false })).toBe(l);
    expect(invoiceLayoutSchema.safeParse({ ...l, columns: l.columns.map(c => c.key === 'item' ? { ...c, visible: false } : c) }).success).toBe(false);
  });

  it('total tidak berubah oleh tata letak apa pun', () => {
    const input = grouped(), model = buildInvoiceDocument(input);
    const before = JSON.stringify(model.totals);
    buildInvoiceTable(model, withNotes(setColumn(defaultLayout(), 'unitPrice', { visible: false })));
    expect(JSON.stringify(model.totals)).toBe(before);
    expect(model.totals.find(t => t.label === 'Total tagihan')?.amountIdr).toBe(input.invoice.originalAmountIdr);
  });

  it('mengurungkan perubahan satu per satu', () => {
    const a = defaultLayout();
    let h = historyOf(a);
    h = pushHistory(h, addExtraRow(h.present)); h = pushHistory(h, setColumn(h.present, 'no', { label: 'Nomor' }));
    expect(h.past).toHaveLength(2);
    h = undoHistory(h); expect(h.present.columns[0].label).toBe('No');
    h = undoHistory(h); expect(h.present).toEqual(a);
    expect(pushHistory(h, h.present)).toBe(h);
  });

  it('memilih draf invoice, lalu template bawaan jenisnya, lalu bawaan aplikasi', () => {
    const t: InvoiceTemplate = { id: 't1', name: 'Kunjungan', version: 2, defaultFor: ['DP'], layout: withNotes(), updatedAt: 'x', updatedBy: 'QA' };
    expect(resolveLayout('PENJUALAN', 'i', [t]).source).toBe('Tata letak bawaan');
    expect(resolveLayout('DP', 'i', [t]).source).toBe('Template Kunjungan v2');
    expect(resolveLayout('DP', 'i', [t], { i: { layout: defaultLayout(), updatedAt: 'x', updatedBy: 'QA' } }).source).toBe('Draf invoice ini');
  });

  it('fasilitas bisa diganti atau disembunyikan tanpa mengubah data pemesanan', () => {
    const model = buildInvoiceDocument(training('PEMESANAN'));
    expect(layoutBenefits(model, defaultLayout())).toEqual(model.benefits);
    expect(layoutBenefits(model, { ...defaultLayout(), benefits: ['Bibit untuk dibawa pulang', ' '] })).toEqual(['Bibit untuk dibawa pulang']);
    expect(layoutBenefits(model, { ...defaultLayout(), showBenefits: false })).toEqual([]);
  });
});

describe('Invoice Builder: file Word dan PDF', () => {
  const docxXml = (bytes: Uint8Array) => {
    const files = unzipSync(bytes);
    for (const name of ['[Content_Types].xml', '_rels/.rels', 'word/document.xml', 'word/styles.xml', 'word/footer1.xml', 'word/_rels/document.xml.rels']) expect(files[name], name).toBeDefined();
    const xml = strFromU8(files['word/document.xml']);
    const parsed = new DOMParser().parseFromString(xml, 'application/xml');
    expect(parsed.getElementsByTagName('parsererror')).toHaveLength(0);
    return { xml, files };
  };

  it('Word memuat angka yang sama dengan PDF, header berulang, dan sel gabungan', () => {
    const model = buildInvoiceDocument({ ...sale(), paymentLines: invoicePaymentLines(INVOICE_PAYMENT) });
    const { xml, files } = docxXml(renderInvoiceDocx(model, 'data:image/png;base64,iVBORw0KGgo=', withNotes()));
    for (const t of model.totals) expect(xml).toContain(formatCurrency(t.amountIdr));
    expect(xml).toContain('<w:tblHeader/>');
    expect(xml).toContain('<w:gridSpan w:val="2"/>');
    expect(xml).toContain('Pengiriman pagi');
    expect(xml).toContain('No. rekening');
    expect(files['word/media/logo.png']).toBeDefined();
  });

  it('Word untuk 100 item, faktur gabungan, dan karakter khusus tetap XML yang sah', () => {
    const big = buildInvoiceDocument(manyItems(100));
    const { xml } = docxXml(renderInvoiceDocx(big));
    expect(xml.match(/<w:tr>/g)!.length).toBeGreaterThan(100);
    const odd = buildInvoiceDocument({ ...sale(), invoice: invoice({ notes: 'Tagihan <A & B> "uji"' }) });
    expect(docxXml(renderInvoiceDocx(odd)).xml).toContain('Tagihan &lt;A &amp; B&gt; &quot;uji&quot;');
    docxXml(renderInvoiceDocx(buildInvoiceDocument(grouped())));
  });

  it('PDF memakai tata letak yang sama dan tetap rapi untuk 100 item', async () => {
    const model = buildInvoiceDocument(manyItems(100));
    const layout = setColumn(withNotes(), 'unit', { visible: false });
    const pdf = await renderInvoicePdf(model, undefined, { ...layout, showSignature: false });
    expect(pdf.getNumberOfPages()).toBeGreaterThan(1);
  });
});

describe('Invoice Builder: penyimpanan', () => {
  const stamp = '2026-01-01T00:00:00.000Z';
  const owner = { id: 'o', fullName: 'QA Pemilik', role: 'OWNER', isActive: true } as StaffProfile;
  const operator = { id: 'p', fullName: 'QA Operator', role: 'OPERATOR', isActive: true } as StaffProfile;
  const finance = { id: 'f', fullName: 'QA Keuangan', role: 'FINANCE', isActive: true } as StaffProfile;
  const settings = async () => (await db.settings.get('s'))!;
  beforeEach(async () => {
    await db.settings.clear(); await db.invoices.clear();
    await db.settings.put({ id: 's', updatedAt: stamp } as AppSettings);
    await db.invoices.put(invoice({}));
  });

  it('template berversi, satu bawaan per jenis, dan hanya Pemilik atau Manajer', async () => {
    const action = { type: 'saveTemplate' as const, templateId: 't1', name: 'Toko', layout: withNotes(), defaultFor: ['PENJUALAN' as const] };
    await expect(saveInvoiceLayoutTx({ expectedUpdatedAt: stamp, action }, finance)).rejects.toThrow('Pemilik atau Manajer');
    await saveInvoiceLayoutTx({ expectedUpdatedAt: stamp, action }, owner);
    let s = await settings();
    expect(s.invoiceLayoutTemplates?.[0]).toMatchObject({ id: 't1', version: 1, defaultFor: ['PENJUALAN'] });
    await expect(saveInvoiceLayoutTx({ expectedUpdatedAt: stamp, action }, owner)).rejects.toThrow('berubah');
    await expect(saveInvoiceLayoutTx({ expectedUpdatedAt: s.updatedAt, action }, owner)).rejects.toThrow('diubah orang lain');
    await saveInvoiceLayoutTx({ expectedUpdatedAt: s.updatedAt, action: { ...action, expectedVersion: 1 } }, owner);
    s = await settings(); expect(s.invoiceLayoutTemplates?.[0].version).toBe(2);
    await saveInvoiceLayoutTx({ expectedUpdatedAt: s.updatedAt, action: { ...action, templateId: 't2', name: 'Toko baru' } }, owner);
    s = await settings();
    expect(s.invoiceLayoutTemplates?.map(t => t.defaultFor)).toEqual([[], ['PENJUALAN']]);
  });

  it('draf per invoice disimpan oleh peran penagihan, bukan operator, dan bisa dihapus', async () => {
    const layout = withNotes();
    await expect(saveInvoiceLayoutTx({ expectedUpdatedAt: stamp, action: { type: 'saveDraft', invoiceId: 'i', layout } }, operator)).rejects.toThrow('Akses ditolak');
    await expect(saveInvoiceLayoutTx({ expectedUpdatedAt: stamp, action: { type: 'saveDraft', invoiceId: 'tidak-ada', layout } }, finance)).rejects.toThrow('tidak ditemukan');
    await saveInvoiceLayoutTx({ expectedUpdatedAt: stamp, action: { type: 'saveDraft', invoiceId: 'i', layout } }, finance);
    let s = await settings();
    expect(s.invoiceLayoutDrafts?.i.layout).toEqual(layout);
    expect((await db.invoices.get('i'))?.originalAmountIdr).toBe(373500);
    await saveInvoiceLayoutTx({ expectedUpdatedAt: s.updatedAt, action: { type: 'deleteDraft', invoiceId: 'i' } }, finance);
    s = await settings(); expect(s.invoiceLayoutDrafts?.i).toBeUndefined();
  });

  it('menolak tata letak yang menyembunyikan kolom subtotal', async () => {
    const bad = { ...defaultLayout(), columns: defaultLayout().columns.map(c => c.key === 'subtotal' ? { ...c, visible: false } : c) };
    await expect(saveInvoiceLayoutTx({ expectedUpdatedAt: stamp, action: { type: 'saveDraft', invoiceId: 'i', layout: bad } }, owner)).rejects.toThrow();
  });
});
