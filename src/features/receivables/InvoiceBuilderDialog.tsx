import { useEffect, useMemo, useState } from 'react';
import { useLiveQuery } from 'dexie-react-hooks';
import { ArrowDown, ArrowUp, Copy, FileDown, FileText, Merge, Plus, Split, Trash2, Undo2 } from 'lucide-react';
import { db } from '@/repositories/local/db';
import { saveInvoiceLayoutTx } from '@/repositories/local/store';
import { useApp } from '@/app/providers/AppContext';
import { Button, ErrorBanner, Input, Modal, Select } from '@/components/ui';
import type { InvoiceDocument, InvoiceDocumentInput } from '@/domain/invoiceDocument';
import {
  addExtraRow, buildInvoiceTable, defaultLayout, duplicateRow, historyOf, invoiceLayoutSchema, KIND_LABELS, layoutBenefits, layoutNotes,
  mergeRight, moveColumn, moveRow, pushHistory, removeRow, resolveLayout, setCellText, setColumn, splitCell, undoHistory, visibleColumns,
  fitCells, REQUIRED_COLUMNS, type InvoiceLayout, type InvoiceTemplate,
} from '@/domain/invoiceLayout';
import { exportInvoice, invoiceModel } from '@/services/reporting/printInvoice';
import { formatCurrency } from '@/utils/format';
import { generateId } from '@/utils/id';

/**
 * Invoice Builder: atur kolom, baris keterangan, fasilitas, dan catatan, lalu unduh PDF atau Word.
 * Angka dan total selalu dari transaksi resmi dan tidak bisa diubah di sini.
 */
export function InvoiceBuilderDialog({ input, onClose }: { input: InvoiceDocumentInput; onClose: () => void }) {
  const { currentUser, notify } = useApp();
  const settings = useLiveQuery(() => db.settings.toCollection().first(), []);
  const [model, setModel] = useState<InvoiceDocument | null>(null);
  const [history, setHistory] = useState(() => historyOf(defaultLayout()));
  const [ready, setReady] = useState(false), [source, setSource] = useState(''), [templateId, setTemplateId] = useState('');
  const [busy, setBusy] = useState(false), [error, setError] = useState(''), [templateName, setTemplateName] = useState(''), [makeDefault, setMakeDefault] = useState(true);
  const layout = history.present, isAdmin = currentUser.role === 'OWNER' || currentUser.role === 'MANAGER';
  const templates: InvoiceTemplate[] = useMemo(() => settings?.invoiceLayoutTemplates ?? [], [settings]);
  const draft = settings?.invoiceLayoutDrafts?.[input.invoice.id];

  useEffect(() => { invoiceModel(input).then(setModel).catch(e => setError((e as Error).message)); }, [input]);
  useEffect(() => {
    if (ready || !model || !settings) return;
    const found = resolveLayout(model.kind, input.invoice.id, settings.invoiceLayoutTemplates, settings.invoiceLayoutDrafts);
    const t = settings.invoiceLayoutTemplates?.find(x => x.defaultFor.includes(model.kind));
    setHistory(historyOf(found.layout)); setSource(found.source); setTemplateId(draft?.templateId ?? t?.id ?? ''); setReady(true);
  }, [ready, model, settings, input.invoice.id, draft]);

  const change = (next: InvoiceLayout) => setHistory(h => pushHistory(h, next));
  const table = useMemo(() => model ? buildInvoiceTable(model, layout) : null, [model, layout]);
  const cols = visibleColumns(layout);
  const valid = invoiceLayoutSchema.safeParse(layout);
  const selectedTemplate = templates.find(t => t.id === templateId);

  const run = async (work: () => Promise<void>, done?: string) => {
    if (!valid.success) { setError(valid.error.issues[0].message); return; }
    setBusy(true); setError('');
    try { await work(); if (done) notify(done); } catch (e) { setError((e as Error).message); } finally { setBusy(false); }
  };
  const stamp = () => settings?.updatedAt ?? '';
  const saveDraft = () => run(() => saveInvoiceLayoutTx({ expectedUpdatedAt: stamp(), action: { type: 'saveDraft', invoiceId: input.invoice.id, layout, templateId: selectedTemplate?.id, templateVersion: selectedTemplate?.version } }, currentUser), 'Tata letak invoice ini disimpan.');
  const resetDraft = () => run(async () => {
    await saveInvoiceLayoutTx({ expectedUpdatedAt: stamp(), action: { type: 'deleteDraft', invoiceId: input.invoice.id } }, currentUser);
    setReady(false);
  }, 'Invoice ini kembali memakai template bawaan.');
  const saveTemplate = (asNew: boolean) => run(async () => {
    const id = asNew || !selectedTemplate ? generateId() : selectedTemplate.id;
    const name = asNew || !selectedTemplate ? templateName.trim() : selectedTemplate.name;
    const defaultFor = model && makeDefault ? Array.from(new Set([...(asNew || !selectedTemplate ? [] : selectedTemplate.defaultFor), model.kind])) : (asNew || !selectedTemplate ? [] : selectedTemplate.defaultFor);
    await saveInvoiceLayoutTx({ expectedUpdatedAt: stamp(), action: { type: 'saveTemplate', templateId: id, name, layout, defaultFor, expectedVersion: asNew ? undefined : selectedTemplate?.version } }, currentUser);
    setTemplateId(id); setTemplateName('');
  }, asNew ? 'Template baru disimpan.' : 'Template diperbarui ke versi baru.');
  const download = (format: 'pdf' | 'docx') => run(() => exportInvoice(input, { format, layout }));
  const applyTemplate = (id: string) => {
    setTemplateId(id);
    const t = templates.find(x => x.id === id);
    change(t ? t.layout : defaultLayout());
  };

  if (!model || !table) return <Modal open onClose={onClose} title="Invoice Builder">{error ? <ErrorBanner message={error} /> : <p className="text-sm">Menyiapkan invoice…</p>}</Modal>;
  const benefits = layoutBenefits(model, layout), notes = layoutNotes(model, layout);
  const editableBenefits = layout.benefits ?? model.benefits;

  return <Modal open onClose={onClose} title={`Invoice Builder · ${model.number}`} maxWidth="xl">
    <div className="space-y-4">
      {error && <ErrorBanner message={error} />}
      <p className="text-sm text-ink-secondary">Atur tampilan invoice {KIND_LABELS[model.kind].toLowerCase()}. Angka, total, dan rekening tetap dari data resmi. Sumber tata letak: {source || 'bawaan'}{draft ? `, draf terakhir oleh ${draft.updatedBy}` : ''}.</p>

      <div className="flex flex-wrap gap-2 items-end">
        <Select label="Template" value={templateId} onChange={e => applyTemplate(e.target.value)}
          options={[{ value: '', label: 'Bawaan aplikasi' }, ...templates.map(t => ({ value: t.id, label: `${t.name} v${t.version}${t.defaultFor.length ? ' · bawaan ' + t.defaultFor.map(k => KIND_LABELS[k]).join(', ') : ''}` }))]} />
        <Button variant="outline" disabled={busy || !history.past.length} onClick={() => setHistory(undoHistory)}><Undo2 size={16} /> Urungkan</Button>
        <Button variant="outline" disabled={busy} onClick={() => { setReady(false); setError(''); }}>Batalkan perubahan</Button>
      </div>

      <section className="space-y-2">
        <h3 className="font-semibold text-sm">Kolom tabel</h3>
        <div className="overflow-x-auto"><table className="w-full text-sm"><thead className="text-xs text-ink-secondary"><tr><th className="text-left p-1">Tampil</th><th className="text-left p-1">Judul</th><th className="text-left p-1">Lebar (mm)</th><th className="p-1">Urutan</th></tr></thead><tbody>
          {layout.columns.map(c => <tr key={c.key}>
            <td className="p-1"><input type="checkbox" aria-label={'Tampilkan ' + c.label} checked={c.visible} disabled={REQUIRED_COLUMNS.includes(c.key)} onChange={e => change(setColumn(layout, c.key, { visible: e.target.checked }))} /></td>
            <td className="p-1"><input className="w-full border border-line rounded-input px-2 py-1" value={c.label} maxLength={30} onChange={e => change(setColumn(layout, c.key, { label: e.target.value }))} /></td>
            <td className="p-1">{c.key === 'item' ? <span className="text-ink-secondary">Mengisi sisa</span> : <input type="number" min={8} max={120} className="w-20 border border-line rounded-input px-2 py-1" value={c.width} onChange={e => change(setColumn(layout, c.key, { width: Math.min(120, Math.max(8, Number(e.target.value) || 8)) }))} />}</td>
            <td className="p-1 whitespace-nowrap text-center"><button type="button" aria-label="Geser kolom ke kiri" className="p-1" onClick={() => change(moveColumn(layout, c.key, -1))}><ArrowUp size={14} /></button><button type="button" aria-label="Geser kolom ke kanan" className="p-1" onClick={() => change(moveColumn(layout, c.key, 1))}><ArrowDown size={14} /></button></td>
          </tr>)}
        </tbody></table></div>
      </section>

      <section className="space-y-2">
        <div className="flex flex-wrap justify-between gap-2 items-center"><h3 className="font-semibold text-sm">Baris keterangan tambahan</h3><div className="flex gap-2">
          <Button size="sm" variant="outline" onClick={() => change(addExtraRow(layout, 'normal'))}><Plus size={14} /> Baris</Button>
          <Button size="sm" variant="outline" onClick={() => change(addExtraRow(layout, 'band'))}><Plus size={14} /> Baris judul</Button>
        </div></div>
        <p className="text-xs text-ink-secondary">Baris ini tampil di bawah rincian item dan hanya berisi keterangan. Total tidak ikut berubah.</p>
        {layout.extraRows.map((row, r) => {
          const cells = fitCells(row.cells, cols.length);
          return <div key={row.id} className="border border-line rounded-input p-2 space-y-2">
            <div className="flex flex-wrap gap-1">{cells.map((cell, i) => <div key={i} className="flex items-center gap-1" style={{ flex: `${cell.span} 1 0`, minWidth: 120 }}>
              <input aria-label={`Isi sel ${i + 1} baris ${r + 1}`} className={'w-full border border-line rounded-input px-2 py-1 text-sm' + (row.style === 'band' ? ' font-semibold bg-canvas' : '')} value={cell.text} maxLength={300} onChange={e => change(setCellText(layout, r, i, e.target.value))} />
              {i < cells.length - 1 && <button type="button" title="Gabung dengan sel kanan" aria-label="Gabung dengan sel kanan" className="p-1" onClick={() => change(mergeRight(layout, r, i))}><Merge size={14} /></button>}
              {cell.span > 1 && <button type="button" title="Pisahkan sel" aria-label="Pisahkan sel" className="p-1" onClick={() => change(splitCell(layout, r, i))}><Split size={14} /></button>}
            </div>)}</div>
            <div className="flex flex-wrap gap-1 justify-end">
              <Button size="sm" variant="outline" onClick={() => change(moveRow(layout, r, -1))} disabled={r === 0}><ArrowUp size={14} /></Button>
              <Button size="sm" variant="outline" onClick={() => change(moveRow(layout, r, 1))} disabled={r === layout.extraRows.length - 1}><ArrowDown size={14} /></Button>
              <Button size="sm" variant="outline" onClick={() => change(duplicateRow(layout, r))}><Copy size={14} /> Duplikat</Button>
              <Button size="sm" variant="outline" onClick={() => change(removeRow(layout, r))}><Trash2 size={14} /> Hapus</Button>
            </div>
          </div>;
        })}
      </section>

      <section className="grid gap-3 sm:grid-cols-2">
        <div className="space-y-2">
          <label className="flex gap-2 text-sm font-semibold"><input type="checkbox" checked={layout.showBenefits} onChange={e => change({ ...layout, showBenefits: e.target.checked })} /> Tampilkan daftar fasilitas</label>
          {layout.showBenefits && <>
            {editableBenefits.map((b, i) => <div key={i} className="flex gap-1"><input className="w-full border border-line rounded-input px-2 py-1 text-sm" value={b} maxLength={160} onChange={e => change({ ...layout, benefits: editableBenefits.map((x, k) => k === i ? e.target.value : x) })} /><button type="button" aria-label="Hapus fasilitas" className="p-1" onClick={() => change({ ...layout, benefits: editableBenefits.filter((_, k) => k !== i) })}><Trash2 size={14} /></button></div>)}
            <div className="flex gap-2"><Button size="sm" variant="outline" disabled={editableBenefits.length >= 30} onClick={() => change({ ...layout, benefits: [...editableBenefits, ''] })}><Plus size={14} /> Fasilitas</Button>{layout.benefits && <Button size="sm" variant="outline" onClick={() => change({ ...layout, benefits: null })}>Ikuti data pemesanan</Button>}</div>
          </>}
        </div>
        <div className="space-y-2">
          <label className="text-sm font-semibold block" htmlFor="invoice-notes">Catatan tambahan (satu baris satu catatan)</label>
          <textarea id="invoice-notes" className="w-full border border-line rounded-input p-2 text-sm" rows={4} value={layout.extraNotes.join('\n')} onChange={e => change({ ...layout, extraNotes: e.target.value.split('\n').slice(0, 10).map(x => x.slice(0, 400)) })} />
          <label className="flex gap-2 text-sm"><input type="checkbox" checked={layout.showSignature} onChange={e => change({ ...layout, showSignature: e.target.checked })} /> Tampilkan tanda tangan</label>
        </div>
      </section>

      <section className="space-y-2">
        <h3 className="font-semibold text-sm">Pratinjau</h3>
        <div className="border border-line rounded-input p-3 overflow-x-auto bg-white text-ink">
          <div className="font-bold text-forest">{model.category}</div><div className="font-semibold">{model.title}</div><div className="text-xs text-ink-secondary mb-2">No. {model.number} · {model.statusLabel}</div>
          <table className="w-full text-xs border-collapse" style={{ minWidth: 520 }}>
            <thead><tr>{table.head.map(h => <th key={h.key} className="bg-forest text-white p-1 border border-line" style={{ width: h.key === 'item' ? undefined : `${h.width}mm`, textAlign: h.align }}>{h.label}</th>)}</tr></thead>
            <tbody>{table.body.map((row, r) => <tr key={r} className={row.kind === 'band' ? 'bg-canvas font-semibold' : ''}>{row.cells.map((c, i) => <td key={i} colSpan={c.span} className="p-1 border border-line whitespace-pre-line" style={{ textAlign: c.align, fontWeight: c.bold ? 600 : undefined }}>{c.text}</td>)}</tr>)}</tbody>
          </table>
          <div className="ml-auto mt-2 max-w-xs text-xs">{model.totals.map(t => <div key={t.label} className={'flex justify-between py-0.5' + (t.emphasis ? ' font-bold' : '')}><span>{t.label}</span><span>{formatCurrency(t.amountIdr)}</span></div>)}</div>
          {benefits.length > 0 && <ul className="mt-2 text-xs list-none">{benefits.map((b, i) => <li key={i}>☑ {b}</li>)}</ul>}
          {notes.length > 0 && <div className="mt-2 text-xs space-y-0.5">{notes.map((n, i) => <p key={i}>{n}</p>)}</div>}
        </div>
      </section>

      {isAdmin && <section className="space-y-2 border-t border-line pt-3">
        <h3 className="font-semibold text-sm">Template</h3>
        <label className="flex gap-2 text-sm"><input type="checkbox" checked={makeDefault} onChange={e => setMakeDefault(e.target.checked)} /> Jadikan bawaan untuk invoice {KIND_LABELS[model.kind].toLowerCase()}</label>
        <div className="flex flex-wrap gap-2 items-end">
          <Input label="Nama template baru" value={templateName} maxLength={60} onChange={e => setTemplateName(e.target.value)} />
          <Button variant="outline" disabled={busy || templateName.trim().length < 2} onClick={() => saveTemplate(true)}>Simpan sebagai template baru</Button>
          {selectedTemplate && <Button variant="outline" disabled={busy} onClick={() => saveTemplate(false)}>Perbarui {selectedTemplate.name} ke v{selectedTemplate.version + 1}</Button>}
          {selectedTemplate && <Button variant="outline" disabled={busy} onClick={() => run(async () => { await saveInvoiceLayoutTx({ expectedUpdatedAt: stamp(), action: { type: 'deleteTemplate', templateId: selectedTemplate.id } }, currentUser); setTemplateId(''); }, 'Template dihapus.')}><Trash2 size={14} /> Hapus template</Button>}
        </div>
      </section>}

      <div className="flex flex-wrap gap-2 justify-end border-t border-line pt-3">
        {draft && <Button variant="outline" disabled={busy} onClick={resetDraft}>Hapus draf invoice ini</Button>}
        <Button variant="outline" disabled={busy} onClick={saveDraft}>Simpan untuk invoice ini</Button>
        <Button variant="outline" disabled={busy} onClick={() => download('docx')}><FileText size={16} /> Unduh Word</Button>
        <Button disabled={busy} onClick={() => download('pdf')}><FileDown size={16} /> Unduh PDF</Button>
      </div>
    </div>
  </Modal>;
}
