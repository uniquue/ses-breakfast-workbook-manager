'use client';

import { useMemo, useRef, useState } from 'react';
import { CalendarDays, CheckCircle2, Coffee, FileSpreadsheet, Search, UploadCloud, Users, UtensilsCrossed, X } from 'lucide-react';
import * as XLSX from 'xlsx';
import { PDFDocument, StandardFonts, rgb } from 'pdf-lib';
import { Badge } from '@/components/ui/badge';
import { Button } from '@/components/ui/button';
import { Input } from '@/components/ui/input';
import { Table, TableBody, TableCell, TableHead, TableHeader, TableRow } from '@/components/ui/table';
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from '@/components/ui/select';

type Row = Record<string, string | number | boolean | Date | null | undefined>;
const required = ['ID', 'Email', 'Name', 'AREDF Member', 'Breakfast Date'];
const orderSections = [
  { label: 'Menu Selections', columns: ['Eggs & Omelet', 'Three Egg Omelet', 'Eggs to Order(2 eggs)', 'Eggs to Order(3 eggs)', 'French Toast', 'Pancakes', 'Waffles', 'Fruit', 'Hot Cereal', 'Breakfast Burrito', 'American Breakfast'] },
  { label: 'Side Orders', columns: ['Breakfast Meats', 'Toast', 'Potatoes', 'Breakfast Breads'] },
  { label: 'Drinks', columns: ['Drink'] },
];

function excelDate(value: Row[string]) {
  if (!value) return '—';
  if (value instanceof Date) return value.toLocaleDateString();
  if (typeof value === 'number') {
    const parsed = XLSX.SSF.parse_date_code(value);
    if (parsed) return new Date(parsed.y, parsed.m - 1, parsed.d).toLocaleDateString();
  }
  const date = new Date(String(value));
  return Number.isNaN(date.valueOf()) ? String(value) : date.toLocaleDateString();
}
function isForSomeoneElse(row: Row) { return String(row['Who is this for?'] || '').toLowerCase().includes('on behalf'); }
function attendee(row: Row) {
  return String(isForSomeoneElse(row) ? row["What is the Attendee's Full Name?"] || 'Unnamed attendee' : row.Name || 'Unnamed attendee');
}
function attendeeEmail(row: Row) {
  return String(isForSomeoneElse(row) ? row["What is the Attendee's Email Address?"] || '' : row.Email || '');
}
function selectionSections(row: Row) {
  return orderSections.map((section) => ({
    label: section.label,
    groups: section.columns.flatMap((column) => {
      const items = String(row[column] || '').split(';').map((item) => item.trim()).filter(Boolean);
      return items.length ? [{ header: column, items }] : [];
    }),
  })).filter((section) => section.groups.length);
}
function selectionCount(row: Row) { return selectionSections(row).reduce((total, section) => total + section.groups.reduce((sum, group) => sum + group.items.length, 0), 0); }
function sectionText(row: Row, label: string) {
  const section = selectionSections(row).find((item) => item.label === label);
  return section?.groups.map((group) => `${group.header}: ${group.items.join(', ')}`).join('; ') || '';
}
function wrapPdfText(value: string, lineLength: number) {
  const words = value.split(/\s+/).filter(Boolean);
  const lines: string[] = [];
  let line = '';
  words.forEach((word) => {
    const next = line ? `${line} ${word}` : word;
    if (line && next.length > lineLength) { lines.push(line); line = word; }
    else line = next;
  });
  if (line) lines.push(line);
  return lines.join('\n');
}
function fittedPdfFontSize(value: string, preferred = 7) {
  const lines = Math.max(1, value.split('\n').length);
  return Math.max(3.2, Math.min(preferred, 18 / (lines * 1.15)));
}
function safeFilename(value: string) { return value.replace(/[^a-z0-9]+/gi, '-').replace(/^-|-$/g, '').toLowerCase(); }

export default function Home() {
  const inputRef = useRef<HTMLInputElement>(null);
  const [rows, setRows] = useState<Row[]>([]);
  const [filename, setFilename] = useState('');
  const [error, setError] = useState('');
  const [query, setQuery] = useState('');
  const [selectedDate, setSelectedDate] = useState('all');
  const [dragging, setDragging] = useState(false);
  const [generatingPdf, setGeneratingPdf] = useState(false);
  const [preparedPreviews, setPreparedPreviews] = useState<{ url: string; name: string }[]>([]);
  const dateOptions = useMemo(() => Array.from(new Set(rows.map((row) => excelDate(row['Breakfast Date'])).filter((date) => date !== '—'))).sort((a, b) => new Date(a).valueOf() - new Date(b).valueOf()), [rows]);
  const filtered = useMemo(() => rows.filter((row) => {
    const matchesDate = selectedDate === 'all' || excelDate(row['Breakfast Date']) === selectedDate;
    const matchesSearch = JSON.stringify(row).toLowerCase().includes(query.toLowerCase());
    return matchesDate && matchesSearch;
  }), [rows, query, selectedDate]);
  const dates = dateOptions.length;
  const items = useMemo(() => rows.reduce((sum, row) => sum + selectionCount(row), 0), [rows]);

  async function load(file?: File) {
    if (!file) return;
    setError('');
    try {
      const workbook = XLSX.read(await file.arrayBuffer(), { cellDates: true });
      const sheet = workbook.Sheets[workbook.SheetNames[0]];
      const data = XLSX.utils.sheet_to_json<Row>(sheet, { defval: '' });
      const headers = data[0] ? Object.keys(data[0]) : [];
      const missing = required.filter((name) => !headers.includes(name));
      if (!data.length) throw new Error('This workbook does not contain any entries.');
      if (missing.length) throw new Error(`Missing expected columns: ${missing.join(', ')}`);
      setRows(data); setFilename(file.name);
    } catch (cause) {
      setRows([]); setFilename('');
      setError(cause instanceof Error ? cause.message : 'We could not read this workbook.');
    }
  }

  async function generatePdf() {
    if (selectedDate === 'all') { setError('Choose one breakfast date before generating the PDF.'); return; }
    const dateRows = rows.filter((row) => excelDate(row['Breakfast Date']) === selectedDate);
    if (!dateRows.length) { setError('No attendees were found for the selected date.'); return; }
    setError(''); setGeneratingPdf(true);
    try {
      const template = await fetch('/ses-breakfast-preorder-template.pdf').then((response) => {
        if (!response.ok) throw new Error('The PDF template could not be loaded.');
        return response.arrayBuffer();
      });
      const completedDocument = await PDFDocument.create();
      const totalPages = Math.ceil(dateRows.length / 24);
      for (let start = 0; start < dateRows.length; start += 24) {
        const batch = dateRows.slice(start, start + 24);
        const document = await PDFDocument.load(template);
        const form = document.getForm();
        const font = await document.embedFont(StandardFonts.Helvetica);
        const part = Math.floor(start / 24) + 1;
        const page = document.getPages()[0];
        form.getTextField('Event').setText('SES Breakfast');
        form.getTextField('Date').setText(selectedDate);
        form.getTextField('Serving Time').setText('7:30-8:30');
        form.getTextField('of Guests').setText(String(dateRows.length));
        form.getTextField('Location').setText('Army Executive Dining Facility');
        for (let index = 1; index <= 24; index += 1) {
          const row = batch[index - 1];
          const values: Record<string, string> = {
            [`Guest Name Rank Last Name First Name${index}`]: row ? attendee(row) : '',
            [`Menu Selection${index}`]: row ? wrapPdfText(sectionText(row, 'Menu Selections'), 90) : '',
            [`Side Order${index}`]: row ? wrapPdfText(sectionText(row, 'Side Orders'), 23) : '',
            [`Drinks${index}`]: row ? sectionText(row, 'Drinks') : '',
            [`AREDF Member Yes  No${index}`]: row ? String(row['AREDF Member'] || '') : '',
            [`Payment Instructions${index}`]: '',
          };
          for (const [fieldName, value] of Object.entries(values)) {
            const field = form.getTextField(fieldName);
            if (fieldName.startsWith('Menu Selection') || fieldName.startsWith('Side Order')) field.enableMultiline();
            field.setText(value);
            field.setFontSize(fieldName.startsWith('Menu Selection') || fieldName.startsWith('Side Order') ? fittedPdfFontSize(value) : fieldName.startsWith('Guest Name') ? 7 : 6.5);
          }
          if (part > 1) {
            const rect = form.getTextField(`Guest Name Rank Last Name First Name${index}`).acroField.getWidgets()[0].getRectangle();
            const attendeeNumber = String(start + index);
            const numberSize = 7;
            page.drawRectangle({ x: 28, y: rect.y + 3, width: 19, height: rect.height - 6, color: rgb(1, 1, 1) });
            page.drawText(attendeeNumber, { x: 37.5 - font.widthOfTextAtSize(attendeeNumber, numberSize) / 2, y: rect.y + 7, size: numberSize, font, color: rgb(0, 0, 0) });
          }
        }
        form.updateFieldAppearances(font);
        const pageLabel = `Page ${part} of ${totalPages}`;
        page.drawText(pageLabel, { x: page.getWidth() - 88, y: 16, size: 8, font, color: rgb(0, 0, 0) });
        // Convert the interactive fields to fixed page content. Managed PDF viewers
        // can otherwise show later pages with blank form values when printing.
        form.flatten();
        const [completedPage] = await completedDocument.copyPages(document, [0]);
        completedDocument.addPage(completedPage);
      }
      const completedBytes = await completedDocument.save();
      setPreparedPreviews([{
        name: `ses-breakfast-${safeFilename(selectedDate)}.pdf`,
        url: URL.createObjectURL(new Blob([completedBytes], { type: 'application/pdf' })),
      }]);
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : 'The completed PDF could not be generated.');
    } finally { setGeneratingPdf(false); }
  }

  return <main className="min-h-screen bg-background text-foreground">
    <header className="border-b border-white/10 bg-[#18251d] text-white"><div className="mx-auto flex max-w-7xl items-center justify-between px-5 py-4 sm:px-8">
      <div className="flex items-center gap-3"><div className="grid size-10 place-items-center rounded-xl bg-[#d5a84f] text-[#18251d]"><Coffee className="size-5" /></div><div><p className="text-sm font-semibold tracking-wide">SES BREAKFAST</p><p className="text-xs text-white/60">Order Workbook Manager</p></div></div>
      <Badge className="border-white/15 bg-white/10 text-white" variant="outline">Excel intake</Badge>
    </div></header>
    <section className="mx-auto max-w-7xl px-5 py-8 sm:px-8 sm:py-12">
      <div className="mb-8 max-w-2xl"><p className="mb-2 text-xs font-bold uppercase tracking-[0.18em] text-primary">Monthly breakfast planning</p><h1 className="text-3xl font-semibold tracking-tight sm:text-4xl">Turn the registration workbook into a clear order list.</h1><p className="mt-3 text-muted-foreground">Upload the Excel export, verify the entries, and quickly review who ordered what.</p></div>
      {!rows.length ? <div className="grid gap-6 lg:grid-cols-[1.5fr_1fr]">
        <button type="button" onClick={() => inputRef.current?.click()} onDragOver={(event) => { event.preventDefault(); setDragging(true); }} onDragLeave={() => setDragging(false)} onDrop={(event) => { event.preventDefault(); setDragging(false); load(event.dataTransfer.files[0]); }} className={`group min-h-80 rounded-3xl border-2 border-dashed p-8 text-left transition ${dragging ? 'border-primary bg-primary/10' : 'border-primary/30 bg-card hover:border-primary/60 hover:bg-primary/[0.04]'}`}>
          <span className="mb-8 grid size-14 place-items-center rounded-2xl bg-primary text-primary-foreground shadow-lg shadow-primary/15"><UploadCloud className="size-6" /></span><span className="block text-xl font-semibold">Drop your monthly Excel file here</span><span className="mt-2 block max-w-md text-sm leading-6 text-muted-foreground">Choose an .xlsx or .xls file exported from Microsoft Forms. The workbook stays in your browser while you review it.</span><span className="mt-7 inline-flex items-center gap-2 rounded-lg bg-[#18251d] px-4 py-2.5 text-sm font-medium text-white">Choose workbook <FileSpreadsheet className="size-4" /></span><input ref={inputRef} className="sr-only" type="file" accept=".xlsx,.xls" onChange={(event) => load(event.target.files?.[0])} />
        </button>
        <aside className="rounded-3xl border bg-[#f3efe5] p-7"><div className="mb-6 flex items-center gap-3"><CheckCircle2 className="size-5 text-primary" /><h2 className="font-semibold">Built for your workbook</h2></div><div className="space-y-5 text-sm"><div><p className="font-medium">Attendee details</p><p className="mt-1 text-muted-foreground">Name, email, member status, and breakfast date.</p></div><div><p className="font-medium">Full menu selections</p><p className="mt-1 text-muted-foreground">Eggs, entrées, sides, breads, meats, and drinks.</p></div><div><p className="font-medium">Fast validation</p><p className="mt-1 text-muted-foreground">You’ll be notified if essential columns are missing.</p></div></div>{error && <div role="alert" className="mt-6 rounded-xl border border-destructive/25 bg-destructive/10 p-3 text-sm text-destructive">{error}</div>}</aside>
      </div> : <div className="space-y-6">
        <div className="flex flex-col justify-between gap-4 rounded-2xl border bg-card p-4 shadow-sm sm:flex-row sm:items-center"><div className="flex min-w-0 items-center gap-3"><span className="grid size-10 shrink-0 place-items-center rounded-xl bg-primary/10 text-primary"><FileSpreadsheet className="size-5" /></span><div className="min-w-0"><p className="truncate font-medium">{filename}</p><p className="text-xs text-muted-foreground">Workbook imported successfully</p></div></div><Button variant="outline" onClick={() => { setRows([]); setFilename(''); setQuery(''); setSelectedDate('all'); setPreparedPreviews([]); }}><X /> Remove</Button></div>
        <div className="grid gap-4 sm:grid-cols-3"><Stat icon={Users} label="Attendees" value={rows.length} /><Stat icon={CalendarDays} label="Breakfast dates" value={dates} /><Stat icon={UtensilsCrossed} label="Menu selections" value={items} /></div>
        <section className="overflow-hidden rounded-2xl border bg-card shadow-sm"><div className="flex flex-col justify-between gap-4 border-b p-5 xl:flex-row xl:items-center"><div><h2 className="font-semibold">Order entries</h2><p className="text-sm text-muted-foreground">{filtered.length} of {rows.length} records</p></div><div className="flex flex-col gap-3 sm:flex-row sm:flex-wrap"><Select value={selectedDate} onValueChange={(value) => { setSelectedDate(value ?? 'all'); setPreparedPreviews([]); }}><SelectTrigger className="h-10 min-w-48 bg-[#f3efe5] text-[#18251d]"><CalendarDays className="size-4 text-[#38643f]" /><SelectValue /></SelectTrigger><SelectContent className="border-[#c7b98f] bg-[#fffaf0] text-[#18251d]"><SelectItem className="focus:bg-[#dfe9d8] focus:text-[#18251d]" value="all">All breakfast dates</SelectItem>{dateOptions.map((date) => <SelectItem className="focus:bg-[#dfe9d8] focus:text-[#18251d]" key={date} value={date}>{date}</SelectItem>)}</SelectContent></Select><div className="relative sm:w-72"><Search className="absolute left-3 top-1/2 size-4 -translate-y-1/2 text-muted-foreground" /><Input className="h-10 pl-9" value={query} onChange={(event) => setQuery(event.target.value)} placeholder="Search names or menu items" /></div><Button className="h-10" disabled={selectedDate === 'all' || generatingPdf} onClick={generatePdf}>{generatingPdf ? 'Preparing…' : 'View prepared PDF'}</Button></div></div>
          {error && <div role="alert" className="border-b border-destructive/20 bg-destructive/10 px-5 py-3 text-sm text-destructive">{error}</div>}
          {preparedPreviews.length > 0 && <div className="space-y-4 border-b bg-muted/20 p-5"><div><h3 className="font-semibold">Completed pre-order form</h3><p className="text-sm text-muted-foreground">The completed form is shown below. Nothing is downloaded.</p></div>{preparedPreviews.map((preview, index) => <div key={preview.url} className="overflow-hidden rounded-xl border bg-white"><div className="border-b px-4 py-2 text-sm font-medium">{preparedPreviews.length > 1 ? `Form ${index + 1}` : 'Pre-order form'}</div><iframe title={preview.name} src={preview.url} className="h-[780px] w-full bg-white" /></div>)}</div>}
          <Table><TableHeader><TableRow><TableHead>Attendee</TableHead><TableHead>Breakfast date</TableHead><TableHead>Member</TableHead><TableHead>Order details</TableHead></TableRow></TableHeader><TableBody>{filtered.slice(0, 100).map((row, index) => { const sections = selectionSections(row); return <TableRow key={String(row.ID || index)}><TableCell><div className="font-medium">{attendee(row)}</div><div className="text-xs text-muted-foreground">{attendeeEmail(row)}</div></TableCell><TableCell>{excelDate(row['Breakfast Date'])}</TableCell><TableCell><Badge variant={String(row['AREDF Member']).toLowerCase() === 'yes' ? 'default' : 'secondary'}>{String(row['AREDF Member'] || '—')}</Badge></TableCell><TableCell><div className="grid max-w-3xl gap-3 lg:grid-cols-3">{sections.length ? sections.map((section) => <div key={section.label} className="rounded-xl border bg-muted/30 p-3"><p className="mb-2 text-xs font-bold uppercase tracking-wide text-primary">{section.label}</p><div className="space-y-1.5">{section.groups.map((group) => <div key={group.header}><span className="text-xs font-semibold">{group.header}: </span><span className="text-sm whitespace-normal text-foreground">{group.items.join(', ')}</span></div>)}</div></div>) : <span className="text-muted-foreground">No selections</span>}</div></TableCell></TableRow>; })}</TableBody></Table>{filtered.length > 100 && <p className="border-t p-4 text-center text-xs text-muted-foreground">Showing the first 100 matching entries.</p>}
        </section>
      </div>}
    </section>
  </main>;
}

function Stat({ icon: Icon, label, value }: { icon: typeof Users; label: string; value: number }) { return <div className="rounded-2xl border bg-card p-5 shadow-sm"><div className="mb-4 flex items-center justify-between"><span className="text-sm text-muted-foreground">{label}</span><Icon className="size-4 text-primary" /></div><p className="text-3xl font-semibold tracking-tight">{value.toLocaleString()}</p></div>; }
