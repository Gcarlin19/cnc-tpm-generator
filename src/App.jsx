import { useMemo, useRef, useState } from 'react';
import * as pdfjsLib from 'pdfjs-dist';
import { Activity, AlertCircle, ArrowDownToLine, Check, ChevronDown, CircleHelp, ClipboardCheck, Clock3, Cog, Factory, FileText, Filter, Gauge, HardHat, LoaderCircle, MapPin, Pencil, Plus, Search, ShieldCheck, Sparkles, Trash2, Upload, Wrench, X } from 'lucide-react';
import * as XLSX from 'xlsx';
import { extractMaintenanceTasks, FREQUENCIES } from './maintenanceExtraction.js';

pdfjsLib.GlobalWorkerOptions.workerSrc = new URL('pdfjs-dist/build/pdf.worker.min.mjs', import.meta.url).toString();
const TASKS_KEY = 'forge-tpm-tasks-v1';
const MACHINES_KEY = 'forge-tpm-machines-v1';
const TEMPLATES_KEY = 'forge-tpm-templates-v1';
const readStorage = (key, fallback) => { try { const value = localStorage.getItem(key); return value ? JSON.parse(value) : fallback; } catch { return fallback; } };
const standardTemplate = {
  id: 'standard-cnc-machine', name: 'Standard CNC Machine', isDefault: true,
  tasks: [
    { task: 'Clean machine enclosure, work area and remove chips', frequency: 'Daily', area: 'Machine exterior' },
    { task: 'Check lubrication levels and inspect for leaks', frequency: 'Weekly', area: 'Lubrication' },
    { task: 'Inspect coolant concentration, condition and filter', frequency: 'Monthly', area: 'Coolant system' },
    { task: 'Inspect belts, hoses and pneumatic connections for wear', frequency: 'Quarterly', area: 'General inspection' },
    { task: 'Inspect machine condition and verify axis alignment', frequency: 'Annual', area: 'Precision & alignment' },
  ],
};
const initialTasks = [
  { id: 1, task: 'Check machine for coolant leaks and inspect hoses', frequency: 'Daily', area: 'Coolant system', source: 'Operator manual', status: 'Ready' },
  { id: 2, task: 'Clean work area, machine enclosure and chip tray', frequency: 'Daily', area: 'Machine exterior', source: 'Operator manual', status: 'Ready' },
  { id: 3, task: 'Verify lubrication levels and top up as required', frequency: 'Weekly', area: 'Lubrication', source: 'Operator manual', status: 'Ready' },
  { id: 4, task: 'Inspect tool holders for wear, damage and cleanliness', frequency: 'Weekly', area: 'Spindle & tooling', source: 'Operator manual', status: 'Ready' },
  { id: 5, task: 'Clean and inspect air filter element', frequency: 'Monthly', area: 'Pneumatic system', source: 'Operator manual', status: 'Ready' },
  { id: 6, task: 'Check belt tension and inspect drive belts for wear', frequency: 'Quarterly', area: 'Drive system', source: 'Operator manual', status: 'Review' },
  { id: 7, task: 'Inspect electrical cabinet filters and clean cooling fan', frequency: '6 Monthly', area: 'Electrical cabinet', source: 'Operator manual', status: 'Review' },
  { id: 8, task: 'Inspect machine geometry and verify axis alignment', frequency: 'Annual', area: 'Precision & alignment', source: 'Operator manual', status: 'Review' },
];
const frequencyColors = { Daily: 'blue', Weekly: 'teal', '2 Weekly': 'teal', Monthly: 'violet', Quarterly: 'amber', '4 Monthly': 'amber', '6 Monthly': 'orange', Annual: 'rose', '2 Yearly': 'rose', '3 Yearly': 'rose', '5 Yearly': 'rose', 'Runtime Based': 'blue' };
const MACHINE_FIELDS = [['assetNumber', 'Asset Number'], ['manufacturer', 'Manufacturer'], ['model', 'Model'], ['serialNumber', 'Serial Number'], ['controller', 'Controller'], ['location', 'Location']];
const emptyMachine = { assetNumber: '', manufacturer: '', model: '', serialNumber: '', controller: '', location: '', criticality: 'Medium' };

async function getExtractedTextPreview(pdf) {
  const pages = [];
  for (let pageNumber = 1; pageNumber <= pdf.numPages; pageNumber += 1) {
    const page = await pdf.getPage(pageNumber); const content = await page.getTextContent();
    pages.push(content.items.filter((item) => typeof item.str === 'string' && item.str.trim()).map((item) => item.str.trim()).join(' '));
    if (pages.join('\n').length >= 10000) break;
  }
  return pages.join('\n').slice(0, 10000);
}
async function getPagePreviews(pdf) {
  const previews = [];
  for (let pageNumber = 1; pageNumber <= pdf.numPages; pageNumber += 1) {
    const page = await pdf.getPage(pageNumber); const content = await page.getTextContent();
    const text = content.items.filter((item) => typeof item.str === 'string' && item.str.trim()).map((item) => item.str.trim()).join(' ').replace(/\s+/g, ' ').trim();
    previews.push({ pageNumber, text: text.slice(0, 500) });
  }
  return previews;
}

function App() {
  const [tasks, setTasks] = useState(() => readStorage(TASKS_KEY, null) || initialTasks);
  const [machines, setMachines] = useState(() => readStorage(MACHINES_KEY, []));
  const [templates, setTemplates] = useState(() => {
    const stored = readStorage(TEMPLATES_KEY, null);
    if (!Array.isArray(stored)) return [standardTemplate];
    return [standardTemplate, ...stored.filter((template) => template.id !== standardTemplate.id)];
  });
  const [selectedMachineId, setSelectedMachineId] = useState('');
  const [page, setPage] = useState('maintenance');
  const [machineForm, setMachineForm] = useState(null);
  const [editingMachineId, setEditingMachineId] = useState(null);
  const [machineDraft, setMachineDraft] = useState(emptyMachine);
  const [machineTemplateId, setMachineTemplateId] = useState('');
  const [templateForm, setTemplateForm] = useState(false);
  const [templateName, setTemplateName] = useState('');
  const [templateSourceMachineId, setTemplateSourceMachineId] = useState('');
  const [machineSearch, setMachineSearch] = useState('');
  const [activeFrequency, setActiveFrequency] = useState('All tasks');
  const [query, setQuery] = useState('');
  const [fileName, setFileName] = useState('');
  const [isDragging, setIsDragging] = useState(false);
  const [processing, setProcessing] = useState(false);
  const [notice, setNotice] = useState('');
  const [editingId, setEditingId] = useState(null);
  const [draft, setDraft] = useState({});
  const [extractedText, setExtractedText] = useState('');
  const [showExtractedText, setShowExtractedText] = useState(false);
  const [pagePreviews, setPagePreviews] = useState([]);
  const inputRef = useRef(null);

  function updateTasks(updater) {
    setTasks((current) => { const next = typeof updater === 'function' ? updater(current) : updater; try { localStorage.setItem(TASKS_KEY, JSON.stringify(next)); } catch (error) { console.warn('Could not persist tasks.', error); } return next; });
  }
  function updateMachines(updater) {
    setMachines((current) => { const next = typeof updater === 'function' ? updater(current) : updater; try { localStorage.setItem(MACHINES_KEY, JSON.stringify(next)); } catch (error) { console.warn('Could not persist machines.', error); } return next; });
  }
  function updateTemplates(updater) {
    setTemplates((current) => {
      const changed = typeof updater === 'function' ? updater(current) : updater;
      const next = [standardTemplate, ...changed.filter((template) => template.id !== standardTemplate.id)];
      try { localStorage.setItem(TEMPLATES_KEY, JSON.stringify(next)); } catch (error) { console.warn('Could not persist templates.', error); }
      return next;
    });
  }

  const selectedMachine = machines.find((machine) => machine.id === selectedMachineId);
  const machineTasks = useMemo(() => selectedMachineId ? tasks.filter((task) => task.machineId === selectedMachineId) : tasks, [tasks, selectedMachineId]);
  const counts = useMemo(() => Object.fromEntries(FREQUENCIES.map((frequency) => [frequency, machineTasks.filter((task) => task.frequency === frequency).length])), [machineTasks]);
  const filteredTasks = useMemo(() => machineTasks.filter((task) => (activeFrequency === 'All tasks' || task.frequency === activeFrequency) && `${task.task} ${task.area} ${task.frequency}`.toLowerCase().includes(query.toLowerCase())), [machineTasks, activeFrequency, query]);
  const readyCount = machineTasks.filter((task) => task.status === 'Ready').length;
  const filteredMachines = machines.filter((machine) => `${machine.assetNumber} ${machine.manufacturer} ${machine.model} ${machine.serialNumber} ${machine.location}`.toLowerCase().includes(machineSearch.toLowerCase()));

  async function processPdf(file) {
    if (!file) return;
    if (file.type !== 'application/pdf' && !file.name.toLowerCase().endsWith('.pdf')) { setNotice('Please select a PDF machine manual.'); return; }
    if (!selectedMachineId) { setNotice('Select a machine before importing its maintenance tasks.'); return; }
    setProcessing(true); setNotice(''); setFileName(file.name); setExtractedText(''); setShowExtractedText(false); setPagePreviews([]);
    try {
      const pdf = await pdfjsLib.getDocument({ data: await file.arrayBuffer() }).promise;
      try { setExtractedText(await getExtractedTextPreview(pdf)); } catch (error) { console.warn('Could not generate text preview.', error); setExtractedText('Text preview is unavailable for this PDF.'); }
      try { setPagePreviews(await getPagePreviews(pdf)); } catch (error) { console.warn('Could not generate page previews.', error); }
      const extracted = await extractMaintenanceTasks(pdf, file.name); const now = Date.now();
      const imported = extracted.map((task, index) => ({ ...task, id: now + index, machineId: selectedMachineId }));
      if (imported.length) {
        updateTasks((current) => [...imported, ...current.filter((task) => !(task.source === file.name && task.machineId === selectedMachineId))]);
        setActiveFrequency('All tasks');
        setNotice(`Found ${imported.length} maintenance ${imported.length === 1 ? 'task' : 'tasks'} across ${new Set(imported.map((task) => task.frequency)).size} frequency categories for ${selectedMachine?.assetNumber || selectedMachine?.model}. Verify all extracted tasks against the manual.`);
      } else setNotice('No frequency-labelled maintenance tasks were found. Scanned/image-only PDFs need OCR; you can also add tasks manually.');
    } catch (error) { console.error(error); setNotice('Could not read this PDF. It may be encrypted, damaged, or image-only. Try a searchable PDF or add tasks manually.'); }
    finally { setProcessing(false); if (inputRef.current) inputRef.current.value = ''; }
  }

  function startAddMachine() { setMachineDraft(emptyMachine); setEditingMachineId(null); setMachineTemplateId(''); setMachineForm('add'); }
  function startEditMachine(machine) { setMachineDraft({ ...machine }); setEditingMachineId(machine.id); setMachineForm('edit'); }
  function saveMachine(event) {
    event.preventDefault();
    if (!machineDraft.assetNumber.trim()) return;
    if (machineForm === 'edit') updateMachines((current) => current.map((machine) => machine.id === editingMachineId ? { ...machineDraft, id: editingMachineId } : machine));
    else {
      const id = `machine-${Date.now()}`;
      updateMachines((current) => [...current, { ...machineDraft, id }]);
      setSelectedMachineId(id);
      const template = templates.find((entry) => entry.id === machineTemplateId);
      if (template) {
        const newTasks = template.tasks.map((task, index) => ({ ...task, id: Date.now() + index, machineId: id, source: `Template: ${template.name}`, status: 'Review' }));
        updateTasks((current) => [...current, ...newTasks]);
      }
    }
    setMachineForm(null); setEditingMachineId(null);
  }
  function saveCustomTemplate(event) {
    event.preventDefault();
    const sourceMachine = machines.find((machine) => machine.id === templateSourceMachineId);
    const sourceTasks = tasks.filter((task) => task.machineId === templateSourceMachineId);
    if (!templateName.trim() || !sourceMachine || sourceTasks.length === 0) return;
    const template = { id: `template-${Date.now()}`, name: templateName.trim(), sourceMachine: sourceMachine.assetNumber, tasks: sourceTasks.map(({ task, frequency, area }) => ({ task, frequency, area })) };
    updateTemplates((current) => [...current, template]);
    setTemplateForm(false); setTemplateName(''); setTemplateSourceMachineId('');
  }
  function deleteMachine(machine) {
    if (!window.confirm(`Delete machine ${machine.assetNumber}? Its assigned TPM tasks will also be deleted.`)) return;
    updateMachines((current) => current.filter((entry) => entry.id !== machine.id)); updateTasks((current) => current.filter((task) => task.machineId !== machine.id));
    if (selectedMachineId === machine.id) setSelectedMachineId('');
  }
  function addTask() {
    if (!selectedMachineId) { setNotice('Select a machine before adding a task.'); return; }
    const id = Date.now(); const frequency = activeFrequency === 'All tasks' ? FREQUENCIES[0] : activeFrequency;
    const nextTask = { id, task: 'New maintenance task', frequency, area: 'General inspection', source: fileName || 'Manual entry', status: 'Review', machineId: selectedMachineId };
    updateTasks((current) => [nextTask, ...current]); setEditingId(id); setDraft({ ...nextTask });
  }
  function startEdit(task) { setEditingId(task.id); setDraft({ ...task }); }
  function saveEdit(id) { updateTasks((current) => current.map((task) => task.id === id ? { ...task, ...draft } : task)); setEditingId(null); }
  function exportRows() { return machineTasks.map(({ task, frequency, area, source, status }) => ({ 'Maintenance task': task, Frequency: frequency, 'Machine area': area, 'Source manual': source, 'Review status': status })); }
  function download(blob, name) { const url = URL.createObjectURL(blob); const anchor = document.createElement('a'); anchor.href = url; anchor.download = name; anchor.click(); URL.revokeObjectURL(url); }
  function exportCsv() {
    const rows = exportRows(); const columns = Object.keys(rows[0] || { 'Maintenance task': '', Frequency: '', 'Machine area': '', 'Source manual': '', 'Review status': '' });
    const csv = [columns, ...rows.map((row) => columns.map((column) => row[column]))].map((row) => row.map((value) => `"${String(value ?? '').replaceAll('"', '""')}"`).join(',')).join('\r\n');
    download(new Blob(['\ufeff', csv], { type: 'text/csv;charset=utf-8' }), 'cnc-tpm-schedule.csv');
  }
  function exportExcel() {
    const workbook = XLSX.utils.book_new(); const rows = exportRows(); const allSheet = XLSX.utils.json_to_sheet(rows);
    allSheet['!cols'] = [{ wch: 58 }, { wch: 18 }, { wch: 26 }, { wch: 32 }, { wch: 16 }]; XLSX.utils.book_append_sheet(workbook, allSheet, 'All TPM Tasks');
    for (const frequency of FREQUENCIES) { const sheet = XLSX.utils.json_to_sheet(rows.filter((row) => row.Frequency === frequency)); sheet['!cols'] = allSheet['!cols']; XLSX.utils.book_append_sheet(workbook, sheet, frequency.slice(0, 31)); }
    XLSX.writeFile(workbook, 'cnc-tpm-schedule.xlsx');
  }

  return <div className="app-shell">
    <aside className="sidebar">
      <div className="brand"><div className="brand-mark"><Activity size={21} strokeWidth={2.5} /></div><div><span className="brand-name">FORGE<span className="brand-tpm">TPM</span></span><span className="brand-sub">MAINTENANCE SYSTEMS</span></div></div>
      <div className="sidebar-rule" /><div className="nav-label">WORKSPACE</div>
      <button className={`nav-item ${page === 'maintenance' ? 'active' : ''}`} onClick={() => setPage('maintenance')}><ClipboardCheck size={17} /> Maintenance plan <span className="nav-count">{tasks.length}</span></button>
      <button className={`nav-item ${page === 'machines' ? 'active' : ''}`} onClick={() => setPage('machines')}><Factory size={17} /> Machines <span className="nav-count">{machines.length}</span></button>
      <div className="sidebar-bottom"><div className="plant-card"><div className="plant-icon"><Gauge size={17} /></div><div><div className="plant-title">Plant workspace</div><div className="plant-caption">CNC production line</div></div><ChevronDown size={14} className="plant-chevron" /></div><div className="profile"><div className="avatar">OP</div><div className="profile-text"><b>Operations team</b><span>Maintenance planner</span></div><CircleHelp size={17} className="help-icon" /></div></div>
    </aside>
    <main className="main-content">
      <header className="topbar"><div className="breadcrumbs">Workspace <span>/</span> <b>{page === 'machines' ? 'Machines' : 'TPM generator'}</b></div><div className="topbar-right"><span className="live-dot" /> <span className="saved-label">All changes saved locally</span><div className="topbar-divider" /><button className="icon-button" aria-label="Help"><CircleHelp size={18} /></button><div className="avatar top-avatar">OP</div></div></header>
      <div className="page-wrap">
        {page === 'machines' ? <>
          <section className="page-heading"><div><div className="eyebrow"><span className="eyebrow-line" /> ASSET REGISTER</div><h1>Machines</h1><p className="page-description">Manage your CNC assets and their maintenance plans.</p></div><button className="button button-primary" onClick={startAddMachine}><Plus size={16} /> Add machine</button></section>
          <section className="schedule-card machine-register"><div className="machine-toolbar"><div className="search-box"><Search size={16} /><input placeholder="Search asset, model or location…" value={machineSearch} onChange={(event) => setMachineSearch(event.target.value)} /></div><span className="machine-total">{machines.length} {machines.length === 1 ? 'machine' : 'machines'} · {templates.length} templates</span></div>
            <div className="table-scroll"><table className="machine-table"><thead><tr><th>ASSET NUMBER</th><th>MANUFACTURER / MODEL</th><th>SERIAL NUMBER</th><th>CONTROLLER</th><th>LOCATION</th><th>CRITICALITY</th><th /></tr></thead><tbody>
              {filteredMachines.map((machine) => <tr key={machine.id} className={selectedMachineId === machine.id ? 'selected-machine-row' : ''}>
                {editingMachineId === machine.id ? <><td><input className="edit-input" value={machineDraft.assetNumber} onChange={(event) => setMachineDraft({ ...machineDraft, assetNumber: event.target.value })} /></td><td><div className="machine-inline-fields"><input className="edit-input" placeholder="Manufacturer" value={machineDraft.manufacturer} onChange={(event) => setMachineDraft({ ...machineDraft, manufacturer: event.target.value })} /><input className="edit-input" placeholder="Model" value={machineDraft.model} onChange={(event) => setMachineDraft({ ...machineDraft, model: event.target.value })} /></div></td><td><input className="edit-input" value={machineDraft.serialNumber} onChange={(event) => setMachineDraft({ ...machineDraft, serialNumber: event.target.value })} /></td><td><input className="edit-input" value={machineDraft.controller} onChange={(event) => setMachineDraft({ ...machineDraft, controller: event.target.value })} /></td><td><input className="edit-input" value={machineDraft.location} onChange={(event) => setMachineDraft({ ...machineDraft, location: event.target.value })} /></td><td><select className="edit-input" value={machineDraft.criticality} onChange={(event) => setMachineDraft({ ...machineDraft, criticality: event.target.value })}><option>Low</option><option>Medium</option><option>High</option><option>Critical</option></select></td><td><div className="row-actions"><button className="row-action save-action" aria-label="Save machine" onClick={() => { updateMachines((current) => current.map((entry) => entry.id === machine.id ? { ...machineDraft, id: machine.id } : entry)); setEditingMachineId(null); }}><Check size={15} /></button><button className="row-action" aria-label="Cancel editing" onClick={() => setEditingMachineId(null)}><X size={15} /></button></div></td></> : <>
                  <td><button className="asset-select" onClick={() => { setSelectedMachineId(machine.id); setPage('maintenance'); setActiveFrequency('All tasks'); }}><span className="machine-glyph"><Cog size={16} /></span><b>{machine.assetNumber}</b></button></td><td><div className="machine-name">{machine.manufacturer || '—'}</div><div className="machine-model">{machine.model || 'Model not set'}</div></td><td>{machine.serialNumber || '—'}</td><td>{machine.controller || '—'}</td><td><span className="area-label"><MapPin size={13} />{machine.location || '—'}</span></td><td><span className={`criticality criticality-${(machine.criticality || 'medium').toLowerCase()}`}>{machine.criticality || 'Medium'}</span></td><td><div className="row-actions machine-actions"><button className="row-action" aria-label={`Edit ${machine.assetNumber}`} onClick={() => startEditMachine(machine)}><Pencil size={14} /></button><button className="row-action delete-action" aria-label={`Delete ${machine.assetNumber}`} onClick={() => deleteMachine(machine)}><Trash2 size={14} /></button></div></td>
                </>}</tr>)}
            </tbody></table>{filteredMachines.length === 0 && <div className="empty-state"><Factory size={22} /><b>{machines.length ? 'No machines match your search' : 'No machines registered yet'}</b><span>Add a machine to create and organize its TPM plan.</span><button className="button button-add" onClick={startAddMachine}><Plus size={15} /> Add machine</button></div>}</div>
          </section>
          <section className="schedule-card template-card"><div><div className="template-heading"><ClipboardCheck size={17} /><h2>TPM templates</h2><span className="task-count">{templates.length}</span></div><p className="section-description">Templates are saved in this browser and can be applied when adding a machine.</p><div className="template-list">{templates.map((template) => <div className="template-list-item" key={template.id}><div><b>{template.name}</b>{template.isDefault && <span className="template-default">DEFAULT</span>}<small>{template.tasks.length} tasks{template.sourceMachine ? ` · from ${template.sourceMachine}` : ''}</small></div></div>)}</div></div><button className="button button-secondary" onClick={() => { setTemplateName(''); setTemplateSourceMachineId(machines[0]?.id || ''); setTemplateForm(true); }} disabled={!machines.some((machine) => tasks.some((task) => task.machineId === machine.id))}><Plus size={15} /> Add template</button></section>
          {machineForm && <div className="modal-backdrop" role="presentation" onClick={(event) => { if (event.target === event.currentTarget) setMachineForm(null); }}><form className="machine-modal" onSubmit={saveMachine}><div className="modal-heading"><div><h2>{machineForm === 'edit' ? 'Edit machine' : 'Add machine'}</h2><p>Enter the asset details for your machine register.</p></div><button type="button" className="row-action" aria-label="Close" onClick={() => setMachineForm(null)}><X size={18} /></button></div><div className="machine-form-grid">{MACHINE_FIELDS.map(([key, label]) => <label key={key} className="form-field"><span>{label}{key === 'assetNumber' ? ' *' : ''}</span><input required={key === 'assetNumber'} value={machineDraft[key]} onChange={(event) => setMachineDraft({ ...machineDraft, [key]: event.target.value })} /></label>)}<label className="form-field"><span>Criticality</span><select value={machineDraft.criticality} onChange={(event) => setMachineDraft({ ...machineDraft, criticality: event.target.value })}><option>Low</option><option>Medium</option><option>High</option><option>Critical</option></select></label></div>{machineForm === 'add' && <fieldset className="template-choice"><legend>TPM task setup</legend><label><input type="radio" name="machine-template" checked={machineTemplateId === ''} onChange={() => setMachineTemplateId('')} /><span><b>Create Blank Machine</b><small>Start with an empty maintenance schedule.</small></span></label><label><input type="radio" name="machine-template" checked={machineTemplateId !== ''} onChange={() => setMachineTemplateId(templates[0]?.id || '')} /><span><b>Create From Template</b><small>Pre-fill tasks from a saved TPM template.</small></span></label>{machineTemplateId !== '' && <select className="template-select" aria-label="Choose TPM template" value={machineTemplateId} onChange={(event) => setMachineTemplateId(event.target.value)}>{templates.map((template) => <option key={template.id} value={template.id}>{template.name}</option>)}</select>}</fieldset>}<div className="modal-actions"><button type="button" className="button button-secondary" onClick={() => setMachineForm(null)}>Cancel</button><button type="submit" className="button button-primary"><Check size={15} /> Save machine</button></div></form></div>}
          {templateForm && <div className="modal-backdrop" role="presentation" onClick={(event) => { if (event.target === event.currentTarget) setTemplateForm(false); }}><form className="machine-modal" onSubmit={saveCustomTemplate}><div className="modal-heading"><div><h2>Add TPM template</h2><p>Create a reusable template from an existing machine schedule.</p></div><button type="button" className="row-action" aria-label="Close" onClick={() => setTemplateForm(false)}><X size={18} /></button></div><label className="form-field"><span>Template name</span><input required value={templateName} onChange={(event) => setTemplateName(event.target.value)} placeholder="e.g. 5-axis machining centre" /></label><label className="form-field template-source-field"><span>Copy tasks from machine</span><select required value={templateSourceMachineId} onChange={(event) => setTemplateSourceMachineId(event.target.value)}><option value="">Choose a machine</option>{machines.filter((machine) => tasks.some((task) => task.machineId === machine.id)).map((machine) => <option key={machine.id} value={machine.id}>{machine.assetNumber} — {machine.model || machine.manufacturer}</option>)}</select></label><div className="modal-actions"><button type="button" className="button button-secondary" onClick={() => setTemplateForm(false)}>Cancel</button><button type="submit" className="button button-primary"><Check size={15} /> Save template</button></div></form></div>}
        </> : <>
          <section className="page-heading"><div><div className="eyebrow"><span className="eyebrow-line" /> PREVENTIVE MAINTENANCE</div><h1>CNC TPM Generator</h1><p className="page-description">Build a reliable maintenance rhythm from your machine manual.</p></div><div className="heading-actions"><button className="button button-secondary" onClick={exportCsv}><ArrowDownToLine size={16} /> Export CSV</button><button className="button button-primary" onClick={exportExcel}><ArrowDownToLine size={16} /> Export to Excel</button></div></section>
          <section className={`upload-card ${isDragging ? 'dragging' : ''}`} onDragOver={(event) => { event.preventDefault(); setIsDragging(true); }} onDragLeave={() => setIsDragging(false)} onDrop={(event) => { event.preventDefault(); setIsDragging(false); processPdf(event.dataTransfer.files[0]); }}><div className="upload-icon"><FileText size={21} /></div><div className="upload-copy"><div className="upload-title">{processing ? 'Reading your machine manual…' : fileName ? 'Manual ready for review' : 'Start with your machine manual'}</div><div className="upload-hint">{fileName ? <><span className="filename"><Check size={13} /> {fileName}</span> <span className="hint-sep">·</span> PDF stays in your browser</> : 'Upload a PDF and we’ll identify maintenance tasks and their service intervals.'}</div></div><div className="upload-action"><input ref={inputRef} type="file" accept="application/pdf,.pdf" hidden onChange={(event) => processPdf(event.target.files[0])} /><button className="button button-upload" disabled={processing} onClick={() => inputRef.current?.click()}>{processing ? <LoaderCircle size={16} className="spin" /> : <Upload size={16} />}{processing ? 'Analysing' : 'Upload PDF'}</button><span className="file-limit">PDF files only</span></div></section>
          {selectedMachine ? <div className="selected-machine-banner"><div className="selected-machine-icon"><Cog size={17} /></div><div><span className="selected-machine-label">ACTIVE MACHINE</span><b>{selectedMachine.assetNumber} <span>·</span> {selectedMachine.manufacturer} {selectedMachine.model}</b></div><button className="machine-switch" onClick={() => setPage('machines')}>Change machine</button></div> : <div className="machine-select-prompt"><Factory size={17} /><span>Select a machine to view or create its TPM tasks.</span><button className="button button-add" onClick={() => setPage('machines')}>Choose machine</button></div>}
          <div className="debug-controls"><button className="button button-secondary" disabled={!extractedText || processing} onClick={() => setShowExtractedText((visible) => !visible)}>{showExtractedText ? 'Hide Extracted Text' : 'Show Extracted Text'}</button>{showExtractedText && <div className="extracted-preview"><label htmlFor="extracted-pdf-text">Extracted PDF text (first 10,000 characters)</label><textarea id="extracted-pdf-text" readOnly value={extractedText} /></div>}</div>
          {pagePreviews.length > 0 && <details className="page-preview"><summary>Page Preview</summary><div className="page-preview-list">{pagePreviews.map(({ pageNumber, text }) => <section key={pageNumber}><strong>Page {pageNumber}</strong><pre>{text || '[No extractable text on this page]'}</pre></section>)}</div></details>}
          {notice && <div className={`notice ${notice.startsWith('Found') ? 'notice-success' : 'notice-info'}`}><AlertCircle size={16} /><span>{notice}</span><button aria-label="Dismiss" onClick={() => setNotice('')}><X size={15} /></button></div>}
          <section className="stats-grid"><div className="stat-card total-stat"><div className="stat-top"><span className="stat-label">TOTAL TASKS</span><div className="stat-icon blue-icon"><ClipboardCheck size={17} /></div></div><div className="stat-value">{machineTasks.length}<span className="stat-unit">tasks</span></div><div className="stat-foot">Across {FREQUENCIES.length} maintenance intervals</div></div><div className="stat-card"><div className="stat-top"><span className="stat-label">READY TO SCHEDULE</span><div className="stat-icon green-icon"><ShieldCheck size={17} /></div></div><div className="stat-value">{readyCount}<span className="stat-unit">tasks</span></div><div className="stat-foot">{machineTasks.length - readyCount} awaiting review</div></div><div className="stat-card"><div className="stat-top"><span className="stat-label">MOST FREQUENT</span><div className="stat-icon amber-icon"><Clock3 size={17} /></div></div><div className="stat-value">{machineTasks.length ? FREQUENCIES.reduce((a, b) => counts[a] >= counts[b] ? a : b) : '—'}</div><div className="stat-foot">{machineTasks.length ? `${Math.max(...Object.values(counts))} tasks in this interval` : 'No tasks yet'}</div></div><div className="stat-card"><div className="stat-top"><span className="stat-label">MANUAL SOURCE</span><div className="stat-icon violet-icon"><FileText size={17} /></div></div><div className="stat-value source-value">{fileName || 'Sample plan'}</div><div className="stat-foot">{fileName ? 'PDF processed locally' : 'Upload a manual to get started'}</div></div></section>
          <section className="schedule-card"><div className="schedule-header"><div><div className="section-title-row"><h2>Maintenance schedule</h2><span className="task-count">{machineTasks.length} tasks</span></div><p className="section-description">Review, refine and organize your preventive maintenance activities.</p></div><button className="button button-add" onClick={addTask}><Plus size={16} /> Add task</button></div>
            <div className="frequency-tabs"><button className={`frequency-tab ${activeFrequency === 'All tasks' ? 'selected' : ''}`} onClick={() => setActiveFrequency('All tasks')}>All tasks <span>{machineTasks.length}</span></button>{FREQUENCIES.map((frequency) => <button key={frequency} className={`frequency-tab ${activeFrequency === frequency ? 'selected' : ''}`} onClick={() => setActiveFrequency(frequency)}>{frequency}<span>{counts[frequency]}</span></button>)}</div>
            <div className="table-toolbar"><div className="search-box"><Search size={16} /><input placeholder="Search tasks or machine area…" value={query} onChange={(event) => setQuery(event.target.value)} /><kbd>⌘ K</kbd></div><div className="table-tools"><span className="shown-count">Showing <b>{filteredTasks.length}</b> of {machineTasks.length}</span><button className="filter-button" onClick={() => setActiveFrequency('All tasks')}><Filter size={15} /> Filter <ChevronDown size={13} /></button></div></div>
            <div className="table-scroll"><table><thead><tr><th className="task-col">MAINTENANCE TASK</th><th>FREQUENCY</th><th>MACHINE AREA</th><th>MANUAL SOURCE</th><th>STATUS</th><th className="actions-col" /></tr></thead><tbody>{filteredTasks.map((task) => <tr key={task.id}>
              {editingId === task.id ? <><td><input className="edit-input task-edit" value={draft.task || ''} onChange={(event) => setDraft({ ...draft, task: event.target.value })} autoFocus /></td><td><select className="edit-input" value={draft.frequency} onChange={(event) => setDraft({ ...draft, frequency: event.target.value })}>{FREQUENCIES.map((frequency) => <option key={frequency}>{frequency}</option>)}</select></td><td><input className="edit-input" value={draft.area || ''} onChange={(event) => setDraft({ ...draft, area: event.target.value })} /></td><td className="source-cell">{task.source}</td><td><select className="edit-input status-edit" value={draft.status} onChange={(event) => setDraft({ ...draft, status: event.target.value })}><option>Ready</option><option>Review</option></select></td><td><div className="row-actions"><button className="row-action save-action" aria-label="Save task" onClick={() => saveEdit(task.id)}><Check size={15} /></button><button className="row-action" aria-label="Cancel editing" onClick={() => setEditingId(null)}><X size={15} /></button></div></td></> : <><td><div className="task-cell"><span className="task-bullet" /><span>{task.task}</span></div></td><td><span className={`frequency-pill ${frequencyColors[task.frequency] || 'blue'}`}>{task.frequency}</span></td><td><span className="area-label"><Wrench size={13} />{task.area}</span></td><td><span className="source-cell">{task.source}</span></td><td><span className={`status-pill ${task.status === 'Ready' ? 'status-ready' : 'status-review'}`}><span />{task.status}</span></td><td><div className="row-actions"><button className="row-action" aria-label="Edit task" onClick={() => startEdit(task)}><Pencil size={14} /></button><button className="row-action delete-action" aria-label="Delete task" onClick={() => updateTasks((current) => current.filter((entry) => entry.id !== task.id))}><Trash2 size={14} /></button></div></td></>}
            </tr>)}</tbody></table>{filteredTasks.length === 0 && <div className="empty-state"><Search size={22} /><b>{selectedMachine ? 'No tasks assigned to this machine yet' : 'No tasks found'}</b><span>{selectedMachine ? 'Upload its manual or add a maintenance task to get started.' : 'Select a machine or adjust your search.'}</span>{selectedMachine && <button className="button button-add" onClick={addTask}><Plus size={15} /> Add task</button>}</div>}</div>
            <div className="table-footer"><span><span className="footer-check"><Check size={11} /></span> Changes are saved automatically in this browser</span><span>Showing {filteredTasks.length ? 1 : 0}–{filteredTasks.length} of {filteredTasks.length} tasks</span></div>
          </section>
          <footer className="page-footer"><span><HardHat size={14} /> Built for the people who keep production moving.</span><span><Sparkles size={13} /> FORGE TPM <span className="footer-divider">·</span> v1.0</span></footer>
        </>}
      </div>
    </main>
  </div>;
}
export default App;
