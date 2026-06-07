<script setup>
import { ref, computed, watch, onMounted, onBeforeUnmount } from 'vue'
import { invoke } from '@tauri-apps/api/core'
import { useEditor, EditorContent } from '@tiptap/vue-3'
import StarterKit from '@tiptap/starter-kit'
import TextAlign from '@tiptap/extension-text-align'
import Underline from '@tiptap/extension-underline'
import { TextStyle, FontSize } from '@tiptap/extension-text-style'
import { Node, mergeAttributes } from '@tiptap/core'
import Handlebars from 'handlebars'
import * as XLSX from 'xlsx'

// ── Handlebars helpers ────────────────────────────────────────────────────────

Handlebars.registerHelper('or', (a, b) => a || b)
Handlebars.registerHelper('eq', (a, b) => a == b)
Handlebars.registerHelper('ne', (a, b) => a != b)

// ── TipTap custom extensions ──────────────────────────────────────────────────

// Inline chip for {{FieldName}} variables
const HbsVar = Node.create({
  name: 'hbsVar',
  group: 'inline',
  inline: true,
  atom: true,
  selectable: true,
  addAttributes() {
    return {
      field: { default: '' }
    }
  },
  parseHTML() {
    return [{ tag: 'span[data-hbs-field]', getAttrs: el => ({ field: el.getAttribute('data-hbs-field') }) }]
  },
  renderHTML({ node }) {
    return ['span', mergeAttributes({ 'data-hbs-field': node.attrs.field, class: 'hbs-var' }), `{{${node.attrs.field}}}`]
  }
})

// Inline chip for {{#if field}} / {{/if}} blocks
const HbsBlock = Node.create({
  name: 'hbsBlock',
  group: 'inline',
  inline: true,
  atom: true,
  selectable: true,
  addAttributes() {
    return {
      tag: { default: '' }
    }
  },
  parseHTML() {
    return [{ tag: 'span[data-hbs-block]', getAttrs: el => ({ tag: el.getAttribute('data-hbs-block') }) }]
  },
  renderHTML({ node }) {
    return ['span', mergeAttributes({ 'data-hbs-block': node.attrs.tag, class: 'hbs-block' }), `{{${node.attrs.tag}}}`]
  }
})

// ── Constants ─────────────────────────────────────────────────────────────────

const STORAGE_KEY_SIZE    = 'st-label-size'
const PRESET_IDX_KEY      = 'st-active-preset-idx'
const tiptapKey = (id) => `st-label-tiptap-v2-${id}`

// ── Preset templates ──────────────────────────────────────────────────────────
// Each entry is { id, name, html }.
// Set html to a DEFAULT_TIPTAP_HTML string (see below) as a starting point;
// fill in your own content for each event type.  Edits made in the app are
// saved per-preset in localStorage — "Reset" restores to whichever html is
// written here.

// Shared starting-point HTML (used as the initial value for all presets below)
const DEFAULT_CZ8S_HTML =
  '<p><span data-hbs-field="Date">{{Date}}</span>' +
  ' | Trial <span data-hbs-field="Trial">{{Trial}}</span>' +
  ' | <span data-hbs-field="ClubName">{{ClubName}}</span></p>' +
  '<p><strong><span data-hbs-field="CallName">{{CallName}}</span>' +
  ' - <span data-hbs-field="Owners">{{Owners}}</span></strong></p>' +
  '<p><span data-hbs-block="#if Score">{{#if Score}}</span>' +
  ' Qualifying <span data-hbs-block="/if">{{/if}}</span>' +
  ' (<span data-hbs-field="ActualClass">{{ActualClass}}</span>)</p>' +
  '<p>2:00:00 | <span data-hbs-field="Score">{{Score}}</span> points</p>' +
  '<p>Judge: <span data-hbs-field="JudgeName">{{JudgeName}}</span></p>'

  const DEFAULT_BHSTANDARD_HTML =
  '<p>{{Date}} | Trial {{Trial}} | {{ClubName}}<br>' +
  '{{CallName}} - {{Owners}} <br>' +
  '{{ActualClass}} {{ClassLevel}}: {{Time}}<br>' +
  'Judge: {{JudgeName}}</p>'

  const DEFAULT_VOUCHER_HTML =
  '<p><span data-hbs-field="Date">{{Date}}</span>'

const PRESETS = [
  // ── Add / rename / reorder entries here ───────────────────────────────────
  { id: 'crazy8s',  name: 'Crazy 8s',     html: DEFAULT_CZ8S_HTML },
  { id: 'preset2',  name: 'Regular BH Classes',   html: DEFAULT_BHSTANDARD_HTML },
  { id: 'preset3',  name: 'Basic Voucher',   html: DEFAULT_VOUCHER_HTML },
  // ─────────────────────────────────────────────────────────────────────────
]

// ── Helpers ───────────────────────────────────────────────────────────────────

// Strip chip markup from TipTap HTML, leaving raw {{field}} for Handlebars
function htmlToTemplate(html) {
  const div = document.createElement('div')
  div.innerHTML = html
  div.querySelectorAll('span[data-hbs-field]').forEach(el =>
    el.replaceWith(document.createTextNode(`{{${el.getAttribute('data-hbs-field')}}}`))
  )
  div.querySelectorAll('span[data-hbs-block]').forEach(el =>
    el.replaceWith(document.createTextNode(`{{${el.getAttribute('data-hbs-block')}}}`))
  )
  return div.innerHTML
}

function getPresetContent(idx) {
  const saved = localStorage.getItem(tiptapKey(PRESETS[idx].id))
  if (saved) { try { return JSON.parse(saved) } catch {} }
  return PRESETS[idx].html
}

function getInitialContent() {
  const raw = localStorage.getItem(PRESET_IDX_KEY)
  const saved = parseInt(raw ?? '0', 10)
  const idx = (!isNaN(saved) && saved >= 0 && saved < PRESETS.length) ? saved : 0
  activePresetIdx.value = idx          // set before editor mounts
  return getPresetContent(idx)
}

// ── State ─────────────────────────────────────────────────────────────────────

const fileInputEl = ref(null)
const fileName = ref('')
const records = ref([])
const selected = ref(new Set())

const filterQNQ = ref('')
const filterTrial = ref('')
const filterActualClass = ref('')
const filterClassLevel = ref('')
const searchText = ref('')

const labelWidth = ref(2.625)
const labelHeight = ref(1)

const activePresetIdx = ref(0)
const editorTemplate = ref('')  // Handlebars-ready HTML, derived from TipTap on every update
const editorFocused = ref(false)

const previewRecordIdx = ref(0)
const printing = ref(false)
const printMessage = ref('')

// ── TipTap editor ─────────────────────────────────────────────────────────────

const editor = useEditor({
  extensions: [
    StarterKit,
    TextAlign.configure({ types: ['heading', 'paragraph'] }),
    Underline,
    TextStyle,
    FontSize,
    HbsVar,
    HbsBlock
  ],
  content: getInitialContent(),
  editorProps: {
    attributes: { spellcheck: 'false' }
  },
  onCreate: ({ editor }) => { editorTemplate.value = htmlToTemplate(editor.getHTML()) },
  onUpdate: ({ editor }) => {
    editorTemplate.value = htmlToTemplate(editor.getHTML())
    localStorage.setItem(tiptapKey(PRESETS[activePresetIdx.value].id), JSON.stringify(editor.getJSON()))
  },
  onFocus: () => { editorFocused.value = true },
  onBlur:  () => { editorFocused.value = false }
})

onBeforeUnmount(() => editor.value?.destroy())

// ── Persistence (label size only — template persisted via editor callbacks above) ──

onMounted(() => {
  const savedSize = localStorage.getItem(STORAGE_KEY_SIZE)
  if (savedSize) {
    try {
      const { w, h } = JSON.parse(savedSize)
      labelWidth.value = w
      labelHeight.value = h
    } catch { /* ignore */ }
  }
})

watch([labelWidth, labelHeight], ([w, h]) => {
  localStorage.setItem(STORAGE_KEY_SIZE, JSON.stringify({ w, h }))
})

// ── Computed ──────────────────────────────────────────────────────────────────

// Columns to show in the results table when the field is present in the loaded data,
// in display order. "Registered Name" gets a narrower width since it's the least
// useful field for picking labels (Call Name is what matters at the table).
const TABLE_COLUMNS = [
  { key: 'CallName',    label: 'Call Name',       class: 'col-call' },
  { key: 'BHName',      label: 'Registered Name', class: 'col-name' },
  { key: 'Owners',      label: 'Owner',           class: 'col-owner' },
  { key: 'Trial',       label: 'Trial',           class: 'col-trial' },
  { key: 'QNQ',         label: 'Result',          class: 'col-result' },
  { key: 'Score',       label: 'Score',           class: 'col-score' },
  { key: 'ActualClass', label: 'Class',           class: 'col-class' },
  { key: 'ClassLevel',  label: 'Level',           class: 'col-level' },
  { key: 'Placement',   label: 'Placement',       class: 'col-placement' },
  { key: 'Time',        label: 'Time',            class: 'col-time' },
]

const availableFields = computed(() => {
  if (!records.value.length) return []
  return Object.keys(records.value[0])
})

const tableColumns = computed(() =>
  TABLE_COLUMNS.filter(c => availableFields.value.includes(c.key))
)

const availableTrials = computed(() => {
  const set = new Set(records.value.map(r => String(r.Trial)))
  return [...set].sort()
})

const availableActualClasses = computed(() => {
  const set = new Set(records.value.map(r => r.ActualClass).filter(Boolean).map(String))
  return [...set].sort()
})

const availableClassLevels = computed(() => {
  const set = new Set(records.value.map(r => r.ClassLevel).filter(Boolean).map(String))
  return [...set].sort()
})

const displayedRecords = computed(() => {
  let list = records.value

  if (filterQNQ.value)
    list = list.filter(r => r.QNQ === filterQNQ.value)

  if (filterTrial.value)
    list = list.filter(r => String(r.Trial) === filterTrial.value)

  if (filterActualClass.value)
    list = list.filter(r => String(r.ActualClass) === filterActualClass.value)

  if (filterClassLevel.value)
    list = list.filter(r => String(r.ClassLevel) === filterClassLevel.value)

  if (searchText.value.trim()) {
    const q = searchText.value.toLowerCase()
    list = list.filter(r =>
      r.CallName?.toLowerCase().includes(q) ||
      r.BHName?.toLowerCase().includes(q) ||
      r.Owners?.toLowerCase().includes(q) ||
      r.BHRegNo?.toLowerCase().includes(q)
    )
  }

  return list
})

const selectedCount = computed(() =>
  records.value.filter(r => selected.value.has(recordKey(r))).length
)

const allFilteredSelected = computed(() =>
  displayedRecords.value.length > 0 &&
  displayedRecords.value.every(r => selected.value.has(recordKey(r)))
)

const someFilteredSelected = computed(() =>
  displayedRecords.value.some(r => selected.value.has(recordKey(r))) &&
  !allFilteredSelected.value
)

const previewRecords = computed(() => {
  const sel = records.value.filter(r => selected.value.has(recordKey(r)))
  return sel.length > 0 ? sel : records.value.slice(0, 3)
})

const safePreviewIdx = computed(() =>
  Math.min(previewRecordIdx.value, Math.max(0, previewRecords.value.length - 1))
)

const renderedPreview = computed(() => {
  if (!previewRecords.value.length) return ''
  return renderLabel(previewRecords.value[safePreviewIdx.value])
})

const previewScale = computed(() => {
  const scaleByWidth = 376 / (labelWidth.value * 96)
  return Math.min(scaleByWidth, 3)
})

const previewWrapStyle = computed(() => ({
  width: `${Math.round(labelWidth.value * 96 * previewScale.value)}px`,
  height: `${Math.round(labelHeight.value * 96 * previewScale.value)}px`,
  overflow: 'hidden',
  position: 'relative',
  border: '1px solid #cbd5e1',
  background: 'white',
  borderRadius: '4px',
  flexShrink: 0
}))

const previewLabelStyle = computed(() => ({
  position: 'absolute',
  top: 0,
  left: 0,
  width: `${labelWidth.value}in`,
  height: `${labelHeight.value}in`,
  transform: `scale(${previewScale.value})`,
  transformOrigin: 'top left',
  padding: '3mm 2mm',
  fontFamily: 'Arial, Helvetica, sans-serif',
  fontSize: '8pt',
  lineHeight: '1.35',
  overflow: 'hidden',
  color: '#000',
  background: 'white'
}))

// Active font size in the current selection (for toolbar dropdown)
const activeFontSize = computed(() => {
  if (!editor.value) return ''
  return editor.value.getAttributes('textStyle')?.fontSize || ''
})

// ── Helpers ───────────────────────────────────────────────────────────────────

function recordKey(r) {
  return `${r.BHRegNo}__${r.Trial}`
}

function isSelected(r) {
  return selected.value.has(recordKey(r))
}

function renderLabel(record) {
  try {
    const compiled = Handlebars.compile(editorTemplate.value)
    return compiled(record)
  } catch (e) {
    return `<span style="color:red">Template error: ${e.message}</span>`
  }
}

// ── Editor toolbar actions ────────────────────────────────────────────────────

function setFontSize(e) {
  const size = e.target.value
  if (size) {
    editor.value?.chain().focus().setFontSize(size).run()
  } else {
    editor.value?.chain().focus().unsetFontSize().run()
  }
  e.target.value = ''  // reset select so it shows placeholder
}

function insertField(field) {
  editor.value?.chain().focus().insertContent({ type: 'hbsVar', attrs: { field } }).run()
}

function insertBlockTag(tag) {
  editor.value?.chain().focus().insertContent({ type: 'hbsBlock', attrs: { tag } }).run()
}

function switchPreset(idx) {
  activePresetIdx.value = idx
  localStorage.setItem(PRESET_IDX_KEY, String(idx))
  editor.value?.commands.setContent(getPresetContent(idx))
}

function resetTemplate() {
  const preset = PRESETS[activePresetIdx.value]
  if (confirm(`Reset "${preset.name}" to its default?`)) {
    localStorage.removeItem(tiptapKey(preset.id))
    editor.value?.commands.setContent(preset.html)
  }
}

// ── Record selection ──────────────────────────────────────────────────────────

function toggleRecord(r) {
  const key = recordKey(r)
  const next = new Set(selected.value)
  if (next.has(key)) next.delete(key)
  else next.add(key)
  selected.value = next
}

function toggleAllFiltered(e) {
  const next = new Set(selected.value)
  if (e.target.checked) {
    displayedRecords.value.forEach(r => next.add(recordKey(r)))
  } else {
    displayedRecords.value.forEach(r => next.delete(recordKey(r)))
  }
  selected.value = next
}

function selectAll() {
  const next = new Set()
  records.value.forEach(r => next.add(recordKey(r)))
  selected.value = next
}

function deselectAll() {
  selected.value = new Set()
}

function selectFiltered() {
  const next = new Set(selected.value)
  displayedRecords.value.forEach(r => next.add(recordKey(r)))
  selected.value = next
}

// ── File loading ──────────────────────────────────────────────────────────────

function loadFile() {
  printMessage.value = ''
  fileInputEl.value.value = ''
  fileInputEl.value.click()
}

function onFileSelected(event) {
  const file = event.target.files[0]
  if (!file) return

  const reader = new FileReader()
  reader.onload = (e) => {
    const data = new Uint8Array(e.target.result)
    const workbook = XLSX.read(data, { type: 'array', raw: false, defval: '' })
    const sheetName = workbook.SheetNames[0]
    const sheet = workbook.Sheets[sheetName]
    const rows = XLSX.utils.sheet_to_json(sheet, { raw: false, defval: '' })

    fileName.value = file.name
    records.value = rows
    selected.value = new Set()
    filterQNQ.value = ''
    filterTrial.value = ''
    filterActualClass.value = ''
    filterClassLevel.value = ''
    searchText.value = ''
    previewRecordIdx.value = 0

    const next = new Set()
    rows.forEach(r => { if (r.QNQ === 'Pass') next.add(recordKey(r)) })
    selected.value = next
  }
  reader.onerror = () => alert('Error reading file. Please try again.')
  reader.readAsArrayBuffer(file)
}

// ── Printing ──────────────────────────────────────────────────────────────────

async function printLabels() {
  const labelsToPrint = records.value.filter(r => selected.value.has(recordKey(r)))
  if (!labelsToPrint.length) return

  printing.value = true
  printMessage.value = ''

  const labelDivs = labelsToPrint.map(r =>
    `<div class="label">${renderLabel(r)}</div>`
  ).join('\n')

  const html = `<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<style>
  @page { size: ${labelWidth.value}in ${labelHeight.value}in; margin: 0; }
  *, *::before, *::after { box-sizing: border-box; }
  html, body { margin: 0; padding: 0; background: white; }
  .label {
    width: ${labelWidth.value}in;
    height: ${labelHeight.value}in;
    padding: 3mm 2mm;
    overflow: hidden;
    page-break-after: always;
    font-family: Arial, Helvetica, sans-serif;
    font-size: 8pt;
    line-height: 1.35;
    color: #000;
    word-wrap: break-word;
  }
  .label:last-child { page-break-after: avoid; }
  p { margin: 0 0 1pt 0; }
  p:last-child { margin-bottom: 0; }
  hr { border: none; border-top: 1px solid #aaa; margin: 1pt 0; }
</style>
<script>
  window.addEventListener('load', function() { setTimeout(function() { window.print(); }, 400); });
<\/script>
</head>
<body>
${labelDivs}
</body>
</html>`

  try {
    if (typeof window.__TAURI_INTERNALS__ !== 'undefined') {
      await invoke('print_labels', { html })
    } else {
      const blob = new Blob([html], { type: 'text/html' })
      const url = URL.createObjectURL(blob)
      const win = window.open(url, '_blank')
      if (!win) {
        printMessage.value = 'Allow popups for this page, then try again.'
        URL.revokeObjectURL(url)
        return
      }
      setTimeout(() => URL.revokeObjectURL(url), 60_000)
    }
    printMessage.value = `Opened ${labelsToPrint.length} label${labelsToPrint.length !== 1 ? 's' : ''} in print dialog.`
  } catch (e) {
    printMessage.value = `Error: ${e}`
  } finally {
    printing.value = false
  }
}
</script>

<template>
  <input ref="fileInputEl" type="file" accept=".xlsx,.xls,.csv" style="display:none" @change="onFileSelected" />

  <div class="layout">

    <!-- Header -->
    <header class="header">
      <div class="header-left">
        <span class="app-title">🏷️ ST Label Printer</span>
        <span v-if="fileName" class="file-name">{{ fileName }}</span>
      </div>
      <button class="btn btn-primary" @click="loadFile">📂 Open File&hellip;</button>
    </header>

    <!-- Empty state -->
    <div v-if="!records.length" class="empty-state">
      <div class="empty-icon">🏷️</div>
      <h2>Open a Secreterrier export to get started</h2>
      <p>Supports .xlsx, .xls, and .csv files</p>
      <button class="btn btn-primary" style="font-size:15px;padding:10px 24px" @click="loadFile">📂 Open File&hellip;</button>
    </div>

    <!-- Main content -->
    <div v-else class="main">

      <!-- Filter bar -->
      <div class="filter-bar">
        <div class="filter-group">
          <label>Result</label>
          <select v-model="filterQNQ">
            <option value="">All</option>
            <option value="Pass">Pass</option>
            <option value="Fail">Fail</option>
            <option value="ABS">Absent</option>
          </select>
        </div>
        <div class="filter-group">
          <label>Trial</label>
          <select v-model="filterTrial">
            <option value="">All</option>
            <option v-for="t in availableTrials" :key="t" :value="t">Trial {{ t }}</option>
          </select>
        </div>
        <div class="filter-group" v-if="availableActualClasses.length">
          <label>Class</label>
          <select v-model="filterActualClass">
            <option value="">All</option>
            <option v-for="c in availableActualClasses" :key="c" :value="c">{{ c }}</option>
          </select>
        </div>
        <div class="filter-group" v-if="availableClassLevels.length">
          <label>Level</label>
          <select v-model="filterClassLevel">
            <option value="">All</option>
            <option v-for="c in availableClassLevels" :key="c" :value="c">{{ c }}</option>
          </select>
        </div>
        <div class="filter-group filter-search">
          <label>Search</label>
          <input v-model="searchText" placeholder="Dog name, owner, reg #…" class="search-input" />
        </div>
        <div class="selection-controls">
          <span class="sel-count"><strong>{{ selectedCount }}</strong> selected <span class="text-muted">of {{ records.length }}</span></span>
          <button class="btn btn-small" @click="selectAll">All</button>
          <button class="btn btn-small" @click="deselectAll">None</button>
          <button class="btn btn-small" @click="selectFiltered">+ Filtered</button>
        </div>
      </div>

      <!-- Split -->
      <div class="split">

        <!-- Results table -->
        <div class="table-panel">
          <table class="results-table">
            <thead>
              <tr>
                <th class="col-check">
                  <input type="checkbox" :checked="allFilteredSelected" :indeterminate="someFilteredSelected" @change="toggleAllFiltered" />
                </th>
                <th v-for="col in tableColumns" :key="col.key" :class="col.class">{{ col.label }}</th>
              </tr>
            </thead>
            <tbody>
              <tr
                v-for="r in displayedRecords" :key="recordKey(r)"
                :class="['row', `row-${r.QNQ?.toLowerCase()}`, { 'row-selected': isSelected(r) }]"
                @click="toggleRecord(r)"
              >
                <td class="col-check"><input type="checkbox" :checked="isSelected(r)" @click.stop @change="toggleRecord(r)" /></td>
                <td v-for="col in tableColumns" :key="col.key" :class="col.class">
                  <strong v-if="col.key === 'CallName'">{{ r[col.key] }}</strong>
                  <span v-else-if="col.key === 'QNQ'" :class="['badge', `badge-${r.QNQ?.toLowerCase()}`]">{{ r.QNQ }}</span>
                  <template v-else>{{ r[col.key] }}</template>
                </td>
              </tr>
              <tr v-if="!displayedRecords.length">
                <td :colspan="tableColumns.length + 1" class="empty-row">No records match the current filters.</td>
              </tr>
            </tbody>
          </table>
        </div>

        <!-- Template + preview panel -->
        <div class="template-panel">

          <!-- Template section -->
          <div class="panel-section">
            <div class="panel-header">
              <select
                :value="activePresetIdx"
                @change="e => switchPreset(+e.target.value)"
                class="preset-select"
              >
                <option v-for="(p, i) in PRESETS" :key="p.id" :value="i">{{ p.name }}</option>
              </select>
              <button class="btn btn-small" @click="resetTemplate" title="Reset to this preset's default">Reset</button>
            </div>

            <!-- Field insertion chips -->
            <div class="field-chips">
              <span class="field-chips-label">Fields:</span>
              <button v-for="f in availableFields" :key="f" class="chip chip-var" @click="insertField(f)" :title="`Insert {{${f}}}`">{{ f }}</button>
            </div>

            <!-- Conditional chips -->
            <div class="field-chips" style="margin-top:4px">
              <span class="field-chips-label">If&nbsp;block:</span>
              <button
                v-for="f in availableFields" :key="`if-${f}`"
                class="chip chip-block"
                @click="insertBlockTag(`#if ${f}`)"
                :title="`Insert {{#if ${f}}}`"
              >#if&nbsp;{{ f }}</button>
              <button class="chip chip-block" @click="insertBlockTag('/if')" title="Insert {{/if}}">/if</button>
            </div>

            <!-- Formatting toolbar -->
            <div class="toolbar" v-if="editor">
              <button class="tb-btn" :class="{ active: editor.isActive('bold') }"
                @click="editor.chain().focus().toggleBold().run()" title="Bold"><b>B</b></button>
              <button class="tb-btn" :class="{ active: editor.isActive('italic') }"
                @click="editor.chain().focus().toggleItalic().run()" title="Italic"><i>I</i></button>
              <button class="tb-btn" :class="{ active: editor.isActive('underline') }"
                @click="editor.chain().focus().toggleUnderline().run()" title="Underline"><u>U</u></button>
              <span class="tb-sep"></span>
              <button class="tb-btn" :class="{ active: editor.isActive({ textAlign: 'left' }) }"
                @click="editor.chain().focus().setTextAlign('left').run()" title="Align left">⬅</button>
              <button class="tb-btn" :class="{ active: editor.isActive({ textAlign: 'center' }) }"
                @click="editor.chain().focus().setTextAlign('center').run()" title="Center">⊟</button>
              <button class="tb-btn" :class="{ active: editor.isActive({ textAlign: 'right' }) }"
                @click="editor.chain().focus().setTextAlign('right').run()" title="Align right">➡</button>
              <span class="tb-sep"></span>
              <select class="tb-select" @change="setFontSize" :title="'Font size (current: ' + (activeFontSize || 'default') + ')'">
                <option value="">pt</option>
                <option value="6pt">6</option>
                <option value="7pt">7</option>
                <option value="8pt">8</option>
                <option value="9pt">9</option>
                <option value="10pt">10</option>
                <option value="11pt">11</option>
                <option value="12pt">12</option>
              </select>
              <span class="tb-sep"></span>
              <button class="tb-btn" @click="editor.chain().focus().unsetAllMarks().run()" title="Clear formatting">✕</button>
            </div>

            <!-- TipTap editor -->
            <div class="editor-box" :class="{ focused: editorFocused }">
              <EditorContent :editor="editor" class="editor-content" />
            </div>
          </div>

          <!-- Label size -->
          <div class="panel-section size-section">
            <span class="panel-title">Label Size</span>
            <div class="size-inputs">
              <label>W <input v-model.number="labelWidth" type="number" step="0.125" min="0.5" max="4" class="size-input" /> in</label>
              <span class="size-sep">&times;</span>
              <label>H <input v-model.number="labelHeight" type="number" step="0.125" min="0.5" max="8" class="size-input" /> in</label>
            </div>
            <p class="hint">Default: 2.625 &times; 1 in (Rollo horizontal label)</p>
          </div>

          <!-- Preview -->
          <div class="panel-section preview-section">
            <div class="panel-header">
              <span class="panel-title">Preview</span>
              <select v-model="previewRecordIdx" class="preview-select" :disabled="!previewRecords.length">
                <option v-for="(r, i) in previewRecords" :key="recordKey(r)" :value="i">
                  {{ r.CallName }} (Trial {{ r.Trial }})
                </option>
              </select>
            </div>
            <div class="preview-scroll">
              <div :style="previewWrapStyle">
                <div :style="previewLabelStyle" v-html="renderedPreview"></div>
              </div>
            </div>
          </div>
        </div>
      </div>

      <!-- Print bar -->
      <div class="print-bar">
        <span v-if="printMessage" :class="['print-msg', printMessage.startsWith('Error') ? 'print-error' : 'print-ok']">
          {{ printMessage }}
        </span>
        <span class="print-info"><strong>{{ selectedCount }}</strong> label{{ selectedCount !== 1 ? 's' : '' }} selected</span>
        <span class="branding">Created &amp; maintained by <a href="https://samdavisphd.com" target="_blank" rel="noopener">Sam Davis PhD</a></span>
        <button class="btn btn-primary print-btn" :disabled="selectedCount === 0 || printing" @click="printLabels">
          {{ printing ? '⏳ Opening print dialog…' : '🖨️ Print Selected Labels' }}
        </button>
      </div>
    </div>
  </div>
</template>

<style scoped>
.layout { display: flex; flex-direction: column; height: 100vh; overflow: hidden; }

.header { display: flex; align-items: center; justify-content: space-between; padding: 8px 16px; background: white; border-bottom: 1px solid var(--border); flex-shrink: 0; gap: 12px; }
.header-left { display: flex; align-items: center; gap: 12px; min-width: 0; }
.app-title { font-size: 15px; font-weight: 700; white-space: nowrap; }
.file-name { font-size: 13px; color: var(--text-muted); overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }

.empty-state { flex: 1; display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 12px; padding: 40px; }
.empty-icon { font-size: 52px; line-height: 1; }
.empty-state h2 { font-size: 20px; font-weight: 600; }
.empty-state p { color: var(--text-muted); font-size: 14px; }

.main { flex: 1; display: flex; flex-direction: column; overflow: hidden; }

.filter-bar { display: flex; align-items: center; gap: 12px; padding: 8px 12px; background: white; border-bottom: 1px solid var(--border); flex-shrink: 0; flex-wrap: wrap; }
.filter-group { display: flex; align-items: center; gap: 6px; }
.filter-group label { font-size: 12px; color: var(--text-muted); white-space: nowrap; }
.filter-group select, .search-input { height: 28px; padding: 0 8px; border: 1px solid var(--border); border-radius: var(--radius); font-size: 13px; font-family: var(--font); background: white; color: var(--text); }
.filter-search { flex: 1; min-width: 160px; }
.search-input { width: 100%; }
.selection-controls { display: flex; align-items: center; gap: 6px; margin-left: auto; }
.sel-count { font-size: 13px; white-space: nowrap; }
.text-muted { color: var(--text-muted); }

.split { flex: 1; display: flex; overflow: hidden; min-height: 0; }

.table-panel { flex: 1; overflow-y: auto; min-width: 0; border-right: 1px solid var(--border); }
.results-table { width: 100%; border-collapse: collapse; font-size: 13px; }
.results-table thead { position: sticky; top: 0; z-index: 1; }
.results-table th { background: #f8fafc; border-bottom: 2px solid var(--border); padding: 8px 10px; text-align: left; font-weight: 600; font-size: 12px; color: var(--text-muted); white-space: nowrap; }
.results-table td { padding: 6px 10px; border-bottom: 1px solid var(--border); vertical-align: middle; }
.col-check { width: 36px; text-align: center; }
.col-call { width: 110px; }
.col-name { width: 90px; }
.col-owner { width: 140px; }
.col-trial { width: 60px; text-align: center; }
.col-result { width: 80px; text-align: center; }
.col-score { width: 60px; text-align: center; }
.col-class { width: 90px; }
.col-level { width: 70px; text-align: center; }
.col-placement { width: 80px; text-align: center; }
.col-time { width: 70px; text-align: center; }
.row { cursor: pointer; transition: background 0.08s; }
.row:hover { background: #f8fafc; }
.row-pass { background: #f0fdf4; }
.row-pass:hover { background: #dcfce7; }
.row-fail { background: #fff9f9; }
.row-fail:hover { background: #fee2e2; }
.row-abs { background: #fafafa; }
.row-selected { background: var(--primary-light) !important; }
.row-selected:hover { background: #bfdbfe !important; }
.empty-row { text-align: center; padding: 24px; color: var(--text-muted); font-style: italic; }

/* ── Template panel ─────────────────────────────────────────────────────────── */

.template-panel { width: 400px; flex-shrink: 0; display: flex; flex-direction: column; overflow-y: auto; background: white; }
.panel-section { padding: 12px; border-bottom: 1px solid var(--border); }
.panel-header { display: flex; align-items: center; justify-content: space-between; margin-bottom: 8px; }
.panel-title { font-weight: 600; font-size: 13px; }

/* Field / block chips (insert buttons) */
.field-chips { display: flex; flex-wrap: wrap; gap: 4px; }
.field-chips-label { font-size: 11px; color: var(--text-muted); align-self: center; white-space: nowrap; margin-right: 2px; }
.chip { padding: 2px 7px; border-radius: 999px; font-size: 11px; cursor: pointer; font-family: monospace; border: 1px solid; transition: background 0.1s; }
.chip-var { background: var(--primary-light); color: var(--primary-dark); border-color: #bfdbfe; }
.chip-var:hover { background: #bfdbfe; }
.chip-block { background: #fef3c7; color: #92400e; border-color: #fde68a; }
.chip-block:hover { background: #fde68a; }

/* Toolbar */
.toolbar { display: flex; align-items: center; gap: 2px; padding: 4px 6px; background: #f8fafc; border: 1px solid var(--border); border-bottom: none; border-radius: var(--radius) var(--radius) 0 0; margin-top: 8px; flex-wrap: wrap; }
.tb-btn {
  width: 26px; height: 24px;
  display: inline-flex; align-items: center; justify-content: center;
  border: 1px solid transparent; border-radius: 4px;
  background: transparent; cursor: pointer; font-size: 13px;
  color: var(--text); transition: background 0.1s;
  padding: 0;
}
.tb-btn:hover { background: #e2e8f0; }
.tb-btn.active { background: var(--primary-light); border-color: #93c5fd; color: var(--primary-dark); }
.tb-sep { width: 1px; height: 16px; background: var(--border); margin: 0 3px; }
.tb-select {
  height: 24px; padding: 0 4px; border: 1px solid var(--border); border-radius: 4px;
  font-size: 12px; font-family: var(--font); background: white; color: var(--text); cursor: pointer;
  width: 42px;
}

/* TipTap editor box */
.editor-box {
  border: 1px solid var(--border);
  border-radius: 0 0 var(--radius) var(--radius);
  min-height: 130px;
  max-height: 190px;
  overflow-y: auto;
  cursor: text;
  transition: border-color 0.15s, box-shadow 0.15s;
}
.editor-box.focused {
  border-color: var(--primary);
  box-shadow: 0 0 0 2px var(--primary-light);
}

:deep(.ProseMirror) {
  padding: 8px 10px;
  font-family: Arial, Helvetica, sans-serif;
  font-size: 8pt;
  line-height: 1.4;
  min-height: 130px;
  outline: none;
  color: var(--text);
}
:deep(.ProseMirror p) { margin: 0 0 2px 0; }
:deep(.ProseMirror p:last-child) { margin-bottom: 0; }
:deep(.ProseMirror p.is-editor-empty:first-child::before) {
  content: attr(data-placeholder);
  color: var(--text-muted);
  pointer-events: none;
  float: left;
  height: 0;
}

/* Handlebars variable chips inside editor */
:deep(.hbs-var) {
  display: inline-block;
  background: #dbeafe;
  color: #1e40af;
  border: 1px solid #93c5fd;
  border-radius: 4px;
  padding: 0 4px;
  font-size: 10px;
  font-family: monospace;
  line-height: 1.6;
  cursor: default;
  user-select: none;
  white-space: nowrap;
  vertical-align: baseline;
}
:deep(.hbs-block) {
  display: inline-block;
  background: #fef3c7;
  color: #92400e;
  border: 1px solid #fde68a;
  border-radius: 4px;
  padding: 0 4px;
  font-size: 10px;
  font-family: monospace;
  line-height: 1.6;
  cursor: default;
  user-select: none;
  white-space: nowrap;
  vertical-align: baseline;
}
:deep(.ProseMirror .is-selected .hbs-var),
:deep(.ProseMirror .is-selected .hbs-block) {
  outline: 2px solid var(--primary);
}

/* ── Size, preview, print bar ──────────────────────────────────────────────── */

.size-section { display: flex; flex-direction: column; gap: 8px; }
.size-inputs { display: flex; align-items: center; gap: 8px; font-size: 13px; }
.size-inputs label { display: flex; align-items: center; gap: 5px; }
.size-input { width: 64px; height: 28px; padding: 0 6px; border: 1px solid var(--border); border-radius: var(--radius); font-size: 13px; text-align: center; }
.size-sep { font-size: 16px; color: var(--text-muted); }
.hint { font-size: 11px; color: var(--text-muted); }

.preset-select {
  flex: 1;
  height: 28px;
  padding: 0 8px;
  border: 1px solid var(--border);
  border-radius: var(--radius);
  font-size: 13px;
  font-family: var(--font);
  font-weight: 600;
  background: white;
  color: var(--text);
  min-width: 0;
}

.preview-section { flex: 1; }
.preview-select { max-width: 140px; height: 26px; padding: 0 6px; border: 1px solid var(--border); border-radius: var(--radius); font-size: 12px; background: white; }
.preview-scroll { margin-top: 8px; overflow: auto; }

.print-bar { display: flex; align-items: center; justify-content: flex-end; gap: 12px; padding: 8px 16px; background: white; border-top: 1px solid var(--border); flex-shrink: 0; }
.print-info { font-size: 13px; color: var(--text-muted); }
.branding { font-size: 11px; color: var(--text-muted); opacity: 0.7; }
.branding a { color: inherit; text-decoration: none; }
.branding a:hover { text-decoration: underline; }
.print-msg { font-size: 13px; margin-right: auto; }
.print-error { color: var(--danger); }
.print-ok { color: var(--success); }
.print-btn { font-size: 14px; padding: 8px 20px; }
</style>
