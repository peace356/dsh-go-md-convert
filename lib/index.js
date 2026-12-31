// md 转档 (md → PDF / Word) — a local dsh-go plugin.
//
// Runs inside the DSH engine (Node). The panel lists every .md in the workspace:
// pick one file, pick the output format (PDF / Word / both), then convert. The
// conversion runs the bundled convert_docs.py locally — no network, no model call.
//
// Preview: “查看所选” renders the generated PDF page into the package's assets
// directory (served by the bridge as asset:…) and shows it in a panel with paging;
// a Word file is shown as its extracted text, since there is no Word renderer here.

import fs from 'node:fs'
import path from 'node:path'
import { spawn, spawnSync } from 'node:child_process'
import { createHash } from 'node:crypto'
import { fileURLToPath } from 'node:url'

export const name = 'local-md-convert'

const HERE = path.dirname(fileURLToPath(import.meta.url))
const PKG = 'local-md-convert'
const SCRIPT = path.join(HERE, '..', 'convert_docs.py')
const PREVIEW = path.join(HERE, '..', 'preview.py')
const ASSETS = path.join(HERE, '..', 'assets')
const FALLBACK_DIR = '/root/workspace'
const MAX_LIST = 50
const COLLAPSED_COUNT = 3
const CONVERT_TIMEOUT_MS = 55_000
const FORMATS = ['pdf', 'docx', 'both']

const isEn = (locale) => String(locale ?? '').toLowerCase().startsWith('en')
const pick = (locale, english, chinese) => (isEn(locale) ? english : chinese)

// Last choice in this engine process; the panel keeps it while it is open.
const state = { selected: null, format: 'both', expanded: false, pendingCopy: null }
let lastRun = ''

// One entry per open preview panel; they receive a full snapshot when the page changes.
const pdfListeners = new Set()
const docxListeners = new Set()
const shareListeners = new Set()
const previews = { pdf: null, docx: null }
const lastPreview = { kind: 'pdf', name: '' }
let lastPick = { name: '', at: 0 }

function isFile(p) {
  try {
    return fs.statSync(p).isFile()
  } catch {
    return false
  }
}

function isDir(p) {
  try {
    return fs.statSync(p).isDirectory()
  } catch {
    return false
  }
}

function listMd(dir) {
  let names
  try {
    names = fs.readdirSync(dir)
  } catch {
    return []
  }
  const out = []
  for (const name of names) {
    if (name.startsWith('.') || !/\.md$/i.test(name)) continue
    const file = path.join(dir, name)
    let st
    try {
      st = fs.statSync(file)
    } catch {
      continue
    }
    if (!st.isFile()) continue
    const base = file.replace(/\.md$/i, '')
    out.push({
      name,
      mtime: st.mtimeMs,
      size: st.size,
      hasPdf: fs.existsSync(base + '.pdf'),
      hasDocx: fs.existsSync(base + '.docx'),
    })
  }
  return out.sort((a, b) => b.mtime - a.mtime)
}

function workspaceDir() {
  const candidates = []
  const seen = new Set()
  for (const value of [process.env.DSH_GO_WORKSPACE, process.env.DSH_WORKSPACE, process.cwd(), FALLBACK_DIR]) {
    if (typeof value === 'string' && value !== '' && !seen.has(value)) {
      seen.add(value)
      candidates.push(value)
    }
  }
  for (const dir of candidates) if (isDir(dir) && listMd(dir).length > 0) return dir
  for (const dir of candidates) if (isDir(dir)) return dir
  return FALLBACK_DIR
}

function sizeText(bytes) {
  if (bytes < 1024) return bytes + ' B'
  if (bytes < 1024 * 1024) return Math.round(bytes / 1024) + ' KB'
  return (bytes / 1024 / 1024).toFixed(1) + ' MB'
}

function formatLabel(locale, format) {
  if (format === 'pdf') return pick(locale, 'PDF only', '仅 PDF')
  if (format === 'docx') return pick(locale, 'Word only', '仅 Word')
  return 'PDF + Word'
}

function flagsFor(format) {
  if (format === 'pdf') return ['--pdf-only']
  if (format === 'docx') return ['--docx-only']
  return []
}

function outputsLabel(locale, file) {
  if (file.hasPdf && file.hasDocx) return pick(locale, 'PDF + Word ready', 'PDF + Word 已生成')
  if (file.hasPdf) return pick(locale, 'PDF ready', 'PDF 已生成')
  if (file.hasDocx) return pick(locale, 'Word ready', 'Word 已生成')
  return pick(locale, 'not converted yet', '还没有转换')
}

function snapshot(locale) {
  const dir = workspaceDir()
  const files = listMd(dir)
  const names = new Set(files.map((f) => f.name))
  const selected = state.selected !== null && names.has(state.selected)
    ? state.selected
    : (files.length > 0 ? files[0].name : null)
  const collapsed = files.length > COLLAPSED_COUNT && !state.expanded
  const visible = collapsed ? files.slice(0, COLLAPSED_COUNT) : files.slice(0, MAX_LIST)
  const items = visible.map((f) => ({
    title: f.name,
    subtitle: outputsLabel(locale, f),
    trailing: sizeText(f.size),
    action: { id: 'pick', args: { file: f.name } },
  }))
  const toggleLabel = state.expanded
    ? pick(locale, 'Collapse list', '收起文件列表')
    : pick(locale, `Show all ${files.length}`, `展开全部（${files.length}）`)
  return {
    dir,
    count: files.length,
    selected: selected === null ? '—' : selected,
    format: state.format,
    formatText: formatLabel(locale, state.format),
    hint: files.length === 0
      ? pick(locale, 'No .md file in this workspace yet.', '工作区里还没有 md 文件。')
      : pick(locale, 'Tap a file to select it; tap the same file again (within 1.2s) to confirm copying its md link.', '点一下文件选中；再点一下同一个文件（1.2 秒内），会弹出确认框，确认后复制它的 md 链接。'),
    items,
    collapsed,
    toggleLabel,
    done: lastRun === '' ? '—' : lastRun,
  }
}

function publish(listeners, snapshotOf, locale) {
  for (const entry of [...listeners]) {
    try {
      entry.emit(snapshotOf(entry.locale))
    } catch {
      listeners.delete(entry)
    }
  }
}

// ---------------------------------------------------------------- preview

function assetSrc(file) {
  return 'asset:' + file
}

function hashName(name) {
  return createHash('md5').update(name).digest('hex').slice(0, 10)
}

/** Render one PDF page into the package assets dir; returns { ok, file, page, total }. */
function renderPdfPage(pdfPath, mdName, page) {
  try {
    fs.mkdirSync(ASSETS, { recursive: true })
  } catch {
    return { ok: false, detail: 'assets dir' }
  }
  let stamp = '0'
  try { stamp = String(Math.round(fs.statSync(pdfPath).mtimeMs)) } catch { /* keep 0 */ }
  const file = `p-${hashName(mdName + ':' + stamp)}-${page}.png`
  const out = path.join(ASSETS, file)
  const result = spawnSync('python3', [PREVIEW, 'pdf', pdfPath, out, String(page)], { timeout: 15_000, encoding: 'utf8' })
  if (result.error !== undefined || result.status !== 0) {
    return { ok: false, detail: String(result.stderr || result.error?.message || '').trim().slice(-160) }
  }
  const lines = String(result.stdout).trim().split('\n')
  let info
  try {
    info = JSON.parse(lines[lines.length - 1])
  } catch {
    return { ok: false, detail: 'bad preview output' }
  }
  if (!isFile(out)) return { ok: false, detail: 'no image' }
  return { ok: true, file, page: info.page, total: info.total }
}

/** Extract the text of a DOCX; returns { ok, text, truncated }. */
function readDocxText(docxPath) {
  const result = spawnSync('python3', [PREVIEW, 'docx', docxPath], { timeout: 15_000, encoding: 'utf8' })
  if (result.error !== undefined || result.status !== 0) {
    return { ok: false, detail: String(result.stderr || result.error?.message || '').trim().slice(-160) }
  }
  const lines = String(result.stdout).trim().split('\n')
  try {
    const info = JSON.parse(lines[lines.length - 1])
    return { ok: true, text: String(info.text ?? ''), truncated: info.truncated === true }
  } catch {
    return { ok: false, detail: 'bad preview output' }
  }
}

function pdfSnapshot(locale) {
  const p = previews.pdf
  if (p === null) {
    return { caption: pick(locale, 'Nothing to preview yet', '还没有可预览的 PDF'), src: '', page: 0, total: 0 }
  }
  return {
    caption: `${p.name} · ${pick(locale, `page ${p.page} / ${p.total}`, `第 ${p.page} / ${p.total} 页`)}`,
    src: p.src,
    page: p.page,
    total: p.total,
  }
}

function docxSnapshot(locale) {
  const d = previews.docx
  if (d === null) {
    return { caption: pick(locale, 'Nothing to preview yet', '还没有可预览的 Word'), text: '' }
  }
  return {
    caption: `${d.name} · ${pick(locale, 'text preview (layout needs a desktop Word)', '文字预览（排版需要在电脑上用 Word 打开）')}`,
    text: d.text,
  }
}

function stepPage(delta, locale) {
  const p = previews.pdf
  if (p === null) return { toast: pick(locale, 'Nothing to preview', '没有可预览的 PDF') }
  const wanted = p.page + delta
  if (wanted < 1 || wanted > p.total) return { toast: pick(locale, 'No more pages', '没有更多页了') }
  const dir = workspaceDir()
  const pdfPath = path.join(dir, p.name.replace(/\.md$/i, '') + '.pdf')
  const rendered = renderPdfPage(pdfPath, p.name, wanted)
  if (!rendered.ok) return { toast: pick(locale, 'Preview failed', '预览失败') }
  p.src = assetSrc(rendered.file)
  p.page = rendered.page
  p.total = rendered.total
  publish(pdfListeners, pdfSnapshot)
  return {}
}

function previewSelected(locale) {
  const dir = workspaceDir()
  const files = listMd(dir)
  const target = files.find((f) => f.name === state.selected) ?? (files.length > 0 ? files[0] : null)
  if (target === null) return { toast: pick(locale, 'No .md files in the workspace', '工作区里没有 md 文件') }
  const base = path.join(dir, target.name.replace(/\.md$/i, ''))
  const pdfPath = base + '.pdf'
  const docxPath = base + '.docx'
  if (isFile(pdfPath)) {
    const rendered = renderPdfPage(pdfPath, target.name, 1)
    if (!rendered.ok) return { toast: pick(locale, 'Preview failed — check PyMuPDF', '预览失败，请检查 PyMuPDF') }
    previews.pdf = { name: target.name, src: assetSrc(rendered.file), page: rendered.page, total: rendered.total }
    lastPreview.kind = 'pdf'
    lastPreview.name = target.name
    return { open: 'panel:pdfview' }
  }
  if (isFile(docxPath)) {
    const read = readDocxText(docxPath)
    if (!read.ok) return { toast: pick(locale, 'Preview failed — check python-docx', '预览失败，请检查 python-docx') }
    previews.docx = { name: target.name, text: read.text }
    lastPreview.kind = 'docx'
    lastPreview.name = target.name
    return { open: 'panel:docxview' }
  }
  return { toast: pick(locale, 'Not converted yet', '这个文件还没有转换') }
}

// ------------------------------------------------------- conversion

function convertBurst(dir, files, format, signal) {
  return new Promise((resolve) => {
    let settled = false
    let timer = null
    const finish = (value) => {
      if (settled) return
      settled = true
      if (timer !== null) clearTimeout(timer)
      resolve(value)
    }
    if (signal !== undefined && signal !== null && signal.aborted) {
      finish({ ok: false, reason: 'aborted' })
      return
    }
    let child
    try {
      child = spawn('python3', [SCRIPT, ...flagsFor(format), ...files.map((f) => f.name)], { cwd: dir })
    } catch (error) {
      finish({ ok: false, reason: 'spawn', detail: String(error && error.message) })
      return
    }
    timer = setTimeout(() => {
      try { child.kill('SIGKILL') } catch { /* already gone */ }
      finish({ ok: false, reason: 'timeout' })
    }, CONVERT_TIMEOUT_MS)
    if (signal !== undefined && signal !== null) {
      signal.addEventListener('abort', () => {
        try { child.kill('SIGKILL') } catch { /* already gone */ }
        finish({ ok: false, reason: 'aborted' })
      }, { once: true })
    }
    let stderr = ''
    child.stderr.on('data', (chunk) => {
      stderr = (stderr + String(chunk)).slice(-2000)
    })
    child.stdout.resume()
    child.on('error', (error) => finish({ ok: false, reason: 'spawn', detail: error.message }))
    child.on('close', (code) => finish({ ok: code === 0, reason: code === 0 ? 'ok' : 'exit', code, detail: stderr.trim().split('\n').slice(-1)[0] || '' }))
  })
}

async function convertFiles(files, dir, locale, signal) {
  if (files.length === 0) {
    return { toast: pick(locale, 'No .md files in the workspace', '工作区里没有 md 文件') }
  }
  const result = await convertBurst(dir, files, state.format, signal)
  if (!result.ok) {
    if (result.reason === 'aborted') return { toast: pick(locale, 'Conversion cancelled', '已取消转换') }
    return { toast: pick(locale, 'Conversion failed — check python3', '转换失败，请检查 python3') }
  }
  lastRun = pick(locale, `converted ${files.length}`, `已转换 ${files.length} 份`)
  publish(mdListeners, snapshot)
  const label = formatLabel(locale, state.format)
  return { toast: pick(locale, `Done: ${label}`, `已完成：${label}`) }
}

async function convertSelected(locale, signal) {
  const dir = workspaceDir()
  const files = listMd(dir)
  if (files.length === 0) return { toast: pick(locale, 'No .md files in the workspace', '工作区里没有 md 文件') }
  const target = files.find((f) => f.name === state.selected) ?? files[0]
  if (state.selected !== target.name) state.selected = target.name
  return convertFiles([target], dir, locale, signal)
}

async function convertAll(locale, signal) {
  const dir = workspaceDir()
  const files = listMd(dir)
  if (files.length === 0) return { toast: pick(locale, 'No .md files in the workspace', '工作区里没有 md 文件') }
  return convertFiles(files, dir, locale, signal)
}

// ---------------------------------------------------------------- views

const mdListeners = new Set()

// ---------------------------------------------------------------- share

function selectedMd() {
  const dir = workspaceDir()
  const files = listMd(dir)
  const target = files.find((f) => f.name === state.selected) ?? (files.length > 0 ? files[0] : null)
  if (target === null) return null
  return { name: target.name, path: path.join(dir, target.name) }
}

function shareFile() {
  const current = previews[lastPreview.kind]
  if (current === null) return null
  const ext = lastPreview.kind === 'pdf' ? '.pdf' : '.docx'
  const dir = workspaceDir()
  const file = current.name.replace(/\.md$/i, '') + ext
  return { kind: lastPreview.kind, md: current.name, file, path: path.join(dir, file) }
}

function shareSnapshot(locale) {
  const target = shareFile()
  if (target === null) {
    return { name: '—', kindText: '—', path: '—', hint: pick(locale, 'Nothing to share yet', '还没有可分享的文件') }
  }
  return {
    name: target.file,
    kindText: lastPreview.kind === 'pdf' ? 'PDF' : 'Word',
    path: target.path,
    hint: pick(locale, 'The app share sheet opens from a delivered file card: put the request in the composer and send it, then share the file card.', 'App 的分享面板从「交付文件」卡片打开：点「交付到对话」把请求放进输入框，发送后文件会作为交付卡片出现，点它的菜单即可分享。'),
  }
}

function shareView(locale) {
  return {
    v: 2,
    type: 'stack',
    title: pick(locale, 'Share', '分享'),
    children: [
      { type: 'text', text: { $: 'data.name' }, style: { weight: 'bold' } },
      {
        type: 'keyValue',
        items: [
          [pick(locale, 'Kind', '类型'), { $: 'data.kindText' }],
          [pick(locale, 'Location', '位置'), { $: 'data.path' }],
        ],
      },
      { type: 'text', text: { $: 'data.hint' }, tone: 'muted' },
      {
        type: 'actions',
        items: [
          { label: pick(locale, 'Deliver to chat', '交付到对话'), action: 'deliver', style: 'primary' },
          { label: pick(locale, 'Copy path', '复制路径'), action: 'copyPath' },
          { label: pick(locale, 'Back', '返回'), action: 'back' },
        ],
      },
    ],
  }
}


function panelView(locale) {
  const pending = state.pendingCopy
  return {
    type: 'stack',
    title: pick(locale, 'Markdown → PDF / Word', 'md 转 PDF/Word'),
    children: [
      { type: 'text', text: { $: 'data.hint' }, tone: 'muted' },
      ...(pending === null
        ? []
        : [
            {
              type: 'callout',
              text: pick(locale, `Copy the md link of 「${pending}」?`, `确认复制「${pending}」的 md 链接吗？`),
              tone: 'info',
            },
            {
              type: 'confirm',
              id: 'copyConfirm',
              confirmLabel: pick(locale, 'Copy', '确认复制'),
              cancelLabel: pick(locale, 'Cancel', '取消'),
            },
          ]),
      {
        type: 'keyValue',
        items: [
          [pick(locale, 'Workspace', '工作区'), { $: 'data.dir' }],
          [pick(locale, 'md files', 'md 文件'), { $: 'data.count' }],
          [pick(locale, 'Selected', '已选文件'), { $: 'data.selected' }],
          [pick(locale, 'Format', '输出格式'), { $: 'data.formatText' }],
          [pick(locale, 'Last run', '上次转换'), { $: 'data.done' }],
        ],
      },
      {
        type: 'options',
        id: 'format',
        selected: { $: 'data.format' },
        options: [
          { label: pick(locale, 'PDF only', '仅 PDF'), value: 'pdf' },
          { label: pick(locale, 'Word only', '仅 Word'), value: 'docx' },
          { label: 'PDF + Word', value: 'both' },
        ],
      },
      ...(snapshot(locale).count > COLLAPSED_COUNT
        ? [{ type: 'actions', items: [{ label: { $: 'data.toggleLabel' }, action: 'toggle' }] }]
        : []),
      { type: 'list', items: { $: 'data.items' } },
      {
        type: 'actions',
        items: [
          { label: pick(locale, 'Convert selected', '转换所选'), action: 'convertSelected', style: 'primary' },
          { label: pick(locale, 'Preview', '查看所选'), action: 'preview' },
          { label: pick(locale, 'Copy link', '复制链接'), action: 'copyLink' },
          { label: pick(locale, 'Convert all', '全部转换'), action: 'convertAll' },
        ],
      },
    ],
  }
}

function shareRow(locale) {
  return {
    type: 'stack',
    style: { align: 'end' },
    children: [
      { type: 'actions', items: [{ label: pick(locale, 'Share', '分享'), action: 'share' }] },
    ],
  }
}

function pdfView(locale) {
  return {
    v: 2,
    type: 'stack',
    title: pick(locale, 'PDF preview', 'PDF 预览'),
    children: [
      shareRow(locale),
      { type: 'text', text: { $: 'data.caption' }, tone: 'muted' },
      { type: 'image', src: { $: 'data.src' }, alt: pick(locale, 'PDF page', 'PDF 页面') },
      {
        type: 'actions',
        items: [
          { label: pick(locale, 'Previous', '上一页'), action: 'prev' },
          { label: pick(locale, 'Next', '下一页'), action: 'next' },
          { label: pick(locale, 'Back', '返回列表'), action: 'back' },
        ],
      },
    ],
  }
}

function docxView(locale) {
  return {
    v: 2,
    type: 'stack',
    title: pick(locale, 'Word preview', 'Word 预览'),
    children: [
      shareRow(locale),
      { type: 'text', text: { $: 'data.caption' }, tone: 'muted' },
      { type: 'text', text: { $: 'data.text' } },
      {
        type: 'actions',
        items: [{ label: pick(locale, 'Back', '返回列表'), action: 'back' }],
      },
    ],
  }
}

function subscribe(listeners, snapshotOf) {
  return (scope, emit, caps) => {
    const entry = { emit, locale: caps.locale }
    listeners.add(entry)
    emit(snapshotOf(caps.locale))
    return () => listeners.delete(entry)
  }
}

function eventFile(event) {
  const value = event && event.value
  if (value === undefined || value === null) return ''
  if (typeof value === 'string') return value
  if (typeof value.file === 'string') return value.file
  if (typeof value.value === 'string') return value.value
  return ''
}

function eventFormat(event) {
  const value = event && event.value
  if (typeof value === 'string') return value
  if (value !== null && typeof value === 'object' && typeof value.value === 'string') return value.value
  return ''
}

export function apply(ctx) {
  ctx.inject(['dshGo'], (ctx) => {
    ctx.dshGo.on('convert', () => ({ open: 'panel:mdconvert' }))

    // Long-press an assistant reply -> this item copies the selected md link.
    ctx.dshGo.on('copyLinkMenu', (scope, event) => {
      const target = selectedMd()
      if (target === null) return { toast: pick(event.locale, 'No .md file in the workspace', '工作区里没有 md 文件') }
      return { copy: target.path, toast: pick(event.locale, 'Link copied', '已复制 md 链接') }
    })

    ctx.dshGo.panel('mdconvert', {
      view: (scope, caps) => panelView(caps.locale),
      data: subscribe(mdListeners, snapshot),
      actions: {
        pick: (scope, event) => {
          const file = eventFile(event)
          if (file === '') return { toast: pick(event.locale, 'Tap a file first', '请先点一个文件') }
          const now = Date.now()
          const again = lastPick.name === file && now - lastPick.at <= 1200
          const hadPending = state.pendingCopy !== null
          lastPick = { name: file, at: now }
          state.selected = file
          if (again) {
            state.pendingCopy = file
            return { refresh: true }
          }
          state.pendingCopy = null
          return hadPending ? { patch: { selected: file }, refresh: true } : { patch: { selected: file } }
        },
        copyConfirm: (scope, event) => {
          const value = event && event.value
          const confirmed = value !== null && typeof value === 'object' && value.confirmed === true
          const target = state.pendingCopy
          state.pendingCopy = null
          if (!confirmed) return { toast: pick(event.locale, 'Copy cancelled', '已取消复制'), refresh: true }
          if (target === null) return { toast: pick(event.locale, 'Nothing to copy', '没有可复制的文件'), refresh: true }
          return {
            copy: path.join(workspaceDir(), target),
            toast: pick(event.locale, 'Link copied', '已复制 md 链接'),
            refresh: true,
          }
        },
        copyLink: (scope, event) => {
          const target = selectedMd()
          if (target === null) return { toast: pick(event.locale, 'No .md file selected', '还没有选中 md 文件') }
          return { copy: target.path, toast: pick(event.locale, 'Link copied', '已复制 md 链接') }
        },
        format: (scope, event) => {
          const value = eventFormat(event)
          if (!FORMATS.includes(value)) return {}
          state.format = value
          return { patch: { format: value, formatText: formatLabel(event.locale, value) } }
        },
        preview: (scope, event) => previewSelected(event.locale),
        convertSelected: (scope, event) => ({
          pending: { label: pick(event.locale, 'Converting', '正在转换'), timeoutMs: CONVERT_TIMEOUT_MS + 3000 },
          result: (signal) => convertSelected(event.locale, signal),
        }),
        convertAll: (scope, event) => ({
          pending: { label: pick(event.locale, 'Converting', '正在转换'), timeoutMs: CONVERT_TIMEOUT_MS + 3000 },
          result: (signal) => convertAll(event.locale, signal),
        }),
        toggle: (scope, event) => {
          state.expanded = !state.expanded
          const snap = snapshot(event.locale)
          return { patch: { items: snap.items, toggleLabel: snap.toggleLabel, collapsed: snap.collapsed } }
        },
        refresh: () => ({ refresh: true }),
      },
    })

    ctx.dshGo.panel('pdfview', {
      view: (scope, caps) => pdfView(caps.locale),
      data: subscribe(pdfListeners, pdfSnapshot),
      actions: {
        prev: (scope, event) => stepPage(-1, event.locale),
        next: (scope, event) => stepPage(1, event.locale),
        share: () => ({ open: 'panel:share' }),
        back: () => ({ open: 'panel:mdconvert' }),
      },
    })

    ctx.dshGo.panel('docxview', {
      view: (scope, caps) => docxView(caps.locale),
      data: subscribe(docxListeners, docxSnapshot),
      actions: {
        share: () => ({ open: 'panel:share' }),
        back: () => ({ open: 'panel:mdconvert' }),
      },
    })

    ctx.dshGo.panel('share', {
      view: (scope, caps) => shareView(caps.locale),
      data: subscribe(shareListeners, shareSnapshot),
      actions: {
        deliver: (scope, event) => {
          const target = shareFile()
          if (target === null) return { toast: pick(event.locale, 'Nothing to share yet', '还没有可分享的文件') }
          return {
            insert: pick(
              event.locale,
              `Deliver 「${target.file}」 from the workspace to me — I want to share this file.`,
              `把工作区里的「${target.file}」交付给我，我要分享这个文件。`,
            ),
            toast: pick(event.locale, 'Request in the composer — send it, then share the file card', '已放进输入框，发送后点文件卡片即可分享'),
          }
        },
        copyPath: (scope, event) => {
          const target = shareFile()
          if (target === null) return { toast: pick(event.locale, 'Nothing to share yet', '还没有可分享的文件') }
          return { copy: target.path, toast: pick(event.locale, 'Path copied', '已复制文件路径') }
        },
        back: () => ({ open: lastPreview.kind === 'pdf' ? 'panel:pdfview' : 'panel:docxview' }),
      },
    })
  })
}
