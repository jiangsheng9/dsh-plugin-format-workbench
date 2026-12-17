// 格式排版工作台 · DeepSeek Harness 插件：Host 半边
// 1. /tanming-format/            工作台静态页面（web/index.html + 资源）
// 2. /tanming-format/api/*        报告格式识别 / 套用 / 校验接口
//    —— 底层调用 report-format 引擎（scripts/ 内的 Python 脚本，仅依赖 lxml）
//
// 引擎原样取自探明平台的 report-format skill，命令行契约：
//   extract_format.py <src.docx> -o spec.json [--kind document|template]
//   apply_format.py   <target.docx> --spec spec.json [开关...] -o out.docx
//   verify_format.py  <out.docx> --spec spec.json --json out.json [开关...]
//
// DSH 内置 Python 没有 pywin32，因此套用阶段固定加 --no-refresh-fields：
// 关闭 COM 刷新、仍会置 updateFields，由 Word/WPS 打开文档时自动刷新目录。
import { execFile } from 'node:child_process'
import { createReadStream, existsSync, mkdirSync, readFileSync, readdirSync, rmSync, statSync, writeFileSync } from 'node:fs'
import { randomBytes } from 'node:crypto'
import { homedir } from 'node:os'
import { basename, extname, join, normalize, sep } from 'node:path'
import { fileURLToPath } from 'node:url'

const ROOT = fileURLToPath(new URL('..', import.meta.url))
const SCRIPTS = join(ROOT, 'scripts')
const WEB = join(ROOT, 'web')
const BASE = '/tanming-format'

const MAX_UPLOAD = 200 * 1024 * 1024 // 200MB，与探明一致
const MAX_JSON = 8 * 1024 * 1024 // spec.json 可能很大
const TTL_MS = 60 * 60 * 1000 // 上传/产出的临时文件保留 1 小时

const MIME = {
  '.html': 'text/html; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.svg': 'image/svg+xml',
  '.json': 'application/json; charset=utf-8',
  '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  '.doc': 'application/msword',
}

export const name = 'format-workbench'
export const inject = ['webServer']

// ---------- Python 解释器解析 ----------
// 优先内置 Python（自带 lxml），其次显式环境变量，最后 PATH 里的 python/python3。
function pythonCandidates() {
  const list = []
  if (process.env.DSH_PYTHON) list.push(process.env.DSH_PYTHON)
  if (process.env.TANMING_PYTHON) list.push(process.env.TANMING_PYTHON)
  const runtimes = join(homedir(), '.dsh', 'dsh-runtimes')
  try {
    for (const rt of readdirSync(runtimes)) {
      list.push(join(runtimes, rt, 'dependencies', 'python', process.platform === 'win32' ? 'python.exe' : join('bin', 'python3')))
    }
  } catch {}
  list.push(process.platform === 'win32' ? 'python' : 'python3')
  return list
}

function findPython() {
  for (const p of pythonCandidates()) {
    if (!p) continue
    const isPath = p.includes(sep) || p.includes('/')
    if (isPath) {
      if (existsSync(p)) return p
    } else {
      // 纯命令名（python/python3）：信任 PATH，找不到会在 exec 时报错
      return p
    }
  }
  return process.platform === 'win32' ? 'python' : 'python3'
}

function runPython(args, { timeout = 480000 } = {}) {
  return new Promise((resolve) => {
    execFile(
      findPython(),
      args,
      {
        cwd: SCRIPTS,
        timeout,
        maxBuffer: 32 * 1024 * 1024,
        windowsHide: true,
        env: { ...process.env, PYTHONIOENCODING: 'utf-8', PYTHONUTF8: '1' },
      },
      (error, stdout, stderr) => {
        resolve({ code: error ? error.code : 0, error, stdout: String(stdout || ''), stderr: String(stderr || '') })
      },
    )
  })
}

// ---------- 临时文件 ----------
const TMP = join(homedir(), '.dsh', 'format-workbench-tmp')
mkdirSync(TMP, { recursive: true })

function newId() {
  return randomBytes(8).toString('hex')
}

function idDir(id) {
  return join(TMP, id)
}

function branchDir(id, branch) {
  return join(TMP, id, branch)
}

function ensureDir(dir) {
  mkdirSync(dir, { recursive: true })
  return dir
}

function clearDir(dir) {
  ensureDir(dir)
  for (const f of readdirSync(dir)) rmSync(join(dir, f), { recursive: true, force: true })
  return dir
}

// 上传文件、引擎中间文件、产出文件分目录存放。
// 旧实现把 spec.json / spec-apply.json / verify.json 都塞进同一个 id 目录，
// 再用“目录里恰好一个文件”定位上传/结果，导致：校验后下载 404、再次提取/套用/校验
// 全部报“没有收到文档”、结构对比 before 丢失。这里从根上拆开。
function safeIn(id, branch) {
  if (!/^[a-f0-9]{16}$/u.test(id)) return null
  const dir = branchDir(id, branch)
  try {
    const entries = readdirSync(dir)
    if (entries.length !== 1) return null
    const file = join(dir, entries[0])
    return statSync(file).isFile() ? { file, name: entries[0] } : null
  } catch {
    return null
  }
}

function safeLegacy(id) {
  if (!/^[a-f0-9]{16}$/u.test(id)) return null
  const dir = idDir(id)
  try {
    const entries = readdirSync(dir)
    if (entries.length !== 1) return null
    const file = join(dir, entries[0])
    return statSync(file).isFile() ? { file, name: entries[0] } : null
  } catch {
    return null
  }
}

function safeUpload(id) {
  return safeIn(id, 'upload') || safeLegacy(id)
}

function safeOutput(id) {
  return safeIn(id, 'output') || safeLegacy(id)
}

function workDir(id) {
  return ensureDir(branchDir(id, 'work'))
}

function writeUpload(id, name, buffer) {
  const dir = clearDir(branchDir(id, 'upload'))
  const file = join(dir, name)
  writeFileSync(file, buffer)
  return file
}

function writeOutput(id, name, buffer) {
  const dir = clearDir(branchDir(id, 'output'))
  const file = join(dir, name)
  writeFileSync(file, buffer)
  return file
}

function newestMtime(path) {
  let newest = 0
  try {
    const st = statSync(path)
    newest = st.mtimeMs
    if (st.isDirectory()) {
      for (const entry of readdirSync(path)) {
        newest = Math.max(newest, newestMtime(join(path, entry)))
      }
    }
  } catch {}
  return newest
}

// 惰性清理：每次请求顺手删掉过期目录（保持简单，不引入定时器）
let lastSweep = 0
function sweep() {
  const now = Date.now()
  if (now - lastSweep < 5 * 60 * 1000) return
  lastSweep = now
  try {
    for (const entry of readdirSync(TMP)) {
      const p = join(TMP, entry)
      try {
        if (statSync(p).isDirectory() && now - newestMtime(p) > TTL_MS) {
          rmSync(p, { recursive: true, force: true })
        }
      } catch {}
    }
  } catch {}
}

// ---------- HTTP 小工具 ----------
function json(res, status, body) {
  res.statusCode = status
  res.setHeader('content-type', 'application/json; charset=utf-8')
  res.setHeader('cache-control', 'no-store')
  res.end(JSON.stringify(body))
}

function notFound(res) {
  res.statusCode = 404
  res.setHeader('content-type', 'text/plain; charset=utf-8')
  res.end('not found')
}

function readBuffer(req, limit) {
  return new Promise((resolve, reject) => {
    const chunks = []
    let size = 0
    req.on('data', (c) => {
      size += c.length
      if (size > limit) {
        reject(Object.assign(new Error('内容太大'), { status: 413 }))
        req.destroy()
        return
      }
      chunks.push(c)
    })
    req.on('end', () => resolve(Buffer.concat(chunks)))
    req.on('error', reject)
  })
}

async function readJson(req) {
  const raw = await readBuffer(req, MAX_JSON)
  if (!raw.length) return {}
  try {
    return JSON.parse(raw.toString('utf8'))
  } catch {
    throw Object.assign(new Error('请求不是有效的 JSON'), { status: 400 })
  }
}

function sendFile(req, res, file, type) {
  res.setHeader('content-type', type)
  res.setHeader('cache-control', 'no-cache')
  res.setHeader('x-content-type-options', 'nosniff')
  const info = statSync(file)
  res.setHeader('content-length', info.size)
  if (req.method === 'HEAD') return res.end()
  createReadStream(file).pipe(res)
}

function downloadName(id, fallback) {
  const f = safeOutput(id)
  return f ? f.name : fallback
}

// ---------- 业务：识别 / 套用 / 校验 ----------
function readSpecArg(body) {
  const spec = body && typeof body.spec === 'object' && body.spec !== null ? body.spec : null
  if (!spec) return null
  return JSON.stringify(spec)
}

function normalizeOptions(body = {}) {
  const o = body.options || body
  return {
    scope: o.scope === 'from-toc' || o.scope === 'after-toc' ? o.scope : 'all',
    tocStyle: (o.tocStyle === 'body-like' || o.tocStyle === 'keep') ? o.tocStyle : 'template',
    numberHeadings: o.numberHeadings !== false,
    numberCaptions: o.numberCaptions !== false,
    captionStyle: o.captionStyle === 'keep' ? 'keep' : 'center-bold',
    bodyAlign: o.bodyAlign === '' ? '' : (o.bodyAlign || 'both'),
    pageNumberFromBody: o.pageNumberFromBody !== false,
    enFont: typeof o.enFont === 'string' && o.enFont.trim() ? o.enFont.trim() : 'Times New Roman',
    coverMode: o.coverMode === 'template' ? 'template' : 'preserve',
    captureCoverStyles: o.captureCoverStyles !== false,
    applyPageSetup: o.applyPageSetup !== false,
    applyHeaderFooter: o.applyHeaderFooter !== false,
    applyTableFormat: o.applyTableFormat !== false,
    tableStyle: ['template', 'three-line', 'keep'].includes(o.tableStyle) ? o.tableStyle : 'template',
    headerOddText: typeof o.headerOddText === 'string' && o.headerOddText.length ? o.headerOddText : null,
    headerEvenText: typeof o.headerEvenText === 'string' && o.headerEvenText.length ? o.headerEvenText : null,
    captionChapter: o.captionChapter === 'literal' ? 'literal' : 'auto',
  }
}

function rawDetail(r) {
  return String(r?.stderr || r?.stdout || '').trim()
}

function friendlyError(text) {
  const t = String(text || '')
  if (/BadZipFile|not a zip file|File is not a zip/i.test(t)) {
    return '文件不是有效的 .docx（可能已损坏、加密，或只是改了扩展名）'
  }
  if (/No module named ['"]?(lxml)/i.test(t)) {
    return '运行环境缺少 lxml，格式识别/排版引擎无法运行'
  }
  if (/No module named ['"]?(win32com|pythoncom)|pywin32/i.test(t)) {
    return '当前环境没有 Office/WPS 自动化组件，.doc 等旧格式请先用 Word/WPS 另存为 .docx'
  }
  if (/规范里没有任何可套用的角色/.test(t)) {
    return '格式档案为空（没有可用角色）。请先提取格式或载入预设后再套用'
  }
  if (/Unexpected UTF-8 BOM/i.test(t)) {
    return '规范 JSON 带有 BOM，无法解析；请用 UTF-8（无 BOM）保存'
  }
  if (/Must provide --spec or --source|必须提供 --spec/.test(t)) {
    return '缺少格式规范（spec），请先提取格式或载入预设'
  }
  const lines = t.split(/\r?\n/).map((x) => x.trim()).filter(Boolean)
  const last = lines[lines.length - 1] || '未知错误'
  return last.length > 300 ? `${last.slice(0, 300)}…` : last
}

function engineFailure(prefix, r) {
  const detail = rawDetail(r)
  const msg = friendlyError(detail)
  return { ok: false, error: `${prefix}${msg ? `：${msg}` : ''}` }
}

// ---------- 路由 ----------
async function route(ctx, req, res) {
  const url = new URL(req.url || '/', 'http://local')
  const path = decodeURIComponent(url.pathname.slice(BASE.length)) || '/'
  const method = req.method || 'GET'

  if (path === '/api/upload' && method === 'POST') {
    const name = (url.searchParams.get('name') || 'upload.docx').replace(/[\\/:*?"<>|]/g, '_').slice(0, 120)
    const buffer = await readBuffer(req, MAX_UPLOAD)
    const id = newId()
    writeUpload(id, name, buffer)
    sweep()
    return json(res, 200, { ok: true, id, name, size: buffer.length })
  }

  if (path === '/api/extract' && method === 'POST') {
    const body = await readJson(req)
    const id = String(body.id || '')
    const kind = body.kind === 'template' ? 'template' : 'document'
    const src = safeUpload(id)
    if (!src) return json(res, 400, { ok: false, error: '没有收到范本文件，请重新上传' })
    const outPath = join(workDir(id), 'spec.json')
    const args = [join(SCRIPTS, 'extract_format.py'), src.file, '-o', outPath]
    if (kind === 'template') args.push('--kind', 'template')
    if (body.useSupplements === false) args.push('--no-supplements')
    const r = await runPython(args, { timeout: 120000 })
    sweep()
    if (r.error || !existsSync(outPath)) {
      return json(res, 500, engineFailure('识别失败', r))
    }
    const spec = JSON.parse(readFileSync(outPath, 'utf-8'))
    return json(res, 200, { ok: true, spec, kind })
  }

  if (path === '/api/apply' && method === 'POST') {
    const body = await readJson(req)
    const id = String(body.id || '')
    const specRaw = readSpecArg(body)
    const target = safeUpload(id)
    if (!target) return json(res, 400, { ok: false, error: '没有收到待排版文档，请重新上传' })
    const o = normalizeOptions(body)
    const work = workDir(id)
    const specPath = join(work, 'spec-apply.json')
    if (specRaw) writeFileSync(specPath, specRaw, 'utf-8')
    const outName = `排版后_${target.name}`
    const out = join(work, 'formatted.docx')
    const args = [join(SCRIPTS, 'apply_format.py'), target.file]
    if (specRaw) args.push('--spec', specPath)
    if (o.scope) args.push('--scope', o.scope)
    if (o.numberHeadings) args.push('--number-headings')
    if (o.numberCaptions) args.push('--number-captions')
    args.push('--toc-style', o.tocStyle)
    if (o.pageNumberFromBody) args.push('--page-number-from-body')
    if (o.bodyAlign) args.push('--body-align', o.bodyAlign)
    args.push('--caption-style', o.captionStyle)
    args.push('--en-font', o.enFont)
    args.push('--caption-chapter', o.captionChapter)
    args.push('--cover-mode', o.coverMode)
    if (!o.captureCoverStyles) args.push('--no-cover-styles')
    if (!o.applyPageSetup) args.push('--no-apply-page-setup')
    if (!o.applyHeaderFooter) args.push('--no-apply-header-footer')
    if (!o.applyTableFormat) args.push('--no-apply-table-format')
    args.push('--table-style', o.tableStyle)
    if (o.headerOddText !== null) args.push('--header-odd-text', o.headerOddText)
    if (o.headerEvenText !== null) args.push('--header-even-text', o.headerEvenText)
    args.push('--no-refresh-fields')
    args.push('-o', out)
    const r = await runPython(args, { timeout: 480000 })
    sweep()
    if (r.error || !existsSync(out)) {
      return json(res, 500, engineFailure('套用失败', r))
    }
    // 产出写到独立 id，便于下载并避免被下一次 apply 覆盖
    const outputId = newId()
    writeOutput(outputId, outName, readFileSync(out))
    const note = o.tocStyle === 'keep'
      ? '目录格式原样保留；目录域已标记刷新（用 Word/WPS 打开时自动更新页码）'
      : (o.tocStyle === 'body-like'
        ? '目录样式已按规范对齐正文；目录域已标记刷新'
        : '目录样式已按模板分级格式套用；目录域已标记刷新')
    const logLines = String(r.stdout || '').split(/\r?\n/).map((x) => x.trim()).filter(Boolean)
    const warnings = []
    for (const line of logLines) {
      if (line.startsWith('！')) warnings.push(line.replace(/^！\s*/, ''))
      else if (/^(页眉页脚：|封面：|表格级格式：)/.test(line)) warnings.push(line)
    }
    return json(res, 200, { ok: true, outputId, name: outName, note, warnings })
  }

  if (path === '/api/verify' && method === 'POST') {
    const body = await readJson(req)
    const id = String(body.id || '')
    const specRaw = readSpecArg(body)
    const doc = safeOutput(id)
    if (!doc) return json(res, 400, { ok: false, error: '没有收到要校验的文档' })
    if (!specRaw) return json(res, 400, { ok: false, error: '缺少格式规范（spec）' })
    const o = normalizeOptions(body)
    const work = workDir(id)
    const specPath = join(work, 'spec-verify.json')
    writeFileSync(specPath, specRaw, 'utf-8')
    const jsonOut = join(work, 'verify.json')
    const args = [join(SCRIPTS, 'verify_format.py'), doc.file, '--spec', specPath, '--json', jsonOut]
    args.push('--caption-style', o.captionStyle)
    args.push('--body-align', o.bodyAlign)
    args.push('--en-font', o.enFont)
    args.push('--scope', o.scope)
    args.push('--cover-mode', o.coverMode)
    args.push('--caption-chapter', o.captionChapter)
    args.push('--toc-style', o.tocStyle)
    const beforeId = String(body.beforeId || '')
    const before = safeUpload(beforeId)
    if (before) args.push('--before', before.file)
    if (o.tocStyle === 'keep') args.push('--skip-roles', '目录条目,目录标题')
    const skipParts = []
    if (!o.applyPageSetup) skipParts.push('page_setup')
    if (!o.applyHeaderFooter || o.headerOddText !== null || o.headerEvenText !== null) skipParts.push('header_footer')
    if (!o.applyTableFormat || o.tableStyle !== 'template') skipParts.push('tables')
    if (skipParts.length) args.push('--skip-parts', skipParts.join(','))
    const skipNumbering = []
    if (!o.numberHeadings) skipNumbering.push('headings')
    if (!o.numberCaptions) skipNumbering.push('captions')
    if (skipNumbering.length) args.push('--skip-numbering', skipNumbering.join(','))
    const r = await runPython(args, { timeout: 120000 })
    sweep()
    if (r.error && !existsSync(jsonOut)) {
      return json(res, 500, engineFailure('校验失败', r))
    }
    let data = null
    if (existsSync(jsonOut)) {
      try { data = JSON.parse(readFileSync(jsonOut, 'utf-8')) } catch {}
    }
    return json(res, 200, { ok: true, data })
  }

  if (path.startsWith('/api/download/') && (method === 'GET' || method === 'HEAD')) {
    const id = path.slice('/api/download/'.length)
    const f = safeOutput(id)
    if (!f) return notFound(res)
    const ext = extname(f.name).toLowerCase()
    res.setHeader('content-disposition', `attachment; filename*=UTF-8''${encodeURIComponent(f.name)}`)
    return sendFile(req, res, f.file, MIME[ext] || 'application/octet-stream')
  }

  // 静态页面与资源
  if (method === 'GET' || method === 'HEAD') {
    const rel = path === '/' ? 'index.html' : path.slice(1)
    const file = normalize(join(WEB, rel))
    if (!file.startsWith(WEB + sep)) return notFound(res)
    if (!existsSync(file) || !statSync(file).isFile()) return notFound(res)
    const ext = extname(file).toLowerCase()
    return sendFile(req, res, file, MIME[ext] || 'application/octet-stream')
  }

  notFound(res)
}

export function apply(ctx) {
  ctx.effect(() =>
    ctx.webServer.register({
      kind: 'prefix',
      path: BASE,
      auth: 'required',
      async handler(req, res) {
        try {
          await route(ctx, req, res)
        } catch (err) {
          if (res.headersSent) return res.end()
          json(res, err.status || 500, { ok: false, error: err.message || String(err) })
        }
      },
    }),
  )
}
