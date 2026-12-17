// 格式排版工作台 · 前端逻辑
(() => {
  'use strict'

  const $ = (sel, root) => (root || document).querySelector(sel)
  const BASE = '/tanming-format'

  // ---------- 主题 / 语言同步 ----------
  window.addEventListener('message', (e) => {
    if (e.origin !== location.origin) return
    const m = e.data
    if (m && m.type === 'format-workbench:scheme' && m.scheme) {
      document.documentElement.setAttribute('data-theme', m.scheme === 'dark' ? 'dark' : 'light')
    }
    if (m && m.type === 'format-workbench:locale') {
      state.lang = m.lang || 'zh'
    }
  })

  // ---------- 常量 ----------
  const ROLES = ['封面标题', '封面副标题', '一级标题', '二级标题', '三级标题', '四级标题',
    '正文', '列表项', '公式', '图题注', '表题注', '照片题注', '目录标题', '目录条目',
    '图清单标题', '图清单条目', '表清单标题', '表清单条目', '附件标题', '附录标题', '表格文字']
  const ALIGN_MAP = { both: '两端对齐', left: '左对齐', center: '居中', right: '右对齐' }
  const ALIGN_REV = { '两端对齐': 'both', '左对齐': 'left', '居中': 'center', '右对齐': 'right' }
  const LINE_RULE_MAP = { auto: '倍数', exact: '固定值(磅)', atLeast: '最小值(磅)' }
  const LINE_RULE_REV = { '倍数': 'auto', '固定值(磅)': 'exact', '最小值(磅)': 'atLeast' }

  // 常用地质报告格式预设：[角色, 中文字体, 字号pt, 加粗, 对齐, 行距类型, 行距值, 段前pt, 段后pt, 首行缩进字符]
  const PRESET = [
    ['封面标题', '方正小标宋简体', 22, true, 'center', 'auto', 1.5, 0, 0, 0],
    ['封面副标题', '楷体', 16, false, 'center', 'auto', 1.5, 0, 0, 0],
    ['一级标题', '黑体', 16, true, 'center', 'auto', 1.5, 8, 8, 0],
    ['二级标题', '黑体', 15, true, 'both', 'auto', 1.5, 5, 5, 0],
    ['三级标题', '楷体', 14, true, 'both', 'auto', 1.5, 0, 0, 1],
    ['四级标题', '楷体', 14, false, 'both', 'auto', 1.5, 0, 0, 1],
    ['正文', '仿宋', 14, false, 'both', 'auto', 1.5, 0, 0, 2],
    ['列表项', '仿宋', 14, false, 'left', 'auto', 1.5, 0, 0, 2],
    ['图题注', '仿宋', 12, true, 'center', 'auto', 1.0, 0, 0, 0],
    ['表题注', '仿宋', 12, true, 'center', 'auto', 1.0, 0, 0, 0],
    ['照片题注', '仿宋', 12, true, 'center', 'auto', 1.0, 0, 0, 0],
    ['目录标题', '仿宋', 14, true, 'center', 'auto', 1.5, 0, 0, 0],
    ['目录条目', '仿宋', 14, false, 'left', 'auto', 1.5, 0, 0, 0],
    ['表格文字', '仿宋', 12, false, 'center', 'auto', 1.0, 0, 0, 0],
    ['公式', '宋体', 10.5, false, 'left', 'auto', 1.0, 0, 0, 0],
    ['图清单标题', '黑体', 16, true, 'center', 'auto', 1.0, 0, 0, 0],
    ['图清单条目', '宋体', 12, false, 'left', 'exact', 20, 0, 0, 0],
    ['表清单标题', '黑体', 16, true, 'center', 'auto', 1.0, 0, 0, 0],
    ['表清单条目', '宋体', 12, false, 'left', 'exact', 20, 0, 0, 0],
    ['附件标题', '黑体', 16, true, 'left', 'auto', 1.0, 0, 0, 0],
    ['附录标题', '黑体', 16, true, 'left', 'auto', 1.0, 0, 0, 0],
  ]

  function makeRole(role, arr) {
    const [, cn_font, size_pt, bold, align, line_rule, line_value, space_before_pt, space_after_pt, first_line_indent_chars] = arr
    return {
      role,
      n: 1,
      cn_font,
      en_font: 'Times New Roman',
      size_pt,
      size_cn: '',
      bold,
      italic: false,
      align,
      line_rule,
      line_value,
      space_before_pt,
      space_after_pt,
      first_line_indent_chars,
      first_line_indent_pt: null,
      hanging_indent_chars: 0,
      left_indent_chars: 0,
      outline_level: null,
      style_name: '',
    }
  }

  function presetSpec() {
    const roles = {}
    for (const p of PRESET) roles[p[0]] = makeRole(p[0], p)
    return { schema: 1, skill: 'report-format', source: { kind: 'custom', name: '自定义格式要求' }, roles }
  }

  // ---------- 状态 ----------
  const state = {
    lang: 'zh',
    mode: 'template', // template | custom | scheme
    sample: null, // {id, name, size}
    sampleBusy: false,
    extracting: false,
    spec: null,
    specSource: '', // 格式来源说明
    target: null, // {id, name, size}
    targetBusy: false,
    options: {
      scope: 'all', tocStyle: 'template', numberHeadings: true, numberCaptions: true,
      bodyAlign: 'both', pageNumberFromBody: true,
      coverMode: 'preserve', captureCoverStyles: true,
      applyPageSetup: true, applyHeaderFooter: true,
      applyTableFormat: true, tableStyle: 'template',
      headerOddText: '', headerEvenText: '',
      useSupplements: true,
      captionChapter: 'auto',
    },
    running: false,
    phase: '',
    result: null, // {outputId, name, note}
    verify: null,
    verifyBusy: false,
    error: '',
    headerDefaults: { odd: '', even: '' },
    schemes: loadSchemes(),
  }

  function loadSchemes() {
    try { return JSON.parse(localStorage.getItem('tanming_format_schemes') || '[]') } catch { return [] }
  }
  function saveSchemes() {
    localStorage.setItem('tanming_format_schemes', JSON.stringify(state.schemes))
  }

  // ---------- API ----------
  async function api(path, opts = {}) {
    const res = await fetch(`${BASE}/api${path}`, opts)
    const ct = (res.headers.get('content-type') || '')
    if (ct.includes('application/json')) {
      const data = await res.json()
      if (!res.ok) throw new Error(data.error || data.message || `请求失败 (${res.status})`)
      return data
    }
    if (!res.ok) throw new Error(`请求失败 (${res.status})`)
    return res
  }

  async function uploadFile(file) {
    const r = await api(`/upload?name=${encodeURIComponent(file.name)}`, {
      method: 'POST',
      headers: { 'content-type': 'application/octet-stream' },
      body: file,
    })
    return r
  }

  // ---------- 渲染 ----------
  function esc(s) {
    return String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]))
  }
  function num(v) {
    if (v === null || v === undefined || v === '') return ''
    const n = Number(v)
    return Number.isFinite(n) ? n : ''
  }
  function fmtSize(n) {
    if (!n) return ''
    if (n < 1024) return `${n} B`
    if (n < 1024 * 1024) return `${(n / 1024).toFixed(1)} KB`
    return `${(n / 1024 / 1024).toFixed(1)} MB`
  }

  function twipsToCm(v) {
    const n = Number(v)
    return Number.isFinite(n) ? (n / 1440 * 2.54).toFixed(2) : ''
  }

  function pageText(page) {
    if (!page) return ''
    const parts = []
    const sz = page.size
    if (sz) {
      const w = twipsToCm(sz.w), h = twipsToCm(sz.h)
      parts.push(`${w}×${h}cm`)
    }
    const m = page.margins
    if (m) {
      parts.push(`边距上${twipsToCm(m.top)}/下${twipsToCm(m.bottom)}/左${twipsToCm(m.left)}/右${twipsToCm(m.right)}cm`)
    }
    if (page.page_number_format) parts.push(`页码${page.page_number_format === 'decimal' ? '阿拉伯数字' : page.page_number_format}`)
    if (page.even_and_odd) parts.push('奇偶页不同')
    return parts.join('，')
  }

  function headerTextOf(spec, kind, type) {
    const c = spec && spec.parts && spec.parts.header_footer && spec.parts.header_footer[kind] && spec.parts.header_footer[kind][type]
    if (!c) return ''
    return (c.paragraphs || []).map((p) => (p.segments || [])
      .filter((s) => s.type === 'text').map((s) => s.text || '').join('')).join('').trim()
  }

  function fillHeaderOptions(spec) {
    const hf = spec && spec.parts && spec.parts.header_footer
    if (!hf || !hf.present) {
      state.options.headerOddText = ''
      state.options.headerEvenText = ''
      state.headerDefaults = { odd: '', even: '' }
      return
    }
    const st = hf.suggested_texts || {}
    state.options.headerOddText = st.odd != null ? st.odd : headerTextOf(spec, 'headers', 'odd')
    state.options.headerEvenText = st.even != null ? st.even : headerTextOf(spec, 'headers', 'even')
    state.headerDefaults = { odd: state.options.headerOddText, even: state.options.headerEvenText }
  }

  function optionsForRequest() {
    const o = { ...state.options }
    const d = state.headerDefaults || { odd: '', even: '' }
    if ((o.headerOddText || '') === (d.odd || '')) o.headerOddText = null
    if ((o.headerEvenText || '') === (d.even || '')) o.headerEvenText = null
    return o
  }

  function partsSummary(spec) {
    if (!spec) return ''
    const p = spec.parts
    if (!p) {
      return `<div class="muted">当前为“自定义格式”的角色规范，未包含模板分部信息。页面设置、页眉页脚、封面样式、表格级格式、公式/清单/附件的分部识别与套用，请在“模板排版”中上传范本时生效。</div>`
    }
    const chips = []
    const chip = (k, v) => chips.push(`<span class="part-chip"><b>${esc(k)}</b>${esc(v)}</span>`)
    if (p.cover && p.cover.present) chip('封面', `${p.cover.paragraph_count} 段 / ${p.cover.style_count} 个样式`)
    if (p.toc && p.toc.present) {
      const lv = p.toc.levels ? Object.keys(p.toc.levels).sort().join('/') : ''
      chip('目录', `${p.toc.entry_count} 条${lv ? ` · 分级 ${lv}` : ''}`)
    }
    if (p.lists) {
      chip('图清单', p.lists.figures && p.lists.figures.present ? `${p.lists.figures.entry_count} 条` : '无')
      chip('表清单', p.lists.tables && p.lists.tables.present ? `${p.lists.tables.entry_count} 条` : '无')
    }
    if (p.body) chip('正文', `${p.body.chapter_count || 0} 章`)
    if (p.attachments && p.attachments.present) chip('附件/附图', `${p.attachments.count} 个`)
    if (p.appendix && p.appendix.present) chip('附录', `${p.appendix.count} 个`)
    if (p.figures) chip('图', `${p.figures.caption_count || 0} 个题注 / ${p.figures.image_paragraphs || 0} 段含图`)
    if (p.tables) chip('表', `${p.tables.count || 0} 个`)
    if (p.caption_numbering && p.caption_numbering.level) {
      const cn = p.caption_numbering
      const zh = ['', '一级', '二级', '三级', '四级'][cn.level] || `${cn.level}级`
      chip('题注编号', `按${zh}标题编号${cn.sep === '.' ? '（.连接序号）' : `（${cn.sep}连接序号）`} · ${Math.round((cn.confidence || 0) * 100)}%匹配`)
    }
    if (p.formulas) chip('公式', `${p.formulas.count || 0} 个`)
    if (p.header_footer && p.header_footer.present) {
      chip('页眉页脚', p.header_footer.source === 'supplement' ? '补充要求默认' : '来自模板')
    } else {
      chip('页眉页脚', '无')
    }
    let html = `<div class="parts-wrap">`
    if (p.page) html += `<div class="muted" style="margin-bottom:8px">页面设置：${esc(pageText(p.page) || '未识别')}</div>`
    html += `<div class="part-chips">${chips.join('')}</div>`
    const sup = spec.supplement
    if (sup) {
      html += `<div class="msg mt" style="margin-top:10px"><b>补充要求</b>（${esc(sup.status || 'supplement')}，模板格式优先）：${esc(sup.note || '')}`
      if (Array.isArray(sup.applied) && sup.applied.length) html += `<div class="pre">${sup.applied.map(esc).join('<br/>')}</div>`
      html += `</div>`
    }
    const warns = Array.isArray(spec.warnings) ? spec.warnings : []
    if (warns.length) {
      html += `<div class="msg err mt"><b>识别提示</b>：${warns.map(esc).join('；')}</div>`
    }
    html += `</div>`
    return html
  }

  function fileChip(f, tag) {
    if (!f) return ''
    return `<div class="file-chip"><span class="name" title="${esc(f.name)}">${esc(f.name)}</span><span class="size">${esc(fmtSize(f.size))}</span><span class="size">${esc(tag)}</span><button class="x" data-action="clear-file" data-kind="${esc(tag)}" title="移除">×</button></div>`
  }

  function dropzone(kind, label, sub) {
    return `<div class="drop" data-action="pick" data-kind="${kind}">
      <div class="big">${esc(label)}</div>
      <div class="sm">${esc(sub)}</div>
      <input type="file" data-kind="${kind}" />
    </div>`
  }

  function specTable() {
    if (!state.spec || !state.spec.roles) return ''
    const roles = Object.keys(state.spec.roles)
    if (!roles.length) return '<div class="muted">还没有格式角色，请先提取格式或载入预设。</div>'
    let rows = ''
    for (const role of roles) {
      const r = state.spec.roles[role]
      const align = r.align || 'left'
      const rule = r.line_rule || 'auto'
      rows += `<tr>
        <td class="role">${esc(role)}${state.mode === 'custom' ? ` <button class="del" data-action="del-role" data-role="${esc(role)}" title="删除该角色">×</button>` : ''}</td>
        <td><input name="cn_font" data-role="${esc(role)}" data-field="cn_font" value="${esc(r.cn_font || '')}" placeholder="仿宋" /></td>
        <td><input type="number" step="0.5" data-role="${esc(role)}" data-field="size_pt" value="${esc(num(r.size_pt))}" /></td>
        <td><input type="checkbox" data-role="${esc(role)}" data-field="bold" ${r.bold ? 'checked' : ''} /></td>
        <td><select data-role="${esc(role)}" data-field="align">${alignOptions(align)}</select></td>
        <td><select data-role="${esc(role)}" data-field="line_rule">${ruleOptions(rule)}</select></td>
        <td><input type="number" step="0.25" data-role="${esc(role)}" data-field="line_value" value="${esc(num(r.line_value))}" /></td>
        <td><input type="number" step="0.5" data-role="${esc(role)}" data-field="first_line_indent_chars" value="${esc(num(r.first_line_indent_chars))}" /></td>
        <td><input type="number" step="0.5" data-role="${esc(role)}" data-field="space_before_pt" value="${esc(num(r.space_before_pt))}" /></td>
        <td><input type="number" step="0.5" data-role="${esc(role)}" data-field="space_after_pt" value="${esc(num(r.space_after_pt))}" /></td>
        <td><input type="number" step="0.5" data-role="${esc(role)}" data-field="space_before_lines" value="${esc(num(r.space_before_lines))}" placeholder="-" /></td>
        <td><input type="number" step="0.5" data-role="${esc(role)}" data-field="space_after_lines" value="${esc(num(r.space_after_lines))}" placeholder="-" /></td>
      </tr>`
    }
    return `<div class="spec-wrap"><table class="spec"><thead><tr>
      <th>角色</th><th>中文字体</th><th>字号(pt)</th><th>加粗</th><th>对齐</th><th>行距类型</th><th>行距值</th><th>首行缩进(字符)</th><th>段前(pt)</th><th>段后(pt)</th><th>段前(行)</th><th>段后(行)</th>
    </tr></thead><tbody>${rows}</tbody></table></div>`
  }

  function alignOptions(cur) {
    return Object.keys(ALIGN_MAP).map((k) => `<option value="${k}" ${k === cur ? 'selected' : ''}>${ALIGN_MAP[k]}</option>`).join('')
  }
  function ruleOptions(cur) {
    return Object.keys(LINE_RULE_MAP).map((k) => `<option value="${k}" ${k === cur ? 'selected' : ''}>${LINE_RULE_MAP[k]}</option>`).join('')
  }

  function optionsForm() {
    const o = state.options
    const sel = (name, pairs, cur) => `<select data-opt="${name}">${pairs.map(([v, label]) => `<option value="${v}" ${v === cur ? 'selected' : ''}>${esc(label)}</option>`).join('')}</select>`
    const sw = (name, checked) => `<label class="switch"><input type="checkbox" data-opt="${name}" ${checked ? 'checked' : ''} /><span class="knob"></span></label>`
    const hasParts = !!(state.spec && state.spec.parts)
    const hf = hasParts ? state.spec.parts.header_footer : null
    let extra = ''
    if (hasParts) {
      extra = `
      <div class="opt"><span class="lbl">封面处理</span>${sel('coverMode', [['preserve', '保留原封面'], ['template', '按范本封面重排']], o.coverMode)}</div>
      <div class="opt"><span class="lbl">封面另存样式</span>${sw('captureCoverStyles', o.captureCoverStyles)}</div>
      <div class="opt"><span class="lbl">套用页面设置</span>${sw('applyPageSetup', o.applyPageSetup)}</div>
      <div class="opt"><span class="lbl">套用页眉页脚</span>${sw('applyHeaderFooter', o.applyHeaderFooter)}</div>
      <div class="opt"><span class="lbl">套用表格格式</span>${sw('applyTableFormat', o.applyTableFormat)}</div>
      <div class="opt"><span class="lbl">表格样式</span>${sel('tableStyle', [['template', '按范本'], ['three-line', '三线表'], ['keep', '保持原样']], o.tableStyle)}</div>
      ${hf && hf.present ? `<div class="opt"><span class="lbl">奇数页页眉文字</span><input type="text" data-opt="headerOddText" value="${esc(o.headerOddText || '')}" placeholder="留空则不修改" /></div>
      <div class="opt"><span class="lbl">偶数页页眉文字</span><input type="text" data-opt="headerEvenText" value="${esc(o.headerEvenText || '')}" placeholder="留空则不修改" /></div>` : ''}`
    }
    return `<div class="opts">
      <div class="opt"><span class="lbl">套用范围</span>${sel('scope', [['all', '全文'], ['from-toc', '目录起'], ['after-toc', '目录后']], o.scope)}</div>
      <div class="opt"><span class="lbl">目录样式</span>${sel('tocStyle', [['template', '按模板分级'], ['body-like', '对齐正文'], ['keep', '保持原样']], o.tocStyle)}</div>
      <div class="opt"><span class="lbl">标题自动编号</span>${sw('numberHeadings', o.numberHeadings)}</div>
      <div class="opt"><span class="lbl">题注自动编号</span>${sw('numberCaptions', o.numberCaptions)}</div>
      <div class="opt"><span class="lbl">题注上级编号</span>${sel('captionChapter', [['auto', '按模板编号自动域'], ['literal', '固定编号']], o.captionChapter)}</div>
      <div class="opt"><span class="lbl">正文两端对齐</span>${sw('bodyAlign', o.bodyAlign === 'both')}</div>
      <div class="opt"><span class="lbl">页码从正文起</span>${sw('pageNumberFromBody', o.pageNumberFromBody)}</div>
      ${extra}
    </div>
    <div class="muted mt" style="line-height:1.7">范围「全文」= 封面到结尾全部重排（若封面处理为“保留原封面”，封面版式仍不改）；「目录起」= 目录及其后重排（封面原样）；「目录后」= 只重排正文。<br/>目录样式「保持原样」= 不动目录格式，仅刷新页码。<br/>“按范本封面重排”仅在目标封面段落数与范本封面一致时按段落顺序套用；否则保留原封面并给出提示。</div>`
  }

  function resultBlock() {
    if (!state.result && !state.error && !state.running && !state.verify) return ''
    let html = ''
    if (state.running) {
      html += `<div class="result">
        <div class="steps">${esc(state.phase || '处理中…')}</div>
        <div class="progress"><div class="bar" style="width:${state.progress || 0}%"></div></div>
      </div>`
    }
    if (state.error) {
      html += `<div class="msg err"><b>出错了</b>：${esc(state.error)}</div>`
    }
    if (state.result) {
      html += `<div class="msg ok"><b>排版完成</b>：${esc(state.result.note || '')}</div>
      <div class="result row">
        <button class="btn primary" data-action="download">下载排版结果（${esc(state.result.name || 'formatted.docx')}）</button>
        <button class="btn" data-action="verify" ${state.verifyBusy ? 'disabled' : ''}>${state.verifyBusy ? '校验中…' : '校验合规率'}</button>
      </div>`
      if (Array.isArray(state.result.warnings) && state.result.warnings.length) {
        html += `<div class="msg mt"><b>套用提示</b><div class="pre">${state.result.warnings.map(esc).join('<br/>')}</div></div>`
      }
    }
    if (state.verify) html += verifyBlock(state.verify)
    return html
  }

  function verifyBlock(v) {
    if (!v || typeof v !== 'object') return '<div class="msg">校验未返回有效结果。</div>'
    const overall = v.overall_rate != null ? Math.round(Number(v.overall_rate) * 100) : null
    let html = '<div class="result">'
    if (v.passed === true) html += '<div class="msg ok"><b>校验通过</b>：规范中的已声明维度全部符合</div>'
    if (v.passed === false) html += `<div class="msg err"><b>校验未通过</b>：${esc((v.problems || []).join('；') || '存在不合规项')}</div>`
    if (overall != null) {
      const color = overall >= 95 ? 'var(--ok)' : overall >= 80 ? 'var(--warn)' : 'var(--danger)'
      const checked = v.checked_paragraphs != null ? ` · 参与统计 ${v.checked_paragraphs} 段` : ''
      html += `<div class="verify-overall"><span class="big-rate" style="color:${color}">${overall}%</span>
        <div class="rate-bar"><div class="fill" style="width:${overall}%;background:${color}"></div></div>
        <span class="muted">${esc(checked)}</span></div>`
    }
    const roles = v.roles || {}
    const keys = Object.keys(roles)
    if (keys.length) {
      html += '<table class="verify"><thead><tr><th>角色</th><th>段数</th><th>合规率</th><th>偏差维度</th></tr></thead><tbody>'
      for (const k of keys) {
        const r = roles[k] || {}
        if (!r.n || r.rate == null) {
          html += `<tr><td>${esc(k)}</td><td>${esc(r.n != null ? r.n : '')}</td><td class="muted">—</td><td class="muted">${esc(r.note || '本次范围内无此角色')}</td></tr>`
          continue
        }
        const rate = Math.round((r.rate != null ? Number(r.rate) : 0) * 100)
        const cls = rate >= 95 ? 'ok-c' : rate >= 80 ? 'warn-c' : 'bad-c'
        let dims = r.dim_fail && typeof r.dim_fail === 'object'
          ? Object.entries(r.dim_fail).map(([dk, dv]) => `${dk}×${dv}`).join('、') : ''
        if (r.levels && typeof r.levels === 'object') {
          const lv = Object.entries(r.levels)
            .map(([lk, ld]) => `L${lk} ${Math.round(Number(ld.rate || 0) * 100)}%`).join(' ')
          if (lv) dims = (dims ? dims + '；' : '') + lv
        }
        html += `<tr><td>${esc(k)}</td><td>${esc(r.n != null ? r.n : '')}</td><td class="${cls}">${rate}%</td><td class="muted">${esc(dims || '—')}</td></tr>`
      }
      html += '</tbody></table>'
    }
    const exs = []
    for (const k of keys) {
      const ex = (roles[k] && Array.isArray(roles[k].examples)) ? roles[k].examples : []
      for (const e of ex.slice(0, 3)) exs.push(`[${k}] ${e.dim}：期望 ${e.expect}，实际 ${e.actual} ← ${e.text || ''}`)
    }
    if (exs.length) html += `<div class="msg mt"><b>偏差样例</b><div class="pre">${exs.slice(0, 12).map(esc).join('<br/>')}</div></div>`
    if (v.structure_before && v.structure_after) {
      const b = v.structure_before, a = v.structure_after
      html += `<div class="muted mt">结构保留：段落 ${b.paragraphs}→${a.paragraphs}，表格 ${b.tables}→${a.tables}，图片 ${b.images}→${a.images}</div>`
    }
    const pchecks = v.parts && Array.isArray(v.parts.checks) ? v.parts.checks : []
    if (pchecks.length) {
      html += `<div class="msg mt"><b>分部校验</b><div class="pre">${pchecks.map((c) => `${c.ok ? '✓' : '✗'} ${c.name}：${c.detail}`).map(esc).join('<br/>')}</div></div>`
    }
    const nchecks = v.numbering && Array.isArray(v.numbering.checks) ? v.numbering.checks : []
    if (nchecks.length) {
      html += `<div class="msg mt"><b>编号检查</b><div class="pre">${nchecks.map((c) => `${c.ok ? '✓' : '✗'} ${c.name}：${c.detail}`).map(esc).join('<br/>')}</div></div>`
    }
    if (Array.isArray(v.notes) && v.notes.length) html += `<div class="muted mt">${v.notes.map(esc).join('<br/>')}</div>`
    if (Array.isArray(v.problems) && v.problems.length) html += `<div class="muted mt">偏差：${v.problems.map(esc).join('；')}</div>`
    html += '</div>'
    return html
  }

  function schemesList() {
    if (!state.schemes.length) return '<div class="muted">还没有保存的方案。完成一次排版后，可在格式档案处点「保存为我的方案」。</div>'
    return state.schemes.map((s, i) => {
      const roles = s.spec && s.spec.roles ? Object.keys(s.spec.roles).length : 0
      return `<div class="scheme">
        <div><div class="n">${esc(s.name)}</div><div class="meta">${roles} 个角色 · ${esc(s.savedAt || '')}</div></div>
        <div class="acts">
          <button class="btn sm" data-action="load-scheme" data-i="${i}">选用</button>
          <button class="btn sm ghost danger" data-action="del-scheme" data-i="${i}">删除</button>
        </div>
      </div>`
    }).join('')
  }

  function render() {
    const tabs = [['template', '模板排版'], ['custom', '自定义格式'], ['scheme', '我的方案']]
      .map(([k, label]) => `<button class="tab ${state.mode === k ? 'active' : ''}" data-action="mode" data-mode="${k}">${label}</button>`).join('')

    let body = ''
    if (state.mode === 'template') {
      body += `<div class="card">
        <div class="card-head"><span class="step">1</span><span class="t">上传格式范本</span><span class="hint">支持 .docx（旧 .doc 请先用 Word/WPS 另存为 .docx）</span></div>
        <div class="card-body">
          ${dropzone('sample', '拖入或点击上传格式范本', '自动提取页面、标题、正文、编号、表格等格式档案')}
          ${fileChip(state.sample, '范本')}
          <div class="row mt">
            <button class="btn primary" data-action="extract" ${!state.sample || state.extracting ? 'disabled' : ''}>${state.extracting ? '正在提取…' : '提取格式'}</button>
            <label class="switch" title="模板缺失的角色/分部/页眉页脚用补充要求补齐"><input type="checkbox" data-opt="useSupplements" ${state.options.useSupplements ? 'checked' : ''} /><span class="knob"></span></label>
            <span class="muted">缺失项用补充要求补齐</span>
            ${state.sample ? `<span class="muted">提取后会生成可编辑的格式档案（spec）</span>` : ''}
          </div>
          ${state.extractError ? `<div class="msg err mt">${esc(state.extractError)}</div>` : ''}
        </div>
      </div>`
    } else if (state.mode === 'custom') {
      body += `<div class="card">
        <div class="card-head"><span class="step">1</span><span class="t">格式要求</span><span class="hint">手动录入或载入预设，生成格式档案</span></div>
        <div class="card-body">
          <div class="row">
            <button class="btn" data-action="preset">载入常用地质报告预设</button>
            <button class="btn ghost" data-action="clear-spec">清空</button>
            <span class="spacer"></span>
            <span class="muted">${state.spec && state.spec.roles ? Object.keys(state.spec.roles).length : 0} 个角色</span>
          </div>
          <div class="mt">${specTable()}</div>
          <div class="mt">${partsSummary(state.spec)}</div>
          ${state.spec && state.spec.roles ? `<div class="spec-actions"><button class="btn" data-action="save-scheme">保存为我的方案</button></div>` : ''}
        </div>
      </div>`
    } else {
      body += `<div class="card">
        <div class="card-head"><span class="step">1</span><span class="t">我的排版方案</span><span class="hint">选用已保存的方案，直接进入上传待排版步骤</span></div>
        <div class="card-body">${schemesList()}</div>
      </div>`
    }

    // 格式档案（模板/方案加载后展示；自定义始终展示）
    if (state.mode !== 'custom' && state.spec) {
      body += `<div class="card">
        <div class="card-head"><span class="step">2</span><span class="t">格式档案</span><span class="hint">来源：${esc(state.specSource || '')} · 可修改，改动直接用于排版</span></div>
        <div class="card-body">${specTable()}
          <div class="mt">${partsSummary(state.spec)}</div>
          <div class="spec-actions">
            <button class="btn" data-action="save-scheme">保存为我的方案</button>
          </div>
        </div>
      </div>`
    }
    // 上传待排版 + 选项 + 执行
    if (state.spec) {
      body += `<div class="card">
        <div class="card-head"><span class="step">${state.mode === 'template' || state.mode === 'scheme' ? 3 : 2}</span><span class="t">上传待排版文档</span><span class="hint">支持 .docx</span></div>
        <div class="card-body">
          ${dropzone('target', '拖入或点击上传待排版文档', '将格式档案应用到这份文档')}
          ${fileChip(state.target, '待排版')}
        </div>
      </div>
      <div class="card">
        <div class="card-head"><span class="t">排版选项</span></div>
        <div class="card-body">${optionsForm()}
          <div class="row mt">
            <button class="btn primary" data-action="apply" ${!state.target || state.running ? 'disabled' : ''}>${state.running ? '正在排版…' : '开始排版'}</button>
          </div>
        </div>
      </div>
      <div class="card"><div class="card-body">${resultBlock()}</div></div>`
    }

    document.getElementById('app').innerHTML = `<div class="topbar">
      <div><h1>格式排版</h1><div class="sub">报告格式识别与套用：提取范本格式规范，套用到技术文档并校验</div></div>
      <div class="tabs">${tabs}</div>
    </div>${body}`
  }

  // ---------- 事件 ----------
  function bind() {
    const app = document.getElementById('app')

    app.addEventListener('click', (e) => {
      const el = e.target.closest('[data-action]')
      if (!el) return
      const act = el.dataset.action
      if (act === 'mode') { state.mode = el.dataset.mode; state.error = ''; render(); return }
      if (act === 'pick') {
        const input = el.querySelector(`input[data-kind="${el.dataset.kind}"]`)
        input && input.click()
        return
      }
      if (act === 'clear-file') {
        const kind = el.dataset.kind
        if (kind === '范本') { state.sample = null; state.spec = null; state.specSource = ''; state.extractError = '' }
        if (kind === '待排版') { state.target = null; state.result = null; state.verify = null; state.error = '' }
        render()
        return
      }
      if (act === 'extract') { doExtract(); return }
      if (act === 'preset') { state.spec = presetSpec(); state.specSource = '常用地质报告预设'; render(); return }
      if (act === 'clear-spec') { state.spec = null; state.specSource = ''; render(); return }
      if (act === 'del-role') {
        if (state.spec && state.spec.roles) { delete state.spec.roles[el.dataset.role]; render() }
        return
      }
      if (act === 'save-scheme') { saveScheme(); return }
      if (act === 'load-scheme') { loadScheme(Number(el.dataset.i)); return }
      if (act === 'del-scheme') { state.schemes.splice(Number(el.dataset.i), 1); saveSchemes(); render(); return }
      if (act === 'apply') { doApply(); return }
      if (act === 'download') { download(); return }
      if (act === 'verify') { doVerify(); return }
    })

    app.addEventListener('change', (e) => {
      const fileInput = e.target.matches('input[type="file"]')
      if (fileInput) {
        const kind = e.target.dataset.kind
        const file = e.target.files && e.target.files[0]
        if (file) onFile(kind, file)
        e.target.value = ''
        return
      }
      const opt = e.target.dataset && e.target.dataset.opt
      if (opt) {
        const v = e.target.type === 'checkbox' ? e.target.checked : e.target.value
        if (opt === 'bodyAlign') { state.options.bodyAlign = v ? 'both' : '' } else { state.options[opt] = v }
        return
      }
      const role = e.target.dataset && e.target.dataset.role
      if (role && state.spec && state.spec.roles && state.spec.roles[role]) {
        const f = e.target.dataset.field
        const r = state.spec.roles[role]
        if (f === 'bold') r.bold = e.target.checked
        else if (f === 'size_pt' || f === 'line_value' || f === 'first_line_indent_chars' || f === 'space_before_pt' || f === 'space_after_pt' || f === 'space_before_lines' || f === 'space_after_lines') r[f] = e.target.value === '' ? null : Number(e.target.value)
        else r[f] = e.target.value
      }
    })

    // 拖拽上传
    app.addEventListener('dragover', (e) => {
      const d = e.target.closest('.drop')
      if (d) { e.preventDefault(); d.classList.add('drag') }
    })
    app.addEventListener('dragleave', (e) => {
      const d = e.target.closest('.drop')
      if (d) d.classList.remove('drag')
    })
    app.addEventListener('drop', (e) => {
      const d = e.target.closest('.drop')
      if (!d) return
      e.preventDefault()
      d.classList.remove('drag')
      const file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0]
      if (file) onFile(d.dataset.kind, file)
    })
  }

  async function onFile(kind, file) {
    const isDocx = /\.docx$/i.test(file.name)
    if (!isDocx) {
      if (kind === 'sample') { state.extractError = '范本请上传 .docx（旧 .doc 请先用 Word/WPS 另存为 .docx）'; render(); return }
      state.error = '请上传 .docx 文档（旧 .doc 请先用 Word/WPS 另存为 .docx）'; render(); return
    }
    try {
      if (kind === 'sample') state.sampleBusy = true
      if (kind === 'target') state.targetBusy = true
      render()
      const r = await uploadFile(file)
      if (kind === 'sample') { state.sample = { id: r.id, name: file.name, size: file.size }; state.extractError = '' }
      if (kind === 'target') { state.target = { id: r.id, name: file.name, size: file.size }; state.result = null; state.verify = null; state.error = '' }
    } catch (err) {
      if (kind === 'sample') state.extractError = err.message
      else state.error = err.message
    } finally {
      state.sampleBusy = false
      state.targetBusy = false
      render()
    }
  }

  async function doExtract() {
    if (!state.sample) return
    state.extracting = true
    state.extractError = ''
    render()
    try {
      const r = await api('/extract', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ id: state.sample.id, kind: 'document', useSupplements: state.options.useSupplements }) })
      state.spec = r.spec
      state.specSource = `范本「${state.sample.name}」`
      fillHeaderOptions(r.spec)
    } catch (err) {
      state.extractError = err.message
    } finally {
      state.extracting = false
      render()
    }
  }

  function saveScheme() {
    if (!state.spec || !state.spec.roles) return
    const name = (window.prompt('方案名称：', state.specSource || '我的方案') || '').trim()
    if (!name) return
    state.schemes.unshift({ name, spec: JSON.parse(JSON.stringify(state.spec)), savedAt: new Date().toLocaleString('zh-CN', { hour12: false }) })
    if (state.schemes.length > 50) state.schemes.length = 50
    saveSchemes()
    render()
  }

  function loadScheme(i) {
    const s = state.schemes[i]
    if (!s) return
    state.spec = JSON.parse(JSON.stringify(s.spec))
    state.specSource = `方案「${s.name}」`
    fillHeaderOptions(state.spec)
    state.mode = 'scheme'
    render()
  }

  const APPLY_PHASES = ['解析待排版文档结构', '匹配格式档案', '重排标题层级', '修正编号与表格', '生成 Word 文档']

  async function doApply() {
    if (!state.target || !state.spec) return
    state.running = true
    state.error = ''
    state.result = null
    state.verify = null
    let phaseIdx = 0
    state.progress = 10
    state.phase = APPLY_PHASES[0]
    render()
    const timer = setInterval(() => {
      phaseIdx = Math.min(phaseIdx + 1, APPLY_PHASES.length - 1)
      state.phase = APPLY_PHASES[phaseIdx]
      state.progress = Math.min(95, 15 + phaseIdx * 18)
      render()
    }, 900)

    try {
      const o = state.options
      const r = await api('/apply', {
        method: 'POST',
        headers: { 'content-type': 'application/json' },
        body: JSON.stringify({ id: state.target.id, spec: state.spec, options: optionsForRequest() }),
      })
      state.result = { outputId: r.outputId, name: r.name, note: r.note, warnings: r.warnings || [] }
      state.progress = 100
      // 排版完成后自动校验（与套用同一套参数）
      await runVerify({ silent: true })
    } catch (err) {
      state.error = err.message
    } finally {
      clearInterval(timer)
      state.running = false
      state.phase = ''
      render()
    }
  }

  async function doVerify() {
    state.verifyBusy = true
    render()
    await runVerify({ silent: false })
    state.verifyBusy = false
    render()
  }

  async function runVerify({ silent }) {
    if (!state.result || !state.spec) return
    try {
      const o = state.options
      const r = await api('/verify', {
        method: 'POST',
        headers: { 'content-type': 'application/json' },
        body: JSON.stringify({ id: state.result.outputId, beforeId: state.target ? state.target.id : '', spec: state.spec, options: optionsForRequest() }),
      })
      state.verify = r.data
    } catch (err) {
      if (!silent) state.error = err.message
    }
  }

  function download() {
    if (!state.result) return
    const a = document.createElement('a')
    a.href = `${BASE}/api/download/${state.result.outputId}`
    a.download = state.result.name || 'formatted.docx'
    document.body.appendChild(a)
    a.click()
    a.remove()
  }

  // ---------- 启动 ----------
  render()
  bind()
})()
