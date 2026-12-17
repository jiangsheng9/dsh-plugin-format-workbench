// 格式排版工作台 · DeepSeek Harness 插件：浏览器半边
//   - 左侧导航加一个「格式排版」入口，主区域是插件页面（/tanming-format/，iframe）
//   - 明暗主题 / 语言跟随 dsh，通过 postMessage 同步给页面
window.__ModuleLoader__.load({
  id: 'dsh-plugin-format-workbench',
  factory: (require) => {
    var module = { exports: {} }
    var exports = module.exports
    Object.defineProperty(exports, Symbol.toStringTag, { value: 'Module' })

    const React = require('react')
    const h = React.createElement
    const PANEL = 'format-workbench'
    const SRC = '/tanming-format/'

    // 侧栏图标：一页文档 + 排版线条
    function FormatIcon(props) {
      const s = (props && props.size) || 18
      return h('svg', { width: s, height: s, viewBox: '0 0 24 24', fill: 'none', stroke: 'currentColor', strokeWidth: 1.6, strokeLinecap: 'round', strokeLinejoin: 'round' },
        h('path', { d: 'M14.5 3.5H7A1.5 1.5 0 0 0 5.5 5v14A1.5 1.5 0 0 0 7 20.5h10a1.5 1.5 0 0 0 1.5-1.5V7.5z' }),
        h('path', { d: 'M14.5 3.5V7a.5.5 0 0 0 .5.5h3' }),
        h('path', { d: 'M8.5 11.5h7' }),
        h('path', { d: 'M8.5 15h7' }),
        h('path', { d: 'M8.5 7.5h3' }))
    }

    function apply(ctx) {
      const frames = new Set()
      let scheme = null
      let lang = /^en\b/i.test(navigator.language) ? 'en' : 'zh'

      const postScheme = (frame) => scheme && frame.contentWindow && frame.contentWindow.postMessage({ type: 'format-workbench:scheme', scheme }, location.origin)
      const postLang = (frame) => frame.contentWindow && frame.contentWindow.postMessage({ type: 'format-workbench:locale', lang }, location.origin)

      ctx.inject(['theme'], (c) => {
        const push = (snap) => { scheme = snap.active.colorScheme; frames.forEach(postScheme) }
        push(c.theme.getTheme())
        c.on('theme/change', push)
      })
      ctx.inject(['locale'], (c) => {
        const push = (snap) => { lang = snap.active; frames.forEach(postLang) }
        push(c.locale.getSnapshot())
        c.on('locale/change', push)
      })

      const LABEL = { zh: '格式排版', en: 'Format' }

      function WorkbenchPanel() {
        const ref = React.useRef(null)
        const [src] = React.useState(() => `${SRC}?lang=${lang}`)
        React.useEffect(() => {
          const self = ref.current
          if (self) frames.add(self)
          return () => { frames.delete(self) }
        }, [])
        return h('iframe', {
          ref,
          src,
          title: LABEL[lang],
          allow: 'fullscreen',
          onLoad: (e) => { postScheme(e.currentTarget); postLang(e.currentTarget) },
          style: { width: '100%', height: '100%', border: 0, display: 'block', background: 'transparent' },
        })
      }

      ctx.slots.inject('sidebar.panellist', () =>
        ctx.slots.register({ name: 'sidebar.panellist', id: PANEL, order: 5, label: () => LABEL[lang] || '格式排版' }, FormatIcon))
      ctx.slots.inject('main', () => ctx.slots.register({ name: 'main', key: PANEL }, WorkbenchPanel))
    }

    exports.isPlugin = true
    exports.inject = ['slots', 'uiWorkspace']
    exports.apply = apply
    return module.exports
  },
})
