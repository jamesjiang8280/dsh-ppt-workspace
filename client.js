/**
 * dsh-ppt-workspace — browser half.
 *
 * Registers:
 * - a right-sidebar tab type (kind `dsh-ppt`) with a guide entry and body;
 * - a Skills button in the composer tool row that opens the built-in skill
 *   source, plus an invisible status watcher that opens the tab when a chat
 *   request creates or replaces a deck;
 * - the slide workspace UI: thumbnails, live preview, inline text editing,
 *   layout editing, presentation mode, theme cycling and PPTX export.
 *
 * Only React is taken from the browser module table; no Harness Client package
 * is imported as a runtime module.
 */
window.__ModuleLoader__.load({
  id: 'dsh-ppt-workspace',
  factory(require) {
    const React = require('react')
    const h = React.createElement
    const { useState, useEffect, useLayoutEffect, useRef, useMemo, useCallback } = React

    const NS = 'dsh-ppt-workspace'
    const TAB_ID = 'dsh-ppt-workspace'
    const TAB_KIND = 'dsh-ppt'
    const API_PATH = 'dsh-ppt/api'

    const zh = {
      'tab.title': '演示文稿',
      'guide.description': '用对话生成、编辑并导出 PPTX',
      'skillButton.label': '技能',
      'skillButton.title': '选择技能（插入 /名称）',
      'loading': '正在读取演示文稿…',
      'error.title': '演示文稿工作台暂时不可用',
      'error.retry': '重试',
      'error.dismiss': '关闭提示',
      'empty.title': '把想法变成一份演示文稿',
      'empty.description': '在左侧对话里生成，或直接告诉 AI 你想讲什么。生成后双击任意文字就能修改，改动会同步到导出的 PPTX。',
      'empty.blank': '新建空白演示文稿',
      'empty.blankHint': '从一页封面开始，自己动手或继续让 AI 改写。',
      'status.exported': '已导出最新版本',
      'status.unsaved': '有未导出的修改',
      'status.ai': 'AI 正在修改…',
      'status.generating': 'AI 正在生成演示文稿…',
      'status.syncing': '正在同步…',
      'status.syncFailed': '同步失败，稍后会自动重试',
      'notice.saved': '已保存',
      'notice.aiUpdated': 'AI 已更新演示文稿',
      'notice.exported': '已导出到 {path}',
      'notice.sent': '已发送给 AI，回复会出现在左侧对话中',
      'prompt.placeholder': '告诉 AI 你想怎么改……',
      'prompt.placeholderEmpty': '例如：制作一份 10 页左右的季度汇报 PPT',
      'prompt.send': '发送给 AI',
      'prompt.busy': '发送中…',
      'chips.generate1': '生成一份 10 页左右的演示文稿',
      'chips.generate2': '先列一份演示大纲',
      'chips.simplify': '把本页写得更简洁',
      'chips.data': '给本页补充一个数据或案例',
      'chips.layout': '换一种更适合内容的版式',
      'chips.polish': '优化全篇结构和表述',
      'btn.play': '演示',
      'btn.export': '导出 PPTX',
      'btn.exporting': '导出中…',
      'btn.add': '添加页',
      'btn.duplicate': '复制本页',
      'btn.delete': '删除本页',
      'btn.deleteSelected': '删除选中的 {count} 页',
      'btn.deleteConfirm': '删除',
      'btn.singleOnly': '多选时请先单选一页',
      'btn.cancel': '取消',
      'btn.up': '上移本页',
      'btn.down': '下移本页',
      'btn.theme': '切换配色',
      'btn.closePresent': '退出演示',
      'btn.prev': '上一页',
      'btn.next': '下一页',
      'theme.forest': '森绿',
      'theme.navy': '海蓝',
      'theme.sand': '沙棕',
      'theme.ink': '墨黑',
      'layout.cover': '封面',
      'layout.section': '章节',
      'layout.bullets': '要点',
      'layout.cards': '卡片',
      'layout.timeline': '时间线',
      'layout.metrics': '数据',
      'layout.two-column': '对比',
      'layout.quote': '引言',
      'layout.closing': '结束页',
      'menu.addTitle': '添加一页',
      'hint.doubleClick': '双击文字，或聚焦后按 Enter 编辑',
      'hint.multiSelect': 'Shift 连选 · Ctrl/⌘ 多选 · 拖动排序',
      'disclaimer': 'AI 生成内容可能有误，请核实后使用',
      'confirm.delete': '删除这一页？',
      'confirm.deleteSelected': '删除选中的 {count} 页？',
      'error.deleteLast': '至少保留一页。',
      'error.noSelection': '请先选择要删除的页面。',
      'error.versionConflict': '内容刚被 AI 更新，已刷新到最新版本，请再试一次。',
      'error.noDeck': '还没有演示文稿。',
      'error.titleEmpty': '演示文稿标题不能为空。',
      'error.corrupt': '保存的演示文稿文件无法读取。可以新建一份空白演示文稿，或重试读取。',
      'error.generic': '操作失败：{message}',
      'error.send': '发送失败：{message}',
      'error.export': '导出失败：{message}',
      'error.load': '读取演示文稿失败：{message}',
      'present.hint': '← → 翻页 · Esc 退出',
      'slide.count': '第 {current} / {total} 页',
      'selection.count': '已选 {count} 页',
      'toolbar.title': '演示文稿',
      'file.unsaved': '未导出',
      'inline.placeholder': '双击添加文字',
      'inline.placeholderTitle': '双击添加标题',
      'inline.placeholderBody': '双击添加正文',
      'inline.placeholderEyebrow': '双击添加小标题',
      'inline.placeholderAttribution': '双击添加署名',
    }

    const en = {
      'tab.title': 'Slides',
      'guide.description': 'Create, edit, and export PPTX through chat',
      'skillButton.label': 'Skills',
      'skillButton.title': 'Choose a skill (inserts /name)',
      'loading': 'Reading the presentation…',
      'error.title': 'The slide workspace is unavailable',
      'error.retry': 'Retry',
      'error.dismiss': 'Dismiss',
      'empty.title': 'Turn an idea into a presentation',
      'empty.description': 'Generate it in the chat, or tell the AI what you want to present. Double-click any text to edit it; changes reach the exported PPTX.',
      'empty.blank': 'New blank presentation',
      'empty.blankHint': 'Start from a cover and edit it yourself or with the AI.',
      'status.exported': 'Latest version exported',
      'status.unsaved': 'Changes not exported',
      'status.ai': 'AI is editing…',
      'status.generating': 'AI is generating a presentation…',
      'status.syncing': 'Syncing…',
      'status.syncFailed': 'Sync failed; retrying shortly',
      'notice.saved': 'Saved',
      'notice.aiUpdated': 'The AI updated the presentation',
      'notice.exported': 'Exported to {path}',
      'notice.sent': 'Sent to the AI; the reply appears in the chat',
      'prompt.placeholder': 'Tell the AI what to change…',
      'prompt.placeholderEmpty': 'e.g. Make a ten-slide quarterly review deck',
      'prompt.send': 'Send to AI',
      'prompt.busy': 'Sending…',
      'chips.generate1': 'Make a ten-slide presentation',
      'chips.generate2': 'Draft an outline first',
      'chips.simplify': 'Make this page more concise',
      'chips.data': 'Add a stat or example to this page',
      'chips.layout': 'Choose a better layout for this page',
      'chips.polish': 'Improve the structure and wording of the whole deck',
      'btn.play': 'Present',
      'btn.export': 'Export PPTX',
      'btn.exporting': 'Exporting…',
      'btn.add': 'Add page',
      'btn.duplicate': 'Duplicate page',
      'btn.delete': 'Delete page',
      'btn.deleteSelected': 'Delete {count} selected pages',
      'btn.deleteConfirm': 'Delete',
      'btn.singleOnly': 'Select a single page first',
      'btn.cancel': 'Cancel',
      'btn.up': 'Move page up',
      'btn.down': 'Move page down',
      'btn.theme': 'Cycle palette',
      'btn.closePresent': 'Exit presentation',
      'btn.prev': 'Previous page',
      'btn.next': 'Next page',
      'theme.forest': 'Forest',
      'theme.navy': 'Navy',
      'theme.sand': 'Sand',
      'theme.ink': 'Ink',
      'layout.cover': 'Cover',
      'layout.section': 'Section',
      'layout.bullets': 'Bullets',
      'layout.cards': 'Cards',
      'layout.timeline': 'Timeline',
      'layout.metrics': 'Metrics',
      'layout.two-column': 'Compare',
      'layout.quote': 'Quote',
      'layout.closing': 'Closing',
      'menu.addTitle': 'Add a page',
      'hint.doubleClick': 'Double-click text, or focus it and press Enter, to edit',
      'hint.multiSelect': 'Shift selects a range · Ctrl/⌘ toggles pages · drag to reorder',
      'disclaimer': 'AI-generated content can be wrong; verify before use',
      'confirm.delete': 'Delete this page?',
      'confirm.deleteSelected': 'Delete {count} selected pages?',
      'error.deleteLast': 'Keep at least one page.',
      'error.noSelection': 'Select at least one page to delete.',
      'error.versionConflict': 'The AI just changed this deck. The latest version has been loaded; try again.',
      'error.noDeck': 'There is no presentation yet.',
      'error.titleEmpty': 'The presentation title cannot be empty.',
      'error.corrupt': 'The saved presentation file is unreadable. Create a new blank presentation or retry.',
      'error.generic': 'The action failed: {message}',
      'error.send': 'Could not send: {message}',
      'error.export': 'Could not export: {message}',
      'error.load': 'Could not read the presentation: {message}',
      'present.hint': '← → pages · Esc exits',
      'slide.count': 'Page {current} of {total}',
      'selection.count': '{count} selected',
      'toolbar.title': 'Slides',
      'file.unsaved': 'Not exported',
      'inline.placeholder': 'Double-click to add text',
      'inline.placeholderTitle': 'Double-click to add a title',
      'inline.placeholderBody': 'Double-click to add body text',
      'inline.placeholderEyebrow': 'Double-click to add a kicker',
      'inline.placeholderAttribution': 'Double-click to add an attribution',
    }

    /** Theme palettes — keep in sync with lib/pptx.js. */
    const SLIDE_THEMES = {
      forest: {
        ink: '#0B3B32', deep: '#114F42', accent: '#2C8F78', soft: '#DCEBE4', cream: '#F8F3E7',
        paper: '#FFFEF9', muted: '#66756E', gold: '#C39B53', line: '#D9D3C4', onDark: '#FFF9EC',
      },
      navy: {
        ink: '#102A43', deep: '#163B59', accent: '#2E7197', soft: '#DDE8EF', cream: '#F4F0E6',
        paper: '#FFFEFB', muted: '#62748A', gold: '#C4A15A', line: '#D5DCE4', onDark: '#FBF8F0',
      },
      sand: {
        ink: '#3A261A', deep: '#583A28', accent: '#A45D3D', soft: '#F0E1D2', cream: '#F7EFE2',
        paper: '#FFFDF8', muted: '#806E62', gold: '#C4954B', line: '#E4D7C7', onDark: '#FFFAF0',
      },
      ink: {
        ink: '#131416', deep: '#25272B', accent: '#56606C', soft: '#E6E5E0', cream: '#F2EEE4',
        paper: '#FFFEFC', muted: '#6B6D71', gold: '#B58B3C', line: '#D9D5CC', onDark: '#FBF7EE',
      },
    }
    const THEME_ORDER = ['forest', 'navy', 'sand', 'ink']
    const LAYOUTS = [
      ['cover', 'layout.cover'], ['section', 'layout.section'], ['bullets', 'layout.bullets'],
      ['cards', 'layout.cards'], ['timeline', 'layout.timeline'], ['metrics', 'layout.metrics'],
      ['two-column', 'layout.two-column'], ['quote', 'layout.quote'], ['closing', 'layout.closing'],
    ]

    /** Starter slides inserted from the UI, so an English workspace does not insert Chinese filler. */
    const DEFAULT_SLIDES = {
      zh: {
        cover: { layout: 'cover', eyebrow: 'PRESENTATION', title: '未命名演示文稿', subtitle: '在左侧对话中告诉 AI 你想讲什么', meta: '' },
        section: { layout: 'section', eyebrow: 'SECTION', title: '章节标题', subtitle: '这一部分的重点' },
        bullets: { layout: 'bullets', eyebrow: 'KEY POINTS', title: '核心要点', subtitle: '', bullets: ['要点一', '要点二', '要点三'] },
        cards: {
          layout: 'cards', eyebrow: 'MODULES', title: '关键模块', subtitle: '',
          cards: [
            { tag: '01', title: '模块一', body: '用一句话说明它解决什么问题。' },
            { tag: '02', title: '模块二', body: '用一句话说明它解决什么问题。' },
            { tag: '03', title: '模块三', body: '用一句话说明它解决什么问题。' },
          ],
        },
        timeline: {
          layout: 'timeline', eyebrow: 'ROADMAP', title: '实施路径', subtitle: '',
          steps: [
            { tag: '01', title: '第一阶段', body: '明确目标与范围' },
            { tag: '02', title: '第二阶段', body: '推进关键任务' },
            { tag: '03', title: '第三阶段', body: '复盘并持续优化' },
          ],
        },
        metrics: {
          layout: 'metrics', eyebrow: 'BY THE NUMBERS', title: '关键数据', subtitle: '',
          stats: [
            { value: '92%', label: '核心指标', note: '说明数据口径与时间范围' },
            { value: '3.2x', label: '增长倍数', note: '说明对比基线' },
            { value: '18', label: '覆盖场景', note: '说明场景范围' },
          ],
        },
        'two-column': {
          layout: 'two-column', eyebrow: 'COMPARISON', title: '方案对比', subtitle: '',
          left: { title: '方案 A', bullets: ['优势一', '优势二', '优势三'] },
          right: { title: '方案 B', bullets: ['优势一', '优势二', '优势三'] },
        },
        quote: { layout: 'quote', eyebrow: 'QUOTE', quote: '在这里写下一句有力量的话。', attribution: '' },
        closing: { layout: 'closing', eyebrow: 'THANK YOU', title: '谢谢', subtitle: '欢迎交流与讨论' },
      },
      en: {
        cover: { layout: 'cover', eyebrow: 'PRESENTATION', title: 'Untitled presentation', subtitle: 'Tell the AI in the chat what you want to present', meta: '' },
        section: { layout: 'section', eyebrow: 'SECTION', title: 'Section title', subtitle: 'The key point of this section' },
        bullets: { layout: 'bullets', eyebrow: 'KEY POINTS', title: 'Key points', subtitle: '', bullets: ['Point one', 'Point two', 'Point three'] },
        cards: {
          layout: 'cards', eyebrow: 'MODULES', title: 'Key modules', subtitle: '',
          cards: [
            { tag: '01', title: 'Module one', body: 'One sentence on the problem it solves.' },
            { tag: '02', title: 'Module two', body: 'One sentence on the problem it solves.' },
            { tag: '03', title: 'Module three', body: 'One sentence on the problem it solves.' },
          ],
        },
        timeline: {
          layout: 'timeline', eyebrow: 'ROADMAP', title: 'Roadmap', subtitle: '',
          steps: [
            { tag: '01', title: 'Phase one', body: 'Clarify goals and scope' },
            { tag: '02', title: 'Phase two', body: 'Advance the key work' },
            { tag: '03', title: 'Phase three', body: 'Review and keep improving' },
          ],
        },
        metrics: {
          layout: 'metrics', eyebrow: 'BY THE NUMBERS', title: 'Key figures', subtitle: '',
          stats: [
            { value: '92%', label: 'Primary metric', note: 'State the definition and time range' },
            { value: '3.2x', label: 'Growth multiple', note: 'State the comparison baseline' },
            { value: '18', label: 'Scenarios covered', note: 'State the scope' },
          ],
        },
        'two-column': {
          layout: 'two-column', eyebrow: 'COMPARISON', title: 'Compare options', subtitle: '',
          left: { title: 'Option A', bullets: ['Strength one', 'Strength two', 'Strength three'] },
          right: { title: 'Option B', bullets: ['Strength one', 'Strength two', 'Strength three'] },
        },
        quote: { layout: 'quote', eyebrow: 'QUOTE', quote: 'Write one sentence worth remembering here.', attribution: '' },
        closing: { layout: 'closing', eyebrow: 'THANK YOU', title: 'Thank you', subtitle: 'Questions and discussion' },
      },
    }

    const ICON_PATHS = {
      slide: [['rect', { x: 3, y: 4, width: 18, height: 14, rx: 2 }], ['path', { d: 'M8 9h8M8 13h5' }]],
      plus: [['path', { d: 'M12 5v14M5 12h14' }]],
      copy: [['rect', { x: 8, y: 8, width: 12, height: 12, rx: 2 }], ['path', { d: 'M16 8V6a2 2 0 0 0-2-2H6a2 2 0 0 0-2 2v8a2 2 0 0 0 2 2h2' }]],
      trash: [['path', { d: 'M4 7h16M9 7V5a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2M6 7l1 13h10l1-13M10 11v6M14 11v6' }]],
      up: [['path', { d: 'm6 15 6-6 6 6' }]],
      down: [['path', { d: 'm6 9 6 6 6-6' }]],
      download: [['path', { d: 'M12 3v12m0 0 4-4m-4 4-4-4M4 19h16' }]],
      play: [['path', { d: 'M8 5v14l11-7z' }]],
      send: [['path', { d: 'M4 12 20 4l-6 16-3-6z' }]],
      close: [['path', { d: 'M6 6l12 12M18 6 6 18' }]],
      left: [['path', { d: 'm15 6-6 6 6 6' }]],
      right: [['path', { d: 'm9 6 6 6-6 6' }]],
      palette: [['path', { d: 'M12 3a9 9 0 1 0 0 18h1a2 2 0 0 0 0-4h-1a2 2 0 0 1 0-4h3a5 5 0 0 0 0-10z' }], ['circle', { cx: 7.5, cy: 10.5, r: 1 }]],
      refresh: [['path', { d: 'M20 12a8 8 0 1 1-2.34-5.66M20 4v5h-5' }]],
      spark: [['path', { d: 'm12 3 1.8 5.2L19 10l-5.2 1.8L12 17l-1.8-5.2L5 10l5.2-1.8z' }]],
    }

    function Icon({ name, size = 16 }) {
      const shapes = ICON_PATHS[name] ?? []
      return h(
        'svg',
        {
          width: size, height: size, viewBox: '0 0 24 24', fill: 'none',
          stroke: 'currentColor', strokeWidth: 1.7, strokeLinecap: 'round', strokeLinejoin: 'round',
          'aria-hidden': 'true', focusable: 'false', style: { display: 'block', flex: 'none' },
        },
        shapes.map(([tag, attrs], index) => h(tag, { ...attrs, key: index })),
      )
    }

    /** Guide entry glyph. It uses currentColor so the sidebar picks the theme. */
    function GuideIcon({ size = 18, className }) {
      return h(
        'svg',
        {
          width: size, height: size, viewBox: '0 0 24 24', fill: 'none', stroke: 'currentColor',
          strokeWidth: 1.6, strokeLinecap: 'round', strokeLinejoin: 'round', className, 'aria-hidden': 'true',
          style: { display: 'block', flex: 'none' },
        },
        h('rect', { x: 3, y: 5, width: 18, height: 13, rx: 2 }),
        h('path', { d: 'M8 10h8M8 14h5M6 21h12' }),
      )
    }

    function apiUrl(path) {
      return new URL(`${API_PATH}/${path}`, document.baseURI).href
    }

    async function apiRequest(path, init = {}) {
      let response
      try {
        response = await fetch(apiUrl(path), {
          credentials: 'same-origin',
          ...init,
          headers: {
            ...(init.body === undefined ? {} : { 'content-type': 'application/json' }),
            ...(init.headers ?? {}),
          },
        })
      } catch (error) {
        const failure = new Error(error?.message ?? 'Network error')
        failure.code = 'network'
        throw failure
      }
      let data = null
      try {
        data = await response.json()
      } catch {
        // A binary or truncated response; the status below still explains it.
      }
      if (!response.ok) {
        const failure = new Error(data?.message ?? `HTTP ${response.status}`)
        failure.code = data?.code ?? 'http'
        failure.status = response.status
        failure.currentVersion = data?.currentVersion
        throw failure
      }
      return data
    }

    function apiGet(path) {
      return apiRequest(path)
    }

    function apiPost(path, body) {
      return apiRequest(path, { method: 'POST', body: JSON.stringify(body) })
    }

    function sessionQuery(sessionId) {
      return `?sessionId=${encodeURIComponent(sessionId)}`
    }

    /** Map server error codes to friendly copy. */
    function explain(error, t, fallbackKey = 'error.generic') {
      if (error?.code === 'version-conflict') return t('error.versionConflict')
      if (error?.code === 'last-slide') return t('error.deleteLast')
      if (error?.code === 'no-deck') return t('error.noDeck')
      if (error?.code === 'corrupt-deck') return t('error.corrupt')
      return t(fallbackKey, { message: error?.message ?? 'unknown' })
    }

    /**
     * Text that becomes a plain-text contentEditable field on double-click.
     * Enter commits single-line fields; Escape cancels; blur commits. IME
     * composition is left to the browser so Chinese input works normally.
     */
    function EditableText({
      value, editKey, editingKey, setEditingKey, onCommit, className, style, placeholder, tooltip,
      multiline = true, singleLine = false,
    }) {
      const editing = editingKey === editKey
      const ref = useRef(null)

      useEffect(() => {
        if (!editing) return
        const element = ref.current
        if (!element) return
        element.focus({ preventScroll: true })
        try {
          const range = document.createRange()
          range.selectNodeContents(element)
          range.collapse(false)
          const selection = window.getSelection()
          selection?.removeAllRanges()
          selection?.addRange(range)
        } catch {
          // A detached selection is harmless; focus still lands in the field.
        }
      }, [editing])

      if (!editing) {
        const empty = value === undefined || value === null || value === ''
        const readable = empty ? '' : String(value).replace(/\s+/g, ' ').slice(0, 120)
        const hint = tooltip ?? 'Double-click to edit'
        const begin = () => setEditingKey(editKey)
        return h(
          'div',
          {
            className,
            style,
            tabIndex: 0,
            role: 'button',
            'aria-label': readable === '' ? hint : `${readable} — ${hint}`,
            title: hint,
            onDoubleClick: (event) => {
              event.preventDefault()
              event.stopPropagation()
              begin()
            },
            onKeyDown: (event) => {
              if (event.nativeEvent?.isComposing) return
              if (event.key === 'Enter' || event.key === 'F2') {
                event.preventDefault()
                event.stopPropagation()
                begin()
              }
            },
          },
          empty
            ? (placeholder ? h('span', { className: 'dsppt-placeholder' }, placeholder) : '')
            : String(value),
        )
      }

      const finish = (commit) => {
        const element = ref.current
        const next = (element ? element.innerText : (value ?? ''))
          .replace(/\r/g, '')
          .replace(/\n+$/g, '')
        if (commit && next !== (value ?? '')) onCommit(next)
        setEditingKey(null)
      }

      return h('div', {
        ref,
        className: [className, 'dsppt-editing'].filter(Boolean).join(' '),
        style,
        contentEditable: true,
        suppressContentEditableWarning: true,
        spellCheck: false,
        role: 'textbox',
        'aria-multiline': multiline ? 'true' : 'false',
        'aria-label': placeholder || tooltip || 'Edit text',
        'data-placeholder': placeholder ?? '',
        onBlur: () => finish(true),
        onKeyDown: (event) => {
          if (event.nativeEvent?.isComposing) return
          if (event.key === 'Escape') {
            event.preventDefault()
            event.stopPropagation()
            finish(false)
          } else if (event.key === 'Enter' && (singleLine || !multiline)) {
            event.preventDefault()
            event.currentTarget.blur()
          }
        },
        onPaste: (event) => {
          event.preventDefault()
          const text = (event.clipboardData?.getData('text/plain') ?? '').replace(/\r\n?/g, '\n')
          document.execCommand('insertText', false, singleLine ? text.replace(/\n+/g, ' ') : text)
        },
      }, value ?? '')
    }

    /** Render a 1280×720 slide at whatever width its container gives us. */
    function ScaledSlide({ children, className, style, label, interactive = false }) {
      const hostRef = useRef(null)
      const [width, setWidth] = useState(0)

      useEffect(() => {
        const host = hostRef.current
        if (!host) return undefined
        const measure = () => setWidth(host.clientWidth)
        measure()
        let observer
        if (typeof ResizeObserver === 'function') {
          observer = new ResizeObserver(measure)
          observer.observe(host)
        }
        window.addEventListener('resize', measure)
        return () => {
          observer?.disconnect()
          window.removeEventListener('resize', measure)
        }
      }, [])

      const scale = width > 0 ? width / 1280 : 0
      return h(
        'div',
        {
          ref: hostRef,
          className: ['dsppt-stage', className].filter(Boolean).join(' '),
          style: { ...style, position: 'relative', overflow: 'hidden', aspectRatio: '16 / 9' },
          role: interactive ? undefined : 'img',
          'aria-label': interactive ? undefined : label,
        },
        h(
          'div',
          {
            className: 'dsppt-canvas',
            style: {
              width: 1280, height: 720, transform: `scale(${scale})`, transformOrigin: 'top left',
              visibility: width > 0 ? 'visible' : 'hidden',
            },
          },
          children,
        ),
      )
    }

    function SlideFoot({ index, deckTitle }) {
      return [
        h('div', { className: 'dsppt-foot-l dsppt-t', key: 'foot-title' }, deckTitle ?? ''),
        h('div', { className: 'dsppt-foot-r', key: 'foot-num' }, String(index + 1).padStart(2, '0')),
      ]
    }

    function Rings() {
      return [
        h('div', { className: 'dsppt-ring dsppt-ring-1', key: 'r1' }),
        h('div', { className: 'dsppt-ring dsppt-ring-2', key: 'r2' }),
        h('div', { className: 'dsppt-ring dsppt-ring-3', key: 'r3' }),
      ]
    }

    /** One slide rendered at 1280×720; editable fields use plain text editing. */
    function SlideView({
      slide, index, deckTitle, themeId, editable = false, editingKey, setEditingKey,
      onField, t, slidePrefix = slide?.id ?? 'slide',
    }) {
      const theme = SLIDE_THEMES[themeId] ?? SLIDE_THEMES.forest
      const dark = slide.layout === 'cover' || slide.layout === 'section' || slide.layout === 'quote'
        || slide.layout === 'closing' || slide.layout === 'metrics'
      const vars = {
        '--s-ink': theme.ink, '--s-deep': theme.deep, '--s-accent': theme.accent, '--s-soft': theme.soft,
        '--s-cream': theme.cream, '--s-paper': theme.paper, '--s-muted': theme.muted, '--s-gold': theme.gold,
        '--s-line': theme.line, '--s-on-dark': theme.onDark,
      }

      const T = (path, value, className, options = {}) => {
        const key = options.key ?? `${slidePrefix}:${path.join('.')}`
        const classes = ['dsppt-t', className]
        if (editable) classes.push('dsppt-editable')
        if (!editable) {
          return h('div', {
            key,
            className: classes.filter(Boolean).join(' '),
            style: options.style,
          }, value === undefined || value === null ? '' : String(value))
        }
        return h(EditableText, {
          key,
          value: value ?? '',
          editKey: `${slidePrefix}:${path.join('.')}`,
          editingKey,
          setEditingKey,
          onCommit: (next) => onField(path, next),
          className: classes.filter(Boolean).join(' '),
          style: options.style,
          placeholder: options.placeholder,
          tooltip: t('hint.doubleClick'),
          multiline: options.multiline !== false,
          singleLine: options.multiline === false,
        })
      }

      const header = () => [
        h('div', { className: 'dsppt-acc', key: 'acc' }),
        T(['eyebrow'], slide.eyebrow, 'dsppt-eyebrow', {
          key: 'eyebrow', multiline: false, placeholder: t('inline.placeholderEyebrow'),
        }),
        T(['title'], slide.title, 'dsppt-head-title', { key: 'title', multiline: false, placeholder: t('inline.placeholderTitle') }),
        T(['subtitle'], slide.subtitle, 'dsppt-head-sub', { key: 'subtitle', multiline: false, placeholder: t('inline.placeholderBody') }),
        h('div', { className: 'dsppt-rule', key: 'rule' }),
      ]
      const foot = SlideFoot({ index, deckTitle })
      const rings = dark ? Rings() : []

      if (slide.layout === 'cover') {
        return h('div', { className: 'dsppt-slide dsppt-cover is-dark', style: { ...vars, background: theme.ink } },
          rings,
          h('div', { className: 'dsppt-cover-bar', key: 'bar' }),
          T(['eyebrow'], slide.eyebrow, 'dsppt-cover-eyebrow', {
            key: 'eyebrow', multiline: false, placeholder: t('inline.placeholderEyebrow'),
          }),
          T(['title'], slide.title, 'dsppt-cover-title', { key: 'title', multiline: false, placeholder: t('inline.placeholderTitle') }),
          T(['subtitle'], slide.subtitle, 'dsppt-cover-sub', { key: 'subtitle', placeholder: t('inline.placeholderBody') }),
          T(['meta'], slide.meta, 'dsppt-cover-meta', {
            key: 'meta', multiline: false, placeholder: t('inline.placeholderAttribution'),
          }),
          ...foot,
        )
      }

      if (slide.layout === 'section') {
        return h('div', { className: 'dsppt-slide dsppt-section is-dark', style: { ...vars, background: theme.ink } },
          rings,
          T(['eyebrow'], slide.eyebrow, 'dsppt-eyebrow dsppt-section-eyebrow', {
            key: 'eyebrow', multiline: false, placeholder: t('inline.placeholderEyebrow'),
          }),
          h('div', { className: 'dsppt-section-num dsppt-t', key: 'num' }, String(index + 1).padStart(2, '0')),
          h('div', { className: 'dsppt-section-bar', key: 'bar' }),
          T(['title'], slide.title, 'dsppt-section-title', { key: 'title', multiline: false, placeholder: t('inline.placeholderTitle') }),
          T(['subtitle'], slide.subtitle, 'dsppt-section-sub', { key: 'subtitle', placeholder: t('inline.placeholderBody') }),
          ...foot,
        )
      }

      if (slide.layout === 'bullets') {
        const bullets = slide.bullets ?? []
        const n = Math.max(1, bullets.length)
        const size = n <= 3 ? '22.5px' : n <= 4 ? '20.5px' : n <= 5 ? '18.5px' : '16.5px'
        return h('div', { className: 'dsppt-slide dsppt-bullets-slide', style: vars },
          T(['eyebrow'], slide.eyebrow, 'dsppt-eyebrow dsppt-bullets-eyebrow', {
            key: 'eyebrow', multiline: false, placeholder: t('inline.placeholderEyebrow'),
          }),
          T(['title'], slide.title, 'dsppt-bullets-title', { key: 'title', multiline: false, placeholder: t('inline.placeholderTitle') }),
          h('div', { className: 'dsppt-bullets-rule', key: 'bar' }),
          T(['subtitle'], slide.subtitle, 'dsppt-bullets-sub', { key: 'subtitle', placeholder: t('inline.placeholderBody') }),
          h('div', { className: 'dsppt-bullets-divider', key: 'divider' }),
          h('div', { className: 'dsppt-bullets', key: 'list', style: { '--bullet-size': size } },
            bullets.map((bullet, i) => h('div', {
              className: 'dsppt-bullet',
              key: bullet.id ?? i,
              style: { height: `${100 / n}%` },
            },
              h('div', { className: 'dsppt-bullet-num dsppt-t' }, String(i + 1).padStart(2, '0')),
              T(['bullets', i], bullet, 'dsppt-bullet-text', { key: `b-${i}`, placeholder: t('inline.placeholderBody') }),
              i < n - 1 ? h('div', { className: 'dsppt-bullet-line', key: 'line' }) : null,
            )),
          ),
          ...foot,
        )
      }

      if (slide.layout === 'cards') {
        const cards = slide.cards ?? []
        const n = Math.max(1, Math.min(4, cards.length))
        const titleSize = n <= 2 ? '25px' : '21px'
        const bodySize = n <= 2 ? '17px' : '15px'
        return h('div', { className: 'dsppt-slide dsppt-cards-slide', style: vars },
          ...header(),
          h('div', { className: 'dsppt-cards', key: 'cards' },
            cards.slice(0, 4).map((item, i) => h('div', { className: 'dsppt-card', key: item.id ?? i },
              h('div', { className: 'dsppt-card-accent' + (i === 0 ? ' is-gold' : ''), key: 'accent' }),
              T(['cards', i, 'tag'], item.tag, 'dsppt-card-tag', {
                key: 'tag', multiline: false, placeholder: '',
              }),
              T(['cards', i, 'title'], item.title, 'dsppt-card-title', {
                key: 'title', multiline: false, placeholder: t('inline.placeholderTitle'), style: { fontSize: titleSize },
              }),
              T(['cards', i, 'body'], item.body, 'dsppt-card-body', {
                key: 'body', placeholder: t('inline.placeholderBody'), style: { fontSize: bodySize },
              }),
              h('div', { className: 'dsppt-card-num', key: 'num' }, String(i + 1).padStart(2, '0')),
            )),
          ),
          ...foot,
        )
      }

      if (slide.layout === 'timeline') {
        const steps = slide.steps ?? []
        const n = Math.max(1, Math.min(5, steps.length))
        return h('div', { className: 'dsppt-slide dsppt-timeline-slide', style: vars },
          ...header(),
          h('div', { className: 'dsppt-timeline', key: 'timeline' },
            h('div', {
              className: 'dsppt-timeline-line', key: 'line',
              style: { left: `${50 / n}%`, right: `${50 / n}%` },
            }),
            steps.slice(0, 5).map((step, i) => h('div', { className: 'dsppt-step', key: step.id ?? i },
              h('div', { className: 'dsppt-step-dot' + (i === 0 ? ' is-first' : '') },
                T(['steps', i, 'tag'], step.tag || String(i + 1).padStart(2, '0'), 'dsppt-step-tag', {
                  key: 'tag', multiline: false, placeholder: '',
                }),
              ),
              T(['steps', i, 'title'], step.title, 'dsppt-step-title', {
                key: 'title', multiline: false, placeholder: t('inline.placeholderTitle'),
              }),
              T(['steps', i, 'body'], step.body, 'dsppt-step-body', {
                key: 'body', placeholder: t('inline.placeholderBody'),
              }),
            )),
          ),
          ...foot,
        )
      }

      if (slide.layout === 'metrics') {
        const stats = slide.stats ?? []
        const n = Math.max(1, Math.min(4, stats.length))
        const valueSize = n <= 3 ? '57px' : '45px'
        return h('div', { className: 'dsppt-slide dsppt-metrics-slide is-dark', style: { ...vars, background: theme.ink } },
          ...header(),
          h('div', { className: 'dsppt-metrics', key: 'metrics' },
            stats.slice(0, 4).map((stat, i) => h('div', { className: 'dsppt-metric', key: stat.id ?? i },
              T(['stats', i, 'value'], stat.value, 'dsppt-metric-value', {
                key: 'value', multiline: false, placeholder: '—', style: { fontSize: valueSize },
              }),
              T(['stats', i, 'label'], stat.label, 'dsppt-metric-label', {
                key: 'label', multiline: false, placeholder: t('inline.placeholderTitle'),
              }),
              T(['stats', i, 'note'], stat.note, 'dsppt-metric-note', {
                key: 'note', placeholder: t('inline.placeholderBody'),
              }),
            )),
          ),
          ...foot,
        )
      }

      if (slide.layout === 'two-column') {
        const blocks = [
          { data: slide.left ?? {}, side: 'left', letter: 'A' },
          { data: slide.right ?? {}, side: 'right', letter: 'B' },
        ]
        return h('div', { className: 'dsppt-slide dsppt-columns-slide', style: vars },
          ...header(),
          h('div', { className: 'dsppt-cols', key: 'cols' },
            blocks.map(({ data, side, letter }) => {
              const items = data.bullets ?? []
              const size = items.length <= 4 ? '17px' : '15px'
              return h('div', { className: `dsppt-col is-${side}`, key: side },
                h('div', { className: 'dsppt-col-letter', key: 'letter' }, letter),
                T([side, 'title'], data.title, 'dsppt-col-title', {
                  key: 'title', multiline: false, placeholder: t('inline.placeholderTitle'),
                }),
                h('div', { className: 'dsppt-col-bullets', key: 'bullets' },
                  items.map((bullet, i) => h('div', { className: 'dsppt-col-bullet', key: i },
                    h('span', { className: 'dsppt-col-dot', key: 'dot' }, '•'),
                    T([side, 'bullets', i], bullet, 'dsppt-col-text', {
                      key: 'text', placeholder: t('inline.placeholderBody'), style: { fontSize: size },
                    }),
                  )),
                ),
              )
            }),
          ),
          ...foot,
        )
      }

      if (slide.layout === 'quote') {
        return h('div', { className: 'dsppt-slide dsppt-quote-slide is-dark', style: { ...vars, background: theme.ink } },
          rings,
          T(['eyebrow'], slide.eyebrow, 'dsppt-eyebrow dsppt-quote-eyebrow', {
            key: 'eyebrow', multiline: false, placeholder: t('inline.placeholderEyebrow'),
          }),
          h('div', { className: 'dsppt-quote-glyph', key: 'glyph' }, '“'),
          T(['quote'], slide.quote, 'dsppt-quote', { key: 'quote', placeholder: t('inline.placeholderBody') }),
          h('div', { className: 'dsppt-quote-line', key: 'line' }),
          T(['attribution'], slide.attribution, 'dsppt-quote-attribution', {
            key: 'attribution', multiline: false, placeholder: t('inline.placeholderAttribution'),
          }),
          ...foot,
        )
      }

      // closing
      return h('div', { className: 'dsppt-slide dsppt-closing-slide is-dark', style: { ...vars, background: theme.ink } },
        rings,
        T(['eyebrow'], slide.eyebrow, 'dsppt-closing-eyebrow', {
          key: 'eyebrow', multiline: false, placeholder: t('inline.placeholderEyebrow'),
        }),
        T(['title'], slide.title, 'dsppt-closing-title', { key: 'title', multiline: false, placeholder: t('inline.placeholderTitle') }),
        h('div', { className: 'dsppt-closing-line', key: 'line' }),
        T(['subtitle'], slide.subtitle, 'dsppt-closing-sub', { key: 'subtitle', placeholder: t('inline.placeholderBody') }),
        ...foot,
      )
    }

    function PptPanel(props) {
      const { sessionId } = props
      const t = props.t ?? ((key, vars) => {
        let value = zh[key] ?? key
        if (vars) for (const [name, replacement] of Object.entries(vars)) value = value.replaceAll(`{${name}}`, String(replacement))
        return value
      })
      const activeLocale = typeof props.localeId === 'function' ? props.localeId() : ''
      const uiLang = activeLocale !== ''
        ? (/^zh/i.test(activeLocale) ? 'zh' : 'en')
        : (t('tab.title') === en['tab.title'] ? 'en' : 'zh')
      const starterSlides = DEFAULT_SLIDES[uiLang]
      const selectRunning = useCallback((snapshot) => snapshot.get(sessionId)?.running, [sessionId])
      const sessionRunning = typeof props.useSessionStatus === 'function'
        ? props.useSessionStatus(selectRunning)
        : undefined
      const useInfo = props.useTabInfo
      const tabInfo = typeof useInfo === 'function' ? useInfo() : null
      const visible = tabInfo?.tab?.visible !== false

      const [deck, setDeck] = useState(null)
      const [selectedId, setSelectedId] = useState(null)
      const [selectedIds, setSelectedIds] = useState([])
      const [loading, setLoading] = useState(true)
      const [loadedFor, setLoadedFor] = useState(null)
      const [error, setError] = useState('')
      const [loadError, setLoadError] = useState('')
      const [syncError, setSyncError] = useState('')
      const [notice, setNotice] = useState('')
      const [busy, setBusy] = useState(false)
      const [exporting, setExporting] = useState(false)
      const [editingKey, setEditingKey] = useState(null)
      const [promptText, setPromptText] = useState('')
      const [promptBusy, setPromptBusy] = useState(false)
      const [waiting, setWaiting] = useState(false)
      const [addMenu, setAddMenu] = useState(false)
      const [pendingDelete, setPendingDelete] = useState(false)
      const [dragState, setDragState] = useState(null)
      const [dropTarget, setDropTarget] = useState(null)
      const [presenting, setPresenting] = useState(false)
      const [reloadNonce, setReloadNonce] = useState(0)

      const deckRef = useRef(null)
      const selectedIdRef = useRef(null)
      const selectedIdsRef = useRef([])
      const selectionAnchorRef = useRef(null)
      const suppressThumbnailClickRef = useRef(null)
      const dragStateRef = useRef(null)
      const dragSuppressUntilRef = useRef(0)
      const busyRef = useRef(false)
      const editingRef = useRef(null)
      const waitingRef = useRef(false)
      const waitingBaseRef = useRef(0)
      const promptBusyRef = useRef(false)
      const exportingRef = useRef(false)
      const sawRunningRef = useRef(false)
      const mutationQueueRef = useRef(Promise.resolve())
      const mutationCountRef = useRef(0)
      const tRef = useRef(t)
      tRef.current = t
      const addMenuRef = useRef(null)
      const addButtonRef = useRef(null)
      const presentRef = useRef(null)
      const downloadRef = useRef(null)
      const promptRef = useRef(null)
      const stageAreaRef = useRef(null)

      const changeEditingKey = (next) => {
        editingRef.current = next
        setEditingKey(next)
      }

      const adopt = useCallback((next, origin = 'local', explicitSelected) => {
        if (next === null) {
          deckRef.current = null
          selectedIdRef.current = null
          selectedIdsRef.current = []
          selectionAnchorRef.current = null
          setDeck(null)
          setSelectedId(null)
          setSelectedIds([])
          return
        }
        if (origin === 'server' && (editingRef.current !== null || dragStateRef.current !== null)) return
        const current = deckRef.current
        if (origin === 'server' && current !== null && next.version < current.version) return
        deckRef.current = next
        setDeck(next)
        const valid = new Set(next.slides.map((slide) => slide.id))
        let activeId
        let selection
        if (explicitSelected !== undefined) {
          activeId = next.slides[explicitSelected]?.id ?? next.slides[0]?.id ?? null
          selection = activeId === null ? [] : [activeId]
          selectionAnchorRef.current = activeId
        } else {
          const previousActive = selectedIdRef.current
          const activeKept = previousActive !== null && valid.has(previousActive)
          activeId = activeKept ? previousActive : (next.slides[0]?.id ?? null)
          if (activeKept) {
            selection = selectedIdsRef.current.filter((id) => valid.has(id))
            if (selection.length === 0) selection = activeId === null ? [] : [activeId]
            else if (!selection.includes(activeId)) selection = [activeId, ...selection]
          } else {
            selection = activeId === null ? [] : [activeId]
          }
          if (selectionAnchorRef.current === null || !valid.has(selectionAnchorRef.current)) {
            selectionAnchorRef.current = activeId
          }
        }
        selectedIdRef.current = activeId
        selectedIdsRef.current = selection
        setSelectedId(activeId)
        setSelectedIds(selection)
        if (origin === 'server' && waitingRef.current && next.version !== waitingBaseRef.current) {
          waitingRef.current = false
          waitingBaseRef.current = 0
          setWaiting(false)
          setNotice(tRef.current('notice.aiUpdated'))
        }
      }, [])

      useEffect(() => {
        editingRef.current = editingKey
      }, [editingKey])

      useEffect(() => {
        let alive = true
        setLoading(true)
        setError('')
        setLoadError('')
        setSyncError('')
        setLoadedFor(null)
        setDeck(null)
        deckRef.current = null
        selectedIdRef.current = null
        selectedIdsRef.current = []
        selectionAnchorRef.current = null
        suppressThumbnailClickRef.current = null
        setSelectedId(null)
        setSelectedIds([])
        changeEditingKey(null)
        editingRef.current = null
        setWaiting(false)
        waitingRef.current = false
        waitingBaseRef.current = 0
        setNotice('')
        setAddMenu(false)
        setPendingDelete(false)
        setDragState(null)
        setDropTarget(null)
        dragStateRef.current = null
        dragSuppressUntilRef.current = 0
        setPresenting(false)
        ;(async () => {
          try {
            const result = await apiGet(`deck${sessionQuery(sessionId)}`)
            if (!alive) return
            adopt(result.deck, 'server')
            setLoadError('')
            setLoading(false)
            setLoadedFor(sessionId)
          } catch (failure) {
            if (!alive) return
            setLoadError(explain(failure, tRef.current, 'error.load'))
            setLoading(false)
            setLoadedFor(sessionId)
          }
        })()
        return () => { alive = false }
      }, [sessionId, reloadNonce, adopt])

      useEffect(() => {
        if (!visible || loadedFor !== sessionId) return undefined
        let stopped = false
        let timer
        let running = false

        const schedule = () => {
          if (stopped) return
          timer = setTimeout(tick, waitingRef.current ? 1000 : 2800)
        }

        const tick = async () => {
          if (stopped || running) return
          running = true
          try {
            if (!busyRef.current && editingRef.current === null && dragStateRef.current === null) {
              const result = await apiGet(`deck${sessionQuery(sessionId)}`)
              if (stopped) return
              if (busyRef.current || editingRef.current !== null || dragStateRef.current !== null) return
              setSyncError('')
              setLoadError('')
              const next = result.deck
              const current = deckRef.current
              if (next === null) {
                if (current !== null) adopt(null, 'server')
              } else if (current === null || next.version >= current.version) {
                const changed = current === null
                  || next.version > current.version
                  || next.exportedVersion !== current.exportedVersion
                  || next.exportPath !== current.exportPath
                if (changed) adopt(next, 'server')
              }
            }
          } catch {
            if (!stopped) setSyncError(tRef.current('status.syncFailed'))
          } finally {
            running = false
            if (!stopped) schedule()
          }
        }

        timer = setTimeout(tick, waitingRef.current ? 350 : 1600)
        const wake = () => {
          if (stopped || running || document.visibilityState !== 'visible') return
          clearTimeout(timer)
          void tick()
        }
        window.addEventListener('focus', wake)
        document.addEventListener('visibilitychange', wake)
        return () => {
          stopped = true
          clearTimeout(timer)
          window.removeEventListener('focus', wake)
          document.removeEventListener('visibilitychange', wake)
        }
      }, [sessionId, visible, editingKey, waiting, loadedFor, adopt])

      useEffect(() => {
        if (!waiting) return undefined
        const timer = setTimeout(() => {
          waitingRef.current = false
          setWaiting(false)
        }, 60_000)
        return () => clearTimeout(timer)
      }, [waiting])

      useEffect(() => {
        if (!waiting) {
          sawRunningRef.current = false
          return
        }
        if (sessionRunning === true) {
          sawRunningRef.current = true
          return
        }
        if (sessionRunning === false && sawRunningRef.current) {
          sawRunningRef.current = false
          waitingRef.current = false
          setWaiting(false)
        }
      }, [sessionRunning, waiting])

      useEffect(() => {
        if (notice === '') return undefined
        const timer = setTimeout(() => setNotice(''), 5200)
        return () => clearTimeout(timer)
      }, [notice])

      useEffect(() => {
        setPendingDelete(false)
      }, [selectedId, selectedIds, deck?.version])

      useEffect(() => {
        if (!addMenu) return undefined
        const close = (event) => {
          if (addMenuRef.current && !addMenuRef.current.contains(event.target)) setAddMenu(false)
        }
        const key = (event) => {
          if (event.key === 'Escape') {
            event.preventDefault()
            event.stopPropagation()
            setAddMenu(false)
            requestAnimationFrame(() => addButtonRef.current?.focus())
          }
        }
        document.addEventListener('pointerdown', close)
        document.addEventListener('keydown', key)
        return () => {
          document.removeEventListener('pointerdown', close)
          document.removeEventListener('keydown', key)
        }
      }, [addMenu])

      useEffect(() => {
        const prompt = promptRef.current
        if (!prompt) return
        prompt.style.height = 'auto'
        prompt.style.height = `${Math.min(118, Math.max(38, prompt.scrollHeight))}px`
      }, [promptText])


      const selectedIndex = useMemo(() => {
        if (deck === null) return 0
        const found = deck.slides.findIndex((slide) => slide.id === selectedId)
        return found >= 0 ? found : 0
      }, [deck, selectedId])
      const currentSlide = deck?.slides[selectedIndex] ?? null
      const selectedCount = selectedIds.length

      useEffect(() => {
        if (presenting && currentSlide === null) setPresenting(false)
      }, [presenting, currentSlide])

      useLayoutEffect(() => {
        if (!presenting) return undefined
        const element = presentRef.current
        if (!element) return undefined
        if (typeof element.showModal === 'function') {
          if (!element.open) {
            try {
              element.showModal()
            } catch {
              // Another modal may be open; fall back to the attribute below.
              try { element.setAttribute('open', '') } catch {}
            }
          }
        } else {
          try { element.setAttribute('open', '') } catch {}
        }
        if (typeof element.requestFullscreen === 'function' && document.fullscreenElement !== element) {
          try {
            const request = element.requestFullscreen()
            if (request && typeof request.catch === 'function') request.catch(() => {})
          } catch {
            // The modal dialog is already in the top layer; fullscreen is best-effort.
          }
        }
        const onFullscreenChange = () => {
          if (document.fullscreenElement === null) setPresenting(false)
        }
        document.addEventListener('fullscreenchange', onFullscreenChange)
        return () => document.removeEventListener('fullscreenchange', onFullscreenChange)
      }, [presenting, currentSlide?.id])

      const selectThumbnail = (slideId, modifiers) => {
        if (deck === null) return
        document.activeElement?.blur?.()
        changeEditingKey(null)
        setAddMenu(false)
        setPendingDelete(false)
        const ids = deck.slides.map((slide) => slide.id)
        if (!ids.includes(slideId)) return
        const currentActive = selectedIdRef.current
        const currentSelection = selectedIdsRef.current

        if (modifiers.shiftKey) {
          let anchor = selectionAnchorRef.current
          if (anchor === null || !ids.includes(anchor)) {
            anchor = currentActive !== null && ids.includes(currentActive) ? currentActive : slideId
          }
          const anchorIndex = ids.indexOf(anchor)
          const clickedIndex = ids.indexOf(slideId)
          const start = Math.min(anchorIndex, clickedIndex)
          const end = Math.max(anchorIndex, clickedIndex)
          const range = ids.slice(start, end + 1)
          selectionAnchorRef.current = anchor
          selectedIdsRef.current = range
          selectedIdRef.current = slideId
          setSelectedIds(range)
          setSelectedId(slideId)
          return
        }

        if (modifiers.ctrlKey || modifiers.metaKey) {
          const chosen = new Set(currentSelection)
          if (chosen.has(slideId)) {
            if (chosen.size === 1) return
            chosen.delete(slideId)
            const next = ids.filter((id) => chosen.has(id))
            selectedIdsRef.current = next
            setSelectedIds(next)
            if (currentActive === slideId) {
              const index = ids.indexOf(slideId)
              const replacement = next.find((id) => ids.indexOf(id) > index) ?? next[next.length - 1]
              selectedIdRef.current = replacement
              setSelectedId(replacement)
            }
            selectionAnchorRef.current = slideId
            return
          }
          chosen.add(slideId)
          const next = ids.filter((id) => chosen.has(id))
          selectedIdsRef.current = next
          selectionAnchorRef.current = slideId
          selectedIdRef.current = slideId
          setSelectedIds(next)
          setSelectedId(slideId)
          return
        }

        selectionAnchorRef.current = slideId
        selectedIdsRef.current = [slideId]
        selectedIdRef.current = slideId
        setSelectedIds([slideId])
        setSelectedId(slideId)
      }

      const mutate = (operation, options = {}) => {
        if (mutationCountRef.current === 0) {
          setError('')
          changeEditingKey(null)
          setAddMenu(false)
        }
        mutationCountRef.current += 1
        busyRef.current = true
        setBusy(true)
        const task = mutationQueueRef.current.catch(() => {}).then(async () => {
          setError('')
          try {
            const result = await apiPost('mutate', {
              sessionId,
              expectedVersion: deckRef.current?.version,
              operation,
            })
            adopt(result.deck, 'local', options.keepSelection ? undefined : result.selected)
            setPendingDelete(false)
            setLoadError('')
            setNotice(t('notice.saved'))
            return true
          } catch (failure) {
            if (failure.code === 'version-conflict') {
              setError(t('error.versionConflict'))
              try {
                const latest = await apiGet(`deck${sessionQuery(sessionId)}`)
                if (latest.deck !== null) adopt(latest.deck, 'server')
              } catch {
                // The error banner already explains the conflict.
              }
            } else {
              setError(explain(failure, t))
            }
            return false
          }
        }).finally(() => {
          mutationCountRef.current -= 1
          if (mutationCountRef.current === 0) {
            busyRef.current = false
            setBusy(false)
          }
        })
        mutationQueueRef.current = task
        return task
      }

      const clearDragState = () => {
        dragStateRef.current = null
        setDragState(null)
        setDropTarget(null)
      }

      const dropTargetFor = (rail, clientY, movingIds) => {
        const currentDeck = deckRef.current
        if (!rail || currentDeck === null) return null
        const buttons = rail.querySelectorAll('[data-slide-index]')
        if (buttons.length === 0) return null
        let candidate = null
        for (const button of buttons) {
          const rect = button.getBoundingClientRect()
          if (clientY < rect.top + rect.height / 2) {
            candidate = { index: Number(button.getAttribute('data-slide-index')), side: 'before' }
            break
          }
        }
        if (candidate === null) {
          const last = buttons[buttons.length - 1]
          candidate = { index: Number(last.getAttribute('data-slide-index')), side: 'after' }
        }
        const targetSlide = currentDeck.slides[candidate.index]
        if (!targetSlide || movingIds.includes(targetSlide.id)) return null
        return candidate
      }

      const handleDragStart = (event, slide) => {
        if (deck === null || busyRef.current) {
          event.preventDefault()
          return
        }
        document.activeElement?.blur?.()
        const currentSelection = selectedIdsRef.current
        let ids
        if (currentSelection.includes(slide.id)) {
          ids = deck.slides.filter((item) => currentSelection.includes(item.id)).map((item) => item.id)
        } else {
          ids = [slide.id]
          selectedIdsRef.current = ids
          selectionAnchorRef.current = slide.id
          selectedIdRef.current = slide.id
          setSelectedIds(ids)
          setSelectedId(slide.id)
        }
        if (selectedIdRef.current !== slide.id) {
          selectedIdRef.current = slide.id
          setSelectedId(slide.id)
        }
        selectionAnchorRef.current = slide.id
        dragStateRef.current = { ids }
        setDragState({ ids })
        setDropTarget(null)
        dragSuppressUntilRef.current = Date.now() + 1000
        changeEditingKey(null)
        setAddMenu(false)
        setPendingDelete(false)
        try {
          event.dataTransfer.effectAllowed = 'move'
          event.dataTransfer.setData('text/plain', ids.join(','))
        } catch {
          // Some embedded webviews expose a reduced dataTransfer; the drag
          // still works while dragStateRef is alive.
        }
      }

      const handleDragEnd = () => {
        dragSuppressUntilRef.current = Date.now() + 250
        clearDragState()
      }

      const handleRailDragOver = (event) => {
        const active = dragStateRef.current
        if (active === null) return
        event.preventDefault()
        try {
          event.dataTransfer.dropEffect = 'move'
        } catch {
          // Ignore a reduced dataTransfer.
        }
        const rail = event.currentTarget
        const rect = rail.getBoundingClientRect()
        if (event.clientY < rect.top + 28) rail.scrollTop -= 12
        else if (event.clientY > rect.bottom - 28) rail.scrollTop += 12
        const target = dropTargetFor(rail, event.clientY, active.ids)
        setDropTarget((previous) => {
          if (target === null) return previous === null ? previous : null
          if (previous !== null && previous.index === target.index && previous.side === target.side) return previous
          return target
        })
      }

      const handleRailDragLeave = (event) => {
        if (event.currentTarget.contains(event.relatedTarget)) return
        setDropTarget(null)
      }

      const handleRailDrop = (event) => {
        const active = dragStateRef.current
        if (active === null) return
        event.preventDefault()
        const currentDeck = deckRef.current
        if (currentDeck === null) {
          clearDragState()
          return
        }
        const target = dropTargetFor(event.currentTarget, event.clientY, active.ids)
        const selected = new Set(active.ids)
        clearDragState()
        if (target === null) return
        const targetSlide = currentDeck.slides[target.index]
        if (!targetSlide || selected.has(targetSlide.id)) return
        const moving = currentDeck.slides.filter((slide) => selected.has(slide.id))
        const remaining = currentDeck.slides.filter((slide) => !selected.has(slide.id))
        const targetIndex = remaining.findIndex((slide) => slide.id === targetSlide.id)
        if (targetIndex < 0) return
        const insertAt = targetIndex + (target.side === 'after' ? 1 : 0)
        const order = [
          ...remaining.slice(0, insertAt),
          ...moving,
          ...remaining.slice(insertAt),
        ].map((slide) => slide.id)
        if (order.every((id, index) => id === currentDeck.slides[index].id)) return
        void mutate({ type: 'reorder_slides', order }, { keepSelection: true })
      }

      const handleThumbnailClick = (event, slide) => {
        if (Date.now() < dragSuppressUntilRef.current) return
        const suppressed = suppressThumbnailClickRef.current
        if (suppressed !== null && suppressed.id === slide.id && Date.now() < suppressed.until) {
          suppressThumbnailClickRef.current = null
          return
        }
        selectThumbnail(slide.id, event)
      }

      const onField = (path, value) => {
        if (deckRef.current === null) return
        void mutate({ type: 'set_field', slide: selectedIndex + 1, path, value }, { keepSelection: true })
      }

      const commitTitle = (value) => {
        const next = value.trim()
        if (next === '') {
          setError(t('error.titleEmpty'))
          return
        }
        if (next === deckRef.current?.title) return
        void mutate({ type: 'set_title', title: next }, { keepSelection: true })
      }

      const createBlank = () => {
        const cover = starterSlides.cover
        void mutate({ type: 'new_deck', title: cover.title, slide: cover })
      }

      const addSlide = (layout) => {
        setAddMenu(false)
        void mutate({ type: 'add_slide', layout, after: selectedIndex + 1, data: starterSlides[layout] })
      }

      const duplicateSlide = () => {
        if (selectedIdsRef.current.length > 1) return
        void mutate({ type: 'duplicate_slide', slide: selectedIndex + 1 })
      }

      const selectedSlideNumbers = () => {
        if (deck === null) return []
        const chosen = new Set(selectedIdsRef.current)
        const positions = []
        deck.slides.forEach((slide, index) => {
          if (chosen.has(slide.id)) positions.push(index + 1)
        })
        return positions
      }

      const deleteSlide = () => {
        if (deck === null) return
        const positions = selectedSlideNumbers()
        if (positions.length === 0) {
          setError(t('error.noSelection'))
          return
        }
        if (positions.length >= deck.slides.length) {
          setError(t('error.deleteLast'))
          return
        }
        setPendingDelete(true)
      }

      const confirmDelete = () => {
        const positions = selectedSlideNumbers()
        setPendingDelete(false)
        if (positions.length === 0) {
          setError(t('error.noSelection'))
          return
        }
        void mutate({ type: 'delete_slides', slides: positions })
      }

      const moveSlide = (direction) => {
        if (deck === null || selectedIdsRef.current.length > 1) return
        const target = selectedIndex + 1 + direction
        if (target < 1 || target > deck.slides.length) return
        void mutate({ type: 'move_slide', slide: selectedIndex + 1, to: target })
      }

      const cycleTheme = () => {
        if (deck === null) return
        const next = THEME_ORDER[(THEME_ORDER.indexOf(deck.theme) + 1) % THEME_ORDER.length]
        void mutate({ type: 'set_theme', theme: next }, { keepSelection: true })
      }

      const exportDeck = async () => {
        if (exportingRef.current || busyRef.current || deckRef.current === null) return
        exportingRef.current = true
        setExporting(true)
        setError('')
        try {
          const result = await apiPost('export', { sessionId })
          adopt(result.deck, 'local')
          const response = await fetch(apiUrl(`download?sessionId=${encodeURIComponent(sessionId)}`), {
            credentials: 'same-origin',
          })
          if (!response.ok) {
            let message = `HTTP ${response.status}`
            try {
              const failure = await response.json()
              if (failure?.message) message = failure.message
            } catch {
              // Keep the HTTP status.
            }
            throw new Error(message)
          }
          const blob = await response.blob()
          const objectUrl = URL.createObjectURL(blob)
          const anchor = downloadRef.current
          if (!anchor) {
            URL.revokeObjectURL(objectUrl)
            throw new Error('The download link is unavailable.')
          }
          anchor.href = objectUrl
          anchor.download = result.fileName ?? 'presentation.pptx'
          anchor.click()
          setTimeout(() => URL.revokeObjectURL(objectUrl), 10_000)
          if (result.relativePath) setNotice(t('notice.exported', { path: result.relativePath }))
        } catch (failure) {
          setError(t('error.export', { message: failure.message }))
        } finally {
          exportingRef.current = false
          setExporting(false)
        }
      }

      const sendPrompt = async (preset) => {
        const text = String(preset ?? promptText).trim()
        if (text === '' || promptBusyRef.current) return
        promptBusyRef.current = true
        setPromptBusy(true)
        setError('')
        try {
          await apiPost('prompt', {
            sessionId,
            text,
            lang: uiLang,
            ...(deckRef.current === null ? {} : { slide: selectedIndex + 1 }),
          })
          setPromptText('')
          waitingBaseRef.current = deckRef.current?.version ?? 0
          waitingRef.current = true
          setWaiting(true)
          setNotice(t('notice.sent'))
        } catch (failure) {
          setError(t('error.send', { message: failure.message }))
        } finally {
          promptBusyRef.current = false
          setPromptBusy(false)
        }
      }

      const enterPresentation = () => {
        if (deckRef.current === null) return
        changeEditingKey(null)
        setAddMenu(false)
        setPresenting(true)
      }

      const closePresentation = () => {
        const dialog = presentRef.current
        if (document.fullscreenElement && document.fullscreenElement === dialog) {
          try {
            const exit = document.exitFullscreen()
            if (exit && typeof exit.catch === 'function') exit.catch(() => {})
          } catch {
            // Already out of fullscreen.
          }
        }
        if (dialog && dialog.open) {
          try { dialog.close() } catch {}
        }
        setPresenting(false)
      }

      const stepSlide = (direction) => {
        if (deckRef.current === null) return
        const slides = deckRef.current.slides
        const found = slides.findIndex((slide) => slide.id === selectedId)
        const index = Math.max(0, Math.min(slides.length - 1, (found < 0 ? 0 : found) + direction))
        const id = slides[index].id
        selectedIdRef.current = id
        selectedIdsRef.current = [id]
        selectionAnchorRef.current = id
        setSelectedId(id)
        setSelectedIds([id])
      }

      useEffect(() => {
        if (!presenting) return undefined
        const onKey = (event) => {
          const target = event.target
          const onControl = Boolean(target && typeof target.closest === 'function'
            && target.closest('button, a, input, textarea, select, [contenteditable="true"]'))
          if (event.key === ' ' && onControl) return
          if (event.key === 'ArrowRight' || event.key === 'PageDown' || event.key === ' ') {
            event.preventDefault()
            event.stopPropagation()
            stepSlide(1)
          } else if (event.key === 'ArrowLeft' || event.key === 'PageUp') {
            event.preventDefault()
            event.stopPropagation()
            stepSlide(-1)
          } else if (event.key === 'Escape') {
            event.preventDefault()
            event.stopPropagation()
            closePresentation()
          }
        }
        window.addEventListener('keydown', onKey, true)
        return () => window.removeEventListener('keydown', onKey, true)
      }, [presenting, selectedId, deck])

      const loadingNow = loading || loadedFor !== sessionId
      const theme = deck ? (SLIDE_THEMES[deck.theme] ?? SLIDE_THEMES.forest) : SLIDE_THEMES.forest
      let statusText = t('guide.description')
      let statusTitle = ''
      if (loadingNow) {
        statusText = t('loading')
      } else if (loadError) {
        statusText = ''
      } else if (waiting) {
        statusText = deck ? t('status.ai') : t('status.generating')
      } else if (syncError) {
        statusText = syncError
      } else if (notice) {
        statusText = notice
        statusTitle = notice
      } else if (deck) {
        statusText = deck.exportedVersion === deck.version ? t('status.exported') : t('status.unsaved')
      } else if (error) {
        statusText = ''
      }

      const topbar = h('div', { className: 'dsppt-topbar' },
        h('div', { className: 'dsppt-brand', 'aria-hidden': 'true' }, h(Icon, { name: 'slide', size: 17 })),
        h('div', { className: 'dsppt-title-wrap' },
          deck
            ? h(EditableText, {
                value: deck.title,
                editKey: 'deck-title',
                editingKey,
                setEditingKey: changeEditingKey,
                onCommit: commitTitle,
                className: 'dsppt-deck-name dsppt-editable',
                placeholder: t('toolbar.title'),
                tooltip: t('hint.doubleClick'),
                multiline: false,
                singleLine: true,
              })
            : h('div', { className: 'dsppt-deck-name' }, t('toolbar.title')),
          statusText ? h('div', { className: 'dsppt-subtitle', 'aria-live': 'polite', title: statusTitle }, statusText) : null,
        ),
        deck ? h('div', { className: 'dsppt-top-actions' },
          h('button', {
            type: 'button', className: 'dsppt-btn dsppt-btn-quiet', onClick: cycleTheme, disabled: busy,
            title: t('btn.theme'), 'aria-label': `${t('btn.theme')}: ${t(`theme.${deck.theme}`)}`,
          },
            h('span', { className: 'dsppt-theme-dot', style: { background: theme.accent } }),
            h('span', { className: 'dsppt-btn-label' }, t(`theme.${deck.theme}`)),
          ),
          h('button', {
            type: 'button', className: 'dsppt-btn dsppt-btn-quiet', onClick: enterPresentation,
            title: t('btn.play'), 'aria-label': t('btn.play'),
          },
            h(Icon, { name: 'play', size: 14 }), h('span', { className: 'dsppt-btn-label' }, t('btn.play')),
          ),
          h('button', {
            type: 'button', className: 'dsppt-btn dsppt-btn-primary', onClick: () => { void exportDeck() },
            disabled: exporting || busy, title: t('btn.export'), 'aria-label': t('btn.export'),
          },
            h(Icon, { name: 'download', size: 14 }),
            h('span', { className: 'dsppt-btn-label' }, exporting ? t('btn.exporting') : t('btn.export')),
          ),
        ) : null,
      )

      let body
      if (loadingNow) {
        body = h('div', { className: 'dsppt-state', key: 'loading' },
          h('div', { className: 'dsppt-spinner', 'aria-hidden': 'true' }),
          h('p', { className: 'dsppt-state-text' }, t('loading')),
        )
      } else if (!deck && loadError) {
        body = h('div', { className: 'dsppt-state', key: 'error' },
          h('div', { className: 'dsppt-state-icon', 'aria-hidden': 'true' }, '!'),
          h('h2', { className: 'dsppt-state-title' }, t('error.title')),
          h('p', { className: 'dsppt-state-text' }, loadError),
          h('div', { className: 'dsppt-state-actions' },
            h('button', { type: 'button', className: 'dsppt-btn dsppt-btn-primary', onClick: () => setReloadNonce((n) => n + 1) },
              h(Icon, { name: 'refresh', size: 14 }), t('error.retry'),
            ),
            h('button', { type: 'button', className: 'dsppt-btn dsppt-btn-soft', onClick: createBlank, disabled: busy },
              h(Icon, { name: 'plus', size: 14 }), t('empty.blank'),
            ),
          ),
        )
      } else if (!deck) {
        body = h('div', { className: 'dsppt-empty', key: 'empty' },
          h('div', { className: 'dsppt-empty-art', 'aria-hidden': 'true' },
            h('div', { className: 'dsppt-empty-slide is-back' }),
            h('div', { className: 'dsppt-empty-slide is-mid' }),
            h('div', { className: 'dsppt-empty-slide is-front' }, h(Icon, { name: 'slide', size: 30 })),
          ),
          h('h2', { className: 'dsppt-empty-title' }, t('empty.title')),
          h('p', { className: 'dsppt-empty-text' }, t('empty.description')),
          h('button', { type: 'button', className: 'dsppt-btn dsppt-btn-soft', onClick: createBlank, disabled: busy },
            h(Icon, { name: 'plus', size: 14 }), t('empty.blank'),
          ),
          h('p', { className: 'dsppt-empty-hint' }, t('empty.blankHint')),
        )
      } else {
        const slides = deck.slides
        body = h('div', { className: 'dsppt-body', key: 'ready' },
          h('div', {
            className: 'dsppt-rail', role: 'group', 'aria-label': t('tab.title'),
            onDragOver: handleRailDragOver, onDrop: handleRailDrop, onDragLeave: handleRailDragLeave,
          },
            slides.map((slide, index) => {
              const isSelected = selectedIds.includes(slide.id)
              const isCurrent = slide.id === currentSlide?.id
              const isDragging = dragState !== null && dragState.ids.includes(slide.id)
              const dropHere = dropTarget !== null && dropTarget.index === index
              return h('button', {
                type: 'button', key: slide.id,
                'data-slide-index': index,
                draggable: !busy,
                'aria-current': isCurrent ? 'true' : undefined,
                'aria-pressed': isSelected,
                'aria-label': `${t('slide.count', { current: index + 1, total: slides.length })}${slide.title ? `: ${slide.title}` : ''}`,
                className: 'dsppt-thumb'
                  + (isSelected ? ' is-selected' : '')
                  + (isCurrent ? ' is-current' : '')
                  + (isDragging ? ' is-dragging' : '')
                  + (dropHere ? (dropTarget.side === 'before' ? ' is-drop-before' : ' is-drop-after') : ''),
                title: t('slide.count', { current: index + 1, total: slides.length }),
                onClick: (event) => handleThumbnailClick(event, slide),
                onContextMenu: (event) => {
                  if (!event.ctrlKey) return
                  event.preventDefault()
                  selectThumbnail(slide.id, event)
                  suppressThumbnailClickRef.current = { id: slide.id, until: Date.now() + 350 }
                },
                onDragStart: (event) => handleDragStart(event, slide),
                onDragEnd: handleDragEnd,
              },
                h(ScaledSlide, { className: 'dsppt-thumb-stage', label: `${t('slide.count', { current: index + 1, total: slides.length })}` },
                  h(SlideView, {
                    slide, index, deckTitle: deck.title, themeId: deck.theme, editable: false,
                    t, slidePrefix: `${deck.id}:${slide.id}`,
                  }),
                ),
                h('span', { className: 'dsppt-thumb-num' }, String(index + 1)),
              )
            }),
          ),
          h('div', { className: 'dsppt-main' },
            h('div', { className: 'dsppt-stage-area', ref: stageAreaRef },
              h(ScaledSlide, { className: 'dsppt-main-stage', interactive: true },
                h(SlideView, {
                  slide: currentSlide, index: selectedIndex, deckTitle: deck.title, themeId: deck.theme,
                  editable: true, editingKey, setEditingKey: changeEditingKey, onField, t,
                  slidePrefix: `${deck.id}:${currentSlide?.id ?? selectedIndex}`,
                }),
              ),
            ),
            h('div', { className: 'dsppt-footline' },
              h('div', { className: 'dsppt-hint-group' },
                h('span', { className: 'dsppt-hint' }, t('hint.doubleClick')),
                h('span', { className: 'dsppt-hint' }, t('hint.multiSelect')),
              ),
              h('span', { className: 'dsppt-disclaimer' }, t('disclaimer')),
            ),
            h('div', { className: 'dsppt-actions' },
              h('div', { className: 'dsppt-add-wrap', ref: addMenuRef },
                h('button', {
                  type: 'button', ref: addButtonRef, className: 'dsppt-iconbtn', onClick: () => setAddMenu((open) => !open),
                  disabled: busy, 'aria-expanded': addMenu,
                  title: t('btn.add'), 'aria-label': t('btn.add'),
                }, h(Icon, { name: 'plus', size: 16 })),
                addMenu ? h('div', { className: 'dsppt-menu', role: 'group', 'aria-label': t('menu.addTitle') },
                  h('div', { className: 'dsppt-menu-title' }, t('menu.addTitle')),
                  h('div', { className: 'dsppt-menu-grid' },
                    LAYOUTS.map(([layout, key], itemIndex) => h('button', {
                      type: 'button', className: 'dsppt-menu-item', key: layout, autoFocus: itemIndex === 0,
                      onClick: () => addSlide(layout),
                    }, t(key)),
                    ),
                  ),
                ) : null,
              ),
              h('button', {
                type: 'button', className: 'dsppt-iconbtn', onClick: duplicateSlide, disabled: busy || selectedCount > 1,
                title: selectedCount > 1 ? t('btn.singleOnly') : t('btn.duplicate'),
                'aria-label': selectedCount > 1 ? t('btn.singleOnly') : t('btn.duplicate'),
              }, h(Icon, { name: 'copy', size: 16 })),
              h('button', {
                type: 'button', className: 'dsppt-iconbtn', onClick: deleteSlide,
                disabled: busy || selectedCount === 0 || selectedCount >= slides.length,
                title: selectedCount >= slides.length
                  ? t('error.deleteLast')
                  : selectedCount > 1 ? t('btn.deleteSelected', { count: selectedCount }) : t('btn.delete'),
                'aria-label': selectedCount >= slides.length
                  ? t('error.deleteLast')
                  : selectedCount > 1 ? t('btn.deleteSelected', { count: selectedCount }) : t('btn.delete'),
              }, h(Icon, { name: 'trash', size: 16 })),
              h('span', { className: 'dsppt-action-sep', 'aria-hidden': 'true' }),
              h('button', {
                type: 'button', className: 'dsppt-iconbtn', onClick: () => moveSlide(-1),
                disabled: busy || selectedCount > 1 || selectedIndex <= 0,
                title: selectedCount > 1 ? t('btn.singleOnly') : t('btn.up'),
                'aria-label': selectedCount > 1 ? t('btn.singleOnly') : t('btn.up'),
              }, h(Icon, { name: 'up', size: 16 })),
              h('button', {
                type: 'button', className: 'dsppt-iconbtn', onClick: () => moveSlide(1),
                disabled: busy || selectedCount > 1 || selectedIndex >= slides.length - 1,
                title: selectedCount > 1 ? t('btn.singleOnly') : t('btn.down'),
                'aria-label': selectedCount > 1 ? t('btn.singleOnly') : t('btn.down'),
              }, h(Icon, { name: 'down', size: 16 })),
              h('div', { className: 'dsppt-pagecount' },
                t('slide.count', { current: selectedIndex + 1, total: slides.length })
                + (selectedCount > 1 ? ` · ${t('selection.count', { count: selectedCount })}` : ''),
              ),
            ),
            pendingDelete ? h('div', {
              className: 'dsppt-confirm', role: 'group',
              'aria-label': selectedCount > 1 ? t('confirm.deleteSelected', { count: selectedCount }) : t('confirm.delete'),
              onKeyDown: (event) => {
                if (event.key === 'Escape') {
                  event.preventDefault()
                  event.stopPropagation()
                  setPendingDelete(false)
                }
              },
            },
              h('span', { className: 'dsppt-confirm-text', 'aria-live': 'assertive' },
                selectedCount > 1 ? t('confirm.deleteSelected', { count: selectedCount }) : t('confirm.delete'),
              ),
              h('button', { type: 'button', className: 'dsppt-btn dsppt-btn-quiet', autoFocus: true, onClick: () => setPendingDelete(false) }, t('btn.cancel')),
              h('button', { type: 'button', className: 'dsppt-btn dsppt-btn-danger', onClick: confirmDelete, disabled: busy }, t('btn.deleteConfirm')),
            ) : null,
          ),
        )
      }

      const showComposer = !loadingNow && (deck !== null || !loadError)
      const chips = deck
        ? [
            t('chips.simplify'), t('chips.data'), t('chips.layout'), t('chips.polish'),
          ]
        : [t('chips.generate1'), t('chips.generate2')]

      const composer = showComposer ? h('div', { className: 'dsppt-composer' },
        h('div', { className: 'dsppt-chips' },
          chips.map((text) => h('button', {
            type: 'button', key: text, className: 'dsppt-chip', onClick: () => { void sendPrompt(text) },
            disabled: promptBusy || busy,
          }, h(Icon, { name: 'spark', size: 12 }), text)),
        ),
        h('div', { className: 'dsppt-prompt-row' },
          h('textarea', {
            ref: promptRef, className: 'dsppt-prompt', rows: 1,
            value: promptText,
            placeholder: deck ? t('prompt.placeholder') : t('prompt.placeholderEmpty'),
            'aria-label': deck ? t('prompt.placeholder') : t('prompt.placeholderEmpty'),
            onChange: (event) => setPromptText(event.target.value),
            onKeyDown: (event) => {
              if (event.nativeEvent?.isComposing) return
              if (event.key === 'Enter' && !event.shiftKey) {
                event.preventDefault()
                void sendPrompt()
              }
            },
          }),
          h('button', {
            type: 'button', className: 'dsppt-send', onClick: () => { void sendPrompt() },
            disabled: promptBusy || promptText.trim() === '',
            title: t('prompt.send'), 'aria-label': t('prompt.send'),
          }, h(Icon, { name: 'send', size: 15 }), h('span', { className: 'dsppt-btn-label' }, promptBusy ? t('prompt.busy') : t('prompt.send'))),
        ),
      ) : null

      const present = presenting && currentSlide ? h('dialog', {
        ref: presentRef, className: 'dsppt-present', 'aria-label': t('tab.title'),
        onClose: () => {
          const dialog = presentRef.current
          if (dialog && document.fullscreenElement === dialog) {
            try {
              const exit = document.exitFullscreen()
              if (exit && typeof exit.catch === 'function') exit.catch(() => {})
            } catch {
              // The browser already left fullscreen.
            }
          }
          setPresenting(false)
        },
      },
        h('div', { className: 'dsppt-present-inner' },
          h(ScaledSlide, { className: 'dsppt-present-stage', interactive: true },
            h(SlideView, {
              slide: currentSlide, index: selectedIndex, deckTitle: deck?.title ?? '', themeId: deck?.theme,
              editable: false, t, slidePrefix: `present:${sessionId}:${currentSlide.id}`,
            }),
          ),
        ),
        h('div', { className: 'dsppt-present-bar' },
          h('button', {
            type: 'button', className: 'dsppt-present-btn', onClick: () => stepSlide(-1),
            disabled: selectedIndex <= 0, title: t('btn.prev'), 'aria-label': t('btn.prev'),
          }, h(Icon, { name: 'left', size: 18 })),
          h('span', { className: 'dsppt-present-count' }, t('slide.count', { current: selectedIndex + 1, total: deck?.slides.length ?? 1 })),
          h('button', {
            type: 'button', className: 'dsppt-present-btn', onClick: () => stepSlide(1),
            disabled: selectedIndex >= (deck?.slides.length ?? 1) - 1, title: t('btn.next'), 'aria-label': t('btn.next'),
          }, h(Icon, { name: 'right', size: 18 })),
          h('button', {
            type: 'button', className: 'dsppt-present-close', onClick: closePresentation,
            title: t('btn.closePresent'), 'aria-label': t('btn.closePresent'),
          }, h(Icon, { name: 'close', size: 16 })),
        ),
        h('div', { className: 'dsppt-present-hint' }, t('present.hint')),
      ) : null

      return h('div', { className: 'dsppt-root' },
        h('style', null, CSS),
        topbar,
        waiting || exporting ? h('div', {
          className: 'dsppt-progress', role: 'progressbar',
          'aria-label': waiting ? (deck ? t('status.ai') : t('status.generating')) : t('btn.exporting'),
        }) : null,
        error ? h('div', { className: 'dsppt-banner', role: 'alert' },
          h('span', { className: 'dsppt-banner-text' }, error),
          h('button', {
            type: 'button', className: 'dsppt-banner-close', onClick: () => setError(''),
            'aria-label': t('error.dismiss'),
          }, h(Icon, { name: 'close', size: 14 })),
        ) : null,
        body,
        composer,
        present,
        h('a', { ref: downloadRef, style: { display: 'none' }, 'aria-hidden': 'true', tabIndex: -1 }),
      )
    }

    /** DSH's skill glyph, kept identical to the skill tool row. */
    function SkillOutlineGlyph({ size = 16 }) {
      return h('svg', {
        width: size, height: size, viewBox: '-.25 -.25 17 17', fill: 'none', strokeWidth: 1.3,
        'aria-hidden': 'true', focusable: 'false', style: { display: 'block', flex: 'none' },
      },
        h('path', {
          d: 'M4.57788 5.77124H10.7029', stroke: 'currentColor', vectorEffect: 'non-scaling-stroke',
        }),
        h('path', {
          d: 'M4.57788 8.89819H7.91879', stroke: 'currentColor', vectorEffect: 'non-scaling-stroke',
        }),
        h('path', {
          d: 'M12.1404 1.19446C12.9442 1.19446 13.6404 1.81999 13.6404 2.64465V8.89856H12.6404V2.64465C12.6404 2.42015 12.4411 2.19446 12.1404 2.19446H3.14038C2.83968 2.19446 2.64038 2.42015 2.64038 2.64465V13.0929C2.64082 13.3172 2.84001 13.5421 3.14038 13.5421H8.88159V14.5421H3.14038C2.33675 14.5421 1.6408 13.9172 1.64038 13.0929V2.64465C1.64038 1.81999 2.33651 1.19446 3.14038 1.19446H12.1404Z',
          fill: 'currentColor',
        }),
        h('path', {
          d: 'M12.0051 15.1056C12.0051 13.6395 10.8166 12.451 9.35059 12.451C10.8166 12.451 12.0051 11.2626 12.0051 9.79651C12.0051 11.2626 13.1936 12.451 14.6597 12.451C13.1936 12.451 12.0051 13.6395 12.0051 15.1056Z',
          stroke: 'currentColor', vectorEffect: 'non-scaling-stroke',
        }),
      )
    }

    /** DSH's composer chevron glyph. */
    function ChevronDownGlyph({ size = 14 }) {
      return h('svg', {
        width: size, height: size, viewBox: '1 1 14 14', fill: 'none', strokeWidth: 1,
        'aria-hidden': 'true', focusable: 'false', style: { display: 'block', flex: 'none' },
      },
        h('path', {
          d: 'M4 6L7.29289 9.29289C7.68342 9.68342 8.31658 9.68342 8.70711 9.29289L12 6',
          stroke: 'currentColor', vectorEffect: 'non-scaling-stroke',
        }),
      )
    }

    // Kept separate from the workspace stylesheet: the composer button must be
    // styled even while the right-sidebar workspace is closed.
    const SKILL_BUTTON_CSS = String.raw`
.dsppt-skillbtn{display:inline-flex;align-items:center;gap:4px;min-width:0;max-width:220px;height:28px;padding:0 4px 0 12px;border:none;border-radius:var(--dsw-radius-sm);outline:none;background:transparent;color:var(--dsw-alias-label-secondary);font:inherit;font-size:13px;line-height:20px;font-weight:500;white-space:nowrap;cursor:pointer;appearance:none}
.dsppt-skillbtn:focus-visible{box-shadow:0 0 0 2px var(--dsw-focus-ring-color,var(--dsw-alias-state-business-primary))}
.dsppt-skillbtn-icon{flex:none;display:inline-flex}
.dsppt-skillbtn-label{min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.dsppt-skillbtn-chevron{flex:none;display:inline-flex;color:var(--dsw-alias-label-caption)}
@media (hover:hover){.dsppt-skillbtn:hover{background:var(--dsw-alias-interactive-bg-hover)}}
`

    /** Compact composer control that opens the official '/skill' menu. */
    function PptSkillButton({ sessionId, useInput, inputActions, openSkillMenu, t }) {
      const draft = useInput(state => state?.draft ?? '')
      if (sessionId === undefined || inputActions === undefined) return null
      const onClick = () => {
        const span = inputActions.captureInsertion()
        openSkillMenu(sessionId, {
          trigger: '/', query: '', quoted: false,
          position: draft.slice(0, Math.max(0, span.start)).trim() === '' ? 'leading' : 'inline',
          span,
        })
      }
      return h(React.Fragment, null,
        h('style', null, SKILL_BUTTON_CSS),
        h('button', {
          type: 'button', className: 'dsppt-skillbtn',
          title: t('skillButton.title'), 'aria-label': t('skillButton.title'),
          'aria-haspopup': 'listbox',
          onMouseDown: (event) => { if (event.button === 0) event.preventDefault() },
          onClick,
        },
          h('span', { className: 'dsppt-skillbtn-icon' }, h(SkillOutlineGlyph, { size: 16 })),
          h('span', { className: 'dsppt-skillbtn-label' }, t('skillButton.label')),
          h('span', { className: 'dsppt-skillbtn-chevron' }, h(ChevronDownGlyph, { size: 14 })),
        ),
      )
    }

    const CSS = String.raw`
.dsppt-root{box-sizing:border-box;position:relative;display:flex;flex-direction:column;width:100%;height:100%;min-height:0;overflow:hidden;font-family:var(--dsw-font-family,"PingFang SC","Microsoft YaHei",system-ui,sans-serif);font-size:13px;line-height:1.45;color:var(--dsw-alias-label-primary);background:var(--dsw-alias-bg-base);container-type:inline-size}
.dsppt-root *{box-sizing:border-box}
.dsppt-root button{font-family:inherit}
.dsppt-topbar{flex:none;display:flex;align-items:center;gap:10px;min-width:0;padding:10px 12px;border-bottom:1px solid var(--dsw-alias-border-l1)}
.dsppt-brand{flex:none;display:flex;align-items:center;justify-content:center;width:30px;height:30px;border-radius:8px;color:var(--dsw-alias-brand-primary);background:var(--dsw-alias-bg-layer-2)}
.dsppt-title-wrap{flex:1;min-width:0;display:flex;flex-direction:column;gap:1px}
.dsppt-topbar .dsppt-editable:hover{outline:1px dashed var(--dsw-alias-border-l2);outline-offset:3px;border-radius:5px}
.dsppt-topbar .dsppt-editing{outline:2px solid var(--dsw-alias-brand-primary);outline-offset:3px;border-radius:5px;background:var(--dsw-alias-bg-layer-2)}
.dsppt-deck-name{min-width:0;margin:-1px -3px;padding:1px 3px;border-radius:5px;overflow:hidden;font-size:13.5px;font-weight:600;line-height:1.35;white-space:nowrap;text-overflow:ellipsis}
.dsppt-subtitle{min-height:16px;overflow:hidden;font-size:11.5px;line-height:1.35;color:var(--dsw-alias-label-secondary);white-space:nowrap;text-overflow:ellipsis}
.dsppt-top-actions{flex:none;display:flex;align-items:center;gap:4px}
.dsppt-btn{flex:none;display:inline-flex;align-items:center;justify-content:center;gap:6px;height:30px;padding:0 10px;border:1px solid transparent;border-radius:8px;background:transparent;color:var(--dsw-alias-label-secondary);font:inherit;font-size:12px;line-height:1;white-space:nowrap;cursor:pointer;transition:background-color .12s,color .12s,border-color .12s}
.dsppt-btn:hover:not(:disabled){color:var(--dsw-alias-label-primary);background:var(--dsw-alias-interactive-bg-hover,rgba(127,127,127,.12))}
.dsppt-btn:focus-visible{outline:2px solid var(--dsw-alias-brand-primary);outline-offset:1px}
.dsppt-btn:disabled{opacity:.45;cursor:default}
.dsppt-btn-primary{color:var(--dsw-alias-label-primary-foreground);background:var(--dsw-alias-button-primary-fill);border-color:transparent}
.dsppt-btn-primary:hover:not(:disabled){color:var(--dsw-alias-label-primary-foreground);background:var(--dsw-alias-button-primary-hover);filter:none}
.dsppt-btn-soft{color:var(--dsw-alias-label-primary);background:var(--dsw-alias-bg-layer-2);border-color:var(--dsw-alias-border-l1)}
.dsppt-btn-danger{color:var(--dsw-alias-label-on-color);background:var(--dsw-alias-state-error-primary)}
.dsppt-btn-danger:hover:not(:disabled){color:var(--dsw-alias-label-on-color);background:var(--dsw-alias-state-error-primary);filter:brightness(1.06)}
.dsppt-btn-label{max-width:130px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.dsppt-theme-dot{flex:none;width:10px;height:10px;border-radius:50%;box-shadow:0 0 0 1px var(--dsw-alias-border-l2)}
.dsppt-progress{position:relative;flex:none;height:2px;overflow:hidden;background:color-mix(in srgb,var(--dsw-alias-brand-primary) 18%,transparent)}
.dsppt-progress::after{content:"";position:absolute;top:0;left:-40%;width:40%;height:100%;background:var(--dsw-alias-brand-primary);animation:dsppt-progress 1.15s ease-in-out infinite}
@keyframes dsppt-progress{0%{left:-40%}100%{left:100%}}
.dsppt-banner{flex:none;display:flex;align-items:flex-start;gap:8px;padding:8px 12px;border-bottom:1px solid var(--dsw-alias-border-l1);background:color-mix(in srgb,var(--dsw-alias-state-error-primary) 9%,var(--dsw-alias-bg-base));color:var(--dsw-alias-state-error-primary);font-size:12px;line-height:1.5}
.dsppt-banner-text{flex:1;min-width:0;overflow-wrap:anywhere}
.dsppt-banner-close{flex:none;display:inline-flex;align-items:center;justify-content:center;width:22px;height:22px;padding:0;border:0;border-radius:6px;background:transparent;color:inherit;cursor:pointer}
.dsppt-banner-close:hover{background:var(--dsw-alias-interactive-bg-hover,rgba(127,127,127,.12))}
.dsppt-body{flex:1;min-height:0;min-width:0;display:flex}
.dsppt-rail{flex:none;display:flex;flex-direction:column;gap:8px;width:88px;min-height:0;padding:8px 8px 12px;overflow-x:hidden;overflow-y:auto;border-right:1px solid var(--dsw-alias-border-l1);background:var(--dsw-alias-bg-base);scrollbar-width:thin}
.dsppt-thumb{position:relative;flex:none;display:flex;flex-direction:column;align-items:stretch;gap:4px;padding:4px;border:1.5px solid transparent;border-radius:8px;background:transparent;color:var(--dsw-alias-label-secondary);font:inherit;cursor:grab;user-select:none}
.dsppt-thumb:active{cursor:grabbing}
.dsppt-thumb.is-dragging{opacity:.45}
.dsppt-thumb.is-drop-before,.dsppt-thumb.is-drop-after{z-index:1}
.dsppt-thumb.is-drop-before::before,.dsppt-thumb.is-drop-after::after{content:"";position:absolute;left:2px;right:2px;height:3px;border-radius:2px;background:var(--dsw-alias-brand-primary);box-shadow:0 0 0 2px color-mix(in srgb,var(--dsw-alias-brand-primary) 22%,transparent);pointer-events:none;z-index:2}
.dsppt-thumb.is-drop-before::before{top:-7px}
.dsppt-thumb.is-drop-after::after{bottom:-7px}
.dsppt-thumb:hover{background:var(--dsw-alias-interactive-bg-hover,rgba(127,127,127,.12))}
.dsppt-thumb.is-selected{border-color:var(--dsw-alias-brand-primary);background:var(--dsw-alias-bg-layer-1)}
.dsppt-thumb.is-current .dsppt-thumb-num{color:var(--dsw-alias-brand-primary);font-weight:600}
.dsppt-thumb:focus-visible{outline:2px solid var(--dsw-alias-brand-primary);outline-offset:1px}
.dsppt-thumb-num{font-size:10.5px;line-height:1;text-align:center;font-variant-numeric:tabular-nums}
.dsppt-stage{flex:none;background:var(--dsw-alias-bg-layer-1);border-radius:10px;box-shadow:0 8px 30px color-mix(in srgb,var(--dsw-alias-label-primary) 16%,transparent)}
.dsppt-thumb-stage{border-radius:4px;box-shadow:0 1px 4px color-mix(in srgb,var(--dsw-alias-label-primary) 18%,transparent)}
.dsppt-canvas{position:absolute;top:0;left:0}
.dsppt-main{flex:1;min-width:0;min-height:0;display:flex;flex-direction:column}
.dsppt-stage-area{flex:1;min-height:0;display:flex;align-items:flex-start;justify-content:center;padding:16px 16px 8px;overflow:auto}
.dsppt-main-stage{width:100%;max-width:1000px;margin-top:auto;margin-bottom:auto}
.dsppt-footline{flex:none;display:flex;flex-wrap:wrap;justify-content:space-between;gap:4px 12px;padding:0 16px 8px;font-size:11px;line-height:1.4;color:var(--dsw-alias-label-secondary)}
.dsppt-hint-group{display:flex;flex-wrap:wrap;gap:2px 12px;min-width:0}
.dsppt-disclaimer{white-space:normal}
.dsppt-actions{position:relative;flex:none;display:flex;flex-wrap:wrap;align-items:center;gap:2px;padding:6px 10px;border-top:1px solid var(--dsw-alias-border-l1);border-bottom:1px solid var(--dsw-alias-border-l1);background:var(--dsw-alias-bg-base)}
.dsppt-iconbtn{flex:none;display:inline-flex;align-items:center;justify-content:center;width:30px;height:30px;padding:0;border:1px solid transparent;border-radius:7px;background:transparent;color:var(--dsw-alias-label-secondary);cursor:pointer}
.dsppt-iconbtn:hover:not(:disabled){color:var(--dsw-alias-label-primary);background:var(--dsw-alias-interactive-bg-hover,rgba(127,127,127,.12))}
.dsppt-iconbtn:focus-visible{outline:2px solid var(--dsw-alias-brand-primary);outline-offset:1px}
.dsppt-iconbtn:disabled{opacity:.4;cursor:default}
.dsppt-action-sep{flex:none;width:1px;height:18px;margin:0 4px;background:var(--dsw-alias-border-l1)}
.dsppt-pagecount{margin-left:auto;font-size:11.5px;line-height:1.4;color:var(--dsw-alias-label-secondary);white-space:nowrap;font-variant-numeric:tabular-nums}
.dsppt-add-wrap{position:relative;display:flex}
.dsppt-menu{position:absolute;left:0;bottom:calc(100% + 8px);z-index:30;width:208px;padding:8px;border:1px solid var(--dsw-alias-border-l1);border-radius:10px;background:var(--dsw-alias-bg-overlay,var(--dsw-alias-bg-layer-2));box-shadow:0 10px 28px color-mix(in srgb,var(--dsw-alias-label-primary) 20%,transparent)}
.dsppt-menu-title{padding:2px 4px 6px;font-size:11px;color:var(--dsw-alias-label-secondary)}
.dsppt-menu-grid{display:grid;grid-template-columns:1fr 1fr;gap:4px}
.dsppt-menu-item{padding:7px 8px;border:0;border-radius:6px;background:transparent;color:var(--dsw-alias-label-primary);font:inherit;font-size:12px;text-align:left;cursor:pointer}
.dsppt-menu-item:hover,.dsppt-menu-item:focus-visible{background:var(--dsw-alias-interactive-bg-hover,rgba(127,127,127,.12));outline:none}
.dsppt-confirm{flex:none;display:flex;align-items:center;gap:8px;padding:8px 12px;border-bottom:1px solid var(--dsw-alias-border-l1);background:color-mix(in srgb,var(--dsw-alias-state-error-primary) 7%,var(--dsw-alias-bg-base))}
.dsppt-confirm-text{flex:1;min-width:0;font-size:12px;color:var(--dsw-alias-state-error-primary)}
.dsppt-composer{flex:none;display:flex;flex-direction:column;gap:8px;padding:8px 12px 10px;border-top:1px solid var(--dsw-alias-border-l1);background:var(--dsw-alias-bg-base)}
.dsppt-chips{display:flex;gap:6px;overflow-x:auto;padding-bottom:1px;scrollbar-width:none}
.dsppt-chips::-webkit-scrollbar{display:none}
.dsppt-chip{flex:none;display:inline-flex;align-items:center;gap:4px;padding:4px 9px;border:1px solid var(--dsw-alias-border-l1);border-radius:999px;background:transparent;color:var(--dsw-alias-label-secondary);font:inherit;font-size:11px;line-height:1.3;white-space:nowrap;cursor:pointer}
.dsppt-chip:hover:not(:disabled){color:var(--dsw-alias-label-primary);background:var(--dsw-alias-interactive-bg-hover,rgba(127,127,127,.12))}
.dsppt-chip:focus-visible{outline:2px solid var(--dsw-alias-brand-primary);outline-offset:1px}
.dsppt-chip:disabled{opacity:.45;cursor:default}
.dsppt-prompt-row{display:flex;align-items:flex-end;gap:8px}
.dsppt-prompt{flex:1;min-width:0;min-height:38px;max-height:118px;padding:8px 10px;resize:none;border:1px solid var(--dsw-alias-border-l2);border-radius:10px;background:var(--dsw-alias-bg-layer-1);color:var(--dsw-alias-label-primary);font:inherit;font-size:12.5px;line-height:1.45;outline:none}
.dsppt-prompt::placeholder{color:var(--dsw-alias-label-secondary);opacity:.8}
.dsppt-prompt:focus{border-color:var(--dsw-alias-brand-primary);box-shadow:0 0 0 2px color-mix(in srgb,var(--dsw-alias-brand-primary) 18%,transparent)}
.dsppt-send{flex:none;display:inline-flex;align-items:center;justify-content:center;gap:6px;height:36px;padding:0 11px;border:0;border-radius:10px;background:var(--dsw-alias-button-primary-fill);color:var(--dsw-alias-label-primary-foreground);font:inherit;font-size:12px;cursor:pointer}
.dsppt-send:hover:not(:disabled){background:var(--dsw-alias-button-primary-hover);filter:none}
.dsppt-send:focus-visible{outline:2px solid var(--dsw-alias-brand-primary);outline-offset:2px}
.dsppt-send:disabled{opacity:.4;cursor:default}
.dsppt-empty{flex:1;min-height:0;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:10px;padding:28px 24px;overflow:auto;text-align:center}
.dsppt-empty-art{position:relative;flex:none;width:152px;height:102px;margin-bottom:6px}
.dsppt-empty-slide{position:absolute;left:50%;top:50%;display:flex;align-items:center;justify-content:center;width:126px;height:71px;border:1px solid var(--dsw-alias-border-l1);border-radius:8px;background:var(--dsw-alias-bg-layer-1);color:var(--dsw-alias-brand-primary);box-shadow:0 6px 18px color-mix(in srgb,var(--dsw-alias-label-primary) 14%,transparent)}
.dsppt-empty-slide.is-back{transform:translate(-50%,-50%) translate(-16px,12px) rotate(-8deg);opacity:.45}
.dsppt-empty-slide.is-mid{transform:translate(-50%,-50%) translate(14px,8px) rotate(6deg);opacity:.7}
.dsppt-empty-slide.is-front{transform:translate(-50%,-50%);background:var(--dsw-alias-bg-layer-2);border-color:var(--dsw-alias-border-l2)}
.dsppt-empty-title{margin:0;font-size:16px;font-weight:600;line-height:1.35}
.dsppt-empty-text{max-width:440px;margin:0;color:var(--dsw-alias-label-secondary);font-size:12.5px;line-height:1.65}
.dsppt-empty-hint{margin:2px 0 0;color:var(--dsw-alias-label-secondary);font-size:11px;line-height:1.5}
.dsppt-state{flex:1;min-height:0;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:10px;padding:28px;overflow:auto;color:var(--dsw-alias-label-secondary);text-align:center}
.dsppt-state-actions{display:flex;flex-wrap:wrap;justify-content:center;gap:8px}
.dsppt-state-title{margin:0;color:var(--dsw-alias-label-primary);font-size:15px;font-weight:600}
.dsppt-state-text{max-width:430px;margin:0;font-size:12.5px;line-height:1.6}
.dsppt-state-icon{display:flex;align-items:center;justify-content:center;width:38px;height:38px;border:1px solid var(--dsw-alias-border-l2);border-radius:50%;color:var(--dsw-alias-state-error-primary);font-weight:700}
.dsppt-spinner{width:22px;height:22px;border:2px solid var(--dsw-alias-border-l1);border-top-color:var(--dsw-alias-brand-primary);border-radius:50%;animation:dsppt-spin .8s linear infinite}
.dsppt-tab-title{display:inline-flex;align-items:center;gap:6px;min-width:0}
.dsppt-tab-icon{flex:none}
.dsppt-present{position:fixed;inset:0;width:100vw;height:100vh;max-width:none;max-height:none;margin:0;padding:32px;border:0;background:#0c0d0e;color:#fff;overflow:hidden}
.dsppt-present[open]{display:flex;flex-direction:column;align-items:center;justify-content:center;gap:16px}
.dsppt-present::backdrop{background:#000}
.dsppt-present:fullscreen{background:#0c0d0e}
.dsppt-present-inner{display:flex;justify-content:center;width:100%;max-width:1500px}
.dsppt-present-stage{width:min(94vw,calc((100vh - 180px) * 16 / 9),1500px);max-width:1500px;box-shadow:0 20px 60px rgba(0,0,0,.55)!important}
.dsppt-present-bar{display:flex;align-items:center;gap:10px}
.dsppt-present-btn,.dsppt-present-close{display:inline-flex;align-items:center;justify-content:center;width:34px;height:34px;padding:0;border:1px solid rgba(255,255,255,.22);border-radius:50%;background:rgba(255,255,255,.07);color:#fff;cursor:pointer}
.dsppt-present-btn:hover:not(:disabled),.dsppt-present-close:hover{background:rgba(255,255,255,.16)}
.dsppt-present-btn:disabled{opacity:.3;cursor:default}
.dsppt-present-btn:focus-visible,.dsppt-present-close:focus-visible{outline:2px solid #fff;outline-offset:2px}
.dsppt-present-count{font-size:12px;color:rgba(255,255,255,.72);font-variant-numeric:tabular-nums}
.dsppt-present-close{margin-left:10px}
.dsppt-present-hint{font-size:11px;color:rgba(255,255,255,.45)}
@keyframes dsppt-spin{to{transform:rotate(360deg)}}
@keyframes dsppt-pulse{0%,100%{opacity:.4}50%{opacity:1}}

/* The slide itself always lives in a 1280x720 coordinate space. */
.dsppt-slide{position:relative;overflow:hidden;width:1280px;height:720px;background:var(--s-paper);color:var(--s-ink);font-family:"Aptos","SF Pro Display","PingFang SC","Microsoft YaHei",system-ui,sans-serif;font-size:18px;line-height:1.2;text-align:left;font-synthesis:none;-webkit-font-smoothing:antialiased}
.dsppt-slide.is-dark{color:var(--s-on-dark)}
.dsppt-slide .dsppt-t{white-space:pre-wrap;overflow-wrap:anywhere;word-break:break-word}
.dsppt-slide .dsppt-editable:hover,.dsppt-slide .dsppt-editable:focus-visible{outline:1px dashed color-mix(in srgb,var(--s-accent) 80%,transparent);outline-offset:3px;border-radius:2px}
.dsppt-topbar .dsppt-editable:focus-visible{outline:1px dashed var(--dsw-alias-border-l2);outline-offset:3px;border-radius:5px}
.dsppt-slide .dsppt-editing{outline:2px solid var(--s-accent);outline-offset:3px;border-radius:2px;background:color-mix(in srgb,var(--s-accent) 8%,transparent);cursor:text}
.dsppt-slide .dsppt-editing:empty::before{content:attr(data-placeholder);opacity:.45}
.dsppt-slide .dsppt-placeholder{opacity:.38}
.dsppt-foot-l{position:absolute;left:64px;top:682px;width:860px;height:22px;overflow:hidden;color:var(--s-muted);font-size:10.7px;line-height:22px;white-space:nowrap;text-overflow:ellipsis}
.dsppt-foot-r{position:absolute;right:64px;top:678px;width:76px;height:28px;color:var(--s-accent);font-size:17.3px;font-weight:700;line-height:28px;text-align:right}
.is-dark .dsppt-foot-l{color:var(--s-soft);opacity:.8}
.is-dark .dsppt-foot-r{color:var(--s-gold)}
.dsppt-ring{position:absolute;border:1px solid var(--s-gold);border-radius:50%;pointer-events:none}
.dsppt-ring-1{left:890px;top:-200px;width:560px;height:560px;background:color-mix(in srgb,var(--s-accent) 24%,transparent);opacity:.24}
.dsppt-ring-2{left:1000px;top:60px;width:310px;height:310px;opacity:.45}
.dsppt-ring-3{left:1120px;top:160px;width:70px;height:70px;border-color:transparent;background:var(--s-gold);opacity:.85}
.dsppt-acc{position:absolute;left:64px;top:48px;width:28px;height:4px;background:var(--s-accent)}
.is-dark .dsppt-acc{background:var(--s-gold)}
.dsppt-eyebrow{position:absolute;left:104px;top:37px;width:980px;height:28px;overflow:hidden;color:var(--s-accent);font-size:12.5px;font-weight:700;letter-spacing:.16em;line-height:28px;text-transform:uppercase;white-space:nowrap;text-overflow:ellipsis}
.is-dark .dsppt-eyebrow{color:var(--s-gold)}
.dsppt-head-title{position:absolute;left:64px;top:68px;width:1080px;height:62px;overflow:hidden;color:var(--s-ink);font-size:35px;font-weight:700;line-height:1.2}
.dsppt-head-sub{position:absolute;left:64px;top:129px;width:1050px;height:30px;overflow:hidden;color:var(--s-muted);font-size:15.3px;line-height:30px;white-space:nowrap;text-overflow:ellipsis}
.dsppt-rule{position:absolute;left:64px;top:164px;width:1152px;height:1px;background:var(--s-line)}
.is-dark .dsppt-head-title{color:var(--s-on-dark)}
.is-dark .dsppt-head-sub{color:var(--s-soft)}
.is-dark .dsppt-rule{background:var(--s-deep)}

.dsppt-cover-bar{position:absolute;left:64px;top:174px;width:6px;height:248px;background:var(--s-gold)}
.dsppt-cover-eyebrow{position:absolute;left:96px;top:154px;width:800px;height:28px;overflow:hidden;color:var(--s-gold);font-size:12.5px;font-weight:700;letter-spacing:.16em;line-height:28px;text-transform:uppercase;white-space:nowrap;text-overflow:ellipsis}
.dsppt-cover-title{position:absolute;left:96px;top:200px;width:870px;height:214px;overflow:hidden;color:var(--s-on-dark);font-size:60px;font-weight:700;line-height:1.12}
.dsppt-cover-sub{position:absolute;left:96px;top:432px;width:760px;height:96px;overflow:hidden;color:var(--s-soft);font-size:23px;line-height:1.32}
.dsppt-cover-meta{position:absolute;left:96px;top:600px;width:700px;height:34px;overflow:hidden;color:var(--s-gold);font-size:14.7px;font-weight:600;line-height:34px;white-space:nowrap;text-overflow:ellipsis}

.dsppt-section-eyebrow{left:64px;top:70px}
.dsppt-section-num{position:absolute;left:64px;top:180px;width:300px;height:180px;color:var(--s-gold);font-size:128px;font-weight:700;line-height:180px}
.dsppt-section-bar{position:absolute;left:404px;top:232px;width:4px;height:148px;background:var(--s-accent)}
.dsppt-section-title{position:absolute;left:444px;top:196px;width:720px;height:150px;display:flex;align-items:center;overflow:hidden;color:var(--s-on-dark);font-size:42.7px;font-weight:700;line-height:1.15}
.dsppt-section-sub{position:absolute;left:446px;top:354px;width:680px;height:74px;overflow:hidden;color:var(--s-soft);font-size:18.7px;line-height:1.3}

.dsppt-bullets-eyebrow{left:64px;top:54px}
.dsppt-bullets-title{position:absolute;left:64px;top:96px;width:330px;height:200px;overflow:hidden;color:var(--s-ink);font-size:41px;font-weight:700;line-height:1.1}
.dsppt-bullets-rule{position:absolute;left:64px;top:310px;width:52px;height:4px;background:var(--s-gold)}
.dsppt-bullets-sub{position:absolute;left:64px;top:338px;width:310px;height:170px;overflow:hidden;color:var(--s-muted);font-size:16.7px;line-height:1.35}
.dsppt-bullets-divider{position:absolute;left:430px;top:104px;width:1px;height:540px;background:var(--s-line)}
.dsppt-bullets{position:absolute;left:472px;top:112px;width:740px;height:530px;display:flex;flex-direction:column}
.dsppt-bullet{position:relative;display:flex;align-items:flex-start;min-height:0;padding-top:4px}
.dsppt-bullet-num{flex:none;width:58px;padding-top:4px;color:var(--s-accent);font-size:14px;font-weight:700;line-height:1.4}
.dsppt-bullet-text{flex:1;min-width:0;overflow:hidden;color:var(--s-ink);font-size:var(--bullet-size);line-height:1.28}
.dsppt-bullet-line{position:absolute;left:0;right:0;bottom:0;height:1px;background:color-mix(in srgb,var(--s-line) 70%,transparent)}

.dsppt-cards{position:absolute;left:64px;top:192px;width:1152px;height:432px;display:flex;gap:22px}
.dsppt-card{position:relative;flex:1;min-width:0;padding:22px;overflow:hidden;border:1px solid var(--s-line);border-radius:14px;background:var(--s-soft)}
.dsppt-card-accent{width:36px;height:3px;background:var(--s-accent)}
.dsppt-card-accent.is-gold{background:var(--s-gold)}
.dsppt-card-tag{height:26px;margin-top:11px;overflow:hidden;color:var(--s-accent);font-size:12.5px;font-weight:700;letter-spacing:.14em;line-height:26px;white-space:nowrap;text-overflow:ellipsis}
.dsppt-card-title{min-height:70px;margin-top:14px;overflow:hidden;color:var(--s-ink);font-weight:700;line-height:1.15}
.dsppt-card-body{margin-top:14px;overflow:hidden;color:var(--s-muted);line-height:1.35}
.dsppt-card-num{position:absolute;right:18px;top:16px;color:var(--s-line);font-size:16px;font-weight:700;line-height:36px}

.dsppt-timeline{position:absolute;left:64px;top:271px;width:1152px;display:flex}
.dsppt-timeline-line{position:absolute;top:29px;height:1px;background:var(--s-line)}
.dsppt-step{position:relative;flex:1;min-width:0;display:flex;flex-direction:column;align-items:center;text-align:center}
.dsppt-step-dot{flex:none;display:flex;align-items:center;justify-content:center;width:58px;height:58px;border:1px solid var(--s-gold);border-radius:50%;background:var(--s-deep)}
.dsppt-step-dot.is-first{background:var(--s-accent)}
.dsppt-step-tag{color:var(--s-on-dark);font-size:13.3px;font-weight:700;line-height:1;white-space:nowrap}
.dsppt-step-title{width:calc(100% - 20px);min-height:52px;margin-top:23px;overflow:hidden;color:var(--s-ink);font-size:20px;font-weight:700;line-height:1.25}
.dsppt-step-body{width:calc(100% - 20px);margin-top:12px;overflow:hidden;color:var(--s-muted);font-size:14.7px;line-height:1.28}

.dsppt-metrics{position:absolute;left:64px;top:204px;width:1152px;height:408px;display:flex;gap:22px}
.dsppt-metric{position:relative;flex:1;min-width:0;padding:46px 22px 24px;overflow:hidden;border:1px solid var(--s-accent);border-radius:14px;background:var(--s-deep)}
.dsppt-metric-value{height:112px;overflow:hidden;color:var(--s-gold);font-weight:700;line-height:112px;white-space:nowrap;text-overflow:ellipsis}
.dsppt-metric-label{min-height:60px;margin-top:20px;overflow:hidden;color:var(--s-on-dark);font-size:18.7px;font-weight:700;line-height:1.25}
.dsppt-metric-note{margin-top:10px;overflow:hidden;color:var(--s-soft);font-size:14px;line-height:1.3}

.dsppt-cols{position:absolute;left:64px;top:192px;width:1152px;height:432px;display:flex;gap:32px}
.dsppt-col{flex:1;min-width:0;padding:22px 28px;overflow:hidden;border-radius:14px}
.dsppt-col.is-left{background:var(--s-soft)}
.dsppt-col.is-right{border:1px solid var(--s-line);background:var(--s-cream)}
.dsppt-col-letter{color:var(--s-accent);font-size:14.7px;font-weight:700;line-height:30px}
.dsppt-col-title{min-height:58px;margin-top:4px;overflow:hidden;color:var(--s-ink);font-size:24px;font-weight:700;line-height:1.2}
.dsppt-col-bullets{display:flex;flex-direction:column;gap:14px;margin-top:16px}
.dsppt-col-bullet{display:flex;align-items:flex-start;gap:10px}
.dsppt-col-dot{flex:none;width:14px;color:var(--s-accent);font-size:22px;font-weight:700;line-height:1.1}
.dsppt-col-text{flex:1;min-width:0;overflow:hidden;color:var(--s-ink);line-height:1.3}

.dsppt-quote-eyebrow{left:64px;top:64px}
.dsppt-quote-glyph{position:absolute;left:86px;top:120px;width:230px;height:220px;color:var(--s-gold);font-size:157px;font-weight:700;line-height:1}
.dsppt-quote{position:absolute;left:168px;top:196px;width:960px;height:280px;overflow:hidden;color:var(--s-on-dark);font-size:41.3px;line-height:1.22}
.dsppt-quote-line{position:absolute;left:168px;top:500px;width:80px;height:3px;background:var(--s-accent)}
.dsppt-quote-attribution{position:absolute;left:168px;top:520px;width:760px;height:50px;overflow:hidden;color:var(--s-soft);font-size:16.7px;line-height:50px;white-space:nowrap;text-overflow:ellipsis}

.dsppt-closing-eyebrow{position:absolute;left:240px;top:180px;width:800px;height:28px;overflow:hidden;color:var(--s-gold);font-size:13.3px;font-weight:700;letter-spacing:.16em;line-height:28px;text-align:center;text-transform:uppercase;white-space:nowrap;text-overflow:ellipsis}
.dsppt-closing-title{position:absolute;left:180px;top:238px;width:920px;height:176px;overflow:hidden;color:var(--s-on-dark);font-size:77px;font-weight:700;line-height:176px;text-align:center;white-space:nowrap;text-overflow:ellipsis}
.dsppt-closing-line{position:absolute;left:604px;top:430px;width:72px;height:4px;background:var(--s-gold)}
.dsppt-closing-sub{position:absolute;left:250px;top:456px;width:780px;height:72px;overflow:hidden;color:var(--s-soft);font-size:21.3px;line-height:1.25;text-align:center}

@container (max-width:560px){
  .dsppt-topbar{gap:8px;padding:8px 10px}
  .dsppt-top-actions{gap:2px}
  .dsppt-top-actions .dsppt-btn{width:30px;padding:0}
  .dsppt-top-actions .dsppt-btn-label{display:none}
  .dsppt-rail{width:72px;padding:6px}
  .dsppt-stage-area{padding:10px}
  .dsppt-footline{padding:0 10px 6px}
  .dsppt-actions{padding:5px 6px}
  .dsppt-pagecount{width:100%;margin-left:0;text-align:right}
  .dsppt-composer{padding:8px 10px}
  .dsppt-send{width:36px;padding:0}
  .dsppt-send .dsppt-btn-label{display:none}
  .dsppt-brand{display:none}
  .dsppt-empty{padding:22px 16px}
}
@container (max-width:420px){
  .dsppt-rail{width:64px}
  .dsppt-deck-name{font-size:12.5px}
  .dsppt-hint{display:none}
  .dsppt-footline{padding:0 10px 6px;font-size:10.5px}
}
@media (prefers-reduced-motion:reduce){
  .dsppt-root *,.dsppt-present *{animation-duration:.01ms!important;transition-duration:.01ms!important}
}
`

    function PptTabTitle({ t }) {
      return h('span', { className: 'dsppt-tab-title', style: { display: 'inline-flex', alignItems: 'center', gap: 6, minWidth: 0 } },
        h(GuideIcon, { size: 14, className: 'dsppt-tab-icon' }),
        h('span', null, t('tab.title')),
      )
    }

    function apply(ctx) {
      ctx.effect(() => ctx.locale.register(NS, { zh, en }), 'dsh-ppt-workspace: dictionaries')
      const t = typeof ctx.locale.bind === 'function'
        ? ctx.locale.bind(NS)
        : (key, vars) => {
          let value = zh[key] ?? key
          if (vars) for (const [name, replacement] of Object.entries(vars)) value = value.replaceAll(`{${name}}`, String(replacement))
          return value
        }

      ctx.effect(
        () => ctx.sidebarRightTabs.register({
          id: TAB_ID,
          kind: TAB_KIND,
          title: () => t('tab.title'),
          guide: [{
            id: 'workspace',
            order: 30,
            title: () => t('tab.title'),
            description: () => t('guide.description'),
            icon: GuideIcon,
          }],
        }),
        'dsh-ppt-workspace: tab type',
      )

      ctx.effect(
        () => ctx.slots.inject('sidebar.right.pane.tab', () => ctx.slots.register({
          name: 'sidebar.right.pane.tab',
          key: TAB_ID,
          locale: NS,
          inject: () => ({ localeId: () => ctx.locale.getLocale().active }),
        }, PptPanel)),
        'dsh-ppt-workspace: tab body',
      )

      ctx.effect(
        () => ctx.slots.inject('sidebar.right.pane.tab.title', () => ctx.slots.register({
          name: 'sidebar.right.pane.tab.title',
          key: TAB_ID,
          locale: NS,
        }, PptTabTitle)),
        'dsh-ppt-workspace: tab title',
      )

      const openSkillMenu = (sessionId, hit) => {
        try {
          const binding = ctx.sessions.binding(sessionId)
          if (binding === undefined) return
          ctx.inputTriggers.sessionOf(binding.ctx).toggleSource('skill', hit)
        } catch {
          // The session or the trigger pipeline may be unavailable while shutting down.
        }
      }

      ctx.effect(
        () => ctx.slots.inject('conversation.input.left', () => ctx.slots.register({
          name: 'conversation.input.left',
          id: 'dsh-ppt-workspace.skill-button',
          order: 10,
          locale: NS,
          inject: () => ({ openSkillMenu }),
        }, PptSkillButton)),
        'dsh-ppt-workspace: composer skill button',
      )

      // Watch the mounted conversation for a newly created/replaced deck and
      // open the workspace tab if it is not already present. This is invisible:
      // there is intentionally no persistent launcher entry in the composer.
      ctx.effect(() => {
        const observed = new Map()
        let disposed = false
        let inFlight = false
        const tick = async () => {
          if (disposed || inFlight) return
          if (typeof document !== 'undefined' && document.visibilityState !== 'visible') return
          const sessionId = ctx.sidebarRight.mounted?.getSnapshot?.()
          if (typeof sessionId !== 'string' || sessionId === '') return
          inFlight = true
          try {
            const status = await apiGet(`status${sessionQuery(sessionId)}`)
            if (disposed || ctx.sidebarRight.mounted?.getSnapshot?.() !== sessionId) return
            const current = status?.exists === true ? (status.id ?? null) : null
            if (!observed.has(sessionId)) {
              observed.set(sessionId, current)
              return
            }
            if (current !== null && current !== observed.get(sessionId)) {
              const tabs = ctx.sidebarRight.openTabs?.getSnapshot?.() ?? []
              if (!tabs.some((tab) => tab.sessionId === sessionId && tab.kind === TAB_KIND)) {
                ctx.sidebarRight.openTab(TAB_KIND)
              }
            }
            observed.set(sessionId, current)
          } catch {
            // A transient status failure must not affect the workspace.
          } finally {
            inFlight = false
          }
        }
        void tick()
        const timer = setInterval(() => { void tick() }, 4000)
        return () => {
          disposed = true
          clearInterval(timer)
        }
      }, 'dsh-ppt-workspace: auto-open')
    }

    return {
      inject: ['slots', 'locale', 'sessions', 'inputTriggers', 'sidebarRightTabs', 'sidebarRight'],
      apply,
    }
  },
})
