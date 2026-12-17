// ---- 일일 노트: 시작 시 오늘 날짜 페이지 열기 · 이전/다음 날 이동 --------------------------------
const DAILY_NOTE_KEY = 'offidia:daily-note-startup'
const DAILY_NOTES_TITLE = 'Daily Notes'
const dailyNoteStartupOn = () => lsGet(DAILY_NOTE_KEY, true) !== false

function dailyYmd(d = new Date()) {
  const z = (n) => String(n).padStart(2, '0')
  return `${d.getFullYear()}-${z(d.getMonth() + 1)}-${z(d.getDate())}`
}

function parseDailyDate(title) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(str(title).trim())
  if (!m) return null
  const y = +m[1], mo = +m[2], d = +m[3]
  const dt = new Date(y, mo - 1, d)
  if (dt.getFullYear() !== y || dt.getMonth() !== mo - 1 || dt.getDate() !== d) return null
  return dt
}

function shiftDailyDate(dt, delta) {
  return dailyYmd(new Date(dt.getFullYear(), dt.getMonth(), dt.getDate() + delta))
}

function findDailyNotesParent() {
  return S.doc.pages.find((p) => !p.parent && !p.db && str(p.title).trim() === DAILY_NOTES_TITLE)
    || S.doc.pages.find((p) => !p.db && str(p.title).trim() === DAILY_NOTES_TITLE)
    || null
}

function findDailyNotePage(dateStr, parentId) {
  return S.doc.pages.find((p) => !p.db && p.parent === parentId && str(p.title).trim() === dateStr) || null
}

function createDailyNotePage(dateStr, parentId) {
  const p = newPage(dateStr, parentId)
  p.blocks = [
    newBlock('h2', { html: 'Focus' }),
    newBlock('p'),
    newBlock('h2', { html: 'Tasks' }),
    newBlock('todo'),
    newBlock('h2', { html: 'Log' }),
    newBlock('p'),
  ]
  return p
}

function insertDailyNotePage(page, parentId) {
  const pages = S.doc.pages
  let at = pages.length
  if (parentId) {
    const desc = pageDescendants(parentId)
    const last = desc.length ? desc[desc.length - 1] : pageById(parentId)
    if (last) at = pages.indexOf(last) + 1
  }
  pages.splice(at, 0, page)
  if (parentId) {
    S.expanded.add(parentId)
    lsSet(expandKey(), [...S.expanded])
  }
}

/** 오늘의 YYYY-MM-DD 일일 노트를 찾거나(없으면 Daily Notes 부모와 함께 만들어) 돌려준다. */
function ensureDailyNote({ save = false } = {}) {
  const today = dailyYmd()
  let parent = findDailyNotesParent()
  let page = (parent ? findDailyNotePage(today, parent.id) : null)
    || S.doc.pages.find((p) => !p.db && str(p.title).trim() === today)
    || null
  if (page) return page
  if (!parent) {
    parent = newPage(DAILY_NOTES_TITLE, null)
    S.doc.pages.push(parent)
  }
  page = createDailyNotePage(today, parent.id)
  insertDailyNotePage(page, parent.id)
  if (save) touched(page)
  return page
}

let dailyNotePending = false

function openStartupDailyNote({ drafted = false } = {}) {
  if (!dailyNoteStartupOn() || drafted) return
  // 연결되지 않은 빈 셸 상태에서는 자동 생성을 건너뛴다(뒤에 로컬 파일을 이어 올릴 때 충돌 방지)
  if (!BOOT_BLOCK && !F.handle && !window.offidiaMobile) {
    dailyNotePending = true
    return
  }
  dailyNotePending = false
  const dn = ensureDailyNote({ save: true })
  if (dn && dn.id !== S.pageId) go(dn.id, { replace: true })
}

function openOrCreateDailyNote(dateStr, parentId) {
  const existing = findDailyNotePage(dateStr, parentId)
    || S.doc.pages.find((q) => !q.db && str(q.title).trim() === dateStr)
  if (existing) { go(existing.id); return }
  const page = createDailyNotePage(dateStr, parentId)
  commit(() => { insertDailyNotePage(page, parentId) }, { render: false })
  go(page.id)
}

function renderDailyNav(p) {
  if (!p || p.db || isTrashed(p.id)) return null
  const dt = parseDailyDate(p.title)
  if (!dt) return null
  const prevStr = shiftDailyDate(dt, -1)
  const nextStr = shiftDailyDate(dt, 1)
  const findTarget = (d) => findDailyNotePage(d, p.parent) || S.doc.pages.find((q) => !q.db && str(q.title).trim() === d)
  const mkLink = (dateStr, label) => {
    const target = findTarget(dateStr)
    return h('a', {
      class: 'daily-nav-link' + (target ? '' : ' missing'),
      href: target ? '#p/' + target.id : '#daily/' + dateStr,
      title: dateStr,
      onclick: (e) => { e.preventDefault(); openOrCreateDailyNote(dateStr, p.parent) },
    }, label)
  }
  return h('div', { class: 'daily-nav', dataset: { mo: 'daily-nav' } },
    mkLink(prevStr, '← ' + tt('이전', null, 'daily')),
    mkLink(nextStr, tt('다음', null, 'daily') + ' →'))
}

function dailyNoteMenuItem(anchor) {
  const on = dailyNoteStartupOn()
  return {
    label: tt('시작할 때 오늘의 일일 노트 열기'),
    icon: 'calendar',
    toggle: on,
    action: () => {
      lsSet(DAILY_NOTE_KEY, !on)
      openDocumentMenu(anchor)
    },
  }
}
