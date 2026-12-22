/**
 * Trend Tracker v2: a Controls tab for the Wikipedia Pageviews API.
 *
 * Fill in the Controls tab, then click Fetch views + chart (or use the Trend Tracker menu).
 * Each page is one call to https://wikimedia.org/api/rest_v1/ (daily data starts July 1, 2015).
 * Results go to the Views tab, the winner table and the chart go on Controls.
 */

const CONTROLS = 'Controls'
const VIEWS = 'Views'
const FIRST_DAY = '2015-07-01'
const COLORS = ['#1a73e8', '#e8710a', '#188038', '#d01884', '#9334e6']
const RANGES = ['Last 7 days', 'Last 30 days', 'This month', 'This year so far', 'Last 12 months', 'Single year', 'All time', 'Custom dates']
const TRAFFIC = { 'People only': 'user', 'All traffic (people + bots)': 'all-agents' }

// Where each input lives on the Controls tab.
const CELL = {
  pages: 'C4:C8', range: 'C10', year: 'C11', start: 'C12', end: 'C13',
  step: 'C14', traffic: 'C15', wiki: 'C16', oldNames: 'C17', status: 'C18', winner: 'B20', table: 'B21'
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('📈 Trend Tracker')
    .addItem('▶️ Fetch views + chart', 'fetchViews')
    .addItem('💾 Save current controls', 'saveControls')
    .addItem('🔄 Auto-update when inputs change', 'turnOnAutoUpdate')
    .addSeparator()
    .addItem('↩️ Reset Controls tab', 'resetControls')
    .addToUi()
}

// Picking a range fills in the dates. Typing a date switches the range to "Custom dates".
function onEdit(e) {
  const sheet = e.range.getSheet()
  if (sheet.getName() !== CONTROLS) return
  const cell = e.range.getA1Notation()
  if (cell === CELL.start || cell === CELL.end) sheet.getRange(CELL.range).setValue('Custom dates')
  if (cell === CELL.range || cell === CELL.year) applyRange_(sheet)
}

function fetchViews() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(CONTROLS) || setupControls()
  const say = (msg, color) => sheet.getRange(CELL.status).setValue(msg).setFontColor(color || '#5f6368')
  try {
    applyRange_(sheet)
    const input = readInputs_(sheet)
    say('Fetching ' + input.pages.length + ' pages…')
    SpreadsheetApp.flush()

    const pages = findPages_(input.pages, input.wiki, input.oldNames)
    const notes = fetchViews_(pages, input)
    const table = buildTable_(pages, input.monthly)
    writeViews_(table, input.monthly)
    writeWinner_(sheet, pages)
    drawChart_(sheet, pages, input)
    colorPageLabels_(sheet)

    const now = Utilities.formatDate(new Date(), SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'MMM d, h:mm a')
    say(['✓ Updated ' + now, ...notes].join('\n'), '#188038')
  } catch (err) {
    say('⚠ ' + err.message, '#c5221f')
  }
  sheet.activate()
}

// ---------- Inputs ----------

function readInputs_(sheet) {
  const get = a1 => sheet.getRange(a1).getValue()
  const pages = sheet.getRange(CELL.pages).getValues().flat().map(String).map(s => s.trim()).filter(String)
  if (!pages.length) throw new Error('Add a page (up to 5) in ' + CELL.pages + '.')

  let start = isoDate_(get(CELL.start))
  let end = isoDate_(get(CELL.end))
  if (!start || !end) throw new Error('Start date and end date need to be dates, like 2025-01-31.')
  if (start < FIRST_DAY) start = FIRST_DAY
  if (end > yesterday_()) end = yesterday_()
  if (start > end) throw new Error('The start date is after the end date.')

  return {
    pages, start, end,
    monthly: get(CELL.step) === 'Monthly',
    traffic: get(CELL.traffic) || 'People only',
    agent: TRAFFIC[get(CELL.traffic)] || 'user',
    wiki: String(get(CELL.wiki) || 'en').trim(),
    oldNames: get(CELL.oldNames) === 'Yes'
  }
}

// Fills in the start and end dates for the chosen range. Ranges end yesterday (UTC), the newest full day.
function applyRange_(sheet) {
  const range = sheet.getRange(CELL.range).getValue()
  const end = yesterday_()
  const [y, m, d] = end.split('-').map(Number)
  const day = (yy, mm, dd) => new Date(Date.UTC(yy, mm - 1, dd)).toISOString().slice(0, 10)
  const year = Number(sheet.getRange(CELL.year).getValue()) || y
  const starts = {
    'Last 7 days': day(y, m, d - 6),
    'Last 30 days': day(y, m, d - 29),
    'This month': day(y, m, 1),
    'This year so far': day(y, 1, 1),
    'Last 12 months': day(y, m - 12, d + 1),
    'Single year': day(year, 1, 1),
    'All time': FIRST_DAY
  }
  if (!starts[range]) return // Custom dates: keep what's typed
  const last = range === 'Single year' && day(year, 12, 31) < end ? day(year, 12, 31) : end
  sheet.getRange(CELL.start).setValue(starts[range])
  sheet.getRange(CELL.end).setValue(last)
}

// ---------- Wikipedia ----------

// Turns URLs or titles into exact article titles, following redirects ("Claude (language model)" → "Claude (AI)").
// With oldNames on, also lists every name that redirects to the page (old titles, misspellings, short forms).
function findPages_(inputs, defaultWiki, oldNames) {
  const pages = inputs.map(text => {
    const url = text.match(/^https?:\/\/([a-z-]+)\.(?:m\.)?wikipedia\.org\/wiki\/([^?#]+)/i)
    return url
      ? { input: text, wiki: url[1], title: decodeURIComponent(url[2]).replace(/_/g, ' ') }
      : { input: text, wiki: defaultWiki, title: text.replace(/_/g, ' ') }
  })
  const responses = UrlFetchApp.fetchAll(pages.map(p => ({
    url: 'https://' + p.wiki + '.wikipedia.org/w/api.php?action=query&format=json&formatversion=2&redirects=1&titles='
      + encodeURIComponent(p.title) + (oldNames ? '&prop=redirects&rdlimit=max&rdnamespace=0' : ''),
    headers: { 'Api-User-Agent': 'Trend Tracker by BetterSheets.co' },
    muteHttpExceptions: true
  })))
  pages.forEach((p, i) => {
    if (responses[i].getResponseCode() !== 200) throw busy_(responses[i])
    const query = JSON.parse(responses[i].getContentText()).query
    const found = query.pages[0]
    if (found.missing || found.invalid) {
      throw new Error('Can\'t find "' + p.input + '" on ' + p.wiki + '.wikipedia.org. Check the spelling, or paste the page\'s URL.')
    }
    p.redirectedFrom = query.redirects ? p.title : ''
    p.title = found.title
    p.oldNames = (found.redirects || []).map(r => r.title)
  })
  return pages
}

// One call per name for every day in the range. Adds p.views = { '2025-10-14': 1234, ... } and p.total.
// Old names' views are added to the page they now redirect to.
function fetchViews_(pages, input) {
  const compact = iso => iso.replace(/-/g, '') + '00'
  const calls = pages.flatMap(p => [p.title, ...p.oldNames].map(title => ({ page: p, title })))
  const requests = calls.map(c => ({
    url: 'https://wikimedia.org/api/rest_v1/metrics/pageviews/per-article/' + c.page.wiki + '.wikipedia/all-access/'
      + input.agent + '/' + encodeURIComponent(c.title.replace(/ /g, '_'))
      + '/daily/' + compact(input.start) + '/' + compact(input.end),
    headers: { 'Api-User-Agent': 'Trend Tracker by BetterSheets.co' },
    muteHttpExceptions: true
  }))
  const responses = []
  for (let i = 0; i < requests.length; i += 20) { // small batches so Wikipedia doesn't rate-limit us
    if (i) Utilities.sleep(1000)
    responses.push(...UrlFetchApp.fetchAll(requests.slice(i, i + 20)))
  }

  pages.forEach(p => { p.views = {} })
  calls.forEach((c, i) => {
    const res = responses[i]
    if (res.getResponseCode() === 404) return // no views under this name in this range
    if (res.getResponseCode() !== 200) throw busy_(res, c.title)
    JSON.parse(res.getContentText()).items.forEach(item => {
      const t = item.timestamp
      const day = t.slice(0, 4) + '-' + t.slice(4, 6) + '-' + t.slice(6, 8)
      c.page.views[day] = (c.page.views[day] || 0) + item.views
    })
  })

  const notes = []
  pages.forEach(p => {
    p.total = Object.values(p.views).reduce((a, b) => a + b, 0)
    if (!p.total) notes.push('"' + p.title + '" has no views in this range. It may be newer than the start date.')
    if (p.redirectedFrom) notes.push('"' + p.redirectedFrom + '" redirects to "' + p.title + '".')
    if (p.oldNames.length) notes.push('"' + p.title + '" includes views of ' + p.oldNames.length + ' old names and redirects.')
  })
  return notes
}

// A friendly error for anything other than a normal answer from Wikipedia.
function busy_(res, title) {
  return new Error(res.getResponseCode() === 429
    ? 'Wikipedia says we asked too fast. Wait a minute and fetch again.'
    : 'Wikipedia didn\'t answer' + (title ? ' for "' + title + '"' : '') + ' (error ' + res.getResponseCode() + '). Try again in a minute.')
}

// ---------- Output ----------

// [['Date', 'ChatGPT', 'Claude (AI)'], ['2025-10-14', 154461, 1520], ...], daily or summed by month.
function buildTable_(pages, monthly) {
  const key = day => (monthly ? day.slice(0, 7) + '-01' : day)
  const rows = {}
  pages.forEach((p, i) => {
    Object.entries(p.views).forEach(([day, views]) => {
      const row = rows[key(day)] = rows[key(day)] || pages.map(() => 0)
      row[i] += views
    })
  })
  const dates = Object.keys(rows).sort()
  return [['Date', ...pages.map(p => p.title)], ...dates.map(d => [d, ...rows[d]])]
}

function writeViews_(table, monthly) {
  const ss = SpreadsheetApp.getActive()
  const sheet = ss.getSheetByName(VIEWS) || ss.insertSheet(VIEWS, 1)
  sheet.clear()
  sheet.getRange(1, 1, table.length, table[0].length).setValues(table)
  sheet.getRange(2, 1, table.length, 1).setNumberFormat(monthly ? 'mmm yyyy' : 'mmm d, yyyy')
  sheet.getRange(2, 2, table.length, table[0].length - 1).setNumberFormat('#,##0')
  sheet.getRange(1, 1, 1, table[0].length).setFontWeight('bold')
  sheet.setFrozenRows(1)
}

// "ChatGPT won by 30,756,470 views (55.9×)" plus a total per page. One page just gets its total.
function writeWinner_(sheet, pages) {
  const ranked = [...pages].sort((a, b) => b.total - a.total)
  const [first, second] = ranked
  const n = x => x.toLocaleString('en-US')
  const all = ranked.reduce((sum, p) => sum + p.total, 0) || 1
  let headline = '📊 ' + first.title + ' had ' + n(first.total) + ' views'
  if (second) {
    const ratio = (first.total / second.total).toLocaleString('en-US', { maximumFractionDigits: 1 })
    const times = second.total ? ' (' + ratio + '× ' + second.title + ')' : ''
    headline = '🏆 ' + first.title + ' won by ' + n(first.total - second.total) + ' views' + times
  }

  sheet.getRange(CELL.winner).setValue(headline)
  sheet.getRange(CELL.table).offset(0, 0, 6, 4).clearContent()
  sheet.getRange(CELL.table).offset(0, 0, ranked.length + 1, 4).setValues([
    ['Page', 'Total views', 'Share', 'Behind the leader'],
    ...ranked.map(p => [p.title, p.total, p.total / all, p.total - first.total || ''])
  ])
}

// One line chart on Controls, made the first time and updated after that.
// It always sits at D1, short enough to end above the winner table.
function drawChart_(sheet, pages, input) {
  const views = SpreadsheetApp.getActive().getSheetByName(VIEWS)
  const fmt = iso => Utilities.formatDate(new Date(iso + 'T12:00:00Z'), 'UTC', 'MMM d, yyyy')
  const title = pages.map(p => p.title).join(' vs ')
  const subtitle = (input.monthly ? 'Monthly' : 'Daily') + ' Wikipedia views, ' + fmt(input.start) + ' to ' + fmt(input.end)
    + ' · ' + input.traffic.toLowerCase() + (input.oldNames ? ' · incl. old names' : '')
  const series = {}
  pages.forEach((p, i) => { series[i] = { color: COLORS[i], lineWidth: 2 } })

  const old = sheet.getCharts()[0]
  const chart = (old ? old.modify() : sheet.newChart())
    .setPosition(1, 4, 40, 0)
    .asLineChart()
    .clearRanges()
    .addRange(views.getRange(1, 1, views.getLastRow(), pages.length + 1))
    .setNumHeaders(1)
    .setOption('title', title)
    .setOption('width', 760)
    .setOption('height', 400)
    .setOption('legend', { position: 'top' })
    .setOption('hAxis', { format: input.monthly ? 'MMM yyyy' : 'MMM d, yyyy', title: subtitle })
    .setOption('vAxis', { format: 'short' })
    .setOption('series', series)
    .build()
  old ? sheet.updateChart(chart) : sheet.insertChart(chart)
}

// Copies the Controls tab to a "saved-2026-10-19 14:32" tab, with its own copy of the data,
// so the chart and totals keep today's numbers after the next fetch.
function saveControls() {
  const ss = SpreadsheetApp.getActive()
  const controls = ss.getSheetByName(CONTROLS)
  const views = ss.getSheetByName(VIEWS)
  if (!controls || !views) return ss.toast('Fetch views first, then save.', 'Trend Tracker')

  const base = 'saved-' + Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd HH:mm')
  let name = base
  for (let n = 2; ss.getSheetByName(name); n++) name = base + ' (' + n + ')'

  const saved = controls.copyTo(ss).setName(name)
  saved.getDrawings().forEach(d => d.remove()) // the Fetch button only works on Controls
  const data = views.getDataRange()
  const copy = saved.getRange(31, 2, data.getNumRows(), data.getNumColumns())
  saved.getRange(30, 2).setValue('Data').setFontWeight('bold')
  data.copyTo(copy)
  const series = {}
  COLORS.slice(0, data.getNumColumns() - 1).forEach((color, i) => { series[i] = { color, lineWidth: 2 } })
  saved.getCharts().forEach(chart => saved.updateChart(
    chart.modify().clearRanges().addRange(copy).setOption('series', series).build()))

  ss.setActiveSheet(saved)
  ss.moveActiveSheet(2)
  ss.toast('Saved as "' + name + '".', 'Trend Tracker')
}

// Paints each "Page N" label in its line's chart color, so the page and its line match.
function colorPageLabels_(sheet) {
  const inputs = sheet.getRange(CELL.pages)
  let line = 0
  inputs.getValues().forEach(([value], i) => {
    const color = String(value).trim() ? COLORS[line++] : null
    inputs.offset(i, -1, 1, 1).setBackground(color).setFontColor(color ? '#ffffff' : null)
  })
}

// ---------- Setup ----------

// Puts back the example pages and default settings, after asking first. Saved tabs are not touched.
function resetControls() {
  const ui = SpreadsheetApp.getUi()
  const answer = ui.alert('Reset Controls tab?',
    'This replaces your pages and settings on Controls with the examples. Saved tabs stay as they are.',
    ui.ButtonSet.YES_NO)
  if (answer !== ui.Button.YES) return
  const sheet = SpreadsheetApp.getActive().getSheetByName(CONTROLS)
  if (sheet) sheet.getRange('C4:C17').clearContent()
  setupControls()
  fetchViews()
}

function setupControls() {
  const ss = SpreadsheetApp.getActive()
  const sheet = ss.getSheetByName(CONTROLS) || ss.insertSheet(CONTROLS, 0)
  const list = values => SpreadsheetApp.newDataValidation().requireValueInList(values).build()
  const date = SpreadsheetApp.newDataValidation().requireDate().build()

  sheet.setRowHeight(1, 70) // room for the Fetch button next to the title
  sheet.getRange('B1').setValue('Trend Tracker').setFontSize(18).setFontWeight('bold').setVerticalAlignment('middle')
  sheet.getRange('B2').clearContent()
  sheet.getRange('B3').setValue('Paste 1 to 5 Wikipedia URLs or titles, pick a range, then click Fetch views + chart.')
    .setFontColor('#5f6368')
  sheet.getRange('B4:B18').setValues([
    ['Page 1'], ['Page 2'], ['Page 3'], ['Page 4'], ['Page 5'], [''], ['Range'], ['Year (for Single year)'],
    ['Start date'], ['End date'], ['Daily or monthly'], ['Traffic'], ['Wikipedia language'], ['Include old names'], ['Status']
  ]).setFontWeight('bold')

  if (!sheet.getRange('C4').getValue()) {
    sheet.getRange('C4:C16').setValues([
      ['https://en.wikipedia.org/wiki/ChatGPT'], ['https://en.wikipedia.org/wiki/Claude_(AI)'], [''], [''], [''], [''],
      ['Last 12 months'], [new Date().getFullYear() - 1], [''], [''], ['Daily'], ['People only'], ['en']
    ])
  }
  if (!sheet.getRange(CELL.oldNames).getValue()) sheet.getRange(CELL.oldNames).setValue('No')
  sheet.getRange(CELL.pages).setBackground('#e8f0fe')
  sheet.getRange('C10:C17').setBackground('#e8f0fe').setHorizontalAlignment('left')
  sheet.getRange(CELL.range).setDataValidation(list(RANGES))
  sheet.getRange(CELL.start + ':' + CELL.end).setDataValidation(date).setNumberFormat('yyyy-mm-dd')
  sheet.getRange(CELL.step).setDataValidation(list(['Daily', 'Monthly']))
  sheet.getRange(CELL.traffic).setDataValidation(list(Object.keys(TRAFFIC)))
  sheet.getRange(CELL.oldNames).setDataValidation(list(['No', 'Yes'])).setNote(
    'Yes adds the views of every name that redirects here, like a page\'s title before it was renamed. Slower: one call per name.')
  sheet.getRange(CELL.status).setWrap(true)
  sheet.getRange(CELL.winner).setFontSize(14).setFontWeight('bold')
  sheet.getRange(CELL.table).offset(0, 0, 1, 4).setFontWeight('bold')
  sheet.getRange(CELL.table).offset(1, 1, 5, 1).setNumberFormat('#,##0')
  sheet.getRange(CELL.table).offset(1, 2, 5, 1).setNumberFormat('0.0%')
  sheet.getRange(CELL.table).offset(1, 3, 5, 1).setNumberFormat('#,##0')
  sheet.setColumnWidth(1, 20).setColumnWidth(2, 170).setColumnWidth(3, 340).setColumnWidths(4, 2, 110)
  sheet.setHiddenGridlines(true)
  applyRange_(sheet)
  return sheet
}

// Runs fetchViews whenever a Controls input changes. Needs a one-time permission prompt.
function turnOnAutoUpdate() {
  const ss = SpreadsheetApp.getActive()
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'autoUpdate').forEach(t => ScriptApp.deleteTrigger(t))
  ScriptApp.newTrigger('autoUpdate').forSpreadsheet(ss).onEdit().create()
  ss.toast('Charts now refresh whenever you change the Controls tab.', 'Trend Tracker')
}

function autoUpdate(e) {
  const r = e.range
  if (r.getSheet().getName() !== CONTROLS || r.getColumn() !== 3 || r.getRow() < 4 || r.getRow() > 17) return
  onEdit(e) // so a typed date switches the range to Custom before fetching
  fetchViews()
}

// ---------- Dates ----------

function yesterday_() {
  return new Date(Date.now() - 864e5).toISOString().slice(0, 10)
}

// A cell value (date or text) → '2025-10-14', or '' if it isn't a date.
function isoDate_(value) {
  if (value instanceof Date) return Utilities.formatDate(value, SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd')
  return /^\d{4}-\d{2}-\d{2}$/.test(String(value).trim()) ? String(value).trim() : ''
}
