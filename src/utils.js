export const VOLNO = 'VOLNO'
export const DEFAULT_PLACES = ['Nové Hrady', 'České Budějovice Máj', VOLNO]

export const p2 = (n) => String(n).padStart(2, '0')
export const toMin = (s) => {
  if (!s) return null
  const [h, m] = s.split(':').map(Number)
  return h * 60 + m
}
export const fromMin = (min) => `${p2(Math.floor(min / 60))}:${p2(min % 60)}`
export const fmt = (min) => `${Math.floor(min / 60)}:${p2(min % 60)}`

const range = (a, b, step) => {
  const r = []
  for (let x = a; x <= b; x += step) r.push(fromMin(x))
  return r
}
export const TIMES = range(5 * 60, 23 * 60 + 30, 30)
export const LUNCHES = ['00:15', '00:30', '00:45', '01:00', '01:30']

// Те саме, що формула в Excel: MOD((до - від) - обід, 1). Без "від" або "до" = 0
export const minutesOf = (e) => {
  const f = toMin(e?.from)
  const t = toMin(e?.to)
  if (f == null || t == null) return 0
  const l = toMin(e.lunch) || 0
  return (((t - f - l) % 1440) + 1440) % 1440
}

export const daysIn = (y, m) => new Date(y, m + 1, 0).getDate()
export const keyOf = (y, m, d) => `${y}-${p2(m + 1)}-${p2(d)}` // m: 0-11

const STORE = 'timesheet:v1'
export function load() {
  try {
    const s = JSON.parse(localStorage.getItem(STORE))
    if (s && s.entries) return { entries: s.entries, places: s.places || DEFAULT_PLACES }
  } catch {}
  return { entries: {}, places: DEFAULT_PLACES }
}
export function save(entries, places) {
  try {
    localStorage.setItem(STORE, JSON.stringify({ entries, places }))
  } catch {}
}

function download(blob, name) {
  const a = document.createElement('a')
  a.href = URL.createObjectURL(blob)
  a.download = name
  a.click()
  setTimeout(() => URL.revokeObjectURL(a.href), 1000)
}

export async function exportMonth(y, m, entries) {
  const { default: ExcelJS } = await import('exceljs')
  const wb = new ExcelJS.Workbook()
  const ws = wb.addWorksheet(`${y}-${p2(m + 1)}`)
  ws.columns = [
    { header: 'Дата', width: 13 },
    { header: 'місце проведення робіт', width: 26 },
    { header: 'години від', width: 12 },
    { header: 'години до', width: 12 },
    { header: 'обід', width: 9 },
    { header: 'всього годин', width: 14 },
  ]
  ws.views = [{ state: 'frozen', ySplit: 1 }]
  const head = ws.getRow(1)
  head.font = { bold: true }
  head.eachCell((c) => {
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFBDE3F5' } }
  })

  const frac = (s) => (toMin(s) == null ? null : toMin(s) / 1440)
  const n = daysIn(y, m)
  let total = 0
  for (let d = 1; d <= n; d++) {
    const r = d + 1
    const e = entries[keyOf(y, m, d)] || {}
    const mins = minutesOf(e)
    total += mins
    const row = ws.addRow([
      new Date(Date.UTC(y, m, d)),
      e.place || null,
      frac(e.from),
      frac(e.to),
      frac(e.lunch),
      { formula: `IF(OR(C${r}="",D${r}=""),0,MOD((D${r}-C${r})-E${r},1))`, result: mins / 1440 },
    ])
    row.getCell(1).numFmt = 'dd.mm.yyyy'
    ;[3, 4, 5].forEach((c) => (row.getCell(c).numFmt = 'h:mm'))
    row.getCell(6).numFmt = '[h]:mm'
    row.alignment = { horizontal: 'center' }
  }
  const sum = ws.addRow(['Разом', null, null, null, null, { formula: `SUM(F2:F${n + 1})`, result: total / 1440 }])
  sum.font = { bold: true }
  sum.getCell(6).numFmt = '[h]:mm'
  sum.alignment = { horizontal: 'center' }

  const buf = await wb.xlsx.writeBuffer()
  download(
    new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
    `godyny-${y}-${p2(m + 1)}.xlsx`
  )
}

// Читає таблицю у форматі: Дата | місце | від | до | обід | всього
export async function importXlsx(file) {
  const { default: ExcelJS } = await import('exceljs')
  const wb = new ExcelJS.Workbook()
  await wb.xlsx.load(await file.arrayBuffer())
  const out = {}
  wb.eachSheet((ws) =>
    ws.eachRow((row) => {
      const v = (i) => {
        const x = row.getCell(i).value
        if (x && typeof x === 'object' && !(x instanceof Date)) {
          if ('result' in x) return x.result
          if (x.richText) return x.richText.map((t) => t.text).join('')
          return null
        }
        return x
      }
      const d = v(1)
      if (!(d instanceof Date)) return
      const hm = (x) => {
        let min = null
        if (x instanceof Date) min = Math.round((x.getTime() - Date.UTC(1899, 11, 30)) / 60000)
        else if (typeof x === 'number') min = Math.round(x * 1440)
        return min == null ? '' : fromMin(((min % 1440) + 1440) % 1440)
      }
      const e = { place: String(v(2) || '').trim(), from: hm(v(3)), to: hm(v(4)), lunch: hm(v(5)) }
      if (!e.place && !e.to) return
      out[d.toISOString().slice(0, 10)] = e
    })
  )
  return out
}
