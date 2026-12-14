import { useEffect, useRef, useState } from 'react'
import { VOLNO, TIMES, LUNCHES, p2, minutesOf, fmt, keyOf, daysIn, load, save, exportMonth, importXlsx } from './utils.js'

function Sel({ value, options, onChange, disabled, label }) {
  const opts = !value || options.includes(value) ? options : [...options, value].sort()
  return (
    <select aria-label={label} value={value || ''} disabled={disabled} onChange={(e) => onChange(e.target.value)}>
      <option value="">—</option>
      {opts.map((o) => (
        <option key={o} value={o}>{o}</option>
      ))}
    </select>
  )
}

export default function App() {
  const [data] = useState(load)
  const [entries, setEntries] = useState(data.entries)
  const [places, setPlaces] = useState(data.places)
  const today = new Date()
  const [{ y, m }, setYm] = useState({ y: today.getFullYear(), m: today.getMonth() })
  const [newPlace, setNewPlace] = useState('')
  const fileRef = useRef(null)

  useEffect(() => {
    save(entries, places)
  }, [entries, places])

  const days = Array.from({ length: daysIn(y, m) }, (_, i) => i + 1)
  const total = days.reduce((s, d) => s + minutesOf(entries[keyOf(y, m, d)]), 0)
  const worked = days.filter((d) => minutesOf(entries[keyOf(y, m, d)]) > 0).length

  const go = (n) =>
    setYm(({ y, m }) => {
      const d = new Date(y, m + n, 1)
      return { y: d.getFullYear(), m: d.getMonth() }
    })

  const setField = (k, field, value) =>
    setEntries((prev) => {
      const e = { ...(prev[k] || {}), [field]: value }
      if (field === 'place') {
        if (value === VOLNO) {
          e.from = ''
          e.to = ''
          e.lunch = ''
        } else if (value) {
          e.from = e.from || '07:00'
          e.lunch = e.lunch || '00:30'
        }
      }
      const next = { ...prev }
      if (!e.place && !e.from && !e.to) delete next[k]
      else next[k] = e
      return next
    })

  const clearDay = (k) =>
    setEntries((prev) => {
      const next = { ...prev }
      delete next[k]
      return next
    })

  const addPlace = (ev) => {
    ev.preventDefault()
    const p = newPlace.trim()
    if (p && !places.includes(p)) setPlaces([...places, p])
    setNewPlace('')
  }

  const onImport = async (ev) => {
    const f = ev.target.files[0]
    ev.target.value = ''
    if (!f) return
    try {
      const inc = await importXlsx(f)
      const keys = Object.keys(inc).sort()
      if (!keys.length) return alert('У файлі не знайдено рядків з датою і місцем робіт.')
      setEntries((p) => ({ ...p, ...inc }))
      setPlaces((p) => [...new Set([...p, ...Object.values(inc).map((e) => e.place).filter(Boolean)])])
      const [yy, mm] = keys[keys.length - 1].split('-').map(Number)
      setYm({ y: yy, m: mm - 1 })
    } catch (err) {
      alert('Не вдалося прочитати файл: ' + err.message)
    }
  }

  const title = new Date(y, m, 1).toLocaleDateString('uk-UA', { month: 'long', year: 'numeric' })
  const todayKey = keyOf(today.getFullYear(), today.getMonth(), today.getDate())

  return (
    <div className="wrap">
      <header>
        <div className="nav">
          <button onClick={() => go(-1)} aria-label="Попередній місяць">‹</button>
          <h1>{title}</h1>
          <button onClick={() => go(1)} aria-label="Наступний місяць">›</button>
        </div>
        <div className="total">
          <b>{fmt(total)}</b>
          <span>годин за місяць</span>
          <small>{(total / 60).toFixed(2).replace('.', ',')} год у десятковому вигляді, робочих днів: {worked}</small>
        </div>
      </header>

      <div className="scroll">
        <table>
          <thead>
            <tr>
              <th>Дата</th>
              <th>Місце робіт</th>
              <th>Від</th>
              <th>До</th>
              <th>Обід</th>
              <th className="r">Всього</th>
              <th></th>
            </tr>
          </thead>
          <tbody>
            {days.map((d) => {
              const k = keyOf(y, m, d)
              const e = entries[k] || {}
              const dow = new Date(y, m, d).getDay()
              const off = e.place === VOLNO
              const cls = [dow === 0 || dow === 6 ? 'we' : '', k === todayKey ? 'today' : ''].join(' ')
              return (
                <tr key={k} className={cls}>
                  <td className="date">
                    {p2(d)}.{p2(m + 1)}
                    <small>{new Date(y, m, d).toLocaleDateString('uk-UA', { weekday: 'short' })}</small>
                  </td>
                  <td><Sel label="Місце робіт" value={e.place} options={places} onChange={(v) => setField(k, 'place', v)} /></td>
                  <td><Sel label="Година початку" value={e.from} options={TIMES} disabled={off} onChange={(v) => setField(k, 'from', v)} /></td>
                  <td><Sel label="Година кінця" value={e.to} options={TIMES} disabled={off} onChange={(v) => setField(k, 'to', v)} /></td>
                  <td><Sel label="Обід" value={e.lunch} options={LUNCHES} disabled={off} onChange={(v) => setField(k, 'lunch', v)} /></td>
                  <td className="r sum">{fmt(minutesOf(e))}</td>
                  <td>{entries[k] && <button className="x" onClick={() => clearDay(k)} aria-label="Очистити день">×</button>}</td>
                </tr>
              )
            })}
          </tbody>
        </table>
      </div>

      <div className="tools">
        <button className="primary" onClick={() => exportMonth(y, m, entries)}>Експорт у .xlsx</button>
        <button onClick={() => fileRef.current.click()}>Імпорт з .xlsx</button>
        <input ref={fileRef} type="file" accept=".xlsx" hidden onChange={onImport} />
        <form onSubmit={addPlace} className="addplace">
          <input value={newPlace} onChange={(e) => setNewPlace(e.target.value)} placeholder="Нове місце робіт" />
          <button type="submit">Додати місце</button>
        </form>
      </div>
    </div>
  )
}
