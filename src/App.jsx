import React, { useMemo, useState } from 'react'
import * as XLSX from 'xlsx'
import dayjs from 'dayjs'
import { BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer } from 'recharts'

function formatNumber(n){ if(n===null||n===undefined||Number.isNaN(n)) return '–'; return n.toLocaleString('he-IL') }
function formatPercent(v,d=1){ if(!isFinite(v)) return '–'; return (v*100).toFixed(d)+'%' }

const COLS = {
  date: ['תאריך פנייה אחרונה','תאריך פנייה','תאריך','date','created'],
  source: ['אפיק פרסומי','מקור פנייה','מקור','utm_source','source'],
  topic: ['תחום עניין','מגמה','נושא','topic','program','major'],
  campus: ['מיקום','מקום לימוד','קמפוס','עיר','campus','branch','location'],
  status: ['סטטוס ליד','סטטוס','status','תוצאה']
}

function detectCols(cols){
  const lc = cols.map(c=>String(c).trim().toLowerCase())
  const pick = arr => {
    for(const k of arr){
      const kk = k.toLowerCase()
      const idx = lc.findIndex(c=>c.includes(kk))
      if(idx>=0) return cols[idx]
    }
    return null
  }
  return {
    date: pick(COLS.date),
    source: pick(COLS.source),
    topic: pick(COLS.topic),
    campus: pick(COLS.campus),
    status: pick(COLS.status),
  }
}

function toDate(val){
  // Supports Excel date serials, ISO, and DD/MM/YYYY
  if(val==null || val==='') return null
  if(typeof val==='number'){
    // Excel serial -> JS date
    const d = XLSX.SSF.parse_date_code(val)
    if(!d) return null
    return new Date(Date.UTC(d.y, d.m-1, d.d, d.H||0, d.M||0, d.S||0))
  }
  const s = String(val).trim()
  const iso = new Date(s)
  if(!isNaN(iso)) return iso
  const parts = s.split(/[./-]/)
  if(parts.length>=3){
    const [a,b,c] = parts
    // assume DD/MM/YYYY
    const dd = parseInt(a,10), mm = parseInt(b,10)-1, yy = parseInt(c,10)
    if(!isNaN(dd)&&!isNaN(mm)&&!isNaN(yy)){
      return new Date(yy<100?2000+yy:yy, mm, dd)
    }
  }
  return null
}

function parseSheet(sheet){
  const rows = XLSX.utils.sheet_to_json(sheet, {defval:null})
  if(!rows.length) return {rows:[], cols:null, mapping:null}
  const cols = Object.keys(rows[0])
  const mapping = detectCols(cols)
  const enriched = rows.map((r)=>{
    const d = toDate(r[mapping.date])
    return {
      __raw: r,
      __date: d,
      __month: d ? dayjs(d).format('YYYY-MM') : null,
      source: mapping.source ? String(r[mapping.source] ?? '').trim() : null,
      topic: mapping.topic ? String(r[mapping.topic] ?? '').trim() : null,
      campus: mapping.campus ? String(r[mapping.campus] ?? '').trim() : null,
      status: mapping.status ? String(r[mapping.status] ?? '').trim() : null,
    }
  })
  return {rows: enriched, cols, mapping}
}

function loadWorkbook(file){
  return new Promise((resolve,reject)=>{
    const reader = new FileReader()
    reader.onload = e => {
      try{
        const data = new Uint8Array(e.target.result)
        const wb = XLSX.read(data, {type:'array'}) // works for xlsx, xls, csv
        const all = []
        wb.SheetNames.forEach(name=>{
          const sh = wb.Sheets[name]
          const parsed = parseSheet(sh)
          all.push({...parsed, name})
        })
        resolve(all)
      }catch(err){ reject(err) }
    }
    reader.onerror = reject
    reader.readAsArrayBuffer(file)
  })
}

function uniq(arr){ return Array.from(new Set(arr.filter(Boolean))) }

export default function App(){
  const [sheets, setSheets] = useState([])
  const [error, setError] = useState(null)

  const [start, setStart] = useState('')
  const [end, setEnd] = useState('')

  const allRows = useMemo(()=> sheets.flatMap(s=>s.rows||[]), [sheets])
  const sources = useMemo(()=> uniq(allRows.map(r=>r.source)), [allRows])
  const topics = useMemo(()=> uniq(allRows.map(r=>r.topic)), [allRows])
  const campuses = useMemo(()=> uniq(allRows.map(r=>r.campus)), [allRows])

  const [selSources, setSelSources] = useState(new Set())
  const [selTopics, setSelTopics] = useState(new Set())
  const [selCampuses, setSelCampuses] = useState(new Set())

  const filtered = useMemo(()=>{
    return allRows.filter(r=>{
      if(r.__date && start){ if(r.__date < new Date(start)) return false }
      if(r.__date && end){ if(r.__date > new Date(end+'T23:59:59')) return false }
      if(selSources.size && r.source && !selSources.has(r.source)) return false
      if(selTopics.size && r.topic && !selTopics.has(r.topic)) return false
      if(selCampuses.size && r.campus && !selCampuses.has(r.campus)) return false
      return true
    })
  }, [allRows, start, end, selSources, selTopics, selCampuses])

  const kpis = useMemo(()=>{
    const total = filtered.length
    // no conversions in leads-only file; show counts we can
    const byHour = {}
    filtered.forEach(r=>{
      if(!r.__date) return
      const h = new Date(r.__date).getHours()
      byHour[h] = (byHour[h]||0)+1
    })
    const peakHour = Object.entries(byHour).sort((a,b)=>b[1]-a[1])[0]?.[0]

    const noAnswer = filtered.filter(r=> String(r.status||'').includes('אין מענה')).length
    return { total, noAnswer, noAnswerRate: total? noAnswer/total : 0, peakHour }
  }, [filtered])

  const leadsByMonthSource = useMemo(()=>{
    const map = {}
    filtered.forEach(r=>{
      const m = r.__month || 'לא ידוע'
      const s = r.source || 'לא ידוע'
      map[m] = map[m] || {month:m}
      map[m][s] = (map[m][s]||0)+1
    })
    return Object.values(map).sort((a,b)=> a.month.localeCompare(b.month))
  }, [filtered])

  const leadsByHour = useMemo(()=>{
    const hmap = {}
    filtered.forEach(r=>{
      const d = r.__date
      if(!d) return
      const h = new Date(d).getHours()
      hmap[h]=(hmap[h]||0)+1
    })
    return Object.entries(hmap).map(([hour,leads])=>({hour:Number(hour), leads})).sort((a,b)=>a.hour-b.hour)
  }, [filtered])

  const statusCounts = useMemo(()=>{
    const m = {}
    filtered.forEach(r=>{ const s = r.status || 'לא ידוע'; m[s]=(m[s]||0)+1 })
    return Object.entries(m).map(([status,count])=>({status, count})).sort((a,b)=>b.count-a.count).slice(0,20)
  }, [filtered])

  function toggle(setter, value){
    setter(prev=>{
      const n = new Set(prev)
      n.has(value) ? n.delete(value) : n.add(value)
      return n
    })
  }

  async function onFile(e){
    const file = e.target.files?.[0]
    if(!file) return
    try{
      setError(null)
      const wb = await loadWorkbook(file)
      setSheets(wb)
    }catch(err){
      console.error(err)
      setError('נכשל בקריאת הקובץ. ודא שזה Excel/CSV תקין.')
    }
  }

  return (
    <div className="container">
      <div className="row">
        <div className="col-12">
          <h1>דשבורד לידים – Smart BI</h1>
          <div className="muted">מעלה קובץ Excel/CSV → מקבל חתכים וגרפים. כל העיבוד בדפדפן.</div>
        </div>

        <div className="col-12 card" style={{marginTop:12}}>
          <div className="row">
            <div className="col-12">
              <div className="upload">
                <input type="file" accept=".xlsx,.xls,.csv" onChange={onFile} />
                <div className="muted" style={{marginTop:6}}>תמיכה בגיליונות מרובים – נזהה עמודות כמו תאריך, אפיק פרסומי, תחום עניין, מיקום, סטטוס.</div>
                {error && <div style={{color:'#b91c1c',marginTop:8}}>{error}</div>}
              </div>
            </div>
          </div>

          <div style={{marginTop:12, display:'flex', gap:10, alignItems:'center', flexWrap:'wrap'}}>
            <div>
              <label>מתאריך</label><br/>
              <input type="date" value={start} onChange={e=>setStart(e.target.value)} />
            </div>
            <div>
              <label>עד תאריך</label><br/>
              <input type="date" value={end} onChange={e=>setEnd(e.target.value)} />
            </div>

            <div>
              <label>מקורות</label><br/>
              <div className="chips">
                {sources.map(s=>(
                  <button key={s} className={selSources.has(s)?'pill btn':'pill btn-outline'} onClick={()=>toggle(setSelSources, s)}>{s||'לא ידוע'}</button>
                ))}
              </div>
            </div>

            <div>
              <label>תחומים</label><br/>
              <div className="chips">
                {topics.map(s=>(
                  <button key={s} className={selTopics.has(s)?'pill btn':'pill btn-outline'} onClick={()=>toggle(setSelTopics, s)}>{s||'לא ידוע'}</button>
                ))}
              </div>
            </div>

            <div>
              <label>קמפוסים</label><br/>
              <div className="chips">
                {campuses.map(s=>(
                  <button key={s} className={selCampuses.has(s)?'pill btn':'pill btn-outline'} onClick={()=>toggle(setSelCampuses, s)}>{s||'לא ידוע'}</button>
                ))}
              </div>
            </div>
          </div>
        </div>

        <div className="col-12 row" style={{marginTop:12}}>
          <div className="col-6">
            <div className="card">
              <h2>סיכום מהיר</h2>
              <div className="row">
                <div className="col-6"><div className="kpi"><div className="muted">סה״כ לידים</div><div style={{fontSize:22,fontWeight:700}}>{formatNumber(kpis.total)}</div></div></div>
                <div className="col-6"><div className="kpi"><div className="muted">אין מענה</div><div style={{fontSize:22,fontWeight:700}}>{formatNumber(kpis.noAnswer)}</div><div className="muted">{formatPercent(kpis.noAnswerRate)}</div></div></div>
                <div className="col-6"><div className="kpi"><div className="muted">שעת עומס</div><div style={{fontSize:22,fontWeight:700}}>{kpis.peakHour ?? '–'}</div></div></div>
              </div>
            </div>
          </div>
          <div className="col-6">
            <div className="card">
              <h2>לידים לפי חודש ומקור</h2>
              <div style={{width:'100%',height:280}}>
                <ResponsiveContainer>
                  <BarChart data={leadsByMonthSource}>
                    <CartesianGrid strokeDasharray="3 3" />
                    <XAxis dataKey="month" />
                    <YAxis />
                    <Tooltip />
                    <Legend />
                    {Array.from(new Set(filtered.map(r=>r.source||'לא ידוע'))).map(key=> (
                      <Bar key={key} dataKey={key} stackId="a" />
                    ))}
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </div>
          </div>

          <div className="col-6">
            <div className="card">
              <h2>לידים לפי שעה</h2>
              <div style={{width:'100%',height:280}}>
                <ResponsiveContainer>
                  <BarChart data={leadsByHour}>
                    <CartesianGrid strokeDasharray="3 3" />
                    <XAxis dataKey="hour" />
                    <YAxis />
                    <Tooltip />
                    <Bar dataKey="leads" />
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </div>
          </div>

          <div className="col-6">
            <div className="card">
              <h2>פילוח סטטוסים (Top 20)</h2>
              <div style={{width:'100%',height:280}}>
                <ResponsiveContainer>
                  <BarChart data={statusCounts}>
                    <CartesianGrid strokeDasharray="3 3" />
                    <XAxis dataKey="status" hide />
                    <YAxis />
                    <Tooltip />
                    <Bar dataKey="count" />
                  </BarChart>
                </ResponsiveContainer>
              </div>
              <div className="muted" style={{marginTop:6}}>טיפ: נקה/אחם ערכי סטטוס כדי לצמצם קטגוריות דומות.</div>
            </div>
          </div>
        </div>

        <div className="col-12 card" style={{marginTop:12}}>
          <h2>איך מחשבים CPL/CPR ועוד</h2>
          <div className="muted">
            כדי לקבל עלות לליד/נרשם ושאר מדדי טלפוניה, הוסף בעתיד קבצים נפרדים:
            <ul>
              <li><b>spend.csv</b> – עמודות: month (YYYY-MM), source, amount</li>
              <li><b>calls.csv</b> – עמודות: lead_id, ts, duration_sec, outcome, agent_id</li>
              <li><b>registrations.csv</b> – עמודות: lead_id, registered_at, closed_at, closed_status</li>
            </ul>
            ניתן להרחיב את האפליקציה קוד-פתוחית זו בקלות (קוד בפנים).
          </div>
        </div>

        <div className="col-12 footer">© Smart BI – הכל עובד מקומי בדפדפן. אפשר לפרוס ל‑Vercel ב‑2 פקודות.</div>
      </div>
    </div>
  )
}
