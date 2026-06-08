import { useState, useEffect } from 'react'
import { createClient } from '@supabase/supabase-js'
import * as XLSX from 'xlsx'

const SUPA_URL = import.meta.env.VITE_SUPABASE_URL || ''
const SUPA_KEY = import.meta.env.VITE_SUPABASE_ANON_KEY || ''
const supabase = createClient(SUPA_URL, SUPA_KEY)

// ── Constants ──────────────────────────────────────────────
const MONTHS_TH = ['มกราคม','กุมภาพันธ์','มีนาคม','เมษายน','พฤษภาคม','มิถุนายน',
                   'กรกฎาคม','สิงหาคม','กันยายน','ตุลาคม','พฤศจิกายน','ธันวาคม']
const DAYS_TH = ['อา','จ','อ','พ','พฤ','ศ','ส']

const TIME_SLOTS = [
  { key:'std_morning',   label:'STD เช้า',      sub:'08:00–12:00 · 4.00 ชม.', hours:4.00,  color:'#34C759' },
  { key:'ot_midday',     label:'OT ผ่าเที่ยง', sub:'12:00–13:00 · 1.00 ชม.', hours:1.00,  color:'#FF9500' },
  { key:'std_afternoon', label:'STD บ่าย',      sub:'13:00–17:00 · 4.00 ชม.', hours:4.00,  color:'#34C759' },
  { key:'ot_evening',    label:'OT ผ่าเย็น',   sub:'17:00–17:45 · 0.45 ชม.', hours:0.45,  color:'#FF9500' },
  { key:'ot1',           label:'OT 1',           sub:'18:15–20:15 · 2.00 ชม.', hours:2.00,  color:'#FF375F' },
  { key:'ot2',           label:'OT 2',           sub:'20:15–21:15 · 1.00 ชม.', hours:1.00,  color:'#FF375F' },
  { key:'ot3',           label:'OT 3',           sub:'21:15–22:15 · 1.00 ชม.', hours:1.00,  color:'#FF375F' },
]

// ── Helpers ────────────────────────────────────────────────
function todayStr() {
  const d = new Date()
  return `${d.getFullYear()}-${pad(d.getMonth()+1)}-${pad(d.getDate())}`
}
function pad(n) { return String(n).padStart(2,'0') }
function dateStr(y,m,d) { return `${y}-${pad(m)}-${pad(d)}` }
function monthKey(y,m) { return `${y}-${pad(m)}` }
function daysInMonth(y,m) { return new Date(y,m,0).getDate() }
function firstDow(y,m) { return new Date(y,m-1,1).getDay() }
function getDow(ds) { return new Date(ds+'T00:00:00').getDay() }

// ── UI Components ──────────────────────────────────────────
function Card({ children, style={} }) {
  return <div style={{ background:'rgba(20,20,22,0.97)', backdropFilter:'blur(20px)', borderRadius:16, border:'1px solid rgba(255,255,255,0.07)', ...style }}>{children}</div>
}

function Btn({ children, onClick, color='#007AFF', ghost=false, full=false, disabled=false, danger=false, small=false, style={} }) {
  const bg = danger?(ghost?'rgba(255,59,48,0.1)':'#FF3B30'):ghost?`${color}18`:color
  const cl = danger?(ghost?'#FF3B30':'#fff'):ghost?color:'#fff'
  return (
    <button onClick={disabled?undefined:onClick} style={{ border:'none', borderRadius:small?8:12, fontSize:small?13:15, fontWeight:600, padding:small?'8px 14px':'12px 20px', cursor:disabled?'not-allowed':'pointer', fontFamily:'inherit', width:full?'100%':'auto', opacity:disabled?0.35:1, background:bg, color:cl, WebkitTapHighlightColor:'transparent', ...style }}>{children}</button>
  )
}

function FL({ children }) {
  return <label style={{ fontSize:12, color:'#555', fontWeight:700, textTransform:'uppercase', letterSpacing:0.5, display:'block', marginBottom:6 }}>{children}</label>
}

function Toggle({ on, onChange, color='#34C759', label, sub }) {
  return (
    <div style={{ display:'flex', justifyContent:'space-between', alignItems:'center', padding:'10px 0' }}>
      <div>
        {label && <div style={{ fontSize:15, color:'#f0f0f0', fontWeight:500 }}>{label}</div>}
        {sub && <div style={{ fontSize:12, color:'#555', marginTop:2 }}>{sub}</div>}
      </div>
      <button onClick={()=>onChange(!on)} style={{ background:on?color:'rgba(255,255,255,0.1)', border:'none', borderRadius:14, width:52, height:30, cursor:'pointer', position:'relative', transition:'background 0.2s', flexShrink:0, WebkitTapHighlightColor:'transparent' }}>
        <div style={{ position:'absolute', top:3, left:on?25:3, width:24, height:24, borderRadius:'50%', background:'#fff', transition:'left 0.2s', boxShadow:'0 1px 4px rgba(0,0,0,0.3)' }}/>
      </button>
    </div>
  )
}

function Toast({ msg, color }) {
  return <div style={{ position:'fixed', bottom:'calc(24px + env(safe-area-inset-bottom))', left:'50%', transform:'translateX(-50%)', background:color, color:'#fff', padding:'10px 20px', borderRadius:20, fontSize:14, fontWeight:600, zIndex:9999, whiteSpace:'nowrap', animation:'fadeIn 0.2s ease', boxShadow:'0 4px 16px rgba(0,0,0,0.4)' }}>{msg}</div>
}

// ── LOGIN ──────────────────────────────────────────────────
function LoginPage() {
  const [loading, setLoading] = useState(false)
  return (
    <div style={{ minHeight:'100vh', background:'#080808', display:'flex', alignItems:'center', justifyContent:'center', fontFamily:'inherit', padding:20 }}>
      <div style={{ width:'100%', maxWidth:340, textAlign:'center' }}>
        <div style={{ width:72, height:72, borderRadius:20, margin:'0 auto 28px', background:'linear-gradient(135deg,#007AFF,#5856D6)', display:'flex', alignItems:'center', justifyContent:'center', fontSize:36 }}>📋</div>
        <h1 style={{ fontSize:28, fontWeight:700, color:'#f0f0f0', marginBottom:8 }}>Timesheet</h1>
        <p style={{ fontSize:15, color:'#555', marginBottom:40, lineHeight:1.6 }}>บันทึกเวลาทำงานรายวัน</p>
        <Card style={{ padding:24 }}>
          <button onClick={async()=>{setLoading(true);await supabase.auth.signInWithOAuth({provider:'google',options:{redirectTo:window.location.origin}})}} disabled={loading}
            style={{ width:'100%', padding:14, background:'#1c1c1e', border:'1px solid #2c2c2e', borderRadius:14, fontSize:16, fontWeight:500, cursor:'pointer', display:'flex', alignItems:'center', justifyContent:'center', gap:12, fontFamily:'inherit', color:'#f0f0f0', WebkitTapHighlightColor:'transparent' }}>
            <svg width="20" height="20" viewBox="0 0 48 48">
              <path fill="#EA4335" d="M24 9.5c3.54 0 6.71 1.22 9.21 3.6l6.85-6.85C35.9 2.38 30.47 0 24 0 14.62 0 6.51 5.38 2.56 13.22l7.98 6.19C12.43 13.72 17.74 9.5 24 9.5z"/>
              <path fill="#4285F4" d="M46.98 24.55c0-1.57-.15-3.09-.38-4.55H24v9.02h12.94c-.58 2.96-2.26 5.48-4.78 7.18l7.73 6c4.51-4.18 7.09-10.36 7.09-17.65z"/>
              <path fill="#FBBC05" d="M10.53 28.59c-.48-1.45-.76-2.99-.76-4.59s.27-3.14.76-4.59l-7.98-6.19C.92 16.46 0 20.12 0 24c0 3.88.92 7.54 2.56 10.78l7.97-6.19z"/>
              <path fill="#34A853" d="M24 48c6.48 0 11.93-2.13 15.89-5.81l-7.73-6c-2.18 1.48-4.97 2.31-8.16 2.31-6.26 0-11.57-4.22-13.47-9.91l-7.98 6.19C6.51 42.62 14.62 48 24 48z"/>
            </svg>
            {loading?'กำลังเข้าสู่ระบบ...':'เข้าสู่ระบบด้วย Google'}
          </button>
        </Card>
      </div>
    </div>
  )
}

// ── ONBOARDING ─────────────────────────────────────────────
function Onboarding({ userId, onComplete }) {
  const [form, setForm] = useState({ employee_name:'', id_no:'', position:'', project_code:'', job_code:'', category:'', activity:'' })
  const [saving, setSaving] = useState(false)
  const set = (k,v) => setForm(f=>({...f,[k]:v}))
  const isValid = Object.values(form).every(v=>v.trim())
  const iStyle = { width:'100%', padding:'12px 14px', borderRadius:12, background:'rgba(255,255,255,0.06)', border:'1px solid rgba(255,255,255,0.1)', fontSize:15, color:'#f0f0f0', fontFamily:'inherit', outline:'none', boxSizing:'border-box' }
  const fields = [
    { k:'employee_name', l:'ชื่อ-นามสกุล (EN)', ph:'Mr.Firstname Lastname' },
    { k:'id_no', l:'ID No.', ph:'LS01047' },
    { k:'position', l:'Position', ph:'Supervisor' },
    { k:'project_code', l:'Project Code', ph:'C25A001' },
    { k:'job_code', l:'Job Code', ph:'WNWPPB' },
    { k:'category', l:'Category', ph:'CO' },
    { k:'activity', l:'Activity', ph:'PCDCE' },
  ]
  async function save() {
    setSaving(true)
    await supabase.from('user_profiles').upsert({ id:userId, ...form, onboarded:true })
    const { data } = await supabase.from('user_profiles').select('*').eq('id',userId).single()
    onComplete(data)
  }
  return (
    <div style={{ position:'fixed', inset:0, zIndex:500, background:'#080808', overflowY:'auto', fontFamily:'inherit' }}>
      <div style={{ maxWidth:440, margin:'0 auto', padding:'40px 20px 80px' }}>
        <div style={{ marginBottom:28 }}>
          <div style={{ fontSize:13, color:'#007AFF', fontWeight:600, letterSpacing:0.5, marginBottom:6 }}>ตั้งค่าครั้งแรก</div>
          <div style={{ fontSize:26, fontWeight:700, color:'#f0f0f0' }}>ข้อมูลพนักงาน</div>
          <div style={{ fontSize:15, color:'#555', marginTop:6 }}>กรอกครั้งเดียว ใช้ใน Timesheet ทุกเดือน</div>
        </div>
        <div style={{ display:'flex', flexDirection:'column', gap:16 }}>
          {fields.map(f=>(
            <div key={f.k}>
              <FL>{f.l}</FL>
              <input value={form[f.k]} onChange={e=>set(f.k,e.target.value)} placeholder={f.ph} style={iStyle}/>
            </div>
          ))}
          <Btn onClick={save} disabled={!isValid||saving} full style={{ marginTop:8 }}>
            {saving?'กำลังบันทึก...':'เริ่มใช้งาน →'}
          </Btn>
        </div>
      </div>
    </div>
  )
}

// ── DAY MODAL ──────────────────────────────────────────────
function DayModal({ date, entry, isHoliday, onSave, onClose }) {
  const d = new Date(date+'T00:00:00')
  const isSun = d.getDay() === 0
  const [form, setForm] = useState(()=>{
    if (entry) return { ...entry }
    return { is_present:!isSun&&!isHoliday, std_morning:!isSun&&!isHoliday, ot_midday:false, std_afternoon:!isSun&&!isHoliday, ot_evening:false, ot1:false, ot2:false, ot3:false, remark:'' }
  })
  const set = (k,v) => setForm(f=>({...f,[k]:v}))
  function togglePresent(v) {
    setForm(f=>({ ...f, is_present:v, std_morning:v, std_afternoon:v, ot_midday:false, ot_evening:false, ot1:false, ot2:false, ot3:false }))
  }
  return (
    <div style={{ position:'fixed', inset:0, zIndex:300, display:'flex', alignItems:'flex-end', justifyContent:'center', background:'rgba(0,0,0,0.75)', backdropFilter:'blur(12px)' }}>
      <div onClick={onClose} style={{ position:'absolute', inset:0 }}/>
      <div style={{ position:'relative', width:'100%', maxWidth:480, maxHeight:'90vh', overflowY:'auto', zIndex:1, animation:'slideUp 0.25s ease' }}>
        <Card style={{ borderRadius:'20px 20px 0 0', paddingBottom:'calc(16px + env(safe-area-inset-bottom))' }}>
          <div style={{ padding:'14px 16px 12px', borderBottom:'1px solid rgba(255,255,255,0.07)', display:'flex', justifyContent:'space-between', alignItems:'center', position:'sticky', top:0, background:'rgba(20,20,22,0.98)', zIndex:1 }}>
            <div>
              <div style={{ fontSize:16, fontWeight:700, color:'#f0f0f0' }}>
                {DAYS_TH[d.getDay()]}. {d.getDate()} {MONTHS_TH[d.getMonth()]} {d.getFullYear()}
              </div>
              {isHoliday && <div style={{ fontSize:12, color:'#c084fc', marginTop:2 }}>🎌 วันหยุดนักขัตฤกษ์</div>}
            </div>
            <button onClick={onClose} style={{ background:'rgba(255,255,255,0.08)', border:'none', width:30, height:30, borderRadius:'50%', cursor:'pointer', color:'#666', fontSize:16, WebkitTapHighlightColor:'transparent' }}>✕</button>
          </div>
          <div style={{ padding:'12px 16px 8px', display:'flex', flexDirection:'column', gap:6 }}>
            {/* Present toggle */}
            <div style={{ padding:'2px 14px', background:form.is_present?'rgba(52,199,89,0.08)':'rgba(255,59,48,0.08)', borderRadius:12, border:`1px solid ${form.is_present?'rgba(52,199,89,0.2)':'rgba(255,59,48,0.2)'}`, marginBottom:4 }}>
              <Toggle on={form.is_present} onChange={togglePresent} color="#34C759" label={form.is_present?'✅ มาทำงาน':'🔴 ไม่มาทำงาน / ลา / ขาด'}/>
            </div>
            {/* Time slots */}
            {form.is_present && TIME_SLOTS.map(slot=>(
              <div key={slot.key} style={{ padding:'2px 14px', background:form[slot.key]?`${slot.color}10`:'transparent', borderRadius:10, border:`1px solid ${form[slot.key]?`${slot.color}25`:'transparent'}` }}>
                <Toggle on={form[slot.key]} onChange={v=>set(slot.key,v)} color={slot.color} label={slot.label} sub={slot.sub}/>
              </div>
            ))}
            {/* Remark */}
            <div style={{ marginTop:8, marginBottom:8 }}>
              <FL>Remark (ไม่บังคับ)</FL>
              <input value={form.remark||''} onChange={e=>set('remark',e.target.value)} placeholder="หมายเหตุ..." style={{ width:'100%', padding:'10px 14px', borderRadius:10, background:'rgba(255,255,255,0.06)', border:'1px solid rgba(255,255,255,0.1)', fontSize:14, color:'#f0f0f0', fontFamily:'inherit', outline:'none', boxSizing:'border-box' }}/>
            </div>
            <div style={{ display:'flex', gap:10 }}>
              <Btn onClick={()=>onSave(form)} full>บันทึก</Btn>
              <Btn onClick={onClose} ghost full>ยกเลิก</Btn>
            </div>
          </div>
        </Card>
      </div>
    </div>
  )
}

// ── HOLIDAY MODAL ──────────────────────────────────────────
function HolidayModal({ year, month, holidays, onSave, onClose }) {
  const [list, setList] = useState(holidays||[])
  const [newDate, setNewDate] = useState('')
  function add() {
    if (!newDate||list.includes(newDate)) return
    setList(l=>[...l,newDate].sort())
    setNewDate('')
  }
  return (
    <div style={{ position:'fixed', inset:0, zIndex:300, display:'flex', alignItems:'flex-end', justifyContent:'center', background:'rgba(0,0,0,0.75)', backdropFilter:'blur(12px)' }}>
      <div onClick={onClose} style={{ position:'absolute', inset:0 }}/>
      <div style={{ position:'relative', width:'100%', maxWidth:480, zIndex:1, animation:'slideUp 0.25s ease' }}>
        <Card style={{ borderRadius:'20px 20px 0 0', padding:'16px 16px calc(24px + env(safe-area-inset-bottom))' }}>
          <div style={{ display:'flex', justifyContent:'space-between', alignItems:'center', marginBottom:16 }}>
            <div style={{ fontSize:16, fontWeight:700, color:'#c084fc' }}>🎌 วันหยุดนักขัตฤกษ์ เดือน {MONTHS_TH[month-1]}</div>
            <button onClick={onClose} style={{ background:'rgba(255,255,255,0.08)', border:'none', width:30, height:30, borderRadius:'50%', cursor:'pointer', color:'#666', fontSize:16, WebkitTapHighlightColor:'transparent' }}>✕</button>
          </div>
          <div style={{ display:'flex', gap:8, marginBottom:12 }}>
            <input type="date" value={newDate} onChange={e=>setNewDate(e.target.value)} min={dateStr(year,month,1)} max={dateStr(year,month,daysInMonth(year,month))}
              style={{ flex:1, padding:'10px 12px', borderRadius:10, background:'rgba(255,255,255,0.06)', border:'1px solid rgba(255,255,255,0.1)', color:'#f0f0f0', fontFamily:'inherit', fontSize:14, outline:'none' }}/>
            <Btn onClick={add} disabled={!newDate} color="#a855f7" small>+ เพิ่ม</Btn>
          </div>
          <div style={{ display:'flex', flexDirection:'column', gap:6, marginBottom:16, maxHeight:200, overflowY:'auto' }}>
            {list.length===0&&<div style={{ textAlign:'center', color:'#555', fontSize:14, padding:16 }}>ยังไม่มีวันหยุด</div>}
            {list.map(ds=>{
              const dt = new Date(ds+'T00:00:00')
              return (
                <div key={ds} style={{ display:'flex', justifyContent:'space-between', alignItems:'center', padding:'8px 12px', borderRadius:10, background:'rgba(168,85,247,0.1)', border:'1px solid rgba(168,85,247,0.2)' }}>
                  <span style={{ color:'#c084fc', fontSize:14, fontWeight:500 }}>{DAYS_TH[dt.getDay()]}. {dt.getDate()} {MONTHS_TH[dt.getMonth()]} {dt.getFullYear()}</span>
                  <button onClick={()=>setList(l=>l.filter(x=>x!==ds))} style={{ background:'none', border:'none', color:'#f87171', cursor:'pointer', fontSize:16, WebkitTapHighlightColor:'transparent' }}>✕</button>
                </div>
              )
            })}
          </div>
          <Btn onClick={()=>onSave(list)} full color="#a855f7">บันทึกวันหยุด</Btn>
        </Card>
      </div>
    </div>
  )
}

// ── EXCEL EXPORT ───────────────────────────────────────────
function setCell(ws, addr, value, type) {
  if (ws[addr]) { ws[addr].v=value; ws[addr].t=type; delete ws[addr].f }
  else ws[addr] = { v:value, t:type }
}
function setDash(ws) {
  ;['M14','N14','O14','P14','Q14','R14','S14','T14'].forEach(a=>setCell(ws,a,'-','s'))
}

async function exportToExcel({ year, month, entries, userProfile, workDesc, holidays }) {
  const res = await fetch('/Template_time_sheet.xlsx')
  if (!res.ok) throw new Error('ไม่พบไฟล์ Template_time_sheet.xlsx ใน public folder')
  const buf = await res.arrayBuffer()
  const wb = XLSX.read(buf, { type:'array', cellStyles:true })
  const total = daysInMonth(year, month)
  const map = {}
  entries.forEach(e => { map[parseInt(e.date.split('-')[2])] = e })

  for (let day=1; day<=31; day++) {
    const ws = wb.Sheets[String(day)]
    if (!ws) continue
    // Fill user info always
    setCell(ws,'B14', userProfile.id_no, 's')
    setCell(ws,'C14', userProfile.employee_name, 's')
    setCell(ws,'G14', userProfile.position, 's')
    setCell(ws,'H14', userProfile.project_code, 's')
    setCell(ws,'I14', userProfile.job_code, 's')
    setCell(ws,'J14', userProfile.category, 's')
    setCell(ws,'K14', userProfile.activity, 's')
    setCell(ws,'L14', workDesc, 's')
    setCell(ws,'U14', '', 's')

    if (day > total) { setDash(ws); continue }

    const ds = dateStr(year, month, day)
    const dow = getDow(ds)
    const isOff = dow===0 || (holidays||[]).includes(ds)
    const e = map[day]
    const absent = isOff || (e && !e.is_present)

    if (absent) { setDash(ws); continue }

    const src = e || { std_morning:true, ot_midday:false, std_afternoon:true, ot_evening:false, ot1:false, ot2:false, ot3:false, remark:'' }
    setCell(ws,'M14','-','s') // early OT not used
    setCell(ws,'N14', src.std_morning   ? 4.00 : '-', src.std_morning   ? 'n':'s')
    setCell(ws,'O14', src.ot_midday     ? 1.00 : '-', src.ot_midday     ? 'n':'s')
    setCell(ws,'P14', src.std_afternoon ? 4.00 : '-', src.std_afternoon ? 'n':'s')
    setCell(ws,'Q14', src.ot_evening    ? 0.45 : '-', src.ot_evening    ? 'n':'s')
    setCell(ws,'R14', src.ot1           ? 2.00 : '-', src.ot1           ? 'n':'s')
    setCell(ws,'S14', src.ot2           ? 1.00 : '-', src.ot2           ? 'n':'s')
    setCell(ws,'T14', src.ot3           ? 1.00 : '-', src.ot3           ? 'n':'s')
    if (src.remark) setCell(ws,'U14', src.remark, 's')
  }

  const filename = `Timesheet_${MONTHS_TH[month-1]}_${year}.xlsx`
  XLSX.writeFile(wb, filename)
  return filename
}

// ── EXPORT PAGE ────────────────────────────────────────────
function ExportPage({ userId, userProfile, onBack }) {
  const now = new Date()
  const [year, setYear] = useState(now.getFullYear())
  const [month, setMonth] = useState(now.getMonth()+1)
  const [workDesc, setWorkDesc] = useState('')
  const [history, setHistory] = useState([])
  const [loading, setLoading] = useState(false)
  const [toast, setToast] = useState(null)
  const [monthSettings, setMonthSettings] = useState(null)

  function showToast(msg,color='#34C759') { setToast({msg,color}); setTimeout(()=>setToast(null),3500) }

  useEffect(()=>{ fetchData() },[year,month])

  async function fetchData() {
    const mk = monthKey(year,month)
    const [{ data:hist },{ data:ms }] = await Promise.all([
      supabase.from('export_history').select('*').eq('user_id',userId).order('exported_at',{ascending:false}).limit(15),
      supabase.from('monthly_settings').select('*').eq('user_id',userId).eq('month_year',mk).single(),
    ])
    setHistory(hist||[])
    if (ms) { setMonthSettings(ms); setWorkDesc(ms.work_description||'') }
    else { setMonthSettings(null); setWorkDesc('') }
  }

  async function handleExport() {
    if (!workDesc.trim()) { showToast('กรุณาใส่คำอธิบายงาน','#FF3B30'); return }
    setLoading(true)
    try {
      const mk = monthKey(year,month)
      // Save work desc
      const { data:ms } = await supabase.from('monthly_settings').upsert({ user_id:userId, month_year:mk, work_description:workDesc, holidays:monthSettings?.holidays||[] }).select().single()
      // Fetch entries
      const { data:entries } = await supabase.from('timesheet_entries').select('*').eq('user_id',userId).gte('date',dateStr(year,month,1)).lte('date',dateStr(year,month,daysInMonth(year,month)))
      // Export
      const filename = await exportToExcel({ year, month, entries:entries||[], userProfile, workDesc, holidays:ms?.holidays||[] })
      // Save history
      await supabase.from('export_history').insert({ user_id:userId, month_year:mk })
      fetchData()
      showToast(`✅ Export สำเร็จ: ${filename}`)
    } catch(err) {
      showToast(`❌ ${err.message}`,'#FF3B30')
    }
    setLoading(false)
  }

  function prevMonth() { if(month===1){setMonth(12);setYear(y=>y-1)}else setMonth(m=>m-1) }
  function nextMonth() { if(month===12){setMonth(1);setYear(y=>y+1)}else setMonth(m=>m+1) }

  return (
    <div style={{ minHeight:'100vh', background:'#080808', fontFamily:'inherit', paddingBottom:40 }}>
      <div style={{ background:'rgba(8,8,8,0.97)', backdropFilter:'blur(20px)', borderBottom:'1px solid rgba(255,255,255,0.06)', padding:'calc(12px + env(safe-area-inset-top)) 16px 12px', display:'flex', justifyContent:'space-between', alignItems:'center', position:'sticky', top:0, zIndex:50 }}>
        <button onClick={onBack} style={{ background:'none', border:'none', color:'#007AFF', fontSize:16, cursor:'pointer', fontFamily:'inherit', WebkitTapHighlightColor:'transparent' }}>← กลับ</button>
        <div style={{ fontSize:17, fontWeight:700, color:'#f0f0f0' }}>📥 Export Timesheet</div>
        <div style={{ width:60 }}/>
      </div>

      <div style={{ maxWidth:520, margin:'0 auto', padding:'20px 16px' }}>
        {/* Month selector */}
        <Card style={{ padding:20, marginBottom:16 }}>
          <FL>เดือนที่จะ Export</FL>
          <div style={{ display:'flex', justifyContent:'space-between', alignItems:'center', marginTop:8 }}>
            <button onClick={prevMonth} style={{ background:'rgba(255,255,255,0.08)', border:'none', width:40, height:40, borderRadius:'50%', cursor:'pointer', color:'#f0f0f0', fontSize:20, display:'flex', alignItems:'center', justifyContent:'center', WebkitTapHighlightColor:'transparent' }}>‹</button>
            <div style={{ textAlign:'center' }}>
              <div style={{ fontSize:24, fontWeight:700, color:'#f0f0f0' }}>{MONTHS_TH[month-1]}</div>
              <div style={{ fontSize:14, color:'#555' }}>{year}</div>
            </div>
            <button onClick={nextMonth} style={{ background:'rgba(255,255,255,0.08)', border:'none', width:40, height:40, borderRadius:'50%', cursor:'pointer', color:'#f0f0f0', fontSize:20, display:'flex', alignItems:'center', justifyContent:'center', WebkitTapHighlightColor:'transparent' }}>›</button>
          </div>
        </Card>

        {/* Work description */}
        <Card style={{ padding:20, marginBottom:16 }}>
          <FL>งานที่ทำ (ใช้ทุกวันในเดือนนี้)</FL>
          <textarea value={workDesc} onChange={e=>setWorkDesc(e.target.value)} placeholder="เช่น Manage eYACHO document setup for Pre-Commissioning team on the Wassana Project." rows={3}
            style={{ width:'100%', resize:'none', background:'rgba(255,255,255,0.06)', border:'1px solid rgba(255,255,255,0.1)', borderRadius:12, padding:'12px 14px', fontSize:14, color:'#f0f0f0', fontFamily:'inherit', outline:'none', lineHeight:1.6, boxSizing:'border-box', marginTop:4 }}/>
        </Card>

        <Btn onClick={handleExport} disabled={loading||!workDesc.trim()} full color="#34C759" style={{ marginBottom:28, fontSize:16 }}>
          {loading?'⏳ กำลัง Export...':'📥 Export Excel'}
        </Btn>

        {/* History */}
        <div style={{ fontSize:12, color:'#555', fontWeight:700, textTransform:'uppercase', letterSpacing:0.5, marginBottom:10 }}>ประวัติการ Export</div>
        {history.length===0
          ? <div style={{ textAlign:'center', color:'#444', fontSize:14, padding:'24px 0' }}>ยังไม่มีประวัติ</div>
          : <div style={{ display:'flex', flexDirection:'column', gap:8 }}>
              {history.map(h=>{
                const [hy,hm] = h.month_year.split('-').map(Number)
                const at = new Date(h.exported_at)
                return (
                  <Card key={h.id} style={{ padding:'12px 16px', display:'flex', justifyContent:'space-between', alignItems:'center' }}>
                    <div>
                      <div style={{ fontSize:15, fontWeight:600, color:'#f0f0f0' }}>{MONTHS_TH[hm-1]} {hy}</div>
                      <div style={{ fontSize:12, color:'#555', marginTop:2 }}>{at.toLocaleDateString('th-TH')} เวลา {at.toLocaleTimeString('th-TH',{hour:'2-digit',minute:'2-digit'})}</div>
                    </div>
                    <span style={{ fontSize:22 }}>📄</span>
                  </Card>
                )
              })}
            </div>
        }
      </div>
      {toast && <Toast msg={toast.msg} color={toast.color}/>}
    </div>
  )
}

// ── MAIN APP ───────────────────────────────────────────────
function MainApp({ session }) {
  const user = session.user
  const [userProfile, setUserProfile] = useState(null)
  const [showOnboarding, setShowOnboarding] = useState(false)
  const [page, setPage] = useState('main')

  const now = new Date()
  const [year, setYear] = useState(now.getFullYear())
  const [month, setMonth] = useState(now.getMonth()+1)
  const [entries, setEntries] = useState([])
  const [monthSettings, setMonthSettings] = useState(null)
  const [loading, setLoading] = useState(true)
  const [selectedDay, setSelectedDay] = useState(null)
  const [showHoliday, setShowHoliday] = useState(false)
  const [showProfile, setShowProfile] = useState(false)
  const [toast, setToast] = useState(null)

  function showToast(msg,color='#34C759') { setToast({msg,color}); setTimeout(()=>setToast(null),3000) }

  useEffect(()=>{ fetchProfile() },[])
  useEffect(()=>{ if(userProfile) fetchMonthData() },[year,month,userProfile])

  async function fetchProfile() {
    const { data } = await supabase.from('user_profiles').select('*').eq('id',user.id).single()
    if (!data||!data.onboarded) setShowOnboarding(true)
    else setUserProfile(data)
  }

  async function fetchMonthData() {
    setLoading(true)
    const [{ data:e },{ data:ms }] = await Promise.all([
      supabase.from('timesheet_entries').select('*').eq('user_id',user.id).gte('date',dateStr(year,month,1)).lte('date',dateStr(year,month,daysInMonth(year,month))),
      supabase.from('monthly_settings').select('*').eq('user_id',user.id).eq('month_year',monthKey(year,month)).single(),
    ])
    setEntries(e||[])
    setMonthSettings(ms||null)
    setLoading(false)
  }

  async function saveEntry(day, form) {
    const ds = dateStr(year,month,day)
    const { data, error } = await supabase.from('timesheet_entries').upsert({ user_id:user.id, date:ds, ...form },{ onConflict:'user_id,date' }).select().single()
    if (!error&&data) {
      setEntries(prev=>{
        const idx = prev.findIndex(e=>e.date===ds)
        if (idx>=0) { const u=[...prev]; u[idx]=data; return u }
        return [...prev,data]
      })
      showToast('✅ บันทึกแล้ว')
    }
    setSelectedDay(null)
  }

  async function saveHolidays(list) {
    const mk = monthKey(year,month)
    const { data } = await supabase.from('monthly_settings').upsert({ user_id:user.id, month_year:mk, work_description:monthSettings?.work_description||'', holidays:list }).select().single()
    setMonthSettings(data)
    setShowHoliday(false)
    showToast('🎌 บันทึกวันหยุดแล้ว','#a855f7')
  }

  function prevMonth() { if(month===1){setMonth(12);setYear(y=>y-1)}else setMonth(m=>m-1) }
  function nextMonth() { if(month===12){setMonth(1);setYear(y=>y+1)}else setMonth(m=>m+1) }

  const total = daysInMonth(year,month)
  const holidays = monthSettings?.holidays||[]
  const entryMap = {}
  entries.forEach(e=>{ entryMap[parseInt(e.date.split('-')[2])]=e })

  // Stats
  const workDays = Array.from({length:total},(_,i)=>i+1).filter(d=>{ const ds=dateStr(year,month,d); return getDow(ds)!==0&&!holidays.includes(ds) }).length
  const presentDays = entries.filter(e=>e.is_present).length
  const otDays = entries.filter(e=>e.is_present&&(e.ot_evening||e.ot1||e.ot2||e.ot3)).length

  if (page==='export') return <ExportPage userId={user.id} userProfile={userProfile} onBack={()=>setPage('main')}/>

  return (
    <div style={{ minHeight:'100vh', background:'#080808', fontFamily:'inherit', paddingBottom:40 }}>
      <style>{`@keyframes slideUp{from{transform:translateY(32px);opacity:0}to{transform:translateY(0);opacity:1}}@keyframes fadeIn{from{opacity:0}to{opacity:1}}*{box-sizing:border-box}::-webkit-scrollbar{display:none}`}</style>

      {showOnboarding && <Onboarding userId={user.id} onComplete={p=>{setUserProfile(p);setShowOnboarding(false)}}/>}

      {/* Header */}
      <div style={{ background:'rgba(8,8,8,0.97)', backdropFilter:'blur(20px)', borderBottom:'1px solid rgba(255,255,255,0.06)', padding:'calc(12px + env(safe-area-inset-top)) 16px 12px', display:'flex', justifyContent:'space-between', alignItems:'center', position:'sticky', top:0, zIndex:50 }}>
        <div style={{ fontSize:17, fontWeight:700, color:'#f0f0f0' }}>📋 Timesheet</div>
        <div style={{ display:'flex', gap:8, alignItems:'center' }}>
          <button onClick={()=>setShowHoliday(true)} style={{ background:'rgba(168,85,247,0.12)', border:'none', color:'#c084fc', padding:'6px 12px', borderRadius:20, cursor:'pointer', fontSize:13, fontWeight:500, fontFamily:'inherit', WebkitTapHighlightColor:'transparent' }}>🎌 วันหยุด</button>
          <button onClick={()=>setPage('export')} style={{ background:'rgba(52,199,89,0.12)', border:'none', color:'#34C759', padding:'6px 12px', borderRadius:20, cursor:'pointer', fontSize:13, fontWeight:500, fontFamily:'inherit', WebkitTapHighlightColor:'transparent' }}>📥 Export</button>
          <button onClick={()=>setShowProfile(!showProfile)} style={{ border:'none', background:'rgba(255,255,255,0.07)', color:'#888', width:32, height:32, borderRadius:'50%', cursor:'pointer', fontSize:14, fontWeight:600, display:'flex', alignItems:'center', justifyContent:'center', WebkitTapHighlightColor:'transparent' }}>
            {(user.user_metadata?.full_name||user.email||'?')[0].toUpperCase()}
          </button>
        </div>
      </div>

      {/* Profile menu */}
      {showProfile && (
        <div style={{ position:'fixed', top:60, right:12, zIndex:100, animation:'fadeIn 0.15s ease' }}>
          <Card style={{ padding:'14px 16px', minWidth:200 }}>
            <div style={{ fontSize:14, fontWeight:600, color:'#f0f0f0' }}>{user.user_metadata?.full_name||'ผู้ใช้'}</div>
            <div style={{ fontSize:12, color:'#555', marginBottom:12 }}>{user.email}</div>
            {userProfile && <div style={{ fontSize:12, color:'#444', marginBottom:12 }}>{userProfile.id_no} · {userProfile.position}</div>}
            <Btn onClick={()=>supabase.auth.signOut()} ghost color="#666" full small>ออกจากระบบ</Btn>
          </Card>
        </div>
      )}

      <div style={{ maxWidth:520, margin:'0 auto', padding:'16px 12px' }}>
        {/* Month nav */}
        <div style={{ display:'flex', justifyContent:'space-between', alignItems:'center', marginBottom:16 }}>
          <button onClick={prevMonth} style={{ background:'rgba(255,255,255,0.08)', border:'none', width:40, height:40, borderRadius:'50%', cursor:'pointer', color:'#f0f0f0', fontSize:20, display:'flex', alignItems:'center', justifyContent:'center', WebkitTapHighlightColor:'transparent' }}>‹</button>
          <div style={{ textAlign:'center' }}>
            <div style={{ fontSize:20, fontWeight:700, color:'#f0f0f0' }}>{MONTHS_TH[month-1]} {year}</div>
            <div style={{ fontSize:12, color:'#555', marginTop:2 }}>แตะที่วันเพื่อบันทึกเวลา</div>
          </div>
          <button onClick={nextMonth} style={{ background:'rgba(255,255,255,0.08)', border:'none', width:40, height:40, borderRadius:'50%', cursor:'pointer', color:'#f0f0f0', fontSize:20, display:'flex', alignItems:'center', justifyContent:'center', WebkitTapHighlightColor:'transparent' }}>›</button>
        </div>

        {/* Stats */}
        <div style={{ display:'grid', gridTemplateColumns:'repeat(3,1fr)', gap:8, marginBottom:16 }}>
          {[{l:'วันทำงาน',v:workDays,c:'#007AFF'},{l:'มาแล้ว',v:presentDays,c:'#34C759'},{l:'มี OT',v:otDays,c:'#FF9500'}].map(({l,v,c})=>(
            <div key={l} style={{ background:'rgba(22,22,24,0.97)', borderRadius:14, padding:'12px 14px', textAlign:'center', border:'1px solid rgba(255,255,255,0.06)' }}>
              <div style={{ fontSize:24, fontWeight:700, color:c }}>{v}</div>
              <div style={{ fontSize:11, color:'#555', marginTop:2 }}>{l}</div>
            </div>
          ))}
        </div>

        {/* Calendar */}
        <Card style={{ overflow:'hidden', marginBottom:16 }}>
          {/* Day headers */}
          <div style={{ display:'grid', gridTemplateColumns:'repeat(7,1fr)', background:'rgba(255,255,255,0.03)', borderBottom:'1px solid rgba(255,255,255,0.05)' }}>
            {DAYS_TH.map((d,i)=>(
              <div key={d} style={{ textAlign:'center', padding:'8px 2px', fontSize:11, fontWeight:700, color:i===0?'#f87171':i===6?'#86efac':'#555' }}>{d}</div>
            ))}
          </div>
          {/* Grid */}
          <div style={{ display:'grid', gridTemplateColumns:'repeat(7,1fr)', padding:'6px', gap:3 }}>
            {Array.from({length:firstDow(year,month)},(_,i)=><div key={`e${i}`} style={{ aspectRatio:'1' }}/>)}
            {Array.from({length:total},(_,i)=>{
              const day = i+1
              const ds = dateStr(year,month,day)
              const isToday = ds===todayStr()
              const dow = getDow(ds)
              const isSun = dow===0
              const isSat = dow===6
              const isHol = holidays.includes(ds)
              const e = entryMap[day]
              const isOff = isSun||isHol
              const hasOT = e&&e.is_present&&(e.ot_evening||e.ot1||e.ot2||e.ot3)

              let bg='rgba(255,255,255,0.03)', tc='#f0f0f0', icon=''
              if (isOff) { bg='rgba(255,59,48,0.07)'; tc='#f87171'; icon=isHol?'🎌':'🔴' }
              else if (isSat) { bg='rgba(52,199,89,0.05)'; tc='#86efac' }
              if (e) {
                if (e.is_present) { bg='rgba(52,199,89,0.12)'; tc='#4ade80'; icon=hasOT?'⚡':'✅' }
                else { bg='rgba(255,59,48,0.12)'; tc='#f87171'; icon='❌' }
              }

              return (
                <button key={day} onClick={()=>!isOff&&setSelectedDay(day)} style={{ aspectRatio:'1', borderRadius:10, border:isToday?'2px solid #60a5fa':'1px solid transparent', background:bg, cursor:isOff?'default':'pointer', display:'flex', flexDirection:'column', alignItems:'center', justifyContent:'center', padding:2, transition:'all 0.1s', WebkitTapHighlightColor:'transparent' }}>
                  <span style={{ fontSize:13, fontWeight:isToday?700:500, color:tc, lineHeight:1 }}>{day}</span>
                  {icon && <span style={{ fontSize:8, marginTop:1, lineHeight:1 }}>{icon}</span>}
                </button>
              )
            })}
          </div>
        </Card>

        {/* Legend */}
        <div style={{ display:'flex', flexWrap:'wrap', gap:8, justifyContent:'center', marginBottom:16 }}>
          {[['✅','มาทำงาน','#4ade80'],['⚡','มี OT','#FF9500'],['❌','ไม่มา','#f87171'],['🎌','วันหยุด','#c084fc'],['🔴','วันอาทิตย์','#f87171']].map(([ic,lb,cl])=>(
            <div key={lb} style={{ display:'flex', alignItems:'center', gap:4, fontSize:12 }}>
              <span>{ic}</span><span style={{ color:cl }}>{lb}</span>
            </div>
          ))}
        </div>

        {/* User info card */}
        {userProfile && (
          <Card style={{ padding:'12px 16px' }}>
            <div style={{ fontSize:11, color:'#555', fontWeight:700, textTransform:'uppercase', letterSpacing:0.5, marginBottom:6 }}>ข้อมูลพนักงาน</div>
            <div style={{ fontSize:15, fontWeight:600, color:'#f0f0f0' }}>{userProfile.employee_name}</div>
            <div style={{ fontSize:12, color:'#555', marginTop:3 }}>{userProfile.id_no} · {userProfile.position} · {userProfile.project_code}</div>
          </Card>
        )}
      </div>

      {selectedDay && (
        <DayModal date={dateStr(year,month,selectedDay)} entry={entryMap[selectedDay]||null} isHoliday={holidays.includes(dateStr(year,month,selectedDay))} onSave={form=>saveEntry(selectedDay,form)} onClose={()=>setSelectedDay(null)}/>
      )}
      {showHoliday && (
        <HolidayModal year={year} month={month} holidays={holidays} onSave={saveHolidays} onClose={()=>setShowHoliday(false)}/>
      )}
      {showProfile && <div onClick={()=>setShowProfile(false)} style={{ position:'fixed', inset:0, zIndex:99 }}/>}
      {toast && <Toast msg={toast.msg} color={toast.color}/>}
    </div>
  )
}

// ── ROOT ───────────────────────────────────────────────────
export default function App() {
  const [session, setSession] = useState(undefined)
  useEffect(()=>{
    supabase.auth.getSession().then(({data})=>setSession(data.session))
    const {data:{subscription}} = supabase.auth.onAuthStateChange((_,s)=>setSession(s))
    return ()=>subscription.unsubscribe()
  },[])
  if (session===undefined) return (
    <div style={{ minHeight:'100vh', display:'flex', alignItems:'center', justifyContent:'center', background:'#080808' }}>
      <div style={{ width:36, height:36, border:'2.5px solid #007AFF', borderTopColor:'transparent', borderRadius:'50%', animation:'spin 0.7s linear infinite' }}/>
      <style>{`@keyframes spin{to{transform:rotate(360deg)}}`}</style>
    </div>
  )
  return session ? <MainApp session={session}/> : <LoginPage/>
}
