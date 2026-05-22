import { useState, useEffect } from "react";
import * as XLSX from "xlsx";
import {
  getFirestore, collection, doc,
  getDocs, addDoc, setDoc, updateDoc, deleteDoc,
  onSnapshot, query, where
} from "firebase/firestore";
import { initializeApp } from "firebase/app";

// ─── FIREBASE CONFIG ──────────────────────────────────────────────────────────
const firebaseConfig = {
  apiKey: "AIzaSyCD-p94xDRafn3ItFLK70huyrWMRVY_5Z4",
  authDomain: "kof-attendance.firebaseapp.com",
  projectId: "kof-attendance",
  storageBucket: "kof-attendance.firebasestorage.app",
  messagingSenderId: "453194794496",
  appId: "1:453194794496:web:b5a5261de95f3f50333ae5"
};
const firebaseApp = initializeApp(firebaseConfig);
const db = getFirestore(firebaseApp);

// ─── COMPANY ──────────────────────────────────────────────────────────────────
const COMPANY = { name: "KABOOT LAL HAQOOL OIL COMPANY", group: "KABOOT GROUP LLC", short: "KOF" };

// ─── DEFAULT DATA (seeded to Firebase on first run) ──────────────────────────
const DEFAULT_USERS = [
  { id:"admin1", pw:"admin123", role:"admin",  name:"System Admin" },
  { id:"pm001",  pw:"pm123",    role:"pm",     name:"Khalid Al-Rashid", projectId:"P1" },
  { id:"pm002",  pw:"pm456",    role:"pm",     name:"Hassan Mirza",     projectId:"P2" },
  { id:"ph001",  pw:"ph123",    role:"ph",     name:"Tariq Mahmood",    crewId:"C1", projectId:"P1", pmId:"pm001" },
  { id:"ph002",  pw:"ph456",    role:"ph",     name:"Bilal Qureshi",    crewId:"C2", projectId:"P1", pmId:"pm001" },
  { id:"ph003",  pw:"ph789",    role:"ph",     name:"Usman Farooq",     crewId:"C3", projectId:"P2", pmId:"pm002" },
];
const DEFAULT_PROJECTS = [
  { id:"P1", name:"Al-Noor Tower Construction", site:"Site A - Dubai Marina", pmId:"pm001" },
  { id:"P2", name:"Falcon Bridge Project",       site:"Site B - Abu Dhabi",   pmId:"pm002" },
];
const DEFAULT_CREWS = [
  { id:"C1", name:"Crew Alpha", phId:"ph001", projectId:"P1" },
  { id:"C2", name:"Crew Beta",  phId:"ph002", projectId:"P1" },
  { id:"C3", name:"Crew Gamma", phId:"ph003", projectId:"P2" },
];
const DEFAULT_EMP = [
  { id:"E001", name:"Ahmed Ali",     civilId:"784-1990-1234567-1", designation:"Civil Engineer" },
  { id:"E002", name:"Mohammad Raza", civilId:"784-1988-2345678-2", designation:"Mason" },
  { id:"E003", name:"Syed Imran",    civilId:"784-1992-3456789-3", designation:"Electrician" },
  { id:"E004", name:"Faisal Nawaz",  civilId:"784-1985-4567890-4", designation:"Welder" },
  { id:"E005", name:"Zubair Hassan", civilId:"784-1991-5678901-5", designation:"Plumber" },
  { id:"E006", name:"Irfan Khan",    civilId:"784-1987-6789012-6", designation:"Carpenter" },
  { id:"E007", name:"Sajid Mehmood", civilId:"784-1993-7890123-7", designation:"Helper" },
];

// ─── HELPERS ──────────────────────────────────────────────────────────────────
const TODAY   = new Date().toISOString().split("T")[0];
const AC      = ["#0a3d1a","#1a3a6b","#5a1a6b","#6b3a1a","#1a5a5a","#6b1a3a","#2a5a0a"];
const av      = n => AC[(n||"A").charCodeAt(0) % AC.length];
const fmtDate = d => new Date(d).toLocaleDateString("en-GB");

async function seedIfEmpty(colName, items) {
  const snap = await getDocs(collection(db, colName));
  if (snap.empty) {
    for (const item of items) {
      await setDoc(doc(db, colName, item.id), item);
    }
  }
}

// ─── EXCEL EXPORT ─────────────────────────────────────────────────────────────
function exportToExcel(emp, records, monthLabel) {
  const rows = [];
  rows.push([COMPANY.name,"","","","","","","","","",""]);
  rows.push([COMPANY.group,"","","","","","","","","",""]);
  rows.push(["EMPLOYEE MONTHLY TIME SHEET","","","","","","","","","",""]);
  rows.push([monthLabel,"","","","","","","","","",""]);
  rows.push(["EMPLOYEE NAME","","",emp.name,"","","","Employee ID","",emp.civilId,""]);
  rows.push(["DESIGNATION","","",emp.designation,"","","","Company Name","",COMPANY.name,""]);
  rows.push(["Sr No","Date","Site","Project","Permit Holder","Start Time","End Time","OverTime","Total Hours","Idle Hours","Work Description"]);

  let totalHours=0, totalOT=0, workDays=0;
  for (let d=1; d<=31; d++) {
    const rec = records.find(r => new Date(r.date).getDate()===d);
    if (rec) {
      totalHours += rec.workingHours||0;
      totalOT    += rec.overtimeHours||0;
      workDays++;
      rows.push([d, fmtDate(rec.date), rec.site||"", rec.projectName||"", rec.permitHolder||"",
        rec.startTime||"", rec.endTime||"", rec.overtimeHours||0,
        rec.workingHours||0, rec.idleHours||0, rec.description||""]);
    } else {
      rows.push([d,"","","","","","","","","",""]);
    }
  }
  rows.push(["Total Working Days:","","","",workDays,"","Total Hours:","",totalHours,"",`OT: ${totalOT}h`]);
  rows.push(["AUTHORISATION & SIGNATURES","","","","","","","","","",""]);
  rows.push(["Site Supervisor:","","","","","","Project Engineer:","","","",""]);
  rows.push(["Signature & Date:","","","","","","Signature & Date:","","","",""]);

  const ws = XLSX.utils.aoa_to_sheet(rows);
  ws["!cols"] = [{wch:6},{wch:12},{wch:14},{wch:22},{wch:18},{wch:11},{wch:11},{wch:10},{wch:12},{wch:12},{wch:22}];
  ws["!merges"] = [
    {s:{r:0,c:0},e:{r:0,c:10}},{s:{r:1,c:0},e:{r:1,c:10}},
    {s:{r:2,c:0},e:{r:2,c:10}},{s:{r:3,c:0},e:{r:3,c:10}},
    {s:{r:4,c:0},e:{r:4,c:2}},{s:{r:4,c:3},e:{r:4,c:6}},
    {s:{r:4,c:7},e:{r:4,c:8}},{s:{r:4,c:9},e:{r:4,c:10}},
    {s:{r:5,c:0},e:{r:5,c:2}},{s:{r:5,c:3},e:{r:5,c:6}},
    {s:{r:5,c:7},e:{r:5,c:8}},{s:{r:5,c:9},e:{r:5,c:10}},
    {s:{r:38,c:0},e:{r:38,c:3}},{s:{r:38,c:4},e:{r:38,c:5}},
    {s:{r:38,c:6},e:{r:38,c:7}},{s:{r:38,c:8},e:{r:38,c:9}},
    {s:{r:39,c:0},e:{r:39,c:10}},
    {s:{r:40,c:0},e:{r:40,c:2}},{s:{r:40,c:3},e:{r:40,c:5}},
    {s:{r:40,c:6},e:{r:40,c:8}},{s:{r:40,c:9},e:{r:40,c:10}},
    {s:{r:41,c:0},e:{r:41,c:2}},{s:{r:41,c:3},e:{r:41,c:5}},
    {s:{r:41,c:6},e:{r:41,c:8}},{s:{r:41,c:9},e:{r:41,c:10}},
  ];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Time Sheet");
  XLSX.writeFile(wb, `KOF_Timesheet_${emp.name.replace(/ /g,"_")}_${monthLabel}.xlsx`);
}

// ─── COLORS ───────────────────────────────────────────────────────────────────
const C = {
  gd:"#0a3d1a", gm:"#1a6b2e", gl:"#e6f4ea",
  y:"#f5c800",  yl:"#fffbe6", yd:"#b89200",
  w:"#ffffff",  bg:"#f0f4f1", bd:"#c5d9c7",
  tx:"#0a2d10", mu:"#5a7a5e",
  rd:"#c0392b", rl:"#fdecea",
  bl:"#1a3a6b", bll:"#e8f0fe",
};
const S = {
  app:    { fontFamily:"'Trebuchet MS',system-ui,sans-serif", background:C.bg, minHeight:"100vh", maxWidth:440, margin:"0 auto", paddingBottom:80 },
  center: { display:"flex", alignItems:"center", justifyContent:"center", minHeight:"100vh", flexDirection:"column" },
  loginBg:{ minHeight:"100vh", background:`linear-gradient(160deg,${C.gd} 0%,${C.gm} 55%,#2a9a3e 100%)`, display:"flex", flexDirection:"column", alignItems:"center", justifyContent:"center", padding:24 },
  card:   { background:C.w, borderRadius:16, padding:16, marginBottom:12, boxShadow:`0 2px 14px rgba(10,61,26,0.08)` },
  input:  { width:"100%", border:`1.5px solid ${C.bd}`, borderRadius:10, padding:"11px 14px", fontSize:13, marginBottom:10, outline:"none", boxSizing:"border-box", color:C.tx, background:C.w },
  select: { width:"100%", border:`1.5px solid ${C.bd}`, borderRadius:10, padding:"11px 14px", fontSize:13, marginBottom:10, outline:"none", background:C.w, boxSizing:"border-box" },
  label:  { fontSize:10, fontWeight:700, color:C.mu, marginBottom:4, display:"block", textTransform:"uppercase", letterSpacing:0.7 },
  btn:    (bg,col=C.w,full=false) => ({ background:bg, color:col, border:"none", borderRadius:10, padding:"11px 18px", fontWeight:700, fontSize:13, cursor:"pointer", display:"flex", alignItems:"center", justifyContent:"center", gap:6, width:full?"100%":"auto" }),
  navBar: { position:"fixed", bottom:0, left:"50%", transform:"translateX(-50%)", width:"100%", maxWidth:440, background:C.w, borderTop:`3px solid ${C.y}`, display:"flex", justifyContent:"space-around", padding:"8px 0 14px", zIndex:50, boxShadow:`0 -4px 20px rgba(10,61,26,0.1)` },
  navItem:a => ({ display:"flex", flexDirection:"column", alignItems:"center", gap:3, cursor:"pointer", color:a?C.gm:C.mu, fontSize:9, fontWeight:a?800:400 }),
  modal:  { position:"fixed", top:0, left:0, right:0, bottom:0, background:"rgba(10,61,26,0.55)", display:"flex", alignItems:"flex-end", justifyContent:"center", zIndex:100 },
  mbox:   { background:C.w, borderRadius:"22px 22px 0 0", padding:22, width:"100%", maxWidth:440, maxHeight:"90vh", overflowY:"auto" },
  header: { background:`linear-gradient(135deg,${C.gd} 0%,${C.gm} 100%)`, padding:"14px 18px 18px", color:C.w, borderBottom:`4px solid ${C.y}` },
  sec:    { fontSize:14, fontWeight:800, color:C.gd, marginBottom:10 },
  badge:  (col,bg) => ({ display:"inline-block", padding:"3px 9px", borderRadius:20, fontSize:10, fontWeight:700, background:bg, color:col }),
  divider:{ height:1, background:C.bd, margin:"10px 0" },
  empRow: { display:"flex", alignItems:"center", padding:"10px 0", borderBottom:`1px solid ${C.bg}` },
  avatar: c => ({ width:38, height:38, borderRadius:10, background:c, display:"flex", alignItems:"center", justifyContent:"center", color:C.w, fontWeight:800, fontSize:14, marginRight:11, flexShrink:0 }),
};

// ─── LOGO ─────────────────────────────────────────────────────────────────────
function Logo({ scale=1 }) {
  return (
    <div style={{ display:"flex", alignItems:"center", gap:9 }}>
      <div style={{ background:C.y, borderRadius:9, padding:`${5*scale}px ${7*scale}px`, display:"flex", flexDirection:"column", alignItems:"center" }}>
        <span style={{ fontSize:18*scale }}>🛢️</span>
        <span style={{ fontSize:8*scale, fontWeight:900, color:C.gd, letterSpacing:1.5 }}>KOF</span>
      </div>
      <div>
        <div style={{ fontSize:13*scale, fontWeight:900, color:C.y, letterSpacing:-0.3 }}>KABOOT</div>
        <div style={{ fontSize:7*scale, fontWeight:700, color:"rgba(255,255,255,0.8)", letterSpacing:0.4 }}>GROUP LLC</div>
      </div>
    </div>
  );
}

// ─── LOADING ──────────────────────────────────────────────────────────────────
function Loading() {
  return (
    <div style={{ ...S.center, background:`linear-gradient(160deg,${C.gd},${C.gm})` }}>
      <div style={{ fontSize:48, marginBottom:16 }}>🛢️</div>
      <div style={{ color:C.y, fontSize:18, fontWeight:800 }}>KABOOT GROUP LLC</div>
      <div style={{ color:"rgba(255,255,255,0.6)", fontSize:12, marginTop:6 }}>Loading system...</div>
      <div style={{ marginTop:20, display:"flex", gap:6 }}>
        {[0,1,2].map(i => (
          <div key={i} style={{ width:8, height:8, borderRadius:"50%", background:C.y, opacity:0.4,
            animation:`pulse 1.2s ease-in-out ${i*0.4}s infinite alternate` }} />
        ))}
      </div>
      <style>{`@keyframes pulse { from{opacity:0.2} to{opacity:1} }`}</style>
    </div>
  );
}

// ─── MAIN APP ─────────────────────────────────────────────────────────────────
export default function App() {
  const [loading,  setLoading]  = useState(true);
  const [user,     setUser]     = useState(null);
  const [users,    setUsers]    = useState([]);
  const [projects, setProjects] = useState([]);
  const [crews,    setCrews]    = useState([]);
  const [employees,setEmp]      = useState([]);
  const [attendance,setAtt]     = useState([]);
  const [tab,      setTab]      = useState("Dashboard");

  // Seed + realtime listeners
  useEffect(() => {
    async function init() {
      await seedIfEmpty("users",    DEFAULT_USERS);
      await seedIfEmpty("projects", DEFAULT_PROJECTS);
      await seedIfEmpty("crews",    DEFAULT_CREWS);
      await seedIfEmpty("employees",DEFAULT_EMP);
      setLoading(false);
    }
    init();

    const unsubs = [
      onSnapshot(collection(db,"users"),    s => setUsers(s.docs.map(d=>d.data()))),
      onSnapshot(collection(db,"projects"), s => setProjects(s.docs.map(d=>d.data()))),
      onSnapshot(collection(db,"crews"),    s => setCrews(s.docs.map(d=>d.data()))),
      onSnapshot(collection(db,"employees"),s => setEmp(s.docs.map(d=>d.data()))),
      onSnapshot(collection(db,"attendance"),s => setAtt(s.docs.map(d=>({...d.data(), _docId:d.id})))),
    ];
    return () => unsubs.forEach(u=>u());
  }, []);

  if (loading) return <Loading />;
  if (!user)   return <Login users={users} onLogin={u=>{setUser(u);setTab("Dashboard");}} />;

  const TABS = { admin:["Dashboard","Employees","Projects","Reports"], pm:["Dashboard","Crews","Reports"], ph:["Dashboard","Mark","Employees","Reports"] }[user.role];
  const ICONS = { Dashboard:"🏠", Employees:"👷", Projects:"🏗️", Crews:"🦺", Mark:"✅", Reports:"📊" };
  const ctx = { user, users, setUsers, projects, setProjects, crews, setCrews, employees, setEmp, attendance, setAtt };

  return (
    <div style={S.app}>
      <AppHeader user={user} projects={projects} crews={crews} onLogout={()=>setUser(null)} />
      <div style={{ padding:"0 14px 14px", paddingTop:8 }}>
        {tab==="Dashboard" && <Dashboard  {...ctx} />}
        {tab==="Employees" && <Employees  {...ctx} />}
        {tab==="Projects"  && <Projects   {...ctx} />}
        {tab==="Crews"     && <CrewsView  {...ctx} />}
        {tab==="Mark"      && <MarkAtt    {...ctx} />}
        {tab==="Reports"   && <Reports    {...ctx} />}
      </div>
      <nav style={S.navBar}>
        {TABS.map(t=>(
          <div key={t} style={S.navItem(tab===t)} onClick={()=>setTab(t)}>
            <span style={{ fontSize:20 }}>{ICONS[t]}</span>
            <span>{t}</span>
            {tab===t && <div style={{ width:4,height:4,borderRadius:"50%",background:C.y }} />}
          </div>
        ))}
      </nav>
    </div>
  );
}

// ─── LOGIN ────────────────────────────────────────────────────────────────────
function Login({ users, onLogin }) {
  const [id,setId]     = useState("");
  const [pw,setPw]     = useState("");
  const [err,setErr]   = useState("");
  const [show,setShow] = useState(false);
  const [busy,setBusy] = useState(false);

  function go() {
    setBusy(true);
    const u = users.find(u=>u.id===id && u.pw===pw);
    if (u) { setErr(""); onLogin(u); }
    else   { setErr("Invalid ID or Password."); setBusy(false); }
  }

  return (
    <div style={S.loginBg}>
      <div style={{ textAlign:"center", marginBottom:24 }}>
        <div style={{ background:"rgba(255,255,255,0.1)", borderRadius:18, padding:"18px 28px", marginBottom:6 }}>
          <Logo scale={1.4} />
        </div>
        <div style={{ color:"rgba(255,255,255,0.6)", fontSize:11, letterSpacing:2, marginTop:6 }}>ATTENDANCE MANAGEMENT SYSTEM</div>
      </div>
      <div style={{ background:C.w, borderRadius:24, padding:"28px 24px", width:"100%", maxWidth:380, boxShadow:"0 24px 64px rgba(0,0,0,0.35)" }}>
        <div style={{ textAlign:"center", marginBottom:18 }}>
          <div style={{ fontSize:17, fontWeight:800, color:C.gd }}>Sign In</div>
          <div style={{ fontSize:11, color:C.mu, marginTop:2 }}>Enter your credentials to continue</div>
        </div>
        <label style={S.label}>User ID</label>
        <input style={S.input} placeholder="Enter your ID" value={id} onChange={e=>setId(e.target.value)} />
        <label style={S.label}>Password</label>
        <div style={{ position:"relative", marginBottom:10 }}>
          <input style={{ ...S.input, marginBottom:0, paddingRight:44 }} type={show?"text":"password"} placeholder="Enter password" value={pw} onChange={e=>setPw(e.target.value)} onKeyDown={e=>e.key==="Enter"&&go()} />
          <span onClick={()=>setShow(!show)} style={{ position:"absolute", right:13, top:"50%", transform:"translateY(-50%)", cursor:"pointer", fontSize:15 }}>{show?"🙈":"👁️"}</span>
        </div>
        {err && <div style={{ background:C.rl, color:C.rd, borderRadius:8, padding:"8px 12px", fontSize:12, marginBottom:10, fontWeight:600 }}>⚠️ {err}</div>}
        <button style={{ ...S.btn(busy?C.mu:C.gm,C.w,true), padding:13, fontSize:14, borderRadius:12 }} onClick={go} disabled={busy}>
          {busy?"Signing in...":"Sign In →"}
        </button>
        <div style={{ marginTop:14, background:C.bg, borderRadius:10, padding:12 }}>
          <div style={{ fontSize:10, fontWeight:700, color:C.mu, marginBottom:6, textTransform:"uppercase" }}>Demo Logins</div>
          {[["Admin","admin1","admin123"],["Project Manager","pm001","pm123"],["PH Alpha","ph001","ph123"],["PH Beta","ph002","ph456"],["PH Gamma","ph003","ph789"]].map(([r,uid,upw])=>(
            <div key={uid} onClick={()=>{setId(uid);setPw(upw);}} style={{ cursor:"pointer", fontSize:11, color:C.gm, marginBottom:3 }}><b>{r}:</b> {uid} / {upw}</div>
          ))}
        </div>
      </div>
    </div>
  );
}

// ─── HEADER ───────────────────────────────────────────────────────────────────
function AppHeader({ user, projects, crews, onLogout }) {
  const roleLabel = { admin:"Admin", pm:"Project Manager", ph:"Permit Holder" };
  const roleBg    = { admin:C.y, pm:"#2ecc71", ph:"#3498db" };
  const roleCol   = { admin:C.gd, pm:C.w, ph:C.w };
  const proj = projects.find(p=>p.id===user.projectId);
  const crew = crews.find(c=>c.id===user.crewId);
  return (
    <div style={S.header}>
      <div style={{ display:"flex", justifyContent:"space-between", alignItems:"flex-start" }}>
        <Logo scale={0.85} />
        <button onClick={onLogout} style={{ background:"rgba(255,255,255,0.15)", border:"none", color:C.w, borderRadius:8, padding:"6px 12px", fontSize:11, cursor:"pointer", fontWeight:600 }}>↩ Logout</button>
      </div>
      <div style={{ marginTop:10, paddingTop:10, borderTop:"1px solid rgba(255,255,255,0.15)" }}>
        <span style={{ background:roleBg[user.role], color:roleCol[user.role], fontSize:9, fontWeight:800, padding:"2px 9px", borderRadius:20, letterSpacing:1, textTransform:"uppercase" }}>{roleLabel[user.role]}</span>
        <div style={{ fontSize:15, fontWeight:800, color:C.w, marginTop:4 }}>{user.name}</div>
        {proj && <div style={{ fontSize:10, color:"rgba(255,255,255,0.65)", marginTop:1 }}>📁 {proj.name}</div>}
        {crew && <div style={{ fontSize:10, color:"rgba(255,255,255,0.65)" }}>🦺 {crew.name}</div>}
      </div>
    </div>
  );
}

// ─── DASHBOARD ────────────────────────────────────────────────────────────────
function Dashboard({ user, users, projects, crews, employees, attendance }) {
  const todayRecs = attendance.filter(a=>a.date===TODAY);
  const myRecs = user.role==="ph" ? todayRecs.filter(a=>a.phId===user.id)
    : user.role==="pm" ? todayRecs.filter(a=>a.projectId===user.projectId)
    : todayRecs;
  const uniqEmps = [...new Set(myRecs.map(a=>a.empId))].length;
  const totalW   = myRecs.reduce((s,r)=>s+(r.workingHours||0),0);
  const totalOT  = myRecs.reduce((s,r)=>s+(r.overtimeHours||0),0);
  const absent   = myRecs.filter(r=>r.status==="absent").length;

  return (
    <div>
      <div style={{ ...S.card, background:`linear-gradient(135deg,${C.gd},${C.gm})`, color:C.w, marginTop:8, borderBottom:`3px solid ${C.y}` }}>
        <div style={{ fontSize:10, opacity:0.65, textTransform:"uppercase", letterSpacing:1.5 }}>Today's Overview</div>
        <div style={{ fontSize:11, opacity:0.75, marginBottom:12 }}>{new Date().toLocaleDateString("en-GB",{weekday:"long",year:"numeric",month:"long",day:"numeric"})}</div>
        <div style={{ display:"grid", gridTemplateColumns:"repeat(4,1fr)", gap:4 }}>
          {[["👷",uniqEmps,"Workers"],["⏱️",totalW+"h","Work Hrs"],["⚡",totalOT+"h","Overtime"],["❌",absent,"Absent"]].map(([ic,v,lb])=>(
            <div key={lb} style={{ textAlign:"center", background:"rgba(255,255,255,0.08)", borderRadius:10, padding:"10px 4px" }}>
              <div style={{ fontSize:16 }}>{ic}</div>
              <div style={{ fontSize:20, fontWeight:800, color:C.y }}>{v}</div>
              <div style={{ fontSize:9, opacity:0.7 }}>{lb}</div>
            </div>
          ))}
        </div>
      </div>

      {user.role==="admin" && projects.map(p=>{
        const pm=users.find(u=>u.id===p.pmId);
        const pCrews=crews.filter(c=>c.projectId===p.id);
        const pEmps=[...new Set(todayRecs.filter(r=>r.projectId===p.id).map(r=>r.empId))].length;
        return (
          <div key={p.id} style={S.card}>
            <div style={{ fontWeight:800, color:C.gd, fontSize:14 }}>🏗️ {p.name}</div>
            <div style={{ fontSize:10, color:C.mu }}>📍 {p.site} &nbsp;|&nbsp; 👔 {pm?.name}</div>
            <div style={{ fontSize:11, color:C.gm, fontWeight:600, marginTop:2 }}>🦺 {pCrews.length} crews &nbsp;|&nbsp; 👷 {pEmps} workers today</div>
          </div>
        );
      })}

      {user.role==="pm" && (
        <div style={S.card}>
          <div style={S.sec}>My Crews Today</div>
          {crews.filter(c=>c.projectId===user.projectId).map(crew=>{
            const ph=users.find(u=>u.id===crew.phId);
            const cEmps=[...new Set(myRecs.filter(r=>r.phId===crew.phId).map(r=>r.empId))].length;
            return (
              <div key={crew.id} style={{ padding:"10px 0", borderBottom:`1px solid ${C.bg}`, display:"flex", justifyContent:"space-between", alignItems:"center" }}>
                <div>
                  <div style={{ fontWeight:700, color:C.gd, fontSize:13 }}>🦺 {crew.name}</div>
                  <div style={{ fontSize:10, color:C.mu }}>🪪 {ph?.name}</div>
                </div>
                <div style={{ textAlign:"right" }}>
                  <div style={{ fontSize:20, fontWeight:800, color:C.gm }}>{cEmps}</div>
                  <div style={{ fontSize:9, color:C.mu }}>workers</div>
                </div>
              </div>
            );
          })}
        </div>
      )}

      {user.role==="ph" && (
        <div style={S.card}>
          <div style={S.sec}>My Today's Records</div>
          {myRecs.length===0
            ? <div style={{ textAlign:"center", color:C.mu, padding:20 }}>No attendance marked today</div>
            : myRecs.map((r,i)=>{
                const emp=employees.find(e=>e.id===r.empId)||{};
                return (
                  <div key={i} style={S.empRow}>
                    <div style={S.avatar(av(emp.name||"A"))}>{(emp.name||"?")[0]}</div>
                    <div style={{ flex:1 }}>
                      <div style={{ fontWeight:600, fontSize:13 }}>{emp.name}</div>
                      <div style={{ fontSize:10, color:C.mu }}>{emp.designation}</div>
                    </div>
                    <div style={{ textAlign:"right" }}>
                      <div style={{ fontSize:12, fontWeight:700, color:C.gm }}>{r.workingHours}h <span style={{ color:C.yd }}>+{r.overtimeHours}h OT</span></div>
                      <span style={S.badge(r.status==="present"?C.gm:C.rd, r.status==="present"?C.gl:C.rl)}>{r.status}</span>
                    </div>
                  </div>
                );
              })
          }
        </div>
      )}
    </div>
  );
}

// ─── EMPLOYEES ────────────────────────────────────────────────────────────────
function Employees({ user, employees, setEmp, attendance }) {
  const [q,setQ]           = useState("");
  const [showAdd,setAdd]   = useState(false);
  const [detail,setDetail] = useState(null);
  const [form,setForm]     = useState({ name:"", civilId:"", designation:"" });
  const [saving,setSaving] = useState(false);

  async function add() {
    if (!form.name||!form.civilId) return;
    setSaving(true);
    const id = "E"+Date.now();
    await setDoc(doc(db,"employees",id), { ...form, id });
    setForm({ name:"", civilId:"", designation:"" });
    setAdd(false); setSaving(false);
  }

  const list = employees.filter(e=>
    e.name?.toLowerCase().includes(q.toLowerCase()) ||
    e.civilId?.includes(q) ||
    e.designation?.toLowerCase().includes(q.toLowerCase())
  );

  return (
    <div>
      <div style={{ display:"flex", gap:8, marginTop:8, marginBottom:10 }}>
        <input style={{ ...S.input, marginBottom:0, flex:1 }} placeholder="🔍 Search name, Civil ID…" value={q} onChange={e=>setQ(e.target.value)} />
        <button style={S.btn(C.gm)} onClick={()=>setAdd(true)}>+ Add</button>
      </div>
      <div style={{ fontSize:10, color:C.mu, marginBottom:8 }}>{list.length} employees · Tap for history</div>
      {list.map(emp=>{
        const recs=attendance.filter(a=>a.empId===emp.id);
        const totalH=recs.reduce((s,r)=>s+(r.workingHours||0),0);
        const totalO=recs.reduce((s,r)=>s+(r.overtimeHours||0),0);
        return (
          <div key={emp.id} style={{ ...S.card, cursor:"pointer" }} onClick={()=>setDetail(emp)}>
            <div style={S.empRow}>
              <div style={S.avatar(av(emp.name))}>{emp.name[0]}</div>
              <div style={{ flex:1 }}>
                <div style={{ fontWeight:700, fontSize:13, color:C.tx }}>{emp.name}</div>
                <div style={{ fontSize:10, color:C.mu }}>🪪 {emp.civilId}</div>
                <div style={{ fontSize:10, color:C.gm, fontWeight:600 }}>⚙️ {emp.designation}</div>
              </div>
              <div style={{ textAlign:"right" }}>
                <div style={{ fontSize:13, fontWeight:700, color:C.gm }}>{totalH}h</div>
                <div style={{ fontSize:10, color:C.yd }}>+{totalO}h OT</div>
                <div style={{ fontSize:9, color:C.mu }}>{recs.length} records</div>
              </div>
            </div>
          </div>
        );
      })}

      {showAdd && (
        <div style={S.modal} onClick={()=>setAdd(false)}>
          <div style={S.mbox} onClick={e=>e.stopPropagation()}>
            <div style={{ fontSize:15, fontWeight:800, color:C.gd, marginBottom:14 }}>👷 Add New Employee</div>
            <label style={S.label}>Full Name *</label>
            <input style={S.input} placeholder="Employee full name" value={form.name} onChange={e=>setForm({...form,name:e.target.value})} />
            <label style={S.label}>Civil ID *</label>
            <input style={S.input} placeholder="e.g. 784-1990-1234567-1" value={form.civilId} onChange={e=>setForm({...form,civilId:e.target.value})} />
            <label style={S.label}>Designation</label>
            <input style={S.input} placeholder="e.g. Mason, Welder" value={form.designation} onChange={e=>setForm({...form,designation:e.target.value})} />
            <div style={{ display:"flex", gap:8 }}>
              <button style={{ ...S.btn("#eee",C.mu), flex:1 }} onClick={()=>setAdd(false)}>Cancel</button>
              <button style={{ ...S.btn(saving?C.mu:C.gm), flex:1 }} onClick={add} disabled={saving}>{saving?"Saving...":"✅ Add"}</button>
            </div>
          </div>
        </div>
      )}

      {detail && <EmpDetail emp={detail} attendance={attendance} onClose={()=>setDetail(null)} />}
    </div>
  );
}

// ─── EMPLOYEE DETAIL ──────────────────────────────────────────────────────────
function EmpDetail({ emp, attendance, onClose }) {
  const recs    = attendance.filter(a=>a.empId===emp.id).sort((a,b)=>b.date.localeCompare(a.date));
  const totalH  = recs.reduce((s,r)=>s+(r.workingHours||0),0);
  const totalOT = recs.reduce((s,r)=>s+(r.overtimeHours||0),0);
  const months  = [...new Set(recs.map(r=>r.date.slice(0,7)))].sort().reverse();
  const [selMonth,setSelMonth] = useState(months[0]||"");

  function doExport() {
    const filtered = selMonth ? recs.filter(r=>r.date.startsWith(selMonth)) : recs;
    const ml = selMonth ? new Date(selMonth+"-01").toLocaleDateString("en-GB",{month:"long",year:"numeric"}) : "All";
    exportToExcel(emp, filtered, ml);
  }

  return (
    <div style={S.modal} onClick={onClose}>
      <div style={S.mbox} onClick={e=>e.stopPropagation()}>
        <div style={{ display:"flex", alignItems:"center", gap:12, marginBottom:14 }}>
          <div style={{ ...S.avatar(av(emp.name)), width:50, height:50, fontSize:20, borderRadius:14 }}>{emp.name[0]}</div>
          <div style={{ flex:1 }}>
            <div style={{ fontSize:16, fontWeight:800, color:C.gd }}>{emp.name}</div>
            <div style={{ fontSize:10, color:C.mu }}>🪪 {emp.civilId}</div>
            <div style={{ fontSize:10, color:C.gm, fontWeight:600 }}>⚙️ {emp.designation}</div>
          </div>
          <button onClick={onClose} style={{ background:C.bg, border:"none", borderRadius:8, padding:"6px 10px", cursor:"pointer", fontSize:14 }}>✕</button>
        </div>
        <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:8, marginBottom:14 }}>
          {[["Records",recs.length],["Work Hrs",totalH+"h"],["Overtime",totalOT+"h"],["Projects",[...new Set(recs.map(r=>r.projectName))].length]].map(([l,v])=>(
            <div key={l} style={{ background:C.gl, borderRadius:10, padding:"10px 12px", textAlign:"center" }}>
              <div style={{ fontSize:18, fontWeight:800, color:C.gm }}>{v}</div>
              <div style={{ fontSize:9, color:C.mu, fontWeight:600 }}>{l}</div>
            </div>
          ))}
        </div>
        <div style={{ background:C.yl, borderRadius:12, padding:12, marginBottom:14 }}>
          <div style={{ fontSize:11, fontWeight:700, color:C.gd, marginBottom:8 }}>📥 Export Excel Timesheet</div>
          <select style={{ ...S.select, marginBottom:8 }} value={selMonth} onChange={e=>setSelMonth(e.target.value)}>
            <option value="">All Records</option>
            {months.map(m=><option key={m} value={m}>{new Date(m+"-01").toLocaleDateString("en-GB",{month:"long",year:"numeric"})}</option>)}
          </select>
          <button style={{ ...S.btn(C.gd,C.y,true) }} onClick={doExport}>📥 Download Excel Sheet</button>
        </div>
        <div style={S.divider} />
        <div style={{ fontSize:13, fontWeight:800, color:C.gd, marginBottom:10 }}>📋 Work History</div>
        {recs.length===0
          ? <div style={{ color:C.mu, textAlign:"center", padding:20 }}>No records yet</div>
          : recs.map((r,i)=>(
            <div key={i} style={{ background:C.bg, borderRadius:10, padding:"10px 12px", marginBottom:8 }}>
              <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:4 }}>
                <span style={{ fontWeight:700, fontSize:12, color:C.tx }}>📅 {fmtDate(r.date)}</span>
                <span style={S.badge(r.status==="present"?C.gm:r.status==="late"?"#b7770d":C.rd, r.status==="present"?C.gl:r.status==="late"?C.yl:C.rl)}>{r.status}</span>
              </div>
              <div style={{ fontSize:10, color:C.mu }}>🪪 Permit Holder: <b style={{ color:C.gd }}>{r.permitHolder}</b></div>
              <div style={{ fontSize:10, color:C.mu }}>🏗️ {r.projectName} &nbsp;|&nbsp; 📍 {r.site}</div>
              <div style={{ fontSize:11, fontWeight:700, color:C.gm, marginTop:4 }}>
                ⏱️ {r.workingHours}h &nbsp;<span style={{ color:C.yd }}>⚡ {r.overtimeHours}h OT</span>
              </div>
            </div>
          ))
        }
      </div>
    </div>
  );
}

// ─── PROJECTS (Admin) ─────────────────────────────────────────────────────────
function Projects({ user, users, projects, setProjects, crews }) {
  const [editing,setEditing] = useState(null);
  const [form,setForm]       = useState({});
  const [saving,setSaving]   = useState(false);

  async function saveEdit() {
    setSaving(true);
    await updateDoc(doc(db,"projects",editing), form);
    setEditing(null); setSaving(false);
  }

  return (
    <div>
      <div style={{ fontSize:13, fontWeight:800, color:C.gd, marginBottom:10, marginTop:8 }}>All Projects</div>
      {projects.map(p=>{
        const pm=users.find(u=>u.id===p.pmId);
        const pCrews=crews.filter(c=>c.projectId===p.id);
        return (
          <div key={p.id} style={S.card}>
            {editing===p.id ? (
              <>
                <label style={S.label}>Project Name</label>
                <input style={S.input} value={form.name} onChange={e=>setForm({...form,name:e.target.value})} />
                <label style={S.label}>Site</label>
                <input style={S.input} value={form.site} onChange={e=>setForm({...form,site:e.target.value})} />
                <div style={{ display:"flex", gap:8 }}>
                  <button style={{ ...S.btn("#eee",C.mu), flex:1 }} onClick={()=>setEditing(null)}>Cancel</button>
                  <button style={{ ...S.btn(saving?C.mu:C.gm), flex:1 }} onClick={saveEdit} disabled={saving}>{saving?"Saving...":"✅ Save"}</button>
                </div>
              </>
            ) : (
              <>
                <div style={{ display:"flex", justifyContent:"space-between", alignItems:"flex-start" }}>
                  <div>
                    <div style={{ fontWeight:800, fontSize:14, color:C.gd }}>🏗️ {p.name}</div>
                    <div style={{ fontSize:10, color:C.mu, marginTop:3 }}>📍 {p.site}</div>
                    <div style={{ fontSize:10, color:C.mu }}>👔 PM: <b>{pm?.name}</b></div>
                  </div>
                  <button style={{ ...S.btn(C.gl,C.gm), padding:"6px 12px", fontSize:11 }} onClick={()=>{setEditing(p.id);setForm({name:p.name,site:p.site});}}>✏️ Edit</button>
                </div>
                <div style={S.divider} />
                <div style={{ fontSize:11, fontWeight:700, color:C.gd, marginBottom:6 }}>Crews ({pCrews.length})</div>
                {pCrews.map(c=>{
                  const ph=users.find(u=>u.id===c.phId);
                  return (
                    <div key={c.id} style={{ background:C.bg, borderRadius:8, padding:"7px 11px", marginBottom:5 }}>
                      <div style={{ fontWeight:600, fontSize:12 }}>🦺 {c.name}</div>
                      <div style={{ fontSize:10, color:C.mu }}>Permit Holder: {ph?.name} ({ph?.id})</div>
                    </div>
                  );
                })}
              </>
            )}
          </div>
        );
      })}
    </div>
  );
}

// ─── CREWS VIEW ───────────────────────────────────────────────────────────────
function CrewsView({ user, users, projects, crews, employees, attendance }) {
  const myCrews   = user.role==="admin" ? crews : crews.filter(c=>c.projectId===user.projectId);
  const todayRecs = attendance.filter(a=>a.date===TODAY);

  return (
    <div>
      <div style={{ fontSize:13, fontWeight:800, color:C.gd, marginBottom:10, marginTop:8 }}>Crews & Today's Attendance</div>
      {myCrews.map(crew=>{
        const ph=users.find(u=>u.id===crew.phId);
        const proj=projects.find(p=>p.id===crew.projectId);
        const cRecs=todayRecs.filter(r=>r.phId===crew.phId);
        const uniq=[...new Set(cRecs.map(r=>r.empId))];
        return (
          <div key={crew.id} style={S.card}>
            <div style={{ display:"flex", justifyContent:"space-between", marginBottom:8 }}>
              <div>
                <div style={{ fontWeight:800, fontSize:14, color:C.gd }}>🦺 {crew.name}</div>
                <div style={{ fontSize:10, color:C.mu }}>🪪 PH: <b>{ph?.name}</b></div>
                <div style={{ fontSize:10, color:C.mu }}>📁 {proj?.name}</div>
              </div>
              <div style={{ textAlign:"right" }}>
                <div style={{ fontSize:22, fontWeight:800, color:C.gm }}>{uniq.length}</div>
                <div style={{ fontSize:9, color:C.mu }}>workers today</div>
              </div>
            </div>
            {cRecs.length>0 && <>
              <div style={S.divider} />
              {cRecs.map((r,i)=>{
                const emp=employees.find(e=>e.id===r.empId)||{};
                return (
                  <div key={i} style={{ display:"flex", justifyContent:"space-between", alignItems:"center", padding:"6px 0", borderBottom:`1px solid ${C.bg}` }}>
                    <div style={{ display:"flex", alignItems:"center", gap:8 }}>
                      <div style={{ ...S.avatar(av(emp.name||"A")), width:30, height:30, fontSize:11 }}>{(emp.name||"?")[0]}</div>
                      <div>
                        <div style={{ fontSize:11, fontWeight:600 }}>{emp.name}</div>
                        <div style={{ fontSize:9, color:C.mu }}>{emp.designation}</div>
                      </div>
                    </div>
                    <div style={{ textAlign:"right" }}>
                      <div style={{ fontSize:11, fontWeight:700, color:C.gm }}>{r.workingHours}h <span style={{ color:C.yd }}>+{r.overtimeHours}OT</span></div>
                      <span style={S.badge(r.status==="present"?C.gm:C.rd, r.status==="present"?C.gl:C.rl)}>{r.status}</span>
                    </div>
                  </div>
                );
              })}
            </>}
          </div>
        );
      })}
    </div>
  );
}

// ─── MARK ATTENDANCE ──────────────────────────────────────────────────────────
function MarkAtt({ user, users, projects, crews, employees, setEmp, attendance, setAtt }) {
  const crew = crews.find(c=>c.id===user.crewId)||{};
  const proj = projects.find(p=>p.id===user.projectId)||{};
  const pm   = users.find(u=>u.id===user.pmId)||{};

  const [date,setDate]       = useState(TODAY);
  const [site,setSite]       = useState(proj.site||"");
  const [projName,setProjN]  = useState(proj.name||"");
  const [desc,setDesc]       = useState("");
  const [selected,setSel]    = useState([]);
  const [picker,setPicker]   = useState(false);
  const [addNew,setAddNew]   = useState(false);
  const [search,setSearch]   = useState("");
  const [newEmp,setNewEmp]   = useState({ name:"", civilId:"", designation:"" });
  const [saved,setSaved]     = useState(false);
  const [submitting,setSubm] = useState(false);

  function addToSel(emp) {
    if (selected.find(s=>s.empId===emp.id)) return;
    setSel(p=>[...p,{ empId:emp.id, status:"present", workingHours:8, overtimeHours:0, startTime:"08:00", endTime:"17:00", idleHours:0 }]);
  }
  function removeSel(id) { setSel(p=>p.filter(s=>s.empId!==id)); }
  function upd(id,f,v)   { setSel(p=>p.map(s=>s.empId===id?{...s,[f]:v}:s)); }

  async function addNewAndSel() {
    if (!newEmp.name||!newEmp.civilId) return;
    const id="E"+Date.now();
    const emp={ ...newEmp, id };
    await setDoc(doc(db,"employees",id), emp);
    addToSel(emp);
    setNewEmp({ name:"", civilId:"", designation:"" });
    setAddNew(false); setPicker(false);
  }

  async function submit() {
    if (!selected.length) return;
    setSubm(true);
    for (const s of selected) {
      await addDoc(collection(db,"attendance"), {
        empId:s.empId, date, phId:user.id,
        permitHolder:user.name, crewId:crew.id,
        crewName:crew.name, projectId:proj.id,
        projectName:projName, site, pmName:pm.name,
        status:s.status, workingHours:s.workingHours,
        overtimeHours:s.overtimeHours, startTime:s.startTime,
        endTime:s.endTime, idleHours:s.idleHours, description:desc,
        createdAt: new Date().toISOString(),
      });
    }
    setSaved(true); setSel([]); setSubm(false);
    setTimeout(()=>setSaved(false),3000);
  }

  const filtered=employees.filter(e=>
    e.name?.toLowerCase().includes(search.toLowerCase())||e.civilId?.includes(search)
  );

  return (
    <div>
      <div style={{ ...S.card, background:`linear-gradient(135deg,${C.gd},${C.gm})`, color:C.w, marginTop:8, borderBottom:`3px solid ${C.y}` }}>
        <div style={{ fontSize:10, opacity:0.65, textTransform:"uppercase", letterSpacing:1.5, marginBottom:6 }}>Attendance Form</div>
        <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:3, fontSize:10 }}>
          <div><span style={{ opacity:0.6 }}>🦺 Crew: </span><b>{crew.name}</b></div>
          <div><span style={{ opacity:0.6 }}>👔 PM: </span><b>{pm.name}</b></div>
          <div><span style={{ opacity:0.6 }}>🪪 PH: </span><b>{user.name}</b></div>
          <div><span style={{ opacity:0.6 }}>🆔 ID: </span><b>{user.id}</b></div>
        </div>
      </div>

      <div style={S.card}>
        <label style={S.label}>Date</label>
        <input type="date" style={S.input} value={date} onChange={e=>setDate(e.target.value)} />
        <label style={S.label}>Site</label>
        <input style={S.input} placeholder="Site location" value={site} onChange={e=>setSite(e.target.value)} />
        <label style={S.label}>Project Name</label>
        <input style={S.input} placeholder="Project name" value={projName} onChange={e=>setProjN(e.target.value)} />
        <label style={S.label}>Work Description</label>
        <input style={S.input} placeholder="General work description…" value={desc} onChange={e=>setDesc(e.target.value)} />
        <button style={{ ...S.btn(C.gm,C.w,true) }} onClick={()=>setPicker(true)}>+ Select Employees to Mark</button>
      </div>

      {selected.map(sel=>{
        const emp=employees.find(e=>e.id===sel.empId);
        if (!emp) return null;
        return (
          <div key={sel.empId} style={{ ...S.card, borderLeft:`4px solid ${sel.status==="present"?C.gm:sel.status==="late"?C.y:C.rd}` }}>
            <div style={{ display:"flex", alignItems:"center", marginBottom:10 }}>
              <div style={S.avatar(av(emp.name))}>{emp.name[0]}</div>
              <div style={{ flex:1 }}>
                <div style={{ fontWeight:700, fontSize:13 }}>{emp.name}</div>
                <div style={{ fontSize:10, color:C.mu }}>🪪 {emp.civilId} | ⚙️ {emp.designation}</div>
              </div>
              <button onClick={()=>removeSel(emp.id)} style={{ background:C.rl, border:"none", color:C.rd, borderRadius:7, padding:"4px 8px", cursor:"pointer" }}>✕</button>
            </div>
            <div style={{ display:"flex", gap:6, marginBottom:10 }}>
              {["present","absent","late"].map(s=>(
                <button key={s} onClick={()=>upd(emp.id,"status",s)} style={{ flex:1, padding:"7px 2px", borderRadius:8, border:`2px solid ${sel.status===s?(s==="present"?C.gm:s==="late"?C.yd:C.rd):C.bd}`, background:sel.status===s?(s==="present"?C.gl:s==="late"?C.yl:C.rl):C.w, color:sel.status===s?(s==="present"?C.gm:s==="late"?C.yd:C.rd):C.mu, fontWeight:700, fontSize:10, cursor:"pointer", textTransform:"capitalize" }}>
                  {s==="present"?"✅":s==="late"?"⏰":"❌"} {s}
                </button>
              ))}
            </div>
            {sel.status!=="absent" && (
              <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:8 }}>
                <div><label style={S.label}>Start Time</label><input type="time" style={S.input} value={sel.startTime} onChange={e=>upd(emp.id,"startTime",e.target.value)} /></div>
                <div><label style={S.label}>End Time</label><input type="time" style={S.input} value={sel.endTime} onChange={e=>upd(emp.id,"endTime",e.target.value)} /></div>
                <div><label style={S.label}>Working Hrs</label><input type="number" min="0" max="24" style={S.input} value={sel.workingHours} onChange={e=>upd(emp.id,"workingHours",Number(e.target.value))} /></div>
                <div><label style={{ ...S.label,color:C.yd }}>Overtime Hrs</label><input type="number" min="0" max="12" style={{ ...S.input,borderColor:C.y }} value={sel.overtimeHours} onChange={e=>upd(emp.id,"overtimeHours",Number(e.target.value))} /></div>
                <div><label style={S.label}>Idle Hours</label><input type="number" min="0" max="24" style={S.input} value={sel.idleHours} onChange={e=>upd(emp.id,"idleHours",Number(e.target.value))} /></div>
              </div>
            )}
          </div>
        );
      })}

      {selected.length>0 && <>
        {saved && <div style={{ background:C.gl, color:C.gm, borderRadius:12, padding:"12px 16px", textAlign:"center", fontWeight:700, marginBottom:12 }}>✅ Attendance Saved to Firebase!</div>}
        <button style={{ ...S.btn(submitting?C.mu:C.gd,C.w,true), padding:14, fontSize:14, borderRadius:14 }} onClick={submit} disabled={submitting}>
          {submitting?"💾 Saving...":"💾 Submit Attendance ("+selected.length+" employees)"}
        </button>
      </>}

      {picker && (
        <div style={S.modal} onClick={()=>setPicker(false)}>
          <div style={S.mbox} onClick={e=>e.stopPropagation()}>
            <div style={{ fontSize:15, fontWeight:800, color:C.gd, marginBottom:10 }}>👷 Select Employees</div>
            <input style={S.input} placeholder="🔍 Search…" value={search} onChange={e=>setSearch(e.target.value)} />
            <button style={{ ...S.btn(C.y,C.gd,true), marginBottom:12 }} onClick={()=>{setAddNew(true);setPicker(false);}}>+ Add New Employee</button>
            <div style={{ maxHeight:320, overflowY:"auto" }}>
              {filtered.map(emp=>{
                const isSel=!!selected.find(s=>s.empId===emp.id);
                return (
                  <div key={emp.id} onClick={()=>{ if(!isSel) addToSel(emp); }} style={{ display:"flex", alignItems:"center", padding:"10px 0", borderBottom:`1px solid ${C.bg}`, cursor:isSel?"default":"pointer", opacity:isSel?0.5:1 }}>
                    <div style={S.avatar(av(emp.name))}>{emp.name[0]}</div>
                    <div style={{ flex:1 }}>
                      <div style={{ fontWeight:600, fontSize:12 }}>{emp.name}</div>
                      <div style={{ fontSize:10, color:C.mu }}>🪪 {emp.civilId} | ⚙️ {emp.designation}</div>
                    </div>
                    {isSel?<span style={{ color:C.gm, fontWeight:700, fontSize:11 }}>✅</span>:<span style={{ color:C.gm, fontSize:18 }}>+</span>}
                  </div>
                );
              })}
            </div>
            <button style={{ ...S.btn(C.gm,C.w,true), marginTop:12 }} onClick={()=>setPicker(false)}>Done ({selected.length} selected)</button>
          </div>
        </div>
      )}

      {addNew && (
        <div style={S.modal} onClick={()=>setAddNew(false)}>
          <div style={S.mbox} onClick={e=>e.stopPropagation()}>
            <div style={{ fontSize:15, fontWeight:800, color:C.gd, marginBottom:14 }}>👷 Add New Employee</div>
            <label style={S.label}>Full Name *</label>
            <input style={S.input} value={newEmp.name} onChange={e=>setNewEmp({...newEmp,name:e.target.value})} />
            <label style={S.label}>Civil ID *</label>
            <input style={S.input} value={newEmp.civilId} onChange={e=>setNewEmp({...newEmp,civilId:e.target.value})} />
            <label style={S.label}>Designation</label>
            <input style={S.input} value={newEmp.designation} onChange={e=>setNewEmp({...newEmp,designation:e.target.value})} />
            <div style={{ display:"flex", gap:8 }}>
              <button style={{ ...S.btn("#eee",C.mu), flex:1 }} onClick={()=>setAddNew(false)}>Cancel</button>
              <button style={{ ...S.btn(C.gm), flex:1 }} onClick={addNewAndSel}>✅ Add & Select</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

// ─── REPORTS ──────────────────────────────────────────────────────────────────
function Reports({ user, employees, attendance }) {
  const [type,setType]   = useState("daily");
  const [date,setDate]   = useState(TODAY);
  const [week,setWeek]   = useState(TODAY);
  const [month,setMonth] = useState(TODAY.slice(0,7));
  const [empId,setEmpId] = useState("");

  function weekDates(base) {
    const d=new Date(base), day=d.getDay();
    const diff=d.getDate()-day+(day===0?-6:1);
    const mon=new Date(d.setDate(diff));
    return Array.from({length:7},(_,i)=>{ const nd=new Date(mon); nd.setDate(mon.getDate()+i); return nd.toISOString().split("T")[0]; });
  }

  const myAtt = user.role==="ph" ? attendance.filter(a=>a.phId===user.id)
    : user.role==="pm" ? attendance.filter(a=>a.projectId===user.projectId)
    : attendance;

  const filtered = type==="daily"    ? myAtt.filter(a=>a.date===date)
    : type==="weekly"  ? myAtt.filter(a=>weekDates(week).includes(a.date))
    : type==="monthly" ? myAtt.filter(a=>a.date.startsWith(month))
    : empId            ? myAtt.filter(a=>a.empId===empId)
    : [];

  const totalW  = filtered.reduce((s,r)=>s+(r.workingHours||0),0);
  const totalOT = filtered.reduce((s,r)=>s+(r.overtimeHours||0),0);
  const uniq    = [...new Set(filtered.map(r=>r.empId))];

  const empSummary = uniq.map(eid=>{
    const emp=employees.find(e=>e.id===eid)||{};
    const recs=filtered.filter(r=>r.empId===eid);
    return { ...emp, present:recs.filter(r=>r.status==="present").length, absent:recs.filter(r=>r.status==="absent").length, late:recs.filter(r=>r.status==="late").length, wh:recs.reduce((s,r)=>s+(r.workingHours||0),0), ot:recs.reduce((s,r)=>s+(r.overtimeHours||0),0), phs:[...new Set(recs.map(r=>r.permitHolder))], projs:[...new Set(recs.map(r=>r.projectName))] };
  });

  function exportSingle() {
    const emp=employees.find(e=>e.id===empId);
    if (!emp) return;
    const ml = type==="monthly" ? new Date(month+"-01").toLocaleDateString("en-GB",{month:"long",year:"numeric"}) : "Report";
    exportToExcel(emp, filtered, ml);
  }

  return (
    <div>
      <div style={{ display:"flex", gap:6, marginTop:8, marginBottom:12, overflowX:"auto", paddingBottom:4 }}>
        {[["daily","📅 Daily"],["weekly","📆 Weekly"],["monthly","🗓️ Monthly"],["employee","👤 Employee"]].map(([t,lb])=>(
          <button key={t} onClick={()=>setType(t)} style={{ ...S.btn(type===t?C.gm:C.bg,type===t?C.w:C.mu), borderRadius:20, padding:"7px 13px", fontSize:11, flexShrink:0 }}>{lb}</button>
        ))}
      </div>

      <div style={S.card}>
        {type==="daily"    && <><label style={S.label}>Date</label><input type="date" style={S.input} value={date} onChange={e=>setDate(e.target.value)} /></>}
        {type==="weekly"   && <><label style={S.label}>Week</label><input type="date" style={S.input} value={week} onChange={e=>setWeek(e.target.value)} /></>}
        {type==="monthly"  && <><label style={S.label}>Month</label><input type="month" style={S.input} value={month} onChange={e=>setMonth(e.target.value)} /></>}
        {type==="employee" && <>
          <label style={S.label}>Employee</label>
          <select style={S.select} value={empId} onChange={e=>setEmpId(e.target.value)}>
            <option value="">-- Select Employee --</option>
            {employees.map(e=><option key={e.id} value={e.id}>{e.name}</option>)}
          </select>
          {empId && <button style={{ ...S.btn(C.gd,C.y,true), marginBottom:10 }} onClick={exportSingle}>📥 Export Excel Timesheet</button>}
        </>}
      </div>

      {filtered.length>0 ? <>
        <div style={{ display:"grid", gridTemplateColumns:"repeat(4,1fr)", gap:8, marginBottom:12 }}>
          {[["👷",uniq.length,"Workers",C.gl,C.gm],["📋",filtered.length,"Records",C.bll,C.bl],["⏱️",totalW+"h","Work Hrs",C.yl,C.yd],["⚡",totalOT+"h","Overtime","#fdf3e0","#b7770d"]].map(([ic,v,lb,bg,col])=>(
            <div key={lb} style={{ background:bg, borderRadius:12, padding:"10px 6px", textAlign:"center" }}>
              <div style={{ fontSize:16 }}>{ic}</div>
              <div style={{ fontSize:18, fontWeight:800, color:col }}>{v}</div>
              <div style={{ fontSize:9, color:C.mu, fontWeight:600 }}>{lb}</div>
            </div>
          ))}
        </div>

        {type==="employee"&&empId ? (
          <div style={S.card}>
            <div style={S.sec}>Detailed Work History</div>
            {filtered.sort((a,b)=>b.date.localeCompare(a.date)).map((r,i)=>(
              <div key={i} style={{ background:C.bg, borderRadius:10, padding:"10px 12px", marginBottom:8 }}>
                <div style={{ display:"flex", justifyContent:"space-between", marginBottom:4 }}>
                  <span style={{ fontWeight:700, fontSize:12 }}>📅 {fmtDate(r.date)}</span>
                  <span style={S.badge(r.status==="present"?C.gm:r.status==="late"?"#b7770d":C.rd, r.status==="present"?C.gl:r.status==="late"?C.yl:C.rl)}>{r.status}</span>
                </div>
                <div style={{ fontSize:10, color:C.mu }}>🪪 PH: <b style={{ color:C.gd }}>{r.permitHolder}</b></div>
                <div style={{ fontSize:10, color:C.mu }}>🏗️ {r.projectName} &nbsp;|&nbsp; 📍 {r.site}</div>
                <div style={{ fontSize:10, color:C.mu }}>🕐 {r.startTime} → {r.endTime}</div>
                <div style={{ fontSize:11, fontWeight:700, color:C.gm, marginTop:4 }}>
                  ⏱️ {r.workingHours}h &nbsp;<span style={{ color:C.yd }}>⚡ {r.overtimeHours}h OT</span> &nbsp;= {(r.workingHours||0)+(r.overtimeHours||0)}h total
                </div>
              </div>
            ))}
          </div>
        ) : (
          <div style={S.card}>
            <div style={S.sec}>Employee Breakdown</div>
            {empSummary.map(emp=>(
              <div key={emp.id} style={{ padding:"10px 0", borderBottom:`1px solid ${C.bg}` }}>
                <div style={{ display:"flex", alignItems:"center", gap:8 }}>
                  <div style={{ ...S.avatar(av(emp.name||"A")), width:34, height:34, fontSize:12, borderRadius:9 }}>{(emp.name||"?")[0]}</div>
                  <div style={{ flex:1 }}>
                    <div style={{ fontWeight:700, fontSize:12 }}>{emp.name}</div>
                    <div style={{ fontSize:9, color:C.mu }}>{emp.designation}</div>
                    {emp.phs?.length>1 && <div style={{ fontSize:9, color:C.gm }}>🦺 {emp.phs.join(", ")}</div>}
                  </div>
                  <div style={{ textAlign:"right" }}>
                    <div style={{ fontSize:13, fontWeight:800, color:C.gm }}>{emp.wh}h</div>
                    <div style={{ fontSize:10, color:C.yd }}>+{emp.ot}h OT</div>
                    <div style={{ fontSize:10, fontWeight:700 }}>{emp.wh+emp.ot}h total</div>
                    <div style={{ fontSize:9, color:C.mu }}>✅{emp.present} ❌{emp.absent} ⏰{emp.late}</div>
                  </div>
                </div>
              </div>
            ))}
          </div>
        )}
      </> : (
        <div style={{ ...S.card, textAlign:"center", padding:40, color:C.mu }}>
          <div style={{ fontSize:40, marginBottom:10 }}>📋</div>
          <div style={{ fontWeight:700 }}>No records found</div>
          <div style={{ fontSize:11, marginTop:4 }}>Mark attendance first to see reports</div>
        </div>
      )}
    </div>
  );
}
