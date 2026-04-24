import React, { useState, useEffect, useMemo } from 'react';
import { BrowserRouter as Router, Routes, Route, useNavigate } from 'react-router-dom';
import * as XLSX from 'xlsx';

// --- GLOBAL STYLES ---
const GlobalStyle = ({ isDark }) => (
  <style>{`
    :root {
      --bg-body: ${isDark ? '#0f172a' : '#f8fafc'};
      --bg-card: ${isDark ? '#1e293b' : '#ffffff'};
      --text-main: ${isDark ? '#ffffff' : '#1e293b'};
      --text-sub: ${isDark ? '#cbd5e1' : '#475569'};
      --border-color: ${isDark ? '#334155' : '#e2e8f0'};
      --input-bg: ${isDark ? '#0f172a' : '#ffffff'};
      --header-bg: ${isDark ? '#020617' : 'linear-gradient(135deg, #0f172a 0%, #1e293b 100%)'};
      --btn-bg: ${isDark ? '#ffffff' : 'linear-gradient(135deg, #4f46e5 0%, #3730a3 100%)'};
      --btn-text: ${isDark ? '#4f46e5' : '#ffffff'};
    }

    body, html { margin: 0; padding: 0; width: 100%; min-height: 100%; background-color: var(--bg-body); color: var(--text-main); transition: all 0.2s ease; }
    #root { min-height: 100vh; display: flex; flex-direction: column; }
    * { box-sizing: border-box; font-family: 'Inter', 'Segoe UI', sans-serif; }

    /* FULL SCREEN WRAPPER */
    .dashboard-wrapper {
      min-height: 100vh;
      display: flex;
      flex-direction: column;
      justify-content: space-between; /* This pushes content to fill screen */
    }

    .scalable-content { width: 90%; max-width: 1300px; margin: 0 auto; flex: 1; display: flex; flex-direction: column; justify-content: center; padding: 20px 0; }
    
    label { color: var(--text-main) !important; font-weight: 800; display: block; margin-bottom: 4px; font-size: 12px; }

    input[type="date"], select, .search-input { 
      background-color: var(--input-bg) !important; color: var(--text-main) !important; 
      color-scheme: ${isDark ? 'dark' : 'light'} !important; padding: 12px 18px; border-radius: 8px; border: 2px solid var(--border-color); font-weight: 600; font-size: 15px;
    }
    
    .search-input { width: 100%; max-width: 450px; border-color: #6366f1; margin-bottom: 15px; outline: none; }

    .main-header {
      background: var(--header-bg); padding: 25px 0; color: #fff; text-align: center;
      box-shadow: 0 4px 15px rgba(0,0,0,0.3); display: flex; align-items: center; justify-content: center; gap: 20px; flex-shrink: 0;
    }
    .header-logo { width: 80px; height: 80px; border-radius: 50%; border: 3px solid white; background: white; overflow: hidden; }

    .dashboard-card { 
      background: var(--bg-card); border: 1px solid var(--border-color); border-radius: 18px; padding: 25px; 
      text-align: center; box-shadow: 0 4px 12px rgba(0,0,0,0.05);
      display: flex; flex-direction: column; align-items: center; gap: 10px;
    }
    .dashboard-card:hover { transform: translateY(-5px); border-color: #6366f1; transition: 0.3s; }
    .dashboard-card h3 { color: var(--text-main); margin: 0; fontSize: 18px; }

    .btn-gen { 
      background: var(--btn-bg); color: var(--btn-text); border: none; padding: 15px 70px; border-radius: 12px; 
      font-weight: 900; cursor: pointer; font-size: 18px; letter-spacing: 0.5px; margin-top: 15px;
    }
    .btn-gen:hover { transform: scale(1.02); opacity: 0.95; }

    .status-bar { display: flex; gap: 20px; justify-content: center; margin-bottom: 20px; width: 100%; }
    .status-item { background: var(--bg-card); padding: 15px 25px; border-radius: 15px; border: 2px solid var(--border-color); text-align: center; flex: 1; }
    .status-label { font-size: 11px; font-weight: 800; color: var(--text-sub); text-transform: uppercase; }
    .status-value { font-size: 26px; font-weight: 900; color: var(--text-main); }

    .theme-toggle-btn {
      background: ${isDark ? '#ffffff' : '#334155'}; color: ${isDark ? '#000' : '#fff'};
      border: none; padding: 8px 18px; border-radius: 25px; cursor: pointer; font-weight: 800; font-size: 12px;
    }

    .btn-reset { background: transparent; color: #ef4444; border: 1.5px solid #ef4444; padding: 8px 25px; border-radius: 8px; cursor: pointer; font-weight: 700; font-size: 12px; margin-bottom: 10px; }

    .custom-file-upload { border: 2px dashed var(--border-color); display: inline-block; padding: 12px 30px; cursor: pointer; border-radius: 10px; background: var(--input-bg); color: var(--text-sub); font-weight: 700; font-size: 14px; }
    .filename-badge { background: ${isDark ? '#334155' : '#e2e8f0'}; color: var(--text-main); padding: 4px 12px; border-radius: 20px; font-size: 10px; font-weight: 800; }
    
    /* FULL AUTO HEIGHT TABLE - NO INTERNAL SCROLL */
    .table-container {
      background: var(--bg-card); border-radius: 18px; border: 1px solid var(--border-color);
      box-shadow: 0 10px 25px rgba(0,0,0,0.05); margin-bottom: 60px; /* Space at bottom */
      overflow: hidden;
    }
    table { width: 100%; border-collapse: collapse; text-align: left; }
    thead tr { background: ${isDark ? '#334155' : '#f8fafc'}; }
    th { color: var(--text-main) !important; padding: 15px 25px; font-weight: 900; font-size: 13px; text-transform: uppercase; border-bottom: 2px solid var(--border-color); }
    td { color: var(--text-main); border-bottom: 1px solid var(--border-color); padding: 15px 25px; font-size: 15px; }
    tr:hover { background-color: ${isDark ? '#0f172a' : '#f1f5f9'} !important; }
    .shift-text { color: ${isDark ? '#60a5fa' : '#6366f1'}; font-weight: 800; }
  `}</style>
);

const cleanValue = (val) => val ? String(val).replace(/['" ]/g, "").trim().toUpperCase() : "";

const formatExcelDate = (rawDate) => {
  if (!rawDate) return "";
  const monthMap = { JAN: '01', FEB: '02', MAR: '03', APR: '04', MAY: '05', JUN: '06', JUL: '07', AUG: '08', SEP: '09', OCT: '10', NOV: '11', DEC: '12' };
  let d = String(rawDate).toUpperCase().replace(/\//g, '-').trim();
  const parts = d.split('-');
  if (parts.length === 3) {
    let day = parts[0].padStart(2, '0');
    let month = monthMap[parts[1]] || parts[1].padStart(2, '0');
    let year = parts[2].length === 2 ? "20" + parts[2] : parts[2];
    return `${year}-${month}-${day}`;
  }
  return d;
};

const getFlexValue = (row, targetName) => {
  const keys = Object.keys(row);
  const foundKey = keys.find(k => k.toLowerCase().replace(/[-_ ]/g, '') === targetName.toLowerCase().replace(/[-_ ]/g, ''));
  return foundKey ? row[foundKey] : "";
};

function InputDashboard({ timetable, setTimetable, students, setStudents, setFinalData, setDisplayDate, timeFileName, setTimeFileName, studFileName, setStudFileName, resetData, date, setDate, shiftFilter, setShiftFilter, isDark, setIsDark }) {
  const navigate = useNavigate();

  const dynamicBranches = useMemo(() => {
    if (students.length === 0) return [];
    const branches = students.map(s => cleanValue(getFlexValue(s, "Coursecode")));
    return [...new Set(branches)].filter(b => b !== "");
  }, [students]);

  const liveStats = useMemo(() => {
    if (!date || timetable.length === 0 || students.length === 0) return { totalStrength: 0, totalPapers: 0 };
    let strength = 0; let paperCount = 0; const seen = new Set();
    timetable.forEach(row => {
      const rowDate = formatExcelDate(getFlexValue(row, "Date"));
      const rowShift = cleanValue(getFlexValue(row, "Shift"));
      const rowBranch = cleanValue(getFlexValue(row, "Coursecode"));
      const pCode = cleanValue(getFlexValue(row, "PaperCode"));
      if (rowDate === date && dynamicBranches.includes(rowBranch) && rowShift.includes(shiftFilter)) {
        const count = students.filter(s => cleanValue(getFlexValue(s, "PaperCode")) === pCode && cleanValue(getFlexValue(s, "Coursecode") === rowBranch)).length;
        if (count > 0 && !seen.has(`${rowBranch}-${pCode}`)) { strength += count; paperCount++; seen.add(`${rowBranch}-${pCode}`); }
      }
    });
    return { totalStrength: strength, totalPapers: paperCount };
  }, [date, shiftFilter, timetable, students, dynamicBranches]);

  const handleFileUpload = (e, type) => {
    const file = e.target.files[0];
    if (!file) return;
    if (file.name.toLowerCase().endsWith('.xls') || file.name.toLowerCase().endsWith('.xlc')) return alert("⚠️ Unsupported format! Convert to .xlsx");
    const reader = new FileReader();
    reader.onload = (evt) => {
      const data = XLSX.utils.sheet_to_json(XLSX.read(evt.target.result, { type: 'binary' }).Sheets[XLSX.read(evt.target.result, { type: 'binary' }).SheetNames[0]]);
      if (type === 'time') { setTimetable(data); setTimeFileName(file.name); localStorage.setItem('gpc_time', JSON.stringify(data)); localStorage.setItem('gpc_time_name', file.name); }
      else { setStudents(data); setStudFileName(file.name); localStorage.setItem('gpc_stud', JSON.stringify(data)); localStorage.setItem('gpc_stud_name', file.name); }
    };
    reader.readAsBinaryString(file);
  };

  const handleGenerate = () => {
    const results = []; const seen = new Set();
    timetable.forEach(row => {
      const rowDate = formatExcelDate(getFlexValue(row, "Date"));
      const rowBranch = cleanValue(getFlexValue(row, "Coursecode"));
      const rowShift = cleanValue(getFlexValue(row, "Shift"));
      const pCode = cleanValue(getFlexValue(row, "PaperCode"));
      if (rowDate === date && dynamicBranches.includes(rowBranch) && rowShift.includes(shiftFilter)) {
        const count = students.filter(s => cleanValue(getFlexValue(s, "PaperCode")) === pCode && cleanValue(getFlexValue(s, "Coursecode") === rowBranch)).length;
        if (count > 0 && !seen.has(`${rowBranch}-${pCode}`)) {
          results.push({ branch: rowBranch, subject: row.Subject || "N/A", paper: pCode, subCode: cleanValue(getFlexValue(row, "SubCode")), shift: shiftFilter, total: count });
          seen.add(`${rowBranch}-${pCode}`);
        }
      }
    });
    if (results.length === 0) return alert("No matching data found.");
    setFinalData(results); setDisplayDate(date); navigate('/report');
  };

  return (
    <div className="dashboard-wrapper">
      <header className="main-header">
        <div className="header-logo"><img src="/gpc logo.webp" alt="GPC" style={{ width: '100%', height: '100%', objectFit: 'contain' }} /></div>
        <div style={{ textAlign: 'center' }}>
          <h1 style={{ margin: '0', fontSize: '30px', fontWeight: '900', letterSpacing: '0.5px' }}>Government Polytechnic College Dewas (M.P.)</h1>
          <p style={{ margin: '10px', opacity: 0.9, fontSize: '15px', fontWeight: '600' }}>Exam Control Room Dashboard</p>
        </div>
        <button className="theme-toggle-btn" onClick={() => setIsDark(!isDark)}>{isDark ? '☀️ Light' : '🌙 Dark'}</button>
      </header>

      <div className="scalable-content">
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '30px', marginBottom: '20px' }}>
          <div className="dashboard-card">
            <span style={{ fontSize: '30px' }}>{timetable.length > 0 ? '✅' : '📁'}</span>
            <h3>1. IMPORT TIME TABLE</h3>
            <label className="custom-file-upload"><input type="file" onChange={(e) => handleFileUpload(e, 'time')} style={{ display: 'none' }} />{timetable.length > 0 ? "UPLOADED ✅" : "CHOOSE FILE"}</label>
            {timeFileName && <div className="filename-badge">{timeFileName}</div>}
          </div>
          <div className="dashboard-card">
            <span style={{ fontSize: '30px' }}>{students.length > 0 ? '✅' : '📊'}</span>
            <h3>2. IMPORT STUDENT DATA</h3>
            <label className="custom-file-upload"><input type="file" onChange={(e) => handleFileUpload(e, 'student')} style={{ display: 'none' }} />{students.length > 0 ? "UPLOADED ✅" : "CHOOSE FILE"}</label>
            {studFileName && <div className="filename-badge">{studFileName}</div>}
          </div>
        </div>

        <div style={{ textAlign: 'center' }}><button onClick={resetData} className="btn-reset">Reset Stored Files</button></div>

        <div style={{ background: 'var(--bg-card)', padding: '30px 50px', borderRadius: '20px', border: '1px solid var(--border-color)', boxShadow: '0 8px 25px rgba(0,0,0,0.06)' }}>
          <div className="status-bar">
            <div className="status-item"><div className="status-label">Today's Papers</div><div className="status-value">{liveStats.totalPapers}</div></div>
            <div className="status-item"><div className="status-label">Total Strength</div><div className="status-value" style={{color:'#10b981'}}>{liveStats.totalStrength}</div></div>
          </div>
          <div style={{ display: 'flex', gap: '40px', alignItems: 'center', justifyContent: 'center' }}>
            <div style={{flex: 1}}><label>EXAM DATE</label><input type="date" value={date} style={{width:'100%'}} onChange={(e)=>{setDate(e.target.value); localStorage.setItem('gpc_saved_date', e.target.value);}} /></div>
            <div style={{flex: 1}}><label>SHIFT</label>
              <select value={shiftFilter} style={{width:'100%'}} onChange={(e)=>{setShiftFilter(e.target.value); localStorage.setItem('gpc_saved_shift', e.target.value);}}>
                <option value="1">Shift 1 (Morning)</option>
                <option value="2">Shift 2 (Afternoon)</option>
              </select>
            </div>
            <button onClick={handleGenerate} className="btn-gen">GENERATE REPORT</button>
          </div>
        </div>
      </div>
    </div>
  );
}

function ReportPage({ data, dateText, isDark }) {
  const navigate = useNavigate();
  const [query, setQuery] = useState('');
  const filteredData = data.filter(item => item.branch.toLowerCase().includes(query.toLowerCase()) || item.subject.toLowerCase().includes(query.toLowerCase()) || item.paper.toLowerCase().includes(query.toLowerCase()));

  return (
    <div style={{ flex: 1, width: '100%', backgroundColor: 'var(--bg-body)' }}>
      <header style={{ background: isDark ? '#020617' : '#1e293b', padding: '20px 45px', color: '#fff', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
        <h2 style={{ margin: 0, fontSize: '22px' }}>Summary Report | {dateText}</h2>
        <button onClick={() => navigate('/')} style={{ background: '#475569', color: '#fff', border: 'none', padding: '10px 25px', borderRadius: '10px', cursor: 'pointer', fontWeight: 'bold', fontSize: '14px' }}>← Back</button>
      </header>
      <div className="scalable-content" style={{ padding: '30px 0' }}>
        <div style={{textAlign: 'center', marginBottom: '20px'}}><input type="text" placeholder="🔍 Search Database..." className="search-input" value={query} onChange={(e) => setQuery(e.target.value)} /></div>
        <div className="table-container">
          <table>
            <thead><tr><th>Branch</th><th>Subject Details</th><th>Paper Code</th><th>Shift</th><th style={{ textAlign: 'center' }}>Strength</th></tr></thead>
            <tbody>
              {filteredData.map((item, i) => (
                <tr key={i}>
                  <td><span style={{ background: isDark ? '#312e81' : '#eef2ff', color: isDark ? '#c7d2fe' : '#4f46e5', padding: '6px 12px', borderRadius: '6px', fontWeight: '800', fontSize: '13px' }}>{item.branch}</span></td>
                  <td><div style={{fontWeight:'800', fontSize:'15px'}}>{item.subject}</div><div style={{fontSize:'12px', color: 'var(--text-sub)', marginTop:'3px'}}>Sub: {item.subCode}</div></td>
                  <td style={{fontWeight:'700'}}>{item.paper}</td>
                  <td className="shift-text">{item.shift === '1' ? 'Morning' : 'Afternoon'}</td>
                  <td style={{ textAlign: 'center' }}><div style={{fontSize:'28px', fontWeight:'900', color:'#10b981'}}>{item.total}</div></td>
                </tr>
              ))}
            </tbody>
          </table>
          {filteredData.length === 0 && <div style={{padding:'50px', textAlign:'center', color:'var(--text-sub)', fontSize:'18px'}}>No results found.</div>}
        </div>
      </div>
    </div>
  );
}

export default function App() {
  const [timetable, setTimetable] = useState([]);
  const [students, setStudents] = useState([]);
  const [timeFileName, setTimeFileName] = useState('');
  const [studFileName, setStudFileName] = useState('');
  const [finalData, setFinalData] = useState([]);
  const [displayDate, setDisplayDate] = useState('');
  const [date, setDate] = useState(localStorage.getItem('gpc_saved_date') || '');
  const [shiftFilter, setShiftFilter] = useState(localStorage.getItem('gpc_saved_shift') || '1');
  const [isDark, setIsDark] = useState(localStorage.getItem('gpc_theme') === 'dark');

  useEffect(() => { localStorage.setItem('gpc_theme', isDark ? 'dark' : 'light'); }, [isDark]);
  useEffect(() => {
    const t = localStorage.getItem('gpc_time'); const s = localStorage.getItem('gpc_stud');
    const tn = localStorage.getItem('gpc_time_name'); const sn = localStorage.getItem('gpc_stud_name');
    if (t) setTimetable(JSON.parse(t)); if (s) setStudents(JSON.parse(s));
    if (tn) setTimeFileName(tn); if (sn) setStudFileName(sn);
  }, []);

  const resetData = () => { if(window.confirm("Delete files?")) { localStorage.clear(); window.location.reload(); } };

  return (
    <Router>
      <GlobalStyle isDark={isDark} />
      <Routes>
        <Route path="/" element={<InputDashboard timetable={timetable} setTimetable={setTimetable} students={students} setStudents={setStudents} timeFileName={timeFileName} setTimeFileName={setTimeFileName} studFileName={studFileName} setStudFileName={setStudFileName} setFinalData={setFinalData} setDisplayDate={setDisplayDate} resetData={resetData} date={date} setDate={setDate} shiftFilter={shiftFilter} setShiftFilter={setShiftFilter} isDark={isDark} setIsDark={setIsDark} />} />
        <Route path="/report" element={<ReportPage data={finalData} dateText={displayDate} isDark={isDark} />} />
      </Routes>
    </Router>
  );
}