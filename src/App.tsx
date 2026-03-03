import { useState, useEffect } from 'react';
import * as XLSX from 'xlsx';
import {
  Music, Clock, BookOpen, Plus, Trash2, Sparkles, Loader2, CheckCircle2,
  Printer, Copy, Check, Users, UserPlus, UserMinus, Save,
  RotateCcw, ChevronDown, ChevronUp, ArrowRight, List,
  Star, Trophy, Heart, X, Upload, AlertCircle
} from 'lucide-react';

/* ── Design Tokens ── */
const C = {
  primary:'#5DB7C1', dark:'#4A9AA3', light:'#BDE3E7',
  bg:'#F7FCFD', ink:'#1E3A3D', text:'#2C4A4E', muted:'#4A7A7E',
  accent:'#E88F5A', accentLight:'#FEF0E6',
  gold:'#C9900A', goldMid:'#E4A80E', goldLight:'#FEF9E7',
};
const inp = {
  width:'100%', background:'white', border:`1px solid ${C.light}`, borderRadius:'0.75rem',
  padding:'0.6rem 1rem', fontSize:'0.875rem', outline:'none', boxSizing:'border-box', color:C.text,
};
const btn = {
  cursor:'pointer', border:'none', borderRadius:'0.75rem', fontWeight:'600', fontSize:'0.875rem',
  display:'flex', alignItems:'center', gap:'0.4rem', padding:'0.5rem 1rem', transition:'all 0.15s',
};


/* ── Seasonal Morandi Palette ── */
function getSeason() {
  const m = new Date().getMonth() + 1; // 1-12
  if (m >= 3 && m <= 5)  return 'spring';
  if (m >= 6 && m <= 8)  return 'summer';
  if (m >= 9 && m <= 11) return 'autumn';
  return 'winter';
}
const SEASONS = {
  spring: {
    key: 'spring', emoji: '🌸', label: '春季', months: '3–5月',
    primary: '#A3BCA9', primaryDark: '#8AAF91', light: '#D5E4D8',
    bg: '#F2F6F3', ink: '#2E4232', text: '#3D5A42', muted: '#6A8C70',
    desc: '初生嫩芽的微光，象徵新的開始與無限可能',
    grad: 'linear-gradient(135deg,#A3BCA9,#7FA68A)',
  },
  summer: {
    key: 'summer', emoji: '🌻', label: '夏季', months: '6–8月',
    primary: '#8DA8B9', primaryDark: '#769BB0', light: '#C8DAE4',
    bg: '#F0F4F7', ink: '#1E3040', text: '#2C4555', muted: '#5A7A8E',
    desc: '夏日午後的微風，帶來沉靜與專注的力量',
    grad: 'linear-gradient(135deg,#8DA8B9,#6D90A8)',
  },
  autumn: {
    key: 'autumn', emoji: '🍁', label: '秋季', months: '9–11月',
    primary: '#C5A491', primaryDark: '#B8907A', light: '#E4CEBD',
    bg: '#F8F4F1', ink: '#3D2515', text: '#5A3820', muted: '#8C6248',
    desc: '落葉與豐收的溫暖，適合回顧大半年的努力與累積',
    grad: 'linear-gradient(135deg,#C5A491,#B07D65)',
  },
  winter: {
    key: 'winter', emoji: '❄️', label: '冬季', months: '12–2月',
    primary: '#B1A8B9', primaryDark: '#9D93A8', light: '#D9D4E0',
    bg: '#F4F2F5', ink: '#2A2235', text: '#3D3248', muted: '#7A6E88',
    desc: '年末的沉澱與靜謐，帶有總結一整年旅程的優雅儀式感',
    grad: 'linear-gradient(135deg,#B1A8B9,#9589A6)',
  },
};
/* ── Markdown renderer ── */
function renderInline(text) {
  const parts = []; let rem = text; let k = 0;
  while (rem.length > 0) {
    const m = rem.match(/\*\*(.*?)\*\*/);
    if (m) {
      if (m.index > 0) parts.push(<span key={k++}>{rem.slice(0, m.index)}</span>);
      parts.push(<strong key={k++} style={{fontWeight:'700',color:'#1E3A3D'}}>{m[1]}</strong>);
      rem = rem.slice(m.index + m[0].length);
    } else { parts.push(<span key={k++}>{rem}</span>); break; }
  }
  return parts;
}
function MD({ content }) {
  if (!content) return null;
  return (
    <div>
      {content.split('\n').map((line, i) => {
        if (line.startsWith('### ')) return <h3 key={i} style={{fontSize:'1.05rem',fontWeight:'700',color:'#1E3A3D',margin:'1.2rem 0 0.4rem'}}>{line.slice(4)}</h3>;
        if (line.startsWith('## '))  return <h2 key={i} style={{fontSize:'1.2rem',fontWeight:'800',color:'#1E3A3D',margin:'1.5rem 0 0.5rem'}}>{line.slice(3)}</h2>;
        if (line.startsWith('# '))   return <h1 key={i} style={{fontSize:'1.5rem',fontWeight:'800',color:'#1E3A3D',margin:'1.5rem 0 0.5rem'}}>{line.slice(2)}</h1>;
        if (line.startsWith('- ') || line.startsWith('• ')) return <div key={i} style={{paddingLeft:'1.2rem',margin:'0.2rem 0',color:'#2C4A4E'}}>{renderInline(line.slice(2))}</div>;
        if (/^\d+\.\s/.test(line)) return <div key={i} style={{paddingLeft:'1.2rem',margin:'0.25rem 0',color:'#2C4A4E'}}>{renderInline(line)}</div>;
        if (line.startsWith('---')) return <hr key={i} style={{border:'none',borderTop:'1px solid #BDE3E7',margin:'1rem 0'}}/>;
        if (line.trim() === '') return <div key={i} style={{height:'0.5rem'}}/>;
        return <p key={i} style={{margin:'0.3rem 0',color:'#2C4A4E',lineHeight:'1.7'}}>{renderInline(line)}</p>;
      })}
    </div>
  );
}

/* ── Shared UI ── */
function Card({ children, style }) {
  return <div style={{background:'white',borderRadius:'1.5rem',boxShadow:'0 6px 24px rgba(93,183,193,0.09)',border:`1px solid ${C.light}`,overflow:'hidden',...style}}>{children}</div>;
}
function Field({ label, hint, children }) {
  return (
    <div>
      <label style={{display:'block',fontSize:'0.77rem',fontWeight:'700',color:C.text,marginBottom:'0.28rem'}}>{label}</label>
      {children}
      {hint && <p style={{fontSize:'0.67rem',color:C.muted,marginTop:'0.22rem',fontStyle:'italic'}}>{hint}</p>}
    </div>
  );
}
function SecTitle({ emoji, title }) {
  return (
    <div style={{display:'flex',alignItems:'center',gap:'0.45rem',borderBottom:`2px solid ${C.light}`,paddingBottom:'0.45rem',marginTop:'0.2rem'}}>
      <span style={{fontSize:'1rem'}}>{emoji}</span>
      <span style={{fontWeight:'800',fontSize:'0.87rem',color:C.ink}}>{title}</span>
    </div>
  );
}

/* ── History Timeline ── */
function Timeline({ records, onCarryOver }) {
  const [open, setOpen] = useState(null);
  if (!records || records.length === 0) return null;
  return (
    <div style={{position:'relative',paddingLeft:'2rem'}}>
      <div style={{position:'absolute',left:'0.55rem',top:'0.6rem',bottom:'0.6rem',width:'2px',background:`linear-gradient(to bottom,${C.primary},${C.light})`,borderRadius:'1px'}}/>
      {records.map((rec, idx) => {
        const isLatest = idx === 0;
        const isOpen = open === rec.id;
        const pieces = Array.isArray(rec.repertoireSnapshot) && rec.repertoireSnapshot.length > 0
          ? rec.repertoireSnapshot
          : (rec.pieces||'').split('、').filter(Boolean).map(p => ({name:p,focus:''}));
        return (
          <div key={rec.id} style={{position:'relative',marginBottom:idx<records.length-1?'0.85rem':0}}>
            <div style={{position:'absolute',left:'-1.6rem',top:'0.9rem',width:isLatest?'13px':'9px',height:isLatest?'13px':'9px',borderRadius:'50%',background:isLatest?C.primary:C.light,border:`2px solid ${isLatest?C.ink:C.primary}`,boxShadow:isLatest?`0 0 0 3px rgba(93,183,193,0.2)`:'none',zIndex:1}}/>
            <div style={{background:isLatest?'white':C.bg,border:`1.5px solid ${isLatest?C.primary:C.light}`,borderRadius:'0.9rem',overflow:'hidden',boxShadow:isLatest?`0 4px 16px rgba(93,183,193,0.12)`:'none'}}>
              <button onClick={() => setOpen(isOpen?null:rec.id)} style={{...btn,width:'100%',justifyContent:'space-between',padding:'0.65rem 0.9rem',background:'transparent',borderRadius:0,borderBottom:isOpen?`1px solid ${C.light}`:'none'}}>
                <div style={{display:'flex',alignItems:'center',gap:'0.55rem',minWidth:0,flex:1}}>
                  <span style={{flexShrink:0,background:isLatest?C.primary:C.light,color:isLatest?'white':C.muted,borderRadius:'0.4rem',padding:'0.12rem 0.5rem',fontSize:'0.68rem',fontWeight:'700'}}>{isLatest?'最新':`#${records.length-idx}`}</span>
                  <span style={{fontSize:'0.79rem',fontWeight:'700',color:C.ink,whiteSpace:'nowrap',flexShrink:0}}>{rec.date}</span>
                  <span style={{fontSize:'0.75rem',color:C.muted,overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{pieces.map(p=>p.name).filter(Boolean).join(' · ')||'—'}</span>
                </div>
                <div style={{display:'flex',alignItems:'center',gap:'0.4rem',flexShrink:0,marginLeft:'0.5rem'}}>
                  {isLatest && <span onClick={e=>{e.stopPropagation();onCarryOver(rec);}} style={{...btn,background:C.accentLight,color:C.accent,border:`1px solid ${C.accent}`,fontSize:'0.7rem',padding:'0.25rem 0.55rem',borderRadius:'0.55rem'}}><RotateCcw size={11}/>沿用</span>}
                  {isOpen?<ChevronUp size={14} color={C.muted}/>:<ChevronDown size={14} color={C.muted}/>}
                </div>
              </button>
              {isOpen && (
                <div style={{padding:'0.85rem 0.95rem',display:'flex',flexDirection:'column',gap:'0.65rem'}}>
                  <div>
                    <div style={{fontSize:'0.67rem',fontWeight:'700',color:C.muted,textTransform:'uppercase',letterSpacing:'0.05em',marginBottom:'0.3rem'}}>🎵 練習曲目</div>
                    <div style={{display:'flex',flexDirection:'column',gap:'0.22rem'}}>
                      {pieces.map((p,pi) => <div key={pi} style={{background:'white',border:`1px solid ${C.light}`,borderRadius:'0.5rem',padding:'0.32rem 0.65rem',display:'flex',alignItems:'baseline',gap:'0.35rem'}}><span style={{fontWeight:'700',fontSize:'0.79rem',color:C.ink}}>{p.name}</span>{p.focus&&<span style={{fontSize:'0.72rem',color:C.muted}}>— {p.focus}</span>}</div>)}
                    </div>
                  </div>
                  <div style={{display:'flex',gap:'0.7rem',flexWrap:'wrap'}}>
                    <div><div style={{fontSize:'0.67rem',fontWeight:'700',color:C.muted,textTransform:'uppercase',marginBottom:'0.18rem'}}>✨ 策略</div><span style={{background:C.light,color:C.ink,borderRadius:'0.45rem',padding:'0.18rem 0.6rem',fontSize:'0.77rem',fontWeight:'600'}}>{rec.strategy}</span></div>
                    {rec.dailyTime&&<div><div style={{fontSize:'0.67rem',fontWeight:'700',color:C.muted,textTransform:'uppercase',marginBottom:'0.18rem'}}>⏱ 時間</div><span style={{background:C.light,color:C.ink,borderRadius:'0.45rem',padding:'0.18rem 0.6rem',fontSize:'0.77rem',fontWeight:'600'}}>{rec.dailyTime}</span></div>}
                  </div>
                  {rec.note&&<div><div style={{fontSize:'0.67rem',fontWeight:'700',color:C.muted,textTransform:'uppercase',marginBottom:'0.18rem'}}>📝 叮嚀</div><div style={{background:C.accentLight,border:`1px solid ${C.accent}`,borderRadius:'0.55rem',padding:'0.42rem 0.65rem',fontSize:'0.79rem',color:'#7A4E2D',fontStyle:'italic',lineHeight:'1.5'}}>{rec.note}</div></div>}
                </div>
              )}
            </div>
          </div>
        );
      })}
    </div>
  );
}

/* ── Quarterly Report Modal ── */
function QuarterlyModal({ student, onClose, onGenerate, isGenerating, season }) {
  const records = student?.records || [];
  const allPieces = [];
  const seen = new Set();
  records.forEach(r => {
    const ps = Array.isArray(r.repertoireSnapshot) ? r.repertoireSnapshot : (r.pieces||'').split('、').filter(Boolean).map(p=>({name:p}));
    ps.forEach(p => { if(p.name && !seen.has(p.name)) { seen.add(p.name); allPieces.push(p.name); } });
  });
  const dateRange = records.length > 0 ? `${records[records.length-1]?.date||''} ～ ${records[0]?.date||''}` : '本季';

  const [completedPieces, setCompletedPieces] = useState(allPieces.join('、'));
  const [performances, setPerformances]       = useState('');
  const [familyFav, setFamilyFav]             = useState('');
  const [childFav, setChildFav]               = useState('');
  const [nextChallenge, setNextChallenge]     = useState('');
  const [highlights, setHighlights]           = useState('');
  const [overcame, setOvercame]               = useState('');
  const [teacherMsg, setTeacherMsg]           = useState('');

  return (
    <div style={{position:'fixed',inset:0,background:'rgba(30,58,61,0.6)',zIndex:1000,display:'flex',alignItems:'center',justifyContent:'center',padding:'1rem',backdropFilter:'blur(4px)'}}>
      <div style={{background:'white',borderRadius:'1.75rem',maxWidth:'620px',width:'100%',maxHeight:'92vh',overflowY:'auto',boxShadow:'0 24px 64px rgba(0,0,0,0.25)'}}>

        {/* Modal header */}
        <div style={{background:season.grad,padding:'1.4rem 1.6rem',borderRadius:'1.75rem 1.75rem 0 0',position:'relative'}}>
          <button onClick={onClose} style={{...btn,position:'absolute',top:'1rem',right:'1rem',background:'rgba(255,255,255,0.25)',color:'white',padding:'0.3rem 0.35rem',borderRadius:'0.6rem'}}>
            <X size={15}/>
          </button>
          <div style={{display:'flex',alignItems:'center',gap:'0.7rem',marginBottom:'0.4rem'}}>
            <div style={{background:'rgba(255,255,255,0.25)',borderRadius:'0.85rem',padding:'0.5rem',display:'flex'}}><Star size={20} color="white"/></div>
            <div>
              <h2 style={{margin:0,color:'white',fontSize:'1.05rem',fontWeight:'800'}}>一鍵匯出季報告</h2>
              <p style={{margin:0,color:'rgba(255,255,255,0.85)',fontSize:'0.75rem'}}>{student?.name} · {dateRange} · 共 {records.length} 週</p>
            </div>
          </div>
          <p style={{margin:'0.5rem 0 0',color:'rgba(255,255,255,0.9)',fontSize:'0.78rem',lineHeight:'1.5'}}>填入這一季的精彩回憶，讓 AI 為家長產出一份溫暖的學習成長報告 ✨</p>
        </div>

        <div style={{padding:'1.4rem 1.6rem',display:'flex',flexDirection:'column',gap:'1.1rem'}}>

          <SecTitle emoji="🎵" title="這一季的樂曲旅程"/>

          <Field label="✅ 本季已完成挑戰的樂曲" hint="已從課堂紀錄自動帶入，可自由修改">
            <textarea value={completedPieces} onChange={e=>setCompletedPieces(e.target.value)} style={{...inp,minHeight:'68px',resize:'none',lineHeight:'1.5'}} placeholder="例如：給愛麗絲、小星星變奏曲"/>
          </Field>

          <div style={{display:'grid',gridTemplateColumns:'1fr 1fr',gap:'0.7rem'}}>
            <Field label="👨‍👩‍👧 家人最喜歡的樂曲">
              <input style={inp} value={familyFav} onChange={e=>setFamilyFav(e.target.value)} placeholder="例如：給愛麗絲"/>
            </Field>
            <Field label="💖 孩子自己最喜歡的樂曲">
              <input style={inp} value={childFav} onChange={e=>setChildFav(e.target.value)} placeholder="例如：小星星變奏曲"/>
            </Field>
          </div>

          <Field label="🚀 下一季想挑戰的樂曲">
            <input style={inp} value={nextChallenge} onChange={e=>setNextChallenge(e.target.value)} placeholder="例如：月光奏鳴曲、卡農"/>
          </Field>

          <SecTitle emoji="🎤" title="表演紀錄"/>
          <Field label="孩子這季有沒有彈奏給大家聽？（演奏會、家庭聚會、比賽…）">
            <textarea value={performances} onChange={e=>setPerformances(e.target.value)} style={{...inp,minHeight:'60px',resize:'none',lineHeight:'1.5'}} placeholder="例如：在奶奶生日宴上彈了給愛麗絲 / 這季還沒有表演機會"/>
          </Field>

          <SecTitle emoji="✨" title="老師的關鍵字（AI 將潤飾成美麗的文字）"/>

          <Field label="🏆 本季閃耀亮點">
            <textarea value={highlights} onChange={e=>setHighlights(e.target.value)} style={{...inp,minHeight:'62px',resize:'none',lineHeight:'1.5'}} placeholder="例如：識譜速度變快很多、右手旋律線條更流暢、開始能感受音樂情緒"/>
          </Field>
          <Field label="💪 跨越的挑戰">
            <textarea value={overcame} onChange={e=>setOvercame(e.target.value)} style={{...inp,minHeight:'62px',resize:'none',lineHeight:'1.5'}} placeholder="例如：給愛麗絲開頭的跳音、左右手合奏的協調、切分拍的節奏"/>
          </Field>
          <Field label="💌 老師的期許與感謝">
            <textarea value={teacherMsg} onChange={e=>setTeacherMsg(e.target.value)} style={{...inp,minHeight:'68px',resize:'none',lineHeight:'1.5'}} placeholder="例如：感謝媽媽每天陪練、期許下一季完成一首古典小品"/>
          </Field>

          <button
            onClick={() => onGenerate({ completedPieces,performances,familyFav,childFav,nextChallenge,highlights,overcame,teacherMsg,dateRange,weekCount:records.length })}
            disabled={isGenerating}
            style={{width:'100%',padding:'0.95rem',borderRadius:'1rem',border:'none',cursor:'pointer',fontWeight:'700',fontSize:'0.93rem',display:'flex',alignItems:'center',justifyContent:'center',gap:'0.55rem',background:season.grad,color:'white',opacity:isGenerating?0.65:1}}
          >
            {isGenerating ? <><Loader2 size={18} style={{animation:'spin 1s linear infinite'}}/> 正在生成季報告…</> : <><Star size={18}/> 產生精美季報告</>}
          </button>
        </div>
      </div>
    </div>
  );
}

/* ── Quarterly Report Display ── */
function QuarterlyDisplay({ content, studentName, onClose, onPrint, onCopy, onLineCopy, copied, lineCopied, season }) {
  return (
    <div style={{marginTop:'1.5rem'}}>
      <div style={{background:season.grad,borderRadius:'1.5rem 1.5rem 0 0',padding:'1.05rem 1.4rem',display:'flex',alignItems:'center',justifyContent:'space-between',flexWrap:'wrap',gap:'0.45rem'}}>
        <div style={{display:'flex',alignItems:'center',gap:'0.55rem'}}>
          <Trophy size={18} color="white"/>
          <div>
            <div style={{color:'white',fontWeight:'800',fontSize:'0.92rem'}}>🌟 {studentName} 的季成長報告</div>
            <div style={{color:'rgba(255,255,255,0.8)',fontSize:'0.71rem'}}>點擊右側按鈕複製或列印</div>
          </div>
        </div>
        <div style={{display:'flex',gap:'0.3rem',flexWrap:'wrap'}}>
          <button onClick={onLineCopy} style={{...btn,background:'rgba(255,255,255,0.3)',color:'white',fontSize:'0.75rem',padding:'0.32rem 0.7rem',border:'1px solid rgba(255,255,255,0.5)',fontWeight:'700'}}>
            {lineCopied?<Check size={13}/>:<Sparkles size={13}/>} {lineCopied?'已複製':'複製 LINE 版'}
          </button>
          <button onClick={onCopy} style={{...btn,background:'rgba(255,255,255,0.2)',color:'white',fontSize:'0.75rem',padding:'0.32rem 0.7rem',border:'1px solid rgba(255,255,255,0.35)'}}>
            {copied?<Check size={13}/>:<Copy size={13}/>} {copied?'已複製':'複製 Markdown'}
          </button>
          <button onClick={onPrint} style={{...btn,background:'rgba(255,255,255,0.2)',color:'white',fontSize:'0.75rem',padding:'0.32rem 0.7rem',border:'1px solid rgba(255,255,255,0.35)'}}>
            <Printer size={13}/> 列印
          </button>
          <button onClick={onClose} style={{...btn,background:'rgba(255,255,255,0.2)',color:'white',fontSize:'0.75rem',padding:'0.32rem 0.7rem',border:'1px solid rgba(255,255,255,0.35)'}}>
            <X size={13}/> 關閉
          </button>
        </div>
      </div>
      <div style={{background:season.bg,border:`1.5px solid ${season.primary}`,borderTop:'none',borderRadius:'0 0 1.5rem 1.5rem',padding:'1.85rem 2.1rem',boxShadow:`0 8px 32px rgba(0,0,0,0.07)`}}>
        <div style={{borderLeft:`3px solid ${season.primary}`,paddingLeft:'1rem',marginBottom:'1rem',display:'flex',alignItems:'center',gap:'0.5rem'}}><span style={{fontSize:'1.2rem'}}>{season.emoji}</span><span style={{fontSize:'0.78rem',fontWeight:'700',color:season.muted}}>{season.label}報告 · {season.months} · {season.desc}</span></div>
        <MD content={content}/>
      </div>
    </div>
  );
}

/* ══════════════════════════════════════════
   Main App
══════════════════════════════════════════ */
export default function App() {
  const [dailyTime, setDailyTime]             = useState('30 分鐘');
  const [customTime, setCustomTime]           = useState('');
  const [studentName, setStudentName]         = useState('');
  const [studentStage, setStudentStage]       = useState('學習第一年 (約略為教本第一級)');
  const [teacherName, setTeacherName]         = useState('');
  const [parentBackground, setParentBackground] = useState('完全不懂音樂');
  const [repertoire, setRepertoire]           = useState([{name:'',focus:''}]);
  const [includeRitual, setIncludeRitual]     = useState(true);
  const [selectedRituals, setSelectedRituals] = useState(['洗洗手','準備樂譜']);
  const [customRitual, setCustomRitual]       = useState('');
  const [magicStrategy, setMagicStrategy]     = useState('拼圖練習法');
  const [customStrategy, setCustomStrategy]   = useState('');
  const [teacherNote, setTeacherNote]         = useState('');
  const [lessonDate, setLessonDate]           = useState('');
  const [nextLessonDate, setNextLessonDate]   = useState('');
  const [upcomingEvent, setUpcomingEvent]     = useState('');
  const [closingRemark, setClosingRemark]     = useState('讓我們一起努力吧！');
  const [generatedPlan, setGeneratedPlan]     = useState(null);
  const [isLoading, setIsLoading]             = useState(false);
  const [isCopied, setIsCopied]               = useState(false);
  const [isLineCopied, setIsLineCopied]       = useState(false);
  const [isEditing, setIsEditing]             = useState(false);
  const [editedPlan, setEditedPlan]           = useState('');
  const [students, setStudents]               = useState([]);
  const [selectedStudentId, setSelectedStudentId] = useState('');
  const [showTimeline, setShowTimeline]       = useState(false);
  const [carryFlash, setCarryFlash]           = useState(false);
  const [showNewInput, setShowNewInput]       = useState(false);
  const [newName, setNewName]                 = useState('');
  // Quarterly report
  const [season]                              = useState(() => SEASONS[getSeason()]);
  const [showQModal, setShowQModal]           = useState(false);
  const [quarterlyReport, setQuarterlyReport] = useState(null);
  const [isGenQ, setIsGenQ]                   = useState(false);
  const [qCopied, setQCopied]                 = useState(false);
  const [qLineCopied, setQLineCopied]         = useState(false);
  const [importError, setImportError]         = useState('');
  const [importSuccess, setImportSuccess]     = useState('');

  const timeOpts = ['10 分鐘','20 分鐘','30 分鐘','45 分鐘','60 分鐘','自訂'];
  const stratOpts = [
    {id:'拼圖練習法',desc:'拆解樂句，一片片拼起來'},
    {id:'樂高積木法',desc:'先練熟一小塊，再組裝'},
    {id:'倒帶練習法',desc:'從最後一行往前練'},
    {id:'5分鐘挑戰', desc:'短時間全神貫注攻克難關'},
    {id:'自訂策略',  desc:'輸入您專屬的練習魔法'},
  ];
  const ritualOpts = ['洗洗手','上洗手間','準備水瓶','調整椅子','檢查燈光','準備樂譜','請聽眾就位'];
  const bgOpts     = ['完全不懂音樂','略懂','本身也會彈'];

  const selStudent = students.find(s => s.id === selectedStudentId);
  const hasRecs    = selStudent?.records?.length > 0;

  /* ── carry over ── */
  const handleCarryOver = (rec) => {
    if (Array.isArray(rec.repertoireSnapshot) && rec.repertoireSnapshot.length > 0) {
      setRepertoire(rec.repertoireSnapshot.map(p => ({name:p.name,focus:''})));
    } else if (rec.pieces) {
      setRepertoire(rec.pieces.split('、').filter(Boolean).map(p => ({name:p,focus:''})));
    }
    const knownIds = stratOpts.map(s => s.id);
    if (rec.strategy) {
      if (knownIds.includes(rec.strategy)) setMagicStrategy(rec.strategy);
      else { setMagicStrategy('自訂策略'); setCustomStrategy(rec.strategy); }
    }
    if (rec.dailyTime) {
      const known = timeOpts.filter(t => t !== '自訂');
      if (known.includes(rec.dailyTime)) setDailyTime(rec.dailyTime);
      else { setDailyTime('自訂'); setCustomTime(rec.dailyTime); }
    }
    setTeacherNote('');
    setShowTimeline(false);
    setCarryFlash(true);
    setTimeout(() => setCarryFlash(false), 2200);
  };

  /* ── student CRUD ── */
  const handleSave = () => {
    if (!studentName.trim()) { alert('請輸入學生姓名'); return; }
    const existing = students.find(s => s.id === selectedStudentId);
    const profile  = { id: selectedStudentId || Date.now().toString(), name:studentName, stage:studentStage, teacherName, parentBackground, closingRemark, records: existing?.records || [] };
    let updated;
    if (selectedStudentId) updated = students.map(s => s.id===selectedStudentId ? profile : s);
    else { updated = [...students, profile]; setSelectedStudentId(profile.id); }
    setStudents(updated);
    alert('檔案已儲存（本次工作階段有效）');
  };
  const handleDelete = (id, e) => {
    e.stopPropagation();
    if (confirm('確定要刪除這位學生的檔案嗎？')) {
      setStudents(prev => prev.filter(s => s.id !== id));
      if (selectedStudentId === id) { setSelectedStudentId(''); setShowTimeline(false); }
    }
  };
  const handleSelect = (id) => {
    const s = students.find(st => st.id === id);
    if (!s) return;
    setSelectedStudentId(s.id);
    setStudentName(s.name); setStudentStage(s.stage);
    setTeacherName(s.teacherName); setParentBackground(s.parentBackground);
    setClosingRemark(s.closingRemark);
    setShowTimeline(false);
  };
  const handleConfirmNew = () => {
    const name = newName.trim();
    if (!name) { alert('請輸入學生姓名'); return; }
    const profile = { id:Date.now().toString(), name, stage:studentStage, teacherName, parentBackground, closingRemark, records:[] };
    setStudents(prev => [...prev, profile]);
    setSelectedStudentId(profile.id);
    setStudentName(profile.name);
    setShowNewInput(false); setNewName('');
  };

  /* ── repertoire ── */
  const addPiece    = () => { if (repertoire.length < 8) setRepertoire([...repertoire,{name:'',focus:''}]); };
  const removePiece = (i) => { const n=repertoire.filter((_,j)=>j!==i); setRepertoire(n.length?n:[{name:'',focus:''}]); };
  const changePiece = (i,f,v) => { const n=[...repertoire]; n[i]={...n[i],[f]:v}; setRepertoire(n); };

  /* ── generate weekly plan ── */
  const generatePlan = async () => {
    setIsLoading(true);
    try {
      const finalTime = dailyTime==='自訂' ? (customTime||'自訂時間') : dailyTime;
      const finalStrat = magicStrategy==='自訂策略' ? (customStrategy||'專屬魔法策略') : magicStrategy;
      const piecesText = repertoire.filter(p=>p.name.trim()).map(p=>`${p.name}${p.focus?` (本週重點：${p.focus})`:''}`).join('、');
      const allRit = [...selectedRituals, ...(customRitual.trim()?[customRitual.trim()]:[])];
      const ritText = allRit.join('、');
      const prompt = `你是一位親切、幽默且充滿智慧的鋼琴老師（參考《不只是陪練》的教學理念）。
請根據以下資訊，產生一份「每週練琴規劃幫手」內容：
- 學生姓名：${studentName||'孩子'}
- 學習旅程階段：${studentStage}
- 家長音樂背景：${parentBackground}
- 老師姓名：${teacherName||'老師'}
- 結尾語：${closingRemark}
- 本週上課日期：${lessonDate||'未填寫'}
- 下次上課日期：${nextLessonDate||'未填寫'}
- 近期演出或考試：${upcomingEvent||'無'}
- 每天可以練習的時間：${finalTime}
- 練習曲目：${piecesText}
- 本週魔法策略：${finalStrat}
- 老師的特別叮嚀關鍵字：${teacherNote||'無'}
- 練琴儀式內容：${includeRitual?ritText:'無'}

請注意：
1. 語氣溫暖白話，像老朋友分享心法。稱呼家長為「親愛的 ${studentName||'孩子'} 音樂領航員」。
2. 第一句話包含：「很高興我們又要在音樂的航程中攜手並進了。」
3. 日期標示：📅 本週練習區間：${lessonDate} ~ ${nextLessonDate}
4. 根據學習階段與家長背景調整深度。若有演出/考試，強調舞台感。
5. 若有儀式感，加入「準備好心情」清單。
6. 每日練習流程用列表+Emoji，不用表格。
7. 魔法策略一句話說明。👂 家長聽覺小觀察。
8. 老師悄悄話用三明治法（稱讚→建議→鼓勵）。
9. 署名：${closingRemark} ${teacherName||'老師'}
10. 使用繁體中文，Markdown格式。`;
      const resp = await fetch('https://api.anthropic.com/v1/messages', {
        method:'POST', headers:{'Content-Type':'application/json'},
        body: JSON.stringify({model:'claude-sonnet-4-20250514',max_tokens:1000,messages:[{role:'user',content:prompt}]})
      });
      const data = await resp.json();
      const text = data.content?.[0]?.text || '抱歉，產生計畫時發生錯誤。';
      setGeneratedPlan(text); setEditedPlan(text); setIsEditing(false);
      if (selectedStudentId) {
        const rec = { id:Date.now().toString(), date:lessonDate||new Date().toLocaleDateString('zh-TW'), pieces:repertoire.filter(p=>p.name.trim()).map(p=>p.name).join('、'), repertoireSnapshot:repertoire.filter(p=>p.name.trim()), note:teacherNote, strategy:finalStrat, dailyTime:finalTime };
        setStudents(prev => prev.map(s => s.id===selectedStudentId ? {...s, records:[rec,...(s.records||[])].slice(0,12)} : s));
      }
    } catch(err) { console.error(err); setGeneratedPlan('產生計畫時發生錯誤，請稍後再試。'); }
    finally { setIsLoading(false); }
  };

  /* ── generate quarterly report ── */
  const generateQuarterly = async (form) => {
    setIsGenQ(true);
    try {
      const { completedPieces, performances, familyFav, childFav, nextChallenge, highlights, overcame, teacherMsg, dateRange, weekCount } = form;
      const prompt = `你是一位充滿溫暖與文學感的鋼琴老師，正在為學生撰寫一份「季成長報告」，要讓家長讀完後深深感受到孩子這三個月的成長。

學生資訊：
- 學生姓名：${selStudent?.name||'孩子'}
- 老師姓名：${teacherName||'老師'}
- 學習階段：${studentStage}
- 報告期間：${dateRange}（共 ${weekCount} 週）

本季樂曲旅程：
- 已完成挑戰的樂曲：${completedPieces}
- 家人最喜歡的樂曲：${familyFav||'未填寫'}
- 孩子自己最喜歡的樂曲：${childFav||'未填寫'}
- 下季想挑戰的樂曲：${nextChallenge||'未填寫'}
- 表演紀錄：${performances||'這季尚未有正式表演，但老師鼓勵孩子多彈奏給家人聽'}

老師提供的關鍵字：
- 本季閃耀亮點：${highlights}
- 跨越的挑戰：${overcame}
- 老師的期許與感謝：${teacherMsg}

請用 Markdown 格式撰寫一份精美季成長報告，語氣溫暖感人，像一封珍貴的信。包含以下區塊：
1. 詩意的開場白（2-3句，讓家長感受時間的流逝與孩子成長）
2. 🎵 這一季的樂曲足跡（溫暖描述完成曲目，提及家人和孩子最愛，以及下季期待）
3. 🎤 舞台時刻或音樂分享（根據表演紀錄，若有則描述精彩瞬間；若無則鼓勵創造機會）
4. 🏆 本季閃耀亮點（具體感人，讓家長真實感受進步）
5. 💪 跨越的挑戰（強調孩子韌性，讓小勝利變得珍貴）
6. 💌 老師的期許與感謝（三明治法：感謝家長→下季期許→溫暖祝福）
7. 署名：結尾只需寫「${closingRemark} ${teacherName||'老師'}」，語氣溫暖自然，不要加「敬筆」「謹啟」「敬上」等正式書信用語。

注意：
- 使用繁體中文，語氣像珍貴的信，溫暖親切，避免空洞套話
- 不使用 Markdown 表格，只用文字、列表、分隔線（---）
- Emoji 只放在段落標題前，內文少用，保持閱讀舒適
- 整體適合直接複製貼到 LINE 傳給家長`;

      const resp = await fetch('https://api.anthropic.com/v1/messages', {
        method:'POST', headers:{'Content-Type':'application/json'},
        body: JSON.stringify({model:'claude-sonnet-4-20250514',max_tokens:1000,messages:[{role:'user',content:prompt}]})
      });
      const data = await resp.json();
      const text = data.content?.[0]?.text || '抱歉，產生報告時發生錯誤。';
      setQuarterlyReport(text);
      setShowQModal(false);
    } catch(err) { console.error(err); alert('產生報告時發生錯誤，請稍後再試。'); }
    finally { setIsGenQ(false); }
  };

  /* 萬用複製函式：優先用 clipboard API，失敗則 fallback 到 textarea+execCommand */
  const copyText = (text, setFlag) => {
    const done = () => { setFlag(true); setTimeout(() => setFlag(false), 2000); };
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(text).then(done).catch(() => fallbackCopy(text, done));
    } else {
      fallbackCopy(text, done);
    }
  };
  const fallbackCopy = (text, done) => {
    const ta = document.createElement('textarea');
    ta.value = text;
    ta.style.cssText = 'position:fixed;top:-9999px;left:-9999px;opacity:0;';
    document.body.appendChild(ta);
    ta.focus(); ta.select();
    try { document.execCommand('copy'); done(); } catch(e) { alert('複製失敗，請手動選取文字後複製。'); }
    document.body.removeChild(ta);
  };

  const handleCopy = () => { if (editedPlan) copyText(editedPlan, setIsCopied); };
  const toLineText = (md) => md
    .replace(/#{1,6}\s?/g, '')
    .replace(/\*\*(.*?)\*\*/g, '$1')
    .replace(/\*(.*?)\*/g, '$1')
    .replace(/^\s*[-*+]\s+/gm, '• ')
    .replace(/^---+$/gm, '—————————————')
    .replace(/\n{3,}/g, '\n\n')
    .trim();

  const handleLineCopy = () => {
    if (editedPlan) copyText(toLineText(editedPlan), setIsLineCopied);
  };
  const handleQCopy     = () => { if (quarterlyReport) copyText(quarterlyReport, setQCopied); };
  const handleQLineCopy = () => { if (quarterlyReport) copyText(toLineText(quarterlyReport), setQLineCopied); };



  /* ── Import Excel ── */
  const handleImportXLSX = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setImportError(''); setImportSuccess('');
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const wb = XLSX.read(evt.target.result, { type: 'array' });

        // 優先讀「課堂紀錄」工作表
        const recSheet = wb.Sheets['課堂紀錄'];
        if (!recSheet) {
          setImportError('找不到「課堂紀錄」工作表，請確認是由本 APP 匯出的 Excel 檔。');
          return;
        }
        const rows = XLSX.utils.sheet_to_json(recSheet, { header: 1 });
        if (rows.length < 2) {
          setImportError('課堂紀錄工作表內沒有資料。');
          return;
        }

        // rows[0] = header, rows[1+] = data
        // 欄位順序：學生姓名,學習階段,家長背景,上課日期,練習曲目,魔法策略,每日時間,老師叮嚀關鍵字
        const studentMap = {};
        for (let i = 1; i < rows.length; i++) {
          const r = rows[i];
          const name = String(r[0]||'').trim();
          if (!name || name === '（尚無紀錄）') continue;
          if (!studentMap[name]) {
            studentMap[name] = {
              id: Date.now().toString() + '_' + Math.random().toString(36).slice(2,7),
              name,
              stage:           String(r[1]||''),
              teacherName:     '',
              parentBackground: String(r[2]||'完全不懂音樂'),
              closingRemark:   '讓我們一起努力吧！',
              records: [],
            };
          }
          const date = String(r[3]||'').trim();
          if (date && date !== '（尚無課堂紀錄）') {
            studentMap[name].records.push({
              id:    Date.now().toString() + '_' + i,
              date,
              pieces:             String(r[4]||''),
              repertoireSnapshot: String(r[4]||'').split('、').filter(Boolean).map(p=>({name:p,focus:''})),
              strategy:           String(r[5]||''),
              dailyTime:          String(r[6]||''),
              note:               String(r[7]||''),
            });
          }
        }

        // 讀「學生總覽」補充 teacherName / closingRemark
        const sumSheet = wb.Sheets['學生總覽'];
        if (sumSheet) {
          const sumRows = XLSX.utils.sheet_to_json(sumSheet, { header: 1 });
          // header at row index 3: 學生姓名,學習階段,家長背景,結尾語,...
          for (let i = 4; i < sumRows.length; i++) {
            const sr = sumRows[i];
            const n = String(sr[0]||'').trim();
            if (studentMap[n]) {
              studentMap[n].closingRemark = String(sr[3]||'讓我們一起努力吧！');
            }
          }
        }

        const imported = Object.values(studentMap);
        if (imported.length === 0) {
          setImportError('Excel 內沒有找到有效的學生資料，請確認格式正確。');
          return;
        }

        // Merge: keep existing students not in file, add/overwrite from file
        setStudents(prev => {
          const merged = [...prev];
          imported.forEach(imp => {
            const idx = merged.findIndex(s => s.name === imp.name);
            if (idx >= 0) merged[idx] = { ...merged[idx], ...imp, records: imp.records };
            else merged.push(imp);
          });
          return merged;
        });
        setImportSuccess(`✅ 成功匯入 ${imported.length} 位學生，共 ${imported.reduce((a,s)=>a+s.records.length,0)} 筆課堂紀錄！`);
        setTimeout(() => setImportSuccess(''), 5000);
      } catch(err) {
        console.error(err);
        setImportError('讀取 Excel 時發生錯誤，請確認檔案格式正確。');
      }
      e.target.value = ''; // reset input
    };
    reader.readAsArrayBuffer(file);
  };

  /* ── Data Export ── */
  const handleExportData = () => {
    const payload = {
      exportedAt: new Date().toLocaleString('zh-TW'),
      appVersion: '不只是陪練 v3',
      students: students.map(s => ({
        name: s.name,
        stage: s.stage,
        teacherName: s.teacherName,
        parentBackground: s.parentBackground,
        closingRemark: s.closingRemark,
        totalRecords: s.records?.length || 0,
        records: (s.records||[]).map(r => ({
          date: r.date,
          pieces: r.pieces,
          strategy: r.strategy,
          dailyTime: r.dailyTime,
          teacherNote: r.note,
          repertoireSnapshot: r.repertoireSnapshot,
        })),
      })),
    };
    const json = JSON.stringify(payload, null, 2);
    const blob = new Blob([json], {type: 'application/json'});
    const url  = URL.createObjectURL(blob);
    const a    = document.createElement('a');
    a.href = url;
    a.download = `不只是陪練_學生資料_${new Date().toLocaleDateString('zh-TW').replace(/\//g,'-')}.json`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const handleExportXLSX = () => {
    const wb = XLSX.utils.book_new();
    const today = new Date().toLocaleDateString('zh-TW');

    /* ── 工作表1：總覽 ── */
    const summaryData = [
      ['不只是陪練 — 學生資料匯出'],
      [`匯出時間：${today}　共 ${students.length} 位學生`],
      [],
      ['學生姓名','學習階段','家長背景','結尾語','課堂紀錄筆數','最近上課日'],
    ];
    students.forEach(s => {
      const lastDate = s.records?.[0]?.date || '—';
      summaryData.push([s.name, s.stage, s.parentBackground, s.closingRemark, s.records?.length||0, lastDate]);
    });
    const ws1 = XLSX.utils.aoa_to_sheet(summaryData);
    ws1['!cols'] = [{wch:14},{wch:30},{wch:14},{wch:18},{wch:12},{wch:14}];
    ws1['!merges'] = [{s:{r:0,c:0},e:{r:0,c:5}}];
    XLSX.utils.book_append_sheet(wb, ws1, '學生總覽');

    /* ── 工作表2：完整課堂紀錄 ── */
    const recData = [['學生姓名','學習階段','家長背景','上課日期','練習曲目','魔法策略','每日時間','老師叮嚀關鍵字']];
    students.forEach(s => {
      if (!s.records?.length) {
        recData.push([s.name, s.stage, s.parentBackground, '（尚無紀錄）','','','','']);
      } else {
        s.records.forEach(r => {
          recData.push([s.name, s.stage, s.parentBackground, r.date||'', r.pieces||'', r.strategy||'', r.dailyTime||'', r.note||'']);
        });
      }
    });
    const ws2 = XLSX.utils.aoa_to_sheet(recData);
    ws2['!cols'] = [{wch:12},{wch:26},{wch:12},{wch:13},{wch:36},{wch:14},{wch:10},{wch:30}];
    XLSX.utils.book_append_sheet(wb, ws2, '課堂紀錄');

    /* ── 工作表3：每位學生各一子表 ── */
    students.forEach(s => {
      const sheetData = [
        [`${s.name} — 學習歷程`],
        [`階段：${s.stage}　家長背景：${s.parentBackground}`],
        [],
        ['上課日期','練習曲目','魔法策略','每日時間','老師叮嚀'],
      ];
      (s.records||[]).forEach(r => {
        sheetData.push([r.date||'', r.pieces||'', r.strategy||'', r.dailyTime||'', r.note||'']);
      });
      if (!s.records?.length) sheetData.push(['（尚無課堂紀錄）','','','','']);
      const ws = XLSX.utils.aoa_to_sheet(sheetData);
      ws['!cols'] = [{wch:13},{wch:36},{wch:14},{wch:10},{wch:30}];
      ws['!merges'] = [{s:{r:0,c:0},e:{r:0,c:4}},{s:{r:1,c:0},e:{r:1,c:4}}];
      // Safe sheet name: max 31 chars, no special chars
      const sheetName = s.name.replace(/[\/\\?\*\[\]]/g,'').slice(0,31) || 'Student';
      XLSX.utils.book_append_sheet(wb, ws, sheetName);
    });

    XLSX.writeFile(wb, `不只是陪練_${today.replace(/\//g,'-')}.xlsx`);
  };

  /* ═══════════ RENDER ═══════════ */
  return (
    <div style={{minHeight:'100vh',background:C.bg,color:C.text,fontFamily:"'Noto Sans TC','PingFang TC',sans-serif"}}>
      <div style={{maxWidth:'780px',margin:'0 auto',padding:'2.5rem 1.25rem'}}>

        {/* Header */}
        <header style={{display:'flex',alignItems:'center',gap:'1rem',marginBottom:'2rem'}}>
          <div style={{width:'50px',height:'50px',background:C.light,borderRadius:'1.2rem',display:'flex',alignItems:'center',justifyContent:'center',color:C.primary,border:'1px solid #A8D3D8',flexShrink:0}}><Music size={24}/></div>
          <div>
            <h1 style={{fontSize:'1.15rem',fontWeight:'800',color:C.ink,margin:0}}>不只是陪練 — 給家長的每週練琴小幫手</h1>
            <p style={{fontSize:'0.76rem',color:C.muted,margin:'0.12rem 0 0',fontWeight:'500'}}>為每個家庭，準備一份有溫度的練習指引</p>
          </div>
        </header>

        <div style={{marginBottom:'1.6rem'}}>
          <h2 style={{fontSize:'1.75rem',fontWeight:'800',color:C.ink,margin:'0 0 0.45rem'}}>建立練習計劃</h2>
          <p style={{color:'#3D666A',lineHeight:'1.7',maxWidth:'560px',margin:0,fontSize:'0.88rem'}}>親愛的老師，每次上完課，家長最需要的不是叮嚀清單，而是一個真正懂他們的陪伴夥伴。</p>
        </div>

        {/* ══ Student Card ══ */}
        <Card style={{marginBottom:'1.1rem'}}>
          <div style={{background:C.light,padding:'0.9rem 1.3rem',display:'flex',alignItems:'center',justifyContent:'space-between',borderRadius:'1.5rem 1.5rem 0 0',flexWrap:'wrap',gap:'0.4rem'}}>
            <h3 style={{margin:0,fontWeight:'700',color:C.ink,display:'flex',alignItems:'center',gap:'0.4rem',fontSize:'0.9rem'}}><Users size={16} color={C.primary}/> 學生檔案管理</h3>
            <button onClick={()=>{setShowNewInput(true);setNewName('');}} style={{...btn,background:'white',color:C.primary,fontSize:'0.77rem',padding:'0.32rem 0.7rem'}}><UserPlus size={13}/> 新增學生</button>
          </div>

          <div style={{padding:'1rem 1.3rem'}}>
            {/* Inline new student input */}
            {showNewInput && (
              <div style={{display:'flex',gap:'0.5rem',alignItems:'center',marginBottom:'0.7rem',background:C.accentLight,border:`1.5px solid ${C.accent}`,borderRadius:'0.8rem',padding:'0.65rem 0.85rem'}}>
                <UserPlus size={14} color={C.accent} style={{flexShrink:0}}/>
                <input
                  autoFocus
                  style={{...inp,flex:1,borderColor:C.accent,fontSize:'0.83rem'}}
                  value={newName}
                  onChange={e=>setNewName(e.target.value)}
                  onKeyDown={e=>{if(e.key==='Enter')handleConfirmNew();if(e.key==='Escape')setShowNewInput(false);}}
                  placeholder="輸入學生姓名，按 Enter 確認"
                />
                <button onClick={handleConfirmNew} style={{...btn,background:C.accent,color:'white',fontSize:'0.79rem',padding:'0.36rem 0.8rem',flexShrink:0}}>確認新增</button>
                <button onClick={()=>setShowNewInput(false)} style={{...btn,background:'white',color:C.muted,border:`1px solid ${C.light}`,fontSize:'0.79rem',padding:'0.36rem 0.6rem',flexShrink:0}}>取消</button>
              </div>
            )}

            {students.length === 0 && !showNewInput ? (
              <p style={{textAlign:'center',color:C.muted,fontStyle:'italic',fontSize:'0.81rem',padding:'0.4rem 0'}}>點擊「新增學生」開始建立學生檔案。</p>
            ) : students.length > 0 ? (
              <div style={{display:'flex',flexWrap:'wrap',gap:'0.42rem'}}>
                {students.map(s => (
                  <button key={s.id} onClick={()=>handleSelect(s.id)} style={{...btn,background:selectedStudentId===s.id?C.primary:'white',color:selectedStudentId===s.id?'white':C.text,border:selectedStudentId===s.id?'none':`1px solid ${C.light}`,padding:'0.38rem 0.8rem',fontSize:'0.81rem'}}>
                    {s.name}
                    <span onClick={e=>handleDelete(s.id,e)} style={{marginLeft:'0.08rem',opacity:0.6,cursor:'pointer',display:'flex'}}><UserMinus size={12}/></span>
                  </button>
                ))}
              </div>
            ) : null}

            {/* Action buttons */}
            {hasRecs && (
              <div style={{marginTop:'0.8rem',display:'flex',alignItems:'center',gap:'0.45rem',flexWrap:'wrap'}}>
                <button onClick={()=>setShowTimeline(v=>!v)} style={{...btn,background:showTimeline?C.ink:'white',color:showTimeline?'white':C.text,border:showTimeline?'none':`1px solid ${C.light}`,fontSize:'0.77rem',padding:'0.35rem 0.8rem'}}>
                  <List size={13}/>
                  {showTimeline?'收起歷程時間軸':'查看歷程時間軸'}
                  <span style={{background:showTimeline?'rgba(255,255,255,0.2)':C.light,color:showTimeline?'white':C.muted,borderRadius:'0.35rem',padding:'0.03rem 0.4rem',fontSize:'0.66rem',fontWeight:'700'}}>{selStudent?.records?.length}</span>
                </button>
                <button onClick={()=>handleCarryOver(selStudent.records[0])} style={{...btn,background:C.accentLight,color:C.accent,border:`1px solid ${C.accent}`,fontSize:'0.77rem',padding:'0.35rem 0.8rem'}}>
                  <RotateCcw size={13}/> 沿用上週設定
                </button>
                {/* ★ Quarterly Report Button */}
                <button onClick={()=>{setQuarterlyReport(null);setShowQModal(true);}} style={{...btn,background:season.grad,color:'white',fontSize:'0.77rem',padding:'0.35rem 0.9rem',boxShadow:`0 2px 10px rgba(0,0,0,0.15)`}}>
                  <Star size={13}/>
                  一鍵匯出季報告
                  {selStudent?.records?.length >= 12 && <span style={{background:'rgba(255,255,255,0.28)',borderRadius:'0.3rem',padding:'0.02rem 0.38rem',fontSize:'0.63rem',fontWeight:'800',marginLeft:'0.1rem'}}>12週✓</span>}
                </button>
              </div>
            )}

            {/* Timeline panel */}
            {showTimeline && hasRecs && (
              <div style={{marginTop:'1rem',borderTop:`1px solid ${C.light}`,paddingTop:'1rem'}}>
                <div style={{display:'flex',alignItems:'center',gap:'0.4rem',marginBottom:'0.9rem'}}>
                  <List size={14} color={C.primary}/>
                  <span style={{fontSize:'0.81rem',fontWeight:'700',color:C.ink}}>{selStudent.name} 的學習歷程</span>
                  <span style={{fontSize:'0.69rem',color:C.muted}}>最近 12 週 · 點擊查看詳情</span>
                </div>
                <Timeline records={selStudent.records} onCarryOver={handleCarryOver}/>
              </div>
            )}
          </div>
        </Card>

        {/* Carry-over flash */}
        {carryFlash && (
          <div style={{background:C.accentLight,border:`1.5px solid ${C.accent}`,borderRadius:'0.85rem',padding:'0.6rem 1rem',marginBottom:'0.9rem',display:'flex',alignItems:'center',gap:'0.5rem'}}>
            <ArrowRight size={16} color={C.accent}/>
            <span style={{fontSize:'0.82rem',fontWeight:'600',color:'#7A4E2D'}}>✅ 已帶入上週曲目與設定！請填入本週老師叮嚀後產生新計畫。</span>
          </div>
        )}

        {/* ══ Input Form ══ */}
        <Card style={{marginBottom:'1.1rem'}}>
          <div style={{background:C.primary,color:'white',padding:'1.2rem 1.6rem',borderRadius:'1.5rem 1.5rem 0 0',display:'flex',alignItems:'center',justifyContent:'space-between',flexWrap:'wrap',gap:'0.6rem'}}>
            <div>
              <h3 style={{margin:0,fontWeight:'700',fontSize:'0.95rem',display:'flex',alignItems:'center',gap:'0.45rem'}}><BookOpen size={17}/> 老師的教學筆記</h3>
              <p style={{margin:'0.15rem 0 0',fontSize:'0.75rem',opacity:0.85}}>把這週課堂上的觀察，轉化成家長聽得懂的語言</p>
            </div>
            <button onClick={handleSave} style={{...btn,background:'white',color:C.primary,fontWeight:'700',padding:'0.48rem 0.95rem',fontSize:'0.8rem'}}><Save size={14}/> 儲存檔案</button>
          </div>

          <div style={{padding:'1.5rem',display:'flex',flexDirection:'column',gap:'1.25rem'}}>

            {/* Names */}
            <div style={{display:'grid',gridTemplateColumns:'1fr 1fr',gap:'0.75rem'}}>
              <Field label="學生姓名"><input style={inp} value={studentName} onChange={e=>setStudentName(e.target.value)} placeholder="例如：小明"/></Field>
              <Field label="老師姓名"><input style={inp} value={teacherName} onChange={e=>setTeacherName(e.target.value)} placeholder="例如：謝老師"/></Field>
              <Field label="學習旅程階段">
                <select style={{...inp,appearance:'none'}} value={studentStage} onChange={e=>setStudentStage(e.target.value)}>
                  {['啟蒙期 (認音、聽音、讀譜、打節奏)','學習第一年 (約略為教本第一級)','學習第二年','學習第三年','學習第四年','中級程度','學習第五年','學習第六年','學習第七年','進階程度','學習第八年～以上'].map(v=><option key={v} value={v}>{v}</option>)}
                </select>
              </Field>
              <Field label="家長音樂背景">
                <select style={{...inp,appearance:'none'}} value={parentBackground} onChange={e=>setParentBackground(e.target.value)}>
                  {bgOpts.map(v=><option key={v} value={v}>{v}</option>)}
                </select>
              </Field>
            </div>

            {/* Dates */}
            <div style={{display:'grid',gridTemplateColumns:'1fr 1fr 1fr',gap:'0.75rem'}}>
              <Field label="📅 本週上課日期"><input type="date" style={inp} value={lessonDate} onChange={e=>setLessonDate(e.target.value)}/></Field>
              <Field label="📅 下次上課日期"><input type="date" style={inp} value={nextLessonDate} onChange={e=>setNextLessonDate(e.target.value)}/></Field>
              <Field label="✨ 結尾署名語"><input style={inp} value={closingRemark} onChange={e=>setClosingRemark(e.target.value)} placeholder="讓我們一起努力吧！"/></Field>
            </div>

            {/* Event */}
            <div style={{background:C.bg,border:`1px solid ${C.light}`,borderRadius:'0.8rem',padding:'0.95rem'}}>
              <Field label="✨ 近期是否有演出或考試？" hint="* 若填寫此欄位，AI 將強調「完整彈奏」與「舞台表現」。">
                <input style={inp} value={upcomingEvent} onChange={e=>setUpcomingEvent(e.target.value)} placeholder="例如：12/25 鋼琴檢定、1/10 音樂會 (若無則留空)"/>
              </Field>
            </div>

            {/* Time */}
            <div>
              <label style={{display:'flex',alignItems:'center',gap:'0.38rem',fontSize:'0.8rem',fontWeight:'700',color:C.text,marginBottom:'0.5rem'}}><Clock size={13} color={C.primary}/> 每天可以練習的時間</label>
              <div style={{display:'flex',flexWrap:'wrap',gap:'0.38rem'}}>
                {timeOpts.map(t=><button key={t} onClick={()=>setDailyTime(t)} style={{...btn,background:dailyTime===t?C.primary:'white',color:dailyTime===t?'white':C.text,border:dailyTime===t?'none':`1px solid ${C.light}`,padding:'0.38rem 0.9rem',fontSize:'0.8rem'}}>{t}</button>)}
              </div>
              {dailyTime==='自訂'&&<input style={{...inp,marginTop:'0.5rem'}} value={customTime} onChange={e=>setCustomTime(e.target.value)} placeholder="例如：90 分鐘"/>}
            </div>

            {/* Repertoire */}
            <div style={{background:carryFlash?'#FFF5EE':C.bg,border:`1.5px solid ${carryFlash?C.accent:C.light}`,borderRadius:'0.8rem',padding:'0.95rem',transition:'background 0.6s,border-color 0.6s'}}>
              <div style={{display:'flex',alignItems:'center',justifyContent:'space-between',marginBottom:'0.65rem',flexWrap:'wrap',gap:'0.3rem'}}>
                <label style={{display:'flex',alignItems:'center',gap:'0.38rem',fontSize:'0.8rem',fontWeight:'700',color:C.text}}><Music size={13} color={C.primary}/> 練習曲目 <span style={{color:C.muted,fontWeight:'400',fontSize:'0.76rem'}}>(最多 8 首)</span></label>
                {hasRecs && <button onClick={()=>handleCarryOver(selStudent.records[0])} style={{...btn,background:C.accentLight,color:C.accent,border:`1px solid ${C.accent}`,fontSize:'0.71rem',padding:'0.25rem 0.6rem',borderRadius:'0.55rem'}}><RotateCcw size={11}/> 沿用上週曲目</button>}
              </div>
              <div style={{display:'flex',flexDirection:'column',gap:'0.55rem'}}>
                {repertoire.map((piece,idx)=>(
                  <div key={idx} style={{display:'flex',flexDirection:'column',gap:'0.26rem'}}>
                    <div style={{display:'flex',gap:'0.38rem',alignItems:'center'}}>
                      <input style={{...inp,flex:1,fontWeight:'700'}} value={piece.name} onChange={e=>changePiece(idx,'name',e.target.value)} placeholder={`曲目 ${idx+1} 名稱`}/>
                      {repertoire.length>1&&<button onClick={()=>removePiece(idx)} style={{...btn,background:'none',color:'#A8D3D8',padding:'0.3rem'}}><Trash2 size={15}/></button>}
                    </div>
                    <input style={{...inp,background:'rgba(255,255,255,0.6)',fontSize:'0.74rem',fontStyle:'italic'}} value={piece.focus} onChange={e=>changePiece(idx,'focus',e.target.value)} placeholder="本週練習重點 (例如：左右手分開、第3-8小節)"/>
                  </div>
                ))}
              </div>
              {repertoire.length<8&&<button onClick={addPiece} style={{...btn,background:'none',color:C.text,padding:'0.32rem 0',marginTop:'0.32rem',fontSize:'0.8rem'}}><Plus size={13}/> 新增曲目</button>}
            </div>

            {/* Strategy + Ritual */}
            <div style={{display:'grid',gridTemplateColumns:'1fr 1fr',gap:'0.95rem'}}>
              <div style={{background:C.bg,border:`1px solid ${C.light}`,borderRadius:'0.8rem',padding:'0.95rem'}}>
                <label style={{display:'flex',alignItems:'center',gap:'0.38rem',fontSize:'0.8rem',fontWeight:'700',color:C.text,marginBottom:'0.5rem'}}><Sparkles size={13} color={C.primary}/> 本週魔法策略</label>
                <div style={{display:'flex',flexDirection:'column',gap:'0.3rem'}}>
                  {stratOpts.map(s=>(
                    <button key={s.id} onClick={()=>setMagicStrategy(s.id)} style={{...btn,background:magicStrategy===s.id?C.primary:'white',color:magicStrategy===s.id?'white':C.text,border:magicStrategy===s.id?'none':`1px solid ${C.light}`,flexDirection:'column',alignItems:'flex-start',padding:'0.48rem 0.8rem',gap:'0.02rem'}}>
                      <span style={{fontWeight:'700',fontSize:'0.79rem'}}>{s.id}</span>
                      <span style={{fontSize:'0.68rem',opacity:0.85}}>{s.desc}</span>
                    </button>
                  ))}
                </div>
                {magicStrategy==='自訂策略'&&<input style={{...inp,marginTop:'0.48rem'}} value={customStrategy} onChange={e=>setCustomStrategy(e.target.value)} placeholder="例如：閉眼練習法…"/>}
              </div>

              <div style={{display:'flex',flexDirection:'column',gap:'0.8rem'}}>
                <div style={{background:C.bg,border:`1px solid ${C.light}`,borderRadius:'0.8rem',padding:'0.95rem',flex:1}}>
                  <div style={{display:'flex',alignItems:'center',justifyContent:'space-between',marginBottom:'0.5rem'}}>
                    <label style={{display:'flex',alignItems:'center',gap:'0.38rem',fontSize:'0.8rem',fontWeight:'700',color:C.text}}><CheckCircle2 size={13} color={C.primary}/> 練琴儀式感</label>
                    <button onClick={()=>setIncludeRitual(v=>!v)} style={{width:'36px',height:'20px',borderRadius:'10px',background:includeRitual?C.primary:C.light,border:'none',cursor:'pointer',position:'relative',flexShrink:0}}>
                      <span style={{position:'absolute',top:'2px',left:includeRitual?'17px':'2px',width:'16px',height:'16px',borderRadius:'50%',background:'white',transition:'left 0.2s'}}/>
                    </button>
                  </div>
                  {includeRitual&&(
                    <div>
                      <p style={{fontSize:'0.69rem',color:C.muted,marginBottom:'0.38rem'}}>點擊勾選準備動作：</p>
                      <div style={{display:'flex',flexWrap:'wrap',gap:'0.3rem'}}>
                        {ritualOpts.map(r=><button key={r} onClick={()=>setSelectedRituals(selectedRituals.includes(r)?selectedRituals.filter(x=>x!==r):[...selectedRituals,r])} style={{...btn,background:selectedRituals.includes(r)?C.primary:'white',color:selectedRituals.includes(r)?'white':C.text,border:selectedRituals.includes(r)?'none':`1px solid ${C.light}`,fontSize:'0.7rem',padding:'0.23rem 0.52rem'}}>{r}</button>)}
                      </div>
                      <input style={{...inp,fontSize:'0.74rem',marginTop:'0.48rem'}} value={customRitual} onChange={e=>setCustomRitual(e.target.value)} placeholder="輸入自訂儀式..."/>
                    </div>
                  )}
                </div>
                <div style={{background:C.bg,border:`1px solid ${C.light}`,borderRadius:'0.8rem',padding:'0.95rem'}}>
                  <label style={{display:'flex',alignItems:'center',gap:'0.38rem',fontSize:'0.8rem',fontWeight:'700',color:C.text,marginBottom:'0.25rem'}}><BookOpen size={13} color={C.primary}/> 老師的悄悄話</label>
                  <p style={{fontSize:'0.68rem',color:C.muted,marginBottom:'0.38rem',lineHeight:'1.5'}}>輸入關鍵字，AI 以「三明治法」編織溫暖鼓勵：<br/>(優點 → 建議 → 鼓勵)</p>
                  <textarea value={teacherNote} onChange={e=>setTeacherNote(e.target.value)} placeholder="例如：視譜很快、手型要站好、繼續加油" style={{...inp,minHeight:'76px',resize:'none',lineHeight:'1.5'}}/>
                </div>
              </div>
            </div>

            <button onClick={generatePlan} disabled={isLoading||repertoire.every(p=>!p.name.trim())} style={{width:'100%',background:C.primary,color:'white',fontWeight:'700',padding:'0.9rem',borderRadius:'0.9rem',border:'none',cursor:'pointer',fontSize:'0.92rem',display:'flex',alignItems:'center',justifyContent:'center',gap:'0.5rem',opacity:(isLoading||repertoire.every(p=>!p.name.trim()))?0.5:1}}>
              {isLoading?<><Loader2 size={18} style={{animation:'spin 1s linear infinite'}}/> 正在編織計畫…</>:<><Sparkles size={18}/> 產生練習計畫</>}
            </button>
          </div>
        </Card>

        {/* ══ Weekly Plan Result ══ */}
        {generatedPlan && (
          <div>
            <div style={{display:'flex',alignItems:'center',justifyContent:'space-between',marginBottom:'0.8rem',flexWrap:'wrap',gap:'0.38rem'}}>
              <h3 style={{margin:0,fontWeight:'700',color:C.ink,display:'flex',alignItems:'center',gap:'0.42rem',fontSize:'0.9rem'}}><CheckCircle2 size={18} color={C.primary}/> 已生成的練習計畫</h3>
              <div style={{display:'flex',gap:'0.3rem',flexWrap:'wrap'}}>
                <button onClick={()=>setIsEditing(v=>!v)} style={{...btn,background:isEditing?C.ink:'white',color:isEditing?'white':C.text,border:isEditing?'none':`1px solid ${C.light}`,fontSize:'0.77rem',padding:'0.35rem 0.72rem'}}>{isEditing?'預覽':'修改'}</button>
                <button onClick={handleCopy} style={{...btn,background:'white',border:`1px solid ${C.light}`,color:C.text,fontSize:'0.77rem',padding:'0.35rem 0.72rem'}}>{isCopied?<Check size={13} color={C.primary}/>:<Copy size={13}/>} {isCopied?'已複製':'複製文字'}</button>
                <button onClick={handleLineCopy} style={{...btn,background:C.primary,color:'white',fontSize:'0.77rem',padding:'0.35rem 0.72rem'}}>{isLineCopied?<Check size={13}/>:<Sparkles size={13}/>} {isLineCopied?'已複製':'複製 LINE'}</button>
                <button onClick={()=>window.print()} style={{...btn,background:'white',border:`1px solid ${C.light}`,color:C.text,fontSize:'0.77rem',padding:'0.35rem 0.72rem'}}><Printer size={13}/> 列印</button>
              </div>
            </div>
            <Card>
              <div style={{padding:'1.5rem 1.75rem'}}>
                {isEditing ? <textarea value={editedPlan} onChange={e=>setEditedPlan(e.target.value)} style={{...inp,minHeight:'450px',resize:'vertical',fontFamily:'monospace',fontSize:'0.8rem',lineHeight:'1.6'}}/> : <MD content={editedPlan}/>}
              </div>
            </Card>
          </div>
        )}

        {/* ══ Quarterly Report Result ══ */}
        {quarterlyReport && selStudent && (
          <QuarterlyDisplay
            content={quarterlyReport}
            studentName={selStudent.name}
            onClose={()=>setQuarterlyReport(null)}
            onPrint={()=>window.print()}
            onCopy={handleQCopy}
            onLineCopy={handleQLineCopy}
            copied={qCopied}
            lineCopied={qLineCopied}
            season={season}
          />
        )}

        {/* ══ Import / Export Panel ══ */}
        <div style={{marginTop:'1.5rem',background:'white',borderRadius:'1.25rem',border:`1px solid ${C.light}`,padding:'1.25rem 1.4rem',boxShadow:'0 4px 16px rgba(93,183,193,0.07)'}}>
          <div style={{display:'flex',alignItems:'center',gap:'0.55rem',marginBottom:'1rem'}}>
            <div style={{width:'34px',height:'34px',background:C.light,borderRadius:'0.7rem',display:'flex',alignItems:'center',justifyContent:'center',flexShrink:0}}>
              <Save size={16} color={C.primary}/>
            </div>
            <div>
              <div style={{fontSize:'0.86rem',fontWeight:'800',color:C.ink}}>資料備份與還原</div>
              <div style={{fontSize:'0.69rem',color:C.muted}}>關閉分頁前請先匯出，下次開啟時匯入即可還原所有資料</div>
            </div>
          </div>

          {/* Import zone */}
          <div style={{background:C.bg,border:`2px dashed ${C.light}`,borderRadius:'1rem',padding:'1rem 1.2rem',marginBottom:'0.8rem'}}>
            <div style={{display:'flex',alignItems:'center',justifyContent:'space-between',flexWrap:'wrap',gap:'0.6rem'}}>
              <div>
                <div style={{fontSize:'0.82rem',fontWeight:'700',color:C.ink,display:'flex',alignItems:'center',gap:'0.4rem'}}>
                  <Upload size={14} color={C.primary}/> 匯入上次的 Excel 檔
                </div>
                <div style={{fontSize:'0.69rem',color:C.muted,marginTop:'0.15rem'}}>選取由本 APP 匯出的 .xlsx 檔，學生資料將自動還原</div>
              </div>
              <label style={{...btn,background:C.primary,color:'white',fontSize:'0.8rem',padding:'0.45rem 1rem',cursor:'pointer',flexShrink:0}}>
                <Upload size={13}/> 選擇 Excel 檔案
                <input type="file" accept=".xlsx" onChange={handleImportXLSX} style={{display:'none'}}/>
              </label>
            </div>
            {importError && (
              <div style={{marginTop:'0.6rem',background:'#FEF2F2',border:'1px solid #FECACA',borderRadius:'0.6rem',padding:'0.5rem 0.75rem',fontSize:'0.78rem',color:'#DC2626',display:'flex',alignItems:'center',gap:'0.4rem'}}>
                <AlertCircle size={13}/> {importError}
              </div>
            )}
            {importSuccess && (
              <div style={{marginTop:'0.6rem',background:'#F0FDF4',border:'1px solid #BBF7D0',borderRadius:'0.6rem',padding:'0.5rem 0.75rem',fontSize:'0.78rem',color:'#166534',fontWeight:'600'}}>
                {importSuccess}
              </div>
            )}
          </div>

          {/* Export buttons */}
          {students.length > 0 && (
            <div style={{display:'flex',alignItems:'center',justifyContent:'space-between',flexWrap:'wrap',gap:'0.5rem'}}>
              <div style={{fontSize:'0.72rem',color:C.muted}}>
                目前共 <strong style={{color:C.ink}}>{students.length}</strong> 位學生 · <strong style={{color:C.ink}}>{students.reduce((a,s)=>a+(s.records?.length||0),0)}</strong> 筆課堂紀錄
              </div>
              <div style={{display:'flex',gap:'0.4rem',flexWrap:'wrap'}}>
                <button onClick={handleExportXLSX} style={{...btn,background:C.primary,color:'white',fontSize:'0.79rem',padding:'0.42rem 0.9rem',boxShadow:'0 2px 8px rgba(93,183,193,0.25)'}}>
                  <Save size={13}/> 匯出 Excel（備份）
                </button>
                <button onClick={handleExportData} style={{...btn,background:'white',color:C.text,border:`1px solid ${C.light}`,fontSize:'0.79rem',padding:'0.42rem 0.9rem'}}>
                  <BookOpen size={13}/> 匯出 JSON
                </button>
              </div>
            </div>
          )}
        </div>

        <footer style={{marginTop:'2rem',textAlign:'center'}}>
          <p style={{fontSize:'0.79rem',color:C.muted,fontStyle:'italic'}}>溫暖 • 陪伴 • 成長 — 讓家長成為孩子音樂航程中，最懂傾聽的靈魂夥伴。</p>
          <div style={{height:'1px',background:C.light,width:'52px',margin:'0.65rem auto 0'}}/>
        </footer>
      </div>

      {/* ══ Quarterly Modal (portal-style fixed overlay) ══ */}
      {showQModal && selStudent && (
        <QuarterlyModal
          student={selStudent}
          onClose={()=>setShowQModal(false)}
          onGenerate={generateQuarterly}
          isGenerating={isGenQ}
          season={season}
        />
      )}

      <style>{`
        @keyframes spin { from{transform:rotate(0deg)} to{transform:rotate(360deg)} }
        @media print { button,header,footer { display:none!important } }
        * { box-sizing:border-box; }
      `}</style>
    </div>
  );
}