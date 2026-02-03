import React, { useState, useMemo, useEffect } from 'react';
import { initializeApp } from 'firebase/app';
import { 
  getFirestore, 
  collection, 
  doc, 
  getDoc, 
  setDoc,
  onSnapshot, 
  updateDoc, 
  addDoc, 
  deleteDoc,
  serverTimestamp,
  Timestamp,
  enableNetwork
} from 'firebase/firestore';
import { 
  getAuth, 
  signInAnonymously, 
  signInWithCustomToken, 
  onAuthStateChanged 
} from 'firebase/auth';
import { 
  Search, Package, Users, History, 
  X, Edit2, Trash2, ArrowDownRight, ArrowUpRight, 
  Image as ImageIcon, Upload, Loader2,
  LayoutDashboard, TrendingUp, AlertCircle, RefreshCw, 
  UserPlus, PackagePlus, Check, ClipboardList,
  AlertTriangle, ChevronUp, User, 
  Trophy, Zap, Download, Printer, Save, Shirt, Ruler,
  Filter, Calendar, ListFilter, FileSpreadsheet, LayoutGrid, List
} from 'lucide-react';

/**
 * [환경 설정 안전 장치]
 * __firebase_config가 정의되지 않았거나 형식이 틀렸을 때 앱이 멈추는 것을 방지합니다.
 */
let firebaseConfig = {};
try {
  firebaseConfig = typeof __firebase_config !== 'undefined' ? JSON.parse(__firebase_config) : {};
} catch (e) {
  console.error("Firebase config parse error", e);
}

const app = initializeApp(firebaseConfig);
const auth = getAuth(app);
const db = getFirestore(app);

const appId = typeof __app_id !== 'undefined' ? __app_id : 'skywalkers-pro-final-v29';
const LOW_STOCK_THRESHOLD = 3;

// --- [공용 컴포넌트: 통계 카드] ---
function StatCard({ label, value, icon: Icon, color, onClick, active }) {
  const colors = { 
    blue: 'bg-blue-50 text-blue-600', 
    indigo: 'bg-indigo-50 text-indigo-600', 
    red: 'bg-red-50 text-red-600', 
    green: 'bg-green-50 text-green-600' 
  };
  return (
    <div 
      onClick={onClick}
      className={`bg-white p-6 rounded-[2rem] border shadow-sm flex items-center gap-5 hover:shadow-md transition-all cursor-pointer select-none ${active ? 'border-blue-600 ring-2 ring-blue-50' : 'border-gray-100'}`}
    >
      <div className={`w-12 h-12 rounded-2xl flex items-center justify-center flex-shrink-0 ${colors[color] || 'bg-gray-50'}`}>
        {Icon && <Icon size={24} />}
      </div>
      <div className="min-w-0 text-left font-black">
        <p className="text-[10px] text-gray-400 uppercase tracking-widest mb-1 truncate leading-none">{label}</p>
        <p className="text-3xl text-gray-900 italic tracking-tighter leading-none">{value}</p>
      </div>
    </div>
  );
}

export default function App() {
  // --- [상태 관리] ---
  const [user, setUser] = useState(null);
  const [isReady, setIsReady] = useState(false);
  const [activeTab, setActiveTab] = useState('dashboard');
  const [activePeopleTab, setActivePeopleTab] = useState('전체'); 
  const [peopleViewMode, setPeopleViewMode] = useState('grid'); // 'grid' or 'list'
  const [historyFilter, setHistoryFilter] = useState('ALL'); 
  const [inventoryView, setInventoryView] = useState('ALL'); 
  const [errorMessage, setErrorMessage] = useState("");
  
  const [items, setItems] = useState([]);
  const [people, setPeople] = useState([]);
  const [transactions, setTransactions] = useState([]);
  const [systemConfig, setSystemConfig] = useState({ logo1: '', logo2: '' });
  
  const [searchTerm, setSearchTerm] = useState('');
  const [selectedCategory, setSelectedCategory] = useState('전체');
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [modalType, setModalType] = useState('item'); 
  const [editingData, setEditingData] = useState(null);
  const [showScrollTop, setShowScrollTop] = useState(false);
  const [viewingPersonReport, setViewingPersonReport] = useState(null);
  const [isSaving, setIsSaving] = useState(false);

  // 날짜 변환 안전 함수
  const formatTimestamp = (ts, includeTime = false) => {
    if (!ts) return "-";
    try {
      const date = ts.toDate ? ts.toDate() : (ts instanceof Date ? ts : new Date(ts));
      if (isNaN(date.getTime())) return "-";
      if (includeTime) return date.toLocaleString('ko-KR', { year:'numeric', month:'2-digit', day:'2-digit', hour:'2-digit', minute:'2-digit' });
      return date.toLocaleDateString('ko-KR');
    } catch (e) { return "-"; }
  };

  // --- [인증 및 라이브러리 초기화] ---
  useEffect(() => {
    // XLSX 라이브러리 비동기 로드
    if (!window.XLSX) {
      const script = document.createElement('script');
      script.src = "https://cdn.sheetjs.com/xlsx-0.20.0/package/dist/xlsx.full.min.js";
      script.async = true;
      document.body.appendChild(script);
    }

    const initAuth = async () => {
      try {
        await enableNetwork(db);
        if (typeof __initial_auth_token !== 'undefined' && __initial_auth_token) {
          await signInWithCustomToken(auth, __initial_auth_token);
        } else {
          await signInAnonymously(auth);
        }
      } catch (err) {
        console.error("Auth error", err);
        setErrorMessage("보안 연결 대기 중...");
      }
    };

    initAuth();
    const unsub = onAuthStateChanged(auth, (u) => {
      if (u) {
        setUser(u);
        // 권한 전파 및 안정화를 위해 2.5초 대기
        setTimeout(() => setIsReady(true), 2500);
      }
    });

    const handleScroll = () => setShowScrollTop(window.scrollY > 400);
    window.addEventListener('scroll', handleScroll);
    return () => { unsub(); window.removeEventListener('scroll', handleScroll); };
  }, []);

  // --- [데이터 동기화 (Rule 1 & 3)] ---
  useEffect(() => {
    if (!user || !isReady) return;

    const getColRef = (name) => collection(db, 'artifacts', appId, 'public', 'data', name);

    const unsubItems = onSnapshot(getColRef('inventory'), 
      (s) => setItems(s.docs.map(d => ({ id: d.id, ...d.data() }))),
      (err) => console.error("Inventory error", err)
    );

    const unsubPeople = onSnapshot(getColRef('people'), 
      (s) => setPeople(s.docs.map(d => ({ id: d.id, ...d.data() }))),
      (err) => console.error("People error", err)
    );

    const unsubTx = onSnapshot(getColRef('history'), (s) => {
      const data = s.docs.map(d => ({ id: d.id, ...d.data() }));
      setTransactions(data.sort((a, b) => (b.timestamp?.seconds || 0) - (a.timestamp?.seconds || 0)));
    });

    const unsubConfig = onSnapshot(doc(db, 'artifacts', appId, 'public', 'data', 'config', 'settings'), (d) => {
      if (d.exists()) setSystemConfig(d.data());
    });

    return () => { unsubItems(); unsubPeople(); unsubTx(); unsubConfig(); };
  }, [user, isReady]);

  // --- [데이터 처리 로직 (Safety-first)] ---
  const stats = useMemo(() => {
    let totalStock = 0;
    let lowStockItems = [];
    items.forEach(i => {
      let isLow = false;
      const sizesObj = i?.sizes || {};
      Object.entries(sizesObj).forEach(([s, q]) => {
        const qty = Number(q) || 0;
        totalStock += qty;
        if (qty > 0 && qty <= LOW_STOCK_THRESHOLD) isLow = true;
      });
      if (isLow) lowStockItems.push(i);
    });
    const todayStr = new Date().toDateString();
    const todayCount = transactions.filter(t => {
        const d = t.timestamp?.toDate ? t.timestamp.toDate() : null;
        return d && d.toDateString() === todayStr;
    }).length;
    return { totalItems: items.length, totalStock, lowStockCount: lowStockItems.length, lowStockItems, today: todayCount };
  }, [items, transactions]);

  const filteredItems = useMemo(() => {
    return items.filter(i => {
      const matchSearch = (i.name || '').toLowerCase().includes(searchTerm.toLowerCase());
      const matchCat = selectedCategory === '전체' || i.category === selectedCategory;
      let matchView = true;
      if (inventoryView === 'LOW_STOCK') {
        matchView = Object.values(i?.sizes || {}).some(q => Number(q) > 0 && Number(q) <= LOW_STOCK_THRESHOLD);
      }
      return matchSearch && matchCat && matchView;
    }).sort((a, b) => (a.name || '').localeCompare(b.name || ''));
  }, [items, searchTerm, selectedCategory, inventoryView]);

  const filteredPeople = useMemo(() => {
    return people.filter(p => {
      const nameMatch = (p.name || '').toLowerCase().includes(searchTerm.toLowerCase());
      const tabMatch = activePeopleTab === '전체' || p.role === activePeopleTab;
      return nameMatch && tabMatch;
    }).sort((a, b) => (a.name || '').localeCompare(b.name || ''));
  }, [people, searchTerm, activePeopleTab]);

  const filteredHistory = useMemo(() => {
    const base = historyFilter === 'ALL' ? transactions : transactions.filter(t => t.type === historyFilter);
    return base.filter(t => 
      (t.itemName || '').toLowerCase().includes(searchTerm.toLowerCase()) ||
      (t.personName || '').toLowerCase().includes(searchTerm.toLowerCase())
    );
  }, [transactions, historyFilter, searchTerm]);

  // --- [액션 핸들러] ---
  const handleSaveItem = async (f) => {
    if (!user || !isReady) return;
    setIsSaving(true);
    try {
      const docRef = editingData?.id 
        ? doc(db, 'artifacts', appId, 'public', 'data', 'inventory', editingData.id)
        : doc(collection(db, 'artifacts', appId, 'public', 'data', 'inventory'));
      await setDoc(docRef, { ...f, updatedAt: serverTimestamp(), updatedBy: user.uid }, { merge: true });
      setIsModalOpen(false);
      setEditingData(null);
    } catch (e) { alert("저장 실패"); } finally { setIsSaving(false); }
  };

  const handleSavePerson = async (f) => {
    if (!user || !isReady) return;
    setIsSaving(true);
    try {
      const docRef = editingData?.id 
        ? doc(db, 'artifacts', appId, 'public', 'data', 'people', editingData.id)
        : doc(collection(db, 'artifacts', appId, 'public', 'data', 'people'));
      await setDoc(docRef, { ...f, updatedAt: serverTimestamp() }, { merge: true });
      setIsModalOpen(false);
      setEditingData(null);
    } catch (e) { alert("인원 저장 실패"); } finally { setIsSaving(false); }
  };

  const handleTransaction = async (type, d) => {
    if (!user || !isReady) return;
    setIsSaving(true);
    try {
      const itemRef = doc(db, 'artifacts', appId, 'public', 'data', 'inventory', d.itemId);
      const snap = await getDoc(itemRef);
      if (snap.exists()) {
        const itemData = snap.data();
        const sizes = itemData?.sizes || {};
        const change = type === 'IN' ? d.quantity : -d.quantity;
        const newQty = (Number(sizes[d.size]) || 0) + change;
        if (type === 'OUT' && newQty < 0) { setIsSaving(false); return alert("재고가 부족합니다!"); }
        
        const updatePayload = { [`sizes.${d.size}`]: newQty };
        if (type === 'IN') updatePayload.lastStockInDate = d.date ? Timestamp.fromDate(new Date(d.date)) : serverTimestamp();
        await updateDoc(itemRef, updatePayload);
        
        const historyCol = collection(db, 'artifacts', appId, 'public', 'data', 'history');
        await addDoc(historyCol, { ...d, type, timestamp: d.date ? Timestamp.fromDate(new Date(d.date)) : serverTimestamp() });
        setIsModalOpen(false);
      }
    } catch (e) { alert("처리 실패"); } finally { setIsSaving(false); }
  };

  const handleDelete = async (col, id) => {
    if (!user) return;
    if (!confirm("데이터를 영구 삭제하시겠습니까?")) return;
    try {
      await deleteDoc(doc(db, 'artifacts', appId, 'public', 'data', col, id));
    } catch (e) { alert("삭제 권한 없음"); }
  };

  const handleLogoUpload = (logoKey) => {
    if (!user) return;
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = 'image/*';
    input.onchange = (e) => {
      const file = e.target.files[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onloadend = async () => {
        try {
          const configRef = doc(db, 'artifacts', appId, 'public', 'data', 'config', 'settings');
          await setDoc(configRef, { [logoKey]: reader.result }, { merge: true });
        } catch (err) { console.error(err); }
      };
      reader.readAsDataURL(file);
    };
    input.click();
  };

  // --- [파일 추출 기능] ---
  const exportInventoryExcel = () => {
    if (!window.XLSX) return alert("로딩 중...");
    const data = items.flatMap(item => Object.entries(item?.sizes || {}).map(([size, qty]) => ({
      "카테고리": item.category, "품목명": item.name, "사이즈": size, "현재고": qty, "위치": item.location || '창고'
    })));
    const ws = window.XLSX.utils.json_to_sheet(data);
    const wb = window.XLSX.utils.book_new();
    window.XLSX.utils.book_append_sheet(wb, ws, "Inventory");
    window.XLSX.writeFile(wb, `재고현황_${new Date().toLocaleDateString()}.xlsx`);
  };

  const exportPeopleSizesExcel = () => {
    if (!window.XLSX) return alert("로딩 중...");
    const data = people.map(p => ({
      "구분": p.role || "-",
      "이름": p.name || "-",
      "정보": p.detail || "",
      "하절기 상의/하의": p.sizes?.summerTop || "",
      "동절기 상의/하의": p.sizes?.winterTop || "",
      "신발 사이즈": p.sizes?.shoeSize || ""
    })).sort((a,b) => a.구분.localeCompare(b.구분) || a.이름.localeCompare(b.이름));
    const ws = window.XLSX.utils.json_to_sheet(data);
    const wb = window.XLSX.utils.book_new();
    window.XLSX.utils.book_append_sheet(wb, ws, "Sizes");
    window.XLSX.writeFile(wb, `인원사이즈표_${new Date().toLocaleDateString()}.xlsx`);
  };

  const exportHistoryExcel = () => {
    if (!window.XLSX) return alert("로딩 중...");
    const data = filteredHistory.map(tx => ({
      "날짜": formatTimestamp(tx.timestamp, true),
      "유형": tx.type === 'IN' ? '입고' : '지급',
      "품목명": tx.itemName || "-",
      "사이즈": tx.size || "-",
      "수량": tx.quantity || 0,
      "대상자": tx.personName || '시스템'
    }));
    const ws = window.XLSX.utils.json_to_sheet(data);
    const wb = window.XLSX.utils.book_new();
    window.XLSX.utils.book_append_sheet(wb, ws, "History");
    window.XLSX.writeFile(wb, `지급기록_${new Date().toLocaleDateString()}.xlsx`);
  };

  // --- [로딩 및 에러 처리] ---
  if (!isReady) return (
    <div className="flex flex-col items-center justify-center h-screen bg-white">
      <Loader2 className="w-12 h-12 text-blue-600 animate-spin mb-6" />
      <h1 className="text-xl font-black italic text-gray-900 tracking-tighter uppercase mb-2">SKYWALKERS PRO SYSTEM</h1>
      <p className="text-gray-400 text-[10px] animate-pulse font-bold tracking-widest uppercase text-center">
        데이터 세션을 구성하고 있습니다.<br/>잠시만 기다려 주세요.
      </p>
      {errorMessage && <p className="mt-4 text-red-500 text-xs font-black uppercase tracking-tighter animate-bounce">{errorMessage}</p>}
    </div>
  );

  return (
    <div className="min-h-screen bg-gray-50 text-gray-900 font-sans pb-20 selection:bg-blue-600 selection:text-white text-left overflow-x-hidden">
      {/* HEADER */}
      <header className="bg-white border-b border-gray-200 sticky top-0 z-30 p-4 md:p-6 shadow-sm">
        <div className="max-w-7xl mx-auto flex flex-col gap-6">
           <div className="flex flex-col md:flex-row items-center justify-between gap-6">
              <div className="flex items-center gap-6">
                 {/* Logo 1 */}
                 <div className="relative group cursor-pointer" onClick={() => handleLogoUpload('logo1')}>
                    {systemConfig.logo1 ? (
                       <img src={systemConfig.logo1} className="h-10 md:h-14 object-contain transition-transform group-hover:scale-105" alt="Logo 1" />
                    ) : (
                       <div className="flex items-center gap-2">
                          <div className="w-10 h-10 bg-blue-600 rounded-xl flex items-center justify-center text-white shadow-lg"><Trophy size={20} fill="currentColor" /></div>
                          <div className="text-left leading-none font-black italic"><h2 className="text-sm uppercase tracking-tighter">SKYWALKERS</h2><p className="text-[7px] text-blue-600 font-bold uppercase mt-1">CLICK LOGO</p></div>
                       </div>
                    )}
                    <div className="absolute inset-0 bg-black/5 opacity-0 group-hover:opacity-100 flex items-center justify-center rounded-lg transition-opacity border-2 border-dashed border-blue-200">
                       <Upload className="text-blue-600 w-4 h-4" />
                    </div>
                 </div>
                 <div className="h-8 w-px bg-gray-200 hidden md:block"></div>
                 {/* Logo 2 */}
                 <div className="relative group cursor-pointer" onClick={() => handleLogoUpload('logo2')}>
                    {systemConfig.logo2 ? (
                       <img src={systemConfig.logo2} className="h-10 md:h-14 object-contain transition-transform group-hover:scale-105" alt="Logo 2" />
                    ) : (
                       <div className="flex items-center gap-2 font-black italic">
                          <div className="w-10 h-10 bg-gray-900 rounded-xl flex items-center justify-center text-white shadow-lg"><Zap size={20} fill="currentColor" /></div>
                          <div className="text-left leading-none font-black italic"><h2 className="text-sm uppercase tracking-tighter">PARTNER</h2><p className="text-[7px] text-gray-400 font-bold uppercase mt-1">CLICK LOGO</p></div>
                       </div>
                    )}
                    <div className="absolute inset-0 bg-black/5 opacity-0 group-hover:opacity-100 flex items-center justify-center rounded-lg transition-opacity border-2 border-dashed border-gray-200">
                       <Upload className="text-gray-900 w-4 h-4" />
                    </div>
                 </div>
              </div>
              <div className="text-center md:text-right font-black italic">
                 <h1 className="text-xl md:text-2xl font-black italic tracking-tighter uppercase leading-none text-gray-900">현대캐피탈 스카이워커스</h1>
                 <p className="text-[10px] md:text-xs text-blue-600 font-bold uppercase tracking-widest mt-1.5 leading-none">물품 지급관리 PRO 시스템 v2.9</p>
              </div>
           </div>

          <nav className="flex gap-1 bg-gray-100 p-1 rounded-2xl border border-gray-200/50 overflow-x-auto no-scrollbar font-black">
            {[
              { id: 'dashboard', label: '대시보드', icon: LayoutDashboard },
              { id: 'inventory', label: '재고현황', icon: ClipboardList },
              { id: 'people', label: '인원관리', icon: Users },
              { id: 'history', label: '거래기록', icon: History }
            ].map(t => (
              <button key={t.id} onClick={() => { setActiveTab(t.id); setSearchTerm(''); }} className={`flex-1 flex items-center justify-center gap-2 px-6 py-3.5 rounded-xl text-xs font-black transition-all whitespace-nowrap italic ${activeTab === t.id ? 'bg-white text-blue-600 shadow-md scale-100' : 'text-gray-400 hover:text-gray-600 scale-95'}`}>
                <t.icon size={14} /> {t.label}
              </button>
            ))}
          </nav>
        </div>
      </header>

      <main className="max-w-7xl mx-auto p-4 md:p-10 font-black italic">
        {/* --- [탭 1: 대시보드] --- */}
        {activeTab === 'dashboard' && (
          <div className="space-y-10 animate-in fade-in slide-in-from-bottom-4 duration-500">
            <div className="grid grid-cols-2 lg:grid-cols-4 gap-4 md:gap-6 font-black italic">
              <StatCard label="총 비품 품목" value={stats.totalItems} icon={Package} color="blue" onClick={() => setActiveTab('inventory')} />
              <StatCard label="총 재고 수량" value={stats.totalStock} icon={TrendingUp} color="indigo" />
              <StatCard 
                label="재고부족 알림" 
                value={stats.lowStockCount} 
                icon={AlertCircle} 
                color="red" 
                onClick={() => { setActiveTab('inventory'); setInventoryView('LOW_STOCK'); }} 
                active={inventoryView === 'LOW_STOCK'}
              />
              <StatCard label="오늘의 활동" value={stats.today} icon={History} color="green" onClick={() => setActiveTab('history')} />
            </div>
            
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
               <div className="bg-white p-8 rounded-[3rem] border border-gray-100 shadow-sm flex flex-col">
                  <h3 className="text-lg font-black mb-6 flex items-center justify-between uppercase leading-none font-black italic">
                    <span className="flex items-center gap-2"><AlertTriangle className="text-red-500" size={20} /> 긴급 보충 품목</span>
                    <span className="text-[10px] bg-red-100 text-red-600 px-3 py-1 rounded-full">{stats.lowStockCount} ITEMS</span>
                  </h3>
                  <div className="space-y-3 flex-grow overflow-y-auto max-h-[300px] no-scrollbar">
                    {stats.lowStockItems.map(item => (
                      <div key={item.id} className="flex items-center justify-between p-4 bg-red-50/30 rounded-2xl border border-red-100/50 hover:bg-red-50 transition-colors">
                        <div className="flex flex-col">
                          <span className="font-black text-gray-800 text-sm uppercase leading-none italic">{item.name}</span>
                          <span className="text-[9px] text-red-400 font-bold uppercase mt-2 leading-none italic">
                            REMAINING: {Object.values(item?.sizes || {}).reduce((a,b)=>Number(a)+Number(b), 0)} EA
                          </span>
                        </div>
                        <button onClick={() => {setActiveTab('inventory'); setSearchTerm(item.name);}} className="text-[10px] font-black bg-white px-4 py-2 rounded-full shadow-sm text-red-600 border border-red-100 uppercase font-black italic hover:bg-red-600 hover:text-white transition-all">VIEW</button>
                      </div>
                    ))}
                    {stats.lowStockCount === 0 && <p className="text-center py-20 text-gray-300 font-bold italic uppercase text-xs font-bold italic">ALL SYSTEMS NOMINAL ✨</p>}
                  </div>
               </div>

               <div className="bg-white p-10 rounded-[3rem] border border-gray-100 shadow-sm text-center flex flex-col justify-center">
                  <Trophy className="mx-auto text-blue-600 mb-6 animate-bounce" size={56} />
                  <h2 className="text-3xl font-black italic tracking-tighter uppercase leading-none font-black italic mb-2">Victory Through Excellence</h2>
                  <p className="text-gray-400 text-[10px] font-bold uppercase tracking-[0.3em] italic opacity-50 mb-6">Hyundai Capital Skywalkers Smart Logistics</p>
                  <div className="flex gap-2 justify-center">
                     <span className="w-2 h-2 bg-blue-600 rounded-full animate-pulse"></span>
                     <span className="w-2 h-2 bg-blue-400 rounded-full animate-pulse delay-75"></span>
                     <span className="w-2 h-2 bg-blue-200 rounded-full animate-pulse delay-150"></span>
                  </div>
               </div>
            </div>
          </div>
        )}

        {/* --- [탭 2: 재고현황] --- */}
        {activeTab === 'inventory' && (
          <div className="space-y-8 animate-in fade-in slide-in-from-bottom-4 duration-500 font-black italic">
            <div className="bg-white p-6 rounded-[3rem] border border-gray-100 shadow-sm space-y-6">
              <div className="flex flex-col md:flex-row gap-4">
                <div className="relative flex-grow group">
                  <Search className="absolute left-5 top-1/2 -translate-y-1/2 text-gray-300 group-focus-within:text-blue-600 transition-colors" size={20} />
                  <input type="text" placeholder="품목 명칭 검색..." className="w-full pl-14 pr-6 py-5 bg-gray-50 border border-gray-100 rounded-[1.5rem] outline-none font-black shadow-inner focus:ring-4 focus:ring-blue-50 uppercase italic font-black italic" value={searchTerm} onChange={e => setSearchTerm(e.target.value)} />
                </div>
                <div className="flex gap-2 font-black italic">
                  <button onClick={exportInventoryExcel} className="px-6 py-5 bg-green-600 text-white rounded-[1.5rem] font-black flex items-center gap-2 hover:bg-green-700 transition-all shadow-xl shadow-green-100 font-black italic uppercase"><FileSpreadsheet size={20}/> 엑셀</button>
                  <button onClick={() => {setEditingData(null); setModalType('item'); setIsModalOpen(true);}} className="px-10 py-5 bg-blue-600 text-white rounded-[1.5rem] font-black flex items-center justify-center gap-2 shadow-xl hover:bg-blue-700 transition-all whitespace-nowrap font-black italic uppercase"><PackagePlus size={22}/> 신규 등록</button>
                </div>
              </div>

              <div className="flex flex-wrap items-center justify-between gap-4 border-t border-gray-50 pt-6">
                <div className="flex gap-2 overflow-x-auto no-scrollbar pb-1">
                  {['전체', '의류', '신발', '양말', '가방', '기타'].map(cat => (
                    <button key={cat} onClick={() => setSelectedCategory(cat)} className={`px-8 py-3 rounded-full text-[11px] font-black transition-all border-2 italic uppercase ${selectedCategory === cat ? 'bg-blue-600 border-blue-600 text-white shadow-lg font-black' : 'bg-white border-gray-100 text-gray-400 hover:border-blue-200'}`}>
                      {cat}
                    </button>
                  ))}
                </div>
                <div className="flex gap-2 font-black">
                   <button onClick={() => { setInventoryView('ALL'); setSelectedCategory('전체'); }} className={`flex items-center gap-2 px-6 py-3 rounded-2xl text-[10px] font-black uppercase transition-all border-2 italic ${inventoryView === 'ALL' ? 'bg-gray-900 border-gray-900 text-white shadow-md' : 'bg-white border-gray-100 text-gray-400'}`}>전체보기</button>
                   <button onClick={() => setInventoryView('LOW_STOCK')} className={`flex items-center gap-2 px-6 py-3 rounded-2xl text-[10px] font-black uppercase transition-all border-2 italic ${inventoryView === 'LOW_STOCK' ? 'bg-red-600 border-red-600 text-white shadow-lg' : 'bg-white border-gray-100 text-gray-400'}`}>부족 알림</button>
                </div>
              </div>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-6">
              {filteredItems.map(item => {
                const isLow = Object.values(item?.sizes || {}).some(q => Number(q) > 0 && Number(q) <= LOW_STOCK_THRESHOLD);
                return (
                  <div key={item.id} className={`bg-white p-6 rounded-[2.5rem] border shadow-sm hover:shadow-xl transition-all group relative overflow-hidden flex flex-col text-left font-black italic ${isLow ? 'border-red-100 ring-4 ring-red-50/30' : 'border-gray-100'}`}>
                    <div className="flex gap-4 mb-6">
                      <div className="w-24 h-24 bg-gray-50 rounded-2xl flex items-center justify-center border border-gray-100 shrink-0 overflow-hidden shadow-inner group-hover:scale-105 transition-transform duration-500 font-black italic">
                        {item.imageUrl ? <img src={item.imageUrl} className="w-full h-full object-cover font-black" alt="" /> : <ImageIcon className="text-gray-200 font-black italic" size={36} />}
                      </div>
                      <div className="flex-grow min-w-0 pt-1 font-black italic">
                        <div className="flex justify-between items-start font-black italic">
                          <span className="text-[9px] font-black text-blue-600 bg-blue-50 px-2 py-0.5 rounded-full uppercase italic font-bold">{item.category || "기타"}</span>
                          <div className="flex gap-1 opacity-0 group-hover:opacity-100 transition-opacity font-black italic">
                            <button onClick={() => {setEditingData(item); setModalType('item'); setIsModalOpen(true);}} className="p-1.5 text-gray-300 hover:text-blue-600"><Edit2 size={14}/></button>
                            <button onClick={() => handleDelete('inventory', item.id)} className="p-1.5 text-gray-300 hover:text-red-500"><Trash2 size={14}/></button>
                          </div>
                        </div>
                        <h3 className="text-lg font-black truncate mt-2 text-gray-900 tracking-tighter uppercase leading-tight italic font-black">{item.name || "Unnamed"}</h3>
                        <p className="text-[8px] text-gray-300 mt-2 uppercase font-black tracking-widest italic font-black italic">IN: {formatTimestamp(item.lastStockInDate)}</p>
                      </div>
                    </div>
                    <div className="space-y-2 flex-grow font-black italic">
                      {Object.entries(item?.sizes || {}).map(([s, q]) => (
                        <div key={s} className={`flex items-center justify-between p-3 rounded-xl border transition-all ${Number(q) <= LOW_STOCK_THRESHOLD && Number(q) > 0 ? 'bg-red-50/40 border-red-100 shadow-inner' : 'bg-gray-50 border-gray-100 font-black italic'}`}>
                          <span className="text-[10px] font-black text-gray-400 uppercase italic font-black">{s}</span>
                          <span className={`text-base font-black leading-none font-black italic ${Number(q) === 0 ? 'text-gray-200' : Number(q) <= LOW_STOCK_THRESHOLD ? 'text-red-600' : 'text-gray-900'}`}>{q}</span>
                        </div>
                      ))}
                    </div>
                    <div className="flex gap-2 mt-6 font-black italic">
                      <button onClick={() => {setEditingData(item); setModalType('stockIn'); setIsModalOpen(true);}} className="flex-1 py-4 bg-gray-900 text-white rounded-xl text-[10px] font-black hover:bg-black transition-all shadow-md uppercase italic font-black">입고</button>
                      <button onClick={() => {setEditingData(item); setModalType('distribute'); setIsModalOpen(true);}} className="flex-1 py-4 bg-blue-600 text-white rounded-xl text-[10px] font-black shadow-lg shadow-blue-100 hover:bg-blue-700 transition-all uppercase italic font-black">지급</button>
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        )}

        {/* --- [탭 3: 인원관리] --- */}
        {activeTab === 'people' && (
          <div className="space-y-8 animate-in fade-in slide-in-from-bottom-4 duration-500 font-black italic">
            <div className="bg-white p-8 rounded-[3rem] border border-gray-100 shadow-sm flex flex-col md:flex-row gap-6 text-left font-black italic">
              <div className="relative flex-grow font-black italic">
                 <Search className="absolute left-5 top-1/2 -translate-y-1/2 text-gray-300" size={20} />
                 <input type="text" placeholder="성명으로 검색..." className="w-full pl-14 pr-6 py-5 bg-gray-50 border border-gray-100 rounded-[1.5rem] outline-none font-black uppercase shadow-inner focus:ring-4 focus:ring-blue-50 transition-all italic font-black" value={searchTerm} onChange={e => setSearchTerm(e.target.value)} />
              </div>
              <div className="flex gap-3 font-black italic">
                 <button 
                   onClick={() => setPeopleViewMode(peopleViewMode === 'grid' ? 'list' : 'grid')} 
                   className="px-6 py-5 bg-white border border-gray-200 text-gray-600 rounded-[1.5rem] font-black flex items-center gap-2 hover:bg-gray-50 transition-all shadow-sm italic"
                 >
                   {peopleViewMode === 'grid' ? <List size={20}/> : <LayoutGrid size={20}/>} {peopleViewMode === 'grid' ? '리스트 보기' : '그리드 보기'}
                 </button>
                 <button onClick={exportPeopleSizesExcel} className="px-6 py-5 bg-green-600 text-white rounded-[1.5rem] font-black flex items-center gap-2 hover:bg-green-700 transition-all shadow-xl shadow-green-100 font-black italic uppercase"><FileSpreadsheet size={20}/> 엑셀</button>
                 <button onClick={() => {setEditingData(null); setModalType('person'); setIsModalOpen(true);}} className="px-10 py-5 bg-blue-600 text-white rounded-[1.5rem] font-black flex items-center justify-center gap-2 whitespace-nowrap shadow-xl hover:bg-blue-700 transition-all font-black italic uppercase"><UserPlus size={22}/> 신규 추가</button>
              </div>
            </div>

            <div className="flex gap-2 justify-center overflow-x-auto no-scrollbar py-2 font-black italic">
                {['전체', '선수', '스태프', '사무국'].map(role => (
                   <button key={role} onClick={() => setActivePeopleTab(role)} className={`px-10 py-4 rounded-2xl text-xs font-black transition-all border-2 uppercase tracking-widest leading-none italic ${activePeopleTab === role ? 'bg-gray-900 border-gray-900 text-white shadow-xl scale-105' : 'bg-white border-gray-100 text-gray-400 hover:border-gray-200'}`}>
                      {role}
                   </button>
                ))}
            </div>

            {peopleViewMode === 'grid' ? (
              <div className="grid grid-cols-2 md:grid-cols-4 lg:grid-cols-5 gap-6 font-black italic">
                {filteredPeople.map(p => (
                  <div key={p.id} onClick={() => setViewingPersonReport(p)} className="bg-white p-6 rounded-[2.5rem] border border-gray-100 shadow-sm hover:shadow-xl transition-all cursor-pointer text-center relative group border-b-[6px] border-b-blue-600 overflow-hidden font-black italic animate-in zoom-in-95 duration-300">
                    <div className="w-20 h-20 bg-gray-50 rounded-2xl mx-auto flex items-center justify-center mb-4 border border-gray-100 overflow-hidden shadow-inner group-hover:scale-110 transition-transform font-black italic">
                      {p.imageUrl ? <img src={p.imageUrl} className="w-full h-full object-cover font-black" alt="" /> : <User className="text-gray-300 font-black italic" size={40} />}
                    </div>
                    <h3 className="font-black text-lg text-gray-900 uppercase leading-none font-black italic">{p.name || 'Unknown'}</h3>
                    <div className="mt-3 flex justify-center font-black italic">
                      <span className={`text-[8px] font-black px-2 py-0.5 rounded-full uppercase tracking-tighter leading-none italic ${p.role === '선수' ? 'bg-blue-600 text-white' : 'bg-gray-400 text-white'}`}>{p.role}</span>
                    </div>
                    <div className="absolute top-4 right-4 opacity-0 group-hover:opacity-100 transition-opacity flex gap-1 font-black italic" onClick={e => e.stopPropagation()}>
                      <button onClick={() => {setEditingData(p); setModalType('person'); setIsModalOpen(true);}} className="p-1.5 text-gray-300 hover:text-blue-500 font-black italic"><Edit2 size={12}/></button>
                      <button onClick={() => handleDelete('people', p.id)} className="p-1.5 text-gray-300 hover:text-red-500 font-black italic"><Trash2 size={12}/></button>
                    </div>
                  </div>
                ))}
              </div>
            ) : (
              <div className="bg-white rounded-[3rem] border border-gray-100 overflow-hidden shadow-xl font-black italic animate-in fade-in duration-500">
                <div className="overflow-x-auto no-scrollbar">
                  <table className="w-full text-left text-sm border-collapse">
                    <thead>
                      <tr className="bg-gray-900 text-white font-black uppercase italic tracking-widest text-[10px]">
                        <th className="px-8 py-6">이름</th>
                        <th className="px-8 py-6 text-center">역할</th>
                        <th className="px-8 py-6">하절기 사이즈</th>
                        <th className="px-8 py-6">동절기 사이즈</th>
                        <th className="px-8 py-6 text-right">신발 (MM)</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-gray-50">
                      {filteredPeople.map(p => (
                        <tr key={p.id} onClick={() => setViewingPersonReport(p)} className="hover:bg-blue-50/30 transition-colors cursor-pointer group">
                          <td className="px-8 py-5 font-black text-gray-900 uppercase italic flex items-center gap-3">
                            <div className="w-8 h-8 rounded-lg overflow-hidden bg-gray-50 border border-gray-100 flex items-center justify-center shrink-0">
                               {p.imageUrl ? <img src={p.imageUrl} className="w-full h-full object-cover" alt="" /> : <User size={14} className="text-gray-300" />}
                            </div>
                            {p.name}
                          </td>
                          <td className="px-8 py-5 text-center">
                            <span className={`text-[9px] font-black px-2 py-0.5 rounded-full uppercase italic ${p.role === '선수' ? 'bg-blue-50 text-blue-600' : 'bg-gray-50 text-gray-400'}`}>{p.role}</span>
                          </td>
                          <td className="px-8 py-5 text-gray-500 font-bold uppercase">{p.sizes?.summerTop || "-"}</td>
                          <td className="px-8 py-5 text-gray-500 font-bold uppercase">{p.sizes?.winterTop || "-"}</td>
                          <td className="px-8 py-5 text-right font-black text-lg italic text-blue-600">{p.sizes?.shoeSize || "-"}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            )}
          </div>
        )}

        {/* --- [탭 4: 거래기록] --- */}
        {activeTab === 'history' && (
          <div className="space-y-8 animate-in fade-in slide-in-from-bottom-4 duration-500 font-black italic">
            <div className="bg-white p-8 rounded-[3rem] border border-gray-100 shadow-sm flex flex-col md:flex-row items-center justify-between gap-6 text-left font-black italic">
               <div className="flex items-center gap-4">
                  <div className="w-14 h-14 bg-blue-50 text-blue-600 rounded-2xl flex items-center justify-center shadow-inner"><ListFilter size={28} /></div>
                  <div className="text-left font-black italic">
                     <h2 className="text-2xl font-black italic tracking-tighter uppercase leading-none font-black italic font-black">지급 기록 관리</h2>
                     <p className="text-[10px] text-gray-400 font-bold uppercase mt-2 tracking-widest font-black">LOGS & ANALYTICS</p>
                  </div>
               </div>
               <div className="flex flex-wrap gap-3 font-black italic">
                  <div className="flex bg-gray-100 p-1.5 rounded-2xl border border-gray-200 gap-1 font-black italic">
                     {['ALL', 'IN', 'OUT'].map(f => (
                       <button key={f} onClick={() => setHistoryFilter(f)} className={`px-6 py-3 rounded-xl text-[10px] font-black transition-all whitespace-nowrap leading-none font-black italic ${historyFilter === f ? 'bg-white text-blue-600 shadow-sm' : 'text-gray-400 hover:text-gray-600'}`}>
                         {f === 'ALL' ? '전체' : f === 'IN' ? '입고내역' : '지급내역'}
                       </button>
                     ))}
                  </div>
                  <button onClick={exportHistoryExcel} className="px-6 py-4 bg-green-600 text-white rounded-2xl font-black text-xs flex items-center gap-2 hover:bg-green-700 transition-all shadow-xl italic uppercase font-black"><FileSpreadsheet size={18}/> 엑셀 다운로드</button>
               </div>
            </div>

            <div className="bg-white rounded-[3rem] border border-gray-100 overflow-hidden shadow-xl text-left font-black italic">
               <div className="p-6 border-b border-gray-50 font-black italic">
                  <div className="relative">
                    <Search className="absolute left-4 top-1/2 -translate-y-1/2 text-gray-300 font-black italic" size={16} />
                    <input type="text" placeholder="품목명 또는 지급대상자 검색..." className="w-full pl-12 pr-6 py-4 bg-gray-50 border border-gray-100 rounded-xl outline-none font-bold text-xs uppercase shadow-inner italic" value={searchTerm} onChange={e => setSearchTerm(e.target.value)} />
                  </div>
               </div>
               <div className="overflow-x-auto no-scrollbar font-black italic">
                 <table className="w-full text-left text-sm border-collapse font-sans italic">
                   <thead>
                     <tr className="bg-gray-900 text-white font-black uppercase italic tracking-widest text-[10px] font-black italic">
                       <th className="px-8 py-6 font-black">DATE</th>
                       <th className="px-8 py-6 text-center font-black">TYPE</th>
                       <th className="px-8 py-6 font-black">ITEM (SIZE)</th>
                       <th className="px-8 py-6 text-center font-black">RECIPIENT / ADMIN</th>
                       <th className="px-8 py-6 text-right font-black">QTY (EA)</th>
                     </tr>
                   </thead>
                   <tbody className="divide-y divide-gray-50 font-bold italic font-black">
                     {filteredHistory.map(tx => (
                       <tr key={tx.id} className="hover:bg-blue-50/50 transition-colors group">
                         <td className="px-8 py-6 text-gray-400 text-xs font-black uppercase whitespace-nowrap italic">{formatTimestamp(tx.timestamp, true)}</td>
                         <td className="px-8 py-6 text-center font-black">
                           <span className={`px-4 py-1.5 rounded-full text-[9px] font-black uppercase shadow-sm inline-flex items-center gap-1.5 leading-none italic font-black italic ${tx.type === 'IN' ? 'bg-green-100 text-green-700' : 'bg-blue-100 text-blue-700'}`}>
                             {tx.type === 'IN' ? <ArrowUpRight size={12}/> : <ArrowDownRight size={12}/>}
                             {tx.type === 'IN' ? '입고' : '지급'}
                           </span>
                         </td>
                         <td className="px-8 py-6 min-w-[200px] font-black italic">
                           <span className="text-gray-900 font-black uppercase truncate block mb-1 leading-tight italic font-black">{tx.itemName || "-"}</span> 
                           <span className="text-blue-600 text-[10px] font-black italic uppercase tracking-widest font-black">SIZE: {tx.size || "-"}</span>
                         </td>
                         <td className="px-8 py-6 text-center text-gray-500 text-[10px] font-black uppercase whitespace-nowrap italic font-black">{tx.personName || 'SYSTEM'}</td>
                         <td className="px-8 py-6 text-right flex items-center justify-end gap-2 font-black italic">
                            <span className="font-black text-2xl text-gray-900 italic tracking-tighter leading-none font-black italic">{tx.quantity || 0}</span>
                            <button onClick={() => handleDelete('history', tx.id)} className="ml-4 opacity-0 group-hover:opacity-100 transition-opacity text-gray-300 hover:text-red-500 font-black"><Trash2 size={16}/></button>
                         </td>
                       </tr>
                     ))}
                   </tbody>
                 </table>
               </div>
               {filteredHistory.length === 0 && <div className="py-32 text-center text-gray-300 font-bold italic uppercase tracking-widest text-xs font-bold leading-none italic">NO LOGS FOUND</div>}
            </div>
          </div>
        )}
      </main>

      {/* --- [모달 1: 인원 상세 리포트 (PDF / 인쇄용)] --- */}
      {viewingPersonReport && (
        <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-gray-900/90 backdrop-blur-xl animate-in fade-in text-left font-black italic">
           <div className="bg-white rounded-[4rem] w-full max-w-2xl p-12 relative shadow-2xl overflow-y-auto max-h-[90vh] no-scrollbar print:p-0 print:m-0 print:shadow-none font-black italic">
              <button onClick={() => setViewingPersonReport(null)} className="absolute top-10 right-10 p-3 hover:bg-gray-100 rounded-full border border-gray-100 print:hidden transition-all font-black"><X size={20}/></button>
              
              <div className="flex flex-col md:flex-row items-center gap-8 mb-12 text-left font-black italic font-black">
                 <div className="w-32 h-32 bg-gray-50 rounded-[2.5rem] flex items-center justify-center border-4 border-white shadow-xl overflow-hidden shrink-0 font-black">
                   {viewingPersonReport.imageUrl ? <img src={viewingPersonReport.imageUrl} className="w-full h-full object-cover font-black" alt="" /> : <User className="text-gray-300 font-black italic" size={48} />}
                 </div>
                 <div className="text-center md:text-left flex-grow min-w-0 font-black italic font-black">
                    <span className="text-[10px] font-black bg-blue-600 text-white px-3 py-1 rounded-full uppercase leading-none font-black tracking-widest italic font-black">{viewingPersonReport.role || "MEMBER"}</span>
                    <h2 className="text-4xl font-black text-gray-900 mt-2 tracking-tighter uppercase truncate leading-none italic font-black font-black">{viewingPersonReport.name || "Unknown"}</h2>
                    <p className="text-gray-400 font-bold italic mt-4 font-black text-[10px] leading-none tracking-widest uppercase italic font-black">{viewingPersonReport.detail || 'SKYWALKERS OFFICIAL'}</p>
                 </div>
                 <button onClick={() => window.print()} className="p-4 bg-gray-900 text-white rounded-2xl shadow-xl active:scale-95 print:hidden font-black italic font-black"><Printer size={20} /></button>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-2 gap-4 mb-12 font-black italic font-black">
                 <div className="bg-blue-50/50 p-6 rounded-[2rem] border border-blue-100 font-black italic font-black">
                    <h4 className="text-[10px] font-black text-blue-600 uppercase tracking-widest mb-4 flex items-center gap-2 leading-none italic font-black font-black italic"><Ruler size={14} /> SUMMER GEAR</h4>
                    <div className="grid grid-cols-2 gap-4 text-xs font-black uppercase italic tracking-tighter font-black">
                       <div className="flex flex-col font-black italic"><span className="text-gray-400 text-[9px] mb-2 font-black leading-none uppercase tracking-widest font-black">TOP/BOT</span><span className="text-blue-900 font-black italic font-black">{viewingPersonReport.sizes?.summerTop || '-'}</span></div>
                       <div className="flex flex-col font-black italic"><span className="text-gray-400 text-[9px] mb-2 font-black leading-none uppercase tracking-widest font-black">EXTRA</span><span className="text-blue-900 font-black italic font-black">{viewingPersonReport.sizes?.summerBottom || '-'}</span></div>
                    </div>
                 </div>
                 <div className="bg-indigo-50/50 p-6 rounded-[2rem] border border-indigo-100 font-black italic font-black">
                    <h4 className="text-[10px] font-black text-indigo-600 uppercase tracking-widest mb-4 flex items-center gap-2 leading-none italic font-black font-black italic"><Shirt size={14} /> WINTER GEAR</h4>
                    <div className="grid grid-cols-2 gap-4 text-xs font-black uppercase italic tracking-tighter font-black">
                       <div className="flex flex-col font-black italic"><span className="text-gray-400 text-[9px] mb-2 font-black leading-none uppercase tracking-widest font-black">TOP/BOT</span><span className="text-indigo-900 font-black italic font-black">{viewingPersonReport.sizes?.winterTop || '-'}</span></div>
                       <div className="flex flex-col font-black italic"><span className="text-gray-400 text-[9px] mb-2 font-black leading-none uppercase tracking-widest font-black">EXTRA</span><span className="text-indigo-900 font-black italic font-black">{viewingPersonReport.sizes?.winterBottom || '-'}</span></div>
                    </div>
                 </div>
                 <div className="bg-gray-50 p-6 rounded-[2rem] border border-gray-200 md:col-span-2 flex items-center justify-between font-black italic font-black">
                    <h4 className="text-[10px] font-black text-gray-500 uppercase tracking-widest flex items-center gap-2 leading-none italic font-black font-black italic"><Package size={14} /> SHOE SIZE (MM)</h4>
                    <p className="text-xl font-black text-gray-900 italic leading-none font-black italic font-black">{viewingPersonReport.sizes?.shoeSize || '-'}</p>
                 </div>
              </div>

              <h3 className="text-xs font-black uppercase tracking-widest mb-6 flex items-center gap-2 border-b-2 border-gray-100 pb-3 text-left leading-none italic text-blue-600 font-black italic font-black">지급 상세 내역</h3>
              <div className="space-y-4 font-black italic font-black">
                 {transactions.filter(tx => tx.personId === viewingPersonReport.id).map(tx => (
                   <div key={tx.id} className="flex items-center justify-between p-5 bg-gray-50 rounded-[1.5rem] border border-gray-100 font-black italic font-black">
                      <div className="flex items-center gap-4 font-black italic font-black">
                         <div className="w-10 h-10 bg-blue-100 text-blue-600 rounded-xl flex items-center justify-center font-black shadow-sm italic font-black"><Package size={20}/></div>
                         <div className="font-black italic">
                            <p className="font-black text-gray-900 uppercase leading-none mb-2 text-sm italic font-black italic font-black">{tx.itemName || "ITEM"} <span className="text-blue-600 italic">[{tx.size || "SIZE"}]</span></p>
                            <p className="text-[10px] text-gray-400 font-black italic uppercase leading-none font-bold tracking-widest font-black italic font-black">{formatTimestamp(tx.timestamp)}</p>
                         </div>
                      </div>
                      <div className="text-right font-black italic font-black">
                         <p className="text-2xl font-black text-gray-900 italic leading-none font-black italic font-black">{tx.quantity || 0}<span className="text-[10px] ml-1 font-bold tracking-widest uppercase italic font-black">EA</span></p>
                      </div>
                   </div>
                 ))}
                 {transactions.filter(tx => tx.personId === viewingPersonReport.id).length === 0 && (
                    <div className="py-20 text-center text-gray-300 font-bold leading-none italic font-black font-black italic">NO DISTRIBUTION HISTORY</div>
                 )}
              </div>
           </div>
        </div>
      )}

      {/* --- [모달 2: 입력 폼 (Item/Person/Tx)] --- */}
      {isModalOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-gray-900/80 backdrop-blur-md animate-in fade-in text-left font-black italic font-black">
           <div className="bg-white rounded-[4rem] w-full max-w-md p-10 relative shadow-2xl overflow-y-auto max-h-[90vh] no-scrollbar border border-white/10 font-black italic font-black">
              <button disabled={isSaving} onClick={() => { setIsModalOpen(false); setEditingData(null); }} className="absolute top-8 right-8 p-3 hover:bg-gray-100 rounded-full border border-gray-100 font-black italic font-black"><X size={20}/></button>
              <h2 className="text-2xl font-black mb-8 uppercase tracking-tighter text-blue-900 leading-none italic font-black italic font-black">
                {modalType === 'item' ? '품목 관리' : modalType === 'person' ? '인원 관리' : '지급/입고'}
              </h2>
              {modalType === 'item' && <ItemForm initialData={editingData} onSave={handleSaveItem} isSaving={isSaving} />}
              {modalType === 'person' && <PersonForm initialData={editingData} onSave={handleSavePerson} isSaving={isSaving} />}
              {(modalType === 'stockIn' || modalType === 'distribute') && (
                <TxForm type={modalType === 'stockIn' ? 'IN' : 'OUT'} data={editingData} people={people} onAction={handleTransaction} isSaving={isSaving} />
              )}
           </div>
        </div>
      )}

      {showScrollTop && (
        <button onClick={() => window.scrollTo({top:0, behavior:'smooth'})} className="fixed bottom-10 right-10 p-4 bg-gray-900 text-white rounded-2xl shadow-2xl z-50 animate-in zoom-in-50 active:scale-90 font-black italic font-black font-black italic font-black italic font-black italic font-black italic"><ChevronUp size={24}/></button>
      )}
    </div>
  );
}

// --- 하위 폼 컴포넌트: 비품 입력 ---

function ItemForm({ initialData, onSave, isSaving }) {
  const [form, setForm] = useState(initialData || { name: '', category: '의류', location: '', sizes: {}, imageUrl: '' });
  const [newSize, setNewSize] = useState('');
  const handleImg = (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onloadend = () => {
      const img = new Image();
      img.src = reader.result;
      img.onload = () => {
        const canvas = document.createElement('canvas');
        const MAX_W = 400; const scale = MAX_W / img.width;
        canvas.width = MAX_W; canvas.height = img.height * scale;
        canvas.getContext('2d').drawImage(img, 0, 0, canvas.width, canvas.height);
        setForm({ ...form, imageUrl: canvas.toDataURL('image/jpeg', 0.8) });
      };
    };
    reader.readAsDataURL(file);
  };
  return (
    <div className="space-y-6 text-left font-black italic font-black italic font-black italic font-black italic">
      <div className="flex items-center gap-6 font-black italic">
        <div className="w-24 h-24 bg-gray-50 border-4 border-double border-gray-200 rounded-2xl flex items-center justify-center overflow-hidden shrink-0 relative cursor-pointer hover:border-blue-400 shadow-inner font-black italic font-black italic font-black italic">
          {form.imageUrl ? <img src={form.imageUrl} className="w-full h-full object-cover font-black" alt="" /> : <Upload className="text-gray-300 font-black italic" />}
          <input type="file" accept="image/*" className="absolute inset-0 opacity-0 cursor-pointer font-black italic" onChange={handleImg} />
        </div>
        <p className="text-[10px] text-gray-400 font-black uppercase italic leading-tight italic">이미지 업로드</p>
      </div>
      <div className="space-y-4 font-black italic font-black italic font-black italic font-black italic">
        <input className="w-full p-5 bg-gray-50 border border-gray-100 rounded-2xl outline-none font-black text-lg focus:ring-4 focus:ring-blue-50 shadow-inner uppercase italic italic" placeholder="품목 명칭" value={form.name} onChange={e => setForm({ ...form, name: e.target.value })} required />
        <div className="grid grid-cols-2 gap-4 font-black italic font-black italic font-black italic">
          <select className="p-5 bg-gray-50 border border-gray-100 rounded-2xl font-black text-sm outline-none cursor-pointer italic font-black italic" value={form.category} onChange={e => setForm({ ...form, category: e.target.value })}>
            {['의류', '신발', '양말', '가방', '기타'].map(c => <option key={c} value={c}>{c}</option>)}
          </select>
          <input className="p-5 bg-gray-50 border border-gray-100 rounded-2xl font-black text-sm outline-none focus:ring-4 focus:ring-blue-50 shadow-inner italic font-black italic" placeholder="위치" value={form.location} onChange={e => setForm({ ...form, location: e.target.value })} />
        </div>
      </div>
      <div className="space-y-4 font-black italic font-black italic font-black italic font-black italic">
        <div className="flex gap-2 font-black italic font-black italic font-black italic">
          <input className="flex-grow p-4 bg-gray-50 border border-gray-100 rounded-2xl font-black uppercase shadow-inner text-sm italic font-black italic" placeholder="사이즈 추가 (XL, 110...)" value={newSize} onChange={e => setNewSize(e.target.value.toUpperCase())} />
          <button type="button" onClick={() => { if (newSize && !form.sizes[newSize]) { setForm({ ...form, sizes: { ...form.sizes, [newSize]: 0 } }); setNewSize(''); } }} className="px-6 bg-gray-900 text-white rounded-xl font-black text-xs uppercase italic font-black italic">ADD</button>
        </div>
        <div className="flex flex-wrap gap-2 pt-1 font-black italic font-black italic font-black italic">
          {Object.keys(form.sizes || {}).map(s => (
            <span key={s} className="flex items-center gap-2 px-3 py-1.5 bg-blue-50 text-blue-700 rounded-xl text-[9px] font-black border border-blue-100 uppercase italic font-bold font-black italic">
              {s} <button type="button" onClick={() => { const ns = { ...form.sizes }; delete ns[s]; setForm({ ...form, sizes: ns }); }}><X size={12} /></button>
            </span>
          ))}
        </div>
      </div>
      <button disabled={isSaving} onClick={() => onSave(form)} className="w-full py-6 bg-blue-600 text-white rounded-[2rem] font-black shadow-xl uppercase transition-all flex items-center justify-center gap-2 text-xl italic font-black font-black italic font-black italic font-black italic">
        {isSaving ? <Loader2 className="animate-spin" size={24} /> : <Save size={24} />} {isSaving ? '저장 중' : '품목 등록 저장'}
      </button>
    </div>
  );
}

// --- 하위 폼 컴포넌트: 인원 입력 ---

function PersonForm({ initialData, onSave, isSaving }) {
  const [form, setForm] = useState(initialData || { 
    name: '', role: '선수', detail: '', imageUrl: '',
    sizes: { summerTop: '', summerBottom: '', winterTop: '', winterBottom: '', shoeSize: '' }
  });
  const handleImg = (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onloadend = () => {
      const img = new Image();
      img.src = reader.result;
      img.onload = () => {
        const canvas = document.createElement('canvas');
        const MAX_W = 300; const scale = MAX_W / img.width;
        canvas.width = MAX_W; canvas.height = img.height * scale;
        canvas.getContext('2d').drawImage(img, 0, 0, canvas.width, canvas.height);
        setForm({ ...form, imageUrl: canvas.toDataURL('image/jpeg', 0.8) });
      };
    };
    reader.readAsDataURL(file);
  };
  return (
    <div className="space-y-6 text-left font-black italic font-black italic font-black italic font-black italic">
      <div className="flex items-center gap-6 font-black italic font-black italic">
        <div className="w-20 h-20 bg-gray-50 border-4 border-double border-gray-200 rounded-[2rem] flex items-center justify-center overflow-hidden shrink-0 relative cursor-pointer hover:border-blue-400 shadow-inner font-black italic">
          {form.imageUrl ? <img src={form.imageUrl} className="w-full h-full object-cover font-black" alt="" /> : <Upload className="text-gray-300 font-black italic font-black" />}
          <input type="file" accept="image/*" className="absolute inset-0 opacity-0 cursor-pointer font-black italic" onChange={handleImg} />
        </div>
        <p className="text-[9px] text-gray-400 font-black uppercase italic italic font-black">프로필 등록</p>
      </div>
      <div className="space-y-4 font-black italic font-black italic">
         <input className="w-full p-5 bg-gray-50 border border-gray-100 rounded-[2rem] outline-none font-black text-2xl shadow-inner uppercase italic font-black" placeholder="성명" value={form.name} onChange={e => setForm({ ...form, name: e.target.value.toUpperCase() })} required />
         <div className="flex gap-2 font-black italic">
           {['선수', '스태프', '사무국'].map(r => (
             <button key={r} type="button" onClick={() => setForm({ ...form, role: r })} className={`flex-1 py-4 rounded-[1.5rem] font-black border-2 transition-all text-[10px] uppercase italic font-black ${form.role === r ? 'bg-blue-600 text-white border-blue-600 shadow-md font-black italic' : 'bg-white text-gray-400 border-gray-100 font-black italic'}`}>{r}</button>
           ))}
         </div>
         <input className="w-full p-4 bg-gray-50 border border-gray-100 rounded-2xl outline-none font-black text-xs uppercase tracking-widest italic font-black" placeholder="포지션 / 등번호 / 직함" value={form.detail} onChange={e => setForm({ ...form, detail: e.target.value })} />
      </div>
      <div className="space-y-4 pt-4 border-t border-gray-100 font-black italic">
         <h4 className="text-[10px] text-gray-400 uppercase tracking-widest ml-2 italic font-black"><Ruler size={12} className="inline mr-1 font-black" /> 사이즈 데이터 입력</h4>
         <div className="grid grid-cols-2 gap-4 italic tracking-tighter font-black">
            <div className="space-y-2 font-black italic">
               <label className="text-[9px] text-blue-500 ml-2 uppercase italic font-black">SUMMER GEAR</label>
               <input className="w-full p-3 bg-white border border-gray-100 rounded-xl text-[10px] font-black uppercase shadow-inner italic font-black" placeholder="상의/하의" value={form.sizes?.summerTop} onChange={e => setForm({...form, sizes: {...form.sizes, summerTop: e.target.value}})} />
            </div>
            <div className="space-y-2 font-black italic">
               <label className="text-[9px] text-indigo-500 ml-2 uppercase italic font-black">WINTER GEAR</label>
               <input className="w-full p-3 bg-white border border-gray-100 rounded-xl text-[10px] font-black uppercase shadow-inner italic font-black" placeholder="상의/하의" value={form.sizes?.winterTop} onChange={e => setForm({...form, sizes: {...form.sizes, winterTop: e.target.value}})} />
            </div>
            <div className="col-span-2 space-y-2 font-black italic">
               <label className="text-[9px] text-gray-500 ml-2 uppercase italic font-black">SHOE SIZE (MM)</label>
               <input className="w-full p-4 bg-white border border-gray-100 rounded-2xl text-xs font-black uppercase shadow-inner italic font-black" placeholder="신발 사이즈 입력" value={form.sizes?.shoeSize} onChange={e => setForm({...form, sizes: {...form.sizes, shoeSize: e.target.value}})} />
            </div>
         </div>
      </div>
      <button disabled={isSaving} onClick={() => onSave(form)} className="w-full py-6 bg-blue-600 text-white rounded-[2.5rem] font-black shadow-xl uppercase transition-all flex items-center justify-center gap-2 text-xl italic font-black font-black italic">
         {isSaving ? <Loader2 className="animate-spin font-black italic" size={24} /> : <Check size={24} />} 인원 정보 저장
      </button>
    </div>
  );
}

// --- 하위 폼 컴포넌트: 지급/입고 처리 ---

function TxForm({ type, data, people, onAction, isSaving }) {
  const [txForm, setTxForm] = useState({ 
    itemId: data?.id, itemName: data?.name, 
    size: Object.keys(data?.sizes || {})[0], quantity: 1, 
    personId: '', personName: '', personSearch: '', 
    date: new Date().toISOString().split('T')[0] 
  });
  
  const filteredPeople = useMemo(() => {
    return (people || []).filter(p => (p.name || '').toUpperCase().includes(txForm.personSearch.toUpperCase()))
                          .sort((a,b) => (a.name || '').localeCompare(b.name || ''));
  }, [people, txForm.personSearch]);

  return (
    <div className="space-y-8 text-left font-black italic font-black italic font-black italic font-black italic font-black italic font-black italic font-black italic">
      <div className={`p-8 rounded-[3.5rem] text-center shadow-xl italic ${type === 'IN' ? 'bg-gray-900 font-black' : 'bg-blue-600 font-black'}`}>
        <p className="text-[10px] uppercase text-white/60 mb-1 tracking-widest font-black italic uppercase font-black italic font-black italic">PROCESS ITEM</p>
        <p className="text-2xl text-white font-black uppercase tracking-tighter leading-none italic font-black italic font-black italic font-black italic">{txForm.itemName || "Unnamed"}</p>
      </div>
      <div className="space-y-4 font-black italic font-black italic font-black italic font-black italic font-black italic">
        <label className="text-[10px] text-gray-400 ml-2 uppercase tracking-widest italic font-black italic">처리 일자</label>
        <input type="date" className="w-full p-5 bg-gray-50 border border-gray-100 rounded-3xl font-black outline-none shadow-inner text-blue-600 focus:ring-4 focus:ring-blue-50 italic font-black italic font-black italic font-black italic" value={txForm.date} onChange={e => setTxForm({ ...txForm, date: e.target.value })} />
      </div>
      <div className="grid grid-cols-2 gap-4 font-black italic font-black italic font-black italic font-black italic font-black italic">
        <div className="space-y-2 font-black italic font-black italic font-black italic font-black italic">
           <label className="text-[10px] text-gray-400 ml-2 uppercase italic font-black italic">사이즈</label>
           <select className="w-full p-5 bg-gray-50 border border-gray-100 rounded-3xl font-black outline-none shadow-sm uppercase appearance-none italic font-black italic font-black italic" value={txForm.size} onChange={e => setTxForm({ ...txForm, size: e.target.value })}>
             {Object.keys(data?.sizes || {}).map(s => <option key={s} value={s}>{s}</option>)}
           </select>
        </div>
        <div className="space-y-2 font-black italic font-black italic font-black italic font-black italic">
           <label className="text-[10px] text-gray-400 ml-2 uppercase italic font-black italic">수량 (EA)</label>
           <input type="number" min="1" className="w-full p-5 bg-gray-50 border border-gray-100 rounded-3xl font-black outline-none text-center shadow-sm text-xl italic font-black leading-none font-black italic font-black italic font-black italic" value={txForm.quantity} onChange={e => setTxForm({ ...txForm, quantity: parseInt(e.target.value) || 1 })} />
        </div>
      </div>
      {type === 'OUT' && (
        <div className="space-y-4 font-black italic font-black italic font-black italic font-black italic font-black italic font-black italic">
          <label className="text-[10px] text-gray-400 ml-2 uppercase tracking-widest italic font-black italic">지급 대상 검색</label>
          <div className="relative font-black italic font-black italic font-black italic font-black italic font-black italic font-black italic">
            <Search className="absolute left-4 top-1/2 -translate-y-1/2 text-gray-300 font-black italic font-black italic font-black italic font-black italic" size={16} />
            <input type="text" placeholder="이름 검색..." className="w-full pl-12 pr-6 py-4 bg-gray-50 border border-gray-100 rounded-2xl outline-none font-black uppercase text-xs shadow-inner italic font-black italic font-black italic" value={txForm.personSearch} onChange={e => setTxForm({ ...txForm, personSearch: e.target.value })} />
          </div>
          <div className="grid grid-cols-2 gap-2 max-h-[160px] overflow-y-auto no-scrollbar pt-1 pb-1 font-black italic font-black italic font-black italic font-black italic">
            {filteredPeople.map(p => (
              <button key={p.id} type="button" onClick={() => setTxForm({ ...txForm, personId: p.id, personName: p.name })} className={`p-4 rounded-2xl border-2 font-black transition-all text-[10px] uppercase tracking-widest italic font-black italic font-black italic font-black italic font-black italic ${txForm.personId === p.id ? 'border-blue-600 bg-blue-50 text-blue-900 shadow-md font-black italic font-black italic font-black italic font-black italic' : 'border-gray-50 bg-gray-50 text-gray-400 font-black italic font-black italic font-black italic'}`}>
                {p.name}
              </button>
            ))}
          </div>
        </div>
      )}
      <button disabled={isSaving || (type === 'OUT' && !txForm.personId)} onClick={() => onAction(type, txForm)} className={`w-full py-7 text-white rounded-[2.5rem] font-black shadow-2xl transition-all active:scale-95 text-xl italic font-black italic font-black italic font-black italic font-black italic font-black italic font-black italic ${type === 'IN' ? 'bg-gray-900 hover:bg-black font-black italic font-black italic font-black italic font-black italic' : 'bg-blue-600 hover:bg-blue-700 disabled:bg-gray-200 font-black italic font-black italic font-black italic font-black italic'} font-black italic font-black italic font-black italic font-black italic font-black italic`}>
        {isSaving ? <Loader2 className="animate-spin font-black italic font-black italic" size={28} /> : <Check size={28} strokeWidth={3} />} {type === 'IN' ? '입고 완료' : '지급 완료'}
      </button>
    </div>
  );
}