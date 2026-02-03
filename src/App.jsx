import React, { useState, useEffect } from 'react';
import { initializeApp } from 'firebase/app';
import { 
  getFirestore, 
  collection, 
  doc, 
  getDoc, 
  onSnapshot, 
  updateDoc, 
  addDoc, 
  deleteDoc,
  serverTimestamp 
} from 'firebase/firestore';
import { 
  getAuth, 
  signInAnonymously, 
  onAuthStateChanged 
} from 'firebase/auth';
import { 
  Search, Plus, Package, Users, History, 
  Download, X, Edit2, Trash2, ArrowDownRight, ArrowUpRight, 
  Image as ImageIcon, Upload, Printer, Heart, Loader2, RefreshCw,
  Lock, ShieldCheck, AlertCircle, FileText
} from 'lucide-react';

/**
 * [1단계] 파이어베이스 설정값 (본인 설정 유지)
 */
const firebaseConfig = {
  apiKey: "AIzaSyD7IqaPbONX2k2COy8SZ7xPDcrL2p0qJa8",
  authDomain: "skywalkers-inventory.firebaseapp.com",
  projectId: "skywalkers-inventory",
  storageBucket: "skywalkers-inventory.firebasestorage.app",
  messagingSenderId: "178016372837",
  appId: "1:178016372837:web:0d8437c4fb4d2ecdeede8c",
  measurementId: "G-NEMSVMPL97"
};

// 안전한 초기화
const app = initializeApp(firebaseConfig);
const auth = getAuth(app);
const db = getFirestore(app);

// 보안 규칙과 일치하는 앱 고유 ID
const appId = "skywalkers_inventory_pro"; 

export default function App() {
  const [user, setUser] = useState(null);
  const [step, setStep] = useState(1); // 1:인증, 2:안정화, 3:동기화, 4:완료, -1:에러
  const [activeTab, setActiveTab] = useState('inventory');
  const [errorMessage, setErrorMessage] = useState("");
  
  const [items, setItems] = useState([]);
  const [people, setPeople] = useState([]);
  const [transactions, setTransactions] = useState([]);
  const [searchTerm, setSearchTerm] = useState('');
  
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [modalType, setModalType] = useState('item'); 
  const [editingData, setEditingData] = useState(null);

  // 엑셀 라이브러리 동적 로드
  useEffect(() => {
    if (window.XLSX) return;
    const script = document.createElement('script');
    script.src = "https://cdn.sheetjs.com/xlsx-0.20.0/package/dist/xlsx.full.min.js";
    script.async = true;
    document.body.appendChild(script);
  }, []);

  /**
   * [2단계] 보안 인증 및 세션 안정화 (권한 오류 방지)
   */
  useEffect(() => {
    let timer;
    const initAuth = async () => {
      try {
        if (!auth.currentUser) await signInAnonymously(auth);
      } catch (err) {
        setErrorMessage("인증 서버 연결 실패: " + err.message);
        setStep(-1);
      }
    };
    initAuth();

    const unsubscribe = onAuthStateChanged(auth, (currentUser) => {
      if (currentUser) {
        setUser(currentUser);
        setStep(2);
        // 중요: 익명 로그인이 데이터베이스 서버에 전파되도록 5초간 대기
        timer = setTimeout(() => setStep(3), 5000);
      }
    });
    return () => {
      unsubscribe();
      if (timer) clearTimeout(timer);
    };
  }, []);

  /**
   * [3단계] 데이터 실시간 연결 (보안 대기 후 실행)
   */
  useEffect(() => {
    if (step < 3 || !user) return;
    const getCol = (name) => collection(db, 'artifacts', appId, 'public', 'data', name);

    // 1. 품목 리스너
    const unsubItems = onSnapshot(getCol('inventory'), 
      (snap) => {
        setItems(snap.docs.map(d => ({ id: d.id, ...d.data() })));
        if (step === 3) setStep(4);
      },
      (err) => { setErrorMessage("데이터 접근 권한 거부: " + err.message); setStep(-1); }
    );

    // 2. 인원 리스너
    const unsubPeople = onSnapshot(getCol('people'), (snap) => {
      setPeople(snap.docs.map(d => ({ id: d.id, ...d.data() })));
    });

    // 3. 기록 리스너
    const unsubTx = onSnapshot(getCol('history'), (snap) => {
      const data = snap.docs.map(d => ({ id: d.id, ...d.data() }));
      setTransactions(data.sort((a, b) => (b.timestamp?.seconds || 0) - (a.timestamp?.seconds || 0)));
    });

    return () => { unsubItems(); unsubPeople(); unsubTx(); };
  }, [user, step]);

  // --- 주요 기능 구현 ---

  const handleSaveItem = async (formData) => {
    try {
      const colRef = collection(db, 'artifacts', appId, 'public', 'data', 'inventory');
      if (editingData?.id) {
        await updateDoc(doc(db, 'artifacts', appId, 'public', 'data', 'inventory', editingData.id), formData);
      } else {
        await addDoc(colRef, { ...formData, createdAt: serverTimestamp() });
      }
      setIsModalOpen(false);
      setEditingData(null);
    } catch (e) { alert("저장 권한이 없습니다."); }
  };

  const handleSavePerson = async (formData) => {
    try {
      const colRef = collection(db, 'artifacts', appId, 'public', 'data', 'people');
      if (editingData?.id) {
        await updateDoc(doc(db, 'artifacts', appId, 'public', 'data', 'people', editingData.id), formData);
      } else {
        await addDoc(colRef, formData);
      }
      setIsModalOpen(false);
      setEditingData(null);
    } catch (e) { alert("저장 권한이 없습니다."); }
  };

  const handleTransaction = async (type, data) => {
    const { itemId, size, quantity, personId, personName, itemName } = data;
    try {
      const itemRef = doc(db, 'artifacts', appId, 'public', 'data', 'inventory', itemId);
      const historyCol = collection(db, 'artifacts', appId, 'public', 'data', 'history');
      const qtyChange = type === 'IN' ? quantity : -quantity;
      const itemSnap = await getDoc(itemRef);
      
      if (itemSnap.exists()) {
        const sizes = itemSnap.data().sizes || {};
        const newQty = (sizes[size] || 0) + qtyChange;
        if (type === 'OUT' && newQty < 0) return alert("재고가 부족합니다.");
        
        await updateDoc(itemRef, { [`sizes.${size}`]: newQty });
        await addDoc(historyCol, { 
          type, itemId, itemName, size, quantity, 
          personId, personName, timestamp: serverTimestamp() 
        });
        setIsModalOpen(false);
        setEditingData(null);
      }
    } catch (e) { alert("거래 권한이 없습니다."); }
  };

  // 삭제 기능
  const handleDelete = async (col, id) => {
    if (window.confirm("정말 삭제하시겠습니까? 삭제된 데이터는 복구할 수 없습니다.")) {
      try {
        await deleteDoc(doc(db, 'artifacts', appId, 'public', 'data', col, id));
      } catch (e) { alert("삭제 권한이 없습니다."); }
    }
  };

  const exportToExcel = () => {
    if (!window.XLSX) return alert("엑셀 로딩 중...");
    let data = [];
    items.forEach(item => {
      Object.entries(item.sizes || {}).forEach(([s, q]) => {
        data.push({ "카테고리": item.category, "품목명": item.name, "위치": item.location, "사이즈": s, "수량": q });
      });
    });
    const ws = window.XLSX.utils.json_to_sheet(data);
    const wb = window.XLSX.utils.book_new();
    window.XLSX.utils.book_append_sheet(wb, ws, "Skywalkers");
    window.XLSX.writeFile(wb, `Stock_${new Date().toLocaleDateString()}.xlsx`);
  };

  const exportToPDF = () => { window.print(); };

  // --- 화면 렌더링 ---

  if (step < 4) {
    return (
      <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center', height: '100vh', backgroundColor: '#f9fafb', textAlign: 'center' }}>
        {step === -1 ? (
          <div style={{ maxWidth: '400px', backgroundColor: 'white', padding: '40px', borderRadius: '30px', boxShadow: '0 20px 25px -5px rgba(0, 0, 0, 0.1)' }}>
            <AlertCircle size={64} color="#ef4444" style={{ margin: '0 auto 20px' }} />
            <h2 style={{ fontSize: '24px', fontWeight: '900' }}>보안 연결 오류</h2>
            <p style={{ fontSize: '14px', color: '#6b7280', marginBottom: '30px' }}>{errorMessage}</p>
            <button onClick={() => window.location.reload()} style={{ width: '100%', padding: '15px', backgroundColor: '#4f46e5', color: 'white', border: 'none', borderRadius: '15px', fontWeight: 'bold', cursor: 'pointer' }}>새로고침</button>
          </div>
        ) : (
          <div>
            <Loader2 size={60} color="#4f46e5" className="animate-spin" style={{ margin: '0 auto 20px' }} />
            <h1 style={{ fontSize: '24px', fontWeight: '900', fontStyle: 'italic', color: '#111827' }}>SKYWALKERS INVENTORY</h1>
            <p style={{ color: '#9ca3af', fontSize: '12px', fontWeight: 'bold', letterSpacing: '1px' }}>SYSTEM STABILIZING...</p>
            <div style={{ width: '200px', height: '4px', backgroundColor: '#e5e7eb', borderRadius: '10px', margin: '30px auto', overflow: 'hidden' }}>
              <div style={{ height: '100%', backgroundColor: '#4f46e5', width: `${(step/4)*100}%`, transition: 'width 1s' }}></div>
            </div>
          </div>
        )}
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-gray-50 text-gray-900 font-sans pb-20 selection:bg-indigo-100">
      {/* HEADER */}
      <header className="bg-white border-b border-gray-200 sticky top-0 z-30 p-6 shadow-sm print:hidden">
        <div className="max-w-5xl mx-auto flex flex-col items-center">
          <div className="flex items-center gap-3 mb-2">
             <div className="w-10 h-10 bg-indigo-600 rounded-2xl flex items-center justify-center text-white shadow-lg shadow-indigo-200"><Package size={20} /></div>
             <h1 className="text-2xl font-black italic uppercase tracking-tighter">
               HYUNDAI CAPITAL <span className="text-indigo-600">SKYWALKERS</span>
             </h1>
          </div>
          <div className="flex gap-2 mt-6 bg-gray-100 p-1 rounded-2xl w-full max-w-sm border border-gray-200/50">
            {['inventory', 'people', 'history'].map(t => (
              <button key={t} onClick={() => setActiveTab(t)} className={`flex-1 py-3 rounded-xl text-xs font-black transition-all ${activeTab === t ? 'bg-white text-indigo-600 shadow-md transform scale-105' : 'text-gray-400'}`}>
                {t === 'inventory' ? '재고현황' : t === 'people' ? '인원관리' : '지급기록'}
              </button>
            ))}
          </div>
        </div>
      </header>

      {/* MAIN CONTENT */}
      <main className="max-w-5xl mx-auto px-4 py-10">
        {/* 상단 버튼 바 */}
        <div className="mb-10 flex flex-col sm:flex-row gap-4 print:hidden">
          <div className="relative flex-grow group">
            <Search className="absolute left-4 top-1/2 -translate-y-1/2 text-gray-300 group-focus-within:text-indigo-500 transition-colors" size={20} />
            <input type="text" placeholder="검색..." className="w-full pl-12 pr-4 py-4 bg-white border border-gray-200 rounded-2xl outline-none font-bold shadow-sm focus:ring-4 focus:ring-indigo-50 transition-all" value={searchTerm} onChange={e => setSearchTerm(e.target.value)} />
          </div>
          <div className="flex gap-2">
            <button onClick={exportToExcel} className="p-4 bg-green-600 text-white rounded-2xl shadow-lg hover:bg-green-700 transition-all active:scale-90"><Download size={22}/></button>
            <button onClick={exportToPDF} className="p-4 bg-gray-900 text-white rounded-2xl shadow-lg hover:bg-black transition-all active:scale-90"><Printer size={22}/></button>
            <button onClick={() => {setEditingData(null); setModalType(activeTab === 'inventory' ? 'item' : 'person'); setIsModalOpen(true);}} className="px-8 py-4 bg-indigo-600 text-white rounded-2xl font-black flex items-center gap-2 shadow-xl hover:bg-indigo-700 active:scale-95 transition-all">
              <Plus size={22} /> 등록
            </button>
          </div>
        </div>

        {/* 탭별 내용 */}
        {activeTab === 'inventory' && (
          <div className="grid grid-cols-1 md:grid-cols-2 gap-8 print:grid-cols-1">
            {items.filter(i => (i.name || "").toLowerCase().includes(searchTerm.toLowerCase())).map(item => (
              <div key={item.id} className="bg-white p-8 rounded-[2.5rem] border border-gray-100 shadow-sm hover:shadow-2xl transition-all duration-300 group flex flex-col break-inside-avoid relative">
                {/* 삭제 버튼 (우측 상단) */}
                <button 
                  onClick={() => handleDelete('inventory', item.id)} 
                  className="absolute top-8 right-8 p-2 text-gray-300 hover:text-red-500 hover:bg-red-50 rounded-xl transition-all opacity-0 group-hover:opacity-100 print:hidden"
                >
                  <Trash2 size={20} />
                </button>

                <div className="flex gap-6 mb-6">
                  <div className="w-24 h-24 bg-gray-50 rounded-3xl flex items-center justify-center border border-gray-100 shrink-0">
                    {item.imageUrl ? <img src={item.imageUrl} className="w-full h-full object-cover" alt={item.name} /> : <ImageIcon className="text-gray-200" size={40} />}
                  </div>
                  <div className="flex-grow min-w-0 pr-10">
                    <div className="flex items-center gap-2">
                      <span className="text-[10px] font-black text-indigo-600 bg-indigo-50 px-2 py-0.5 rounded-full uppercase tracking-widest">{item.category}</span>
                      <button onClick={() => {setEditingData(item); setModalType('item'); setIsModalOpen(true);}} className="text-gray-300 hover:text-indigo-600 print:hidden"><Edit2 size={14}/></button>
                    </div>
                    <h3 className="text-2xl font-black truncate mt-2 tracking-tighter text-gray-900">{item.name}</h3>
                    <p className="text-xs text-gray-400 font-bold mt-1 italic">위치: {item.location || '미지정'}</p>
                  </div>
                </div>
                <div className="flex flex-wrap gap-2 mb-8">
                  {Object.entries(item.sizes || {}).map(([s, q]) => (
                    <div key={s} className={`px-4 py-2 rounded-2xl text-[11px] font-black border-2 transition-all ${q === 0 ? 'bg-red-50 border-red-100 text-red-500' : 'bg-gray-50 border-gray-100 text-gray-600'}`}>
                      <span className="text-gray-300 mr-2 uppercase tracking-tighter">{s}</span>{q}
                    </div>
                  ))}
                </div>
                <div className="flex gap-3 mt-auto print:hidden">
                  <button onClick={() => {setEditingData(item); setModalType('stockIn'); setIsModalOpen(true);}} className="flex-1 py-4 bg-gray-900 text-white rounded-2xl text-xs font-black hover:bg-black transition-all">입고</button>
                  <button onClick={() => {setEditingData(item); setModalType('distribute'); setIsModalOpen(true);}} className="flex-1 py-4 bg-indigo-600 text-white rounded-2xl text-xs font-black shadow-lg hover:bg-indigo-700 transition-all">지급</button>
                </div>
              </div>
            ))}
          </div>
        )}

        {activeTab === 'people' && (
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-6">
             {people.filter(p => (p.name || "").includes(searchTerm)).map(p => (
               <div key={p.id} className="bg-white p-6 rounded-[2.5rem] border border-gray-100 shadow-sm flex items-center gap-5 group hover:shadow-xl transition-all border-l-[6px] border-l-indigo-600 relative">
                 <div className="w-12 h-12 bg-indigo-50 rounded-xl flex items-center justify-center text-indigo-600 font-black text-xl border border-indigo-100">{p.name?.[0]}</div>
                 <div className="flex-grow min-w-0 pr-10">
                   <div className="flex items-center gap-2">
                     <h3 className="font-black text-lg truncate">{p.name}</h3>
                     <span className={`text-[9px] font-black px-2 py-0.5 rounded-full uppercase ${p.role === '선수' ? 'bg-blue-600 text-white' : 'bg-orange-500 text-white'}`}>{p.role}</span>
                   </div>
                   <p className="text-xs text-gray-400 font-bold truncate mt-1 italic">{p.detail}</p>
                 </div>
                 <div className="absolute top-4 right-4 flex gap-1 opacity-0 group-hover:opacity-100 print:hidden">
                   <button onClick={() => {setEditingData(p); setModalType('person'); setIsModalOpen(true);}} className="p-2 text-gray-300 hover:text-indigo-600 transition-colors"><Edit2 size={14}/></button>
                   <button onClick={() => handleDelete('people', p.id)} className="p-2 text-gray-300 hover:text-red-500 transition-colors"><Trash2 size={14}/></button>
                 </div>
               </div>
             ))}
          </div>
        )}

        {activeTab === 'history' && (
          <div className="bg-white rounded-[3rem] border border-gray-100 overflow-hidden shadow-xl">
             <div className="overflow-x-auto">
               <table className="w-full text-left text-sm">
                 <thead>
                   <tr className="bg-gray-900 text-white font-black uppercase italic tracking-widest text-[10px]">
                     <th className="px-8 py-6">일시</th>
                     <th className="px-8 py-6 text-center">유형</th>
                     <th className="px-8 py-6">품목 정보</th>
                     <th className="px-8 py-6">대상</th>
                     <th className="px-8 py-6 text-right">수량</th>
                   </tr>
                 </thead>
                 <tbody className="divide-y divide-gray-50 font-bold">
                   {transactions.map(tx => (
                     <tr key={tx.id} className="hover:bg-indigo-50/50 transition-colors">
                       <td className="px-8 py-5 text-gray-400 text-xs">{tx.timestamp?.toDate().toLocaleString('ko-KR', { month: 'numeric', day: 'numeric', hour: '2-digit', minute: '2-digit' }) || '방금 전'}</td>
                       <td className="px-8 py-5 text-center">
                         <span className={`px-3 py-1 rounded-full text-[9px] font-black uppercase ${tx.type === 'IN' ? 'bg-green-100 text-green-700' : 'bg-blue-100 text-blue-700'}`}>
                           {tx.type === 'IN' ? '입고' : '지급'}
                         </span>
                       </td>
                       <td className="px-8 py-5"><span className="text-gray-900 font-black">{tx.itemName}</span> <span className="text-indigo-600 ml-1 text-xs font-black">({tx.size})</span></td>
                       <td className="px-8 py-5 text-gray-500">{tx.personName || '관리자'}</td>
                       <td className="px-8 py-5 text-right font-black text-xl text-gray-900">{tx.quantity}</td>
                     </tr>
                   ))}
                 </tbody>
               </table>
             </div>
          </div>
        )}
      </main>

      {/* FOOTER */}
      <footer className="py-10 text-center text-[10px] font-black text-gray-300 uppercase tracking-[0.5em] print:hidden">
        MADE BY <span className="text-indigo-400">네바아빠</span> <Heart size={10} className="inline fill-indigo-400 animate-pulse mx-2" />
        <div className="mt-2 opacity-30 text-[8px]">UID: {user?.uid}</div>
      </footer>

      {/* MODALS */}
      {isModalOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-gray-900/60 backdrop-blur-md animate-in fade-in duration-300">
           <div className="bg-white rounded-[4rem] w-full max-w-md p-12 relative shadow-2xl animate-in zoom-in-95 duration-300 max-h-[90vh] overflow-y-auto border border-gray-100">
              <button onClick={() => {setIsModalOpen(false); setEditingData(null);}} className="absolute top-10 right-10 p-3 hover:bg-gray-100 rounded-3xl transition-all border border-gray-100 shadow-sm"><X size={20}/></button>
              <h2 className="text-3xl font-black mb-10 italic uppercase tracking-tighter text-indigo-900 leading-none">
                {modalType === 'item' ? '품목 관리' : modalType === 'person' ? '인원 관리' : '수량 조절'}
              </h2>
              {modalType === 'item' && <ItemForm initialData={editingData} onSave={handleSaveItem} />}
              {modalType === 'person' && <PersonForm initialData={editingData} onSave={handleSavePerson} />}
              {(modalType === 'stockIn' || modalType === 'distribute') && (
                <TxForm type={modalType === 'stockIn' ? 'IN' : 'OUT'} data={editingData} people={people} onAction={handleTransaction} />
              )}
           </div>
        </div>
      )}
    </div>
  );
}

// --- SUB-FORMS ---

function ItemForm({ initialData, onSave }) {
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
        const MAX_W = 300; const scale = MAX_W / img.width;
        canvas.width = MAX_W; canvas.height = img.height * scale;
        canvas.getContext('2d').drawImage(img, 0, 0, canvas.width, canvas.height);
        setForm({ ...form, imageUrl: canvas.toDataURL('image/jpeg', 0.7) });
      };
    };
    reader.readAsDataURL(file);
  };

  return (
    <div className="space-y-8 text-left">
      <div className="flex items-center gap-8">
        <div className="w-24 h-24 bg-gray-50 border-4 border-double border-gray-200 rounded-[2.5rem] flex items-center justify-center overflow-hidden shrink-0 relative cursor-pointer hover:border-indigo-400 transition-colors shadow-inner">
          {form.imageUrl ? <img src={form.imageUrl} className="w-full h-full object-cover" alt="Preview" /> : <Upload className="text-gray-300" />}
          <input type="file" accept="image/*" className="absolute inset-0 opacity-0 cursor-pointer" onChange={handleImg} />
        </div>
        <p className="text-[10px] text-gray-400 font-black leading-relaxed uppercase tracking-tighter italic leading-tight">박스를 클릭하여<br/>물품 사진을 등록하세요.</p>
      </div>
      <input className="w-full p-5 bg-gray-50 border border-gray-100 rounded-3xl outline-none font-black text-lg focus:ring-4 focus:ring-indigo-50 shadow-sm" placeholder="품목 명칭" value={form.name || ""} onChange={e => setForm({ ...form, name: e.target.value })} required />
      <div className="grid grid-cols-2 gap-4">
        <select className="p-4 bg-gray-50 border border-gray-100 rounded-2xl font-black outline-none cursor-pointer shadow-sm" value={form.category || "의류"} onChange={e => setForm({ ...form, category: e.target.value })}>
          {['의류', '장비', '부품', '소모품', '기타'].map(c => <option key={c} value={c}>{c}</option>)}
        </select>
        <input className="p-4 bg-gray-50 border border-gray-100 rounded-2xl font-black outline-none shadow-sm" placeholder="보관 위치" value={form.location || ""} onChange={e => setForm({ ...form, location: e.target.value })} />
      </div>
      <div className="space-y-4">
        <div className="flex gap-2">
          <input className="flex-grow p-4 bg-gray-50 border border-gray-100 rounded-2xl font-black outline-none uppercase shadow-sm" placeholder="사이즈 추가 (XL, 100...)" value={newSize} onChange={e => setNewSize(e.target.value.toUpperCase())} />
          <button onClick={() => { if (newSize && !form.sizes[newSize]) { setForm({ ...form, sizes: { ...form.sizes, [newSize]: 0 } }); setNewSize(''); } }} className="px-6 bg-gray-900 text-white rounded-2xl font-black active:scale-95 transition-all shadow-md">추가</button>
        </div>
        <div className="flex flex-wrap gap-2">
          {Object.keys(form.sizes || {}).map(s => (
            <span key={s} className="flex items-center gap-2 px-3 py-1.5 bg-indigo-50 text-indigo-700 rounded-xl text-[10px] font-black border border-indigo-100 uppercase shadow-sm">
              {s} <button onClick={() => { const ns = { ...form.sizes }; delete ns[s]; setForm({ ...form, sizes: ns }); }}><X size={14} /></button>
            </span>
          ))}
        </div>
      </div>
      <button onClick={() => onSave(form)} className="w-full py-6 bg-indigo-600 text-white rounded-[2rem] font-black shadow-2xl uppercase active:scale-[0.98] transition-all text-xl tracking-tighter">저장 완료</button>
    </div>
  );
}

function PersonForm({ initialData, onSave }) {
  const [form, setForm] = useState(initialData || { name: '', role: '선수', detail: '' });
  return (
    <div className="space-y-8 text-left">
      <input className="w-full p-6 bg-gray-50 border border-gray-100 rounded-[2.5rem] outline-none font-black text-xl focus:ring-4 focus:ring-indigo-50 shadow-sm" placeholder="성명 입력" value={form.name || ""} onChange={e => setForm({ ...form, name: e.target.value })} required />
      <div className="flex gap-3">
        {['선수', '스태프'].map(r => (
          <button key={r} onClick={() => setForm({ ...form, role: r })} className={`flex-1 py-5 rounded-[2rem] font-black border-2 transition-all ${form.role === r ? 'bg-indigo-600 text-white border-indigo-600 shadow-xl scale-105' : 'bg-white text-gray-400 border-gray-100'}`}>{r}</button>
        ))}
      </div>
      <input className="w-full p-6 bg-gray-50 border border-gray-100 rounded-[2.5rem] outline-none font-black shadow-inner focus:ring-4 focus:ring-indigo-50" placeholder="상세 정보 (포지션/부서 등)" value={form.detail || ""} onChange={e => setForm({ ...form, detail: e.target.value })} />
      <button onClick={() => onSave(form)} className="w-full py-6 bg-indigo-600 text-white rounded-[2.5rem] font-black shadow-2xl hover:bg-indigo-700 active:scale-95 transition-all text-xl uppercase tracking-widest">등록 확인</button>
    </div>
  );
}

function TxForm({ type, data, people, onAction }) {
  const [txForm, setTxForm] = useState({ 
    itemId: data?.id || data?.itemId || "", 
    itemName: data?.name || data?.itemName || "", 
    size: (data?.sizes ? Object.keys(data.sizes)[0] : "") || "", 
    quantity: 1, 
    personId: '', 
    personName: '' 
  });
  const slist = data?.sizes ? Object.keys(data.sizes) : [];

  return (
    <div className="space-y-8">
      <div className="bg-indigo-50 p-8 rounded-[3rem] border border-indigo-100 font-bold text-center shadow-inner">
        <p className="text-[10px] uppercase text-indigo-400 font-black tracking-widest mb-1 italic">Selected Item</p>
        <p className="text-2xl text-indigo-900 font-black uppercase tracking-tighter leading-none">{txForm.itemName}</p>
      </div>
      <div className="grid grid-cols-2 gap-4">
        <div className="space-y-2 text-left">
           <label className="text-[10px] font-black text-gray-400 ml-2 uppercase tracking-widest">Size</label>
           <select className="w-full p-5 bg-gray-50 border border-gray-100 rounded-3xl font-black outline-none cursor-pointer appearance-none shadow-sm" value={txForm.size} onChange={e => setTxForm({ ...txForm, size: e.target.value })}>
             {slist.map(s => <option key={s} value={s}>{s}</option>)}
           </select>
        </div>
        <div className="space-y-2 text-left">
           <label className="text-[10px] font-black text-gray-400 ml-2 uppercase tracking-widest">Qty</label>
           <input type="number" min="1" className="w-full p-5 bg-gray-50 border border-gray-100 rounded-3xl font-black outline-none shadow-sm focus:ring-4 focus:ring-indigo-50" value={txForm.quantity} onChange={e => setTxForm({ ...txForm, quantity: parseInt(e.target.value) || 0 })} />
        </div>
      </div>
      {type === 'OUT' && (
        <div className="space-y-2 text-left">
          <label className="text-[10px] font-black text-gray-400 ml-2 uppercase tracking-widest">Recipient</label>
          <select className="w-full p-5 bg-gray-50 border border-gray-100 rounded-3xl font-black outline-none cursor-pointer text-indigo-600 shadow-sm" value={txForm.personId} 
            onChange={e => { 
              const p = (people || []).find(x => x.id === e.target.value); 
              setTxForm({ ...txForm, personId: e.target.value, personName: p ? p.name : '' }); 
            }}>
            <option value="">지급 대상을 선택하세요</option>
            {(people || []).sort((a,b) => (a.name || "").localeCompare(b.name || "")).map(p => <option key={p.id} value={p.id}>{p.name} ({p.role})</option>)}
          </select>
        </div>
      )}
      <button disabled={type === 'OUT' && !txForm.personId} onClick={() => onAction(type, txForm)} className={`w-full py-7 text-white rounded-[3rem] font-black shadow-2xl transition-all active:scale-[0.98] text-xl ${type === 'IN' ? 'bg-gray-900 hover:bg-black' : 'bg-indigo-600 disabled:bg-gray-200 shadow-indigo-100'}`}>
        {type === 'IN' ? '입고 완료' : '지급 완료'}
      </button>
    </div>
  );
}