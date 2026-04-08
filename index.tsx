
import React, { useState, useEffect, useMemo, useCallback, useRef } from 'react';
import { createRoot } from 'react-dom/client';
import { 
  Home, 
  TrendingUp, 
  DollarSign, 
  PieChart, 
  CheckCircle2, 
  Circle,
  Info,
  Calculator,
  HardHat,
  Plus,
  Edit2,
  Trash2,
  Save,
  X,
  Settings2,
  Receipt,
  Calendar,
  AlertCircle,
  Cloud,
  RefreshCw,
  Copy,
  ExternalLink,
  Link2,
  ArrowDownCircle,
  ArrowUpCircle,
  Wallet,
  Image as ImageIcon,
  Camera,
  Upload,
  Loader2,
  FileText,
  Clock
} from 'lucide-react';
import { GHB_SCHEDULE as INITIAL_GHB, T15_SCHEDULE as INITIAL_T15, PROJECT_DATA as INITIAL_PROJECT } from './constants';
import { PaymentStage, ProjectSummary, ExtraExpense } from './types';

// ==========================================
// การตั้งค่าการเชื่อมต่อ (ID จากผู้ใช้งาน)
// ==========================================
const SPREADSHEET_ID = '1tEaOvI1jTRn45LILwaN9nDWETkOLnNiMd0r7ZnAUV2U'; 
const IMAGE_FOLDER_ID = '1Vu6bby13uSBVVb-XWDsxU66pzFpL6t_L';
const INITIAL_APP_SCRIPT_URL = 'https://script.google.com/macros/s/AKfycbw7WlVbRl4vJ8YDh0KXaEl61h8MW5ZYnPPEkMftWS0otn5q8_t2FepC_x2HFNktl7gYmg/exec'; 
// ==========================================

const formatCurrency = (amount: number) => {
  return new Intl.NumberFormat('th-TH', {
    style: 'currency',
    currency: 'THB',
    minimumFractionDigits: 2,
  }).format(amount);
};

const formatPercent = (val: number) => `${(val * 100).toFixed(1)}%`;

const APP_SCRIPT_TEMPLATE = `
const SPREADSHEET_ID = '${SPREADSHEET_ID}';
const IMAGE_FOLDER_ID = '${IMAGE_FOLDER_ID}';

function doGet(e) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const result = { project: {}, ghb: [], t15: [], extra: [] };

  try {
    const sheetOverview = getOrCreateSheet(ss, 'ภาพรวม');
    const overviewData = sheetOverview.getDataRange().getValues();
    overviewData.forEach(row => {
      if (row[0] === 'projectName') result.project.projectName = row[1];
      if (row[0] === 'ghbLoanTotal') result.project.ghbLoanTotal = parseFloat(row[1]);
      if (row[0] === 't15ContractTotal') result.project.t15ContractTotal = parseFloat(row[1]);
      if (row[0] === 'difference') result.project.difference = parseFloat(row[1]);
    });

    const sheetGhb = getOrCreateSheet(ss, 'ธอส.');
    const ghbData = sheetGhb.getDataRange().getValues();
    if (ghbData.length > 1) {
      result.ghb = ghbData.slice(1).map(row => ({
        id: row[0].toString(), description: row[1], percentage: parseFloat(row[2]) || 0, amount: parseFloat(row[3]) || 0, isCompleted: row[4] === true || row[4] === 'true', date: row[5] ? row[5].toString() : "", imageUrl: row[6] || ""
      }));
    }

    const sheetT15 = getOrCreateSheet(ss, 'ผู้รับเหมา');
    const t15Data = sheetT15.getDataRange().getValues();
    if (t15Data.length > 1) {
      result.t15 = t15Data.slice(1).map(row => ({
        id: row[0].toString(), description: row[1], percentage: parseFloat(row[2]) || 0, amount: parseFloat(row[3]) || 0, isCompleted: row[4] === true || row[4] === 'true', date: row[5] ? row[5].toString() : "", imageUrl: row[6] || ""
      }));
    }

    const sheetExtra = getOrCreateSheet(ss, 'ค่าใช้จ่ายอื่นๆ');
    const extraData = sheetExtra.getDataRange().getValues();
    if (extraData.length > 1) {
      result.extra = extraData.slice(1).map(row => ({
        id: row[0].toString(), description: row[1], amount: parseFloat(row[2]) || 0, date: row[3], imageUrl: row[4] || ""
      }));
    }
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({status: 'error', error: err.toString()})).setMimeType(ContentService.MimeType.JSON);
  }
  return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    if (data.action === 'uploadImage') {
      const folder = DriveApp.getFolderById(IMAGE_FOLDER_ID);
      const contentType = data.base64.split(',')[0].split(':')[1].split(';')[0];
      const bytes = Utilities.base64Decode(data.base64.split(',')[1]);
      const blob = Utilities.newBlob(bytes, contentType, data.filename || 'upload_' + Date.now());
      const file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      const fileId = file.getId();
      const directUrl = "https://lh3.googleusercontent.com/d/" + fileId;
      return ContentService.createTextOutput(JSON.stringify({status: 'success', url: directUrl})).setMimeType(ContentService.MimeType.JSON);
    }

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheetOverview = getOrCreateSheet(ss, 'ภาพรวม');
    sheetOverview.clear();
    sheetOverview.appendRow(['หัวข้อรายการ (Key)', 'ข้อมูล / จำนวนเงิน (บาท)']);
    const overviewRows = [
      ['projectName', data.summary.projectName],
      ['ghbLoanTotal', data.summary.ghbLoanTotal],
      ['t15ContractTotal', data.summary.t15ContractTotal],
      ['difference', data.summary.difference],
      ['--- ข้อมูลการเบิกจ่ายจริง ---', '---'],
      ['ยอดโอนแล้ว (ธอส.)', data.summary.ghbDrawnAmount],
      ['ยอดโอนคงเหลือ (ธอส.)', data.summary.ghbRemaining],
      ['ยอดจ่ายแล้ว (T15)', data.summary.t15PaidAmount],
      ['ยอดจ่ายคงเหลือ (T15)', data.summary.t15Remaining],
      ['รายจ่ายอื่นๆสะสม', data.summary.totalExtraExpenses],
      ['เงินสดคงเหลือปัจจุบัน', data.summary.totalNetBalance],
      ['ความคืบหน้าการเบิกจ่าย (%)', (data.summary.ghbProgress * 100).toFixed(2)],
      ['ความคืบหน้างานก่อสร้าง (%)', (data.summary.t15Progress * 100).toFixed(2)],
      ['อัปเดตล่าสุด', new Date().toLocaleString('th-TH')]
    ];
    sheetOverview.getRange(2, 1, overviewRows.length, 2).setValues(overviewRows);

    const sheetGhb = getOrCreateSheet(ss, 'ธอส.');
    sheetGhb.clear();
    sheetGhb.appendRow(['ID', 'Description', 'Percentage', 'Amount', 'IsCompleted', 'Date', 'ImageUrl']);
    if (data.ghb && data.ghb.length > 0) {
      const rows = data.ghb.map(s => [s.id.toString(), s.description, s.percentage, s.amount, s.isCompleted, s.date || "", s.imageUrl || ""]);
      sheetGhb.getRange(2, 1, rows.length, 7).setValues(rows);
    }

    const sheetT15 = getOrCreateSheet(ss, 'ผู้รับเหมา');
    sheetT15.clear();
    sheetT15.appendRow(['ID', 'Description', 'Percentage', 'Amount', 'IsCompleted', 'Date', 'ImageUrl']);
    if (data.t15 && data.t15.length > 0) {
      const rows = data.t15.map(s => [s.id.toString(), s.description, s.percentage, s.amount, s.isCompleted, s.date || "", s.imageUrl || ""]);
      sheetT15.getRange(2, 1, rows.length, 7).setValues(rows);
    }

    const sheetExtra = getOrCreateSheet(ss, 'ค่าใช้จ่ายอื่นๆ');
    sheetExtra.clear();
    sheetExtra.appendRow(['ID', 'Description', 'Amount', 'Date', 'ImageUrl']);
    if (data.extra && data.extra.length > 0) {
      const rows = data.extra.map(s => [s.id.toString(), s.description, s.amount, s.date, s.imageUrl || ""]);
      sheetExtra.getRange(2, 1, rows.length, 5).setValues(rows);
    }
    return ContentService.createTextOutput(JSON.stringify({status: 'success'})).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({status: 'error', error: err.toString()})).setMimeType(ContentService.MimeType.JSON);
  }
}

function getOrCreateSheet(ss, name) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  return sheet;
}
`;

const Modal = ({ isOpen, onClose, title, children }: { isOpen: boolean, onClose: () => void, title: string, children?: React.ReactNode }) => {
  if (!isOpen) return null;
  return (
    <div className="fixed inset-0 z-[100] flex items-center justify-center p-4 bg-black/50 backdrop-blur-sm animate-in fade-in duration-200">
      <div className="bg-white rounded-2xl w-full max-w-md overflow-hidden shadow-2xl">
        <div className="px-6 py-4 border-b border-gray-100 flex justify-between items-center bg-gray-50">
          <h3 className="font-bold text-gray-900">{title}</h3>
          <button onClick={onClose} className="p-1 hover:bg-gray-200 rounded-full transition-colors"><X size={20}/></button>
        </div>
        <div className="p-6 overflow-y-auto max-h-[80vh]">{children}</div>
      </div>
    </div>
  );
};

const ImagePreview = ({ src, onClear, isUploading }: { src: string, onClear?: () => void, isUploading?: boolean }) => {
  if (!src && !isUploading) return null;
  return (
    <div className="relative mt-2 rounded-xl overflow-hidden border border-gray-200 bg-gray-50 aspect-video group flex items-center justify-center">
      {isUploading ? (
        <div className="flex flex-col items-center gap-2">
          <Loader2 className="animate-spin text-orange-600" size={32} />
          <span className="text-xs font-bold text-gray-500 uppercase">กำลังอัปโหลด...</span>
        </div>
      ) : (
        <>
          <img src={src} alt="Preview" className="w-full h-full object-cover" />
          {onClear && (
            <button 
              onClick={(e) => { e.preventDefault(); onClear(); }}
              className="absolute top-2 right-2 p-1.5 bg-red-500 text-white rounded-full opacity-0 group-hover:opacity-100 transition-opacity"
            >
              <X size={14} />
            </button>
          )}
        </>
      )}
    </div>
  );
};

const StatCard = ({ title, value, icon: Icon, colorClass, onEdit, isEditable, subtitle }: any) => (
  <div className="bg-white rounded-2xl p-5 shadow-sm border border-gray-100 flex flex-col justify-between hover:shadow-md transition-shadow relative group">
    {isEditable && (
      <button 
        onClick={onEdit}
        className="absolute top-4 right-4 p-2 bg-gray-50 text-gray-400 opacity-0 group-hover:opacity-100 hover:text-orange-600 rounded-lg transition-all"
      >
        <Edit2 size={14} />
      </button>
    )}
    <div className="flex justify-between items-start mb-3">
      <div className={`p-2.5 rounded-xl ${colorClass}`}>
        <Icon size={20} />
      </div>
      {subtitle && <span className="text-[10px] text-gray-400 font-bold uppercase tracking-wider">{subtitle}</span>}
    </div>
    <div>
      <h3 className="text-gray-500 text-xs font-medium mb-1">{title}</h3>
      <p className="text-lg font-bold text-gray-900 leading-none">{formatCurrency(value)}</p>
    </div>
  </div>
);

const GroupedStatCard = ({ title, icon: Icon, colorClass, items }: { title: string, icon: any, colorClass: string, items: { label: string, value: number, secondaryLabel?: string }[] }) => (
  <div className="bg-white rounded-2xl p-5 shadow-sm border border-gray-100 hover:shadow-md transition-shadow">
    <div className="flex items-center gap-3 mb-4">
      <div className={`p-2.5 rounded-xl ${colorClass}`}>
        <Icon size={20} />
      </div>
      <h3 className="text-sm font-bold text-gray-700">{title}</h3>
    </div>
    <div className="space-y-4">
      {items.map((item, idx) => (
        <div key={idx} className={`${idx !== 0 ? 'pt-4 border-t border-gray-50' : ''}`}>
          <h4 className="text-gray-500 text-[10px] font-bold uppercase tracking-wider mb-1">{item.label}</h4>
          <p className={`text-lg font-bold ${idx === 0 ? 'text-gray-900' : 'text-gray-500'}`}>{formatCurrency(item.value)}</p>
        </div>
      ))}
    </div>
  </div>
);

const App = () => {
  const [project, setProject] = useState<ProjectSummary>(() => {
    const saved = localStorage.getItem('sabut_project_v2');
    return saved ? JSON.parse(saved) : INITIAL_PROJECT;
  });

  const [ghbSchedule, setGhbSchedule] = useState<PaymentStage[]>(() => {
    const saved = localStorage.getItem('sabut_ghb');
    const data = saved ? JSON.parse(saved) : INITIAL_GHB;
    return data.map((s: any) => ({ ...s, id: s.id.toString(), isCompleted: s.isCompleted ?? false, date: s.date || "", imageUrl: s.imageUrl || "" }));
  });

  const [t15Schedule, setT15Schedule] = useState<PaymentStage[]>(() => {
    const saved = localStorage.getItem('sabut_t15');
    const data = saved ? JSON.parse(saved) : INITIAL_T15;
    return data.map((s: any) => ({ ...s, id: s.id.toString(), isCompleted: s.isCompleted ?? false, date: s.date || "", imageUrl: s.imageUrl || "" }));
  });

  const [extraExpenses, setExtraExpenses] = useState<ExtraExpense[]>(() => {
    const saved = localStorage.getItem('sabut_extra_list');
    return saved ? JSON.parse(saved) : [{ id: '1', description: 'รายจ่ายเบ็ดเตล็ดเริ่มต้น', amount: 39014.00, date: new Date().toISOString().split('T')[0], imageUrl: "" }];
  });

  const [appScriptUrl, setAppScriptUrl] = useState(() => INITIAL_APP_SCRIPT_URL || localStorage.getItem('sabut_app_script_url') || '');
  const [syncStatus, setSyncStatus] = useState<'idle' | 'syncing' | 'success' | 'error'>('idle');
  const [lastSync, setLastSync] = useState<string | null>(() => {
    const saved = localStorage.getItem('sabut_last_sync');
    return saved || null;
  });
  const [isUploading, setIsUploading] = useState(false);

  const [activeTab, setActiveTab] = useState<'overview' | 'ghb' | 't15' | 'extra'>('overview');
  const [isEditMode, setIsEditMode] = useState(false);
  const [modalType, setModalType] = useState<'project' | 'settings' | null>(null);
  const [editingStage, setEditingStage] = useState<{ type: 'ghb' | 't15', data: PaymentStage | null, tempImage?: string } | null>(null);
  const [editingExtra, setEditingExtra] = useState<{ data: ExtraExpense | null, tempImage?: string } | null>(null);

  const ghbCalculatedProgress = useMemo(() => {
    const completedTotal = ghbSchedule.filter(s => s.isCompleted).reduce((acc, s) => acc + s.percentage, 0);
    return completedTotal / 100;
  }, [ghbSchedule]);

  const t15CalculatedProgress = useMemo(() => {
    const completedTotal = t15Schedule.filter(s => s.isCompleted).reduce((acc, s) => acc + s.percentage, 0);
    return completedTotal / 100;
  }, [t15Schedule]);

  const ghbDrawnAmount = useMemo(() => ghbSchedule.filter(s => s.isCompleted).reduce((acc, s) => acc + s.amount, 0), [ghbSchedule]);
  const t15PaidAmount = useMemo(() => t15Schedule.filter(s => s.isCompleted).reduce((acc, s) => acc + s.amount, 0), [t15Schedule]);
  const totalExtraExpenses = useMemo(() => extraExpenses.reduce((acc, e) => acc + e.amount, 0), [extraExpenses]);
  const ghbRemaining = useMemo(() => project.ghbLoanTotal - ghbDrawnAmount, [project.ghbLoanTotal, ghbDrawnAmount]);
  const t15Remaining = useMemo(() => project.t15ContractTotal - t15PaidAmount, [project.t15ContractTotal, t15PaidAmount]);
  const totalNetBalance = useMemo(() => (project.difference - totalExtraExpenses), [project.difference, totalExtraExpenses]);

  const getCurrentThaiTime = () => {
    return new Date().toLocaleString('th-TH', { 
      year: 'numeric', 
      month: 'long', 
      day: 'numeric', 
      hour: '2-digit', 
      minute: '2-digit', 
      second: '2-digit',
      timeZoneName: 'short'
    });
  };

  const fetchFromSheets = useCallback(async (isSilent = false) => {
    if (!appScriptUrl) return;
    if (!isSilent) setSyncStatus('syncing');
    try {
      const response = await fetch(`${appScriptUrl}?t=${Date.now()}`);
      const data = await response.json();
      if (data.status === 'error') throw new Error(data.message || data.error);
      if (data.project) setProject(prev => ({ ...prev, ...data.project }));
      if (data.ghb) setGhbSchedule(data.ghb.map((s: any) => ({...s, id: s.id.toString()})));
      if (data.t15) setT15Schedule(data.t15.map((s: any) => ({...s, id: s.id.toString()})));
      if (data.extra) setExtraExpenses(data.extra.map((e: any) => ({...e, id: e.id.toString()})));
      if (!isSilent) { 
        const time = getCurrentThaiTime();
        setSyncStatus('success'); 
        setLastSync(time);
        localStorage.setItem('sabut_last_sync', time);
      }
    } catch (e) { if (!isSilent) setSyncStatus('error'); }
  }, [appScriptUrl]);

  const pushToSheets = useCallback(async () => {
    if (!appScriptUrl) return;
    setSyncStatus('syncing');
    try {
      const summary = {
        projectName: project.projectName,
        ghbLoanTotal: project.ghbLoanTotal,
        t15ContractTotal: project.t15ContractTotal,
        difference: project.difference,
        ghbDrawnAmount,
        t15PaidAmount,
        totalExtraExpenses,
        totalNetBalance,
        ghbRemaining,
        t15Remaining,
        ghbProgress: ghbCalculatedProgress,
        t15Progress: t15CalculatedProgress
      };
      const payload = { project, summary, ghb: ghbSchedule, t15: t15Schedule, extra: extraExpenses };
      await fetch(appScriptUrl, { method: 'POST', body: JSON.stringify(payload), mode: 'no-cors' });
      const time = getCurrentThaiTime();
      setSyncStatus('success');
      setLastSync(time);
      localStorage.setItem('sabut_last_sync', time);
    } catch (e) { setSyncStatus('error'); }
  }, [appScriptUrl, project, ghbSchedule, t15Schedule, extraExpenses, ghbDrawnAmount, t15PaidAmount, totalExtraExpenses, totalNetBalance, ghbRemaining, t15Remaining, ghbCalculatedProgress, t15CalculatedProgress]);

  useEffect(() => {
    if (appScriptUrl) fetchFromSheets();
  }, [appScriptUrl]);

  useEffect(() => {
    const handler = setTimeout(() => { if (appScriptUrl) pushToSheets(); }, 15000); 
    return () => clearTimeout(handler);
  }, [project, ghbSchedule, t15Schedule, extraExpenses, appScriptUrl]);

  useEffect(() => {
    localStorage.setItem('sabut_project_v2', JSON.stringify(project));
    localStorage.setItem('sabut_ghb', JSON.stringify(ghbSchedule));
    localStorage.setItem('sabut_t15', JSON.stringify(t15Schedule));
    localStorage.setItem('sabut_extra_list', JSON.stringify(extraExpenses));
    localStorage.setItem('sabut_app_script_url', appScriptUrl);
  }, [project, ghbSchedule, t15Schedule, extraExpenses, appScriptUrl]);

  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>, type: 'stage' | 'extra') => {
    const file = e.target.files?.[0];
    if (!file || !appScriptUrl) return;
    setIsUploading(true);
    const reader = new FileReader();
    reader.onloadend = async () => {
      const base64 = reader.result as string;
      try {
        const response = await fetch(appScriptUrl, {
          method: 'POST',
          body: JSON.stringify({ action: 'uploadImage', base64: base64, filename: `house_${Date.now()}_${file.name}` })
        });
        const result = await response.json();
        if (result.status === 'success') {
          if (type === 'stage' && editingStage) setEditingStage({ ...editingStage, tempImage: result.url });
          else if (type === 'extra' && editingExtra) setEditingExtra({ ...editingExtra, tempImage: result.url });
        } else alert('อัปโหลดล้มเหลว: ' + result.error);
      } catch (err) { alert('เกิดข้อผิดพลาดในการเชื่อมต่อ App Script กรุณาตรวจสอบ URL'); } finally { setIsUploading(false); }
    };
    reader.readAsDataURL(file);
  };

  const toggleStageStatus = (type: 'ghb' | 't15', id: string | number) => {
    const stringId = String(id);
    if (type === 'ghb') setGhbSchedule(prev => prev.map(s => String(s.id) === stringId ? { ...s, isCompleted: !s.isCompleted } : s));
    else setT15Schedule(prev => prev.map(s => String(s.id) === stringId ? { ...s, isCompleted: !s.isCompleted } : s));
  };

  const handleSaveStage = (e: React.FormEvent<HTMLFormElement>) => {
    e.preventDefault();
    if (!editingStage) return;
    const formData = new FormData(e.currentTarget);
    const stageData: PaymentStage = {
      id: editingStage.data?.id ? String(editingStage.data.id) : Date.now().toString(),
      description: String(formData.get('description')),
      percentage: Number(formData.get('percentage')),
      amount: Number(formData.get('amount')),
      date: String(formData.get('date')),
      imageUrl: editingStage.tempImage || editingStage.data?.imageUrl || "",
      isCompleted: formData.get('isCompleted') === 'true'
    };
    if (editingStage.type === 'ghb') {
      if (editingStage.data) setGhbSchedule(prev => prev.map(s => String(s.id) === String(stageData.id) ? stageData : s));
      else setGhbSchedule(prev => [...prev, stageData]);
    } else {
      if (editingStage.data) setT15Schedule(prev => prev.map(s => String(s.id) === String(stageData.id) ? stageData : s));
      else setT15Schedule(prev => [...prev, stageData]);
    }
    setEditingStage(null);
  };

  const handleSaveExtra = (e: React.FormEvent<HTMLFormElement>) => {
    e.preventDefault();
    if (!editingExtra) return;
    const formData = new FormData(e.currentTarget);
    const extraData: ExtraExpense = {
      id: editingExtra.data?.id && editingExtra.data.id !== '' ? String(editingExtra.data.id) : Date.now().toString(),
      description: String(formData.get('description')),
      amount: Number(formData.get('amount')),
      date: String(formData.get('date')),
      imageUrl: editingExtra.tempImage || editingExtra.data?.imageUrl || "",
    };
    if (editingExtra.data?.id && editingExtra.data.id !== '') {
      setExtraExpenses(prev => prev.map(e => String(e.id) === String(extraData.id) ? extraData : e));
    } else setExtraExpenses(prev => [...prev, extraData]);
    setEditingExtra(null);
  };

  const deleteStage = (type: 'ghb' | 't15', id: string | number) => {
    if (!window.confirm('ยืนยันการลบรายการนี้?')) return;
    const stringId = String(id);
    if (type === 'ghb') setGhbSchedule(prev => prev.filter(s => String(s.id) !== stringId));
    else setT15Schedule(prev => prev.filter(s => String(s.id) !== stringId));
  };

  const deleteExtra = (id: string | number) => {
    if (!window.confirm('ยืนยันการลบรายจ่ายพิเศษนี้?')) return;
    const stringId = String(id);
    setExtraExpenses(prev => prev.filter(e => String(e.id) !== stringId));
  };

  return (
    <div className="min-h-screen pb-24 bg-slate-50">
      <header className="bg-white border-b border-gray-200 sticky top-0 z-30 shadow-sm">
        <div className="max-w-6xl mx-auto px-4 sm:px-6 py-4 flex flex-col sm:flex-row justify-between items-center gap-4">
          <div className="flex items-center gap-3">
            <div className="bg-orange-600 p-2 rounded-lg text-white shadow-lg shadow-orange-200">
              <Home size={24} />
            </div>
            <div>
              <h1 className="text-xl font-bold text-gray-900">{project.projectName}</h1>
              <div className="flex flex-wrap items-center gap-2 mt-1">
                <button onClick={() => setIsEditMode(!isEditMode)} className={`flex items-center gap-1.5 px-2 py-0.5 rounded-full text-[10px] font-bold uppercase tracking-wider transition-all ${isEditMode ? 'bg-orange-600 text-white shadow-md' : 'bg-gray-100 text-gray-400 hover:bg-gray-200'}`}><HardHat size={10} />{isEditMode ? 'Edit Mode On' : 'View Mode'}</button>
                <button onClick={() => setModalType('settings')} className="flex items-center gap-1.5 px-2 py-0.5 rounded-full text-[10px] font-bold uppercase tracking-wider bg-gray-100 text-gray-400 hover:bg-gray-200 transition-all"><Settings2 size={10} /> Settings</button>
                {appScriptUrl && <div className={`flex items-center gap-1 text-[10px] font-bold uppercase px-2 py-0.5 rounded-full ${syncStatus === 'syncing' ? 'bg-blue-50 text-blue-500 animate-pulse' : 'bg-gray-50 text-gray-400'}`}><Cloud size={10} /> {syncStatus === 'syncing' ? 'Syncing...' : 'Synced'}</div>}
              </div>
            </div>
          </div>
          <div className="flex bg-gray-100 p-1 rounded-xl overflow-x-auto max-w-full">
            {['overview', 'ghb', 't15', 'extra'].map((tab) => (
              <button key={tab} onClick={() => setActiveTab(tab as any)} className={`flex items-center gap-2 px-3 sm:px-4 py-2 rounded-lg text-sm font-medium transition-all shrink-0 ${activeTab === tab ? 'bg-white text-orange-600 shadow-sm' : 'text-gray-500 hover:text-gray-700'}`}>
                {tab === 'overview' && <PieChart size={16} />}
                {tab === 'ghb' && <DollarSign size={16} />}
                {tab === 't15' && <HardHat size={16} />}
                {tab === 'extra' && <Receipt size={16} />}
                {tab === 'overview' ? 'ภาพรวม' : tab === 'ghb' ? 'ธอส.' : tab === 't15' ? 'ผู้รับเหมา' : 'ค่าใช้จ่ายอื่นๆ'}
              </button>
            ))}
          </div>
        </div>
      </header>

      <main className="max-w-6xl mx-auto px-4 sm:px-6 mt-8">
        {activeTab === 'overview' && (
          <div className="space-y-8 animate-in fade-in duration-500">
            <div>
              <h2 className="text-sm font-bold text-gray-400 uppercase tracking-widest mb-4 flex items-center gap-2"><Info size={14} /> ข้อมูลตามสัญญาหลัก</h2>
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4">
                <StatCard title="วงเงินกู้ (ธอส.)" value={project.ghbLoanTotal} icon={DollarSign} colorClass="bg-orange-50 text-orange-600" />
                <StatCard title="วงเงินก่อสร้าง (T15)" value={project.t15ContractTotal} icon={HardHat} colorClass="bg-blue-50 text-blue-600" />
                <StatCard title="ส่วนต่างคงเหลือ (เงินเก็บ)" value={project.difference} icon={Calculator} colorClass="bg-green-50 text-green-600" subtitle="ส่วนต่างรวม"/>
              </div>
            </div>

            <div>
              <h2 className="text-sm font-bold text-gray-400 uppercase tracking-widest mb-4 flex items-center gap-2"><FileText size={14} /> ข้อมูลการเบิกจ่ายจริง</h2>
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4">
                <GroupedStatCard 
                  title="ข้อมูลการเบิกจ่าย ธอส." 
                  icon={ArrowDownCircle} 
                  colorClass="bg-orange-100 text-orange-700"
                  items={[
                    { label: "ยอดโอนแล้ว (ธอส.)", value: ghbDrawnAmount },
                    { label: "ยอดโอนคงเหลือ (ธอส.)", value: ghbRemaining }
                  ]}
                />
                <GroupedStatCard 
                  title="ข้อมูลการจ่ายผู้รับเหมา (T15)" 
                  icon={ArrowUpCircle} 
                  colorClass="bg-blue-100 text-blue-700"
                  items={[
                    { label: "ยอดจ่ายแล้ว (T15)", value: t15PaidAmount },
                    { label: "ยอดจ่ายคงเหลือ (T15)", value: t15Remaining }
                  ]}
                />
                <GroupedStatCard 
                  title="ข้อมูลรายจ่ายอื่นๆและเงินคงเหลือ" 
                  icon={Receipt} 
                  colorClass="bg-red-100 text-red-700"
                  items={[
                    { label: "รายจ่ายอื่นๆสะสม", value: totalExtraExpenses },
                    { label: "เงินสดคงเหลือปัจจุบัน", value: totalNetBalance }
                  ]}
                />
              </div>
            </div>

            <div className="bg-white rounded-2xl p-6 shadow-sm border border-gray-100">
              <h2 className="text-lg font-bold text-gray-900 mb-6 flex items-center gap-2"><PieChart className="text-orange-600" size={20} /> ความคืบหน้าโครงการ</h2>
              <div className="grid grid-cols-1 md:grid-cols-2 gap-8">
                <div>
                  <div className="flex justify-between mb-1 items-center"><span className="text-sm font-medium text-gray-700">การเบิกงวด (GHB)</span><span className="text-sm font-semibold text-orange-600">{formatPercent(ghbCalculatedProgress)}</span></div>
                  <div className="w-full bg-gray-100 rounded-full h-2.5 overflow-hidden"><div className="h-2.5 bg-orange-600 rounded-full transition-all duration-1000" style={{ width: `${ghbCalculatedProgress * 100}%` }}></div></div>
                  <p className="text-[10px] text-gray-400 mt-2">เบิกแล้ว {formatCurrency(ghbDrawnAmount)} / {formatCurrency(project.ghbLoanTotal)}</p>
                </div>
                <div>
                  <div className="flex justify-between mb-1 items-center"><span className="text-sm font-medium text-gray-700">งานก่อสร้าง (T15)</span><span className="text-sm font-semibold text-blue-600">{formatPercent(t15CalculatedProgress)}</span></div>
                  <div className="w-full bg-gray-100 rounded-full h-2.5 overflow-hidden"><div className="h-2.5 bg-blue-600 rounded-full transition-all duration-1000" style={{ width: `${t15CalculatedProgress * 100}%` }}></div></div>
                  <p className="text-[10px] text-gray-400 mt-2">จ่ายแล้ว {formatCurrency(t15PaidAmount)} / {formatCurrency(project.t15ContractTotal)}</p>
                </div>
              </div>
            </div>
          </div>
        )}

        {(activeTab === 'ghb' || activeTab === 't15') && (
          <div className="bg-white rounded-2xl shadow-sm border border-gray-100 overflow-hidden animate-in slide-in-from-bottom-4 duration-500">
            <div className={`p-6 border-b border-gray-100 flex justify-between items-center ${activeTab === 'ghb' ? 'bg-orange-50/50' : 'bg-blue-50/50'}`}>
              <h2 className={`text-xl font-bold ${activeTab === 'ghb' ? 'text-orange-800' : 'text-blue-800'}`}>{activeTab === 'ghb' ? 'งวดการเบิกจ่าย ธอส.' : 'งวดการจ่ายผู้รับเหมา (T15)'}</h2>
              {isEditMode && <button onClick={() => setEditingStage({ type: activeTab as 'ghb' | 't15', data: null })} className="p-3 bg-white text-orange-600 border border-orange-200 rounded-xl hover:bg-orange-50 transition-colors"><Plus size={24} /></button>}
            </div>
            <div className="overflow-x-auto">
              <table className="w-full text-left">
                <thead><tr className="bg-gray-50 text-gray-500 text-xs uppercase font-semibold"><th className="px-6 py-3 w-16 text-center">สถานะ</th><th className="px-6 py-3">ภาพ</th><th className="px-6 py-3">วันที่</th><th className="px-6 py-3">รายละเอียด</th><th className="px-6 py-3 text-right">ยอดเงิน (THB)</th>{isEditMode && <th className="px-6 py-3 text-center">จัดการ</th>}</tr></thead>
                <tbody className="divide-y divide-gray-100">
                  {(activeTab === 'ghb' ? ghbSchedule : t15Schedule).map((stage) => (
                    <tr key={String(stage.id)} className={`hover:bg-gray-50 transition-colors ${stage.isCompleted ? 'bg-green-50/30' : ''}`}>
                      <td className="px-6 py-4 text-center"><button onClick={() => toggleStageStatus(activeTab as 'ghb' | 't15', stage.id)} className={`p-1.5 rounded-full transition-all ${stage.isCompleted ? 'text-green-600 bg-green-100' : 'text-gray-300 bg-gray-50'}`}>{stage.isCompleted ? <CheckCircle2 size={20} /> : <Circle size={20} />}</button></td>
                      <td className="px-6 py-4">{stage.imageUrl ? <img src={stage.imageUrl} className="w-10 h-10 rounded-lg object-cover cursor-pointer border shadow-sm" onClick={() => window.open(stage.imageUrl, '_blank')} /> : <div className="w-10 h-10 rounded-lg border border-dashed flex items-center justify-center text-gray-300"><ImageIcon size={14} /></div>}</td>
                      <td className="px-6 py-4 text-xs text-gray-500">{stage.date || "-"}</td>
                      <td className="px-6 py-4 text-sm font-medium">{stage.description}</td>
                      <td className="px-6 py-4 text-right font-mono font-semibold">{formatCurrency(stage.amount)}</td>
                      {isEditMode && <td className="px-6 py-4 text-center"><div className="flex justify-center gap-2"><button onClick={() => setEditingStage({ type: activeTab as 'ghb' | 't15', data: stage })} className="p-1.5 text-blue-500 hover:bg-blue-50 rounded-lg"><Edit2 size={14}/></button><button onClick={() => deleteStage(activeTab as 'ghb' | 't15', stage.id)} className="p-1.5 text-red-500 hover:bg-red-50 rounded-lg"><Trash2 size={14}/></button></div></td>}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {activeTab === 'extra' && (
          <div className="bg-white rounded-2xl shadow-sm border border-gray-100 overflow-hidden animate-in slide-in-from-bottom-4 duration-500">
            <div className="p-6 border-b border-gray-100 flex justify-between items-center bg-red-50/50">
              <h2 className="text-xl font-bold text-red-800">ค่าใช้จ่ายอื่นๆ</h2>
              <button onClick={() => setEditingExtra({ data: null })} className="p-3 bg-white text-red-600 border border-red-200 rounded-xl hover:bg-red-50 transition-colors"><Plus size={24} /></button>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full text-left">
                <thead><tr className="bg-gray-50 text-gray-500 text-xs uppercase font-semibold"><th className="px-6 py-3">ภาพ</th><th className="px-6 py-3">วันที่</th><th className="px-6 py-3">รายการ</th><th className="px-6 py-3 text-right">ยอดเงิน (THB)</th><th className="px-6 py-3 text-center">จัดการ</th></tr></thead>
                <tbody className="divide-y divide-gray-100">
                  {extraExpenses.map((expense) => (
                    <tr key={String(expense.id)} className="hover:bg-gray-50 transition-colors">
                      <td className="px-6 py-4">{expense.imageUrl ? <img src={expense.imageUrl} className="w-10 h-10 rounded-lg object-cover cursor-pointer border shadow-sm" onClick={() => window.open(expense.imageUrl, '_blank')} /> : <div className="w-10 h-10 rounded-lg border border-dashed flex items-center justify-center text-gray-300"><ImageIcon size={14} /></div>}</td>
                      <td className="px-6 py-4 text-xs text-gray-500">{expense.date}</td>
                      <td className="px-6 py-4 text-sm font-medium">{expense.description}</td>
                      <td className="px-6 py-4 text-right font-mono font-bold text-gray-900">{formatCurrency(expense.amount)}</td>
                      <td className="px-6 py-4 text-center"><div className="flex justify-center gap-2"><button onClick={() => setEditingExtra({ data: expense })} className="p-1.5 text-blue-500 hover:bg-blue-50 rounded-lg"><Edit2 size={14}/></button><button onClick={() => deleteExtra(expense.id)} className="p-1.5 text-red-500 hover:bg-red-50 rounded-lg"><Trash2 size={14}/></button></div></td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}
      </main>

      <Modal isOpen={modalType === 'settings'} onClose={() => setModalType(null)} title="ตั้งค่าการเชื่อมต่อ">
        <div className="space-y-6">
          <div className="p-4 bg-orange-50 rounded-xl border border-orange-100">
            <h4 className="text-sm font-bold text-orange-800 mb-2">Google IDs</h4>
            <div className="space-y-1 text-[10px] break-all"><p>Sheet: {SPREADSHEET_ID}</p><p>Folder: {IMAGE_FOLDER_ID}</p></div>
          </div>
          <div><label className="block text-xs font-bold text-gray-500 uppercase mb-2">App Script Web App URL</label><input type="text" value={appScriptUrl} onChange={(e) => setAppScriptUrl(e.target.value)} placeholder="https://script.google.com/macros/s/.../exec" className="w-full px-4 py-3 bg-gray-50 border border-gray-200 rounded-xl text-sm font-mono" /></div>
          <button onClick={() => navigator.clipboard.writeText(APP_SCRIPT_TEMPLATE).then(() => alert('คัดลอก App Script โค้ดแล้ว!'))} className="w-full py-3 bg-gray-900 text-white font-bold rounded-xl flex items-center justify-center gap-2 hover:bg-black transition-all"><Copy size={18} /> คัดลอก App Script โค้ดใหม่</button>
        </div>
      </Modal>

      <Modal isOpen={!!editingStage} onClose={() => setEditingStage(null)} title={editingStage?.data ? 'แก้ไขงวดงาน' : 'เพิ่มงวดงาน'}>
        <form onSubmit={handleSaveStage} className="space-y-4">
          <div><label className="block text-xs font-bold text-gray-500 uppercase mb-1">วันที่</label><input name="date" type="date" defaultValue={editingStage?.data?.date} className="w-full px-4 py-2 bg-gray-50 border border-gray-200 rounded-xl" /></div>
          <div><label className="block text-xs font-bold text-gray-500 uppercase mb-1">รายละเอียด</label><input name="description" defaultValue={editingStage?.data?.description} className="w-full px-4 py-2 bg-gray-50 border border-gray-200 rounded-xl" required /></div>
          <div className="grid grid-cols-2 gap-4">
            <div><label className="block text-xs font-bold text-gray-500 uppercase mb-1">เปอร์เซ็นต์ (%)</label><input name="percentage" type="number" step="0.1" defaultValue={editingStage?.data?.percentage} className="w-full px-4 py-2 bg-gray-50 border border-gray-200 rounded-xl" required /></div>
            <div><label className="block text-xs font-bold text-gray-500 uppercase mb-1">ยอดเงิน (THB)</label><input name="amount" type="number" defaultValue={editingStage?.data?.amount} className="w-full px-4 py-2 bg-gray-50 border border-gray-200 rounded-xl" required /></div>
          </div>
          <div><label className="block text-xs font-bold text-gray-500 uppercase mb-1">สถานะ</label><select name="isCompleted" defaultValue={String(editingStage?.data?.isCompleted || false)} className="w-full px-4 py-2 bg-gray-50 border border-gray-200 rounded-xl"><option value="false">ยังไม่ดำเนินการ</option><option value="true">ดำเนินการแล้ว</option></select></div>
          <div>
            <label className="block text-xs font-bold text-gray-500 uppercase mb-1">รูปภาพหลักฐาน</label>
            <label className="w-full h-12 border-2 border-dashed border-gray-200 rounded-xl flex items-center justify-center gap-2 text-sm text-gray-400 cursor-pointer hover:bg-gray-50 transition-colors"><Camera size={18} /> {isUploading ? 'กำลังอัปโหลด...' : 'อัปโหลดรูปภาพ'}<input type="file" accept="image/*" className="hidden" disabled={isUploading || !appScriptUrl} onChange={(e) => handleFileChange(e, 'stage')} /></label>
            <ImagePreview src={editingStage?.tempImage || editingStage?.data?.imageUrl || ""} onClear={() => setEditingStage({ ...editingStage!, tempImage: "" })} isUploading={isUploading} />
          </div>
          <button type="submit" disabled={isUploading} className="w-full py-3 bg-orange-600 text-white font-bold rounded-xl shadow-lg hover:bg-orange-700 transition-all flex items-center justify-center gap-2 mt-4 disabled:opacity-50"><Save size={18} /> บันทึกงวดงาน</button>
        </form>
      </Modal>

      <Modal isOpen={!!editingExtra} onClose={() => setEditingExtra(null)} title={editingExtra?.data?.id ? 'แก้ไขรายจ่ายอื่นๆ' : 'เพิ่มรายจ่ายอื่นๆ'}>
        <form onSubmit={handleSaveExtra} className="space-y-4">
          <div><label className="block text-xs font-bold text-gray-500 uppercase mb-1">วันที่จ่าย</label><input name="date" type="date" defaultValue={editingExtra?.data?.date || new Date().toISOString().split('T')[0]} className="w-full px-4 py-2 bg-gray-50 border border-gray-200 rounded-xl" required /></div>
          <div><label className="block text-xs font-bold text-gray-500 uppercase mb-1">รายละเอียด</label><input name="description" defaultValue={editingExtra?.data?.description} className="w-full px-4 py-2 bg-gray-50 border border-gray-200 rounded-xl" required /></div>
          <div><label className="block text-xs font-bold text-gray-500 uppercase mb-1">จำนวนเงิน (THB)</label><input name="amount" type="number" defaultValue={editingExtra?.data?.amount} className="w-full px-4 py-2 bg-gray-50 border border-gray-200 rounded-xl" required /></div>
          <div>
            <label className="block text-xs font-bold text-gray-500 uppercase mb-1">รูปภาพหลักฐาน</label>
            <label className="w-full h-12 border-2 border-dashed border-gray-200 rounded-xl flex items-center justify-center gap-2 text-sm text-gray-400 cursor-pointer hover:bg-gray-50 transition-colors"><Camera size={18} /> {isUploading ? 'กำลังอัปโหลด...' : 'อัปโหลดรูปภาพ'}<input type="file" accept="image/*" className="hidden" disabled={isUploading || !appScriptUrl} onChange={(e) => handleFileChange(e, 'extra')} /></label>
            <ImagePreview src={editingExtra?.tempImage || editingExtra?.data?.imageUrl || ""} onClear={() => setEditingExtra({ ...editingExtra!, tempImage: "" })} isUploading={isUploading} />
          </div>
          <button type="submit" disabled={isUploading} className="w-full py-3 bg-red-600 text-white font-bold rounded-xl shadow-lg hover:bg-red-700 transition-all flex items-center justify-center gap-2 mt-4 disabled:opacity-50"><Save size={18} /> บันทึกรายจ่าย</button>
        </form>
      </Modal>

      <div className="fixed bottom-4 left-4 right-4 bg-white/95 backdrop-blur-md rounded-2xl p-4 shadow-2xl border border-gray-200 flex justify-center items-center z-40 sm:max-w-xs sm:left-auto">
        <div className="text-center"><p className="text-[10px] text-gray-400 font-bold uppercase tracking-wider">เงินสดคงเหลือปัจจุบัน</p><p className="text-lg font-bold text-indigo-600 leading-none">{formatCurrency(totalNetBalance)}</p></div>
      </div>
    </div>
  );
};

const root = createRoot(document.getElementById('root')!);
root.render(<App />);
