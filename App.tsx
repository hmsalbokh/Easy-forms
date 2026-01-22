
import React, { useState, useEffect, useRef } from 'react';
import { 
  Plus, Trash2, Download, Upload, Search, 
  Database, Save, RefreshCw, X, Edit2, 
  FileSpreadsheet, FileText, Layout, Copy, Pin, ChevronUp, ChevronDown, MessageSquare, List
} from 'lucide-react';
import { GoogleGenAI } from "@google/genai";
import { Column, Row, ActionLog, ColumnType } from './types';
import { generateId, exportToCSV, exportToExcel, parseCSV } from './utils';

declare const XLSX: any;

const App: React.FC = () => {
  // --- State ---
  const [columns, setColumns] = useState<Column[]>([
    { id: 'c1', name: 'الاسم', type: 'text' },
    { id: 'c2', name: 'العمر', type: 'number' },
    { id: 'c3', name: 'التاريخ', type: 'date' }
  ]);
  const [data, setData] = useState<Row[]>([]);
  const [selectedRowIds, setSelectedRowIds] = useState<Set<string>>(new Set());
  const [searchQuery, setSearchQuery] = useState('');
  const [isModified, setIsModified] = useState(false);
  const [logs, setLogs] = useState<ActionLog[]>([]);

  // --- Modal States ---
  const [modalType, setModalType] = useState<'none' | 'add-col' | 'edit-col' | 'entry-form' | 'confirm-delete' | 'duplicate-first' | 'duplicate-selected'>('none');
  const [modalData, setModalData] = useState<any>(null);

  // --- Entry Form State ---
  const [formValues, setFormValues] = useState<Record<string, any>>({});
  const [pinnedFields, setPinnedFields] = useState<Set<string>>(new Set());
  const [repeatCount, setRepeatCount] = useState(1);

  // --- Multi-Duplicate State ---
  const [individualCounts, setIndividualCounts] = useState<Record<string, number>>({});

  // --- Sorting ---
  const [sortConfig, setSortConfig] = useState<{ key: string, direction: 'asc' | 'desc' } | null>(null);

  // --- References ---
  const excelInputRef = useRef<HTMLInputElement>(null);
  const excelHeadersInputRef = useRef<HTMLInputElement>(null);

  // --- Effects ---
  useEffect(() => {
    const savedSchema = localStorage.getItem('sheet_schema');
    if (savedSchema) {
      try {
        setColumns(JSON.parse(savedSchema));
      } catch (e) {
        console.error("Failed to load schema", e);
      }
    }

    const handleBeforeUnload = (e: BeforeUnloadEvent) => {
      if (isModified) {
        e.preventDefault();
        e.returnValue = '';
      }
    };
    window.addEventListener('beforeunload', handleBeforeUnload);
    return () => window.removeEventListener('beforeunload', handleBeforeUnload);
  }, [isModified]);

  const addLog = (action: string, status: 'success' | 'error' | 'info' = 'success') => {
    setLogs(prev => [{ timestamp: new Date(), action, status }, ...prev].slice(0, 50));
  };

  // --- Core Handlers ---
  const handleSaveSchema = () => {
    localStorage.setItem('sheet_schema', JSON.stringify(columns));
    setIsModified(false);
    addLog('تم حفظ هيكل الجدول بنجاح');
  };

  const handleLoadSchema = () => {
    const saved = localStorage.getItem('sheet_schema');
    if (saved) {
      setModalData({
        message: 'سيتم حذف جميع البيانات الحالية واستعادة هيكل الجدول المحفوظ. هل أنت متأكد؟',
        onConfirm: () => {
          setColumns(JSON.parse(saved));
          setData([]);
          setSelectedRowIds(new Set());
          addLog('تمت استعادة هيكل الجدول');
        }
      });
      setModalType('confirm-delete');
    }
  };

  const handleAddColumn = (name: string, type: ColumnType) => {
    const newCol = { id: generateId(), name, type };
    setColumns(prev => [...prev, newCol]);
    setIsModified(true);
    addLog(`تمت إضافة عمود: ${name}`);
  };

  const handleEditColumn = (id: string, name: string, type: ColumnType) => {
    setColumns(prev => prev.map(c => c.id === id ? { ...c, name, type } : c));
    setIsModified(true);
    addLog(`تم تعديل العمود: ${name}`);
  };

  const handleDeleteColumn = (id: string) => {
    setColumns(prev => prev.filter(c => c.id !== id));
    setData(prev => prev.map(row => {
      const newRow = { ...row };
      delete newRow[id];
      return newRow;
    }));
    setIsModified(true);
    addLog('تم حذف العمود');
  };

  const handleDeleteAllRows = () => {
    setData([]);
    setSelectedRowIds(new Set());
    setIsModified(true);
    addLog('تم حذف جميع الصفوف');
  };

  const handleDeleteSelectedRows = () => {
    const currentSelected = new Set(selectedRowIds);
    setData(prev => prev.filter(r => !currentSelected.has(r.id)));
    setSelectedRowIds(new Set());
    setIsModified(true);
    addLog(`تم حذف ${currentSelected.size} صف(وف) محددة`);
  };

  const handleDeleteRow = (rowId: string) => {
    setData(prev => prev.filter(r => r.id !== rowId));
    setSelectedRowIds(prev => {
      const next = new Set(prev);
      next.delete(rowId);
      return next;
    });
    setIsModified(true);
    addLog('تم حذف الصف بنجاح');
  };

  const handleDuplicateFirstRow = (count: number) => {
    if (data.length === 0) return;
    const firstRow = data[0];
    const newRows = Array.from({ length: count }).map(() => ({
      ...firstRow,
      id: generateId()
    }));
    setData(prev => [...prev, ...newRows]);
    setIsModified(true);
    addLog(`تم تكرار الصف الأول ${count} مرة`);
  };

  const handleDuplicateSelectedRowsWithCounts = (counts: Record<string, number>) => {
    const allNewRows: Row[] = [];
    Object.entries(counts).forEach(([rowId, count]) => {
      const originalRow = data.find(r => r.id === rowId);
      if (originalRow && count > 0) {
        for (let i = 0; i < count; i++) {
          allNewRows.push({ ...originalRow, id: generateId() });
        }
      }
    });
    if (allNewRows.length > 0) {
      setData(prev => [...prev, ...allNewRows]);
      setIsModified(true);
      addLog(`تم تكرار الصفوف، إجمالي الإضافات: ${allNewRows.length}`);
    }
  };

  const handleAddRow = (rowData: Record<string, any>, count: number = 1) => {
    const newRows = Array.from({ length: count }).map(() => ({
      ...rowData,
      id: generateId()
    }));
    setData(prev => [...prev, ...newRows]);
    setIsModified(true);
  };

  const handleToggleRowSelection = (id: string) => {
    setSelectedRowIds(prev => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const handleInlineEdit = (rowId: string, colId: string, value: any) => {
    setData(prev => prev.map(r => r.id === rowId ? { ...r, [colId]: value } : r));
    setIsModified(true);
  };

  // --- Imports ---
  const onExcelUpload = (e: React.ChangeEvent<HTMLInputElement>, headersOnly: boolean = false) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (event) => {
      const dataArr = new Uint8Array(event.target?.result as ArrayBuffer);
      const workbook = XLSX.read(dataArr, { type: 'array' });
      const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
      const jsonData = XLSX.utils.sheet_to_json(firstSheet, { header: 1 }) as any[][];
      if (jsonData.length === 0) return;
      const headers = jsonData[0];
      const newCols: Column[] = headers.map(h => ({ id: generateId(), name: String(h), type: 'text' }));
      setColumns(newCols);
      if (!headersOnly) {
        const newData: Row[] = jsonData.slice(1).map(r => {
          const rowObj: any = { id: generateId() };
          newCols.forEach((col, idx) => { rowObj[col.id] = r[idx]; });
          return rowObj;
        });
        setData(newData);
        addLog('تم استيراد ملف Excel بنجاح');
      } else {
        setData([]);
        addLog('تم جلب رؤوس Excel بنجاح');
      }
    };
    reader.readAsArrayBuffer(file);
    if (e.target) e.target.value = '';
  };

  // --- Computed ---
  const filteredData = data.filter(row => 
    Object.values(row).some(val => 
      String(val).toLowerCase().includes(searchQuery.toLowerCase())
    )
  );

  const sortedData = [...filteredData].sort((a, b) => {
    if (!sortConfig) return 0;
    const { key, direction } = sortConfig;
    if (a[key] < b[key]) return direction === 'asc' ? -1 : 1;
    if (a[key] > b[key]) return direction === 'asc' ? 1 : -1;
    return 0;
  });

  const allSelected = filteredData.length > 0 && filteredData.every(r => selectedRowIds.has(r.id));

  // --- Multi-Duplicate Helpers ---
  const openDuplicateSelectedModal = () => {
    const initialCounts: Record<string, number> = {};
    selectedRowIds.forEach(id => { initialCounts[id] = 1; });
    setIndividualCounts(initialCounts);
    setModalType('duplicate-selected');
  };

  // --- Render Helpers ---
  const renderConfirmationModal = () => {
    if (modalType !== 'confirm-delete') return null;
    return (
      <div className="fixed inset-0 bg-black/50 flex items-center justify-center z-[100] p-4 animate-in fade-in duration-200">
        <div className="bg-white rounded-2xl shadow-2xl p-6 w-full max-w-md scale-in-center">
          <div className="flex items-center gap-3 mb-4 text-red-600">
            <div className="p-2 bg-red-100 rounded-full"><Trash2 size={24} /></div>
            <h3 className="text-xl font-bold">تأكيد الإجراء</h3>
          </div>
          <p className="text-slate-600 mb-8 leading-relaxed">{modalData?.message}</p>
          <div className="flex justify-end gap-3">
            <button onClick={() => setModalType('none')} className="px-5 py-2.5 border border-slate-200 rounded-xl hover:bg-slate-50 transition-colors font-semibold">إلغاء</button>
            <button 
              onClick={() => { modalData.onConfirm(); setModalType('none'); }} 
              className="px-6 py-2.5 bg-red-600 text-white rounded-xl hover:bg-red-700 font-bold shadow-lg shadow-red-200 transition-all active:scale-95"
            >
              تأكيد الحذف
            </button>
          </div>
        </div>
      </div>
    );
  };

  const renderEntryFormModal = () => {
    if (modalType !== 'entry-form') return null;
    return (
      <div className="fixed inset-0 bg-black/50 flex items-center justify-center z-50 p-4">
        <div className="bg-white rounded-2xl shadow-2xl p-8 w-full max-w-2xl max-h-[90vh] overflow-y-auto">
          <div className="flex justify-between items-center mb-6">
            <h3 className="text-2xl font-bold flex items-center gap-2"><Layout className="text-blue-600" /> نموذج إدخال البيانات</h3>
            <button onClick={() => setModalType('none')} className="p-2 hover:bg-slate-100 rounded-full transition-colors"><X /></button>
          </div>
          <div className="space-y-4 mb-8">
            {columns.map(col => (
              <div key={col.id} className="flex flex-col gap-1">
                <div className="flex items-center justify-between">
                  <label className="text-sm font-semibold text-slate-700">{col.name}</label>
                  <button onClick={() => {
                    setPinnedFields(prev => {
                      const next = new Set(prev);
                      if (next.has(col.id)) next.delete(col.id);
                      else next.add(col.id);
                      return next;
                    });
                  }} className={`p-1 rounded-md transition-colors ${pinnedFields.has(col.id) ? 'bg-blue-100 text-blue-600' : 'text-slate-400 hover:text-slate-600'}`}><Pin size={16} /></button>
                </div>
                <input type={col.type === 'number' ? 'number' : col.type === 'date' ? 'date' : 'text'} value={formValues[col.id] || ''} onChange={(e) => setFormValues(prev => ({ ...prev, [col.id]: e.target.value }))} className="w-full px-4 py-2.5 border rounded-xl focus:ring-2 focus:ring-blue-500 outline-none transition-all" placeholder={`أدخل ${col.name}...`} />
              </div>
            ))}
            <div className="border-t pt-6 mt-6">
              <label className="text-sm font-bold text-slate-700 block mb-2">عدد مرات تكرار الإضافة</label>
              <input type="number" min="1" value={repeatCount} onChange={(e) => setRepeatCount(Math.max(1, parseInt(e.target.value) || 1))} className="w-full px-4 py-2.5 border rounded-xl focus:ring-2 focus:ring-blue-500 outline-none" />
            </div>
          </div>
          <div className="flex gap-4">
            <button onClick={() => {
              handleAddRow(formValues, repeatCount);
              const nextValues: any = {};
              columns.forEach(col => {
                if (pinnedFields.has(col.id)) nextValues[col.id] = formValues[col.id];
                else nextValues[col.id] = '';
              });
              setFormValues(nextValues);
              addLog(`تمت إضافة ${repeatCount} سجل(ات)`);
            }} className="flex-1 bg-blue-600 text-white py-3.5 rounded-xl font-bold hover:bg-blue-700 transition-all shadow-lg shadow-blue-100 active:scale-[0.98]">حفظ وإضافة آخر</button>
            <button onClick={() => setModalType('none')} className="px-6 py-3.5 border rounded-xl hover:bg-slate-50 transition-colors">إغلاق</button>
          </div>
        </div>
      </div>
    );
  };

  const renderAddEditColModal = () => {
    if (modalType !== 'add-col' && modalType !== 'edit-col') return null;
    const isEdit = modalType === 'edit-col';
    return (
      <div className="fixed inset-0 bg-black/50 flex items-center justify-center z-50 p-4">
        <div className="bg-white rounded-2xl shadow-2xl p-6 w-full max-w-sm">
          <h3 className="text-xl font-bold mb-5">{isEdit ? 'تعديل بيانات الحقل' : 'إضافة حقل جديد للجدول'}</h3>
          <div className="space-y-4">
            <div>
              <label className="text-xs font-bold text-slate-500 mb-1 block">اسم الحقل</label>
              <input type="text" defaultValue={modalData?.name || ''} id="col-name-input" className="w-full p-2.5 border rounded-xl outline-none focus:ring-2 focus:ring-blue-500" placeholder="مثلاً: الاسم، التاريخ..." />
            </div>
            <div>
              <label className="text-xs font-bold text-slate-500 mb-1 block">نوع البيانات</label>
              <select id="col-type-input" defaultValue={modalData?.type || 'text'} className="w-full p-2.5 border rounded-xl outline-none focus:ring-2 focus:ring-blue-500">
                <option value="text">نص</option>
                <option value="number">رقم</option>
                <option value="date">تاريخ</option>
              </select>
            </div>
            <div className="flex gap-2 justify-end pt-4">
              <button onClick={() => setModalType('none')} className="px-5 py-2.5 hover:bg-slate-50 rounded-xl transition-colors font-semibold">إلغاء</button>
              <button onClick={() => {
                const name = (document.getElementById('col-name-input') as HTMLInputElement).value;
                const type = (document.getElementById('col-type-input') as HTMLSelectElement).value as ColumnType;
                if (isEdit) handleEditColumn(modalData.id, name, type);
                else handleAddColumn(name, type);
                setModalType('none');
              }} className="px-6 py-2.5 bg-blue-600 text-white rounded-xl hover:bg-blue-700 transition-all font-bold">حفظ التغييرات</button>
            </div>
          </div>
        </div>
      </div>
    );
  };

  const renderDuplicateModal = () => {
    if (modalType === 'duplicate-first') {
      return (
        <div className="fixed inset-0 bg-black/50 flex items-center justify-center z-50 p-4">
          <div className="bg-white rounded-2xl shadow-2xl p-6 w-full max-w-sm">
            <h3 className="text-xl font-bold mb-4">تكرار الصف الأول</h3>
            <label className="text-sm text-slate-500 block mb-2">عدد مرات التكرار المطلوبة:</label>
            <input type="number" min="1" id="duplicate-count-input" defaultValue="1" className="w-full p-3 border rounded-xl mb-6 outline-none focus:ring-2 focus:ring-blue-500 font-bold" />
            <div className="flex gap-2 justify-end">
              <button onClick={() => setModalType('none')} className="px-5 py-2.5 hover:bg-slate-50 rounded-xl transition-colors">إلغاء</button>
              <button onClick={() => {
                const count = parseInt((document.getElementById('duplicate-count-input') as HTMLInputElement).value) || 1;
                handleDuplicateFirstRow(count);
                setModalType('none');
              }} className="px-6 py-2.5 bg-blue-600 text-white rounded-xl hover:bg-blue-700 transition-all font-bold">تأكيد</button>
            </div>
          </div>
        </div>
      );
    }
    if (modalType === 'duplicate-selected') {
      const selectedRows = data.filter(r => selectedRowIds.has(r.id));
      const firstColId = columns[0]?.id;
      return (
        <div className="fixed inset-0 bg-black/50 flex items-center justify-center z-50 p-4">
          <div className="bg-white rounded-3xl shadow-2xl p-6 w-full max-w-xl max-h-[85vh] flex flex-col">
            <div className="flex justify-between items-center mb-4">
              <h3 className="text-2xl font-black flex items-center gap-2"><Copy className="text-blue-600" size={28} /> تكرار الصفوف المختارة</h3>
              <button onClick={() => setModalType('none')} className="p-2 hover:bg-slate-100 rounded-full transition-colors"><X /></button>
            </div>
            <div className="bg-blue-50 p-4 rounded-2xl mb-4 border border-blue-100 flex items-center justify-between">
              <span className="text-sm font-bold text-blue-900">عدد تكرار موحد للكل:</span>
              <input type="number" min="0" placeholder="0" className="w-24 p-2.5 border-none rounded-xl focus:ring-2 focus:ring-blue-500 outline-none font-bold"
                onChange={(e) => {
                  const val = parseInt(e.target.value) || 0;
                  const newCounts = { ...individualCounts };
                  Object.keys(newCounts).forEach(id => newCounts[id] = val);
                  setIndividualCounts(newCounts);
                }}
              />
            </div>
            <div className="flex-1 overflow-y-auto mb-6 border border-slate-100 rounded-2xl divide-y divide-slate-100">
              {selectedRows.map(row => (
                <div key={row.id} className="flex items-center justify-between p-4 hover:bg-slate-50 transition-colors">
                  <div className="flex flex-col"><span className="font-bold text-slate-800">{String(row[firstColId] || 'بدون مسمى')}</span><span className="text-[10px] text-slate-400 font-mono">#{row.id}</span></div>
                  <div className="flex items-center gap-2">
                    <span className="text-xs text-slate-500 font-semibold">التكرار:</span>
                    <input type="number" min="0" value={individualCounts[row.id] || 0} onChange={(e) => setIndividualCounts(prev => ({ ...prev, [row.id]: Math.max(0, parseInt(e.target.value) || 0) }))} className="w-20 p-2 border rounded-xl text-center focus:ring-2 focus:ring-blue-600 outline-none font-bold" />
                  </div>
                </div>
              ))}
            </div>
            <div className="flex gap-3 justify-end pt-4 border-t">
              <button onClick={() => setModalType('none')} className="px-6 py-2.5 border rounded-xl hover:bg-slate-50 transition-colors font-bold">إلغاء</button>
              <button onClick={() => { handleDuplicateSelectedRowsWithCounts(individualCounts); setModalType('none'); }} className="px-8 py-2.5 bg-blue-600 text-white rounded-xl hover:bg-blue-700 transition-all shadow-lg font-bold">تكرار ({Object.values(individualCounts).reduce((a: number, b: number) => a + b, 0)})</button>
            </div>
          </div>
        </div>
      );
    }
    return null;
  };

  return (
    <div className="min-h-screen p-4 md:p-8 selection:bg-blue-100">
      <header className="max-w-7xl mx-auto mb-10">
        <div className="flex flex-col md:flex-row md:items-center justify-between gap-6 bg-white p-6 rounded-[2.5rem] shadow-sm border border-slate-100">
          <div className="flex items-center gap-5">
            <div className="p-4 bg-gradient-to-br from-blue-600 to-blue-700 rounded-3xl text-white shadow-xl shadow-blue-100"><FileSpreadsheet size={36} /></div>
            <div>
              <h1 className="text-3xl font-black text-slate-900 tracking-tight leading-none mb-1">Smart Sheet</h1>
              <p className="text-slate-400 text-sm font-medium">إدارة البيانات وهيكلة الجداول بذكاء</p>
            </div>
          </div>
          <div className="flex flex-wrap items-center gap-3">
            <button onClick={handleSaveSchema} className="flex items-center gap-2 px-5 py-3 bg-slate-50 text-slate-700 rounded-2xl hover:bg-slate-100 font-bold text-sm transition-all border border-slate-100"><Save size={18} /> حفظ الهيكل</button>
            <button onClick={handleLoadSchema} className="flex items-center gap-2 px-5 py-3 bg-slate-50 text-slate-700 rounded-2xl hover:bg-slate-100 font-bold text-sm transition-all border border-slate-100"><RefreshCw size={18} /> استعادة</button>
            <button onClick={() => setModalType('entry-form')} className="flex items-center gap-2 px-8 py-3 bg-blue-600 text-white rounded-2xl hover:bg-blue-700 shadow-xl shadow-blue-100 font-black text-sm transition-all active:scale-95"><Plus size={20} /> إضافة سجل</button>
          </div>
        </div>
        <div className="mt-8 flex justify-end">
          <div className="w-full md:w-[450px] relative group">
            <Search className="absolute right-5 top-1/2 -translate-y-1/2 text-slate-300 group-focus-within:text-blue-500 transition-colors" size={22} />
            <input type="text" placeholder="ابحث في أي مكان داخل الجدول..." value={searchQuery} onChange={(e) => setSearchQuery(e.target.value)} className="w-full pr-14 pl-6 py-5 bg-white border border-slate-100 rounded-3xl shadow-sm outline-none focus:ring-4 focus:ring-blue-50 transition-all placeholder:text-slate-300 font-medium" />
          </div>
        </div>
      </header>

      <main className="max-w-7xl mx-auto">
        <div className="bg-white rounded-[2.5rem] shadow-2xl shadow-slate-200/50 overflow-hidden border border-slate-100">
          <div className="p-5 border-b border-slate-50 flex flex-wrap items-center justify-between gap-4 bg-slate-50/30">
            <div className="flex items-center gap-3">
              {selectedRowIds.size > 0 && (
                <>
                  <button onClick={() => { setModalData({ message: `هل أنت متأكد من رغبتك في حذف ${selectedRowIds.size} سجل(ات) محددة نهائياً؟`, onConfirm: handleDeleteSelectedRows }); setModalType('confirm-delete'); }} className="px-5 py-2.5 bg-red-50 text-red-600 rounded-2xl font-bold text-sm hover:bg-red-600 hover:text-white transition-all border border-red-100 shadow-sm flex items-center gap-2"><Trash2 size={16}/> حذف المحدد</button>
                  <button onClick={openDuplicateSelectedModal} className="px-5 py-2.5 bg-blue-50 text-blue-700 rounded-2xl font-bold text-sm hover:bg-blue-600 hover:text-white transition-all border border-blue-100 shadow-sm flex items-center gap-2"><Copy size={16}/> تكرار مخصص</button>
                </>
              )}
              <button onClick={() => setModalType('duplicate-first')} className="px-5 py-2.5 bg-slate-100 text-slate-600 rounded-2xl font-bold text-sm hover:bg-slate-200 transition-all flex items-center gap-2"><Copy size={16}/> تكرار الأول</button>
              <button onClick={() => { setModalData({ message: 'تنبيه: سيتم مسح كافة البيانات الموجودة في الجدول حالياً. هل تود الاستمرار؟', onConfirm: handleDeleteAllRows }); setModalType('confirm-delete'); }} className="px-5 py-2.5 bg-slate-100 text-slate-400 rounded-2xl font-bold text-sm hover:bg-red-50 hover:text-red-600 transition-all">حذف الكل</button>
            </div>
            <div className="flex items-center gap-3">
              <input type="file" ref={excelInputRef} onChange={(e) => onExcelUpload(e, false)} accept=".xlsx,.xls" className="hidden" />
              <input type="file" ref={excelHeadersInputRef} onChange={(e) => onExcelUpload(e, true)} accept=".xlsx,.xls" className="hidden" />
              <button onClick={() => excelInputRef.current?.click()} className="px-4 py-2.5 bg-green-50 text-green-700 rounded-2xl border border-green-100 text-xs font-bold hover:bg-green-600 hover:text-white transition-all flex items-center gap-2"><Upload size={14}/> استيراد</button>
              <button onClick={() => excelHeadersInputRef.current?.click()} className="px-4 py-2.5 bg-purple-50 text-purple-700 rounded-2xl border border-purple-100 text-xs font-bold hover:bg-purple-600 hover:text-white transition-all flex items-center gap-2"><List size={14}/> الرؤوس</button>
              <button onClick={() => exportToExcel(columns, sortedData, 'SmartSheet_Export')} className="px-4 py-2.5 bg-slate-900 text-white rounded-2xl text-xs font-bold hover:bg-black transition-all flex items-center gap-2 shadow-lg shadow-slate-200"><Download size={14}/> تصدير Excel</button>
            </div>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-right border-collapse">
              <thead>
                <tr className="bg-slate-50/50 text-slate-400 font-bold text-[11px] tracking-widest uppercase border-b border-slate-100">
                  <th className="p-6 w-16 text-center"><input type="checkbox" checked={allSelected} onChange={() => { if (allSelected) { const next = new Set(selectedRowIds); filteredData.forEach(r => next.delete(r.id)); setSelectedRowIds(next); } else { const next = new Set(selectedRowIds); filteredData.forEach(r => next.add(r.id)); setSelectedRowIds(next); } }} className="w-5 h-5 accent-blue-600 rounded-lg cursor-pointer" /></th>
                  {columns.map(col => (
                    <th key={col.id} className="p-6 min-w-[200px] relative group">
                      <div className="flex items-center gap-2 cursor-pointer transition-colors hover:text-blue-600" onClick={() => setSortConfig({ key: col.id, direction: sortConfig?.key === col.id && sortConfig.direction === 'asc' ? 'desc' : 'asc' })}>
                        {col.name} {sortConfig?.key === col.id && (sortConfig.direction === 'asc' ? <ChevronUp size={14} className="text-blue-600" /> : <ChevronDown size={14} className="text-blue-600" />)}
                        <button onClick={(e) => { e.stopPropagation(); setModalData(col); setModalType('edit-col'); }} className="opacity-0 group-hover:opacity-100 p-1.5 hover:bg-blue-100 text-blue-600 rounded-lg transition-all"><Edit2 size={13}/></button>
                      </div>
                      <button onClick={() => { setModalData({ message: `تحذير: حذف العمود "${col.name}" سيؤدي لحذف كافة البيانات المرتبطة به. هل أنت متأكد؟`, onConfirm: () => handleDeleteColumn(col.id) }); setModalType('confirm-delete'); }} className="absolute left-4 top-1/2 -translate-y-1/2 opacity-0 group-hover:opacity-100 text-slate-300 hover:text-red-500 p-2 transition-all"><Trash2 size={16}/></button>
                    </th>
                  ))}
                  <th className="p-6 w-20 border-b bg-slate-50/80 sticky left-0 text-center"><button onClick={() => setModalType('add-col')} className="p-2.5 bg-blue-600 text-white rounded-xl shadow-lg hover:bg-blue-700 transition-all hover:rotate-90 active:scale-90"><Plus size={18} /></button></th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-50">
                {sortedData.length > 0 ? sortedData.map((row, idx) => (
                  <tr key={row.id} className={`hover:bg-blue-50/20 transition-all group ${selectedRowIds.has(row.id) ? 'bg-blue-50/50' : ''}`}>
                    <td className="p-5 text-center"><input type="checkbox" checked={selectedRowIds.has(row.id)} onChange={() => handleToggleRowSelection(row.id)} className="w-5 h-5 accent-blue-600 rounded-lg cursor-pointer" /></td>
                    {columns.map(col => (
                      <td key={col.id} className="p-5">
                        <input type={col.type === 'number' ? 'number' : 'text'} value={row[col.id] || ''} onChange={(e) => handleInlineEdit(row.id, col.id, e.target.value)} className="w-full bg-transparent border-none focus:ring-2 focus:ring-blue-100 rounded-xl px-3 py-2 outline-none transition-all font-medium text-slate-700 focus:bg-white focus:shadow-sm" />
                      </td>
                    ))}
                    <td className="p-5 text-center sticky left-0 bg-inherit group-hover:bg-slate-50/80 transition-colors border-r border-slate-50">
                      <button onClick={() => { setModalData({ message: 'هل أنت متأكد من رغبتك في حذف هذا الصف؟', onConfirm: () => handleDeleteRow(row.id) }); setModalType('confirm-delete'); }} className="text-slate-200 hover:text-red-500 transition-all p-2 hover:bg-red-50 rounded-xl"><Trash2 size={20} /></button>
                    </td>
                  </tr>
                )) : (
                  <tr><td colSpan={columns.length + 2} className="p-24 text-center"><div className="flex flex-col items-center gap-4 text-slate-300"><FileSpreadsheet size={64} strokeWidth={1} /><p className="text-lg font-medium">ابدأ بإضافة بيانات جديدة أو استورد ملف Excel</p></div></td></tr>
                )}
              </tbody>
            </table>
          </div>
        </div>
      </main>

      {renderEntryFormModal()}
      {renderAddEditColModal()}
      {renderConfirmationModal()}
      {renderDuplicateModal()}

      <footer className="mt-16 text-center text-slate-300 text-[10px] font-bold py-12 uppercase tracking-[0.3em] border-t border-slate-100 max-w-7xl mx-auto">Smart Sheet Management System &copy; {new Date().getFullYear()}</footer>
    </div>
  );
};

export default App;
