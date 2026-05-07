
import React, { useState, useEffect, useMemo } from 'react';
import * as XLSX from 'xlsx';
import { FileData, ProcessingStatus, LogEntry } from '../types';
import { readExcelFile, getSheetData, saveWorkbook } from '../services/excelService';
import { TRANSLATIONS, Language } from '../utils/translations';
import ProgressBar from './ProgressBar';
import { 
  Building2, UploadCloud, FileSpreadsheet, ArrowRightLeft, 
  Settings2, Download, AlertTriangle, CheckCircle2, X, 
  TrendingUp, ArrowRight, Package, DollarSign, RefreshCw
} from 'lucide-react';

interface Props {
  addLog: (msg: string, type?: LogEntry['type']) => void;
  onReset: () => void;
  language?: Language;
  fileData?: FileData | null;
}

interface BranchFile {
  file?: File;
  data: any[][];
  headers: string[];
  name: string;
}

interface ComparisonItem {
  sku: string;
  name: string;
  qtyA: number;
  qtyB: number;
  costA: number;
  costB: number;
  status: 'Matched' | 'Branch A Only' | 'Branch B Only';
  costDiff: boolean;
  transferSuggestion: string; // "Move A -> B"
}

const BranchCompareTab: React.FC<Props> = ({ addLog, onReset, language = 'en', fileData }) => {
  const t = TRANSLATIONS[language];
  
  // Input State
  const [branchA, setBranchA] = useState<BranchFile | null>(null);
  const [branchB, setBranchB] = useState<BranchFile | null>(null);
  const [activeSlot, setActiveSlot] = useState<'A' | 'B'>('A');

  // Mapping State
  const [mapA, setMapA] = useState({ sku: -1, qty: -1, cost: -1, name: -1 });
  const [mapB, setMapB] = useState({ sku: -1, qty: -1, cost: -1, name: -1 });

  // Processing State
  const [status, setStatus] = useState<ProcessingStatus>(ProcessingStatus.IDLE);
  const [progress, setProgress] = useState(0);
  const [results, setResults] = useState<ComparisonItem[]>([]);
  const [summary, setSummary] = useState<any>(null);

  // Load initial file if present
  useEffect(() => {
    if (fileData && fileData.sheets.length > 0 && !branchA) {
        const rows = getSheetData(fileData.workbook, fileData.sheets[0], false);
        setBranchA({
            name: `${fileData.name} (${fileData.sheets[0]})`,
            data: rows.slice(1),
            headers: rows[0] as string[]
        });
        // Try to auto-load second sheet as Branch B if exists
        if (fileData.sheets.length > 1) {
            const rowsB = getSheetData(fileData.workbook, fileData.sheets[1], false);
            setBranchB({
                name: `${fileData.name} (${fileData.sheets[1]})`,
                data: rowsB.slice(1),
                headers: rowsB[0] as string[]
            });
        }
    }
  }, [fileData]);

  // Auto Map Helpers
  const autoMap = (headers: string[]) => {
      const find = (keywords: string[]) => headers.findIndex(h => h && keywords.some(k => h.toLowerCase().includes(k)));
      return {
          sku: find(['sku', 'code', 'ref', 'id', 'رمز', 'باركود']),
          qty: find(['qty', 'quantity', 'stock', 'count', 'كمية', 'مخزون']),
          cost: find(['cost', 'price', 'buy', 'تلفة', 'سعر']),
          name: find(['name', 'title', 'desc', 'اسم', 'وصف'])
      };
  };

  useEffect(() => {
      if (branchA) setMapA(autoMap(branchA.headers));
  }, [branchA]);

  useEffect(() => {
      if (branchB) setMapB(autoMap(branchB.headers));
  }, [branchB]);

  const handleFileUpload = async (e: React.ChangeEvent<HTMLInputElement>, slot: 'A' | 'B') => {
      const file = e.target.files?.[0];
      if (!file) return;
      try {
          const data = await readExcelFile(file);
          const rows = getSheetData(data.workbook, data.sheets[0], false);
          const bFile: BranchFile = {
              file,
              name: file.name,
              data: rows.slice(1),
              headers: rows[0] as string[]
          };
          if (slot === 'A') setBranchA(bFile);
          else setBranchB(bFile);
      } catch (err: any) {
          addLog(err.message, 'error');
      }
  };

  const normalize = (val: any) => String(val || "").trim().toLowerCase();
  const parseNum = (val: any) => {
      if (typeof val === 'number') return val;
      const clean = String(val || "0").replace(/[^0-9.-]/g, '');
      return parseFloat(clean) || 0;
  };

  const processComparison = async () => {
      if (!branchA || !branchB) {
          addLog("Please select data for both branches.", 'warning');
          return;
      }
      if (mapA.sku === -1 || mapB.sku === -1) {
          addLog("SKU Column mapping is required for both branches.", 'warning');
          return;
      }

      setStatus(ProcessingStatus.PROCESSING);
      setProgress(0);
      addLog("Analyzing inventory across branches...", 'info');

      await new Promise(r => setTimeout(r, 100));

      const consolidated = new Map<string, ComparisonItem>();

      // Process Branch A
      branchA.data.forEach(row => {
          const skuRaw = row[mapA.sku];
          const key = normalize(skuRaw);
          if (!key) return;

          const qty = mapA.qty !== -1 ? parseNum(row[mapA.qty]) : 0;
          const cost = mapA.cost !== -1 ? parseNum(row[mapA.cost]) : 0;
          const name = mapA.name !== -1 ? String(row[mapA.name]) : "";

          if (!consolidated.has(key)) {
              consolidated.set(key, {
                  sku: String(skuRaw),
                  name,
                  qtyA: qty,
                  qtyB: 0,
                  costA: cost,
                  costB: 0,
                  status: 'Branch A Only',
                  costDiff: false,
                  transferSuggestion: ''
              });
          } else {
              // Duplicate in A, aggregate
              const existing = consolidated.get(key)!;
              existing.qtyA += qty;
          }
      });

      setProgress(50);

      // Process Branch B
      branchB.data.forEach(row => {
          const skuRaw = row[mapB.sku];
          const key = normalize(skuRaw);
          if (!key) return;

          const qty = mapB.qty !== -1 ? parseNum(row[mapB.qty]) : 0;
          const cost = mapB.cost !== -1 ? parseNum(row[mapB.cost]) : 0;
          const name = mapB.name !== -1 ? String(row[mapB.name]) : "";

          if (consolidated.has(key)) {
              const item = consolidated.get(key)!;
              item.status = 'Matched';
              item.qtyB += qty;
              item.costB = cost; // Or Average? Taking last seen for simplicity
              if (!item.name) item.name = name;
          } else {
              consolidated.set(key, {
                  sku: String(skuRaw),
                  name,
                  qtyA: 0,
                  qtyB: qty,
                  costA: 0,
                  costB: cost,
                  status: 'Branch B Only',
                  costDiff: false,
                  transferSuggestion: ''
              });
          }
      });

      // Final Analysis (Diffs & Suggestions)
      const finalResults = Array.from(consolidated.values()).map(item => {
          // Cost Logic
          if (item.status === 'Matched') {
              const diff = Math.abs(item.costA - item.costB);
              if (diff > 0.01) item.costDiff = true; // Tolerance
          }

          // Transfer Logic (Surprise Factor)
          if (item.status === 'Matched') {
              if (item.qtyA === 0 && item.qtyB > 5) {
                  item.transferSuggestion = "Need A ← B";
              } else if (item.qtyB === 0 && item.qtyA > 5) {
                  item.transferSuggestion = "Need A → B";
              }
          }

          return item;
      });

      const stats = {
          total: finalResults.length,
          matched: finalResults.filter(i => i.status === 'Matched').length,
          onlyA: finalResults.filter(i => i.status === 'Branch A Only').length,
          onlyB: finalResults.filter(i => i.status === 'Branch B Only').length,
          costRisks: finalResults.filter(i => i.costDiff).length,
          transferOpps: finalResults.filter(i => i.transferSuggestion).length
      };

      setResults(finalResults);
      setSummary(stats);
      setProgress(100);
      setStatus(ProcessingStatus.COMPLETED);
      addLog("Comparison Complete.", 'success');
  };

  const handleExport = () => {
      if (results.length === 0) return;
      
      const wb = XLSX.utils.book_new();
      
      // Prepare Data
      const exportRows: any[][] = [
          ["SKU", "Product Name", "Status", "Branch A Qty", "Branch B Qty", "Total Qty", "Branch A Cost", "Branch B Cost", "Cost Diff?", "Suggestion"]
      ];

      results.forEach(r => {
          exportRows.push([
              r.sku, r.name, r.status, r.qtyA, r.qtyB, r.qtyA + r.qtyB, r.costA, r.costB, r.costDiff ? "Yes" : "No", r.transferSuggestion
          ]);
      });

      const ws = XLSX.utils.aoa_to_sheet(exportRows);
      
      // Styling
      if (ws['!ref']) {
          const range = XLSX.utils.decode_range(ws['!ref']);
          for(let C = range.s.c; C <= range.e.c; ++C) {
              const ref = XLSX.utils.encode_cell({r:0, c:C});
              if(!ws[ref].s) ws[ref].s = {};
              ws[ref].s = { font: { bold: true, color: { rgb: "FFFFFF" } }, fill: { fgColor: { rgb: "2563EB" } } };
          }
      }

      XLSX.utils.book_append_sheet(wb, ws, "Comparison Report");
      saveWorkbook(wb, `Branch_Analysis_${Date.now()}.xlsx`);
      addLog("Report exported.", 'success');
  };

  return (
    <div className="space-y-6">
       
       <div className="bg-white p-6 rounded-lg border border-slate-200 shadow-sm">
          <div className="flex justify-between items-center mb-6">
             <h3 className="font-bold text-slate-700 text-lg flex items-center gap-2">
                <Building2 className="text-orange-600" size={24}/> {t.branchCompare.title}
             </h3>
             <button onClick={onReset} className="text-sm text-slate-500 hover:text-red-500">Reset</button>
          </div>

          {/* FILE SELECTION GRID */}
          <div className="grid grid-cols-1 md:grid-cols-2 gap-6 mb-6">
              
              {/* Branch A Config */}
              <div className={`p-4 rounded-xl border-2 transition-all ${branchA ? 'border-blue-200 bg-blue-50' : 'border-dashed border-slate-300'}`}>
                  <div className="flex justify-between items-start mb-4">
                      <h4 className="font-bold text-blue-800 flex items-center gap-2"><FileSpreadsheet size={18}/> Branch A (Source)</h4>
                      {branchA && <button onClick={() => setBranchA(null)} className="text-blue-400 hover:text-red-500"><X size={16}/></button>}
                  </div>
                  
                  {!branchA ? (
                      <label className="cursor-pointer flex flex-col items-center justify-center h-32 hover:bg-slate-50 rounded">
                          <UploadCloud size={32} className="text-slate-400 mb-2"/>
                          <span className="text-xs text-slate-500">Upload File A</span>
                          <input type="file" className="hidden" onChange={(e) => handleFileUpload(e, 'A')} />
                      </label>
                  ) : (
                      <div className="space-y-3">
                          <p className="text-xs text-slate-600 font-mono truncate">{branchA.name}</p>
                          <div className="grid grid-cols-2 gap-2">
                              <div>
                                  <label className="text-[10px] font-bold text-slate-500 uppercase">SKU Col</label>
                                  <select className="w-full p-1 border rounded text-xs" value={mapA.sku} onChange={e => setMapA({...mapA, sku: +e.target.value})}>
                                      <option value="-1">Select...</option>
                                      {branchA.headers.map((h,i) => <option key={i} value={i}>{h}</option>)}
                                  </select>
                              </div>
                              <div>
                                  <label className="text-[10px] font-bold text-slate-500 uppercase">Qty Col</label>
                                  <select className="w-full p-1 border rounded text-xs" value={mapA.qty} onChange={e => setMapA({...mapA, qty: +e.target.value})}>
                                      <option value="-1">None</option>
                                      {branchA.headers.map((h,i) => <option key={i} value={i}>{h}</option>)}
                                  </select>
                              </div>
                              <div>
                                  <label className="text-[10px] font-bold text-slate-500 uppercase">Cost Col</label>
                                  <select className="w-full p-1 border rounded text-xs" value={mapA.cost} onChange={e => setMapA({...mapA, cost: +e.target.value})}>
                                      <option value="-1">None</option>
                                      {branchA.headers.map((h,i) => <option key={i} value={i}>{h}</option>)}
                                  </select>
                              </div>
                              <div>
                                  <label className="text-[10px] font-bold text-slate-500 uppercase">Name Col</label>
                                  <select className="w-full p-1 border rounded text-xs" value={mapA.name} onChange={e => setMapA({...mapA, name: +e.target.value})}>
                                      <option value="-1">None</option>
                                      {branchA.headers.map((h,i) => <option key={i} value={i}>{h}</option>)}
                                  </select>
                              </div>
                          </div>
                      </div>
                  )}
              </div>

              {/* Branch B Config */}
              <div className={`p-4 rounded-xl border-2 transition-all ${branchB ? 'border-orange-200 bg-orange-50' : 'border-dashed border-slate-300'}`}>
                  <div className="flex justify-between items-start mb-4">
                      <h4 className="font-bold text-orange-800 flex items-center gap-2"><FileSpreadsheet size={18}/> Branch B (Target)</h4>
                      {branchB && <button onClick={() => setBranchB(null)} className="text-orange-400 hover:text-red-500"><X size={16}/></button>}
                  </div>
                  
                  {!branchB ? (
                      <label className="cursor-pointer flex flex-col items-center justify-center h-32 hover:bg-slate-50 rounded">
                          <UploadCloud size={32} className="text-slate-400 mb-2"/>
                          <span className="text-xs text-slate-500">Upload File B</span>
                          <input type="file" className="hidden" onChange={(e) => handleFileUpload(e, 'B')} />
                      </label>
                  ) : (
                      <div className="space-y-3">
                          <p className="text-xs text-slate-600 font-mono truncate">{branchB.name}</p>
                          <div className="grid grid-cols-2 gap-2">
                              <div>
                                  <label className="text-[10px] font-bold text-slate-500 uppercase">SKU Col</label>
                                  <select className="w-full p-1 border rounded text-xs" value={mapB.sku} onChange={e => setMapB({...mapB, sku: +e.target.value})}>
                                      <option value="-1">Select...</option>
                                      {branchB.headers.map((h,i) => <option key={i} value={i}>{h}</option>)}
                                  </select>
                              </div>
                              <div>
                                  <label className="text-[10px] font-bold text-slate-500 uppercase">Qty Col</label>
                                  <select className="w-full p-1 border rounded text-xs" value={mapB.qty} onChange={e => setMapB({...mapB, qty: +e.target.value})}>
                                      <option value="-1">None</option>
                                      {branchB.headers.map((h,i) => <option key={i} value={i}>{h}</option>)}
                                  </select>
                              </div>
                              <div>
                                  <label className="text-[10px] font-bold text-slate-500 uppercase">Cost Col</label>
                                  <select className="w-full p-1 border rounded text-xs" value={mapB.cost} onChange={e => setMapB({...mapB, cost: +e.target.value})}>
                                      <option value="-1">None</option>
                                      {branchB.headers.map((h,i) => <option key={i} value={i}>{h}</option>)}
                                  </select>
                              </div>
                              <div>
                                  <label className="text-[10px] font-bold text-slate-500 uppercase">Name Col</label>
                                  <select className="w-full p-1 border rounded text-xs" value={mapB.name} onChange={e => setMapB({...mapB, name: +e.target.value})}>
                                      <option value="-1">None</option>
                                      {branchB.headers.map((h,i) => <option key={i} value={i}>{h}</option>)}
                                  </select>
                              </div>
                          </div>
                      </div>
                  )}
              </div>
          </div>

          <button 
             onClick={processComparison}
             disabled={status === ProcessingStatus.PROCESSING}
             className="w-full py-3 bg-indigo-600 text-white rounded-lg font-bold hover:bg-indigo-700 shadow-md flex items-center justify-center gap-2 disabled:opacity-50"
          >
             {status === ProcessingStatus.PROCESSING ? <RefreshCw className="animate-spin" size={18}/> : <ArrowRightLeft size={18}/>}
             Compare Branches
          </button>
       </div>

       {status === ProcessingStatus.PROCESSING && <ProgressBar progress={progress} label={t.common.processing} />}

       {/* RESULTS DASHBOARD */}
       {summary && (
           <div className="animate-in fade-in slide-in-from-bottom-4 space-y-6">
               
               {/* 1. KPI Cards */}
               <div className="grid grid-cols-2 md:grid-cols-4 gap-4">
                   <div className="bg-white p-4 rounded-lg border border-slate-200 shadow-sm">
                       <p className="text-xs font-bold text-slate-500 uppercase">Matched Products</p>
                       <p className="text-2xl font-bold text-green-600">{summary.matched}</p>
                       <p className="text-[10px] text-slate-400">Exist in both</p>
                   </div>
                   <div className="bg-white p-4 rounded-lg border border-slate-200 shadow-sm">
                       <p className="text-xs font-bold text-slate-500 uppercase">Unique Items</p>
                       <div className="flex gap-4">
                           <div>
                               <p className="text-xl font-bold text-blue-600">{summary.onlyA}</p>
                               <span className="text-[10px] text-blue-400">Branch A</span>
                           </div>
                           <div className="w-px bg-slate-200"></div>
                           <div>
                               <p className="text-xl font-bold text-orange-600">{summary.onlyB}</p>
                               <span className="text-[10px] text-orange-400">Branch B</span>
                           </div>
                       </div>
                   </div>
                   <div className="bg-white p-4 rounded-lg border border-slate-200 shadow-sm">
                       <p className="text-xs font-bold text-slate-500 uppercase">Cost Variance</p>
                       <p className="text-2xl font-bold text-red-600">{summary.costRisks}</p>
                       <p className="text-[10px] text-slate-400">Items with price diff</p>
                   </div>
                   <div className="bg-white p-4 rounded-lg border border-slate-200 shadow-sm">
                       <p className="text-xs font-bold text-slate-500 uppercase">Transfer Opportunities</p>
                       <p className="text-2xl font-bold text-purple-600">{summary.transferOpps}</p>
                       <p className="text-[10px] text-slate-400">Stock imbalances</p>
                   </div>
               </div>

               {/* 2. Detailed Table */}
               <div className="bg-white rounded-lg border border-slate-200 shadow-sm overflow-hidden flex flex-col h-[500px]">
                   <div className="p-4 border-b bg-slate-50 flex justify-between items-center">
                       <h4 className="font-bold text-slate-700">Comparison Matrix</h4>
                       <button onClick={handleExport} className="bg-green-600 text-white px-4 py-1.5 rounded text-xs font-bold hover:bg-green-700 flex items-center gap-2">
                           <Download size={14}/> Export Report
                       </button>
                   </div>
                   
                   <div className="flex-1 overflow-auto">
                       <table className="w-full text-xs text-left border-collapse">
                           <thead className="bg-slate-100 text-slate-600 sticky top-0 z-10 shadow-sm">
                               <tr>
                                   <th className="p-3 border-b">SKU</th>
                                   <th className="p-3 border-b">Product Name</th>
                                   <th className="p-3 border-b text-center bg-blue-50">Qty A</th>
                                   <th className="p-3 border-b text-center bg-orange-50">Qty B</th>
                                   <th className="p-3 border-b text-center">Difference</th>
                                   <th className="p-3 border-b text-center bg-blue-50">Cost A</th>
                                   <th className="p-3 border-b text-center bg-orange-50">Cost B</th>
                                   <th className="p-3 border-b text-center">Alerts</th>
                               </tr>
                           </thead>
                           <tbody className="divide-y divide-slate-100">
                               {results.slice(0, 200).map((row, i) => (
                                   <tr key={i} className="hover:bg-slate-50 transition-colors">
                                       <td className="p-3 font-mono font-bold text-slate-700 border-r">{row.sku}</td>
                                       <td className="p-3 truncate max-w-[200px] border-r" title={row.name}>{row.name}</td>
                                       <td className="p-3 text-center border-r bg-blue-50/20 font-mono">{row.qtyA}</td>
                                       <td className="p-3 text-center border-r bg-orange-50/20 font-mono">{row.qtyB}</td>
                                       <td className="p-3 text-center border-r">
                                           {row.status === 'Matched' ? (
                                               <span className={`px-2 py-0.5 rounded ${row.qtyA === row.qtyB ? 'text-green-500' : 'text-slate-500 bg-slate-100'}`}>
                                                   {row.qtyA === row.qtyB ? <CheckCircle2 size={14}/> : Math.abs(row.qtyA - row.qtyB)}
                                               </span>
                                           ) : (
                                               <span className={`text-[10px] px-2 py-0.5 rounded font-bold ${row.status.includes('A') ? 'bg-blue-100 text-blue-700' : 'bg-orange-100 text-orange-700'}`}>
                                                   {row.status}
                                               </span>
                                           )}
                                       </td>
                                       <td className="p-3 text-center border-r font-mono">{row.costA || '-'}</td>
                                       <td className="p-3 text-center border-r font-mono">{row.costB || '-'}</td>
                                       <td className="p-3 text-center">
                                           <div className="flex justify-center gap-1">
                                               {row.costDiff && <span title="Cost Mismatch"><DollarSign size={16} className="text-red-500" /></span>}
                                               {row.transferSuggestion && <span title={row.transferSuggestion}><ArrowRightLeft size={16} className="text-purple-500" /></span>}
                                           </div>
                                       </td>
                                   </tr>
                               ))}
                           </tbody>
                       </table>
                       {results.length > 200 && <div className="p-4 text-center text-slate-400 text-xs bg-slate-50">Showing first 200 of {results.length} rows. Export for full details.</div>}
                   </div>
               </div>
           </div>
       )}

    </div>
  );
};

export default BranchCompareTab;
