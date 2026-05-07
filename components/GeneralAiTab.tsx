
import React, { useState } from 'react';
import * as XLSX from 'xlsx';
import { LogEntry, ProcessingStatus } from '../types';
import { aiService } from '../services/aiServiceFactory';
import { TRANSLATIONS, Language } from '../utils/translations';
import ProgressBar from './ProgressBar';
import { 
  Bot, UploadCloud, FileText, Download, Play, 
  RefreshCw, X, FileSpreadsheet, FileImage, File
} from 'lucide-react';

interface Props {
  addLog: (msg: string, type?: LogEntry['type']) => void;
  onReset: () => void;
  language?: Language;
}

const GeneralAiTab: React.FC<Props> = ({ addLog, onReset, language = 'en' }) => {
  const t = TRANSLATIONS[language];
  const [file, setFile] = useState<File | null>(null);
  const [prompt, setPrompt] = useState<string>('');
  const [result, setResult] = useState<string>('');
  const [status, setStatus] = useState<ProcessingStatus>(ProcessingStatus.IDLE);
  const [progress, setProgress] = useState(0);

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files?.[0]) {
      setFile(e.target.files[0]);
      setResult(''); // Clear previous result
    }
  };

  const handleProcess = async () => {
    if (!file && !prompt.trim()) {
      addLog(t.generalAi.noFile, 'warning');
      return;
    }

    setStatus(ProcessingStatus.PROCESSING);
    setProgress(10);
    addLog("Processing AI Request...", 'info');

    try {
      let input: { data?: string, mimeType?: string, text?: string } = {};

      if (file) {
        addLog(`Reading file: ${file.name}`, 'info');
        
        // Handle Excel/CSV specifically to convert to text context
        if (file.name.match(/\.(xlsx|xls|csv)$/i)) {
           const ab = await file.arrayBuffer();
           const wb = XLSX.read(ab, { type: 'array' });
           // Convert first sheet to CSV text
           const ws = wb.Sheets[wb.SheetNames[0]];
           const csvText = XLSX.utils.sheet_to_csv(ws);
           // Truncate if too huge (Gemini limit approx 1M tokens, but let's be safe with 100k chars for now for speed)
           input.text = csvText.slice(0, 500000); 
           if (csvText.length > 500000) addLog("File too large, truncated first 500k chars.", 'warning');
        } 
        // Text Files
        else if (file.type.startsWith('text/') || file.name.endsWith('.txt') || file.name.endsWith('.md') || file.name.endsWith('.json')) {
           input.text = await file.text();
        }
        // Media Files (Images/PDF)
        else {
           const base64 = await new Promise<string>((resolve) => {
              const reader = new FileReader();
              reader.onload = (e) => {
                 const res = e.target?.result as string;
                 resolve(res.split(',')[1]);
              };
              reader.readAsDataURL(file);
           });
           input.data = base64;
           input.mimeType = file.type;
        }
      } else {
         // Pure text prompt mode
         input.text = ""; 
      }

      setProgress(40);
      const aiResponse = await aiService.processGeneralFile(input, prompt);
      setResult(aiResponse);
      setProgress(100);
      addLog("AI Processing Complete", 'success');

    } catch (e: any) {
      addLog(`Error: ${e.message}`, 'error');
    } finally {
      setStatus(ProcessingStatus.COMPLETED);
    }
  };

  const handleExportTxt = () => {
    if (!result) return;
    const blob = new Blob([result], { type: 'text/plain' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `AI_Result_${Date.now()}.txt`;
    link.click();
  };

  const handleExportExcel = () => {
    if (!result) return;
    
    // Try to parse Markdown Table or JSON
    let rows: any[][] = [];
    
    try {
        // 1. Try JSON
        const jsonMatch = result.match(/\[\s*\{.*?\}\s*\]/s); // Look for JSON array of objects
        if (jsonMatch) {
            const jsonData = JSON.parse(jsonMatch[0]);
            if (Array.isArray(jsonData)) {
                const ws = XLSX.utils.json_to_sheet(jsonData);
                const wb = XLSX.utils.book_new();
                XLSX.utils.book_append_sheet(wb, ws, "Data");
                XLSX.writeFile(wb, `AI_Data_${Date.now()}.xlsx`);
                return;
            }
        }

        // 2. Try Markdown Table
        // Look for lines with |
        const lines = result.split('\n').filter(l => l.trim().startsWith('|'));
        if (lines.length > 2) {
            // Assume first is header, second is separator
            const headers = lines[0].split('|').map(c => c.trim()).filter(c => c);
            const dataRows = lines.slice(2).map(line => 
                line.split('|').map(c => c.trim()).filter((_, i) => i > 0 && i < line.split('|').length - 1)
            );
            
            if (headers.length > 0) {
                const ws = XLSX.utils.aoa_to_sheet([headers, ...dataRows]);
                const wb = XLSX.utils.book_new();
                XLSX.utils.book_append_sheet(wb, ws, "Table");
                XLSX.writeFile(wb, `AI_Table_${Date.now()}.xlsx`);
                return;
            }
        }
    } catch(e) {
        console.error("Parse error", e);
    }

    // Fallback: Just put text in one cell
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet([[result]]);
    XLSX.utils.book_append_sheet(wb, ws, "Result");
    XLSX.writeFile(wb, `AI_Result_${Date.now()}.xlsx`);
  };

  const isTableDetected = result.includes('|---') || result.includes('| ---') || result.includes('[{');

  return (
    <div className="space-y-6">
       
       <div className="bg-white p-6 rounded-lg border border-slate-200 shadow-sm">
          <div className="flex justify-between items-center mb-6">
             <h3 className="font-bold text-slate-700 text-lg flex items-center gap-2">
                <Bot className="text-purple-600" size={24}/> {t.generalAi.title}
             </h3>
             <button onClick={onReset} className="text-sm text-slate-500 hover:text-red-500 underline">{t.common.reset}</button>
          </div>

          <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
             
             {/* LEFT: INPUT */}
             <div className="space-y-4">
                 {/* File Dropzone */}
                 <div className="border-2 border-dashed border-slate-300 rounded-xl p-6 flex flex-col items-center justify-center hover:bg-slate-50 transition-colors relative cursor-pointer group">
                     {file ? (
                         <div className="flex flex-col items-center">
                             {file.name.endsWith('.xlsx') || file.name.endsWith('.csv') ? (
                                 <FileSpreadsheet size={40} className="text-green-600 mb-2"/>
                             ) : file.type.startsWith('image/') ? (
                                 <FileImage size={40} className="text-purple-600 mb-2"/>
                             ) : (
                                 <FileText size={40} className="text-blue-600 mb-2"/>
                             )}
                             <p className="font-bold text-slate-700 text-center break-all">{file.name}</p>
                             <p className="text-xs text-slate-400">{(file.size/1024).toFixed(1)} KB</p>
                             <button 
                                onClick={(e) => { e.stopPropagation(); setFile(null); }}
                                className="absolute top-2 right-2 p-1 bg-white rounded-full shadow hover:text-red-500"
                             >
                                <X size={16}/>
                             </button>
                         </div>
                     ) : (
                         <>
                             <UploadCloud size={40} className="text-slate-300 mb-2 group-hover:text-purple-500 transition-colors"/>
                             <p className="text-sm font-bold text-slate-600">{t.generalAi.upload}</p>
                             <input type="file" className="absolute inset-0 opacity-0 cursor-pointer" onChange={handleFileUpload} />
                         </>
                     )}
                 </div>

                 {/* Prompt Input */}
                 <div>
                     <label className="block text-xs font-bold text-slate-500 uppercase mb-2">{t.generalAi.prompt}</label>
                     <textarea 
                        className="w-full p-3 border rounded-lg text-sm focus:ring-2 focus:ring-purple-500 outline-none resize-none bg-slate-50 focus:bg-white transition-colors"
                        rows={6}
                        placeholder={t.generalAi.promptPlace}
                        value={prompt}
                        onChange={(e) => setPrompt(e.target.value)}
                     />
                 </div>

                 <button 
                    onClick={handleProcess}
                    disabled={status === ProcessingStatus.PROCESSING || (!file && !prompt)}
                    className="w-full py-3 bg-purple-600 text-white rounded-lg font-bold hover:bg-purple-700 flex items-center justify-center gap-2 shadow-md disabled:opacity-50 disabled:cursor-not-allowed transition-all"
                 >
                    {status === ProcessingStatus.PROCESSING ? <RefreshCw className="animate-spin" size={18}/> : <Play size={18}/>}
                    {t.generalAi.run}
                 </button>
                 
                 {status === ProcessingStatus.PROCESSING && <ProgressBar progress={progress} label={t.common.processing} />}
             </div>

             {/* RIGHT: OUTPUT */}
             <div className="flex flex-col h-[500px] bg-slate-50 rounded-xl border border-slate-200 overflow-hidden">
                 <div className="p-3 bg-white border-b flex justify-between items-center">
                     <span className="font-bold text-slate-700 text-sm flex items-center gap-2">
                         <FileText size={16}/> {t.generalAi.output}
                     </span>
                     {result && (
                         <div className="flex gap-2">
                             <button onClick={handleExportTxt} className="p-1.5 text-slate-500 hover:bg-slate-100 rounded" title={t.generalAi.asTxt}>
                                 <FileText size={16}/>
                             </button>
                             <button onClick={handleExportExcel} className={`p-1.5 text-slate-500 hover:bg-slate-100 rounded ${isTableDetected ? 'text-green-600 bg-green-50' : ''}`} title={t.generalAi.asExcel}>
                                 <FileSpreadsheet size={16}/>
                             </button>
                         </div>
                     )}
                 </div>
                 <div className="flex-1 p-4 overflow-y-auto font-mono text-sm text-slate-700 whitespace-pre-wrap leading-relaxed">
                     {result || <span className="text-slate-400 italic">Result will appear here...</span>}
                 </div>
             </div>

          </div>
       </div>
    </div>
  );
};

export default GeneralAiTab;
