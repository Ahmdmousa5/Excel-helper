import React, { useState, useEffect, useRef } from 'react';
import { UploadCloud, CheckCircle, Clock, AlertTriangle, Upload, Box, Settings, Building2, Play, Key, FileSpreadsheet, Layers, Download, Link as LinkIcon, X } from 'lucide-react';
import { auditLogger } from '../services/auditService';

interface Props {
  addLog: (msg: string, type?: 'info' | 'success' | 'warning' | 'error') => void;
}

interface MerchantOverview {
  id: number;
  companyName: string;
}

interface StockLocation {
  id: number;
  name: string;
}

const AutoUploadTab: React.FC<Props> = ({ addLog }) => {
  const [magicLink, setMagicLink] = useState('');
  const [token, setToken] = useState('');
  const [file, setFile] = useState<File | null>(null);
  const [merchant, setMerchant] = useState<MerchantOverview | null>(null);
  const [locations, setLocations] = useState<StockLocation[]>([]);
  const [isFetchingInfo, setIsFetchingInfo] = useState(false);
  
  const [uploadType, setUploadType] = useState<'simple' | 'composite'>('simple');
  const [allSelect, setAllSelect] = useState(true);
  const [allSamePrice, setAllSamePrice] = useState(true);
  const [forUpdate, setForUpdate] = useState(true);
  
  const [status, setStatus] = useState<'idle' | 'uploadingToS3' | 'startingImport' | 'polling' | 'done' | 'error'>('idle');
  const [progressData, setProgressData] = useState<{processedRows: number; lastProcessedSku: string; importResultUrl: string} | null>(null);
  
  const [showConfirmModal, setShowConfirmModal] = useState(false);
  const [companyConfirmText, setCompanyConfirmText] = useState('');
  
  // Ref for polling
  const pollingRef = useRef<NodeJS.Timeout | null>(null);

  useEffect(() => {
    return () => stopPolling();
  }, []);

  const stopPolling = () => {
    if (pollingRef.current) {
      clearInterval(pollingRef.current);
      pollingRef.current = null;
    }
  };

  const exchangeMagicLinkForToken = async (link: string) => {
    addLog('Extracting JWT from Magic Link...', 'info');

    // Decode in case it's in a URL encoded component
    const decodedLink = decodeURIComponent(link);
    
    // JWTs always start with eyJ (base64 for {" )
    // We can extract it very safely using a RegEx that strictly matches the 3 base64url segments
    const jwtMatch = decodedLink.match(/(eyJ[a-zA-Z0-9\-_]+)\.(eyJ[a-zA-Z0-9\-_]+)\.([a-zA-Z0-9\-_]*)/);
    
    if (!jwtMatch) {
        throw new Error("Could not find a valid JWT in the provided link.");
    }

    const jwt = jwtMatch[0];
    const payloadSegment = jwtMatch[2];

    addLog('Decoding JWT to extract email...', 'info');
    
    let base64 = payloadSegment.replace(/-/g, '+').replace(/_/g, '/');
    const padLength = (4 - (base64.length % 4)) % 4;
    if (padLength > 0) {
      base64 += '='.repeat(padLength);
    }

    let payload;
    try {
        const jsonPayload = decodeURIComponent(window.atob(base64).split('').map(function(c) {
            return '%' + ('00' + c.charCodeAt(0).toString(16)).slice(-2);
        }).join(''));
        payload = JSON.parse(jsonPayload);
    } catch (e: any) {
        throw new Error(`Failed to decode JWT payload: ${e.message}`);
    }

    const email = payload.email;
    if (!email) throw new Error("Could not extract email from Magic Link token.");

    addLog(`Email found: ${email}. Initiating AWS Cognito handshake...`, 'info');
    const clientId = "69s79l64n4bb9g2foper08r8uq"; 

    // 1. InitiateAuth
    const initRes = await fetch("https://cognito-idp.ap-south-1.amazonaws.com/", {
        method: "POST",
        headers: { "Content-Type": "application/x-amz-json-1.1", "X-Amz-Target": "AWSCognitoIdentityProviderService.InitiateAuth" },
        body: JSON.stringify({
            AuthFlow: "CUSTOM_AUTH",
            ClientId: clientId,
            AuthParameters: { USERNAME: email },
            ClientMetadata: {}
        })
    });
    if (!initRes.ok) throw new Error(`InitiateAuth failed: ${initRes.status}`);
    const initData = await initRes.json();
    if (!initData.Session) throw new Error("InitiateAuth failed to return a Session.");

    addLog('Responding to Auth Challenge...', 'info');
    // 2. RespondToAuthChallenge
    const respondRes = await fetch("https://cognito-idp.ap-south-1.amazonaws.com/", {
        method: "POST",
        headers: { "Content-Type": "application/x-amz-json-1.1", "X-Amz-Target": "AWSCognitoIdentityProviderService.RespondToAuthChallenge" },
        body: JSON.stringify({
            ChallengeName: "CUSTOM_CHALLENGE",
            ChallengeResponses: { USERNAME: email, ANSWER: jwt },
            ClientId: clientId,
            Session: initData.Session,
            ClientMetadata: { authType: "JWT_MAGIC_LINK" }
        })
    });
    
    if (!respondRes.ok) throw new Error(`RespondToAuthChallenge failed: ${respondRes.status}`);
    const respondData = await respondRes.json();
    if (!respondData.AuthenticationResult?.IdToken) throw new Error("RespondToAuthChallenge failed. Magic link may be invalid or expired.");
    
    addLog('Cognito handshake successful! Bearer token retrieved.', 'success');
    return respondData.AuthenticationResult.IdToken;
  };

  const fetchMerchantInfo = async () => {
    if (!magicLink.trim()) {
      addLog('Please enter a Magic Link first', 'warning');
      return;
    }
    
    setIsFetchingInfo(true);
    setMerchant(null);
    setLocations([]);
    
    try {
      const generatedToken = await exchangeMagicLinkForToken(magicLink);
      setToken(generatedToken);

      const headers = {
        'Authorization': `Bearer ${generatedToken}`,
        'Accept': 'application/json, text/plain, */*'
      };

      addLog('Fetching merchant overview...', 'info');
      const overviewRes = await fetch('https://api.platform.rewaatech.com/settings/overview', { headers });
      if (!overviewRes.ok) throw new Error(`Overview fetch failed: ${overviewRes.status}`);
      const overviewData = await overviewRes.json();
      setMerchant({ id: overviewData.id, companyName: overviewData.companyName });
      
      addLog('Fetching stock locations...', 'info');
      const locationRes = await fetch('https://api.platform.rewaatech.com/stock-location', { headers });
      if (!locationRes.ok) throw new Error(`Locations fetch failed: ${locationRes.status}`);
      const locationData = await locationRes.json();
      setLocations(locationData.map((l: any) => ({ id: l.id, name: l.name })));
      
      addLog(`Connected to ${overviewData.companyName} (${locationData.length} locations)`, 'success');
    } catch (err: any) {
      console.error('Validation Error:', err);
      addLog(`Validation failed: ${err.message}`, 'error');
    } finally {
      setIsFetchingInfo(false);
    }
  };

  const startUpload = () => {
    if (!file || !merchant || !token) return;
    setCompanyConfirmText('');
    setShowConfirmModal(true);
  };

  const confirmAndExecuteUpload = async () => {
    if (companyConfirmText !== merchant?.companyName) {
      addLog('Company name does not match! Upload aborted.', 'error');
      return;
    }
    setShowConfirmModal(false);

    setStatus('uploadingToS3');
    addLog('Requesting S3 Upload URL...', 'info');
    await auditLogger.record({
      module: 'Auto Upload',
      action: 'rewaa_product_import',
      severity: 'critical',
      status: 'started',
      target: merchant?.companyName,
      metadata: {
        merchantId: merchant?.id,
        fileName: file?.name,
        uploadType,
        locationCount: locations.length,
        allSelect,
        allSamePrice,
        forUpdate,
      },
    });
    const headers = {
      'Authorization': `Bearer ${token}`,
      'Accept': 'application/json, text/plain, */*',
      'Content-Type': 'application/json'
    };

    try {
      // 1. Get S3 URL
      const s3UrlRes = await fetch('https://api.platform.rewaatech.com/requestImageUploadURL', {
        method: 'POST',
        headers,
        body: JSON.stringify({ type: file?.type || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', name: file?.name })
      });
      if (!s3UrlRes.ok) throw new Error('Failed to get Presigned URL');
      const s3Url = await s3UrlRes.text();
      const cleanS3Url = s3Url.replace(/^"/, '').replace(/"$/, '');
      
      // 2. Put to S3
      addLog('Uploading file to S3...', 'info');
      const s3PutRes = await fetch(cleanS3Url, {
        method: 'PUT',
        headers: { 'Content-Type': file?.type || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' },
        body: file
      });
      if (!s3PutRes.ok) throw new Error('Failed to upload file to S3');
      
      // 3. Start Import
      setStatus('startingImport');
      addLog('Starting product import process...', 'info');
      const importRes = await fetch('https://api.platform.rewaatech.com/products/import?isConfirmed=true', {
        method: 'POST',
        headers,
        body: JSON.stringify({
          fileName: file?.name,
          locationArray: locations.map(l => l.id),
          type: uploadType,
          allSelect,
          allSamePrice,
          forUpdate,
          fromDate: "",
          toDate: "",
          search: "",
          channel: "",
          lang: "en",
          merchantId: merchant?.id
        })
      });
      if (!importRes.ok) throw new Error('Failed to trigger import');
      await auditLogger.record({
        module: 'Auto Upload',
        action: 'rewaa_product_import_started',
        severity: 'critical',
        status: 'succeeded',
        target: merchant?.companyName,
        metadata: {
          merchantId: merchant?.id,
          fileName: file?.name,
          uploadType,
        },
      });
      
      // 4. Polling Process
      setStatus('polling');
      addLog('Import started. Polling for progress...', 'info');
      
      let attempts = 0;
      pollingRef.current = setInterval(async () => {
        attempts++;
        if (attempts > 120) { // 6 minutes max
           stopPolling();
           setStatus('done');
           addLog('Polling timed out after 6 minutes. Process may be complete.', 'warning');
           return;
        }
        try {
          const progRes = await fetch(`https://api.platform.rewaatech.com/products/import/progress?fileName=${encodeURIComponent(file?.name || '')}&merchantId=${merchant?.id}`, { headers });
          if (progRes.ok) {
            const progData = await progRes.json();
            setProgressData(progData);
            if (progData.importResultUrl) {
              stopPolling();
              setStatus('done');
              addLog('Import process completed with result file.', 'success');
              auditLogger.record({
                module: 'Auto Upload',
                action: 'rewaa_product_import_completed',
                severity: 'critical',
                status: 'succeeded',
                target: merchant?.companyName,
                metadata: {
                  merchantId: merchant?.id,
                  fileName: file?.name,
                  processedRows: progData.processedRows,
                  importResultUrl: progData.importResultUrl,
                },
              });
            }
          }
        } catch (e) {
          // just ignore polling errors, keep trying
        }
      }, 3000);
      
    } catch (err: any) {
      stopPolling();
      setStatus('error');
      addLog(`Upload failed: ${err.message}`, 'error');
      await auditLogger.record({
        module: 'Auto Upload',
        action: 'rewaa_product_import',
        severity: 'critical',
        status: 'failed',
        target: merchant?.companyName,
        metadata: {
          merchantId: merchant?.id,
          fileName: file?.name,
          error: err.message,
        },
      });
    }
  };

  const handleStopPolling = () => {
     stopPolling();
     setStatus('done');
     addLog('Polling stopped by user.', 'info');
  };

  return (
    <div className="flex gap-6 h-[calc(100vh-140px)] relative">
      {/* CONFIRMATION MODAL */}
      {showConfirmModal && merchant && (
        <div className="absolute inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-sm rounded-xl">
          <div className="bg-white p-6 rounded-2xl shadow-xl border border-slate-200 w-[500px] max-w-full">
            <div className="flex justify-between items-start mb-4">
              <h3 className="text-xl font-bold text-slate-800 flex items-center gap-2">
                <AlertTriangle className="text-orange-500" /> Confirm Import
              </h3>
              <button onClick={() => setShowConfirmModal(false)} className="text-slate-400 hover:text-slate-600">
                <X size={20} />
              </button>
            </div>
            <div className="mb-6 space-y-4">
               <p className="text-sm text-slate-600">
                 This will import all products directly to <strong className="text-slate-800 bg-slate-100 px-1 rounded">{merchant.companyName}</strong>. 
                 This action cannot be undone.
               </p>
               <div>
                  <label className="text-xs font-bold text-slate-500 block mb-1">
                    Please enter the company name to confirm the import:
                  </label>
                  <input 
                    type="text" 
                    value={companyConfirmText}
                    onChange={(e) => setCompanyConfirmText(e.target.value)}
                    placeholder={merchant.companyName}
                    className="w-full px-3 py-2 border border-slate-300 rounded-lg focus:outline-none focus:border-red-500 font-medium text-sm"
                  />
               </div>
            </div>
            <div className="flex justify-end gap-3">
               <button 
                 onClick={() => setShowConfirmModal(false)}
                 className="px-4 py-2 font-bold text-slate-600 bg-slate-100 hover:bg-slate-200 rounded-lg transition"
               >
                 Cancel
               </button>
               <button 
                 onClick={confirmAndExecuteUpload}
                 disabled={companyConfirmText !== merchant.companyName}
                 className={`px-4 py-2 font-bold text-white rounded-lg transition ${companyConfirmText === merchant.companyName ? 'bg-red-600 hover:bg-red-700' : 'bg-red-300 cursor-not-allowed'}`}
               >
                 Yes, Start Import
               </button>
            </div>
          </div>
        </div>
      )}

      {/* LEFT PANEL - CONFIG */}
      <div className="w-1/3 flex flex-col gap-6 bg-white p-6 rounded-xl border border-slate-200 shadow-sm overflow-y-auto custom-scrollbar">
        
        {/* Magic Link Area */}
        <div>
           <h2 className="text-lg font-bold text-slate-800 flex items-center gap-2 mb-2">
              <LinkIcon className="text-blue-600" size={20} />
              Magic Link
           </h2>
           <p className="text-xs text-slate-500 mb-3 block">Paste the target account's magic link or JWT.</p>
           <div className="flex flex-col gap-3">
               <input
                 type="text"
                 value={magicLink}
                 onChange={(e) => setMagicLink(e.target.value)}
                 placeholder="https://import.dev.mims.rewaatech.com/?token=..."
                 className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:border-blue-500 font-mono"
               />
               <button 
                 onClick={fetchMerchantInfo}
                 disabled={isFetchingInfo || !magicLink.trim()}
                 className="w-full py-2 bg-slate-800 text-white rounded-lg text-sm font-semibold hover:bg-slate-700 transition"
               >
                  {isFetchingInfo ? 'Authenticating & Loading...' : 'Load Account Details'}
               </button>
           </div>
        </div>

        {/* Account Info */}
        <div className={`p-4 rounded-xl border ${merchant ? 'bg-blue-50 border-blue-200' : 'bg-slate-50 border-slate-200'}`}>
            <h3 className="font-bold text-sm text-slate-700 mb-2 flex items-center gap-2">
              <Building2 size={16} className={merchant ? 'text-blue-600' : 'text-slate-400'}/>
              Account Details
            </h3>
            {merchant ? (
              <div className="space-y-1 text-sm bg-white p-2 rounded border border-blue-100">
                <div className="flex justify-between"><span className="text-slate-500">Name:</span> <span className="font-bold">{merchant.companyName}</span></div>
                <div className="flex justify-between"><span className="text-slate-500">ID:</span> <span className="font-bold text-blue-600">{merchant.id}</span></div>
                <div className="flex justify-between"><span className="text-slate-500">Locations:</span> <span>{locations.length}</span></div>
              </div>
            ) : (
              <p className="text-xs text-slate-400 text-center py-2">No account loaded yet</p>
            )}
        </div>

        {/* Upload Settings */}
        <div>
           <h2 className="text-lg font-bold text-slate-800 flex items-center gap-2 mb-4 mt-2 border-t pt-4">
              <Settings className="text-blue-600" size={20} />
              Upload Options
           </h2>
           <div className="space-y-4">
              {/* Type Select */}
              <div>
                <label className="text-xs font-bold text-slate-500 mb-1 block">Product Type</label>
                <div className="flex gap-2">
                  {(['simple', 'composite'] as const).map(t => (
                    <button
                      key={t}
                      onClick={() => setUploadType(t)}
                      className={`flex-1 py-1.5 px-3 rounded-md text-xs font-semibold border transition ${uploadType === t ? 'bg-blue-100 text-blue-700 border-blue-300' : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-50'}`}
                    >
                      {t.charAt(0).toUpperCase() + t.slice(1)}
                    </button>
                  ))}
                </div>
              </div>

              {/* Toggles */}
              <div className="space-y-2">
                <label className="flex items-center gap-2 cursor-pointer bg-slate-50 p-2 rounded border border-slate-200 hover:bg-slate-100 transition">
                  <input type="checkbox" checked={allSelect} onChange={e => setAllSelect(e.target.checked)} className="rounded text-blue-600" />
                  <span className="text-xs font-medium text-slate-700">Apply to all locations</span>
                </label>
                
                <label className="flex items-center gap-2 cursor-pointer bg-slate-50 p-2 rounded border border-slate-200 hover:bg-slate-100 transition">
                  <input type="checkbox" checked={allSamePrice} onChange={e => setAllSamePrice(e.target.checked)} className="rounded text-blue-600" />
                  <span className="text-xs font-medium text-slate-700 leading-tight">Apply same settings across all locations (Retail, Wholesale, Buy Price, Tax Code)</span>
                </label>
                
                <label className="flex items-center gap-2 cursor-pointer bg-slate-50 p-2 rounded border border-slate-200 hover:bg-slate-100 transition">
                  <input type="checkbox" checked={forUpdate} onChange={e => setForUpdate(e.target.checked)} className="rounded text-blue-600" />
                  <span className="text-xs font-medium text-slate-700">This is an update</span>
                </label>
              </div>
           </div>
        </div>
      </div>

      {/* RIGHT PANEL - EXECUTION */}
      <div className="w-2/3 flex flex-col gap-6">
         {/* File Selection */}
         <div className="bg-white p-6 rounded-xl border border-slate-200 shadow-sm">
            <h2 className="text-lg font-bold text-slate-800 flex items-center gap-2 mb-4">
                <FileSpreadsheet className="text-blue-600" size={20} />
                Select File
            </h2>
            <label className={`flex flex-col h-32 justify-center items-center gap-2 rounded-xl border-2 border-dashed transition-all cursor-pointer ${file ? 'border-green-400 bg-green-50' : 'border-slate-300 hover:border-blue-400 hover:bg-slate-50'}`}>
                {file ? <CheckCircle size={32} className="text-green-500" /> : <UploadCloud size={32} className="text-slate-400" />}
                <div className="text-center">
                    <span className="font-bold text-sm block text-slate-700">{file ? file.name : 'Click to select Excel/CSV file to upload'}</span>
                    <span className="text-xs opacity-70 text-slate-500">{file ? `${(file.size/1024).toFixed(1)} KB` : 'Make sure columns match Rewaa template'}</span>
                </div>
                <input type="file" onChange={(e) => setFile(e.target.files?.[0] || null)} className="hidden" accept=".xlsx,.xls,.csv" />
            </label>
         </div>

         {/* Execution Progress */}
         <div className="bg-white p-6 rounded-xl border border-slate-200 shadow-sm flex-1 flex flex-col">
            <h2 className="text-lg font-bold text-slate-800 flex items-center gap-2 mb-4">
                <Play className="text-blue-600" size={20} />
                Execution
            </h2>

            {/* Status Visuals */}
            <div className="flex-1 flex gap-4 flex-col items-center justify-center text-center">
                {status === 'idle' && <Box size={40} className="text-slate-200" />}
                {status === 'uploadingToS3' && <><Upload size={40} className="text-blue-400 animate-bounce" /><p className="text-sm font-medium text-slate-600">Uploading to Rewaa Storage...</p></>}
                {status === 'startingImport' && <><Settings size={40} className="text-purple-400 animate-spin" /><p className="text-sm font-medium text-slate-600">Initializing Import Process...</p></>}
                {status === 'polling' && (
                  <div className="flex flex-col items-center gap-3 w-full max-w-sm">
                    <Clock size={40} className="text-orange-400 animate-pulse" />
                    <p className="text-sm font-bold text-slate-700">Importing in background...</p>
                    <div className="w-full bg-slate-100 rounded-full h-2 mb-2"><div className="bg-orange-400 h-2 rounded-full w-2/3 animate-pulse"></div></div>
                    {progressData && (
                      <div className="bg-slate-50 p-4 rounded-lg w-full border border-slate-200 text-sm">
                        <div className="flex justify-between mb-1"><span className="text-slate-500">Processed Rows:</span><span className="font-bold">{progressData.processedRows}</span></div>
                        <div className="flex justify-between"><span className="text-slate-500">Last SKU:</span><span className="font-mono text-xs">{progressData.lastProcessedSku || '-'}</span></div>
                      </div>
                    )}
                    <button onClick={handleStopPolling} className="mt-2 text-xs font-bold text-slate-500 hover:text-red-500 transition border border-slate-200 rounded px-3 py-1 hover:border-red-200 hover:bg-red-50">Stop Polling manually</button>
                  </div>
                )}
                {status === 'done' && (
                  <div className="flex flex-col items-center gap-4 w-full">
                    <CheckCircle size={48} className="text-green-500" />
                    <h3 className="text-xl font-bold text-slate-800">Import Finished!</h3>
                    {progressData?.importResultUrl && (
                      <a href={progressData.importResultUrl} target="_blank" rel="noreferrer" className="flex items-center gap-2 bg-blue-50 text-blue-700 px-6 py-3 rounded-xl font-bold border border-blue-200 hover:bg-blue-100 transition">
                        <Download size={18} /> Download Import Results
                      </a>
                    )}
                  </div>
                )}
                {status === 'error' && (
                  <div className="flex flex-col items-center gap-2">
                    <AlertTriangle size={48} className="text-red-500" />
                    <h3 className="text-xl font-bold text-slate-800">Import Failed</h3>
                    <p className="text-sm text-slate-500">Check the logs for more details.</p>
                  </div>
                )}
            </div>

            <button 
              onClick={startUpload}
              disabled={!merchant || !file || ['uploadingToS3', 'startingImport', 'polling'].includes(status)}
              className={`w-full py-4 rounded-xl font-bold text-white shadow-md transition-all active:scale-95 flex justify-center items-center gap-2 mt-auto
                 ${!merchant || !file || ['uploadingToS3', 'startingImport', 'polling'].includes(status) ? 'bg-slate-300 cursor-not-allowed' : 'bg-blue-600 hover:bg-blue-700'}`}
            >
               {['uploadingToS3', 'startingImport', 'polling'].includes(status) ? 'Processing...' : 'Upload & Start Import'}
            </button>
         </div>
      </div>

    </div>
  );
};

export default AutoUploadTab;
