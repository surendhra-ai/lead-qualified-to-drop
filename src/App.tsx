import React, { useState, useCallback } from 'react';
import { Upload, FileText, AlertCircle, Loader2, Download, BarChart2, Table as TableIcon, Filter } from 'lucide-react';
import Papa from 'papaparse';
import * as XLSX from 'xlsx';
import { Lead, AnalysisSummary } from './types';
import { analyzeLeadRemarks } from './services/geminiService';
import { BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip as RechartsTooltip, ResponsiveContainer, Cell } from 'recharts';

const COLORS = ['#4f46e5', '#0ea5e9', '#10b981', '#f59e0b', '#ef4444'];

export default function App() {
  const [leads, setLeads] = useState<Lead[]>([]);
  const [availableStatuses, setAvailableStatuses] = useState<string[]>([]);
  const [selectedStatuses, setSelectedStatuses] = useState<string[]>([]);
  const [filterIsQualified, setFilterIsQualified] = useState<'All' | 'True' | 'False'>('True');
  const [analyzing, setAnalyzing] = useState(false);
  const [progress, setProgress] = useState<{ current: number, total: number } | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [activeTab, setActiveTab] = useState<'table' | 'chart' | 'analytics'>('table');

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setError(null);
    setLeads([]);

    const fileExtension = file.name.split('.').pop()?.toLowerCase();

    if (fileExtension === 'csv') {
      Papa.parse(file, {
        header: true,
        skipEmptyLines: true,
        complete: (results) => {
          processData(results.data as any[]);
        },
        error: (err) => {
          setError(`Error parsing CSV: ${err.message}`);
        }
      });
    } else if (fileExtension === 'xlsx' || fileExtension === 'xls') {
      const reader = new FileReader();
      reader.onload = (evt) => {
        try {
          const ab = evt.target?.result as ArrayBuffer;
          const wb = XLSX.read(ab, { type: 'array' });
          const wsname = wb.SheetNames[0];
          const ws = wb.Sheets[wsname];
          const data = XLSX.utils.sheet_to_json(ws);
          processData(data);
        } catch (err: any) {
          setError(`Error parsing Excel: ${err.message}`);
        }
      };
      reader.readAsArrayBuffer(file);
    } else {
      setError('Unsupported file format. Please upload a CSV or Excel file.');
    }
  };

  const processData = (data: any[]) => {
    if (data.length === 0) {
      setError('The uploaded file is empty.');
      return;
    }

    // Find column names (case-insensitive)
    const firstRow = data[0];
    const keys = Object.keys(firstRow);
    
    const getColName = (possibleNames: string[]) => {
      return keys.find(k => possibleNames.some(pn => k.toLowerCase().includes(pn.toLowerCase())));
    };

    const leadIdCol = getColName(['Lead ID', 'Lead Name', 'Lead', 'ID', 'Email']);
    const lastModifiedCol = getColName(['Last Modified', 'Modified On', 'Modified', 'Date', 'Created']);
    const isQualifiedCol = getColName(['Is Qualified?', 'Is Qualified', 'Qualified']);
    const statusCol = getColName(['Lead Status', 'Status']);
    const remarksCol = getColName(['Remarks', 'Remark', 'Notes', 'Description']);
    const dispositionCol = getColName(['Disposition']);
    const droppedReasonCol = getColName(['Dropped Reason', 'Drop Reason']);
    const leadTypeCol = getColName(['Lead Type', 'Type']);
    const leadSourceCol = getColName(['Lead Source', 'Source']);
    const leadSubSourceCol = getColName(['Lead Sub Source', 'Sub Source']);

    if (!isQualifiedCol || !statusCol || !remarksCol) {
      setError(`Missing required columns. Found: ${keys.join(', ')}. Expected variations of 'Is Qualified?', 'Lead Status', and 'Remarks'.`);
      return;
    }

    let processedData = [...data];

    // Sort by Lead ID and Last Modified
    if (leadIdCol) {
      processedData.sort((a, b) => {
        const idA = String(a[leadIdCol] || '');
        const idB = String(b[leadIdCol] || '');
        if (idA !== idB) return idA.localeCompare(idB);
        
        if (lastModifiedCol) {
          const dateA = new Date(a[lastModifiedCol]).getTime() || 0;
          const dateB = new Date(b[lastModifiedCol]).getTime() || 0;
          return dateA - dateB; // Ascending
        }
        return 0;
      });
    }

    // Group by Lead ID
    const groupedLeads = new Map<string, any[]>();
    
    if (leadIdCol) {
      processedData.forEach(row => {
        const id = String(row[leadIdCol] || '').trim();
        if (!id) {
          groupedLeads.set(Math.random().toString(), [row]);
        } else {
          if (!groupedLeads.has(id)) groupedLeads.set(id, []);
          groupedLeads.get(id)!.push(row);
        }
      });
    } else {
      processedData.forEach((row, i) => groupedLeads.set(`row_${i}`, [row]));
    }

    const processedLeads: Lead[] = [];
    let index = 0;

    groupedLeads.forEach((rows, id) => {
      const latestRow = rows[rows.length - 1]; // Most recent state

      const combinedRemarks = rows.map(r => {
        const dateStr = lastModifiedCol && r[lastModifiedCol] ? `[${r[lastModifiedCol]}] ` : '';
        const remark = String(r[remarksCol] || '').trim();
        return remark ? `${dateStr}${remark}` : '';
      }).filter(Boolean).join('\n');

      const combinedDisposition = rows.map(r => String(r[dispositionCol] || '').trim())
        .filter((val, idx, arr) => val && val !== arr[idx - 1]) // Filter out consecutive duplicates
        .join(' -> ');
        
      const combinedDroppedReason = rows.map(r => String(r[droppedReasonCol] || '').trim())
        .filter((val, idx, arr) => val && val !== arr[idx - 1])
        .join(' -> ');

      const isQualVal = String(latestRow[isQualifiedCol] || '').toLowerCase().trim();
      const isQualified = isQualVal === 'true' || isQualVal === 'yes' || isQualVal === '1' || isQualVal === 'y';
      
      const status = String(latestRow[statusCol] || '').trim();
      const leadType = leadTypeCol ? String(latestRow[leadTypeCol] || '').trim() : '';
      const leadSource = leadSourceCol ? String(latestRow[leadSourceCol] || '').trim() : '';
      const leadSubSource = leadSubSourceCol ? String(latestRow[leadSubSourceCol] || '').trim() : '';

      const mergedOriginalData = { ...latestRow };
      mergedOriginalData[remarksCol] = combinedRemarks;
      if (dispositionCol) mergedOriginalData[dispositionCol] = combinedDisposition;
      if (droppedReasonCol) mergedOriginalData[droppedReasonCol] = combinedDroppedReason;

      processedLeads.push({
        id: `lead_${index++}`,
        originalData: mergedOriginalData,
        isQualified,
        status,
        remarks: combinedRemarks,
        disposition: combinedDisposition,
        droppedReason: combinedDroppedReason,
        leadType,
        leadSource,
        leadSubSource,
      });
    });

    setLeads(processedLeads);

    const uniqueStatuses = Array.from(new Set(processedLeads.map(l => l.status))).filter(Boolean);
    setAvailableStatuses(uniqueStatuses);
    const defaultStatuses = uniqueStatuses.filter(s => ['qualified', 'sv planned', 'dropped'].includes(s.toLowerCase()));
    setSelectedStatuses(defaultStatuses.length > 0 ? defaultStatuses : uniqueStatuses);
    setFilterIsQualified('True');
  };

  const eligibleLeads = React.useMemo(() => {
    return leads.filter(l => {
      const matchQualified = filterIsQualified === 'All' ? true : filterIsQualified === 'True' ? l.isQualified : !l.isQualified;
      const matchStatus = selectedStatuses.length === 0 ? true : selectedStatuses.includes(l.status);
      return matchQualified && matchStatus;
    });
  }, [leads, filterIsQualified, selectedStatuses]);

  const handleAnalyze = async () => {
    setError(null);
    setAnalyzing(true);
    setProgress({ current: 0, total: 0 });

    try {
      const leadsToAnalyze = eligibleLeads.filter(l => l.remarks.length > 0);

      if (leadsToAnalyze.length === 0) {
        setError('No leads match the selected filters with non-empty remarks.');
        setAnalyzing(false);
        setProgress(null);
        return;
      }

      // Prepare data for Gemini
      const geminiInput = leadsToAnalyze.map(l => ({
        id: l.id,
        remark: l.remarks,
        disposition: l.disposition,
        droppedReason: l.droppedReason
      }));

      // In a real app with thousands of leads, we'd batch this.
      // For this prototype, we'll send up to 200 at a time to avoid token limits.
      const batchSize = 200;
      let allResults: { id: string, ai_result: string }[] = [];
      
      setProgress({ current: 0, total: geminiInput.length });

      for (let i = 0; i < geminiInput.length; i += batchSize) {
        const batch = geminiInput.slice(i, i + batchSize);
        const batchResults = await analyzeLeadRemarks(batch);
        allResults = [...allResults, ...batchResults];
        setProgress({ current: Math.min(i + batchSize, geminiInput.length), total: geminiInput.length });
      }

      // Merge results back
      const resultMap = new Map(allResults.map(r => [r.id, r.ai_result]));
      
      const updatedLeads = leads.map(l => {
        if (resultMap.has(l.id)) {
          return { ...l, aiResult: resultMap.get(l.id) };
        }
        return l;
      });

      setLeads(updatedLeads);
    } catch (err: any) {
      setError(`Analysis failed: ${err.message}`);
    } finally {
      setAnalyzing(false);
      setProgress(null);
    }
  };

  const handleDownload = () => {
    if (eligibleLeads.length === 0) return;

    // Add AI Result to original data
    const exportData = eligibleLeads.map(l => ({
      ...l.originalData,
      'AI Result': l.aiResult || ''
    }));

    const ws = XLSX.utils.json_to_sheet(exportData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Analyzed Leads");
    XLSX.writeFile(wb, "Analyzed_Leads.xlsx");
  };

  // Calculate summary for chart
  const summaryData: AnalysisSummary[] = React.useMemo(() => {
    const counts: Record<string, number> = {};
    eligibleLeads.forEach(l => {
      if (l.aiResult) {
        counts[l.aiResult] = (counts[l.aiResult] || 0) + 1;
      }
    });
    return Object.entries(counts)
      .map(([reason, count]) => ({ reason, count }))
      .sort((a, b) => b.count - a.count);
  }, [eligibleLeads]);

  const analyzedCount = eligibleLeads.filter(l => l.aiResult).length;
  const eligibleCount = eligibleLeads.length;

  const analyticsData = React.useMemo(() => {
    const getDistribution = (field: keyof Lead) => {
      const counts: Record<string, number> = {};
      eligibleLeads.forEach(l => {
        const val = (l[field] as string) || 'Unknown';
        counts[val] = (counts[val] || 0) + 1;
      });
      return Object.entries(counts)
        .map(([name, count]) => ({ name, count }))
        .sort((a, b) => b.count - a.count)
        .slice(0, 10); // top 10
    };

    return {
      leadType: getDistribution('leadType'),
      leadSource: getDistribution('leadSource'),
      leadSubSource: getDistribution('leadSubSource'),
    };
  }, [eligibleLeads]);

  const toggleStatus = (status: string) => {
    setSelectedStatuses(prev => 
      prev.includes(status) ? prev.filter(s => s !== status) : [...prev, status]
    );
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans">
      <header className="bg-white border-b border-slate-200 sticky top-0 z-10">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 h-16 flex items-center justify-between">
          <div className="flex items-center space-x-3">
            <div className="bg-indigo-600 p-2 rounded-lg">
              <BarChart2 className="w-5 h-5 text-white" />
            </div>
            <h1 className="text-xl font-semibold text-slate-800">Lead Analysis Expert</h1>
          </div>
          {leads.length > 0 && (
            <div className="flex items-center space-x-4">
              <span className="text-sm text-slate-500">
                {leads.length} total leads • {eligibleCount} eligible • {analyzedCount} analyzed
              </span>
              <button
                onClick={handleDownload}
                disabled={analyzedCount === 0}
                className="flex items-center space-x-2 px-4 py-2 bg-white border border-slate-300 rounded-lg text-sm font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 disabled:cursor-not-allowed transition-colors"
              >
                <Download className="w-4 h-4" />
                <span>Export Results</span>
              </button>
              <button
                onClick={handleAnalyze}
                disabled={analyzing || eligibleCount === 0}
                className="flex items-center space-x-2 px-4 py-2 bg-indigo-600 text-white rounded-lg text-sm font-medium hover:bg-indigo-700 disabled:opacity-50 disabled:cursor-not-allowed transition-colors shadow-sm"
              >
                {analyzing ? <Loader2 className="w-4 h-4 animate-spin" /> : <BarChart2 className="w-4 h-4" />}
                <span>
                  {analyzing 
                    ? (progress && progress.total > 0 ? `Analyzing ${progress.current}/${progress.total}...` : 'Analyzing...') 
                    : 'Analyze Drop-offs'}
                </span>
              </button>
            </div>
          )}
        </div>
      </header>

      <main className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-8">
        {error && (
          <div className="mb-6 p-4 bg-red-50 border border-red-200 rounded-xl flex items-start space-x-3 text-red-700">
            <AlertCircle className="w-5 h-5 flex-shrink-0 mt-0.5" />
            <p className="text-sm">{error}</p>
          </div>
        )}

        {leads.length === 0 ? (
          <div className="bg-white border border-slate-200 rounded-2xl p-12 flex flex-col items-center justify-center text-center shadow-sm">
            <div className="w-16 h-16 bg-indigo-50 rounded-full flex items-center justify-center mb-4">
              <Upload className="w-8 h-8 text-indigo-600" />
            </div>
            <h2 className="text-xl font-semibold text-slate-800 mb-2">Upload Lead Data</h2>
            <p className="text-slate-500 max-w-md mb-8">
              Upload a CSV or Excel file containing your leads. Ensure it has columns for <span className="font-medium text-slate-700">Is Qualified?</span>, <span className="font-medium text-slate-700">Lead Status</span>, and <span className="font-medium text-slate-700">Remarks</span>.
              <br/><span className="text-xs mt-2 block">Tip: Include <b>Lead ID</b> and <b>Last Modified</b> columns to automatically merge multiple interactions for the same lead.</span>
            </p>
            <label className="relative cursor-pointer bg-indigo-600 hover:bg-indigo-700 text-white px-6 py-3 rounded-xl font-medium transition-colors shadow-sm flex items-center space-x-2">
              <FileText className="w-5 h-5" />
              <span>Select File</span>
              <input
                type="file"
                accept=".csv, .xlsx, .xls"
                className="absolute inset-0 w-full h-full opacity-0 cursor-pointer"
                onChange={handleFileUpload}
              />
            </label>
          </div>
        ) : (
          <div className="space-y-6">
            <div className="bg-white border border-slate-200 rounded-2xl p-5 shadow-sm">
              <div className="flex items-center space-x-2 mb-4">
                <Filter className="w-5 h-5 text-slate-500" />
                <h3 className="text-sm font-semibold text-slate-700">Filter Leads</h3>
              </div>
              <div className="flex flex-col md:flex-row gap-6">
                <div>
                  <label className="block text-xs font-medium text-slate-500 uppercase tracking-wider mb-2">Is Qualified?</label>
                  <div className="flex space-x-2">
                    {['All', 'True', 'False'].map(opt => (
                      <button
                        key={opt}
                        onClick={() => setFilterIsQualified(opt as any)}
                        className={`px-3 py-1.5 text-sm font-medium rounded-lg transition-colors ${filterIsQualified === opt ? 'bg-indigo-100 text-indigo-700 border border-indigo-200' : 'bg-slate-50 text-slate-600 border border-slate-200 hover:bg-slate-100'}`}
                      >
                        {opt}
                      </button>
                    ))}
                  </div>
                </div>
                
                <div className="flex-1">
                  <label className="block text-xs font-medium text-slate-500 uppercase tracking-wider mb-2">Lead Status (Multi-select)</label>
                  <div className="flex flex-wrap gap-2">
                    {availableStatuses.map(status => {
                      const isSelected = selectedStatuses.includes(status);
                      return (
                        <button
                          key={status}
                          onClick={() => toggleStatus(status)}
                          className={`px-3 py-1.5 text-sm font-medium rounded-lg transition-colors ${isSelected ? 'bg-indigo-600 text-white shadow-sm' : 'bg-slate-50 text-slate-600 border border-slate-200 hover:bg-slate-100'}`}
                        >
                          {status}
                        </button>
                      );
                    })}
                  </div>
                </div>
              </div>
            </div>

            {analyzedCount > 0 && (
              <div className="bg-white border border-slate-200 rounded-2xl p-6 shadow-sm">
                <div className="flex items-center justify-between mb-6">
                  <h3 className="text-lg font-semibold text-slate-800">Analysis Summary</h3>
                  <div className="flex bg-slate-100 p-1 rounded-lg">
                    <button
                      onClick={() => setActiveTab('table')}
                      className={`px-3 py-1.5 text-sm font-medium rounded-md transition-colors ${activeTab === 'table' ? 'bg-white text-slate-800 shadow-sm' : 'text-slate-500 hover:text-slate-700'}`}
                    >
                      <div className="flex items-center space-x-1.5">
                        <TableIcon className="w-4 h-4" />
                        <span>Summary</span>
                      </div>
                    </button>
                    <button
                      onClick={() => setActiveTab('chart')}
                      className={`px-3 py-1.5 text-sm font-medium rounded-md transition-colors ${activeTab === 'chart' ? 'bg-white text-slate-800 shadow-sm' : 'text-slate-500 hover:text-slate-700'}`}
                    >
                      <div className="flex items-center space-x-1.5">
                        <BarChart2 className="w-4 h-4" />
                        <span>Chart</span>
                      </div>
                    </button>
                    <button
                      onClick={() => setActiveTab('analytics')}
                      className={`px-3 py-1.5 text-sm font-medium rounded-md transition-colors ${activeTab === 'analytics' ? 'bg-white text-slate-800 shadow-sm' : 'text-slate-500 hover:text-slate-700'}`}
                    >
                      <div className="flex items-center space-x-1.5">
                        <BarChart2 className="w-4 h-4" />
                        <span>Analytics</span>
                      </div>
                    </button>
                  </div>
                </div>

                {activeTab === 'analytics' ? (
                  <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
                    <div className="bg-slate-50 border border-slate-100 rounded-xl p-4">
                      <h4 className="text-sm font-semibold text-slate-700 mb-4">Lead Type</h4>
                      <div className="h-64">
                        <ResponsiveContainer width="100%" height="100%">
                          <BarChart data={analyticsData.leadType} layout="vertical" margin={{ top: 5, right: 20, left: 40, bottom: 5 }}>
                            <CartesianGrid strokeDasharray="3 3" horizontal={false} stroke="#e2e8f0" />
                            <XAxis type="number" axisLine={false} tickLine={false} tick={{ fill: '#64748b', fontSize: 12 }} />
                            <YAxis dataKey="name" type="category" axisLine={false} tickLine={false} tick={{ fill: '#64748b', fontSize: 12 }} width={80} />
                            <RechartsTooltip cursor={{ fill: '#f1f5f9' }} contentStyle={{ borderRadius: '8px', border: 'none', boxShadow: '0 4px 6px -1px rgb(0 0 0 / 0.1)' }} />
                            <Bar dataKey="count" fill="#4f46e5" radius={[0, 4, 4, 0]} />
                          </BarChart>
                        </ResponsiveContainer>
                      </div>
                    </div>
                    <div className="bg-slate-50 border border-slate-100 rounded-xl p-4">
                      <h4 className="text-sm font-semibold text-slate-700 mb-4">Lead Source</h4>
                      <div className="h-64">
                        <ResponsiveContainer width="100%" height="100%">
                          <BarChart data={analyticsData.leadSource} layout="vertical" margin={{ top: 5, right: 20, left: 40, bottom: 5 }}>
                            <CartesianGrid strokeDasharray="3 3" horizontal={false} stroke="#e2e8f0" />
                            <XAxis type="number" axisLine={false} tickLine={false} tick={{ fill: '#64748b', fontSize: 12 }} />
                            <YAxis dataKey="name" type="category" axisLine={false} tickLine={false} tick={{ fill: '#64748b', fontSize: 12 }} width={80} />
                            <RechartsTooltip cursor={{ fill: '#f1f5f9' }} contentStyle={{ borderRadius: '8px', border: 'none', boxShadow: '0 4px 6px -1px rgb(0 0 0 / 0.1)' }} />
                            <Bar dataKey="count" fill="#0ea5e9" radius={[0, 4, 4, 0]} />
                          </BarChart>
                        </ResponsiveContainer>
                      </div>
                    </div>
                    <div className="bg-slate-50 border border-slate-100 rounded-xl p-4">
                      <h4 className="text-sm font-semibold text-slate-700 mb-4">Lead Sub Source</h4>
                      <div className="h-64">
                        <ResponsiveContainer width="100%" height="100%">
                          <BarChart data={analyticsData.leadSubSource} layout="vertical" margin={{ top: 5, right: 20, left: 40, bottom: 5 }}>
                            <CartesianGrid strokeDasharray="3 3" horizontal={false} stroke="#e2e8f0" />
                            <XAxis type="number" axisLine={false} tickLine={false} tick={{ fill: '#64748b', fontSize: 12 }} />
                            <YAxis dataKey="name" type="category" axisLine={false} tickLine={false} tick={{ fill: '#64748b', fontSize: 12 }} width={80} />
                            <RechartsTooltip cursor={{ fill: '#f1f5f9' }} contentStyle={{ borderRadius: '8px', border: 'none', boxShadow: '0 4px 6px -1px rgb(0 0 0 / 0.1)' }} />
                            <Bar dataKey="count" fill="#10b981" radius={[0, 4, 4, 0]} />
                          </BarChart>
                        </ResponsiveContainer>
                      </div>
                    </div>
                  </div>
                ) : activeTab === 'chart' ? (
                  <div className="h-80 w-full">
                    <ResponsiveContainer width="100%" height="100%">
                      <BarChart data={summaryData} margin={{ top: 20, right: 30, left: 20, bottom: 60 }}>
                        <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#e2e8f0" />
                        <XAxis 
                          dataKey="reason" 
                          axisLine={false}
                          tickLine={false}
                          tick={{ fill: '#64748b', fontSize: 12 }}
                          angle={-45}
                          textAnchor="end"
                          height={80}
                        />
                        <YAxis 
                          axisLine={false}
                          tickLine={false}
                          tick={{ fill: '#64748b', fontSize: 12 }}
                        />
                        <RechartsTooltip 
                          cursor={{ fill: '#f1f5f9' }}
                          contentStyle={{ borderRadius: '8px', border: 'none', boxShadow: '0 4px 6px -1px rgb(0 0 0 / 0.1)' }}
                        />
                        <Bar dataKey="count" radius={[4, 4, 0, 0]}>
                          {summaryData.map((entry, index) => (
                            <Cell key={`cell-${index}`} fill={COLORS[index % COLORS.length]} />
                          ))}
                        </Bar>
                      </BarChart>
                    </ResponsiveContainer>
                  </div>
                ) : (
                  <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-4">
                    {summaryData.map((item, idx) => (
                      <div key={item.reason} className="bg-slate-50 border border-slate-100 rounded-xl p-4 flex flex-col">
                        <span className="text-2xl font-bold text-slate-800 mb-1">{item.count}</span>
                        <span className="text-sm font-medium text-slate-600 leading-tight">{item.reason}</span>
                        <div className="mt-3 h-1.5 w-full bg-slate-200 rounded-full overflow-hidden">
                          <div 
                            className="h-full rounded-full" 
                            style={{ 
                              width: `${(item.count / analyzedCount) * 100}%`,
                              backgroundColor: COLORS[idx % COLORS.length]
                            }}
                          />
                        </div>
                      </div>
                    ))}
                  </div>
                )}
              </div>
            )}

            <div className="bg-white border border-slate-200 rounded-2xl shadow-sm overflow-hidden flex flex-col" style={{ maxHeight: '600px' }}>
              <div className="overflow-x-auto overflow-y-auto flex-1">
                <table className="min-w-full divide-y divide-slate-200">
                  <thead className="bg-slate-50 sticky top-0 z-10">
                    <tr>
                      <th scope="col" className="px-6 py-3 text-left text-xs font-medium text-slate-500 uppercase tracking-wider whitespace-nowrap">
                        Is Qualified?
                      </th>
                      <th scope="col" className="px-6 py-3 text-left text-xs font-medium text-slate-500 uppercase tracking-wider whitespace-nowrap">
                        Status
                      </th>
                      <th scope="col" className="px-6 py-3 text-left text-xs font-medium text-slate-500 uppercase tracking-wider whitespace-nowrap">
                        Disposition
                      </th>
                      <th scope="col" className="px-6 py-3 text-left text-xs font-medium text-slate-500 uppercase tracking-wider">
                        Remarks
                      </th>
                      <th scope="col" className="px-6 py-3 text-left text-xs font-medium text-slate-500 uppercase tracking-wider whitespace-nowrap">
                        Type / Source
                      </th>
                      <th scope="col" className="px-6 py-3 text-left text-xs font-medium text-indigo-600 uppercase tracking-wider whitespace-nowrap bg-indigo-50/50">
                        AI Result
                      </th>
                    </tr>
                  </thead>
                  <tbody className="bg-white divide-y divide-slate-200">
                    {eligibleLeads.slice(0, 100).map((lead) => {
                      return (
                        <tr key={lead.id} className="hover:bg-slate-50">
                          <td className="px-6 py-4 whitespace-nowrap">
                            <span className={`inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-medium ${lead.isQualified ? 'bg-green-100 text-green-800' : 'bg-slate-100 text-slate-800'}`}>
                              {lead.isQualified ? 'True' : 'False'}
                            </span>
                          </td>
                          <td className="px-6 py-4 whitespace-nowrap text-sm text-slate-700">
                            {lead.status}
                          </td>
                          <td className="px-6 py-4 whitespace-nowrap text-sm text-slate-600">
                            {lead.disposition || '-'}
                          </td>
                          <td className="px-6 py-4 text-sm text-slate-600 max-w-xs truncate" title={lead.remarks}>
                            {lead.remarks || <span className="text-slate-400 italic">No remarks</span>}
                            {lead.droppedReason && (
                              <div className="text-xs text-red-500 mt-1 truncate" title={lead.droppedReason}>
                                Drop: {lead.droppedReason}
                              </div>
                            )}
                          </td>
                          <td className="px-6 py-4 whitespace-nowrap text-xs text-slate-500">
                            <div>{lead.leadType || '-'}</div>
                            <div className="text-slate-400">{lead.leadSource || '-'} / {lead.leadSubSource || '-'}</div>
                          </td>
                          <td className="px-6 py-4 whitespace-nowrap text-sm font-medium bg-indigo-50/30">
                            {lead.aiResult ? (
                              <span className="text-indigo-700">{lead.aiResult}</span>
                            ) : (
                              <span className="text-slate-400 italic">-</span>
                            )}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
              {eligibleLeads.length > 100 && (
                <div className="bg-slate-50 px-6 py-3 border-t border-slate-200 text-sm text-slate-500 text-center">
                  Showing first 100 rows. Export to see all data.
                </div>
              )}
            </div>
          </div>
        )}
      </main>
    </div>
  );
}
