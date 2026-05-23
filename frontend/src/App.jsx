import React, { useState, useCallback } from 'react';
import { useDropzone } from 'react-dropzone';
import { Upload, FileSpreadsheet, BarChart3, RefreshCw, Download, Layers, Presentation as PptIcon } from 'lucide-react';
import { ResponsiveContainer, LineChart, Line, BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, Legend } from 'recharts';

export default function Dashboard() {
  const [loading, setLoading] = useState(false);
  const [dashboardData, setDashboardData] = useState(null);
  const [error, setError] = useState(null);

  // Triggered on spreadsheet drop event
  const onDrop = useCallback(async (acceptedFiles) => {
    if (acceptedFiles.length === 0) return;
    
    setLoading(true);
    setError(null);
    const formData = new FormData();
    formData.append("file", acceptedFiles[0]);

    try {
      const response = await fetch("http://localhost:8000/api/upload-and-analyze/", {
        method: "POST",
        body: formData,
      });

      if (!response.ok) throw new Error("An error occurred processing the structural data components.");
      
      const result = await response.json();
      setDashboardData(result);
    } catch (err) {
      setError(err.message);
    } finally {
      setLoading(false);
    }
  }, []);

  const { getRootProps, getInputProps, isDragActive } = useDropzone({
    onDrop,
    accept: {
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'],
      'application/vnd.ms-excel': ['.xls'],
      'text/csv': ['.csv']
    },
    multiple: false
  });

  // Requests the Python server to build and stream back the PowerPoint report
  const exportToPowerPoint = async () => {
    if (!dashboardData) return;
    try {
      const response = await fetch("http://localhost:8000/api/export-presentation/", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          summaryMetrics: dashboardData.summaryMetrics,
          chartConfigurations: dashboardData.chartConfigurations,
          data: dashboardData.data,
          filename: dashboardData.filename
        })
      });

      if (!response.ok) throw new Error("Could not compile editable slide metrics.");
      
      const blob = await response.blob();
      const linkUrl = window.URL.createObjectURL(blob);
      const downloadElement = document.createElement('a');
      downloadElement.href = linkUrl;
      downloadElement.setAttribute('download', `Analytics_Executive_Report.pptx`);
      document.body.appendChild(downloadElement);
      downloadElement.click();
      downloadElement.remove();
    } catch (err) {
      alert(`PowerPoint Packaging Error: ${err.message}`);
    }
  };

  // Convert structured state back to flat user download CSV instantly
  const exportToCsv = () => {
    if (!dashboardData || dashboardData.data.length === 0) return;
    const headers = Object.keys(dashboardData.data[0]).join(",");
    const rows = dashboardData.data.map(row => 
      Object.values(row).map(val => `"${String(val).replace(/"/g, '""')}"`).join(",")
    );
    const csvContent = "data:text/csv;charset=utf-8," + [headers, ...rows].join("\n");
    const encodedUri = encodeURI(csvContent);
    const downloadElement = document.createElement("a");
    downloadElement.setAttribute("href", encodedUri);
    downloadElement.setAttribute("download", `cleaned_${dashboardData.filename.split('.')[0]}.csv`);
    document.body.appendChild(downloadElement);
    downloadElement.click();
    downloadElement.remove();
  };

  return (
    <div className="min-h-screen bg-slate-950 text-slate-100 font-sans p-8">
      {/* Upper Navigation Header bar row layout */}
      <header className="max-w-7xl mx-auto mb-10 flex flex-col sm:flex-row sm:items-center sm:justify-between border-b border-slate-800 pb-6 gap-4">
        <div>
          <h1 className="text-3xl font-extrabold tracking-tight bg-gradient-to-r from-blue-400 to-indigo-400 bg-clip-text text-transparent">
            Omni-Nexus Automated BI Engine
          </h1>
          <p className="text-slate-400 text-sm mt-1">End-to-End Automated Data Engineering, Parsing, & Presentation Pipeline</p>
        </div>
        {dashboardData && (
          <button 
            onClick={() => setDashboardData(null)}
            className="flex items-center gap-2 px-4 py-2 bg-slate-900 border border-slate-700 rounded-lg hover:bg-slate-800 text-sm font-medium transition"
          >
            <RefreshCw size={15} /> Analyze Fresh Sheet
          </button>
        )}
      </header>

      <main className="max-w-7xl mx-auto">
        {error && (
          <div className="mb-6 p-4 bg-red-950/40 border border-red-900 text-red-400 rounded-xl text-sm">
            {error}
          </div>
        )}

        {/* View State A: File Drop Zone Component Container */}
        {!dashboardData && (
          <div className="max-w-2xl mx-auto mt-16">
            <div 
              {...getRootProps()} 
              className={`border-2 border-dashed rounded-2xl p-12 text-center cursor-pointer transition-all ${
                isDragActive ? 'border-blue-500 bg-blue-950/10' : 'border-slate-800 bg-slate-900/50 hover:border-slate-700'
              }`}
            >
              <input {...getInputProps()} />
              <div className="bg-slate-800 p-4 rounded-full w-16 h-16 flex items-center justify-center mx-auto mb-5 shadow-md">
                {loading ? <RefreshCw className="animate-spin text-blue-500" size={26} /> : <Upload className="text-slate-400" size={26} />}
              </div>
              <h3 className="text-lg font-semibold text-slate-200">
                {loading ? "Parsing Data Streams & Normalizing Structures..." : "Upload administrative workbook data"}
              </h3>
              <p className="text-slate-400 text-xs mt-2 max-w-sm mx-auto leading-relaxed">
                Supports Excel (.xlsx, .xls) and CSV datasets. The engineering pipeline will automatically drop null entries and split messy transaction data.
              </p>
            </div>
          </div>
        )}

        {/* View State B: Dynamic Analytical Workspace Panel */}
        {dashboardData && (
          <div className="space-y-8 animate-fadeIn">
            {/* Quick KPI Stats Row panel blocks */}
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-5">
              <div className="bg-slate-900 border border-slate-800 p-5 rounded-xl">
                <p className="text-xs font-medium text-slate-400 uppercase tracking-wider">Processed Records</p>
                <p className="text-3xl font-bold mt-2 text-blue-400">{dashboardData.summaryMetrics.totalRows}</p>
              </div>
              <div className="bg-slate-900 border border-slate-800 p-5 rounded-xl">
                <p className="text-xs font-medium text-slate-400 uppercase tracking-wider">Total Evaluated Columns</p>
                <p className="text-3xl font-bold mt-2 text-indigo-400">{dashboardData.summaryMetrics.totalColumns}</p>
              </div>
              <div className="bg-slate-900 border border-slate-800 p-5 rounded-xl lg:col-span-2 flex flex-col sm:flex-row items-start sm:items-center justify-between gap-4">
                <div className="truncate max-w-xs">
                  <p className="text-xs font-medium text-slate-400 uppercase tracking-wider">Pipeline Source File</p>
                  <p className="text-sm font-semibold mt-2 text-slate-200 flex items-center gap-2 truncate">
                    <FileSpreadsheet size={15} className="text-emerald-500 flex-shrink-0" /> {dashboardData.filename}
                  </p>
                </div>
                <div className="flex gap-2 w-full sm:w-auto">
                  <button onClick={exportToCsv} className="flex-1 sm:flex-initial flex items-center justify-center gap-1.5 bg-slate-800 hover:bg-slate-700 text-slate-200 px-3 py-2 rounded-lg text-xs font-medium transition">
                    <Download size={14} /> Clean CSV
                  </button>
                  <button onClick={exportToPowerPoint} className="flex-1 sm:flex-initial flex items-center justify-center gap-1.5 bg-gradient-to-r from-orange-600 to-red-600 hover:from-orange-500 hover:to-red-500 text-white px-3 py-2 rounded-lg text-xs font-medium shadow-md transition">
                    <PptIcon size={14} /> Download PPTX
                  </button>
                </div>
              </div>
            </div>

            {/* Dynamic Rendering Section for Recommended Charts */}
            <h2 className="text-lg font-bold flex items-center gap-2 border-t border-slate-900 pt-6 mt-4 text-slate-300">
              <BarChart3 size={18} className="text-blue-400" /> Executive Automated Dashboard View
            </h2>
            
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
              {dashboardData.chartConfigurations.map((config, idx) => (
                <div key={idx} className="bg-slate-900/60 border border-slate-800 p-5 rounded-xl shadow-inner">
                  <h3 className="text-xs font-semibold mb-5 text-slate-400 uppercase tracking-wider">{config.title}</h3>
                  <div className="h-64 w-full">
                    <ResponsiveContainer width="100%" height="100%">
                      {config.type === 'line' ? (
                        <LineChart data={dashboardData.data}>
                          <CartesianGrid strokeDasharray="3 3" stroke="#1e293b" />
                          <XAxis dataKey={config.xAxisKey} stroke="#64748b" fontSize={10} tickLine={false} />
                          <YAxis stroke="#64748b" fontSize={10} tickLine={false} />
                          <Tooltip contentStyle={{ backgroundColor: '#0f172a', borderColor: '#334155', color: '#f8fafc' }} />
                          <Legend wrapperStyle={{ fontSize: '11px' }} />
                          <Line type="monotone" dataKey={config.yAxisKey} stroke={config.color} strokeWidth={2} activeDot={{ r: 5 }} />
                        </LineChart>
                      ) : (
                        <BarChart data={dashboardData.data}>
                          <CartesianGrid strokeDasharray="3 3" stroke="#1e293b" />
                          <XAxis dataKey={config.xAxisKey} stroke="#64748b" fontSize={10} tickLine={false} />
                          <YAxis stroke="#64748b" fontSize={10} tickLine={false} />
                          <Tooltip contentStyle={{ backgroundColor: '#0f172a', borderColor: '#334155', color: '#f8fafc' }} />
                          <Legend wrapperStyle={{ fontSize: '11px' }} />
                          <Bar dataKey={config.yAxisKey} fill={config.color} radius={[3, 3, 0, 0]} />
                        </BarChart>
                      )}
                    </ResponsiveContainer>
                  </div>
                </div>
              ))}
            </div>

            {/* In-Browser Structured Grid Spreadsheet Preview Block */}
            <div className="bg-slate-900 border border-slate-800 rounded-xl overflow-hidden shadow-xl">
              <div className="px-5 py-4 border-b border-slate-800 bg-slate-900/50 flex justify-between items-center">
                <h3 className="text-xs font-semibold text-slate-400 uppercase tracking-wider flex items-center gap-2">
                  <Layers size={14} className="text-indigo-400" /> Standard Normalized Data Frame Preview
                </h3>
                <span className="text-[10px] bg-slate-800 text-slate-400 px-2 py-0.5 rounded">Top Row Clusters</span>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse text-[11px]">
                  <thead>
                    <tr className="bg-slate-950 text-slate-400 border-b border-slate-800">
                      {Object.keys(dashboardData.data[0] || {}).map((header) => (
                        <th key={header} className="p-3 font-semibold">{header}</th>
                      ))}
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-800/40">
                    {dashboardData.data.slice(0, 5).map((row, idx) => (
                      <tr key={idx} className="hover:bg-slate-800/20 transition">
                        {Object.values(row).map((val, cIdx) => (
                          <td key={cIdx} className="p-3 text-slate-300 max-w-[180px] truncate">{String(val)}</td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        )}
      </main>
    </div>
  );
}