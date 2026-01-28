import './index.css';
import React, { useState, useMemo, useEffect } from 'react';
import { 
  BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer, 
  PieChart, Pie, Cell, ScatterChart, Scatter, ZAxis, LineChart, Line 
} from 'recharts';
import { 
  LayoutDashboard, 
  Users, 
  Layers, 
  Target, 
  TrendingUp, 
  AlertTriangle,
  ChevronRight,
  Info,
  Upload,
  FileSpreadsheet,
  X,
  Plus
} from 'lucide-react';

const COLORS = ['#3b82f6', '#10b981', '#f59e0b', '#ef4444', '#8b5cf6', '#ec4899', '#06b6d4'];

const App = () => {
  const [activeTab, setActiveTab] = useState('overview');
  const [data, setData] = useState([]);
  const [fileName, setFileName] = useState(null);
  const [isLibLoaded, setIsLibLoaded] = useState(false);

  // Load SheetJS for Excel support
  useEffect(() => {
    const script = document.createElement('script');
    script.src = 'https://cdn.sheetjs.com/xlsx-0.20.1/package/dist/xlsx.full.min.js';
    script.async = true;
    script.onload = () => setIsLibLoaded(true);
    document.head.appendChild(script);
  }, []);

  const processRawData = (jsonData) => {
    return jsonData.map(row => {
      const entry = {};
      Object.keys(row).forEach(key => {
        const lowerKey = key.toLowerCase();
        const value = row[key];

        // Advanced mapping to handle specific Jira export variations
        if (lowerKey.includes('epic')) entry.epic = value || 'N/A';
        if (lowerKey.includes('jira') || lowerKey.includes('key') || lowerKey.includes('no')) entry.jira = value;
        if (lowerKey.includes('module') || lowerKey.includes('component')) entry.module = value || 'Uncategorized';
        if (lowerKey.includes('assignee')) entry.assignee = value || 'Unassigned';
        if (lowerKey.includes('point')) entry.points = parseFloat(value) || 0;
        if (lowerKey.includes('release') || lowerKey.includes('version')) entry.release = value || 'Unknown Release';
      });
      return entry;
    }).filter(item => item.jira); // We need at least a Jira ID to count it
  };

  const handleFileUpload = (event) => {
    const file = event.target.files[0];
    if (!file) return;

    setFileName(file.name);
    const reader = new FileReader();
    const isExcel = file.name.endsWith('.xlsx') || file.name.endsWith('.xls');

    reader.onload = (e) => {
      const bstr = e.target.result;

      try {
        if (isExcel && window.XLSX) {
          const workbook = window.XLSX.read(bstr, { type: 'binary' });
          const firstSheetName = workbook.SheetNames[0];
          const worksheet = workbook.Sheets[firstSheetName];
          const jsonData = window.XLSX.utils.sheet_to_json(worksheet);
          setData(processRawData(jsonData));
        } else {
          // CSV Fallback
          const text = bstr;
          const rows = text.split('\n').filter(row => row.trim().length > 0);
          if (rows.length < 2) return;
          const headers = rows[0].split(',').map(h => h.trim());
          const jsonData = rows.slice(1).map(row => {
            const values = row.split(',');
            const obj = {};
            headers.forEach((h, i) => obj[h] = values[i]?.trim());
            return obj;
          });
          setData(processRawData(jsonData));
        }
      } catch (err) {
        console.error("Error parsing file:", err);
      }
    };

    if (isExcel) {
      reader.readAsBinaryString(file);
    } else {
      reader.readAsText(file);
    }
  };

  const resetData = () => {
    setData([]);
    setFileName(null);
  };

  // Derived Analytics (Only calculated if data exists)
  const teamData = useMemo(() => {
    const map = {};
    data.forEach(d => {
      if (d.assignee) map[d.assignee] = (map[d.assignee] || 0) + d.points;
    });
    return Object.entries(map).map(([name, points]) => ({ name, points }));
  }, [data]);

  const moduleData = useMemo(() => {
    const map = {};
    data.forEach(d => {
      if (d.module) map[d.module] = (map[d.module] || 0) + d.points;
    });
    return Object.entries(map).map(([name, value]) => ({ name, value }));
  }, [data]);

  const epicData = useMemo(() => {
    const map = {};
    data.forEach(d => {
      if (d.epic) map[d.epic] = (map[d.epic] || 0) + d.points;
    });
    return Object.entries(map).map(([name, points]) => ({ name, points }));
  }, [data]);

  const velocityData = useMemo(() => {
    const map = {};
    data.forEach(d => {
      const rel = d.release || 'Unset';
      if (!map[rel]) map[rel] = { release: rel, points: 0, items: 0 };
      map[rel].points += d.points;
      map[rel].items += 1;
    });
    return Object.values(map).sort((a, b) => a.release.localeCompare(b.release));
  }, [data]);

  const complexityData = useMemo(() => {
    const map = {};
    data.forEach(d => {
      if (d.module) {
        if (!map[d.module]) map[d.module] = { name: d.module, points: 0, count: 0 };
        map[d.module].points += d.points;
        map[d.module].count += 1;
      }
    });
    return Object.values(map);
  }, [data]);

  const Card = ({ title, children, icon: Icon, description }) => (
    <div className="bg-white rounded-xl shadow-sm border border-slate-200 p-6 flex flex-col h-full">
      <div className="flex items-center justify-between mb-4">
        <div className="flex items-center gap-3">
          <div className="p-2 bg-blue-50 text-blue-600 rounded-lg">
            <Icon size={20} />
          </div>
          <div>
            <h3 className="font-semibold text-slate-800">{title}</h3>
            {description && <p className="text-xs text-slate-500 mt-0.5">{description}</p>}
          </div>
        </div>
      </div>
      <div className="flex-1 min-h-[300px]">
        {children}
      </div>
    </div>
  );

  return (
    <div className="min-h-screen bg-slate-50 p-4 md:p-8 font-sans">
      <header className="flex flex-col md:flex-row md:items-center justify-between gap-4 mb-8">
        <div>
          <h1 className="text-2xl font-bold text-slate-900">Sprint Retrospective: Release Insights</h1>
          <p className="text-slate-600">Dynamic visualization from your Jira exports</p>
        </div>

        <div className="flex items-center gap-3">
          {!fileName ? (
            <label className="flex items-center gap-2 px-4 py-2 bg-blue-600 text-white rounded-lg shadow-md cursor-pointer hover:bg-blue-700 transition-colors">
              <Upload size={18} />
              <div className="text-left">
                <span className="text-sm font-bold block leading-none">Upload Jira File</span>
                <span className="text-[10px] opacity-80">CSV or XLSX</span>
              </div>
              <input type="file" accept=".csv, .xlsx, .xls" className="hidden" onChange={handleFileUpload} />
            </label>
          ) : (
            <div className="flex items-center gap-2 px-3 py-2 bg-white border border-blue-200 rounded-lg shadow-sm">
              <FileSpreadsheet size={18} className="text-blue-600" />
              <span className="text-sm font-medium text-slate-700 max-w-[150px] truncate">{fileName}</span>
              <button onClick={resetData} className="p-1 hover:bg-red-50 rounded-full text-slate-400 hover:text-red-500 transition-colors">
                <X size={14} />
              </button>
            </div>
          )}
        </div>
      </header>

      {data.length === 0 ? (
        <div className="max-w-2xl mx-auto mt-20 text-center">
          <div className="w-24 h-24 bg-blue-100 text-blue-600 rounded-full flex items-center justify-center mx-auto mb-6">
            <Plus size={40} />
          </div>
          <h2 className="text-2xl font-bold text-slate-800 mb-2">No Data Available</h2>
          <p className="text-slate-500 mb-8">
            Please upload your Jira Release export (Excel or CSV) to generate performance visualizations and insights for your team.
          </p>
          <div className="grid grid-cols-1 md:grid-cols-3 gap-4 text-left">
            <div className="p-4 bg-white border border-slate-200 rounded-lg">
              <div className="text-blue-600 mb-2 font-bold text-lg">1</div>
              <p className="text-xs text-slate-600">Export Jira data with columns for Epic, Module, Assignee, and Story Points.</p>
            </div>
            <div className="p-4 bg-white border border-slate-200 rounded-lg">
              <div className="text-blue-600 mb-2 font-bold text-lg">2</div>
              <p className="text-xs text-slate-600">Click the upload button above to select your workbook or CSV.</p>
            </div>
            <div className="p-4 bg-white border border-slate-200 rounded-lg">
              <div className="text-blue-600 mb-2 font-bold text-lg">3</div>
              <p className="text-xs text-slate-600">Analyze team performance, technical debt, and strategic alignment.</p>
            </div>
          </div>
        </div>
      ) : (
        <>
          {/* Tabs Navigation */}
          <div className="flex gap-2 mb-8 bg-white p-1 rounded-lg border border-slate-200 w-fit overflow-x-auto max-w-full">
            {[
              { id: 'overview', label: 'Overview', icon: LayoutDashboard },
              { id: 'team', label: 'Team Balance', icon: Users },
              { id: 'modules', label: 'Module Health', icon: Layers },
              { id: 'strategic', label: 'Strategy', icon: Target },
            ].map((tab) => (
              <button
                key={tab.id}
                onClick={() => setActiveTab(tab.id)}
                className={`flex items-center gap-2 px-4 py-2 rounded-md transition-all whitespace-nowrap ${
                  activeTab === tab.id 
                  ? 'bg-blue-600 text-white shadow-sm' 
                  : 'text-slate-600 hover:bg-slate-100'
                }`}
              >
                <tab.icon size={18} />
                <span className="font-medium text-sm md:text-base">{tab.label}</span>
              </button>
            ))}
          </div>

          <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
            {activeTab === 'overview' && (
              <>
                <Card 
                  title="Velocity Trend (Throughput)" 
                  icon={TrendingUp}
                  description="Story points and count of items per release version"
                >
                  <ResponsiveContainer width="100%" height="100%">
                    <LineChart data={velocityData}>
                      <CartesianGrid strokeDasharray="3 3" vertical={false} />
                      <XAxis dataKey="release" />
                      <YAxis yAxisId="left" orientation="left" stroke="#3b82f6" />
                      <YAxis yAxisId="right" orientation="right" stroke="#10b981" />
                      <Tooltip />
                      <Legend />
                      <Line yAxisId="left" type="monotone" dataKey="points" name="Total Points" stroke="#3b82f6" strokeWidth={3} />
                      <Line yAxisId="right" type="monotone" dataKey="items" name="Total Items" stroke="#10b981" strokeWidth={3} />
                    </LineChart>
                  </ResponsiveContainer>
                </Card>

                <Card 
                  title="Module Distribution" 
                  icon={Layers}
                  description="Where the team's effort is focused by module"
                >
                  <ResponsiveContainer width="100%" height="100%">
                    <PieChart>
                      <Pie
                        data={moduleData}
                        cx="50%"
                        cy="50%"
                        innerRadius={60}
                        outerRadius={100}
                        paddingAngle={5}
                        dataKey="value"
                        label={({ name, percent }) => `${name} ${(percent * 100).toFixed(0)}%`}
                      >
                        {moduleData.map((entry, index) => (
                          <Cell key={`cell-${index}`} fill={COLORS[index % COLORS.length]} />
                        ))}
                      </Pie>
                      <Tooltip />
                    </PieChart>
                  </ResponsiveContainer>
                </Card>
              </>
            )}

            {activeTab === 'team' && (
              <>
                <Card 
                  title="Team Balance" 
                  icon={Users}
                  description="Total story points completed per team member"
                >
                  <ResponsiveContainer width="100%" height="100%">
                    <BarChart data={teamData} layout="vertical">
                      <CartesianGrid strokeDasharray="3 3" horizontal={true} vertical={false} />
                      <XAxis type="number" />
                      <YAxis dataKey="name" type="category" width={100} tick={{fontSize: 12}} />
                      <Tooltip cursor={{fill: '#f1f5f9'}} />
                      <Bar dataKey="points" name="Points Completed" fill="#3b82f6" radius={[0, 4, 4, 0]} barSize={30} />
                    </BarChart>
                  </ResponsiveContainer>
                </Card>
                
                <div className="bg-blue-50 border border-blue-200 rounded-xl p-6 h-full flex flex-col">
                  <h4 className="flex items-center gap-2 text-blue-800 font-bold mb-4">
                    <Info size={20} /> Scrum Master Insights
                  </h4>
                  <div className="space-y-4 flex-1">
                    <div className="bg-white p-4 rounded-lg border border-blue-100 shadow-sm">
                      <div className="text-sm font-bold text-slate-500 uppercase tracking-wider mb-2">Engagement</div>
                      <div className="text-3xl font-bold text-blue-600">{teamData.length} Developers</div>
                      <p className="text-xs text-slate-500 mt-1">Contributing to this release data set.</p>
                    </div>
                    <div className="bg-white p-4 rounded-lg border border-blue-100 shadow-sm">
                      <div className="text-sm font-bold text-slate-500 uppercase tracking-wider mb-2">Pace</div>
                      <div className="text-3xl font-bold text-blue-600">
                        {teamData.length ? (teamData.reduce((acc, curr) => acc + curr.points, 0) / teamData.length).toFixed(1) : 0}
                      </div>
                      <p className="text-xs text-slate-500 mt-1">Average points per person.</p>
                    </div>
                  </div>
                </div>
              </>
            )}

            {activeTab === 'modules' && (
              <>
                <Card 
                  title="Technical Complexity" 
                  icon={AlertTriangle}
                  description="Point density by module (Higher = More Complex)"
                >
                  <ResponsiveContainer width="100%" height="100%">
                    <ScatterChart margin={{ top: 20, right: 20, bottom: 20, left: 20 }}>
                      <CartesianGrid strokeDasharray="3 3" />
                      <XAxis type="number" dataKey="count" name="Jira Count" unit=" items" />
                      <YAxis type="number" dataKey="points" name="Total Points" unit=" pts" />
                      <ZAxis type="number" range={[100, 1000]} />
                      <Tooltip cursor={{ strokeDasharray: '3 3' }} />
                      <Scatter name="Modules" data={complexityData} fill="#8b5cf6">
                        {complexityData.map((entry, index) => (
                          <Cell key={`cell-${index}`} fill={COLORS[index % COLORS.length]} />
                        ))}
                      </Scatter>
                    </ScatterChart>
                  </ResponsiveContainer>
                </Card>
                <div className="bg-amber-50 border border-amber-200 rounded-xl p-6">
                  <h4 className="text-amber-800 font-bold mb-3 flex items-center gap-2">
                    <AlertTriangle size={18} /> High-Maintenance Modules
                  </h4>
                  <div className="space-y-2">
                    {complexityData.sort((a,b) => (b.points/b.count) - (a.points/a.count)).slice(0, 5).map((m, i) => (
                      <div key={i} className="flex justify-between items-center bg-white/50 p-2 rounded">
                        <span className="text-xs font-bold text-slate-700">{m.name}</span>
                        <span className="text-xs font-bold text-amber-700">
                          {(m.points / m.count).toFixed(1)} pts/item
                        </span>
                      </div>
                    ))}
                  </div>
                </div>
              </>
            )}

            {activeTab === 'strategic' && (
              <>
                <Card 
                  title="Epic Investment" 
                  icon={Target}
                  description="Alignment with high-level business goals"
                >
                  <ResponsiveContainer width="100%" height="100%">
                    <BarChart data={epicData}>
                      <CartesianGrid strokeDasharray="3 3" vertical={false} />
                      <XAxis dataKey="name" tick={{fontSize: 10}} interval={0} angle={-35} textAnchor="end" height={80} />
                      <YAxis />
                      <Tooltip />
                      <Bar dataKey="points" fill="#10b981" radius={[4, 4, 0, 0]} />
                    </BarChart>
                  </ResponsiveContainer>
                </Card>
                <div className="p-6 bg-white rounded-xl border border-slate-200">
                   <h4 className="font-bold text-slate-800 mb-4">Strategic Focus</h4>
                   <div className="space-y-4">
                     {epicData.sort((a,b) => b.points - a.points).slice(0, 5).map((epic, i) => (
                       <div key={i}>
                         <div className="flex justify-between text-xs mb-1">
                           <span className="font-bold text-slate-600">{epic.name}</span>
                           <span className="text-slate-400">{epic.points} pts</span>
                         </div>
                         <div className="h-1.5 w-full bg-slate-100 rounded-full overflow-hidden">
                           <div 
                             className="h-full bg-green-500 transition-all duration-700" 
                             style={{ width: `${(epic.points / Math.max(...epicData.map(e => e.points)) * 100)}%` }}
                           ></div>
                         </div>
                       </div>
                     ))}
                   </div>
                </div>
              </>
            )}
          </div>
        </>
      )}

      <footer className="mt-12 pt-8 border-t border-slate-200 text-center text-slate-400 text-xs flex items-center justify-center gap-4">
        <span>Team Performance Analytics</span>
        <span>•</span>
        <span>Upload CSV/XLSX to Start</span>
        <span>•</span>
        <span>Scrum Master Dashboard</span>
      </footer>
    </div>
  );
};

export default App;