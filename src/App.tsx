import { useEffect, useState, useRef } from 'react';
import * as Tabs from '@radix-ui/react-tabs';
import * as Dialog from '@radix-ui/react-dialog';
import * as xlsx from 'xlsx';
import Papa from 'papaparse';
import { 
  BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip as RechartsTooltip, Legend, ResponsiveContainer,
  PieChart, Pie, Cell
} from 'recharts';
import { Plus, Search, RefreshCw, X, FileEdit, Activity, Upload, Download } from 'lucide-react';
import { format } from 'date-fns';
import { motion } from 'motion/react';
import { cn } from './lib/utils';
import { RecordData } from './types';

const HEADERS = [
  "MÃ SỔ GHI CHỈ SỐ", "ĐỊA CHỈ", "MÃ KHÁCH HÀNG", "TÊN KHÁCH HÀNG", "MÃ CÔNG TƠ", 
  "HỆ SỐ NHÂN", "ĐƠN VỊ BÁO THÔNG TIN", "NHÂN VIÊN BÁO THÔNG TIN", "NỘI DUNG THÔNG TIN", 
  "GHI CHÚ", "NGÀY BÁO THÔNG TIN", "TỜ TRÌNH SỐ", "SỐ LẦN BÁO THÔNG TIN", 
  "NGƯỜI ĐƯỢC GIAO XỬ LÝ", "NGÀY XỬ LÝ", "KẾT QUẢ XỬ LÝ", "TRẠNG THÁI"
];

const COLORS = ['#10B981', '#F59E0B', '#3B82F6', '#EF4444'];
const DEFAULT_GAS_URL = 'https://script.google.com/macros/s/AKfycbx4nRwvn2Z-F7ASfGPkA60odzUaa-JgPneyTHk-JHwNmbViS57C64YW9GA6X4o_dGa1/exec';

export default function App() {
  const gasUrl = DEFAULT_GAS_URL;
  
  const [data, setData] = useState<RecordData[]>([]);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState('');
  
  const [search, setSearch] = useState('');
  const [filterStatus, setFilterStatus] = useState<'all' | 'processing' | 'completed'>('all');
  
  const [isExcelModalOpen, setIsExcelModalOpen] = useState(false);
  const [isEditModalOpen, setIsEditModalOpen] = useState(false);
  const [selectedRecord, setSelectedRecord] = useState<RecordData | null>(null);

  const [formData, setFormData] = useState<Partial<RecordData>>({});
  const [isSubmitting, setIsSubmitting] = useState(false);
  const [uploadProgress, setUploadProgress] = useState<{current: number, total: number} | null>(null);
  
  const [staffList, setStaffList] = useState<{msnv: string, name: string}[]>([]);
  
  const fileInputRef = useRef<HTMLInputElement>(null);

  const fetchData = async () => {
    if (!gasUrl) return;
    setLoading(true);
    setError('');
    try {
      const response = await fetch(gasUrl);
      const text = await response.text();
      
      try {
        const json = JSON.parse(text);
        if (Array.isArray(json)) {
          // Backward compatibility for GAS script that returns raw array
          setData(json);
        } else if (json.status === 'success') {
          setData(json.data);
        } else {
          setError(json.message || 'Lỗi khi tải dữ liệu từ Google Apps Script.');
        }
      } catch (parseError) {
        // Có thể GAS trả về trang HTML báo lỗi của Google
        if (text.includes('Cannot read properties of null') && text.includes('getDataRange')) {
           setError('Lỗi: Apps Script không tìm thấy trang tính. Vui lòng đảm bảo Google Sheet của bạn không bị trống hoặc cập nhật mã nguồn GAS để dùng getSheets()[0]');
        } else {
           setError('Lỗi kết nối hoặc URL không đúng định dạng. GAS trả về: ' + text.substring(0, 100) + '...');
        }
      }
    } catch (err: any) {
      setError('Không thể kết nối đến Web App URL: ' + err.message);
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    if (gasUrl) {
      fetchData();
    }
    
    // Fetch danh sách nhân viên xử lý
    fetch('https://docs.google.com/spreadsheets/d/1PobA8kcnuvsttI8TnVYNk6yPQARrlscs9EVpJLpaiRE/export?format=csv&gid=856532435')
      .then(res => res.text())
      .then(csv => {
        Papa.parse(csv, {
          header: true,
          complete: (results) => {
             const parsedStaff = results.data
               .filter((r: any) => r['Họ và tên'])
               .map((r: any) => ({
                 msnv: r['MSNV'] || '',
                 name: r['Họ và tên']
               }));
             setStaffList(parsedStaff);
          }
        });
      })
      .catch(err => console.error("Error fetching staff", err));
  }, [gasUrl]);

  const handleInputChange = (e: React.ChangeEvent<HTMLInputElement | HTMLTextAreaElement | HTMLSelectElement>) => {
    setFormData(prev => ({ ...prev, [e.target.name]: e.target.value }));
  };

  const handleSubmitUpdate = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!gasUrl || !selectedRecord) return;
    setIsSubmitting(true);
    try {
      const payload: any = { 
        "MÃ SỔ GHI CHỈ SỐ": selectedRecord["MÃ SỔ GHI CHỈ SỐ"],
        "MÃ CÔNG TƠ": selectedRecord["MÃ CÔNG TƠ"],
        "NGƯỜI ĐƯỢC GIAO XỬ LÝ": formData["NGƯỜI ĐƯỢC GIAO XỬ LÝ"] || "",
        "NGÀY XỬ LÝ": formData["TRẠNG THÁI"] === "Đã xử lý" ? (formData["NGÀY XỬ LÝ"] || "") : "",
        "KẾT QUẢ XỬ LÝ": formData["KẾT QUẢ XỬ LÝ"] || "",
        "TRẠNG THÁI": formData["TRẠNG THÁI"] || "Đang xử lý"
      };
      
      const res = await fetch(gasUrl, {
        method: 'POST',
        body: JSON.stringify({ action: 'update', payload })
      });
      const result = await res.json();
      if (result.status === 'success') {
        const updatedRecord = { ...selectedRecord, ...payload };
        setData(prev => prev.map(item => 
          (item["MÃ SỔ GHI CHỈ SỐ"] === selectedRecord["MÃ SỔ GHI CHỈ SỐ"] && item["MÃ CÔNG TƠ"] === selectedRecord["MÃ CÔNG TƠ"])
            ? updatedRecord : item
        ));
        setIsEditModalOpen(false);
        setFormData({});
        setSelectedRecord(null);
      } else {
        alert("Lỗi: " + result.message);
      }
    } catch (err: any) {
      alert("Lỗi kết nối: " + err.message);
    } finally {
      setIsSubmitting(false);
    }
  };

  const filteredData = data.filter(item => {
    const s = search.toLowerCase();
    const matchSearch = (item["TÊN KHÁCH HÀNG"] || "").toLowerCase().includes(s) ||
      (item["MÃ KHÁCH HÀNG"] || "").toLowerCase().includes(s) ||
      (item["MÃ CÔNG TƠ"] || "").toLowerCase().includes(s);
      
    if (!matchSearch) return false;
    
    if (filterStatus === 'processing') return item["TRẠNG THÁI"] !== "Đã xử lý";
    if (filterStatus === 'completed') return item["TRẠNG THÁI"] === "Đã xử lý";
    return true;
  });

  const totalRecords = data.length;
  const processingCount = data.filter(d => d["TRẠNG THÁI"] !== "Đã xử lý").length;
  const completedCount = data.filter(d => d["TRẠNG THÁI"] === "Đã xử lý").length;

  const pieData = [
    { name: 'Đã xử lý', value: completedCount },
    { name: 'Đang/Chưa xử lý', value: processingCount },
  ];

  const byUnit = data.reduce((acc, curr) => {
    const unit = curr["ĐƠN VỊ BÁO THÔNG TIN"] || 'Khác';
    acc[unit] = (acc[unit] || 0) + 1;
    return acc;
  }, {} as Record<string, number>);

  const barData = Object.keys(byUnit).map(key => ({
    name: key,
    total: byUnit[key]
  }));

  const assigneeStats = data.reduce((acc, current) => {
    const rawAssignee = current["NGƯỜI ĐƯỢC GIAO XỬ LÝ"];
    const assignee = rawAssignee && String(rawAssignee).trim() !== "" ? String(rawAssignee).trim() : "Chưa giao";
    if (!acc[assignee]) {
      acc[assignee] = { name: assignee, total: 0, completed: 0, processing: 0 };
    }
    acc[assignee].total += 1;
    if (current["TRẠNG THÁI"] === "Đã xử lý") {
      acc[assignee].completed += 1;
    } else {
      acc[assignee].processing += 1;
    }
    return acc;
  }, {} as Record<string, {name: string, total: number, completed: number, processing: number}>);

  const assigneeData = Object.values(assigneeStats).sort((a, b) => b.total - a.total);

  return (
    <div className="flex flex-col h-screen bg-[#f8fafc] text-slate-900 font-sans overflow-hidden">
      {/* Header Section */}
      <header className="bg-slate-800 text-white px-4 sm:px-6 py-2 sm:py-3 flex flex-row items-center justify-between shadow-md shrink-0">
        <div className="flex items-center gap-2 sm:gap-3 min-w-0">
          <div className="p-1.5 sm:p-2 bg-blue-500 rounded-lg shrink-0">
            <Activity className="w-5 h-5 sm:w-6 sm:h-6" />
          </div>
          <div className="min-w-0">
            <h1 className="text-sm sm:text-lg font-bold leading-tight uppercase truncate">Quản Lý Xử Lý Công Tơ Hư Hỏng PCVT</h1>
            <p className="text-[10px] sm:text-xs text-slate-400 uppercase tracking-widest hidden sm:block truncate">Theo dõi & Khắc phục hư hỏng thiết bị</p>
          </div>
        </div>
        <div className="flex items-center gap-2 sm:gap-4 shrink-0 pl-2">
          <div className="hidden sm:block text-right mr-4 border-r border-slate-600 pr-4">
            <p className="text-[10px] text-slate-400">Cập nhật lần cuối</p>
            <p className="text-sm font-mono">{format(new Date(), 'HH:mm:ss - dd/MM/yyyy')}</p>
          </div>
          <button 
            onClick={() => setIsExcelModalOpen(true)}
            className="hidden sm:flex bg-green-600 hover:bg-green-500 px-3 py-2 sm:px-4 sm:py-2 rounded-lg font-bold text-sm items-center gap-2 text-white transition-all shadow-sm"
          >
            <Upload className="w-4 h-4" />
            <span>Cập nhật dữ liệu</span>
          </button>
        </div>
      </header>

      {/* Main Content Area */}
      <main className="flex-1 p-0 sm:p-6 overflow-hidden flex flex-col gap-6 relative">

        {error && (
          <div className="bg-red-50 border border-red-200 text-red-800 p-4 rounded-lg mx-4 sm:mx-0 mt-4 sm:mt-0 text-sm font-medium flex justify-between items-start">
            <div className="flex-1">
              {error}
            </div>
            <button onClick={() => setError('')} className="p-1 text-red-500 hover:text-red-700 ml-4">
              <X className="w-5 h-5" />
            </button>
          </div>
        )}

        {gasUrl && !error && (
          <Tabs.Root defaultValue="dashboard" className="flex-1 flex flex-col min-h-0">
            <Tabs.List className="bg-white border-b border-slate-200 px-4 sm:px-6 flex gap-4 sm:gap-8 shrink-0">
              <Tabs.Trigger 
                value="dashboard"
                className="py-3 border-b-2 border-transparent text-slate-500 hover:text-slate-700 font-medium text-sm data-[state=active]:border-blue-600 data-[state=active]:text-blue-600 data-[state=active]:font-bold outline-none uppercase"
              >
                Tổng Quan
              </Tabs.Trigger>
              <Tabs.Trigger 
                value="details"
                className="py-3 border-b-2 border-transparent text-slate-500 hover:text-slate-700 font-medium text-sm data-[state=active]:border-blue-600 data-[state=active]:text-blue-600 data-[state=active]:font-bold outline-none uppercase"
              >
                CHI TIẾT
              </Tabs.Trigger>
            </Tabs.List>

            <Tabs.Content value="dashboard" asChild className="outline-none">
              <motion.div 
                initial={{ opacity: 0, y: 15 }} 
                animate={{ opacity: 1, y: 0 }} 
                transition={{ duration: 0.4, ease: "easeOut" }}
                className="flex-1 overflow-auto p-4 sm:p-2 space-y-6"
              >
                <div className="grid grid-cols-2 md:grid-cols-4 gap-4 shrink-0">
                <div className="bg-white p-4 rounded-xl border border-slate-200 shadow-sm">
                  <p className="text-slate-500 text-xs font-bold uppercase mb-1">Tổng báo hỏng</p>
                  <p className="text-3xl font-bold text-slate-800">{totalRecords}</p>
                </div>
                <div className="bg-white p-4 rounded-xl border border-slate-200 shadow-sm">
                  <p className="text-slate-500 text-xs font-bold uppercase mb-1">Đã xử lý</p>
                  <p className="text-3xl font-bold text-green-600">{completedCount}</p>
                  <div className="mt-2 w-full bg-slate-100 h-1.5 rounded-full">
                    <div className="bg-green-500 h-1.5 rounded-full transition-all duration-500" style={{ width: `${totalRecords ? (completedCount / totalRecords) * 100 : 0}%` }}></div>
                  </div>
                </div>
                <div className="bg-white p-4 rounded-xl border border-slate-200 shadow-sm">
                  <p className="text-slate-500 text-xs font-bold uppercase mb-1">Đang/Chưa xử lý</p>
                  <p className="text-3xl font-bold text-amber-500">{processingCount}</p>
                </div>
                <div className="bg-white p-4 rounded-xl border border-blue-200 bg-blue-50 shadow-sm">
                  <p className="text-blue-600 text-xs font-bold uppercase mb-1">Tỷ lệ hoàn thành</p>
                  <p className="text-3xl font-bold text-blue-700">{totalRecords ? ((completedCount / totalRecords) * 100).toFixed(1) : 0}%</p>
                </div>
              </div>

              <div className="bg-white p-4 sm:p-6 rounded-xl shadow-sm border border-slate-200">
                <h3 className="text-xs font-bold text-slate-700 uppercase mb-4">Tiến độ theo người được giao</h3>
                <div className="space-y-4 max-h-[300px] overflow-y-auto pr-2">
                   {assigneeData.map((assignee, idx) => (
                      <div key={idx} className="space-y-1">
                        <div className="flex justify-between items-end">
                           <span className={cn("text-sm font-semibold text-slate-700", assignee.name === "Chưa giao" && "text-slate-400 italic")}>{assignee.name}</span>
                           <span className="text-xs text-slate-500 font-medium">Hoàn thành {assignee.completed} / Tải {assignee.total} ({((assignee.completed / assignee.total) * 100).toFixed(0)}%)</span>
                        </div>
                        <div className="w-full bg-slate-100 h-2 rounded-full overflow-hidden flex">
                           <div className="bg-green-500 h-full transition-all duration-500" style={{ width: `${(assignee.completed / assignee.total) * 100}%` }}></div>
                           <div className="bg-amber-400 h-full transition-all duration-500" style={{ width: `${(assignee.processing / assignee.total) * 100}%` }}></div>
                        </div>
                      </div>
                   ))}
                   {assigneeData.length === 0 && <p className="text-sm text-slate-400 py-4 text-center">Chưa có dữ liệu giao việc</p>}
                </div>
              </div>

              <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
                <div className="bg-white p-4 rounded-xl shadow-sm border border-slate-200">
                  <h3 className="text-xs font-bold text-slate-700 uppercase mb-4">Tỷ lệ tiến độ xử lý</h3>
                  <div className="h-[250px]">
                    <ResponsiveContainer width="100%" height="100%">
                      <PieChart>
                        <Pie
                          data={pieData}
                          cx="50%"
                          cy="50%"
                          innerRadius={60}
                          outerRadius={80}
                          fill="#8884d8"
                          paddingAngle={5}
                          dataKey="value"
                        >
                          {pieData.map((entry, index) => (
                            <Cell key={`cell-${index}`} fill={COLORS[index % COLORS.length]} />
                          ))}
                        </Pie>
                        <RechartsTooltip contentStyle={{ borderRadius: '8px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgb(0 0 0 / 0.1)', fontSize: '12px' }} />
                        <Legend />
                      </PieChart>
                    </ResponsiveContainer>
                  </div>
                </div>

                <div className="bg-white p-4 rounded-xl shadow-sm border border-slate-200">
                  <h3 className="text-xs font-bold text-slate-700 uppercase mb-4">Báo cáo theo đơn vị</h3>
                  <div className="h-[250px]">
                    <ResponsiveContainer width="100%" height="100%">
                      <BarChart data={barData}>
                        <CartesianGrid strokeDasharray="3 3" vertical={false} />
                        <XAxis dataKey="name" axisLine={false} tickLine={false} tick={{fontSize: 12}} />
                        <YAxis axisLine={false} tickLine={false} tick={{fontSize: 12}} />
                        <RechartsTooltip cursor={{ fill: '#f1f5f9' }} contentStyle={{ borderRadius: '8px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgb(0 0 0 / 0.1)', fontSize: '12px' }} />
                        <Bar dataKey="total" fill="#3b82f6" radius={[4, 4, 0, 0]} name="Số lượng" />
                      </BarChart>
                    </ResponsiveContainer>
                  </div>
                </div>
              </div>
              </motion.div>
            </Tabs.Content>

            <Tabs.Content value="details" asChild className="outline-none">
              <motion.div 
                initial={{ opacity: 0, y: 15 }} 
                animate={{ opacity: 1, y: 0 }} 
                transition={{ duration: 0.4, ease: "easeOut" }}
                className="flex-1 overflow-hidden p-4 sm:p-2 flex"
              >
                <div className="flex-grow bg-white rounded-xl border border-slate-200 shadow-sm overflow-hidden flex flex-col">
                <div className="bg-slate-50 px-4 py-3 border-b border-slate-200 flex flex-col sm:flex-row justify-between items-start gap-4 sm:items-center shrink-0">
                  <h3 className="text-xs font-bold text-slate-700 uppercase">Danh sách xử lý</h3>
                  <div className="flex flex-col xl:flex-row gap-3 w-full sm:w-auto items-stretch">
                    <div className="flex bg-slate-200/50 p-1 rounded-lg overflow-x-auto whitespace-nowrap [&::-webkit-scrollbar]:hidden [-ms-overflow-style:'none'] [scrollbar-width:'none'] shrink-0">
                      <button onClick={() => setFilterStatus('all')} className={cn("px-3 py-1.5 text-[10px] font-bold uppercase rounded-md transition-colors", filterStatus === 'all' ? "bg-white text-slate-800 shadow-sm" : "text-slate-500 hover:text-slate-700")}>
                        Tất cả <span className="ml-1 bg-slate-100 px-1.5 py-0.5 rounded text-[10px]">{totalRecords}</span>
                      </button>
                      <button onClick={() => setFilterStatus('processing')} className={cn("px-3 py-1.5 text-[10px] font-bold uppercase rounded-md transition-colors flex items-center gap-1", filterStatus === 'processing' ? "bg-white text-amber-600 shadow-sm" : "text-slate-500 hover:text-slate-700")}>
                        Đang xử lý <span className="bg-amber-100 text-amber-700 px-1.5 py-0.5 rounded text-[10px]">{processingCount}</span>
                      </button>
                      <button onClick={() => setFilterStatus('completed')} className={cn("px-3 py-1.5 text-[10px] font-bold uppercase rounded-md transition-colors flex items-center gap-1", filterStatus === 'completed' ? "bg-white text-green-600 shadow-sm" : "text-slate-500 hover:text-slate-700")}>
                        Đã xử lý <span className="bg-green-100 text-green-700 px-1.5 py-0.5 rounded text-[10px]">{completedCount}</span>
                      </button>
                    </div>

                    <div className="flex items-center gap-2 flex-grow min-w-0">
                      <div className="relative flex-1 min-w-0">
                        <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                        <input 
                          type="text" 
                          placeholder="Tìm kiếm khách hàng, mã sổ, công tơ..." 
                          value={search}
                          onChange={(e) => setSearch(e.target.value)}
                          className="text-xs border rounded-lg pl-8 pr-3 py-2 w-full focus:ring-2 focus:ring-blue-400 outline-none h-[34px] shadow-sm"
                        />
                      </div>
                      <button 
                        onClick={fetchData}
                        disabled={loading}
                        className="p-2 text-slate-500 hover:text-blue-600 hover:bg-blue-50 rounded-lg transition-colors border border-slate-200 bg-white shadow-sm shrink-0 h-[34px] w-[34px] flex items-center justify-center"
                      >
                        <RefreshCw className={cn("w-4 h-4", loading && "animate-spin")} />
                      </button>
                    </div>
                  </div>
                </div>

                <div className="flex-1 overflow-auto">
                  <table className="w-full text-left border-collapse">
                    <thead className="sticky top-0 bg-white shadow-sm z-10">
                      <tr className="text-[10px] text-slate-500 uppercase border-b bg-slate-50">
                        <th className="px-4 py-3 font-semibold whitespace-nowrap">Trạng thái</th>
                        <th className="px-4 py-3 font-semibold whitespace-nowrap hidden sm:table-cell">Mã Sổ</th>
                        <th className="px-4 py-3 font-semibold whitespace-nowrap">Khách Hàng</th>
                        <th className="px-4 py-3 font-semibold whitespace-nowrap">Mã Công Tơ</th>
                        <th className="px-4 py-3 font-semibold whitespace-nowrap hidden sm:table-cell">Ngày Báo</th>
                        <th className="px-4 py-3 font-semibold whitespace-nowrap text-center hidden md:table-cell">Lần</th>
                        <th className="px-4 py-3 font-semibold whitespace-nowrap hidden md:table-cell">Người Xử Lý</th>
                        <th className="px-4 py-3 font-semibold whitespace-nowrap hidden lg:table-cell">Ngày Xử Lý</th>
                        <th className="px-4 py-3 font-semibold max-w-[150px] hidden lg:table-cell">Kết Quả</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 text-sm">
                      {loading ? (
                         <tr>
                            <td colSpan={9} className="px-4 py-8 text-center text-slate-500 text-xs">Đang tải dữ liệu...</td>
                         </tr>
                      ) : filteredData.length === 0 ? (
                         <tr>
                            <td colSpan={9} className="px-4 py-8 text-center text-slate-500 text-xs">Không tìm thấy dữ liệu</td>
                         </tr>
                      ) : filteredData.map((row, idx) => (
                        <tr key={idx} className="hover:bg-blue-50/50 cursor-pointer transition-colors group" onClick={() => {
                          setSelectedRecord(row);
                          setFormData({
                            "NGƯỜI ĐƯỢC GIAO XỬ LÝ": row["NGƯỜI ĐƯỢC GIAO XỬ LÝ"],
                            "NGÀY XỬ LÝ": row["NGÀY XỬ LÝ"] ? String(row["NGÀY XỬ LÝ"]).substring(0, 10).replace(/\//g, '-') : format(new Date(), 'yyyy-MM-dd'),
                            "KẾT QUẢ XỬ LÝ": row["KẾT QUẢ XỬ LÝ"],
                            "TRẠNG THÁI": row["TRẠNG THÁI"] || "Đang xử lý"
                          });
                          setIsEditModalOpen(true);
                        }}>
                          <td className="px-4 py-3">
                            <span className={cn(
                              "flex items-center gap-1.5 font-medium text-[11px] rounded-none uppercase",
                              row["TRẠNG THÁI"] === "Đã xử lý" ? "text-green-600" : "text-amber-600"
                            )}>
                              <span className={cn(
                                "w-1.5 h-1.5 rounded-full",
                                row["TRẠNG THÁI"] === "Đã xử lý" ? "bg-green-500" : "bg-amber-500 animate-[pulse_2s_ease-in-out_infinite]"
                              )}></span>
                              {row["TRẠNG THÁI"] || "Đang xử lý"}
                            </span>
                          </td>
                          <td className="px-4 py-3 font-mono text-xs hidden sm:table-cell">{row["MÃ SỔ GHI CHỈ SỐ"]}</td>
                          <td className="px-4 py-3 max-w-[180px] sm:max-w-[200px]">
                            <div className="font-semibold text-slate-700 truncate" title={String(row["TÊN KHÁCH HÀNG"] || "")}>{row["TÊN KHÁCH HÀNG"]}</div>
                            <div className="text-[10px] text-slate-500 mt-0.5 truncate" title={String(row["ĐỊA CHỈ"] || "")}>{row["ĐỊA CHỈ"]}</div>
                          </td>
                          <td className="px-4 py-3 font-bold text-slate-700 group-hover:text-blue-600 transition-colors">{row["MÃ CÔNG TƠ"]}</td>
                          <td className="px-4 py-3 text-slate-500 text-xs hidden sm:table-cell">
                            {(() => {
                              const dStr = String(row["NGÀY BÁO THÔNG TIN"] || "").substring(0, 10);
                              if (dStr.includes('-')) {
                                const p = dStr.split('-');
                                if (p.length === 3) return `${p[2]}/${p[1]}/${p[0]}`;
                              }
                              return dStr || '-';
                            })()}
                          </td>
                          <td className="px-4 py-3 text-center hidden md:table-cell">
                            <span className={cn(
                               "px-2 py-0.5 rounded-full text-[10px] font-bold",
                               (Number(row["SỐ LẦN BÁO THÔNG TIN"]) || 1) > 1 ? "bg-red-100 text-red-700" : "bg-blue-100 text-blue-700"
                            )}>
                              {row["SỐ LẦN BÁO THÔNG TIN"] || 1}
                            </span>
                          </td>
                          <td className="px-4 py-3 text-xs hidden md:table-cell">{row["NGƯỜI ĐƯỢC GIAO XỬ LÝ"] || '-'}</td>
                          <td className="px-4 py-3 text-slate-500 text-xs hidden lg:table-cell">{String(row["NGÀY XỬ LÝ"] || "").substring(0, 10) || '-'}</td>
                          <td className="px-4 py-3 max-w-[150px] truncate text-[11px] text-slate-500 hidden lg:table-cell" title={row["KẾT QUẢ XỬ LÝ"]}>{row["KẾT QUẢ XỬ LÝ"] || '-'}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
              </motion.div>
            </Tabs.Content>
          </Tabs.Root>
        )}
      </main>

      {/* Footer Info */}
      <footer className="bg-white border-t border-slate-200 px-6 py-2 flex justify-between text-[11px] text-slate-400 shrink-0">
        <div className="hidden sm:block"></div>
        <div className="flex gap-4 italic mx-auto sm:mx-0">
           <span>Phòng Kinh doanh PCVT</span>
           <span>v1.0.4 - 2026</span>
        </div>
      </footer>

      {/* Add Record Modal */}
      <Dialog.Root open={isExcelModalOpen} onOpenChange={setIsExcelModalOpen}>
        <Dialog.Portal>
          <Dialog.Overlay className="fixed inset-0 bg-slate-900/40 backdrop-blur-sm z-50 animate-in fade-in" />
          <Dialog.Content className="fixed top-[50%] left-[50%] -translate-x-[50%] -translate-y-[50%] bg-white w-[90vw] max-w-md rounded-2xl border border-slate-200 shadow-2xl z-50 p-6 animate-in zoom-in-95">
            <div className="flex justify-between items-center mb-6">
              <Dialog.Title className="text-sm font-bold text-slate-800 uppercase flex items-center gap-2">
                <Upload className="w-4 h-4" />
                Cập nhật dữ liệu từ Excel
              </Dialog.Title>
              <Dialog.Close className="p-1 text-slate-400 hover:text-slate-600 hover:bg-slate-100 rounded-lg transition-colors">
                <X className="w-5 h-5" />
              </Dialog.Close>
            </div>
            
            <div className="space-y-6">
              <div className="bg-blue-50 border border-blue-100 p-4 rounded-xl">
                <h4 className="text-xs font-bold text-blue-800 uppercase mb-2">Bước 1: Tải file mẫu</h4>
                <p className="text-xs text-blue-600 mb-3">Tải xuống template Excel chuẩn để điền thông tin báo cáo hư hỏng hoặc kết quả xử lý.</p>
                <button 
                  onClick={() => {
                    const templateColumns = [
                      "MÃ SỔ GHI CHỈ SỐ",
                      "ĐỊA CHỈ",
                      "MÃ KHÁCH HÀNG",
                      "TÊN KHÁCH HÀNG",
                      "MÃ CÔNG TƠ",
                      "HỆ SỐ NHÂN",
                      "ĐƠN VỊ BÁO THÔNG TIN",
                      "NHÂN VIÊN BÁO THÔNG TIN",
                      "NỘI DUNG THÔNG TIN",
                      "GHI CHÚ",
                      "NGÀY BÁO THÔNG TIN",
                      "TỜ TRÌNH SỐ"
                    ];
                    const ws = xlsx.utils.json_to_sheet([templateColumns.reduce((acc, curr) => ({...acc, [curr]: ""}), {})]);
                    const wb = xlsx.utils.book_new();
                    xlsx.utils.book_append_sheet(wb, ws, "Sheet1");
                    xlsx.writeFile(wb, "Template_Bao_Cao.xlsx");
                  }}
                  className="bg-white border border-blue-200 text-blue-700 hover:bg-blue-50 px-4 py-2 flex items-center gap-2 rounded-lg font-bold text-xs transition-colors shadow-sm w-full justify-center"
                >
                  <Download className="w-4 h-4" />
                  Tải Template Cuộc Báo Cáo
                </button>
              </div>

              <div className="bg-slate-50 border border-slate-200 p-4 rounded-xl">
                <h4 className="text-xs font-bold text-slate-700 uppercase mb-2">Bước 2: Tải lên dữ liệu</h4>
                <p className="text-xs text-slate-500 mb-4">Chọn file Excel bạn đã điền thông tin để cập nhật vào hệ thống.</p>
                
                <input 
                  type="file" 
                  accept=".xlsx, .xls"
                  ref={fileInputRef}
                  disabled={isSubmitting}
                  onChange={(e) => {
                    const file = e.target.files?.[0];
                    if (!file) return;

                    setIsSubmitting(true);
                    setUploadProgress({ current: 0, total: 0 });
                    const reader = new FileReader();
                    reader.onload = async (evt) => {
                      try {
                        const bstr = evt.target?.result;
                        const wb = xlsx.read(bstr, { type: 'binary' });
                        const wsname = wb.SheetNames[0];
                        const ws = wb.Sheets[wsname];
                        const excelData = xlsx.utils.sheet_to_json<any>(ws, { raw: false, defval: "" });
                        
                        const validData = excelData.filter(row => {
                           const mcs = String(row["MÃ CÔNG TƠ"] || "").trim();
                           const maso = String(row["MÃ SỔ GHI CHỈ SỐ"] || "").trim();
                           return mcs.length > 0 || maso.length > 0;
                        });

                        if (validData.length === 0) {
                           alert("Không tìm thấy dữ liệu hợp lệ trong file Excel. Vui lòng kiểm tra lại cấu trúc file!");
                           setIsSubmitting(false);
                           setUploadProgress(null);
                           if (fileInputRef.current) fileInputRef.current.value = '';
                           return;
                        }

                        let successCount = 0;
                        let failCount = 0;
                        setUploadProgress({ current: 0, total: validData.length });
                        
                        const CHUNK_SIZE = 5;
                        for (let i = 0; i < validData.length; i += CHUNK_SIZE) {
                          const chunk = validData.slice(i, i + CHUNK_SIZE);
                          await Promise.all(chunk.map(async (row) => {
                            try {
                              const res = await fetch(gasUrl, {
                                 method: 'POST',
                                 body: JSON.stringify({ action: 'insert', payload: row })
                              });
                              const result = await res.json();
                              if(result.status === 'success') successCount++;
                              else failCount++;
                            } catch(err) {
                              failCount++;
                            }
                          }));
                          setUploadProgress({ current: Math.min(i + CHUNK_SIZE, validData.length), total: validData.length });
                        }
                        
                        alert(`Cập nhật hoàn tất!\n\nThành công: ${successCount} dòng\nThất bại: ${failCount} dòng`);
                        setIsExcelModalOpen(false);
                        fetchData();
                      } catch (error) {
                         alert("Lỗi khi đọc file Excel " + error);
                      } finally {
                         setIsSubmitting(false);
                         setUploadProgress(null);
                         if (fileInputRef.current) fileInputRef.current.value = '';
                      }
                    };
                    reader.readAsBinaryString(file);
                  }}
                  className="hidden" 
                  id="excel-upload"
                />
                
                {isSubmitting ? (
                  <div className="w-full flex flex-col justify-center py-2 px-4 rounded-lg bg-slate-50 border-2 border-slate-200 cursor-not-allowed">
                    <div className="flex justify-between items-center text-xs font-bold text-slate-600 mb-2">
                      <span>Đang tải lên...</span>
                      <span>{uploadProgress && uploadProgress.total > 0 ? `${Math.round((uploadProgress.current / uploadProgress.total) * 100)}%` : '0%'}</span>
                    </div>
                    <div className="w-full bg-slate-200 rounded-full h-2.5 overflow-hidden">
                      <motion.div 
                        className="bg-blue-600 h-2.5 rounded-full" 
                        initial={{ width: 0 }}
                        animate={{ width: `${uploadProgress && uploadProgress.total > 0 ? (uploadProgress.current / uploadProgress.total) * 100 : 0}%` }}
                        transition={{ duration: 0.3 }}
                      />
                    </div>
                    {uploadProgress && uploadProgress.total > 0 && (
                      <div className="text-[10px] text-slate-400 mt-1.5 text-center">
                        {uploadProgress.current} / {uploadProgress.total} bản ghi
                      </div>
                    )}
                  </div>
                ) : (
                  <label 
                    htmlFor="excel-upload"
                    className="w-full flex items-center justify-center gap-2 py-3 rounded-lg font-bold text-xs transition-colors cursor-pointer border-2 border-dashed bg-white text-green-700 border-green-300 hover:border-green-500 hover:bg-green-50 shadow-sm"
                  >
                    <Upload className="w-4 h-4" /> Chọn file & Tải lên
                  </label>
                )}
              </div>
            </div>
          </Dialog.Content>
        </Dialog.Portal>
      </Dialog.Root>

      {/* Edit Record Modal */}
      <Dialog.Root open={isEditModalOpen} onOpenChange={setIsEditModalOpen}>
        <Dialog.Portal>
          <Dialog.Overlay className="fixed inset-0 bg-slate-900/40 backdrop-blur-sm z-50 animate-in fade-in" />
          <Dialog.Content className="fixed top-[50%] left-[50%] -translate-x-[50%] -translate-y-[50%] bg-slate-100 w-[90vw] max-w-sm rounded-xl border border-slate-200 shadow-2xl z-50 p-5 overflow-hidden animate-in zoom-in-95">
            <div className="flex justify-between items-center mb-4">
              <Dialog.Title className="text-sm font-bold text-slate-800 uppercase">Cập Nhật Xử Lý</Dialog.Title>
              {selectedRecord && <span className="bg-slate-800 text-white text-[10px] px-2 py-0.5 rounded">{selectedRecord["MÃ CÔNG TƠ"]}</span>}
            </div>
            
            <form onSubmit={handleSubmitUpdate} className="space-y-4 text-xs">
              <div>
                <label className="block text-slate-500 font-bold uppercase mb-1 text-[10px]">Người được giao xử lý</label>
                <input 
                  list="staff-list" 
                  name="NGƯỜI ĐƯỢC GIAO XỬ LÝ" 
                  placeholder="Nhập hoặc chọn người xử lý..." 
                  onChange={handleInputChange} 
                  value={formData["NGƯỜI ĐƯỢC GIAO XỬ LÝ"] || ''} 
                  className="w-full border rounded p-2.5 bg-white focus:ring-2 focus:ring-blue-400 outline-none transition-shadow shadow-sm"
                />
                <datalist id="staff-list">
                  {staffList.map((staff, idx) => (
                    <option key={idx} value={staff.name}>{staff.msnv ? `${staff.msnv} - ` : ''}{staff.name}</option>
                  ))}
                </datalist>
              </div>
              {formData["TRẠNG THÁI"] === "Đã xử lý" && (
                <div>
                  <label className="block text-slate-500 font-bold uppercase mb-1 text-[10px]">Ngày xử lý</label>
                  <input type="date" name="NGÀY XỬ LÝ" onChange={handleInputChange} value={formData["NGÀY XỬ LÝ"] || ''} className="w-full border rounded p-2.5 bg-white focus:ring-2 focus:ring-blue-400 outline-none transition-shadow shadow-sm" />
                </div>
              )}
              <div>
                <label className="block text-slate-500 font-bold uppercase mb-1 text-[10px]">Trạng thái mới</label>
                <div className="flex gap-2 mt-2">
                  <label className={cn(
                    "flex-1 flex items-center justify-center gap-2 border-2 p-3 rounded-lg cursor-pointer font-bold transition-all duration-200 shadow-sm",
                    formData["TRẠNG THÁI"] !== "Đã xử lý" 
                      ? "border-amber-500 bg-amber-50 text-amber-700 scale-[1.02]" 
                      : "border-slate-200 bg-slate-50 text-slate-500 hover:bg-slate-100"
                  )}>
                    <input type="radio" name="TRẠNG THÁI" value="Đang xử lý" checked={formData["TRẠNG THÁI"] !== "Đã xử lý"} onChange={handleInputChange} className="hidden" /> ĐANG XỬ LÝ
                  </label>
                  <label className={cn(
                    "flex-1 flex items-center justify-center gap-2 border-2 p-3 rounded-lg cursor-pointer font-bold transition-all duration-200 shadow-sm",
                    formData["TRẠNG THÁI"] === "Đã xử lý" 
                      ? "border-green-500 bg-green-50 text-green-700 scale-[1.02]" 
                      : "border-slate-200 bg-slate-50 text-slate-500 hover:bg-slate-100"
                  )}>
                    <input type="radio" name="TRẠNG THÁI" value="Đã xử lý" checked={formData["TRẠNG THÁI"] === "Đã xử lý"} onChange={handleInputChange} className="hidden" /> ĐÃ XỬ LÝ
                  </label>
                </div>
              </div>
              <div>
                <label className="block text-slate-500 font-bold uppercase mb-1 text-[10px]">Kết quả xử lý</label>
                <textarea name="KẾT QUẢ XỬ LÝ" onChange={handleInputChange} value={formData["KẾT QUẢ XỬ LÝ"] || ''} placeholder="Nhập kết quả và các thông tin ghi chú khác (nếu có)..." className="w-full border rounded p-2.5 bg-white focus:ring-2 focus:ring-blue-400 outline-none transition-shadow shadow-sm" rows={4}></textarea>
              </div>

              <div className="pt-2">
                <button disabled={isSubmitting} type="submit" className="w-full bg-blue-600 hover:bg-blue-500 transition-colors text-white py-3 rounded-lg font-bold text-sm shadow-lg shadow-blue-200 flex items-center justify-center gap-2 uppercase">
                  {isSubmitting ? <RefreshCw className="w-4 h-4 animate-spin" /> : null}
                  {isSubmitting ? "Đang cập nhật..." : "CẬP NHẬT"}
                </button>
                <Dialog.Close asChild>
                  <button type="button" className="w-full mt-2 py-2 font-bold text-slate-500 hover:bg-slate-200 rounded text-xs uppercase transition-colors">Hủy / Đóng</button>
                </Dialog.Close>
              </div>
            </form>
          </Dialog.Content>
        </Dialog.Portal>
      </Dialog.Root>

    </div>
  );
}
