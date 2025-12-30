
import React, { useState, useMemo, useEffect, useRef } from 'react';
import { 
  ArrowRight, 
  ChevronLeft, 
  ChevronRight, 
  Search,
  Plus,
  Trash2,
  Edit,
  X,
  LayoutGrid,
  Phone,
  Hash,
  BriefcaseIcon,
  Camera,
  User,
  HeartPulse,
  History,
  ShieldCheck,
  CalendarDays,
  FileText,
  UserMinus,
  Clock,
  Briefcase,
  Settings,
  MoreVertical,
  Download,
  FileSpreadsheet
} from 'lucide-react';
import * as XLSX from 'xlsx';
import { ATTENDANCE_EMPLOYEES, STATUS_OPTIONS, Employee } from './attendanceData';

interface AttendanceAppProps {
  onBack: () => void;
}

const AttendanceApp: React.FC<AttendanceAppProps> = ({ onBack }) => {
  const [viewMode, setViewMode] = useState<'LIST' | 'DETAILS'>('LIST');
  const [currentDate, setCurrentDate] = useState(new Date(2026, 0, 1));
  const [attendanceData, setAttendanceData] = useState<Record<string, Record<string, string>>>({});
  const [employees, setEmployees] = useState<Employee[]>(ATTENDANCE_EMPLOYEES);
  const [selectedEmployee, setSelectedEmployee] = useState<Employee | null>(null);
  const [searchQuery, setSearchQuery] = useState('');
  const [categoryFilter, setCategoryFilter] = useState('ALL');
  const [showSummary, setShowSummary] = useState(true);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [modalMode, setModalMode] = useState<'ADD' | 'EDIT'>('ADD');
  const [form, setForm] = useState<Partial<Employee>>({});
  const [editingCell, setEditingCell] = useState<{ empId: string, dateKey: string } | null>(null);
  const [showOptionsDropdown, setShowOptionsDropdown] = useState(false);
  
  const fileInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    const savedAtt = localStorage.getItem('tamam_v3_data');
    const savedEmp = localStorage.getItem('tamam_v3_employees');
    if (savedAtt) setAttendanceData(JSON.parse(savedAtt));
    if (savedEmp) {
        setEmployees(ATTENDANCE_EMPLOYEES);
    }
  }, []);

  useEffect(() => {
    localStorage.setItem('tamam_v3_data', JSON.stringify(attendanceData));
    localStorage.setItem('tamam_v3_employees', JSON.stringify(employees));
  }, [attendanceData, employees]);

  useEffect(() => {
    const handleClickOutside = (e: MouseEvent) => {
      if ((e.target as HTMLElement).closest('.options-dropdown')) return;
      setShowOptionsDropdown(false);
    };
    document.addEventListener('mousedown', handleClickOutside);
    return () => document.removeEventListener('mousedown', handleClickOutside);
  }, []);

  const daysInMonth = useMemo(() => {
    const year = currentDate.getFullYear();
    const month = currentDate.getMonth();
    const lastDay = new Date(year, month + 1, 0).getDate();
    return Array.from({ length: lastDay }, (_, i) => {
      const date = new Date(year, month, i + 1);
      return {
        date,
        dayName: new Intl.DateTimeFormat('ar-EG', { weekday: 'short' }).format(date),
        dayNumber: i + 1,
        dateKey: `${year}-${(month + 1).toString().padStart(2, '0')}-${(i + 1).toString().padStart(2, '0')}`,
        isFriday: date.getDay() === 5
      };
    });
  }, [currentDate]);

  const filteredEmployees = useMemo(() => {
    return employees.filter(emp => {
      const name = emp.name || '';
      const code = emp.code || '';
      const matchesSearch = name.includes(searchQuery) || code.includes(searchQuery);
      const matchesCategory = categoryFilter === 'ALL' || emp.category === categoryFilter;
      return matchesSearch && matchesCategory;
    });
  }, [employees, searchQuery, categoryFilter]);

  const getStatus = (empId: string, dateKey: string, isFriday: boolean): string => {
    const savedValue = attendanceData[empId]?.[dateKey];
    if (savedValue) return savedValue;
    return 'empty';
  };

  const getStatusLabel = (status: string) => {
    if (status === 'empty') return '';
    return STATUS_OPTIONS.find(o => o.value === status)?.label || status;
  };

  const getStatusClass = (status: string) => {
    return STATUS_OPTIONS.find(o => o.value === status)?.colorClass || 'bg-purple-200 text-purple-800 border-purple-300';
  };

  const saveStatus = (empId: string, dateKey: string, value: string) => {
    // Reverse map label to value if selected from list
    const mappedOption = STATUS_OPTIONS.find(o => o.label === value);
    const finalValue = mappedOption ? mappedOption.value : (value === '' ? 'empty' : value);

    setAttendanceData(prev => ({
      ...prev,
      [empId]: { ...(prev[empId] || {}), [dateKey]: finalValue }
    }));
    setEditingCell(null);
  };

  const clearAllAttendance = () => {
    if (window.confirm('🚨 هل أنت متأكد من مسح كافة بيانات التحضير لجميع السائقين؟ لا يمكن تراجع!')) {
      setAttendanceData({});
      setShowOptionsDropdown(false);
    }
  };

  const handleExportYearly = () => {
    const year = currentDate.getFullYear();
    const wb = XLSX.utils.book_new();

    // 1. Prepare Headers (Single Sheet)
    // Basic Info
    const staticHeader = ['الكود', 'الاسم', 'الوظيفة', 'القطاع'];
    // Stats Headers (moved to be after Category as requested)
    const statsHeader = ['تمام', 'بدلات و راحة', 'بدل عيد', 'سنوي', 'متبقي', 'مرضي', 'غياب', 'غياب باذن', 'جزاء'];
    
    // Generate headers for all 365/366 days
    const dayHeaders: string[] = [];
    const dateKeys: string[] = [];
    for (let month = 0; month < 12; month++) {
      const daysInM = new Date(year, month + 1, 0).getDate();
      for (let d = 1; d <= daysInM; d++) {
        dayHeaders.push(`${d}/${month + 1}`);
        dateKeys.push(`${year}-${(month + 1).toString().padStart(2, '0')}-${d.toString().padStart(2, '0')}`);
      }
    }
    
    // Combine all headers
    const header = [...staticHeader, ...statsHeader, ...dayHeaders];
    const data = [header];

    employees.forEach(emp => {
      // 1. Calculate stats first
      let workCount = 0;
      let allowanceCount = 0; // rest_allowance + shift_allowance + rest
      let holidayAllowanceCount = 0;
      let annualCount = 0;
      let sickCount = 0;
      let absentCount = 0;
      let absentWithPermCount = 0;
      let penaltyCount = 0;
      
      const dailyStatuses: string[] = [];

      dateKeys.forEach(dateKey => {
        const status = attendanceData[emp.id]?.[dateKey];
        
        // Count stats
        if (status === 'work' || status?.startsWith('mission')) workCount++;
        else if (status === 'holiday_allowance') holidayAllowanceCount++;
        else if (status?.endsWith('_allowance') || status === 'rest') allowanceCount++; // Includes rest, rest_allowance and shift_allowance
        else if (status === 'annual') annualCount++;
        else if (status === 'sick' || status === 'injury') sickCount++;
        else if (status === 'absent') absentCount++;
        else if (status === 'absent_with_perm') absentWithPermCount++;
        else if (status === 'penalty') penaltyCount++;

        // Prepare cell label
        let label = '';
        if (status && status !== 'empty') {
            label = STATUS_OPTIONS.find(o => o.value === status)?.label || status;
        }
        dailyStatuses.push(label);
      });

      const remaining = Math.max(0, (emp.annualBalance || 21) - annualCount);

      // 2. Build the row
      const row = [
        emp.code, 
        emp.name, 
        emp.jobTitle, 
        emp.category,
        workCount.toString(),
        allowanceCount.toString(),
        holidayAllowanceCount.toString(),
        annualCount.toString(),
        remaining.toString(),
        sickCount.toString(),
        absentCount.toString(),
        absentWithPermCount.toString(),
        penaltyCount.toString(),
        ...dailyStatuses
      ];
      
      data.push(row);
    });

    const ws = XLSX.utils.aoa_to_sheet(data);
    
    // Set column widths
    const wscols = [
        { wch: 10 }, { wch: 30 }, { wch: 15 }, { wch: 10 }, // Info
        { wch: 8 }, { wch: 12 }, { wch: 8 }, { wch: 8 }, { wch: 8 }, { wch: 8 }, { wch: 8 }, { wch: 10 }, { wch: 8 } // Stats
    ]; 
    ws['!cols'] = wscols;

    XLSX.utils.book_append_sheet(wb, ws, `سنة ${year}`);
    XLSX.writeFile(wb, `تقرير_سنة_${year}_مجمع.xlsx`);
  };

  const handleExportSingleEmployee = () => {
    if (!selectedEmployee) return;
    const year = currentDate.getFullYear();
    const wb = XLSX.utils.book_new();
    const emp = selectedEmployee;

    // 1. Employee Info Section (Header)
    const infoRows = [
        ['بيانات الموظف'],
        ['الاسم', emp.name, 'الكود', emp.code],
        ['الوظيفة', emp.jobTitle, 'القطاع', emp.category],
        ['رقم الهاتف 1', emp.phoneNumber || '-', 'رقم الهاتف 2', emp.phoneNumber2 || '-'],
        ['تاريخ الميلاد', emp.birthDate || '-', 'تاريخ التعيين', emp.hireDate || '-'],
        ['رصيد الإجازات', emp.annualBalance?.toString() || '21', 'رابط الصورة', emp.photoUrl ? 'مرفق بالبرنامج' : 'لا يوجد'],
        [] // Empty row spacer
    ];

    // 2. Attendance Table Header
    const tableHeader = ['الشهر', ...Array.from({length: 31}, (_, i) => (i + 1).toString()), 'تمام', 'بدلات و راحة', 'بدل عيد', 'سنوي', 'متبقي', 'مرضي', 'غياب', 'غياب باذن', 'جزاء'];
    
    const rows = [...infoRows, tableHeader];

    let runningAnnualUsed = 0;

    for (let month = 0; month < 12; month++) {
        const monthName = new Intl.DateTimeFormat('ar-EG', { month: 'long' }).format(new Date(year, month, 1));
        const row = [monthName];
        const daysInM = new Date(year, month + 1, 0).getDate();
        
        let workCount = 0;
        let allowanceCount = 0;
        let holidayAllowanceCount = 0;
        let annualCount = 0;
        let sickCount = 0;
        let absentCount = 0;
        let absentWithPermCount = 0;
        let penaltyCount = 0;

        for (let d = 1; d <= 31; d++) {
            if (d > daysInM) {
                row.push('-');
                continue;
            }
            const dateKey = `${year}-${(month + 1).toString().padStart(2, '0')}-${d.toString().padStart(2, '0')}`;
            
            const status = attendanceData[emp.id]?.[dateKey];
            
            let label = '';
            if (status && status !== 'empty') {
                label = STATUS_OPTIONS.find(o => o.value === status)?.label || status;
            }
            row.push(label);

            if (status === 'work' || status?.startsWith('mission')) workCount++;
            else if (status === 'holiday_allowance') holidayAllowanceCount++;
            else if (status?.endsWith('_allowance') || status === 'rest') allowanceCount++;
            else if (status === 'annual') annualCount++;
            else if (status === 'sick' || status === 'injury') sickCount++;
            else if (status === 'absent') absentCount++;
            else if (status === 'absent_with_perm') absentWithPermCount++;
            else if (status === 'penalty') penaltyCount++;
        }
        
        runningAnnualUsed += annualCount;
        const remaining = Math.max(0, (emp.annualBalance || 21) - runningAnnualUsed);

        row.push(
            workCount.toString(), 
            allowanceCount.toString(), 
            holidayAllowanceCount.toString(), 
            annualCount.toString(), 
            remaining.toString(),
            sickCount.toString(), 
            absentCount.toString(),
            absentWithPermCount.toString(),
            penaltyCount.toString()
        );
        rows.push(row);
    }
    
    const ws = XLSX.utils.aoa_to_sheet(rows);
    
    // Style the Info section slightly by merging cells (optional but good for look)
    // Only doing column widths for now
    ws['!cols'] = [{ wch: 15 }]; 

    XLSX.utils.book_append_sheet(wb, ws, emp.name.substring(0, 30));

    XLSX.writeFile(wb, `تقرير_${emp.name.replace(/\s+/g, '_')}_${year}.xlsx`);
  };

  const getYearlyStats = (emp: Employee) => {
    const stats = { 
      workAndMissions: 0, 
      allowances: 0, // General allowances (rest + shift + rest_allowance)
      holidayAllowances: 0, // New separate counter
      annualUsed: 0, 
      annualRemaining: emp.annualBalance || 21,
      sickAndInjuries: 0, 
      absent: 0, 
      absentWithPerm: 0, 
      penalty: 0 
    };
    
    daysInMonth.forEach(d => {
      // For UI stats, we stick to using getStatus which might infer Friday rest visually, 
      // BUT for counting, we check if it is 'rest' explicitly or handled by getStatus logic.
      // Note: The UI display uses getStatus (visuals), the export uses raw data.
      // Let's count based on the resolved status.
      const status = getStatus(emp.id, d.dateKey, d.isFriday);
      
      if (status === 'work' || status.startsWith('mission')) stats.workAndMissions++;
      else if (status === 'holiday_allowance') stats.holidayAllowances++;
      else if (status.endsWith('_allowance') || status === 'rest') stats.allowances++;
      else if (status === 'annual') stats.annualUsed++;
      else if (status === 'sick' || status === 'injury') stats.sickAndInjuries++;
      else if (status === 'absent') stats.absent++;
      else if (status === 'absent_with_perm') stats.absentWithPerm++;
      else if (status === 'penalty') stats.penalty++;
    });

    stats.annualRemaining = Math.max(0, (emp.annualBalance || 21) - stats.annualUsed);
    return stats;
  };

  const calculateAge = (dateStr?: string) => {
    if (!dateStr) return 0;
    const birth = new Date(dateStr);
    const today = new Date();
    let age = today.getFullYear() - birth.getFullYear();
    if (today.getMonth() < birth.getMonth() || (today.getMonth() === birth.getMonth() && today.getDate() < birth.getDate())) age--;
    return age;
  };

  const calculateService = (dateStr?: string) => {
    if (!dateStr) return '-';
    const hire = new Date(dateStr);
    const today = new Date();
    let years = today.getFullYear() - hire.getFullYear();
    let months = today.getMonth() - hire.getMonth();
    if (months < 0) { years--; months += 12; }
    return `${years} سنة و ${months} شهر`;
  };

  const calculateRetirementRemaining = (birthDateStr?: string) => {
    if (!birthDateStr) return '-';
    const birth = new Date(birthDateStr);
    const retirementAge = 60;
    const retirementDate = new Date(birth.getFullYear() + retirementAge, birth.getMonth(), birth.getDate());
    const today = new Date();
    if (today >= retirementDate) return 'بالغ سن التقاعد';
    let years = retirementDate.getFullYear() - today.getFullYear();
    let months = retirementDate.getMonth() - today.getMonth();
    if (months < 0) { years--; months += 12; }
    return `${years} سنة و ${months} شهر`;
  };

  const openAddModal = () => {
    setModalMode('ADD');
    setForm({ 
      name: '', 
      code: '', 
      jobTitle: '', 
      category: 'الحركة', 
      annualBalance: 21, 
      phoneNumber: '', 
      phoneNumber2: '',
      birthDate: '', 
      hireDate: '', 
      photoUrl: '' 
    });
    setIsModalOpen(true);
  };

  const openEditModal = (emp: Employee) => {
    setModalMode('EDIT');
    setForm({ ...emp });
    setIsModalOpen(true);
  };

  const saveEmployee = () => {
    if (!form.name || !form.code) return;
    const employeeData = { ...form, annualBalance: Number(form.annualBalance) || 21 } as Employee;
    let updatedList;
    if (modalMode === 'ADD') {
      const newEmp = { ...employeeData, id: Date.now().toString() };
      updatedList = [...employees, newEmp]; // أضف للأسفل
    } else {
      updatedList = employees.map(e => e.id === form.id ? employeeData : e);
    }
    setEmployees(updatedList);
    if (selectedEmployee && selectedEmployee.id === form.id) setSelectedEmployee(employeeData);
    setIsModalOpen(false);
  };

  const deleteEmployee = (id: string) => {
    if (window.confirm('هل أنت متأكد من حذف هذا السائق نهائياً؟')) {
      setEmployees(prev => prev.filter(e => e.id !== id));
      if (selectedEmployee?.id === id) setViewMode('LIST');
    }
  };

  const handleImageUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      const reader = new FileReader();
      reader.onload = (event) => {
        setForm(prev => ({ ...prev, photoUrl: event.target?.result as string }));
      };
      reader.readAsDataURL(file);
    }
  };

  return (
    <div className="flex flex-col h-screen overflow-hidden bg-slate-50 font-sans" dir="rtl">
      <header className="bg-white border-b border-slate-200 px-6 py-4 flex items-center justify-between shadow-sm z-30 shrink-0">
        <div className="flex items-center gap-6">
          <div className="flex items-center gap-3">
             <button onClick={viewMode === 'LIST' ? onBack : () => setViewMode('LIST')} className="p-2 hover:bg-slate-100 rounded-full transition-colors">
               <ArrowRight className="w-6 h-6 text-slate-600" />
             </button>
             <h1 className="text-2xl font-black text-slate-800 tracking-tighter">برنامج تمام 2026</h1>
          </div>
          <div className="flex items-center bg-slate-100 rounded-xl p-1 border border-slate-200">
             <button onClick={() => setCurrentDate(new Date(currentDate.getFullYear(), currentDate.getMonth() - 1, 1))} className="p-2 hover:bg-white rounded-lg shadow-sm text-slate-500"><ChevronRight className="w-5 h-5" /></button>
             <span className="px-6 font-black text-slate-700 min-w-[150px] text-center text-lg">{currentDate.toLocaleString('ar-EG', { month: 'long', year: 'numeric' })}</span>
             <button onClick={() => setCurrentDate(new Date(currentDate.getFullYear(), currentDate.getMonth() + 1, 1))} className="p-2 hover:bg-white rounded-lg shadow-sm text-slate-500"><ChevronLeft className="w-5 h-5" /></button>
          </div>
        </div>

        <div className="flex items-center gap-3">
          {viewMode === 'LIST' && (
            <button onClick={handleExportYearly} className="flex items-center gap-2 px-4 py-2 bg-emerald-600 text-white rounded-xl hover:bg-emerald-700 font-bold shadow-lg transition-all">
               <FileSpreadsheet className="w-5 h-5" />
               <span>تصدير سنوي</span>
            </button>
          )}

          <button onClick={() => setShowSummary(!showSummary)} className={`flex items-center gap-2 px-4 py-2 rounded-xl font-bold border transition-all ${showSummary ? 'bg-blue-50 border-blue-200 text-blue-700' : 'bg-white border-slate-200 text-slate-600'}`}>
            <LayoutGrid className="w-5 h-5" />
            <span>{showSummary ? 'إخفاء الملخص' : 'إظهار الملخص'}</span>
          </button>
          <button onClick={openAddModal} className="flex items-center gap-2 px-4 py-2 bg-blue-600 text-white rounded-xl hover:bg-blue-700 font-bold shadow-lg transition-all">
            <Plus className="w-5 h-5" />
            <span>إضافة سائق</span>
          </button>
          
          {/* Options Dropdown */}
          <div className="relative options-dropdown">
            <button onClick={() => setShowOptionsDropdown(!showOptionsDropdown)} className="p-2 hover:bg-slate-100 rounded-xl transition-colors border border-transparent hover:border-slate-200">
               <MoreVertical className="w-6 h-6 text-slate-600" />
            </button>
            {showOptionsDropdown && (
              <div className="absolute top-full left-0 mt-2 w-56 bg-white rounded-xl shadow-2xl border border-slate-100 z-50 py-2 animate-in fade-in slide-in-from-top-2">
                 <button onClick={clearAllAttendance} className="w-full text-right px-4 py-3 hover:bg-red-50 text-red-600 font-bold flex items-center gap-2">
                    <Trash2 className="w-4 h-4" />
                    مسح كافة البيانات
                 </button>
              </div>
            )}
          </div>
        </div>
      </header>

      {viewMode === 'LIST' ? (
        <>
          <div className="bg-white border-b border-slate-200 px-6 py-3 flex items-center justify-between z-20 shrink-0">
             <div className="flex items-center gap-4 flex-1">
                <div className="relative w-72">
                  <input type="text" placeholder="بحث بالاسم أو الكود..." value={searchQuery} onChange={e => setSearchQuery(e.target.value)} className="w-full bg-slate-50 border border-slate-200 rounded-xl px-10 py-2 text-sm focus:ring-2 focus:ring-blue-500 outline-none transition-all" />
                  <Search className="w-4 h-4 text-slate-400 absolute right-3 top-1/2 -translate-y-1/2" />
                </div>
                <select value={categoryFilter} onChange={e => setCategoryFilter(e.target.value)} className="bg-white border border-slate-200 rounded-xl px-4 py-2 text-sm font-bold text-slate-700 outline-none cursor-pointer">
                  <option value="ALL">كل الأقسام</option>
                  <option value="الحركة">الحركة</option>
                  <option value="مركبات">مركبات</option>
                  <option value="صيانة">صيانة</option>
                  <option value="جروسري">جروسري</option>
                  <option value="فريش">فريش</option>
                  <option value="اتوبيسات">اتوبيسات</option>
                </select>
             </div>
          </div>

          <main className="flex-1 overflow-auto custom-scrollbar relative">
            <datalist id="status-options">
               {STATUS_OPTIONS.map(o => <option key={o.value} value={o.label} />)}
            </datalist>
            <table className="min-w-full border-separate border-spacing-0 bg-white text-right">
              <thead className="sticky top-0 z-40 bg-slate-500 text-white shadow-sm">
                <tr className="text-[11px] font-black h-16 uppercase">
                  <th className="sticky right-0 z-50 bg-slate-500 p-2 border-b border-gray-400 w-12 text-center">#</th>
                  <th className="sticky right-12 z-50 bg-slate-500 p-2 border-b border-gray-400 min-w-[320px] max-w-[320px] sticky-name-shadow text-right">اسم السائق</th>
                  <th className="p-2 border-b border-gray-400 bg-slate-600 text-center w-28">الكود</th>
                  <th className="p-2 border-b border-gray-400 bg-slate-600 text-center w-48">الوظيفة</th>
                  
                  {showSummary && (
                    <>
                      <th className="p-2 border-b border-gray-400 bg-emerald-700 text-white text-center w-16">تمام</th>
                      <th className="p-2 border-b border-gray-400 bg-blue-700 text-white text-center w-20">بدلات و راحة</th>
                      <th className="p-2 border-b border-gray-400 bg-indigo-700 text-white text-center w-16">بدل عيد</th>
                      <th className="p-2 border-b border-gray-400 bg-yellow-600 text-white text-center w-16">سنوي</th>
                      <th className="p-2 border-b border-gray-400 bg-emerald-600 text-white text-center w-16">متبقي</th>
                      <th className="p-2 border-b border-gray-400 bg-slate-800 text-white text-center w-16">مرضي</th>
                      <th className="p-2 border-b border-gray-400 bg-red-700 text-white text-center w-16">غياب</th>
                      <th className="p-2 border-b border-gray-400 bg-orange-700 text-white text-center w-20">غياب باذن</th>
                      <th className="p-2 border-b border-gray-400 bg-red-900 text-white text-center w-16">جزاء</th>
                    </>
                  )}

                  {daysInMonth.map(d => (
                    <th key={d.dateKey} className={`min-w-[90px] border-b border-gray-400 text-center border-l border-gray-400 ${d.isFriday ? 'bg-red-800' : ''}`}>
                      <div className="text-[9px] opacity-70">{d.dayName}</div>
                      <div className="text-sm font-black">{d.dayNumber}</div>
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody className="divide-y divide-gray-300">
                {filteredEmployees.map((emp, idx) => {
                  const s = getYearlyStats(emp);
                  const isSupervisor = emp.jobTitle.includes('مشرف') || emp.jobTitle.includes('مدير');
                  // For supervisors, only the row background is light gray (hover effect), 
                  // but specific sticky columns get the solid light gray background.
                  const rowClass = isSupervisor ? "bg-slate-100 hover:bg-slate-200" : "hover:bg-blue-50/50";
                  
                  // Sticky columns for supervisors get light gray background, standard text.
                  const stickyBg = isSupervisor ? "bg-slate-200" : "bg-white";
                  
                  // Text Colors
                  const textClass = "text-slate-800";
                  const subTextClass = "text-slate-500";
                  const jobTextClass = "text-slate-600";
                  const borderClass = "border-gray-300";

                  return (
                    <tr key={emp.id} className={`${rowClass} group transition-colors`}>
                      <td className={`sticky right-0 z-30 ${stickyBg} p-3 text-center ${subTextClass} font-mono text-xs border-b ${borderClass}`}>{idx + 1}</td>
                      <td className={`sticky right-12 z-30 ${stickyBg} p-3 border-b ${borderClass} sticky-name-shadow min-w-[320px] max-w-[320px]`}>
                        <div className="flex items-center justify-between gap-3 truncate">
                           <div className="flex items-center gap-3 truncate">
                              <img src={emp.photoUrl || `https://i.pravatar.cc/40?u=${emp.id}`} className="w-10 h-10 rounded-lg object-cover border border-gray-200" />
                              <span onClick={() => { setSelectedEmployee(emp); setViewMode('DETAILS'); }} className={`font-bold ${textClass} cursor-pointer hover:text-blue-500 truncate text-sm`}>{emp.name}</span>
                           </div>
                           <div className="flex gap-1 opacity-0 group-hover:opacity-100 transition-opacity">
                              <button onClick={() => openEditModal(emp)} className="p-1.5 text-blue-500 hover:bg-blue-50 rounded-lg"><Edit className="w-4 h-4" /></button>
                              <button onClick={() => deleteEmployee(emp.id)} className="p-1.5 text-red-500 hover:bg-red-50 rounded-lg"><Trash2 className="w-4 h-4" /></button>
                           </div>
                        </div>
                      </td>
                      <td className={`p-3 text-center border-b ${borderClass} font-mono font-black ${subTextClass} text-sm ${isSupervisor ? stickyBg : ''}`}>{emp.code}</td>
                      <td className={`p-3 text-center border-b ${borderClass} ${jobTextClass} font-bold text-xs truncate max-w-[180px] ${isSupervisor ? stickyBg : ''}`}>{emp.jobTitle}</td>
                      
                      {showSummary && (
                        <>
                          <td className={`p-2 text-center border-b ${borderClass} bg-emerald-50 text-emerald-700 font-black text-xs`}>{s.workAndMissions}</td>
                          <td className={`p-2 text-center border-b ${borderClass} bg-blue-50 text-blue-700 font-black text-xs`}>{s.allowances}</td>
                          <td className={`p-2 text-center border-b ${borderClass} bg-indigo-50 text-indigo-700 font-black text-xs`}>{s.holidayAllowances}</td>
                          <td className={`p-2 text-center border-b ${borderClass} bg-yellow-50 text-yellow-800 font-black text-xs`}>{s.annualUsed}</td>
                          <td className={`p-2 text-center border-b ${borderClass} bg-emerald-100 text-emerald-900 font-black text-xs`}>{s.annualRemaining}</td>
                          <td className={`p-2 text-center border-b ${borderClass} bg-slate-100 text-slate-700 font-black text-xs`}>{s.sickAndInjuries}</td>
                          <td className={`p-2 text-center border-b ${borderClass} bg-red-50 text-red-700 font-black text-xs`}>{s.absent}</td>
                          <td className={`p-2 text-center border-b ${borderClass} bg-orange-50 text-orange-700 font-black text-xs`}>{s.absentWithPerm}</td>
                          <td className={`p-2 text-center border-b ${borderClass} bg-red-100 text-red-900 font-black text-xs`}>{s.penalty}</td>
                        </>
                      )}

                      {daysInMonth.map(d => {
                        const status = getStatus(emp.id, d.dateKey, d.isFriday);
                        const isEditing = editingCell?.empId === emp.id && editingCell?.dateKey === d.dateKey;
                        const fridayBg = d.isFriday ? 'bg-red-50' : '';

                        return (
                          <td key={d.dateKey} className={`p-0 border-b border-l ${borderClass} h-14 min-w-[90px] ${fridayBg}`}>
                            {isEditing ? (
                               <input 
                                  autoFocus 
                                  list="status-options"
                                  className="w-full h-full text-center outline-none border-none text-[11px] font-black bg-white text-slate-900 shadow-inner" 
                                  defaultValue={getStatusLabel(status)}
                                  onBlur={(e) => {
                                    saveStatus(emp.id, d.dateKey, e.target.value);
                                  }}
                                  onKeyDown={(e) => {
                                    if(e.key === 'Enter') e.currentTarget.blur();
                                  }}
                               />
                            ) : (
                               <div onClick={() => setEditingCell({ empId: emp.id, dateKey: d.dateKey })} className={`w-full h-full flex items-center justify-center text-[11px] font-black cursor-pointer transition-all hover:brightness-95 ${getStatusClass(status)}`}>
                                 {status === 'rest' ? 'راحة' : getStatusLabel(status)}
                               </div>
                            )}
                          </td>
                        );
                      })}
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </main>
        </>
      ) : viewMode === 'DETAILS' && selectedEmployee ? (
        <main className="flex-1 overflow-auto p-8 bg-slate-100 custom-scrollbar">
           <div className="max-w-6xl mx-auto space-y-8 animate-in fade-in slide-in-from-bottom-4 duration-500">
              <div className="flex justify-between items-center">
                 <button onClick={() => setViewMode('LIST')} className="flex items-center gap-2 text-slate-600 font-black hover:text-blue-600 transition-colors">
                    <ArrowRight className="w-6 h-6" /> العودة للجدول الكامل
                 </button>
                 <button onClick={handleExportSingleEmployee} className="flex items-center gap-2 px-6 py-2 bg-emerald-600 text-white rounded-xl hover:bg-emerald-700 font-bold shadow-lg transition-all">
                    <Download className="w-5 h-5" />
                    <span>تحميل تقرير كامل Excel</span>
                 </button>
              </div>

              <div className="bg-white rounded-[2rem] shadow-xl overflow-hidden border border-slate-200">
                 <div className="p-8 lg:p-12 flex flex-col md:flex-row items-center md:items-start justify-between gap-8 border-b">
                    <div className="flex flex-col gap-6 text-right flex-1">
                       <h2 className="text-5xl font-black text-slate-800 tracking-tight">{selectedEmployee.name}</h2>
                       <div className="flex flex-wrap items-center gap-4 text-slate-500 font-bold">
                          <div className="flex items-center gap-2 bg-slate-50 px-4 py-2 rounded-xl border">
                             <Phone className="w-4 h-4 text-emerald-500" />
                             <span className="text-lg">{selectedEmployee.phoneNumber || '-'}</span>
                          </div>
                          <div className="flex items-center gap-2 bg-slate-50 px-4 py-2 rounded-xl border">
                             <Hash className="w-4 h-4 text-blue-500" />
                             <span className="text-lg">{selectedEmployee.code}</span>
                          </div>
                          <div className="flex items-center gap-2 bg-blue-50 text-blue-700 px-4 py-2 rounded-xl border border-blue-100">
                             <BriefcaseIcon className="w-4 h-4" />
                             <span className="text-lg">{selectedEmployee.jobTitle}</span>
                          </div>
                       </div>
                       <div className="grid grid-cols-1 md:grid-cols-3 gap-8 mt-4">
                          <div className="space-y-1">
                             <div className="text-slate-400 font-bold text-sm">تاريخ الميلاد</div>
                             <div className="text-2xl font-black text-slate-800">{selectedEmployee.birthDate || '-'}</div>
                             <div className="text-slate-400 font-bold text-xs mt-1">السن: {calculateAge(selectedEmployee.birthDate)} سنة</div>
                          </div>
                          <div className="space-y-1">
                             <div className="text-slate-400 font-bold text-sm">تاريخ التعيين</div>
                             <div className="text-2xl font-black text-slate-800">{selectedEmployee.hireDate || '-'}</div>
                             <div className="text-slate-400 font-bold text-xs mt-1">خدمة: {calculateService(selectedEmployee.hireDate)}</div>
                          </div>
                          <div className="space-y-1">
                             <div className="text-slate-400 font-bold text-sm">المتبقي للتقاعد</div>
                             <div className="text-2xl font-black text-orange-600">{calculateRetirementRemaining(selectedEmployee.birthDate)}</div>
                             <div className="text-slate-400 font-bold text-xs mt-1">القطاع: {selectedEmployee.category}</div>
                          </div>
                       </div>
                    </div>
                    <div className="flex flex-col items-center gap-4">
                       <div className="relative group">
                          <img src={selectedEmployee.photoUrl || `https://i.pravatar.cc/200?u=${selectedEmployee.id}`} className="w-48 h-48 rounded-[2rem] object-cover border-4 border-white shadow-2xl" />
                          <button onClick={() => openEditModal(selectedEmployee)} className="absolute inset-0 bg-black/40 text-white flex flex-col items-center justify-center rounded-[2rem] opacity-0 group-hover:opacity-100 transition-opacity">
                             <Camera className="w-10 h-10 mb-2" />
                             <span className="font-black text-sm">تغيير الصورة</span>
                          </button>
                       </div>
                    </div>
                 </div>

                 {/* Detailed Stats Grid */}
                 <div className="p-8 lg:p-12 grid grid-cols-2 md:grid-cols-4 lg:grid-cols-7 gap-4 bg-slate-50/50">
                    {(() => {
                      const s = getYearlyStats(selectedEmployee);
                      const items = [
                        { label: 'التمام والمأموريات', val: s.workAndMissions, icon: Briefcase, color: 'text-emerald-600', bg: 'bg-emerald-50' },
                        { label: 'بدلات متنوعة', val: s.allowances, icon: History, color: 'text-blue-600', bg: 'bg-blue-50' },
                        { label: 'بدل عيد', val: s.holidayAllowances, icon: History, color: 'text-indigo-600', bg: 'bg-indigo-50' },
                        { label: 'سنوي مستنفذ', val: s.annualUsed, icon: CalendarDays, color: 'text-yellow-600', bg: 'bg-yellow-50' },
                        { label: 'سنوي متبقي', val: s.annualRemaining, icon: ShieldCheck, color: 'text-emerald-700', bg: 'bg-emerald-100' },
                        { label: 'مرضي وإصابات', val: s.sickAndInjuries, icon: HeartPulse, color: 'text-slate-700', bg: 'bg-slate-200' },
                        { label: 'غياب بدون إذن', val: s.absent, icon: UserMinus, color: 'text-red-600', bg: 'bg-red-50' },
                        { label: 'غياب باذن', val: s.absentWithPerm, icon: Clock, color: 'text-orange-600', bg: 'bg-orange-50' }
                      ];
                      return items.map((item, i) => (
                        <div key={i} className={`p-4 rounded-2xl ${item.bg} border border-white shadow-sm flex flex-col items-center text-center`}>
                           <item.icon className={`w-6 h-6 ${item.color} mb-2`} />
                           <span className="text-[10px] font-black text-slate-500 mb-1">{item.label}</span>
                           <span className={`text-2xl font-black ${item.color}`}>{item.val}</span>
                        </div>
                      ));
                    })()}
                 </div>

                 {/* Annual Summary Table for Details */}
                 <div className="p-8 lg:p-12 border-t">
                    <h3 className="text-2xl font-black text-slate-800 mb-6 flex items-center gap-2">
                       <FileText className="w-6 h-6 text-blue-600" />
                       ملخص الحضور الشهري لعام {currentDate.getFullYear()}
                    </h3>
                    <div className="overflow-hidden rounded-3xl border border-slate-200">
                       <table className="w-full text-center text-sm border-collapse">
                          <thead className="bg-slate-50 text-slate-500 font-black text-[10px] uppercase">
                             <tr>
                                <th className="p-4 border-b">الشهر</th>
                                <th className="p-4 border-b">تمام ومأمورية</th>
                                <th className="p-4 border-b">بدلات و راحة</th>
                                <th className="p-4 border-b">بدل عيد</th>
                                <th className="p-4 border-b">سنوي</th>
                                <th className="p-4 border-b">متبقي</th>
                                <th className="p-4 border-b">مرضي</th>
                                <th className="p-4 border-b">غياب</th>
                                <th className="p-4 border-b">باذن</th>
                                <th className="p-4 border-b">جزاءات</th>
                             </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-100 font-bold text-slate-700">
                             {(() => {
                                let runningAnnualUsed = 0;
                                return Array.from({ length: 12 }, (_, i) => {
                                  const monthName = new Intl.DateTimeFormat('ar-EG', { month: 'long' }).format(new Date(2026, i, 1));
                                  const stats = { work: 0, allowances: 0, holiday: 0, annual: 0, sick: 0, absent: 0, withPerm: 0, penalty: 0 };
                                  const days = new Date(2026, i + 1, 0).getDate();
                                  for (let d = 1; d <= days; d++) {
                                     const key = `2026-${(i + 1).toString().padStart(2, '0')}-${d.toString().padStart(2, '0')}`;
                                     const isFriday = new Date(2026, i, d).getDay() === 5;
                                     const status = getStatus(selectedEmployee.id, key, isFriday);
                                     if (status === 'work' || status.startsWith('mission')) stats.work++;
                                     else if (status === 'holiday_allowance') stats.holiday++;
                                     else if (status.endsWith('_allowance') || status === 'rest') stats.allowances++;
                                     else if (status === 'annual') stats.annual++;
                                     else if (status === 'sick' || status === 'injury') stats.sick++;
                                     else if (status === 'absent') stats.absent++;
                                     else if (status === 'absent_with_perm') stats.withPerm++;
                                     else if (status === 'penalty') stats.penalty++;
                                  }
                                  
                                  runningAnnualUsed += stats.annual;
                                  const remaining = Math.max(0, (selectedEmployee.annualBalance || 21) - runningAnnualUsed);

                                  return (
                                    <tr key={i} className="hover:bg-slate-50 transition-colors">
                                       <td className="p-4 font-black text-slate-900">{monthName}</td>
                                       <td className="p-4">{stats.work || '-'}</td>
                                       <td className="p-4 text-blue-700">{stats.allowances || '-'}</td>
                                       <td className="p-4 text-indigo-700">{stats.holiday || '-'}</td>
                                       <td className="p-4 text-yellow-600">{stats.annual || '-'}</td>
                                       <td className="p-4 text-emerald-600">{remaining}</td>
                                       <td className="p-4">{stats.sick || '-'}</td>
                                       <td className="p-4 text-red-600">{stats.absent || '-'}</td>
                                       <td className="p-4 text-orange-600">{stats.withPerm || '-'}</td>
                                       <td className="p-4 text-red-800">{stats.penalty || '-'}</td>
                                    </tr>
                                  );
                               });
                             })()}
                          </tbody>
                       </table>
                    </div>
                 </div>
              </div>
           </div>
        </main>
      ) : null}

      {isModalOpen && (
        <div className="fixed inset-0 z-[100] flex items-center justify-center p-6 bg-slate-900/60 backdrop-blur-md">
          <div className="bg-white rounded-[2.5rem] shadow-2xl w-full max-w-xl overflow-hidden animate-in zoom-in-95 duration-200">
            <div className="px-8 py-6 bg-slate-800 flex justify-between items-center text-white">
               <h3 className="text-2xl font-black">{modalMode === 'ADD' ? 'إضافة سائق جديد' : 'تعديل بيانات السائق'}</h3>
               <button onClick={() => setIsModalOpen(false)} className="hover:bg-white/10 p-2 rounded-xl transition-colors"><X className="w-8 h-8" /></button>
            </div>
            <div className="p-8 space-y-6 max-h-[80vh] overflow-y-auto custom-scrollbar text-right">
               <div className="flex flex-col items-center mb-6">
                  <div className="relative group w-32 h-32">
                     <div className="w-32 h-32 rounded-[2rem] bg-slate-100 flex items-center justify-center border-4 border-slate-50 overflow-hidden shadow-inner">
                        {form.photoUrl ? (
                          <img src={form.photoUrl} className="w-full h-full object-cover" />
                        ) : (
                          <User className="w-16 h-16 text-slate-300" />
                        )}
                     </div>
                     <button onClick={() => fileInputRef.current?.click()} className="absolute bottom-0 right-0 bg-blue-600 text-white p-2 rounded-xl shadow-lg hover:scale-110 transition-transform"><Camera className="w-5 h-5" /></button>
                     <input type="file" ref={fileInputRef} className="hidden" accept="image/*" onChange={handleImageUpload} />
                  </div>
                  <span className="text-[10px] font-black text-slate-400 mt-2 uppercase">صورة السائق</span>
               </div>

               <div className="grid grid-cols-2 gap-4">
                  <div className="col-span-2 space-y-1">
                     <label className="text-xs font-black text-slate-400 uppercase">الاسم الكامل</label>
                     <input type="text" placeholder="الاسم الثلاثي..." value={form.name || ''} onChange={e => setForm({...form, name: e.target.value})} className="w-full bg-slate-50 border rounded-2xl px-5 py-3 font-bold outline-none focus:ring-4 focus:ring-blue-100 transition-all" />
                  </div>
                  <div className="space-y-1">
                     <label className="text-xs font-black text-slate-400 uppercase">الكود</label>
                     <input type="text" placeholder="الكود..." value={form.code || ''} onChange={e => setForm({...form, code: e.target.value})} className="w-full bg-slate-50 border rounded-2xl px-5 py-3 font-mono font-black text-blue-600 outline-none shadow-inner" />
                  </div>
                  <div className="space-y-1">
                     <label className="text-xs font-black text-slate-400 uppercase">رصيد السنوي</label>
                     <input type="number" placeholder="21" value={form.annualBalance || ''} onChange={e => setForm({...form, annualBalance: Number(e.target.value)})} className="w-full bg-slate-50 border rounded-2xl px-5 py-3 font-bold outline-none shadow-inner" />
                  </div>
                  <div className="space-y-1">
                     <label className="text-xs font-black text-slate-400 uppercase">الوظيفة</label>
                     <input type="text" placeholder="سائق..." value={form.jobTitle || ''} onChange={e => setForm({...form, jobTitle: e.target.value})} className="w-full bg-slate-50 border rounded-2xl px-5 py-3 font-bold outline-none shadow-inner" />
                  </div>
                  <div className="space-y-1">
                     <label className="text-xs font-black text-slate-400 uppercase">القطاع</label>
                     <select value={form.category || 'الحركة'} onChange={e => setForm({...form, category: e.target.value})} className="w-full bg-slate-50 border rounded-2xl px-5 py-3 font-bold outline-none cursor-pointer">
                        <option value="الحركة">الحركة</option>
                        <option value="مركبات">مركبات</option>
                        <option value="صيانة">صيانة</option>
                        <option value="جروسري">جروسري</option>
                        <option value="فريش">فريش</option>
                        <option value="اتوبيسات">اتوبيسات</option>
                     </select>
                  </div>
                  <div className="space-y-1">
                     <label className="text-xs font-black text-slate-400 uppercase">رقم الهاتف 1</label>
                     <input type="text" placeholder="012..." value={form.phoneNumber || ''} onChange={e => setForm({...form, phoneNumber: e.target.value})} className="w-full bg-slate-50 border rounded-2xl px-5 py-3 font-bold outline-none shadow-inner" />
                  </div>
                  <div className="space-y-1">
                     <label className="text-xs font-black text-slate-400 uppercase">رقم الهاتف 2</label>
                     <input type="text" placeholder="010..." value={form.phoneNumber2 || ''} onChange={e => setForm({...form, phoneNumber2: e.target.value})} className="w-full bg-slate-50 border rounded-2xl px-5 py-3 font-bold outline-none shadow-inner" />
                  </div>
                  <div className="space-y-1">
                     <label className="text-xs font-black text-slate-400 uppercase">تاريخ الميلاد</label>
                     <input type="date" value={form.birthDate || ''} onChange={e => setForm({...form, birthDate: e.target.value})} className="w-full bg-slate-50 border rounded-2xl px-5 py-3 font-bold outline-none shadow-inner" />
                  </div>
                  <div className="space-y-1">
                     <label className="text-xs font-black text-slate-400 uppercase">تاريخ التعيين</label>
                     <input type="date" value={form.hireDate || ''} onChange={e => setForm({...form, hireDate: e.target.value})} className="w-full bg-slate-50 border rounded-2xl px-5 py-3 font-bold outline-none shadow-inner" />
                  </div>
               </div>
            </div>
            <div className="px-8 py-6 bg-slate-50 border-t flex justify-end gap-4">
               <button onClick={() => setIsModalOpen(false)} className="px-8 py-3 text-slate-500 font-bold hover:bg-slate-200 rounded-2xl transition">إلغاء</button>
               <button onClick={saveEmployee} className="px-12 py-3 bg-blue-600 text-white font-black rounded-2xl shadow-xl hover:bg-blue-700 active:scale-95 transition-all">حفظ البيانات</button>
            </div>
          </div>
        </div>
      )}

      <footer className="bg-white border-t p-4 text-center text-slate-400 font-bold text-sm">
         © 2026 نظام أبو عمر المتكامل • جميع الحقوق محفوظة
      </footer>
    </div>
  );
};

export default AttendanceApp;
