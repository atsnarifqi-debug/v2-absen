import React, { useState, useEffect } from 'react';
import axios from 'axios';
import { 
  Users, Calendar, ClipboardCheck, BarChart3, 
  LogOut, UserPlus, BookOpen, FileText, AlertTriangle,
  Trash2, Edit, Plus, Save, X, CheckCircle, AlertCircle, Clock, ChevronRight, ChevronLeft, Menu, Lock, Watch, Download, FileSpreadsheet, Eye, Book, Image as ImageIcon, Upload, Globe, Ban, Settings, Send, Award, FileUp, School
} from 'lucide-react';

// --- KONFIGURASI API ---
// Pastikan tidak ada slash (/) di akhir URL
const API_URL = "http://localhost/api-absensi"; 

// --- PUSTAKA EKSTERNAL (XLSX) ---
const loadXLSX = () => {
  return new Promise((resolve, reject) => {
    if (window.XLSX) {
      resolve(window.XLSX);
      return;
    }
    const script = document.createElement('script');
    script.src = "https://cdn.sheetjs.com/xlsx-0.19.3/package/dist/xlsx.full.min.js";
    script.onload = () => resolve(window.XLSX);
    script.onerror = reject;
    document.head.appendChild(script);
  });
};

// --- DATA STATIS ---
const INITIAL_TIME_SLOTS = [
  { id: 0, label: '0', start: '06:30', end: '07:20' }, 
  { id: 1, label: '1', start: '07:20', end: '07:55' },
  { id: 2, label: '2', start: '07:55', end: '08:30' },
  { id: 3, label: '3', start: '08:30', end: '09:05' },
  { id: 4, label: '4', start: '09:05', end: '09:40' },
  { id: 5, label: '5', start: '10:00', end: '10:35' },
  { id: 6, label: '6', start: '10:35', end: '11:10' },
  { id: 7, label: '7', start: '11:10', end: '11:45' },
  { id: 8, label: '8', start: '12:15', end: '12:50' },
  { id: 9, label: '9', start: '12:50', end: '13:25' },
];

const dayOrder = { 'Senin': 1, 'Selasa': 2, 'Rabu': 3, 'Kamis': 4, 'Jumat': 5, 'Sabtu': 6, 'Ahad': 7 };

const getDayName = (dateStr) => {
  const date = new Date(dateStr);
  const days = ['Ahad', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
  return days[date.getDay()];
};

// --- REUSABLE COMPONENTS ---

const Notification = ({ message, type, onClose }) => {
  useEffect(() => {
    const timer = setTimeout(onClose, 3000);
    return () => clearTimeout(timer);
  }, [onClose]);

  return (
    <div className={`fixed top-4 right-4 left-4 md:left-auto md:w-auto z-[60] flex items-center gap-3 px-6 py-4 rounded-xl shadow-2xl transform transition-all animate-in slide-in-from-top md:slide-in-from-right duration-300 border ${
      type === 'success' ? 'bg-emerald-600 border-emerald-500 text-white' : 
      type === 'info' ? 'bg-blue-600 border-blue-500 text-white' :
      'bg-red-600 border-red-500 text-white'
    }`}>
      <div className="bg-white/20 p-1 rounded-full shrink-0">
        {type === 'success' ? <CheckCircle size={24} /> : type === 'info' ? <Upload size={24}/> : <AlertCircle size={24} />}
      </div>
      <div className="flex-1">
        <h4 className="font-bold text-sm">{type === 'success' ? 'Berhasil' : type === 'info' ? 'Proses' : 'Perhatian'}</h4>
        <p className="text-sm opacity-90">{typeof message === 'string' ? message : 'Terjadi perubahan data.'}</p>
      </div>
      <button onClick={onClose} className="ml-2 opacity-70 hover:opacity-100 transition-opacity">
        <X size={18} />
      </button>
    </div>
  );
};

const ConfirmModal = ({ isOpen, onClose, onConfirm, title, message }) => {
  if (!isOpen) return null;
  return (
    <div className="fixed inset-0 z-[70] flex items-center justify-center bg-slate-900/60 backdrop-blur-sm p-4 animate-in fade-in duration-200">
      <div className="bg-white rounded-2xl shadow-2xl w-full max-w-sm overflow-hidden scale-100 animate-in zoom-in-95 duration-200">
        <div className="p-6 text-center">
          <div className="w-16 h-16 bg-red-100 rounded-full flex items-center justify-center mx-auto mb-4 text-red-600">
            <Trash2 size={32} />
          </div>
          <h3 className="text-xl font-bold text-slate-800 mb-2">{title}</h3>
          <p className="text-slate-500 mb-6 text-sm">{message}</p>
          <div className="flex gap-3 justify-center">
            <button onClick={onClose} className="flex-1 px-4 py-2.5 rounded-lg border border-slate-300 text-slate-700 font-medium hover:bg-slate-50 transition-colors">Batal</button>
            <button onClick={() => { onConfirm(); onClose(); }} className="flex-1 px-4 py-2.5 rounded-lg bg-red-600 text-white font-bold hover:bg-red-700 shadow-lg shadow-red-600/30 transition-all">Hapus</button>
          </div>
        </div>
      </div>
    </div>
  );
};

const Modal = ({ isOpen, onClose, title, children }) => {
  if (!isOpen) return null;
  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 backdrop-blur-sm p-4 transition-all">
      <div className="bg-white rounded-2xl shadow-2xl w-full max-w-lg overflow-hidden animate-in zoom-in-95 duration-200 max-h-[90vh] flex flex-col">
        <div className="bg-emerald-900 px-6 py-4 flex justify-between items-center border-b border-emerald-800 shrink-0">
          <h3 className="text-lg font-bold text-white flex items-center gap-2">
            {children?.props?.name === 'name' ? <UserPlus size={18}/> : <Edit size={18}/>}
            {title}
          </h3>
          <button onClick={onClose} className="text-emerald-300 hover:text-white transition-colors bg-white/10 p-1 rounded-full hover:bg-white/20">
            <X size={20}/>
          </button>
        </div>
        <div className="p-6 bg-slate-50 overflow-y-auto">
          {children}
        </div>
      </div>
    </div>
  );
};

const Badge = ({ status }) => {
  const colors = {
    hadir: 'bg-emerald-100 text-emerald-700 border-emerald-200',
    sakit: 'bg-blue-100 text-blue-700 border-blue-200',
    izin: 'bg-yellow-100 text-yellow-700 border-yellow-200',
    alpa: 'bg-red-100 text-red-700 border-red-200',
    telat: 'bg-orange-100 text-orange-700 border-orange-200',
    null: 'bg-slate-100 text-slate-500 border-slate-200'
  };
  return (
    <span className={`px-2.5 py-0.5 rounded-full text-[10px] md:text-xs font-bold border ${colors[status] || colors.null} capitalize shadow-sm whitespace-nowrap`}>
      {status || 'Belum Absen'}
    </span>
  );
};

// --- MAIN APP COMPONENT ---

export default function App() {
  // Config State (FIXED: Init from LocalStorage directly to prevent reset on reload)
  const [appConfig, setAppConfig] = useState(() => {
    const savedConfig = localStorage.getItem('mock_config');
    return savedConfig ? JSON.parse(savedConfig) : {
      appName: 'Sistem Absensi',
      schoolName: 'Sekolah',
      shortName: 'Presensi',
      pageTitle: 'Sistem Absensi Sekolah',
      logo: null,
      favicon: null
    };
  });

  const [isLoading, setIsLoading] = useState(false); // State loading untuk UX

  // User & Auth State
  const [currentUser, setCurrentUser] = useState(null);
  
  // UI State
  const [activeTab, setActiveTab] = useState('dashboard');
  const [isMobileMenuOpen, setIsMobileMenuOpen] = useState(false);
  const [isSidebarCollapsed, setIsSidebarCollapsed] = useState(false); 
  
  // Data State
  const [users, setUsers] = useState([]);
  const [timeSlots, setTimeSlots] = useState(INITIAL_TIME_SLOTS);
  const [schedules, setSchedules] = useState([]);
  const [students, setStudents] = useState([]);
  const [classes, setClasses] = useState([]);
  const [attendanceHistory, setAttendanceHistory] = useState([]);
  const [violationHistory, setViolationHistory] = useState([]);

  // Temp & Buffer State
  const [currentAttendanceBuffer, setCurrentAttendanceBuffer] = useState({});
  const [bkSubTab, setBkSubTab] = useState('attendance'); 
  const [violationForm, setViolationForm] = useState({ studentId: '', note: '', score: '' });
  
  // Modals State
  const [showViolationDetailModal, setShowViolationDetailModal] = useState(false);
  const [selectedViolationStudent, setSelectedViolationStudent] = useState(null);
  const [showGuruDetailModal, setShowGuruDetailModal] = useState(false);
  const [notification, setNotification] = useState(null);
  const [modalConfig, setModalConfig] = useState({ isOpen: false, type: null, data: null });
  const [confirmConfig, setConfirmConfig] = useState({ isOpen: false, title: '', message: '', action: null });
  const [formDataUser, setFormDataUser] = useState({ roles: [] });

  // Filters State
  const [adminSubTab, setAdminSubTab] = useState('users'); 
  const [selectedClassAdmin, setSelectedClassAdmin] = useState('');
  const [selectedClassBk, setSelectedClassBk] = useState('');
  const [violationClassFilter, setViolationClassFilter] = useState(''); // State filter kelas untuk pelanggaran
  const [selectedDateBk, setSelectedDateBk] = useState(new Date().toISOString().split('T')[0]);
  const [dashboardDate, setDashboardDate] = useState(new Date().toISOString().split('T')[0]);
  const [reportMonth, setReportMonth] = useState(new Date().toISOString().slice(0, 7)); 
  const [reportClass, setReportClass] = useState('');

  // Simulasi Waktu (Piket) - Sekarang Realtime
  const [simulatedTime, setSimulatedTime] = useState(''); 

  const hasRole = (roleName) => currentUser?.roles?.includes(roleName);

  const openUserModal = (user = null) => { 
    setModalConfig({ isOpen: true, type: 'USER', data: user }); 
    if (user) { 
        setFormDataUser({ ...user, roles: user.roles || [] }); 
    } else { 
        setFormDataUser({ roles: [], name: '', username: '', password: '' }); 
    } 
  };

  // --- INITIAL DATA FETCHING ---
  useEffect(() => {
    loadXLSX().catch(console.error);
    fetchAllData();
  }, []);

  // --- REALTIME CLOCK EFFECT ---
  useEffect(() => {
    const updateTime = () => {
      const now = new Date();
      setSimulatedTime(`${String(now.getHours()).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}`);
    };
    updateTime();
    const intervalId = setInterval(updateTime, 1000);
    return () => clearInterval(intervalId);
  }, []);

  const fetchAllData = async () => {
    // Helper function to try fetching from API, fallback to LocalStorage
    const fetchOrLocal = async (endpoint, storageKey, setter) => {
        try {
            const res = await axios.get(`${API_URL}/${endpoint}`);
            if (res.data && Array.isArray(res.data)) {
                setter(res.data);
                localStorage.setItem(storageKey, JSON.stringify(res.data)); // Sync latest to local
            }
        } catch (error) {
            console.warn(`Gagal fetch ${endpoint}, mencoba load dari LocalStorage.`);
            const localData = localStorage.getItem(storageKey);
            if (localData) {
                setter(JSON.parse(localData));
            }
        }
    };

    // Load Config separately (Fix: Try API -> Fallback LocalStorage)
    try {
        const resConfig = await axios.get(`${API_URL}/config.php`);
        if(resConfig.data && Object.keys(resConfig.data).length > 0) {
            setAppConfig(prev => {
                const newConfig = { ...prev, ...resConfig.data };
                localStorage.setItem('mock_config', JSON.stringify(newConfig));
                return newConfig;
            });
        }
    } catch(err) {
        // Fallback config from local storage (Already handled by useState lazy init, but safe to keep)
        console.warn("Menggunakan konfigurasi lokal (Server Offline).");
    }

    await Promise.all([
        fetchOrLocal('users.php', 'mock_users', setUsers),
        fetchOrLocal('classes.php', 'mock_classes', setClasses),
        fetchOrLocal('students.php', 'mock_students', setStudents),
        fetchOrLocal('schedules.php', 'mock_schedules', setSchedules),
        fetchOrLocal('violations.php', 'mock_violations', setViolationHistory),
        fetchOrLocal('attendance.php', 'mock_attendance', setAttendanceHistory),
        fetchOrLocal('time_slots.php', 'mock_time_slots', setTimeSlots),
    ]);
    
    // Set default selections if data available
    const localClasses = JSON.parse(localStorage.getItem('mock_classes') || '[]');
    if (localClasses.length > 0) {
        if(!selectedClassAdmin) setSelectedClassAdmin(localClasses[0]);
        if(!selectedClassBk) setSelectedClassBk(localClasses[0]);
        if(!reportClass) setReportClass(localClasses[0]);
        if(!violationClassFilter) setViolationClassFilter(localClasses[0]);
    }
  };

  // --- EFFECT TITLE & FAVICON ---
  useEffect(() => {
    const title = appConfig.pageTitle || appConfig.appName || 'Sistem Absensi';
    document.title = title;

    if (appConfig.favicon) {
      let link = document.querySelector("link[rel~='icon']");
      if (!link) {
        link = document.createElement('link');
        link.rel = 'icon';
        document.getElementsByTagName('head')[0].appendChild(link);
      }
      link.href = appConfig.favicon;
    }
  }, [appConfig.favicon, appConfig.pageTitle, appConfig.appName]);

  useEffect(() => {
    if (activeTab === 'bk') {
      loadAttendanceData(selectedDateBk, selectedClassBk);
    }
  }, [selectedDateBk, selectedClassBk, activeTab, attendanceHistory]);

  const loadAttendanceData = (date, className) => {
    const existingHistory = attendanceHistory.find(
      h => h.date === date && h.class_name === className
    );
    if (existingHistory) {
      setCurrentAttendanceBuffer(existingHistory.records || {});
    } else {
      setCurrentAttendanceBuffer({});
    }
  };

  const showNotif = (msg, type = 'success') => setNotification({ message: msg, type });
  const closeModal = () => {
    setModalConfig({ isOpen: false, type: null, data: null });
    setFormDataUser({ roles: [] });
  };
  const closeMobileMenu = () => setIsMobileMenuOpen(false);
  const openConfirm = (title, message, action) => {
    setConfirmConfig({ isOpen: true, title, message, action });
  };

  const getCurrentTimeSlot = (timeString) => {
    if (!timeString) return null;
    const [h, m] = timeString.split(':').map(Number);
    const currentMinutes = h * 60 + m;

    const slot = timeSlots.find(s => {
      const [sh, sm] = s.start.split(':').map(Number);
      const [eh, em] = s.end.split(':').map(Number);
      const startMinutes = sh * 60 + sm;
      const endMinutes = eh * 60 + em;
      return currentMinutes >= startMinutes && currentMinutes < endMinutes;
    });
    return slot ? slot.id : null;
  };

  // --- HANDLERS ---
  const handleLoginSubmit = async (e) => {
    e.preventDefault();
    const username = e.target.username.value;
    const password = e.target.password.value;
    setIsLoading(true);
    
    // Simulate login for preview if API fails
    try {
        const response = await axios.post(`${API_URL}/login.php`, { username, password });
        if (response.data.status === 'success') {
            setCurrentUser(response.data.user);
            showNotif(`Login Berhasil. Selamat Datang, ${response.data.user.name}`);
        } else { showNotif('Username atau Password salah!', 'error'); }
    } catch (error) { 
        // Fallback login for preview
        if(username === 'admin' && password === 'admin') {
            setCurrentUser({ id: 1, name: 'Admin Preview', username: 'admin', roles: ['admin', 'kepsek', 'guru', 'bk', 'piket'] });
            showNotif('Login Mode Preview (Admin).');
        } else {
            showNotif('Gagal login ke server. Gunakan user: admin, pass: admin untuk preview.', 'error'); 
        }
    }
    finally { setIsLoading(false); }
  };

  const handleSaveUser = async (e) => {
    e.preventDefault();
    const formEl = e.target;
    const payload = {
        name: formEl.name.value,
        username: formEl.username.value,
        password: formEl.password.value,
        roles: formDataUser.roles.length > 0 ? formDataUser.roles : ['guru']
    };
    try {
        await axios.post(`${API_URL}/users.php`, payload);
        showNotif('User berhasil ditambahkan'); 
        fetchAllData(); 
        closeModal();
    } catch (error) { 
        // Local fallback
        const newUser = { id: Date.now(), ...payload };
        setUsers(prev => {
            const next = [...prev, newUser];
            localStorage.setItem('mock_users', JSON.stringify(next));
            return next;
        });
        showNotif('User disimpan (Lokal).');
        closeModal();
    }
  };

  const handleDeleteUser = (id) => {
    openConfirm('Hapus Pengguna?', 'Data pengguna akan dihapus permanen.', async () => {
        try { await axios.delete(`${API_URL}/users.php?id=${id}`); showNotif('Pengguna dihapus.'); fetchAllData(); } 
        catch (error) { 
            setUsers(prev => {
                const next = prev.filter(u => u.id !== id);
                localStorage.setItem('mock_users', JSON.stringify(next));
                return next;
            });
            showNotif('Pengguna dihapus (Lokal).');
        }
    });
  };

  const handleAddClass = async (e) => {
    e.preventDefault();
    const className = e.target.className.value;
    try {
        await axios.post(`${API_URL}/classes.php`, { className });
        showNotif(`Kelas ${className} ditambahkan.`); 
        fetchAllData(); 
        closeModal(); 
    } catch(err) { 
        setClasses(prev => {
            if(prev.includes(className)) return prev;
            const next = [...prev, className];
            localStorage.setItem('mock_classes', JSON.stringify(next));
            return next;
        });
        showNotif(`Kelas ${className} ditambahkan (Lokal).`);
        closeModal();
    }
  };

  const handleDeleteClass = (className, e) => {
    e.stopPropagation();
    openConfirm(`Hapus Kelas ${className}?`, `Semua siswa di kelas ${className} juga akan terhapus.`, async () => {
        try { await axios.delete(`${API_URL}/classes.php?name=${className}`); showNotif(`Kelas ${className} dihapus.`); fetchAllData(); } 
        catch(err) { 
            setClasses(prev => {
                const next = prev.filter(c => c !== className);
                localStorage.setItem('mock_classes', JSON.stringify(next));
                return next;
            });
            setStudents(prev => {
                const next = prev.filter(s => s.class_name !== className);
                localStorage.setItem('mock_students', JSON.stringify(next));
                return next;
            });
            showNotif(`Kelas ${className} dihapus (Lokal).`);
        }
    });
  };

  const handleSaveStudent = async (e) => {
    e.preventDefault();
    const formData = new FormData(e.target);
    const payload = Object.fromEntries(formData.entries());
    if (modalConfig.data) payload.id = modalConfig.data.id;
    try {
        await axios.post(`${API_URL}/students.php`, payload);
        showNotif('Data siswa disimpan.'); 
        fetchAllData(); 
        closeModal();
    } catch (err) { 
        setStudents(prev => {
            const newStudent = { ...payload, id: payload.id || Date.now(), class_name: payload.class };
            // Remove existing if update
            const filtered = prev.filter(s => s.id !== newStudent.id);
            const next = [...filtered, newStudent];
            localStorage.setItem('mock_students', JSON.stringify(next));
            return next;
        });
        showNotif('Data siswa disimpan (Lokal).');
        closeModal();
    }
  };

  const handleDeleteStudent = (id) => {
    openConfirm('Hapus Siswa?', 'Yakin ingin menghapus siswa ini?', async () => {
        try { await axios.delete(`${API_URL}/students.php?id=${id}`); showNotif('Siswa dihapus.'); fetchAllData(); }
        catch(err) {
            setStudents(prev => {
                const next = prev.filter(s => s.id !== id);
                localStorage.setItem('mock_students', JSON.stringify(next));
                return next;
            });
            showNotif('Siswa dihapus (Lokal).');
        }
    });
  };

  const handleSaveSchedule = async (e) => {
    e.preventDefault();
    const formData = new FormData(e.target);
    const payload = Object.fromEntries(formData.entries());
    try {
        await axios.post(`${API_URL}/schedules.php`, payload);
        showNotif('Jadwal disimpan.'); fetchAllData(); closeModal();
    } catch(err) { 
        setSchedules(prev => {
            const next = [...prev, { ...payload, id: Date.now(), class_name: payload.class, teacher_name: payload.teacher, time_slot: parseInt(payload.time) }];
            localStorage.setItem('mock_schedules', JSON.stringify(next));
            return next;
        });
        showNotif('Jadwal disimpan (Lokal).');
        closeModal();
    }
  };

  const handleDeleteSchedule = (id) => {
    openConfirm('Hapus Jadwal?', 'Jadwal ini akan dihapus dari sistem.', async () => {
        try { await axios.delete(`${API_URL}/schedules.php?id=${id}`); showNotif('Jadwal dihapus.'); fetchAllData(); }
        catch(err) {
            setSchedules(prev => {
                const next = prev.filter(s => s.id !== id);
                localStorage.setItem('mock_schedules', JSON.stringify(next));
                return next;
            });
            showNotif('Jadwal dihapus (Lokal).');
        }
    });
  };

  const handleUpdateTask = async (scheduleId, newTask) => {
    try { await axios.put(`${API_URL}/schedules.php`, { id: scheduleId, task: newTask }); showNotif('Tugas berhasil dikirim ke Guru Piket.'); fetchAllData(); } 
    catch(err) { console.error(err); }
  };

  const handlePiketUpdateStatus = async (scheduleId, status) => {
    try {
        await axios.put(`${API_URL}/schedules.php`, { id: scheduleId, status });
        const map = { hadir: 'HADIR', telat: 'TELAT', izin: 'IZIN', alpa: 'ALPA' };
        showNotif(`Guru: ${map[status]}`);
        fetchAllData();
    } catch(err) { console.error(err); }
  };

  const handleBkBufferChange = (studentId, status) => { setCurrentAttendanceBuffer(prev => ({ ...prev, [studentId]: status })); };
  
  const saveBkAttendance = async () => {
    const payload = { date: selectedDateBk, class: selectedClassBk, records: currentAttendanceBuffer };
    try {
        await axios.post(`${API_URL}/attendance.php`, payload);
        showNotif(`Absensi Kelas ${selectedClassBk} tanggal ${selectedDateBk} berhasil disimpan!`); fetchAllData();
    } catch(err) { 
        // Local save
        const newRecord = { ...payload, id: Date.now(), class_name: selectedClassBk };
        setAttendanceHistory(prev => {
            // Remove existing for same date/class if any
            const filtered = prev.filter(h => !(h.date === selectedDateBk && h.class_name === selectedClassBk));
            const next = [...filtered, newRecord];
            localStorage.setItem('mock_attendance', JSON.stringify(next));
            return next;
        });
        showNotif('Absensi disimpan (Lokal).');
    }
  };

  const handleSaveViolation = async (e) => {
    e.preventDefault();
    const payload = { ...violationForm, date: new Date().toISOString().split('T')[0] };
    const student = students.find(s => s.id == violationForm.studentId);
    if(student) { payload.studentName = student.name; payload.class = student.class_name; }

    try {
        await axios.post(`${API_URL}/violations.php`, payload);
        showNotif('Pelanggaran berhasil dicatat.', 'success'); setViolationForm({ studentId: '', note: '', score: '' }); fetchAllData(); 
    } catch(err) { 
        setViolationHistory(prev => {
            const next = [{ ...payload, id: Date.now() }, ...prev];
            localStorage.setItem('mock_violations', JSON.stringify(next));
            return next;
        });
        showNotif('Pelanggaran dicatat (Lokal).', 'success');
        setViolationForm({ studentId: '', note: '', score: '' });
    }
  };

  const handleDeleteViolation = (id) => {
    openConfirm('Hapus Catatan?', 'Data pelanggaran ini akan dihapus permanen.', async () => {
        try { await axios.delete(`${API_URL}/violations.php?id=${id}`); showNotif('Catatan pelanggaran dihapus.'); fetchAllData(); }
        catch(err) {
            setViolationHistory(prev => {
                const next = prev.filter(v => v.id !== id);
                localStorage.setItem('mock_violations', JSON.stringify(next));
                return next;
            });
            showNotif('Catatan dihapus (Lokal).');
        }
    });
  };

  const handleSaveSettings = async (e) => {
     if (e) e.preventDefault();
     setIsLoading(true);
     const payload = {
        appName: appConfig.appName,
        schoolName: appConfig.schoolName,
        shortName: appConfig.shortName,
        pageTitle: appConfig.pageTitle,
        logo: appConfig.logo,
        favicon: appConfig.favicon
     };

     try {
         await axios.post(`${API_URL}/config.php`, payload);
         // Also update local storage on success to keep in sync
         localStorage.setItem('mock_config', JSON.stringify(payload));
         showNotif('Pengaturan berhasil disimpan!', 'success');
     } catch(err) { 
         // Just notify locally
         localStorage.setItem('mock_config', JSON.stringify(payload));
         showNotif('Pengaturan disimpan (Mode Lokal).', 'success');
     } finally {
         setIsLoading(false);
     }
  };

  const handleFileUpload = (e, field) => {
      const file = e.target.files[0];
      if (file) {
          if (!file.type.startsWith('image/')) {
            showNotif('Harap upload file gambar yang valid.', 'error');
            return;
          }
          
          showNotif('Memproses & mengompresi gambar...', 'info');

          const reader = new FileReader();
          reader.readAsDataURL(file);
          reader.onload = (event) => {
              const img = new Image();
              img.src = event.target.result;
              img.onload = () => {
                  const elem = document.createElement('canvas');
                  const maxWidth = 150; 
                  const scaleFactor = maxWidth / img.width;
                  const newWidth = img.width > maxWidth ? maxWidth : img.width;
                  const newHeight = img.width > maxWidth ? img.height * scaleFactor : img.height;

                  elem.width = newWidth;
                  elem.height = newHeight;
                  
                  const ctx = elem.getContext('2d');
                  ctx.drawImage(img, 0, 0, newWidth, newHeight);
                  
                  const compressedDataUrl = elem.toDataURL('image/webp', 0.7);
                  
                  const stringLength = compressedDataUrl.length;
                  const sizeInBytes = 4 * Math.ceil((stringLength / 3)) * 0.5624896334383812;
                  const sizeInKb = sizeInBytes / 1000;

                  if (sizeInKb > 500) {
                      showNotif(`Gagal: Hasil kompresi masih terlalu besar (${Math.round(sizeInKb)}KB). Gunakan gambar lebih sederhana.`, 'error');
                  } else {
                      setAppConfig(prev => ({ ...prev, [field]: compressedDataUrl }));
                      showNotif(`Gambar berhasil dikompresi (${Math.round(sizeInKb)} KB). Klik Simpan.`, 'success');
                  }
              };
          };
      }
  };

  const handleTimeSlotChange = (id, field, value) => {
     setTimeSlots(prev => prev.map(slot => slot.id === id ? { ...slot, [field]: value } : slot));
  };

  const handleSaveTimeSlots = async () => {
     setIsLoading(true);
     try {
         await axios.post(`${API_URL}/time_slots.php`, { timeSlots });
         showNotif('Rentang jam pelajaran berhasil diperbarui!', 'success');
     } catch (err) {
         localStorage.setItem('mock_time_slots', JSON.stringify(timeSlots));
         showNotif('Jam pelajaran disimpan (Lokal).', 'success');
     } finally {
         setIsLoading(false);
     }
  };

  // --- BULK UPLOAD HANDLERS ---
  const downloadTemplate = (type) => {
    if (!window.XLSX) { showNotif("Library Excel belum siap", "error"); return; }
    let data = [];
    let filename = "";
    
    if(type === 'student') {
        // Template Siswa
        data = [
            ["nis", "name", "gender", "class_name"], // Header wajib
            ["1001", "Andi Saputra", "L", "X IPA 1"], // Contoh Data
            ["1002", "Budi Santoso", "L", "X IPA 1"],
            ["1003", "Citra Kirana", "P", "X IPA 2"]
        ];
        filename = "Template_Upload_Siswa.xlsx";
    } else if (type === 'schedule') {
        // Template Jadwal
        data = [
            ["day", "time_slot", "class_name", "subject", "teacher_name"], // Header wajib
            ["Senin", "1", "X IPA 1", "Matematika", "Budi Santoso"],
            ["Senin", "2", "X IPA 1", "Fisika", "Siti Aminah"],
            ["Selasa", "1", "X IPA 2", "Biologi", "Dewi Sartika"]
        ];
        filename = "Template_Upload_Jadwal.xlsx";
    }

    const ws = window.XLSX.utils.aoa_to_sheet(data);
    const wb = window.XLSX.utils.book_new();
    window.XLSX.utils.book_append_sheet(wb, ws, "Template");
    window.XLSX.writeFile(wb, filename);
  };

  const handleBulkUpload = (e, type) => {
    const file = e.target.files[0];
    if(!file) return;

    if (!window.XLSX) { showNotif("Library Excel belum siap", "error"); return; }

    const reader = new FileReader();
    reader.onload = (evt) => {
        try {
            const arrayBuffer = evt.target.result;
            const wb = window.XLSX.read(arrayBuffer, {type: 'array'});
            const wsname = wb.SheetNames[0];
            const ws = wb.Sheets[wsname];
            
            // Konversi ke JSON object dengan defval kosong
            const data = window.XLSX.utils.sheet_to_json(ws, { defval: "" });
            
            if (data.length === 0) {
                showNotif("File kosong atau format salah.", "error");
                return;
            }

            processBulkData(data, type);
        } catch (error) {
            console.error("Error parsing Excel:", error);
            showNotif("Gagal membaca file Excel. Pastikan format valid.", "error");
        }
    };
    reader.readAsArrayBuffer(file); 
    e.target.value = null;
  };

  const processBulkData = async (data, type) => {
    setIsLoading(true);
    let successCount = 0;
    let failCount = 0;
    
    // Buffer untuk data lokal (agar bisa tampil meski database mati)
    const newLocalStudents = [];
    const newLocalSchedules = [];
    const newLocalClasses = new Set();

    showNotif(`Memproses ${data.length} data... Mohon tunggu.`, 'info');

    // Helper untuk mencari nilai berdasarkan kemungkinan nama kolom (Fuzzy Match sederhana)
    const getValue = (item, possibleKeys) => {
        const itemKeys = Object.keys(item);
        let foundKey = itemKeys.find(k => possibleKeys.includes(k.trim().toLowerCase()));
        if (!foundKey) {
            foundKey = itemKeys.find(k => possibleKeys.some(pk => k.toLowerCase().includes(pk)));
        }
        return foundKey ? item[foundKey] : undefined;
    };

    // --- LOGIC TAMBAHAN: AUTO ADD CLASS (DIPERBAIKI) ---
    const knownClasses = new Set(classes);

    if (type === 'student') {
        const incomingClasses = new Set();
        data.forEach(item => {
             const cls = getValue(item, ['class', 'kelas', 'rombel', 'grade', 'tingkat', 'jurusan']);
             if(cls) incomingClasses.add(String(cls).trim());
        });

        const newClassesToAdd = [...incomingClasses].filter(c => c && !knownClasses.has(c));

        if (newClassesToAdd.length > 0) {
             showNotif(`Ditemukan ${newClassesToAdd.length} kelas baru. Menambahkan ke Database...`, 'info');
             
             // Update State Lokal Langsung (Supaya UI langsung update)
             setClasses(prev => {
                 const updated = [...prev, ...newClassesToAdd];
                 localStorage.setItem('mock_classes', JSON.stringify(updated));
                 return updated;
             });
             newClassesToAdd.forEach(c => {
                 knownClasses.add(c);
                 newLocalClasses.add(c);
             });

             // FIX: Gunakan AWAIT agar kelas benar-benar tersimpan di DB sebelum insert siswa
             for (const clsName of newClassesToAdd) {
                 try {
                    await axios.post(`${API_URL}/classes.php`, { className: clsName });
                 } catch (e) {
                    console.error("Gagal simpan kelas ke DB (Mode Offline):", clsName);
                 }
             }
             
             // Beri jeda sedikit agar database sempat melakukan indexing
             await new Promise(r => setTimeout(r, 500));
        }
    }

    // Proses satu per satu
    for (const item of data) {
        try {
            let payload = {};
            let endpoint = "";
            let localData = null; // Data format untuk state React

            if (type === 'student') {
                const rawName = getValue(item, ['name', 'nama', 'siswa', 'student', 'lengkap', 'peserta']);
                const rawClass = getValue(item, ['class', 'kelas', 'rombel', 'grade', 'tingkat']);
                const rawNis = getValue(item, ['nis', 'nomor induk', 'induk', 'nipd', 'nisn', 'no_induk']);
                const rawGender = getValue(item, ['gender', 'jenis kelamin', 'jk', 'sex', 'l/p']);

                let finalClass = rawClass ? String(rawClass).trim() : '';
                // Fallback ke kelas yang dipilih jika di excel kosong
                if (!finalClass && selectedClassAdmin && adminSubTab === 'classes') {
                    finalClass = selectedClassAdmin;
                }

                let finalNis = rawNis ? String(rawNis).trim() : '';
                if (!finalNis || finalNis.toLowerCase() === 'undefined') {
                    finalNis = `T${Date.now().toString().slice(-5)}${Math.floor(Math.random() * 1000)}`;
                }

                payload = {
                    nis: finalNis,
                    name: rawName ? String(rawName).trim() : '',
                    gender: rawGender ? String(rawGender).toUpperCase().trim().charAt(0) : 'L',
                    class: finalClass
                };
                endpoint = `${API_URL}/students.php`;

                // Validasi
                if(!payload.name || !payload.class) { 
                    failCount++; 
                    continue; 
                }

                // Siapkan data lokal
                localData = {
                    id: Date.now() + Math.random(), 
                    nis: payload.nis,
                    name: payload.name,
                    gender: payload.gender,
                    class_name: payload.class 
                };
                newLocalStudents.push(localData);
            
            } else if (type === 'schedule') {
                const rawDay = getValue(item, ['day', 'hari']);
                const rawTime = getValue(item, ['time', 'jam', 'waktu']);
                const rawClass = getValue(item, ['class', 'kelas']);
                const rawSubject = getValue(item, ['subject', 'mapel', 'pelajaran']);
                const rawTeacher = getValue(item, ['teacher', 'guru', 'pengajar']);

                payload = {
                    day: rawDay ? String(rawDay).trim() : '',
                    time: rawTime ? String(rawTime).trim() : '',
                    class: rawClass ? String(rawClass).trim() : '',
                    subject: rawSubject ? String(rawSubject).trim() : '',
                    teacher: rawTeacher ? String(rawTeacher).trim() : ''
                };
                endpoint = `${API_URL}/schedules.php`;

                if(!payload.day || !payload.class || !payload.teacher) { failCount++; continue; }

                localData = {
                    id: Date.now() + Math.random(),
                    day: payload.day,
                    time_slot: payload.time, 
                    class_name: payload.class, 
                    subject: payload.subject,
                    teacher_name: payload.teacher, 
                    status: null
                };
                newLocalSchedules.push(localData);
            }

            // COBA KIRIM KE API (Dengan Await untuk memastikan response server)
            try {
                const res = await axios.post(endpoint, payload);
                if (res.data.status === 'success') {
                    successCount++;
                } else {
                    console.warn("API Error:", res.data);
                    // Tetap hitung sukses di lokal jika errornya bukan koneksi (misal duplikat)
                    successCount++; 
                }
            } catch (err) {
                console.warn("Network Error (DB Offline), menyimpan ke state lokal.");
                successCount++;
            }

        } catch (err) {
            failCount++;
            console.error("Error parsing item:", err);
        }
    }

    // UPDATE STATE REACT (Agar data muncul di layar & simpan lokal)
    if (newLocalStudents.length > 0) {
        setStudents(prev => {
            // Filter duplikat berdasarkan NIS jika ada
            const existingNis = new Set(prev.map(s => s.nis));
            const uniqueNew = newLocalStudents.filter(s => !existingNis.has(s.nis));
            
            const updated = [...prev, ...uniqueNew];
            localStorage.setItem('mock_students', JSON.stringify(updated));
            return updated;
        });
    }
    if (newLocalSchedules.length > 0) {
        setSchedules(prev => {
            const updated = [...prev, ...newLocalSchedules];
            localStorage.setItem('mock_schedules', JSON.stringify(updated));
            return updated;
        });
    }

    setIsLoading(false);
    showNotif(`Selesai! ${successCount} data berhasil diproses.`, 'success');
    
    // Refresh data dari server untuk memastikan sinkronisasi ID asli
    if(successCount > 0) {
        setTimeout(fetchAllData, 1000); 
    }
  };

  const exportToExcel = (data, fileName, headerColor = "FFFF00") => {
    if (!window.XLSX) { showNotif("Library Excel belum siap", "error"); return; }
    const ws = window.XLSX.utils.aoa_to_sheet(data);
    const wscols = data[0].map(() => ({ wch: 20 }));
    ws['!cols'] = wscols;
    const range = window.XLSX.utils.decode_range(ws['!ref']);
    for (let R = range.s.r; R <= range.e.r; ++R) { for (let C = range.s.c; C <= range.e.c; ++C) { const cell_address = { c: C, r: R }; const cell_ref = window.XLSX.utils.encode_cell(cell_address); if (!ws[cell_ref]) continue; ws[cell_ref].s = { border: { top: { style: "thin", color: { rgb: "000000" } }, bottom: { style: "thin", color: { rgb: "000000" } }, left: { style: "thin", color: { rgb: "000000" } }, right: { style: "thin", color: { rgb: "000000" } } }, alignment: { vertical: "center", horizontal: "left" } }; if (R === 0) { ws[cell_ref].s.fill = { fgColor: { rgb: headerColor } }; ws[cell_ref].s.font = { bold: true, color: { rgb: "000000" } }; ws[cell_ref].s.alignment = { horizontal: "center", vertical: "center" }; } } }
    const wb = window.XLSX.utils.book_new(); window.XLSX.utils.book_append_sheet(wb, ws, "Laporan"); window.XLSX.writeFile(wb, fileName);
  };

  const handleDownloadTeacherRecap = () => { const teachers = users.filter(u => u.roles.includes('guru')); const data = [["Nama Guru", "Hadir (H)", "Telat (T)", "Izin (I)", "Alpa (A)"]]; teachers.forEach(t => { const stats = { hadir: 0, telat: 0, izin: 0, alpa: 0 }; schedules.filter(s => s.teacher_name === t.name).forEach(s => { if (s.status) stats[s.status]++; }); data.push([t.name, stats.hadir, stats.telat, stats.izin, stats.alpa]); }); exportToExcel(data, `Rekap_Guru_${reportMonth}.xlsx`, "FFFACD"); showNotif('Rekap Guru berhasil didownload (Excel)!'); };
  const handleDownloadStudentRecap = () => { const targetStudents = students.filter(s => s.class_name === reportClass).sort((a,b) => a.name.localeCompare(b.name)); const data = [["No", "Nama Siswa", "Kelas", "Hadir (H)", "Sakit (S)", "Izin (I)", "Alpa (A)"]]; targetStudents.forEach((s, idx) => { const stats = { hadir: 0, sakit: 0, izin: 0, alpa: 0 }; attendanceHistory.forEach(record => { if (record.date.startsWith(reportMonth) && record.class_name === s.class_name && record.records[s.id]) { const status = record.records[s.id]; if (stats[status] !== undefined) stats[status]++; } }); data.push([idx + 1, s.name, s.class_name, stats.hadir, stats.sakit, stats.izin, stats.alpa]); }); exportToExcel(data, `Rekap_Siswa_${reportClass}_${reportMonth}.xlsx`, "90EE90"); showNotif(`Rekap Siswa Kelas ${reportClass} berhasil didownload (Excel)!`); };
  const handleDownloadViolationReport = () => { if (violationHistory.length === 0) { showNotif('Belum ada data pelanggaran untuk diunduh.', 'error'); return; } const data = [["No", "Tanggal", "Nama Siswa", "Kelas", "Catatan Pelanggaran", "Poin"]]; const sortedViolations = [...violationHistory].sort((a,b) => b.id - a.id); sortedViolations.forEach((v, idx) => { data.push([idx + 1, v.date, v.studentName, v.class, v.note, v.score]); }); exportToExcel(data, `Laporan_Skor_Pelanggaran_Siswa.xlsx`, "FFCCCC"); showNotif('Laporan Pelanggaran berhasil didownload (Excel)!'); };

  // --- RENDER VIEWS ---

  const renderDashboardStats = () => {
    // --- CEK HAK AKSES (RESTRICTION) ---
    if (!currentUser.roles.includes('admin') && !currentUser.roles.includes('kepsek')) {
        return (
            <div className="flex flex-col items-center justify-center min-h-[60vh] text-center p-8">
                <div className="bg-red-50 p-6 rounded-full mb-4">
                    <Lock size={48} className="text-red-500" />
                </div>
                <h3 className="text-2xl font-bold text-slate-800 mb-2">Akses Terbatas</h3>
                <p className="text-slate-500 max-w-md">
                    Halaman Dashboard Analitik hanya dapat diakses oleh 
                    <span className="font-bold text-slate-700"> Admin Sistem</span> dan 
                    <span className="font-bold text-slate-700"> Kepala Sekolah</span>.
                </p>
            </div>
        );
    }

    const historyForDate = attendanceHistory.filter(h => h.date === dashboardDate);
    let totalStats = { hadir: 0, sakit: 0, izin: 0, alpa: 0, total: 0 };
    const totalStudentsCount = students.length;
    if (historyForDate.length > 0) { historyForDate.forEach(classRecord => { if(classRecord.records) { Object.values(classRecord.records).forEach(status => { if (status) { totalStats[status]++; totalStats.total++; } }); } }); } 
    const attendancePercentage = totalStudentsCount > 0 ? Math.round((totalStats.hadir / totalStudentsCount) * 100) : 0;
    const teacherStats = { hadir: 0, izin: 0, sakit: 0, alpa: 0, telat: 0, total: 0 }; 
    const dashboardDayName = getDayName(dashboardDate); 
    const todaysSchedules = schedules.filter(s => s.day === dashboardDayName); 
    todaysSchedules.forEach(s => { if (s.status) teacherStats[s.status]++; teacherStats.total++; });
    const topStudentAbsentees = (() => { const stats = {}; attendanceHistory.forEach(record => { if(record.records) Object.entries(record.records).forEach(([sid, status]) => { if (['sakit', 'izin', 'alpa'].includes(status)) { if (!stats[sid]) stats[sid] = { total: 0, sakit: 0, izin: 0, alpa: 0 }; stats[sid].total++; stats[sid][status]++; } }); }); return Object.entries(stats).map(([id, st]) => { const student = students.find(s => s.id === parseInt(id)); return student ? { ...student, ...st } : null; }).filter(s => s).sort((a,b) => b.total - a.total).slice(0, 10); })();
    const topTeacherIssues = (() => { const stats = {}; schedules.forEach(sch => { if (['telat', 'alpa', 'izin', 'sakit'].includes(sch.status)) { if (!stats[sch.teacher_name]) stats[sch.teacher_name] = { total: 0, telat: 0, absen: 0 }; stats[sch.teacher_name].total++; if (sch.status === 'telat') stats[sch.teacher_name].telat++; else stats[sch.teacher_name].absen++; } }); return Object.entries(stats).map(([name, st]) => ({ name, ...st })).sort((a,b) => b.total - a.total).slice(0, 10); })();

    return (
    <div className="space-y-6 animate-in slide-in-from-bottom-4 duration-500">
      <div className="sticky top-0 z-20 flex flex-col md:flex-row justify-between items-center bg-white p-4 rounded-xl border border-slate-200 shadow-sm gap-4"><div><h2 className="font-bold text-lg text-slate-800">Dashboard Analitik</h2><p className="text-sm text-slate-500">Pantau kehadiran siswa & guru di {appConfig.schoolName}.</p></div><div className="flex items-center gap-3 bg-slate-50 p-2 rounded-lg border border-slate-200"><span className="text-sm font-bold text-slate-600 pl-2">Filter Tanggal:</span><input type="date" className="bg-white border border-slate-300 rounded px-3 py-1 text-sm focus:ring-2 focus:ring-emerald-500 outline-none" value={dashboardDate} onChange={(e) => setDashboardDate(e.target.value)} /></div></div>
      <div className="bg-white rounded-xl shadow-sm border border-slate-200 overflow-hidden"><div className="p-4 border-b bg-slate-50 flex items-center gap-2"><FileSpreadsheet className="text-emerald-600" size={20}/><h3 className="font-bold text-slate-700">Pusat Download Laporan</h3></div><div className="p-6 grid grid-cols-1 md:grid-cols-2 gap-8"><div className="bg-slate-50 rounded-xl p-5 border border-slate-100"><h4 className="font-bold text-slate-800 mb-1 flex items-center gap-2"><UserPlus size={16} className="text-emerald-600"/> Laporan Kehadiran Guru</h4><p className="text-xs text-slate-500 mb-4">Download rekapitulasi kehadiran (H, T, I, A) untuk semua guru.</p><div className="flex items-center gap-3 mb-4"><label className="text-xs font-bold text-slate-600 whitespace-nowrap">Pilih Bulan:</label><input type="month" value={reportMonth} onChange={(e) => setReportMonth(e.target.value)} className="w-full bg-white border border-slate-300 text-slate-700 text-sm rounded-lg focus:ring-emerald-500 focus:border-emerald-500 block p-2" /></div><button onClick={handleDownloadTeacherRecap} className="w-full bg-white border border-emerald-600 text-emerald-700 hover:bg-emerald-50 font-bold py-2.5 rounded-lg flex items-center justify-center gap-2 transition-all shadow-sm"><Download size={18} /> Download Rekap Guru (.xlsx)</button></div><div className="bg-slate-50 rounded-xl p-5 border border-slate-100"><h4 className="font-bold text-slate-800 mb-1 flex items-center gap-2"><Users size={16} className="text-blue-600"/> Laporan Absensi Siswa</h4><p className="text-xs text-slate-500 mb-4">Download rekapitulasi (H, S, I, A) per kelas.</p><div className="grid grid-cols-2 gap-3 mb-4"><div><label className="block text-xs font-bold text-slate-600 mb-1">Bulan:</label><input type="month" value={reportMonth} onChange={(e) => setReportMonth(e.target.value)} className="w-full bg-white border border-slate-300 text-slate-700 text-sm rounded-lg p-2" /></div><div><label className="block text-xs font-bold text-slate-600 mb-1">Kelas:</label><select value={reportClass} onChange={(e) => setReportClass(e.target.value)} className="w-full bg-white border border-slate-300 text-slate-700 text-sm rounded-lg p-2">{classes.map(cls => <option key={cls} value={cls}>{cls}</option>)}</select></div></div><button onClick={handleDownloadStudentRecap} className="w-full bg-white border border-blue-600 text-blue-700 hover:bg-blue-50 font-bold py-2.5 rounded-lg flex items-center justify-center gap-2 transition-all shadow-sm"><Download size={18} /> Download Rekap Siswa (.xlsx)</button></div></div></div>
      <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-4 md:gap-6"><div className="bg-gradient-to-br from-emerald-600 to-emerald-800 p-6 rounded-2xl shadow-xl shadow-emerald-900/10 text-white relative overflow-hidden group"><div className="absolute top-0 right-0 p-4 opacity-10 group-hover:opacity-20 transition-opacity"><Users size={64}/></div><div className="relative z-10"><p className="text-emerald-100 text-sm font-medium mb-1">Persentase Siswa</p><div className="flex items-baseline gap-2"><h3 className="text-3xl md:text-4xl font-bold">{attendancePercentage}%</h3><span className="text-xs bg-emerald-500/30 px-2 py-0.5 rounded text-emerald-50 whitespace-nowrap">{dashboardDate}</span></div></div></div><div className="bg-white p-6 rounded-2xl shadow-sm border border-slate-100 hover:shadow-md transition-shadow"><div className="flex justify-between items-start"><div><p className="text-slate-500 text-sm font-medium">Ketidakhadiran Siswa</p><div className="mt-2 flex gap-3 text-sm"><div className="text-blue-600 font-bold">{totalStats.sakit} <span className="text-slate-400 font-normal text-xs">Skt</span></div><div className="text-yellow-600 font-bold">{totalStats.izin} <span className="text-slate-400 font-normal text-xs">Izn</span></div><div className="text-red-600 font-bold">{totalStats.alpa} <span className="text-slate-400 font-normal text-xs">Alp</span></div></div></div><div className="p-3 bg-blue-50 text-blue-600 rounded-xl"><FileText size={24}/></div></div></div><div className="bg-white p-6 rounded-2xl shadow-sm border border-slate-100 hover:shadow-md transition-shadow"><div className="flex justify-between items-start"><div><p className="text-slate-500 text-sm font-medium">Kehadiran Guru</p><div className="mt-2 flex gap-3 text-sm"><div className="text-emerald-600 font-bold">{teacherStats.hadir} <span className="text-slate-400 font-normal text-xs">Hdr</span></div><div className="text-orange-600 font-bold">{teacherStats.telat} <span className="text-slate-400 font-normal text-xs">Tlt</span></div><div className="text-red-600 font-bold">{teacherStats.alpa + teacherStats.sakit + teacherStats.izin} <span className="text-slate-400 font-normal text-xs">Abs</span></div></div></div><div className="p-3 bg-purple-50 text-purple-600 rounded-xl"><Users size={24}/></div></div></div><div className="bg-white p-6 rounded-2xl shadow-sm border border-slate-100 hover:shadow-md transition-shadow"><div className="flex justify-between items-start"><div><p className="text-slate-500 text-sm font-medium">Kelas Terdata</p><h3 className="text-3xl font-bold mt-2 text-slate-600">{historyForDate.length} / {classes.length}</h3><p className="text-xs text-slate-400">Kelas sudah absen</p></div><div className="p-3 bg-orange-50 text-orange-600 rounded-xl"><BookOpen size={24}/></div></div></div></div>
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6"><div className="bg-white rounded-xl shadow-sm border overflow-hidden border-t-4 border-t-red-500 h-fit"><div className="p-4 border-b bg-red-50/30 flex justify-between items-center"><h3 className="font-bold text-slate-800 flex items-center gap-2"><Award className="text-red-500" size={18}/> Top 10 Siswa (S/I/A)</h3><span className="text-xs font-medium text-slate-400">Akumulasi Semua Data</span></div><div className="overflow-x-auto"><table className="w-full text-left text-sm"><thead className="bg-slate-50 text-slate-600 text-xs uppercase"><tr><th className="p-3 pl-4">#</th><th className="p-3">Nama</th><th className="p-3">Kls</th><th className="p-3 text-center">Total</th></tr></thead><tbody className="divide-y">{topStudentAbsentees.length === 0 ? (<tr><td colSpan="4" className="p-6 text-center text-slate-400 text-xs italic">Belum ada data history absensi.</td></tr>) : topStudentAbsentees.map((s, idx) => (<tr key={idx} className="hover:bg-slate-50"><td className="p-3 pl-4 font-bold text-slate-500">{idx+1}</td><td className="p-3 font-medium">{s.name}</td><td className="p-3 text-xs text-slate-500">{s.class_name}</td><td className="p-3 text-center font-bold text-red-600">{s.total}</td></tr>))}</tbody></table></div></div><div className="bg-white rounded-xl shadow-sm border overflow-hidden border-t-4 border-t-orange-500 h-fit"><div className="p-4 border-b bg-orange-50/30 flex justify-between items-center"><h3 className="font-bold text-slate-800 flex items-center gap-2"><AlertTriangle className="text-orange-500" size={18}/> Top 10 Guru (Telat/Absen)</h3><span className="text-xs font-medium text-slate-400">Dari Jadwal Terdata</span></div><div className="overflow-x-auto"><table className="w-full text-left text-sm"><thead className="bg-slate-50 text-slate-600 text-xs uppercase"><tr><th className="p-3 pl-4">#</th><th className="p-3">Nama Guru</th><th className="p-3 text-center">Telat</th><th className="p-3 text-center">Absen</th><th className="p-3 text-center">Total</th></tr></thead><tbody className="divide-y">{topTeacherIssues.length === 0 ? (<tr><td colSpan="5" className="p-6 text-center text-slate-400 text-xs italic">Data guru bersih.</td></tr>) : topTeacherIssues.map((t, idx) => (<tr key={idx} className="hover:bg-slate-50"><td className="p-3 pl-4 font-bold text-slate-500">{idx+1}</td><td className="p-3 font-medium">{t.name}</td><td className="p-3 text-center text-orange-600">{t.telat}</td><td className="p-3 text-center text-red-600">{t.absen}</td><td className="p-3 text-center font-bold text-slate-800">{t.total}</td></tr>))}</tbody></table></div></div></div>
      <div className="bg-white rounded-xl shadow-sm border overflow-hidden"><div className="p-4 border-b bg-emerald-50 flex items-center justify-between"><div className="flex items-center gap-2"><ClipboardCheck className="text-emerald-700" size={20}/><h3 className="font-bold text-emerald-900">Rekap Kehadiran Guru Harian ({dashboardDayName}, {dashboardDate})</h3></div><button onClick={() => setShowGuruDetailModal(true)} className="flex items-center gap-1 bg-white border border-emerald-200 text-emerald-600 px-3 py-1.5 rounded-lg text-xs font-bold hover:bg-emerald-50 shadow-sm transition-all"><Eye size={14}/> Lihat Detail Real-time</button></div><div className="p-6 grid grid-cols-2 md:grid-cols-5 gap-4"><div className="bg-emerald-100 p-3 rounded-lg text-center"><div className="text-2xl font-bold text-emerald-700">{teacherStats.hadir}</div><div className="text-xs text-emerald-600 uppercase font-bold">Hadir</div></div><div className="bg-orange-100 p-3 rounded-lg text-center"><div className="text-2xl font-bold text-orange-700">{teacherStats.telat}</div><div className="text-xs text-orange-600 uppercase font-bold">Telat</div></div><div className="bg-blue-100 p-3 rounded-lg text-center"><div className="text-2xl font-bold text-blue-700">{teacherStats.sakit}</div><div className="text-xs text-blue-600 uppercase font-bold">Sakit</div></div><div className="bg-yellow-100 p-3 rounded-lg text-center"><div className="text-2xl font-bold text-yellow-700">{teacherStats.izin}</div><div className="text-xs text-yellow-600 uppercase font-bold">Izin</div></div><div className="bg-red-100 p-3 rounded-lg text-center"><div className="text-2xl font-bold text-red-700">{teacherStats.alpa}</div><div className="text-xs text-red-600 uppercase font-bold">Alpa</div></div></div>{todaysSchedules.length === 0 && (<div className="p-4 text-center text-slate-400 text-sm bg-slate-50">Tidak ada jadwal pelajaran pada hari {dashboardDayName}.</div>)}</div>
      <Modal isOpen={showGuruDetailModal} onClose={() => setShowGuruDetailModal(false)} title={`Detail Kehadiran Guru - ${dashboardDayName}, ${dashboardDate}`}><div className="overflow-x-auto"><table className="w-full text-left text-sm border-collapse"><thead className="bg-slate-100 text-slate-700 text-xs uppercase tracking-wider"><tr><th className="p-3 border">Jam</th><th className="p-3 border">Kelas</th><th className="p-3 border">Mapel</th><th className="p-3 border">Guru</th><th className="p-3 border text-center">Status</th><th className="p-3 border">Catatan / Tugas</th></tr></thead><tbody>{todaysSchedules.length === 0 ? (<tr><td colSpan="6" className="p-6 text-center text-slate-400 border">Tidak ada data jadwal.</td></tr>) : todaysSchedules.sort((a,b) => a.time_slot - b.time_slot).map((sch) => (<tr key={sch.id} className="hover:bg-slate-50"><td className="p-3 border text-center font-bold">{sch.time_slot}</td><td className="p-3 border font-bold text-slate-600">{sch.class_name}</td><td className="p-3 border">{sch.subject}</td><td className="p-3 border font-medium text-slate-700">{sch.teacher_name}</td><td className="p-3 border text-center"><Badge status={sch.status} /></td><td className="p-3 border text-xs text-slate-500 italic">{sch.task || '-'}</td></tr>))}</tbody></table></div><div className="mt-4 flex justify-end"><button onClick={() => setShowGuruDetailModal(false)} className="bg-slate-200 text-slate-700 px-4 py-2 rounded-lg text-sm font-bold hover:bg-slate-300">Tutup</button></div></Modal>
    </div>
    );
  };

  const renderGuruView = () => {
    const mySchedules = schedules.filter(s => s.teacher_name === currentUser.name).sort((a, b) => { const diffDay = (dayOrder[a.day] || 8) - (dayOrder[b.day] || 8); if (diffDay !== 0) return diffDay; return a.time_slot - b.time_slot; });
    return (
      <div className="space-y-6">
        <div className="sticky top-0 z-20 bg-gradient-to-r from-emerald-600 to-emerald-800 p-6 rounded-2xl shadow-lg text-white"><h2 className="text-2xl font-bold mb-1">Halo, {currentUser.name}</h2><p className="text-emerald-100 text-sm">Berikut adalah jadwal mengajar dan status kehadiran Anda di {appConfig.schoolName}.</p></div>
        <div className="bg-white rounded-xl shadow-sm border overflow-hidden"><div className="p-4 border-b bg-slate-50 flex items-center gap-2"><Calendar className="text-emerald-600" size={20}/><h3 className="font-bold text-slate-700">Jadwal & Tugas Saya</h3></div><div className="overflow-x-auto"><table className="w-full text-left min-w-[700px]"><thead className="bg-slate-100/50 text-slate-600 text-sm font-semibold border-y"><tr><th className="p-4 pl-6">Hari / Jam</th><th className="p-4">Kelas</th><th className="p-4">Mata Pelajaran</th><th className="p-4">Status Kehadiran</th><th className="p-4">Tugas / Catatan (Untuk Piket)</th><th className="p-4 text-center">Aksi</th></tr></thead><tbody className="divide-y text-sm">{mySchedules.length === 0 ? (<tr><td colSpan="6" className="p-8 text-center text-slate-400 italic">Anda tidak memiliki jadwal mengajar di sistem saat ini.</td></tr>) : mySchedules.map((sch) => (<tr key={sch.id} className="hover:bg-slate-50 transition-colors"><td className="p-4 pl-6"><div className="font-bold text-slate-800">{sch.day}</div><div className="text-xs text-slate-500">Jam ke-{sch.time_slot}</div></td><td className="p-4"><span className="bg-slate-100 px-2 py-1 rounded font-bold text-slate-600">{sch.class_name}</span></td><td className="p-4 font-medium">{sch.subject}</td><td className="p-4">{sch.status ? <Badge status={sch.status} /> : <span className="text-slate-400 italic text-xs">Menunggu Piket</span>}</td><td className="p-4"><input type="text" id={`task-${sch.id}`} defaultValue={sch.task} placeholder="Contoh: Kerjakan Hal 10..." className="w-full border border-slate-300 rounded px-3 py-2 text-sm focus:ring-2 focus:ring-emerald-500 outline-none" /></td><td className="p-4 text-center"><button onClick={() => {const val = document.getElementById(`task-${sch.id}`).value; handleUpdateTask(sch.id, val);}} className="bg-emerald-600 text-white px-4 py-2 rounded-lg text-xs font-bold hover:bg-emerald-700 flex items-center gap-1 mx-auto"><Send size={12}/> Kirim</button></td></tr>))}</tbody></table></div></div>
      </div>
    );
  };

  const renderAdminView = () => (
    <div className="space-y-6 animate-in fade-in">
      <div className="sticky top-0 z-20 bg-slate-50 pt-1 pb-1 flex overflow-x-auto gap-2 border-b border-slate-200 no-scrollbar">{[{ id: 'users', label: 'Pengguna', icon: <UserPlus size={16}/> }, { id: 'classes', label: 'Kelas & Siswa', icon: <Users size={16}/> }, { id: 'schedules', label: 'Jadwal & Jam', icon: <Calendar size={16}/> }, { id: 'settings', label: 'Pengaturan', icon: <Settings size={16}/> },].map(tab => (<button key={tab.id} onClick={() => setAdminSubTab(tab.id)} className={`px-4 py-2 rounded-lg text-sm font-medium flex items-center gap-2 whitespace-nowrap transition-all ${adminSubTab === tab.id ? 'bg-emerald-600 text-white shadow-lg shadow-emerald-600/20' : 'bg-white text-slate-600 border border-transparent'}`}>{tab.icon} {tab.label}</button>))}</div>
      {adminSubTab === 'users' && (<div className="bg-white rounded-xl shadow-sm border overflow-hidden"><div className="p-4 md:p-6 border-b flex justify-between items-center bg-slate-50/50"><div><h2 className="font-bold text-base md:text-lg text-slate-800">Daftar Pengguna</h2><p className="text-xs md:text-sm text-slate-500">Manajemen akun</p></div><button onClick={() => openUserModal(null)} className="flex items-center gap-1 md:gap-2 bg-emerald-600 text-white px-3 py-2 rounded-lg text-xs md:text-sm font-medium hover:bg-emerald-700 shadow-lg shadow-emerald-600/20"><Plus size={16} /> User</button></div><div className="overflow-x-auto"><table className="w-full text-left min-w-[600px]"><thead className="bg-slate-100/50 text-slate-500 text-sm font-semibold border-y"><tr><th className="p-4 pl-6">Nama</th><th className="p-4">Username</th><th className="p-4">Role</th><th className="p-4 text-center">Aksi</th></tr></thead><tbody className="divide-y text-sm">{users.map(user => (<tr key={user.id} className="hover:bg-slate-50 transition-colors group"><td className="p-4 pl-6 font-medium text-slate-700">{user.name}</td><td className="p-4 text-slate-500 font-mono bg-slate-50/50">{user.username}</td><td className="p-4"><div className="flex flex-wrap gap-1">{user.roles && user.roles.map(role => (<span key={role} className="px-2 py-0.5 rounded text-[10px] uppercase font-bold bg-slate-100 border">{role}</span>))}</div></td><td className="p-4 text-center"><div className="flex items-center justify-center gap-2"><button onClick={() => openUserModal(user)} className="p-2 text-blue-600 bg-blue-50 hover:bg-blue-100 rounded-lg"><Edit size={16} /></button><button onClick={() => handleDeleteUser(user.id)} className="p-2 text-red-600 bg-red-50 hover:bg-red-100 rounded-lg"><Trash2 size={16} /></button></div></td></tr>))}</tbody></table></div></div>)}
      {adminSubTab === 'classes' && (
      <div className="space-y-6">
        {/* --- GLOBAL ACTION CARD: IMPORT DATA --- */}
        <div className="bg-white p-4 rounded-xl shadow-sm border border-slate-200 flex flex-col md:flex-row justify-between items-center gap-4 animate-in slide-in-from-top-4 duration-500">
            <div>
                <h3 className="font-bold text-slate-800 flex items-center gap-2 text-lg"><FileUp className="text-emerald-600" size={24}/> Import Data Siswa & Kelas</h3>
                <p className="text-sm text-slate-500 mt-1">Upload Excel untuk membuat kelas dan data siswa sekaligus.</p>
            </div>
            <div className="flex items-center gap-3">
                <button onClick={() => downloadTemplate('student')} className="flex items-center gap-2 bg-white border border-slate-300 text-slate-700 px-4 py-2.5 rounded-lg text-sm font-medium hover:bg-slate-50 transition-colors shadow-sm"><FileSpreadsheet size={18} /> Download Template</button>
                <label className="flex items-center gap-2 bg-emerald-600 text-white px-5 py-2.5 rounded-lg text-sm font-bold hover:bg-emerald-700 cursor-pointer shadow-lg shadow-emerald-600/20 transition-all active:scale-95"><Upload size={18} /> Upload Massal Excel <input type="file" accept=".xlsx, .xls, .csv" className="hidden" onChange={(e) => handleBulkUpload(e, 'student')} /></label>
            </div>
        </div>

        {/* Top Section: Class List */}
        <div className="bg-white rounded-xl shadow-sm border p-4">
          <div className="flex justify-between items-center mb-4">
            <h3 className="font-bold text-slate-800 flex items-center gap-2">
              <School className="text-emerald-600" size={20}/> 
              Daftar Kelas ({classes.length})
            </h3>
            <button onClick={() => setModalConfig({ isOpen: true, type: 'CLASS', data: null })} className="flex items-center gap-1 bg-blue-50 text-blue-600 px-3 py-1.5 rounded-lg text-xs font-bold hover:bg-blue-100 transition-colors">
              <Plus size={16}/> Tambah Kelas Manual
            </button>
          </div>
          <div className="flex overflow-x-auto gap-3 pb-2 scrollbar-thin scrollbar-thumb-slate-200">
            {classes.map(cls => (
              <div key={cls} 
                onClick={() => setSelectedClassAdmin(cls)} 
                className={`min-w-[140px] p-3 rounded-xl border cursor-pointer transition-all flex flex-col justify-between group ${selectedClassAdmin === cls ? 'bg-emerald-600 border-emerald-600 text-white shadow-lg shadow-emerald-600/20' : 'bg-slate-50 border-slate-200 text-slate-600 hover:border-emerald-400'}`}
              >
                <div className="flex justify-between items-start">
                  <span className="font-bold text-lg">{cls}</span>
                  {selectedClassAdmin !== cls && (
                    <button onClick={(e) => handleDeleteClass(cls, e)} className="text-slate-400 hover:text-red-500 opacity-0 group-hover:opacity-100 transition-opacity">
                      <X size={14}/>
                    </button>
                  )}
                </div>
                <div className="text-xs mt-2 opacity-80 flex items-center gap-1">
                  <Users size={12}/> {students.filter(s => s.class_name === cls).length} Siswa
                </div>
              </div>
            ))}
          </div>
        </div>

        {/* Bottom Section: Student List & Actions */}
        <div className="bg-white rounded-xl shadow-sm border overflow-hidden">
           {/* Header with Actions */}
           <div className="p-5 border-b bg-slate-50/50 flex flex-col md:flex-row justify-between items-start md:items-center gap-4">
              <div>
                <h3 className="font-bold text-lg text-slate-800">
                  Data Siswa Kelas <span className="text-emerald-600 underline decoration-dashed">{selectedClassAdmin}</span>
                </h3>
                <p className="text-slate-500 text-sm mt-1">Kelola data siswa di kelas ini.</p>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                <button onClick={() => setModalConfig({ isOpen: true, type: 'STUDENT', data: null })} className="flex items-center gap-1 bg-emerald-600 text-white px-3 py-2 rounded-lg text-xs font-medium hover:bg-emerald-700 shadow-sm"><Plus size={16} /> Tambah Siswa Manual</button>
              </div>
           </div>
           
           {/* Table */}
           <div className="overflow-x-auto">
             <table className="w-full text-left min-w-[500px]">
               <thead className="bg-slate-100/50 text-slate-500 text-sm font-semibold border-y">
                 <tr>
                   <th className="p-4 pl-6">NIS</th>
                   <th className="p-4">Nama</th>
                   <th className="p-4">L/P</th>
                   <th className="p-4 text-center">Aksi</th>
                 </tr>
               </thead>
               <tbody className="divide-y text-sm">
                 {students.filter(s => s.class_name === selectedClassAdmin).sort((a,b) => a.name.localeCompare(b.name)).map(student => (
                   <tr key={student.id} className="hover:bg-slate-50 group transition-colors">
                     <td className="p-4 pl-6 text-slate-500 font-mono font-medium">{student.nis}</td>
                     <td className="p-4 font-bold text-slate-700">{student.name}</td>
                     <td className="p-4">{student.gender}</td>
                     <td className="p-4 text-center">
                       <div className="flex justify-center gap-2">
                         <button onClick={() => setModalConfig({ isOpen: true, type: 'STUDENT', data: student })} className="p-2 bg-blue-50 text-blue-600 hover:bg-blue-100 rounded-lg"><Edit size={16}/></button>
                         <button onClick={() => handleDeleteStudent(student.id)} className="p-2 bg-red-50 text-red-600 hover:bg-red-100 rounded-lg"><Trash2 size={16}/></button>
                       </div>
                     </td>
                   </tr>
                 ))}
               </tbody>
             </table>
           </div>
        </div>
      </div>
      )}
      {adminSubTab === 'schedules' && (
        <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
          <div className="lg:col-span-1 bg-white rounded-xl shadow-sm border overflow-hidden h-fit">
             <div className="p-4 border-b bg-slate-50 font-bold text-slate-700 flex items-center gap-2"><Watch size={18} /> Pengaturan Jam Pelajaran</div>
             <div className="p-4 space-y-3">
               {timeSlots.map((slot) => (
                 <div key={slot.id} className="flex items-center gap-2 text-sm">
                    <div className="w-20 font-bold text-slate-600">Jam {slot.label}</div>
                    <input 
                        type="time" 
                        value={slot.start} 
                        onChange={(e) => handleTimeSlotChange(slot.id, 'start', e.target.value)}
                        className="border border-slate-300 rounded px-2 py-1 text-xs text-center focus:ring-2 focus:ring-emerald-500 outline-none"
                    />
                    <span className="text-slate-400">-</span>
                    <input 
                        type="time" 
                        value={slot.end} 
                        onChange={(e) => handleTimeSlotChange(slot.id, 'end', e.target.value)}
                        className="border border-slate-300 rounded px-2 py-1 text-xs text-center focus:ring-2 focus:ring-emerald-500 outline-none"
                    />
                 </div>
               ))}
               <div className="mt-4 pt-3 border-t">
                   <button onClick={handleSaveTimeSlots} disabled={isLoading} className="w-full bg-emerald-600 text-white py-2 rounded-lg text-xs font-bold hover:bg-emerald-700 transition-colors flex items-center justify-center gap-2">
                       {isLoading ? 'Menyimpan...' : <><Save size={14}/> Simpan Jam Pelajaran</>}
                   </button>
               </div>
               <div className="mt-4 p-3 bg-blue-50 rounded-lg text-xs text-blue-600"><p><b>Catatan:</b> Rentang waktu ini digunakan untuk memfilter tampilan Guru Piket secara otomatis.</p></div>
             </div>
          </div>
          <div className="lg:col-span-2 bg-white rounded-xl shadow-sm border overflow-hidden">
             <div className="p-4 md:p-6 border-b flex flex-wrap justify-between items-center bg-slate-50/50 gap-3"><div><h2 className="font-bold text-base md:text-lg text-slate-800">Master Jadwal</h2></div>
             <div className="flex items-center gap-2">
                <button onClick={() => downloadTemplate('schedule')} className="flex items-center gap-1 bg-white border border-emerald-300 text-emerald-700 px-3 py-2 rounded-lg text-xs font-medium hover:bg-emerald-50" title="Download Template Excel"><FileSpreadsheet size={16} /> Template</button>
                <label className="flex items-center gap-1 bg-blue-50 border border-blue-200 text-blue-700 px-3 py-2 rounded-lg text-xs font-medium hover:bg-blue-100 cursor-pointer" title="Upload File Excel/CSV"><FileUp size={16} /> Upload Massal <input type="file" accept=".xlsx, .xls, .csv" className="hidden" onChange={(e) => handleBulkUpload(e, 'schedule')} /></label>
                <button onClick={() => setModalConfig({ isOpen: true, type: 'SCHEDULE', data: null })} className="flex items-center gap-1 bg-emerald-600 text-white px-3 py-2 rounded-lg text-xs font-medium hover:bg-emerald-700 shadow-sm"><Plus size={16} /> Jadwal</button>
             </div>
             </div>
            <div className="overflow-x-auto"><table className="w-full text-left min-w-[600px]"><thead className="bg-slate-100/50 text-slate-500 text-sm font-semibold border-y"><tr><th className="p-4 pl-6">Hari</th><th className="p-4">Jam</th><th className="p-4">Kelas</th><th className="p-4">Mapel</th><th className="p-4">Guru</th><th className="p-4 text-center">Aksi</th></tr></thead><tbody className="divide-y text-sm">{[...schedules].sort((a, b) => { const diffDay = (dayOrder[a.day] || 8) - (dayOrder[b.day] || 8); if (diffDay !== 0) return diffDay; return a.time_slot - b.time_slot; }).map(sch => (<tr key={sch.id} className="hover:bg-slate-50 group transition-colors"><td className="p-4 pl-6 font-bold text-emerald-700">{sch.day}</td><td className="p-4"><span className="bg-slate-100 border border-slate-200 px-2.5 py-1 rounded-md text-xs font-mono font-bold">{sch.time_slot}</span></td><td className="p-4 font-bold text-slate-700">{sch.class_name}</td><td className="p-4 text-slate-600">{sch.subject}</td><td className="p-4 text-slate-600 font-medium">{sch.teacher_name}</td><td className="p-4 text-center"><button onClick={() => handleDeleteSchedule(sch.id)} className="text-red-600 bg-red-50 hover:bg-red-100 p-2 rounded-lg"><Trash2 size={16}/></button></td></tr>))}</tbody></table></div>
          </div>
        </div>
      )}
      {adminSubTab === 'settings' && (<div className="bg-white rounded-xl shadow-sm border p-6 animate-in fade-in"><div className="border-b pb-4 mb-6"><h2 className="font-bold text-lg text-slate-800 flex items-center gap-2"><Settings className="text-emerald-600"/> Pengaturan Identitas Sekolah</h2><p className="text-sm text-slate-500">Sesuaikan nama aplikasi, logo, dan identitas sekolah Anda.</p></div><form className="space-y-6 max-w-2xl"><div className="bg-slate-50 p-4 rounded-xl border border-dashed border-slate-300"><label className="block text-sm font-bold text-slate-700 mb-3">Logo Sekolah</label><div className="flex items-start gap-6"><div className="w-24 h-24 rounded-full bg-white border-2 border-slate-200 flex items-center justify-center overflow-hidden shrink-0 shadow-sm relative group">{appConfig.logo ? (<img src={appConfig.logo} alt="Logo" className="w-full h-full object-cover" />) : (<ImageIcon className="text-slate-300" size={32} />)}</div><div className="flex-1"><label className="cursor-pointer bg-white border border-slate-300 hover:border-emerald-500 text-slate-700 hover:text-emerald-600 px-4 py-2 rounded-lg text-sm font-medium transition-all inline-flex items-center gap-2"><Upload size={16}/> Pilih File Gambar<input type="file" accept="image/*" className="hidden" onChange={(e) => handleFileUpload(e, 'logo')} /></label></div></div></div><div className="bg-slate-50 p-4 rounded-xl border border-dashed border-slate-300 mt-4"><label className="block text-sm font-bold text-slate-700 mb-3">Favicon</label><div className="flex items-start gap-6"><div className="w-16 h-16 rounded-lg bg-white border-2 border-slate-200 flex items-center justify-center overflow-hidden shrink-0 shadow-sm relative group">{appConfig.favicon ? (<img src={appConfig.favicon} alt="Favicon" className="w-full h-full object-contain p-2" />) : (<Globe className="text-slate-300" size={24} />)}</div><div className="flex-1"><label className="cursor-pointer bg-white border border-slate-300 hover:border-emerald-500 text-slate-700 hover:text-emerald-600 px-4 py-2 rounded-lg text-sm font-medium transition-all inline-flex items-center gap-2"><Upload size={16}/> Pilih File Favicon<input type="file" accept="image/*" className="hidden" onChange={(e) => handleFileUpload(e, 'favicon')} /></label></div></div></div><div className="grid grid-cols-1 md:grid-cols-2 gap-6 mt-6"><div><label className="block text-sm font-bold text-slate-700 mb-2">Nama Aplikasi</label><input value={appConfig.appName} onChange={(e) => setAppConfig({...appConfig, appName: e.target.value})} className="w-full px-4 py-2.5 border border-slate-300 rounded-lg focus:ring-2 focus:ring-emerald-500 outline-none transition-shadow" /></div><div><label className="block text-sm font-bold text-slate-700 mb-2">Nama Singkatan</label><input value={appConfig.shortName} onChange={(e) => setAppConfig({...appConfig, shortName: e.target.value})} className="w-full px-4 py-2.5 border border-slate-300 rounded-lg focus:ring-2 focus:ring-emerald-500 outline-none transition-shadow" /></div></div><div><label className="block text-sm font-bold text-slate-700 mb-2">Judul Halaman (Page Title)</label><input value={appConfig.pageTitle} onChange={(e) => setAppConfig({...appConfig, pageTitle: e.target.value})} className="w-full px-4 py-2.5 border border-slate-300 rounded-lg focus:ring-2 focus:ring-emerald-500 outline-none transition-shadow" placeholder="Judul di Tab Browser" /></div><div><label className="block text-sm font-bold text-slate-700 mb-2">Nama Sekolah</label><input value={appConfig.schoolName} onChange={(e) => setAppConfig({...appConfig, schoolName: e.target.value})} className="w-full px-4 py-2.5 border border-slate-300 rounded-lg focus:ring-2 focus:ring-emerald-500 outline-none transition-shadow" /></div><div className="pt-4 border-t"><button type="button" onClick={handleSaveSettings} className="bg-emerald-600 text-white px-6 py-2.5 rounded-lg font-bold hover:bg-emerald-700 shadow-lg shadow-emerald-600/30 flex items-center gap-2" disabled={isLoading}>{isLoading ? 'Menyimpan...' : <><Save size={18}/> Simpan Perubahan</>}</button></div></form></div>)}
    </div>
  );

  const renderPiketView = () => {
    const today = getDayName(new Date()); 
    const currentSlot = getCurrentTimeSlot(simulatedTime);
    let todaysSchedule = schedules.filter(s => s.day === today);
    if (currentSlot !== null) {
      todaysSchedule = todaysSchedule.filter(s => s.time_slot === currentSlot);
    } else {
        todaysSchedule = []; 
    }

    return (
    <div className="space-y-6">
      <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4 bg-white p-4 rounded-xl shadow-sm border border-slate-200">
        <div><h2 className="text-xl font-bold text-slate-800">Absensi Guru</h2><p className="text-slate-500 text-sm">Input kehadiran guru yang sedang mengajar.</p></div>
        <div className="flex flex-col gap-2 w-full md:w-auto">
          <div className="bg-emerald-50 px-4 py-2 rounded-lg border border-emerald-100 flex items-center justify-between gap-4"><div className="flex items-center gap-2 text-sm font-bold text-emerald-800"><Calendar size={16}/> {today}</div><div className="flex items-center gap-2"><Clock size={16} className="text-emerald-600"/><input type="time" value={simulatedTime} onChange={(e) => setSimulatedTime(e.target.value)} className="bg-white border border-emerald-300 text-xs rounded px-2 py-1 focus:outline-none focus:ring-1 focus:ring-emerald-500" title="Simulasi Waktu Sekarang" />{currentSlot !== null && (<span className="text-xs bg-emerald-600 text-white px-2 py-0.5 rounded">Jam ke-{currentSlot}</span>)}</div></div>
        </div>
      </div>
      <div className="bg-white rounded-xl shadow-sm border overflow-hidden">
        <div className="overflow-x-auto">
          <table className="w-full text-left text-sm min-w-[800px]">
            <thead className="bg-slate-50 border-b text-slate-600 uppercase text-xs tracking-wider"><tr><th className="p-4 pl-6">Jam</th><th className="p-4">Kls</th><th className="p-4">Mapel / Guru</th><th className="p-4">Status Kehadiran</th><th className="p-4 text-right pr-6">Input Absensi</th></tr></thead>
            <tbody className="divide-y">
              {todaysSchedule.length === 0 ? (<tr><td colSpan="5" className="p-12 text-center text-slate-400 italic">{currentSlot === null ? "Tidak ada jadwal pelajaran pada jam ini (Istirahat / Belum Masuk)." : "Tidak ada jadwal untuk hari ini."}</td></tr>) : todaysSchedule.sort((a,b) => a.time_slot - b.time_slot).map((schedule) => (
                <tr key={schedule.id} className={`hover:bg-slate-50 transition-colors ${currentSlot === schedule.time_slot ? 'bg-emerald-50/50' : ''}`}>
                  <td className="p-4 pl-6"><div className={`font-bold text-center w-8 h-8 rounded-full flex items-center justify-center ${currentSlot === schedule.time_slot ? 'bg-emerald-600 text-white' : 'bg-slate-100 text-slate-500'}`}>{schedule.time_slot}</div></td>
                  <td className="p-4"><span className="bg-emerald-100 text-emerald-800 border border-emerald-200 px-2.5 py-1 rounded-md font-bold">{schedule.class_name}</span></td>
                  <td className="p-4"><div className="font-bold text-slate-700 text-base">{schedule.subject}</div><div className="text-slate-500 text-xs mt-0.5 flex items-center gap-1"><Users size={12}/> {schedule.teacher_name}</div>{schedule.task && (<div className="mt-2 text-xs bg-amber-50 text-amber-700 px-3 py-2 rounded-md border border-amber-200 flex items-start gap-2 max-w-xs animate-in slide-in-from-left duration-300"><FileText size={14} className="shrink-0 mt-0.5" /> <span className="font-medium italic">"{schedule.task}"</span></div>)}</td>
                  <td className="p-4"><Badge status={schedule.status} /></td>
                  <td className="p-4 text-right pr-6"><div className="flex justify-end gap-1"><button onClick={() => handlePiketUpdateStatus(schedule.id, 'hadir')} className="p-2 bg-emerald-50 text-emerald-600 rounded hover:bg-emerald-600 hover:text-white border border-emerald-100 transition-all" title="Hadir">H</button><button onClick={() => handlePiketUpdateStatus(schedule.id, 'telat')} className="p-2 bg-orange-50 text-orange-600 rounded hover:bg-orange-500 hover:text-white border border-orange-100 transition-all" title="Telat">T</button><button onClick={() => handlePiketUpdateStatus(schedule.id, 'izin')} className="p-2 bg-yellow-50 text-yellow-600 rounded hover:bg-yellow-500 hover:text-white border border-yellow-100 transition-all" title="Izin">I</button><button onClick={() => handlePiketUpdateStatus(schedule.id, 'alpa')} className="p-2 bg-red-50 text-red-600 rounded hover:bg-red-600 hover:text-white border border-red-100 transition-all" title="Alpa">A</button></div></td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    </div>
    );
  };

  const renderBkView = () => {
    const groupedViolations = (() => { const grouped = {}; violationHistory.forEach(v => { if (!grouped[v.student_id]) { grouped[v.student_id] = { studentId: v.student_id, studentName: v.studentName, class: v.class, totalScore: 0, details: [] }; } grouped[v.student_id].totalScore += parseInt(v.score); grouped[v.student_id].details.push(v); }); return Object.values(grouped).sort((a, b) => b.totalScore - a.totalScore); })();

    return (
    <div className="space-y-6">
      <div className="flex gap-2 border-b border-slate-200 pb-2">
        <button onClick={() => setBkSubTab('attendance')} className={`px-4 py-2 rounded-lg text-sm font-bold transition-all ${bkSubTab === 'attendance' ? 'bg-blue-600 text-white' : 'text-slate-600 hover:bg-slate-100'}`}>Absensi Harian</button>
        <button onClick={() => setBkSubTab('violations')} className={`px-4 py-2 rounded-lg text-sm font-bold transition-all ${bkSubTab === 'violations' ? 'bg-red-600 text-white' : 'text-slate-600 hover:bg-slate-100'}`}>Catat Pelanggaran</button>
      </div>

      {bkSubTab === 'attendance' ? (
        <>
          <div className="bg-blue-50 border border-blue-200 p-4 rounded-xl flex flex-col md:flex-row items-start gap-4 shadow-sm justify-between">
            <div className="flex gap-4">
              <div className="p-2 bg-blue-100 rounded-lg text-blue-600 shrink-0 h-fit"><AlertCircle size={24}/></div>
              <div><h4 className="font-bold text-blue-800 text-lg">Input Absensi Harian</h4><p className="text-sm text-blue-600 mt-1">Pilih tanggal dan kelas, isi absensi, lalu klik <b>Simpan</b>.</p></div>
            </div>
            <div className="flex items-center gap-3 bg-white p-2 rounded-lg border border-blue-100 shadow-sm w-full md:w-auto"><div className="relative flex-1 md:flex-none"><input type="date" className="w-full pl-10 pr-4 py-2 border border-slate-300 rounded-lg focus:ring-2 focus:ring-blue-500 outline-none text-slate-700 font-medium" value={selectedDateBk} onChange={(e) => setSelectedDateBk(e.target.value)} /><Calendar className="absolute left-3 top-2.5 text-slate-400" size={18}/></div></div>
          </div>
          <div className="bg-white rounded-xl shadow-sm border p-4 md:p-6">
            <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4 mb-6">
              <div><h3 className="font-bold text-slate-800 text-lg mb-2">Pilih Kelas: <span className="text-blue-600">{selectedClassBk}</span></h3><div className="flex flex-wrap gap-2">{classes.map(cls => (<button key={cls} onClick={() => setSelectedClassBk(cls)} className={`px-3 py-1.5 rounded-lg text-xs md:text-sm font-bold transition-all ${selectedClassBk === cls ? 'bg-blue-600 text-white shadow-md transform scale-105' : 'bg-slate-100 text-slate-600 hover:bg-slate-200'}`}>{cls}</button>))}</div></div>
              <div className="flex flex-col items-end gap-2 w-full md:w-auto"><button onClick={saveBkAttendance} className="w-full md:w-auto flex items-center justify-center gap-2 bg-emerald-600 text-white px-6 py-2.5 rounded-lg font-bold hover:bg-emerald-700 shadow-lg shadow-emerald-600/30 active:scale-95 transition-all"><Save size={18} /> SIMPAN DATA</button></div>
            </div>
            <div className="overflow-x-auto"><table className="w-full text-left min-w-[700px]"><thead className="bg-slate-100/50 text-slate-500 text-sm font-semibold border-y"><tr><th className="p-4 pl-6 w-16">No</th><th className="p-4">NIS</th><th className="p-4">Nama Siswa</th><th className="p-4">L/P</th><th className="p-4">Status</th><th className="p-4 text-center">Aksi (Klik untuk ubah)</th></tr></thead><tbody className="divide-y text-sm">{students.filter(s => s.class_name === selectedClassBk).sort((a,b) => a.name.localeCompare(b.name)).map((student, index) => { const status = currentAttendanceBuffer[student.id]; return (<tr key={student.id} className="hover:bg-slate-50 transition-colors"><td className="p-4 pl-6 text-slate-500 font-mono">{index + 1}</td><td className="p-4 text-slate-500 font-mono">{student.nis}</td><td className="p-4 font-bold text-slate-700">{student.name}</td><td className="p-4"><span className={`px-2 py-1 rounded text-xs font-bold ${student.gender === 'L' ? 'bg-blue-50 text-blue-600' : 'bg-pink-50 text-pink-600'}`}>{student.gender}</span></td><td className="p-4"><Badge status={status} /></td><td className="p-4 text-center"><div className="flex justify-center gap-1.5"><button onClick={() => handleBkBufferChange(student.id, 'hadir')} className={`w-8 h-8 rounded-lg font-bold text-xs transition-all ${status === 'hadir' ? 'bg-emerald-600 text-white ring-2 ring-emerald-200' : 'bg-white border border-slate-200 text-slate-400 hover:border-emerald-500 hover:text-emerald-600'}`} title="Hadir">H</button><button onClick={() => handleBkBufferChange(student.id, 'izin')} className={`w-8 h-8 rounded-lg font-bold text-xs transition-all ${status === 'izin' ? 'bg-yellow-500 text-white ring-2 ring-yellow-200' : 'bg-white border border-slate-200 text-slate-400 hover:border-yellow-500 hover:text-yellow-600'}`} title="Izin">I</button><button onClick={() => handleBkBufferChange(student.id, 'sakit')} className={`w-8 h-8 rounded-lg font-bold text-xs transition-all ${status === 'sakit' ? 'bg-blue-500 text-white ring-2 ring-blue-200' : 'bg-white border border-slate-200 text-slate-400 hover:border-blue-500 hover:text-blue-600'}`} title="Sakit">S</button><button onClick={() => handleBkBufferChange(student.id, 'alpa')} className={`w-8 h-8 rounded-lg font-bold text-xs transition-all ${status === 'alpa' ? 'bg-red-600 text-white ring-2 ring-red-200' : 'bg-white border border-slate-200 text-slate-400 hover:border-red-500 hover:text-red-600'}`} title="Alpa">A</button></div></td></tr>)})}</tbody></table></div>
          </div>
        </>
      ) : (
        <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
          <div className="lg:col-span-1 bg-white p-6 rounded-xl shadow-sm border border-slate-200 h-fit">
              <h3 className="font-bold text-slate-800 mb-4 flex items-center gap-2 text-lg"><AlertTriangle className="text-red-500"/> Input Pelanggaran</h3>
              <form onSubmit={handleSaveViolation} className="space-y-4">
                  <div><label className="block text-xs font-bold text-slate-500 mb-1">Nama Siswa</label><select className="w-full border border-slate-300 rounded-lg p-2.5 outline-none focus:ring-2 focus:ring-red-500" value={violationForm.studentId} onChange={(e) => setViolationForm({...violationForm, studentId: e.target.value})} required><option value="">-- Pilih Siswa --</option>{students.map(s => (<option key={s.id} value={s.id}>{s.name} ({s.class_name})</option>))}</select></div>
                  <div><label className="block text-xs font-bold text-slate-500 mb-1">Catatan Pelanggaran</label><textarea className="w-full border border-slate-300 rounded-lg p-2.5 outline-none focus:ring-2 focus:ring-red-500" rows="3" value={violationForm.note} onChange={(e) => setViolationForm({...violationForm, note: e.target.value})} placeholder="Contoh: Merokok di kantin..." required/></div>
                  <div><label className="block text-xs font-bold text-slate-500 mb-1">Poin/Skor</label><input type="number" className="w-full border border-slate-300 rounded-lg p-2.5 outline-none focus:ring-2 focus:ring-red-500" value={violationForm.score} onChange={(e) => setViolationForm({...violationForm, score: e.target.value})} placeholder="Contoh: 10" required/></div>
                  <button type="submit" className="w-full bg-red-600 text-white py-2.5 rounded-lg font-bold hover:bg-red-700 shadow-lg shadow-red-600/20 active:scale-95 transition-all">Simpan Pelanggaran</button>
              </form>
          </div>
          <div className="lg:col-span-2 bg-white rounded-xl shadow-sm border border-slate-200 overflow-hidden">
              <div className="p-4 border-b bg-slate-50 font-bold text-slate-700 flex items-center justify-between"><div className="flex items-center gap-2"><Book className="text-slate-400" size={18}/> Papan Skor Pelanggaran (Tertinggi)</div><button onClick={handleDownloadViolationReport} className="flex items-center gap-1 bg-white border border-red-200 text-red-600 px-3 py-1.5 rounded-lg text-xs font-bold hover:bg-red-50 shadow-sm transition-all"><Download size={14}/> Download Laporan (.xlsx)</button></div>
              <div className="overflow-x-auto"><table className="w-full text-left text-sm"><thead className="bg-slate-100 text-slate-600 text-xs uppercase"><tr><th className="p-3 pl-4 w-12">#</th><th className="p-3">Nama Siswa</th><th className="p-3">Kelas</th><th className="p-3 text-center">Total Poin</th><th className="p-3 text-center">Aksi</th></tr></thead><tbody className="divide-y">{groupedViolations.length === 0 ? (<tr><td colSpan="5" className="p-8 text-center text-slate-400 italic">Belum ada data pelanggaran tercatat.</td></tr>) : groupedViolations.map((v, idx) => (<tr key={v.studentId} className="hover:bg-slate-50"><td className="p-3 pl-4 font-bold text-slate-500">{idx + 1}</td><td className="p-3 font-bold text-slate-700">{v.studentName}</td><td className="p-3"><span className="bg-slate-100 px-2 py-1 rounded text-xs font-bold">{v.class}</span></td><td className="p-3 text-center font-bold text-red-600 text-lg">{v.totalScore}</td><td className="p-3 text-center"><button onClick={() => { setSelectedViolationStudent(v); setShowViolationDetailModal(true); }} className="bg-blue-50 text-blue-600 px-3 py-1.5 rounded-lg text-xs font-bold hover:bg-blue-100 transition-colors flex items-center gap-1 mx-auto"><Eye size={14}/> Lihat Detail</button></td></tr>))}</tbody></table></div>
          </div>
        </div>
      )}
      <Modal isOpen={showViolationDetailModal} onClose={() => setShowViolationDetailModal(false)} title={selectedViolationStudent ? `Detail Pelanggaran: ${selectedViolationStudent.studentName}` : 'Detail'}><div className="overflow-x-auto"><table className="w-full text-left text-sm border-collapse"><thead className="bg-slate-100 text-slate-700 text-xs uppercase tracking-wider"><tr><th className="p-3 border">No</th><th className="p-3 border">Tanggal</th><th className="p-3 border">Catatan</th><th className="p-3 border text-center">Poin</th><th className="p-3 border text-center">Aksi</th></tr></thead><tbody>{selectedViolationStudent?.details.sort((a,b) => b.id - a.id).map((detail, idx) => (<tr key={detail.id} className="hover:bg-slate-50"><td className="p-3 border text-center text-slate-500">{idx + 1}</td><td className="p-3 border font-mono text-slate-600 whitespace-nowrap">{detail.date}</td><td className="p-3 border text-slate-700">{detail.note}</td><td className="p-3 border text-center font-bold text-red-600">+{detail.score}</td><td className="p-3 border text-center"><button onClick={() => { handleDeleteViolation(detail.id); setShowViolationDetailModal(false); }} className="text-red-500 hover:text-red-700 hover:bg-red-50 p-1 rounded" title="Hapus item ini"><Trash2 size={16}/></button></td></tr>))}</tbody></table></div><div className="mt-4 flex justify-end"><button onClick={() => setShowViolationDetailModal(false)} className="bg-slate-200 text-slate-700 px-4 py-2 rounded-lg text-sm font-bold hover:bg-slate-300">Tutup</button></div></Modal>
    </div>
    );
  };

  const renderLoginView = () => (
    <div className="min-h-screen bg-slate-50 flex items-center justify-center p-4 relative overflow-hidden">
      <div className="absolute top-0 left-0 w-full h-72 bg-emerald-900 rounded-b-[3rem] shadow-2xl"></div>
      <div className="bg-white p-6 md:p-8 rounded-2xl shadow-2xl w-full max-w-sm md:max-w-md relative z-10 animate-in fade-in zoom-in duration-300">
        <div className="text-center mb-6 md:mb-8">
          <div className="w-24 h-24 rounded-full flex items-center justify-center mx-auto mb-4 border-4 border-white shadow-xl bg-white overflow-hidden">
            {appConfig.logo ? (<img src={appConfig.logo} alt="Logo Sekolah" className="w-full h-full object-cover" />) : (<div className="bg-emerald-100 w-full h-full flex items-center justify-center"><BookOpen className="w-10 h-10 md:w-12 md:h-12 text-emerald-600" /></div>)}
          </div>
          <h1 className="text-xl md:text-2xl font-bold text-slate-800">{appConfig.appName}</h1>
          <p className="text-sm md:text-base text-slate-500 font-medium">{appConfig.schoolName}</p>
        </div>
        <form onSubmit={handleLoginSubmit} className="space-y-4">
          <div><label className="block text-sm font-bold text-slate-700 mb-1">Username</label><div className="relative"><input name="username" type="text" required className="w-full pl-10 pr-4 py-3 border border-slate-300 rounded-lg focus:ring-2 focus:ring-emerald-500 outline-none" placeholder="Masukkan username" /><Users className="absolute left-3 top-3.5 text-slate-400" size={18} /></div></div>
          <div><label className="block text-sm font-bold text-slate-700 mb-1">Password</label><div className="relative"><input name="password" type="password" required className="w-full pl-10 pr-4 py-3 border border-slate-300 rounded-lg focus:ring-2 focus:ring-emerald-500 outline-none" placeholder="Masukkan password" /><Lock className="absolute left-3 top-3.5 text-slate-400" size={18} /></div></div>
          <button type="submit" className="w-full bg-emerald-600 text-white py-3 rounded-lg font-bold hover:bg-emerald-700 active:scale-[0.98] transition-all shadow-lg shadow-emerald-600/30">Masuk Sistem</button>
        </form>
      
      </div>
    </div>
  );

  // --- RENDER LAYOUT ---
  if (!currentUser) return (<>{notification && <Notification message={notification.message} type={notification.type} onClose={() => setNotification(null)} />}{renderLoginView()}</>);

  return (
    <div className="flex min-h-screen bg-slate-50 font-sans text-slate-800">
      {notification && <Notification message={notification.message} type={notification.type} onClose={() => setNotification(null)} />}
      <ConfirmModal isOpen={confirmConfig.isOpen} title={confirmConfig.title} message={confirmConfig.message} onClose={() => setConfirmConfig({ ...confirmConfig, isOpen: false })} onConfirm={confirmConfig.action || (() => {})} />
      <Modal isOpen={modalConfig.isOpen} onClose={closeModal} title={modalConfig.type === 'USER' ? (modalConfig.data ? 'Edit User' : 'Tambah User') : modalConfig.type === 'CLASS' ? 'Tambah Kelas' : modalConfig.type === 'STUDENT' ? (modalConfig.data ? 'Edit Siswa' : `Siswa Kelas ${selectedClassAdmin}`) : modalConfig.type === 'SCHEDULE' ? 'Tambah Jadwal' : ''}>
        {modalConfig.type === 'USER' && (
          <form onSubmit={handleSaveUser} className="space-y-5">
            <div><label className="block text-sm font-bold text-slate-700 mb-1.5">Nama Lengkap</label><input name="name" defaultValue={modalConfig.data?.name} required className="w-full px-4 py-2.5 border border-slate-300 rounded-lg focus:ring-2 focus:ring-emerald-500 outline-none" placeholder="Contoh: Ahmad S.Pd" /></div>
            <div className="grid grid-cols-2 gap-4"><div><label className="block text-sm font-bold text-slate-700 mb-1.5">Username</label><input name="username" defaultValue={modalConfig.data?.username} required className="w-full px-4 py-2.5 border border-slate-300 rounded-lg focus:ring-2 focus:ring-emerald-500 outline-none" placeholder="ahmad_guru"/></div><div><label className="block text-sm font-bold text-slate-700 mb-1.5 flex items-center gap-1">Password <Lock size={12}/></label><input name="password" type="text" className="w-full px-4 py-2.5 border border-slate-300 rounded-lg focus:ring-2 focus:ring-emerald-500 outline-none font-mono" placeholder="Isi jika ingin ubah"/></div></div>
            <div><label className="block text-sm font-bold text-slate-700 mb-2">Hak Akses (Bisa pilih lebih dari 1)</label><div className="grid grid-cols-2 gap-2">{[{ id: 'admin', label: 'Admin Sistem' }, { id: 'kepsek', label: 'Kepala Sekolah' }, { id: 'piket', label: 'Guru Piket' }, { id: 'bk', label: 'Guru BK' }, { id: 'guru', label: 'Guru Mapel' },].map(role => (<label key={role.id} className={`flex items-center p-3 rounded-lg border cursor-pointer transition-all ${formDataUser.roles.includes(role.id) ? 'bg-emerald-50 border-emerald-500 text-emerald-700' : 'bg-white border-slate-200 text-slate-600 hover:bg-slate-50'}`}><input type="checkbox" className="w-4 h-4 text-emerald-600 rounded focus:ring-emerald-500 accent-emerald-600" checked={formDataUser.roles.includes(role.id)} onChange={() => setFormDataUser(prev => { const roles = prev.roles.includes(role.id) ? prev.roles.filter(r => r !== role.id) : [...prev.roles, role.id]; return { ...prev, roles }; })}/><span className="ml-2 text-sm font-medium">{role.label}</span></label>))}</div></div>
            <button type="submit" disabled={formDataUser.roles.length === 0} className="w-full bg-emerald-600 text-white py-3 rounded-lg font-bold hover:bg-emerald-700 active:scale-[0.98] transition-all shadow-lg shadow-emerald-600/30 flex justify-center gap-2 disabled:opacity-50 disabled:cursor-not-allowed"><Save size={20}/> Simpan Data Pengguna</button>
          </form>
        )}
        {modalConfig.type === 'CLASS' && (<form onSubmit={handleAddClass} className="space-y-5"><div className="bg-blue-50 p-4 rounded-lg border border-blue-100 flex gap-3 text-sm text-blue-700 mb-4"><AlertCircle className="shrink-0" size={20}/><p>Nama kelas harus unik. Contoh: 7A, 8B.</p></div><div><label className="block text-sm font-bold text-slate-700 mb-1.5">Nama Kelas</label><input name="className" required className="w-full px-4 py-3 text-lg font-bold border border-slate-300 rounded-lg focus:ring-2 focus:ring-emerald-500 outline-none uppercase" placeholder="7A" maxLength={3} /></div><button type="submit" className="w-full bg-emerald-600 text-white py-3 rounded-lg font-bold hover:bg-emerald-700 active:scale-[0.98] transition-all shadow-lg shadow-emerald-600/30">Buat Kelas</button></form>)}
        {modalConfig.type === 'STUDENT' && (<form onSubmit={handleSaveStudent} className="space-y-4"><input type="hidden" name="class" value={selectedClassAdmin} /><div><label className="block text-sm font-bold text-slate-700 mb-1.5">NIS</label><input name="nis" defaultValue={modalConfig.data?.nis} required className="w-full px-4 py-2.5 border border-slate-300 rounded-lg focus:ring-2 focus:ring-emerald-500 outline-none" placeholder="12345..."/></div><div><label className="block text-sm font-bold text-slate-700 mb-1.5">Nama Siswa</label><input name="name" defaultValue={modalConfig.data?.name} required className="w-full px-4 py-2.5 border border-slate-300 rounded-lg focus:ring-2 focus:ring-emerald-500 outline-none" placeholder="Nama siswa..."/></div><div><label className="block text-sm font-bold text-slate-700 mb-1.5">Jenis Kelamin</label><div className="grid grid-cols-2 gap-4"><label className="cursor-pointer"><input type="radio" name="gender" value="L" defaultChecked={modalConfig.data?.gender === 'L' || !modalConfig.data} className="peer sr-only"/><div className="p-3 text-center border rounded-lg peer-checked:bg-blue-50 peer-checked:border-blue-500 peer-checked:text-blue-700 hover:bg-slate-50 transition-all">Laki-laki</div></label><label className="cursor-pointer"><input type="radio" name="gender" value="P" defaultChecked={modalConfig.data?.gender === 'P'} className="peer sr-only"/><div className="p-3 text-center border rounded-lg peer-checked:bg-pink-50 peer-checked:border-pink-500 peer-checked:text-pink-700 hover:bg-slate-50 transition-all">Perempuan</div></label></div></div><button type="submit" className="w-full bg-emerald-600 text-white py-3 rounded-lg font-bold hover:bg-emerald-700 active:scale-[0.98] transition-all shadow-lg shadow-emerald-600/30 mt-4">Simpan</button></form>)}
        {modalConfig.type === 'SCHEDULE' && (<form onSubmit={handleSaveSchedule} className="space-y-4"><div className="grid grid-cols-2 gap-4"><div><label className="block text-sm font-bold text-slate-700 mb-1.5">Hari</label><select name="day" className="w-full px-4 py-2.5 border border-slate-300 rounded-lg bg-white outline-none focus:border-emerald-500">{['Senin','Selasa','Rabu','Kamis','Jumat','Sabtu','Ahad'].map(d => <option key={d} value={d}>{d}</option>)}</select></div><div><label className="block text-sm font-bold text-slate-700 mb-1.5">Jam Ke-</label><select name="time" className="w-full px-4 py-2.5 border border-slate-300 rounded-lg bg-white outline-none focus:border-emerald-500">{INITIAL_TIME_SLOTS.map(t => <option key={t.id} value={t.id}>{t.label}</option>)}</select></div></div><div><label className="block text-sm font-bold text-slate-700 mb-1.5">Kelas</label><select name="class" className="w-full px-4 py-2.5 border border-slate-300 rounded-lg bg-white outline-none focus:border-emerald-500">{classes.map(c => <option key={c} value={c}>{c}</option>)}</select></div><div><label className="block text-sm font-bold text-slate-700 mb-1.5">Mapel</label><input name="subject" required className="w-full px-4 py-2.5 border border-slate-300 rounded-lg focus:ring-2 focus:ring-emerald-500 outline-none" placeholder="Matematika" /></div><div><label className="block text-sm font-bold text-slate-700 mb-1.5">Guru</label><div className="relative"><select name="teacher" required className="w-full px-4 py-2.5 border border-slate-300 rounded-lg bg-white appearance-none focus:ring-2 focus:ring-emerald-500 outline-none"><option value="">-- Pilih Guru --</option>{users.map(u => (<option key={u.id} value={u.name}>{u.name}</option>))}</select><div className="absolute right-4 top-3 pointer-events-none text-slate-500"><ChevronRight size={16} className="rotate-90"/></div></div></div><button type="submit" className="w-full bg-emerald-600 text-white py-3 rounded-lg font-bold hover:bg-emerald-700 active:scale-[0.98] transition-all shadow-lg shadow-emerald-600/30 mt-4">Simpan</button></form>)}
      </Modal>

      {isMobileMenuOpen && (<div onClick={closeMobileMenu} className="fixed inset-0 bg-black/50 z-20 lg:hidden backdrop-blur-sm transition-all"></div>)}

      {/* --- SIDEBAR --- */}
      <aside className={`fixed inset-y-0 left-0 z-30 bg-emerald-900 text-white flex flex-col transition-all duration-300 ease-in-out shadow-2xl ${isMobileMenuOpen ? 'translate-x-0' : '-translate-x-full lg:translate-x-0'} ${isSidebarCollapsed ? 'lg:w-20' : 'lg:w-72'} w-72`}>
        <div className={`p-6 flex items-center ${isSidebarCollapsed ? 'justify-center' : 'justify-between'} transition-all`}>{!isSidebarCollapsed && (<div><h1 className="font-extrabold text-2xl tracking-tight flex items-center gap-2 whitespace-nowrap overflow-hidden"><BookOpen className="text-emerald-400 shrink-0"/> {appConfig.shortName}</h1><p className="text-emerald-300 text-sm mt-2 border-t border-emerald-700/50 pt-3 whitespace-nowrap overflow-hidden">Sistem Absensi Terpadu</p></div>)}{isSidebarCollapsed && <BookOpen className="text-emerald-400" size={32}/>}<button onClick={closeMobileMenu} className="lg:hidden text-emerald-300 hover:text-white"><X size={24}/></button></div>
        <button onClick={() => setIsSidebarCollapsed(!isSidebarCollapsed)} className="hidden lg:flex absolute -right-3 top-10 bg-emerald-700 text-white p-1 rounded-full border-2 border-slate-100 shadow-md hover:bg-emerald-600 transition-all z-40 items-center justify-center w-7 h-7">{isSidebarCollapsed ? <ChevronRight size={16}/> : <ChevronLeft size={16}/>}</button>
        <nav className="flex-1 px-4 space-y-2 overflow-y-auto mt-4 scrollbar-thin scrollbar-thumb-emerald-700">
          {!isSidebarCollapsed && <p className="px-4 text-[10px] font-bold text-emerald-500 uppercase tracking-widest mb-2">Menu Utama</p>}
          <button onClick={() => { setActiveTab('dashboard'); closeMobileMenu(); }} className={`w-full flex items-center ${isSidebarCollapsed ? 'justify-center px-0' : 'gap-4 px-4'} py-3.5 rounded-xl transition-all font-medium text-sm ${activeTab === 'dashboard' ? 'bg-emerald-600 text-white shadow-lg shadow-emerald-900/50' : 'text-emerald-100 hover:bg-emerald-800/50'}`} title="Dashboard"><BarChart3 size={20} className="shrink-0"/> {!isSidebarCollapsed && <span>Dashboard</span>}</button>
          {hasRole('guru') && (<button onClick={() => { setActiveTab('guru_area'); closeMobileMenu(); }} className={`w-full flex items-center ${isSidebarCollapsed ? 'justify-center px-0' : 'gap-4 px-4'} py-3.5 rounded-xl transition-all font-medium text-sm ${activeTab === 'guru_area' ? 'bg-emerald-600 text-white shadow-lg' : 'text-emerald-100 hover:bg-emerald-800/50'}`} title="Jadwal & Tugas Saya"><BookOpen size={20} className="shrink-0"/> {!isSidebarCollapsed && <span>Jadwal & Tugas Saya</span>}</button>)}
          {hasRole('admin') && (<button onClick={() => { setActiveTab('admin'); closeMobileMenu(); }} className={`w-full flex items-center ${isSidebarCollapsed ? 'justify-center px-0' : 'gap-4 px-4'} py-3.5 rounded-xl transition-all font-medium text-sm ${activeTab === 'admin' ? 'bg-emerald-600 text-white shadow-lg' : 'text-emerald-100 hover:bg-emerald-800/50'}`} title="Administrator"><UserPlus size={20} className="shrink-0"/> {!isSidebarCollapsed && <span>Administrator</span>}</button>)}
          {hasRole('piket') && (<button onClick={() => { setActiveTab('piket'); closeMobileMenu(); }} className={`w-full flex items-center ${isSidebarCollapsed ? 'justify-center px-0' : 'gap-4 px-4'} py-3.5 rounded-xl transition-all font-medium text-sm ${activeTab === 'piket' ? 'bg-emerald-600 text-white shadow-lg' : 'text-emerald-100 hover:bg-emerald-800/50'}`} title="Absensi Guru"><ClipboardCheck size={20} className="shrink-0"/> {!isSidebarCollapsed && <span>Absensi Guru</span>}</button>)}
          {hasRole('bk') && (<button onClick={() => { setActiveTab('bk'); closeMobileMenu(); }} className={`w-full flex items-center ${isSidebarCollapsed ? 'justify-center px-0' : 'gap-4 px-4'} py-3.5 rounded-xl transition-all font-medium text-sm ${activeTab === 'bk' ? 'bg-emerald-600 text-white shadow-lg' : 'text-emerald-100 hover:bg-emerald-800/50'}`} title="Absensi Siswa"><Users size={20} className="shrink-0"/> {!isSidebarCollapsed && <span>Absensi Siswa</span>}</button>)}
        </nav>
        <div className={`p-4 m-4 bg-emerald-800/30 rounded-xl border border-emerald-700/30 backdrop-blur-sm ${isSidebarCollapsed ? 'flex flex-col items-center justify-center gap-4' : ''}`}>
          <div className={`flex items-center ${isSidebarCollapsed ? 'justify-center' : 'gap-3'} mb-4`}>
            <div className="w-10 h-10 rounded-full bg-white border-2 border-white/20 flex items-center justify-center overflow-hidden shrink-0">
              {appConfig.logo ? <img src={appConfig.logo} alt="Logo" className="w-full h-full object-cover"/> : <div className="text-emerald-800 font-bold text-lg">{currentUser.name.charAt(0)}</div>}
            </div>
            {!isSidebarCollapsed && (
              <div className="overflow-hidden">
                <p className="text-sm font-bold truncate">{currentUser.name}</p>
                <p className="text-[10px] text-emerald-300 uppercase tracking-wider bg-emerald-900/50 px-1.5 py-0.5 rounded w-fit mt-0.5 truncate max-w-[140px]">{currentUser.roles.join(', ')}</p>
              </div>
            )}
          </div>
          <button onClick={() => setCurrentUser(null)} className={`w-full flex items-center justify-center gap-2 bg-red-500/10 hover:bg-red-500 hover:text-white py-2.5 rounded-lg text-xs font-bold transition-all text-red-200 border border-red-500/20 hover:border-red-500 ${isSidebarCollapsed ? 'px-0' : ''}`} title="Keluar Sistem">
            <LogOut size={14} /> {!isSidebarCollapsed && "KELUAR"}
          </button>
        </div>
      </aside>

      {/* Main Content Area */}
      <main className={`flex-1 p-4 md:p-8 overflow-y-auto w-full transition-all duration-300 ${isSidebarCollapsed ? 'lg:ml-20' : 'lg:ml-72'}`}>
        <div className="lg:hidden flex justify-between items-center mb-6 bg-emerald-900 text-white p-4 rounded-xl shadow-lg sticky top-0 z-10"><div className="flex items-center gap-3"><button onClick={() => setIsMobileMenuOpen(true)} className="p-1 hover:bg-emerald-800 rounded"><Menu size={24}/></button><div className="font-bold flex items-center gap-2 text-lg">{appConfig.shortName}</div></div><button onClick={() => setCurrentUser(null)} className="bg-red-500/20 p-2 rounded-lg hover:bg-red-500/40"><LogOut size={20}/></button></div>
        {activeTab === 'dashboard' && renderDashboardStats()}
        {activeTab === 'no_access' && (<div className="flex flex-col items-center justify-center h-full text-center p-8 bg-slate-50 rounded-xl border border-dashed border-slate-300"><Ban size={48} className="text-slate-300 mb-4" /><h3 className="text-xl font-bold text-slate-700">Tidak Ada Akses</h3><p className="text-slate-500 mt-2 max-w-sm">Anda tidak memiliki izin untuk melihat halaman ini. Silakan pilih menu lain.</p></div>)}
        {activeTab === 'guru_area' && renderGuruView()}
        {activeTab === 'admin' && renderAdminView()}
        {activeTab === 'piket' && renderPiketView()}
        {activeTab === 'bk' && renderBkView()}
      </main>
    </div>
  );
}