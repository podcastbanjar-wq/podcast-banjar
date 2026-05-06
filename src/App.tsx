import React, { useState, useEffect, useRef } from "react";
import { 
  Users, 
  AlertTriangle, 
  MessageSquare, 
  Zap, 
  CreditCard, 
  Calendar, 
  MapPin, 
  Package,
  Clock,
  CheckCircle2,
  ChevronRight,
  ShieldAlert,
  Loader2,
  Menu,
  X,
  FileDown,
  Edit2,
  Trash2
} from "lucide-react";
import { motion, AnimatePresence } from "motion/react";
import { format } from "date-fns";
import * as XLSX from "xlsx";
import { 
  User, 
  Report, 
  Payment, 
  PackageType, 
  ReportCategory, 
  PaymentStatus 
} from "./types.ts";

// --- Components ---

const StatusBadge = ({ status }: { status: string }) => {
  const colors = {
    [PaymentStatus.PAID]: "bg-emerald-100 text-emerald-700 border border-emerald-200",
    [PaymentStatus.UNPAID]: "bg-red-100 text-red-700 border border-red-200",
    [PaymentStatus.WAITING]: "bg-amber-100 text-amber-700 border border-amber-200",
    "pending": "bg-orange-100 text-orange-700 border border-orange-200",
    "resolved": "bg-indigo-100 text-indigo-700 border border-indigo-200",
  };
  return (
    <span className={`px-2 py-0.5 rounded-lg text-[10px] font-black uppercase tracking-widest ${colors[status as keyof typeof colors] || "bg-slate-100"}`}>
      {status}
    </span>
  );
};

export default function App() {
  const [view, setView] = useState<"user" | "admin">("user");
  const [isAdminAuthenticated, setIsAdminAuthenticated] = useState(false);
  const [showPinModal, setShowPinModal] = useState(false);
  const [pinInput, setPinInput] = useState("");
  const [currentUser, setCurrentUser] = useState<User | null>(null);
  const [users, setUsers] = useState<User[]>([]);
  const [reports, setReports] = useState<Report[]>([]);
  const [payments, setPayments] = useState<Payment[]>([]);
  const [loading, setLoading] = useState(true);
  const [showPayModal, setShowPayModal] = useState(false);
  const [showAddUserModal, setShowAddUserModal] = useState(false);
  const [showEditModal, setShowEditModal] = useState(false);
  const [editingUser, setEditingUser] = useState<User | null>(null);
  const [isMobileMenuOpen, setIsMobileMenuOpen] = useState(false);
  const [searchTerm, setSearchTerm] = useState("");
  const fileInputRef = useRef<HTMLInputElement>(null);

  // Form states
  const [reportForm, setReportForm] = useState({ category: ReportCategory.DAMAGE, description: "" });
  const [newUserForm, setNewUserForm] = useState({
    name: "",
    address: "",
    phone: "",
    unitCode: "",
    installDate: format(new Date(), "dd/MM/yyyy"),
    packageType: PackageType.PK_150,
    balance: "150000",
    price: "150000",
    dueDate: format(new Date(), "dd/MM/yyyy")
  });

  useEffect(() => {
    fetchData();
  }, []);

  const downloadTemplate = () => {
    const templateData = [
      {
        "No": 1,
        "Nama": "Contoh Nama",
        "Tggl Pemasangan": "01/07/2024",
        "Janji Bayar 1": "-",
        "CASH": "-",
        "TF": "01/04/2026",
        "HARGA": "150000",
        "TOTAL": "Rp150.000",
        "Telpon/WA": "081234567890",
        "SCREET PPPOE": "01contoh"
      }
    ];
    const ws = XLSX.utils.json_to_sheet(templateData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Daftar Pelanggan");
    XLSX.writeFile(wb, "Template_Data_Internet.xlsx");
  };

  const handleExcelImport = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = async (evt) => {
      try {
        const data = evt.target?.result;
        const workbook = XLSX.read(data, { type: "binary" });
        const sheetName = workbook.SheetNames[0];
        const sheet = workbook.Sheets[sheetName];
        
        const rows = XLSX.utils.sheet_to_json(sheet, { header: 1 }) as any[][];
        if (rows.length < 2) {
          alert("File Excel tidak memiliki cukup data!");
          return;
        }

        let headerRowIndex = -1;
        for (let i = 0; i < Math.min(rows.length, 5); i++) {
          const row = rows[i];
          if (row && Array.isArray(row) && row.some(cell => cell && String(cell).toLowerCase().includes("nama"))) {
            headerRowIndex = i;
            break;
          }
        }

        if (headerRowIndex === -1 || !rows[headerRowIndex]) headerRowIndex = 0;

        const headers = (rows[headerRowIndex] || []).map(h => h ? String(h).toLowerCase().trim() : "");
        const dataRows = rows.slice(headerRowIndex + 1);

        const findCol = (keys: string[]) => headers.findIndex(h => h && keys.some(k => h.includes(k)));

        const colIdx = {
          name: findCol(["nama"]),
          installDate: findCol(["pemasangan", "tanggal"]),
          phone: findCol(["telpon", "wa", "hp"]),
          unitCode: findCol(["screet", "pppoe", "unit"]),
          price: findCol(["harga"]),
          total: findCol(["total"]),
          promise: findCol(["janji", "bayar"]),
          cash: findCol(["cash"]),
          tf: findCol(["tf"])
        };

        const mappedData = dataRows.filter(row => row[colIdx.name]).map(row => {
          const cleanPrice = (val: any) => {
            if (!val) return 0;
            const str = String(val).replace(/[^0-9]/g, "");
            return parseInt(str) || 0;
          };

          const total = cleanPrice(row[colIdx.total]);
          const price = cleanPrice(row[colIdx.price]) || total;
          
          return {
            name: row[colIdx.name] || "-",
            installDate: row[colIdx.installDate] || "-",
            phone: row[colIdx.phone] || "-",
            unitCode: row[colIdx.unitCode] || row[colIdx.name]?.toString().toLowerCase() || "-",
            pppoeSecret: row[colIdx.unitCode] || "-",
            balance: total,
            price: price,
            packageType: total >= 250000 ? "300" : "150",
            address: "-",
            dueDate: row[colIdx.tf] || row[colIdx.cash] || "-",
            paymentPromise: row[colIdx.promise] || "-",
            paymentCash: row[colIdx.cash] || "-",
            paymentTf: row[colIdx.tf] || "-"
          };
        });

        if (mappedData.length === 0) {
          alert("Tidak ada data user yang valid ditemukan.");
          return;
        }

        const res = await fetch("/api/admin/bulk-users", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ users: mappedData })
        });
        
        if (res.ok) {
          alert(`Berhasil mengimpor ${mappedData.length} data user!`);
          fetchData();
        } else {
          alert("Server menolak data. Periksa format file Anda.");
        }
      } catch (err) {
        console.error(err);
        alert("Gagal memproses file Excel. Pastikan format tabel sesuai.");
      }
    };
    reader.readAsBinaryString(file);
    if (fileInputRef.current) fileInputRef.current.value = "";
  };

  const clearAllData = async () => {
    if (!confirm("Hapus seluruh data user? Tindakan ini tidak bisa dibatalkan.")) return;
    try {
      const res = await fetch("/api/users", { method: "DELETE" });
      if (res.ok) {
        alert("Semua data telah dihapus.");
        fetchData();
      }
    } catch (err) {
      alert("Gagal menghapus data.");
    }
  };

  const deleteUser = async (id: string) => {
    if (!confirm("Hapus user ini?")) return;
    try {
      const res = await fetch(`/api/admin/users/${id}`, { method: "DELETE" });
      if (res.ok) {
        fetchData();
      }
    } catch (err) {
      alert("Gagal menghapus user.");
    }
  };

  const handleEditUser = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!editingUser) return;
    try {
      const res = await fetch(`/api/users/${editingUser.id}`, {
        method: "PUT",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          ...editingUser,
          balance: Number(editingUser.balance),
          price: Number(editingUser.price),
        })
      });
      if (res.ok) {
        setShowEditModal(false);
        setEditingUser(null);
        fetchData();
        alert("User berhasil diperbarui!");
      }
    } catch (err) {
      alert("Gagal memperbarui user.");
    }
  };

  const handleAddUser = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      const res = await fetch("/api/users", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          ...newUserForm,
          balance: parseInt(newUserForm.balance),
          price: parseInt(newUserForm.price),
          pppoeSecret: newUserForm.unitCode
        })
      });
      if (res.ok) {
        setShowAddUserModal(false);
        setNewUserForm({
          name: "",
          address: "",
          phone: "",
          unitCode: "",
          installDate: format(new Date(), "dd/MM/yyyy"),
          packageType: PackageType.PK_150,
          balance: "150000",
          price: "150000",
          dueDate: format(new Date(), "dd/MM/yyyy")
        });
        fetchData();
        alert("User berhasil ditambahkan!");
      }
    } catch (err) {
      alert("Gagal menambahkan user.");
    }
  };

  const handlePinSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (pinInput === "123456") {
      setIsAdminAuthenticated(true);
      setShowPinModal(false);
      setView("admin");
      setPinInput("");
      setIsMobileMenuOpen(false);
    } else {
      alert("PIN Salah!");
      setPinInput("");
    }
  };

  const fetchData = async () => {
    try {
      const [usersRes, reportsRes, paymentsRes] = await Promise.all([
        fetch("/api/users"),
        fetch("/api/reports"),
        fetch("/api/payments")
      ]);
      const usersData = await usersRes.json();
      const reportsData = await reportsRes.json();
      const paymentsData = await paymentsRes.json();

      setUsers(usersData);
      setReports(reportsData);
      setPayments(paymentsData);
      if (usersData.length > 0) setCurrentUser(usersData[0]);
    } catch (err) {
      console.error("Failed to fetch data", err);
    } finally {
      setLoading(false);
    }
  };

  const submitReport = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!currentUser) return;
    try {
      const res = await fetch("/api/reports", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          userId: currentUser.id,
          userName: currentUser.name,
          category: reportForm.category,
          description: reportForm.description
        })
      });
      if (res.ok) {
        setReportForm({ category: ReportCategory.DAMAGE, description: "" });
        fetchData();
        alert("Laporan berhasil dikirim!");
      }
    } catch (err) {
      alert("Gagal mengirim laporan");
    }
  };

  const handlePayment = async () => {
    if (!currentUser) return;
    try {
      const res = await fetch("/api/payments", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          userId: currentUser.id,
          amount: currentUser.balance,
          unitCode: currentUser.unitCode,
          danaNumber: "08123456789" // Example base number
        })
      });
      if (res.ok) {
        setShowPayModal(false);
        fetchData();
        alert("Instruksi pembayaran dikirim. Silahkan transfer ke DANA sesuai instruksi.");
      }
    } catch (err) {
      alert("Gagal memproses pembayaran");
    }
  };

  if (loading) {
    return (
      <div className="min-h-screen grid place-items-center bg-[#f5f5f4]">
        <Loader2 className="w-8 h-8 animate-spin text-zinc-900" />
      </div>
    );
  }

  return (
    <div className="flex flex-col md:flex-row h-screen w-full bg-slate-50 font-sans text-slate-800 overflow-hidden">
      {/* SIDEBAR */}
      <aside className={`fixed inset-y-0 left-0 z-50 w-64 bg-indigo-700 flex flex-col p-6 text-white shrink-0 transform transition-transform duration-300 md:relative md:translate-x-0 ${isMobileMenuOpen ? "translate-x-0" : "-translate-x-full md:translate-x-0"}`}>
        <div className="flex items-center justify-between mb-10">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 bg-orange-400 rounded-xl flex items-center justify-center font-bold text-xl shadow-lg">NM</div>
            <h1 className="font-black text-xl tracking-tight uppercase">NetManager</h1>
          </div>
          <button onClick={() => setIsMobileMenuOpen(false)} className="md:hidden p-1 hover:bg-white/10 rounded-lg">
            <X size={20} />
          </button>
        </div>
        
        <nav className="space-y-2 flex-1 overflow-y-auto custom-scrollbar pr-2">
          <div className="text-indigo-200 text-[10px] font-bold uppercase tracking-widest mb-4">Layanan Utama</div>
          <button 
            onClick={() => { setView("user"); setIsMobileMenuOpen(false); }}
            className={`w-full flex items-center gap-3 p-3 rounded-xl transition-all font-semibold ${view === "user" ? "bg-indigo-600 shadow-inner" : "hover:bg-indigo-600/50"}`}
          >
            <Users size={20} />
            Dashboard
          </button>
          
          <div className="text-indigo-200 text-[10px] font-bold uppercase tracking-widest mt-8 mb-4">Admin Panel</div>
          <button 
            onClick={() => { 
              if (isAdminAuthenticated) {
                setView("admin"); 
                setIsMobileMenuOpen(false); 
              } else {
                setShowPinModal(true);
              }
            }}
            className={`w-full flex items-center justify-between p-3 rounded-xl transition-all font-semibold ${view === "admin" ? "bg-indigo-600 shadow-inner" : "hover:bg-indigo-600/50"}`}
          >
            <div className="flex items-center gap-3">
              <ShieldAlert size={20} />
              <span>Admin Panel</span>
            </div>
            {reports.length > 0 && (
              <span className="bg-red-500 text-[10px] px-2 py-0.5 rounded-full">{reports.length}</span>
            )}
          </button>

          <div className="pt-8 space-y-4">
            <div className="p-3 bg-indigo-600/30 rounded-xl border border-indigo-500/20">
              <p className="text-[10px] text-indigo-200 uppercase font-bold mb-1">Status Koneksi</p>
              <div className="flex items-center gap-2 text-xs font-bold">
                <span className="w-2 h-2 bg-emerald-400 rounded-full animate-pulse shadow-[0_0_8px_rgba(52,211,153,0.6)]"></span>
                Beroperasi Normal
              </div>
            </div>
          </div>
          {isAdminAuthenticated && (
            <div className="pt-8 mt-auto">
              <button 
                onClick={() => {
                  setIsAdminAuthenticated(false);
                  setView("user");
                  alert("Keluar dari panel admin");
                }}
                className="w-full flex items-center gap-3 p-3 rounded-xl transition-all font-semibold hover:bg-red-500/20 text-red-100 italic"
              >
                <ShieldAlert size={20} />
                Keluar Admin
              </button>
            </div>
          )}
        </nav>

        <div className="mt-auto pt-6 border-t border-indigo-600">
          <div className="flex items-center gap-3">
            <div className="w-8 h-8 rounded-full bg-indigo-500 grid place-items-center font-bold text-xs">P</div>
            <div className="text-xs">
              <p className="font-bold">Pro Admin</p>
              <p className="text-indigo-300 opacity-70">Premium Plan</p>
            </div>
          </div>
        </div>
      </aside>

      {/* MOBILE HEADER */}
      <div className="md:hidden bg-indigo-700 p-4 flex justify-between items-center text-white">
        <div className="flex items-center gap-2">
          <div className="w-8 h-8 bg-orange-400 rounded-lg flex items-center justify-center font-bold text-sm">NM</div>
          <span className="font-black tracking-tight uppercase">NetManager</span>
        </div>
        <button onClick={() => setIsMobileMenuOpen(true)}>
          <Menu size={24} />
        </button>
      </div>

      {/* MAIN CONTENT */}
      <main className="flex-1 flex flex-col p-4 md:p-8 overflow-hidden h-full">
        {/* HEADER */}
        <header className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4 mb-8">
          <div>
            <h2 className="text-2xl md:text-3xl font-black text-slate-800 tracking-tight">
              {view === "user" ? "Dashboard Pelanggan" : "Pusat Kontrol Admin"}
            </h2>
            <p className="text-slate-500 text-sm">Kelola layanan dan monitor status jaringan real-time</p>
          </div>
          <div className="flex items-center gap-4 w-full md:w-auto">
            <div className="flex-1 md:flex-none flex items-center gap-3 bg-white p-2 pr-4 rounded-2xl shadow-sm border border-slate-100 italic italic-serif:font-[Georgia]">
              <div className="w-10 h-10 bg-slate-100 rounded-full flex items-center justify-center font-bold text-indigo-600">
                {currentUser?.name[0]}
              </div>
              <div className="text-sm">
                <p className="font-bold leading-none">{currentUser?.name}</p>
                <p className="text-[10px] text-slate-500 uppercase tracking-widest font-sans font-bold">Unit: {currentUser?.unitCode}</p>
              </div>
            </div>
          </div>
        </header>

        {/* QUICK STATS */}
        <div className="grid grid-cols-2 lg:grid-cols-4 gap-4 md:gap-6 mb-8">
          <div className="bg-white p-5 rounded-3xl shadow-sm border border-slate-100 hover:border-indigo-100 transition-colors">
            <p className="text-slate-400 text-[10px] font-bold uppercase mb-2 tracking-widest">Total Tagihan</p>
            <p className="text-xl md:text-2xl font-black text-slate-800">Rp {currentUser?.balance.toLocaleString()}</p>
          </div>
          <div className="bg-white p-5 rounded-3xl shadow-sm border border-slate-100 hover:border-indigo-100 transition-colors">
            <p className="text-slate-400 text-[10px] font-bold uppercase mb-2 tracking-widest">Paket Aktif</p>
            <p className="text-xl md:text-2xl font-black text-indigo-600">{currentUser?.packageType} Mbps</p>
          </div>
          <div className="bg-white p-5 rounded-3xl shadow-sm border border-slate-100 hover:border-indigo-100 transition-colors">
            <p className="text-slate-400 text-[10px] font-bold uppercase mb-2 tracking-widest">Jatuh Tempo</p>
            <p className="text-xl md:text-2xl font-black text-orange-600">{currentUser?.dueDate.split('-').reverse()[0]} Jan</p>
          </div>
          <div className="bg-indigo-900 p-5 rounded-3xl shadow-lg border border-indigo-800 text-white">
            <p className="text-indigo-300 text-[10px] font-bold uppercase mb-2 tracking-widest">Reports</p>
            <p className="text-xl md:text-2xl font-black">{reports.length} <span className="text-xs font-medium opacity-60">Pending</span></p>
          </div>
        </div>

        <div className="flex-1 overflow-y-auto custom-scrollbar pr-2 -mr-2">
          {view === "user" ? (
            <div className="grid grid-cols-1 lg:grid-cols-3 gap-8 pb-8">
              {/* Profile & Status */}
              <div className="col-span-1 lg:col-span-2 space-y-8">
                <motion.div 
                  initial={{ opacity: 0, y: 10 }}
                  animate={{ opacity: 1, y: 0 }}
                  className="bg-white rounded-[32px] border border-slate-100 p-8 shadow-sm flex flex-col md:flex-row gap-8"
                >
                  <div className="flex-1 space-y-6">
                    <div className="flex items-center gap-4">
                      <div className="p-4 bg-orange-50 rounded-2xl">
                        <Users size={32} className="text-orange-500" />
                      </div>
                      <div>
                        <h3 className="text-2xl font-black tracking-tight">{currentUser?.name}</h3>
                        <p className="text-slate-500 text-sm flex items-center gap-1"><MapPin size={14} /> {currentUser?.address}</p>
                      </div>
                    </div>
                    
                    <div className="grid grid-cols-3 gap-4 pt-6 border-t border-slate-50">
                      <div className="space-y-1">
                        <p className="text-[10px] uppercase tracking-widest text-slate-400 font-bold">Install Date</p>
                        <p className="font-mono text-sm font-bold bg-slate-50 px-2 py-1 rounded inline-block">{currentUser?.installDate}</p>
                      </div>
                      <div className="space-y-1">
                        <p className="text-[10px] uppercase tracking-widest text-slate-400 font-bold">Plan</p>
                        <p className="font-sans text-sm font-bold text-indigo-600">{currentUser?.packageType} Mbps</p>
                      </div>
                      <div className="space-y-1">
                        <p className="text-[10px] uppercase tracking-widest text-slate-400 font-bold">Unit ID</p>
                        <p className="font-mono text-sm font-bold uppercase">{currentUser?.unitCode}</p>
                      </div>
                    </div>
                  </div>

                  <div className="w-full md:w-64 bg-indigo-900 rounded-2xl p-6 text-white shadow-xl flex flex-col justify-between relative overflow-hidden">
                    <div className="absolute top-0 right-0 w-32 h-32 bg-indigo-700 rounded-full blur-3xl opacity-40 -mr-16 -mt-16"></div>
                    <div className="relative z-10">
                      <div className="flex justify-between items-start mb-4">
                        <span className="text-[10px] font-bold uppercase tracking-widest opacity-60">Status Billing</span>
                        <div className="w-2 h-2 bg-orange-500 rounded-full"></div>
                      </div>
                      <p className="text-2xl font-black tracking-tighter">Rp {currentUser?.balance.toLocaleString()}</p>
                      <p className="text-[10px] opacity-60">Segera Bayar Sebelum {currentUser?.dueDate}</p>
                    </div>
                    <button 
                      onClick={() => setShowPayModal(true)}
                      className="relative z-10 mt-6 w-full bg-white text-indigo-900 py-3 rounded-xl font-black text-xs uppercase tracking-widest hover:bg-slate-100 transition-colors shadow-lg"
                    >
                      Bayar Sekarang
                    </button>
                  </div>
                </motion.div>

                <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                   {/* Form Report */}
                  <motion.div 
                    initial={{ opacity: 0, scale: 0.98 }}
                    animate={{ opacity: 1, scale: 1 }}
                    className="bg-white rounded-[32px] border border-slate-100 p-8 shadow-sm"
                  >
                    <h3 className="font-black text-lg mb-6 flex items-center gap-2">
                       <span className="w-2 h-5 bg-orange-400 rounded-full"></span> Lapor Masalah
                    </h3>
                    <form onSubmit={submitReport} className="space-y-4">
                      <div className="space-y-1">
                        <label className="text-[10px] font-bold uppercase text-slate-400 tracking-widest px-1">Kategori</label>
                        <select 
                          value={reportForm.category}
                          onChange={(e) => setReportForm({ ...reportForm, category: e.target.value as ReportCategory })}
                          className="w-full bg-slate-50 border border-slate-100 rounded-xl px-4 py-3 focus:ring-2 focus:ring-indigo-500 outline-none transition-all text-sm font-medium"
                        >
                          <option value={ReportCategory.DAMAGE}>Laporan Kerusakan</option>
                          <option value={ReportCategory.COMPLAINT}>Laporan Komplain</option>
                          <option value={ReportCategory.SLOW}>Lemot</option>
                        </select>
                      </div>
                      <div className="space-y-1">
                        <label className="text-[10px] font-bold uppercase text-slate-400 tracking-widest px-1">Deskripsi</label>
                        <textarea 
                          required
                          value={reportForm.description}
                          onChange={(e) => setReportForm({ ...reportForm, description: e.target.value })}
                          className="w-full bg-slate-50 border border-slate-100 rounded-xl px-4 py-3 min-h-[100px] focus:ring-2 focus:ring-indigo-500 outline-none transition-all text-sm"
                          placeholder="Jelaskan kendala Anda..."
                        />
                      </div>
                      <button className="w-full bg-slate-900 text-white font-black py-4 rounded-xl text-xs uppercase tracking-widest hover:bg-black transition-all shadow-lg shadow-slate-200">
                        Kirim Laporan
                      </button>
                    </form>
                  </motion.div>

                  {/* Riwayat */}
                  <div className="bg-white rounded-[32px] border border-slate-100 p-8 shadow-sm">
                    <h3 className="font-black text-lg mb-6 flex items-center gap-2">
                       <span className="w-2 h-5 bg-indigo-500 rounded-full"></span> Riwayat Aktivitas
                    </h3>
                    <div className="space-y-4 max-h-[300px] overflow-y-auto pr-2 custom-scrollbar">
                      {reports.filter(r => r.userId === currentUser?.id).map((r) => (
                        <div key={r.id} className="p-4 bg-slate-50 rounded-2xl border border-slate-100 flex flex-col gap-2">
                          <div className="flex justify-between items-start">
                            <span className="text-[10px] font-black uppercase text-indigo-600">{r.category}</span>
                            <StatusBadge status={r.status} />
                          </div>
                          <p className="text-xs text-slate-600 leading-relaxed italic">"{r.description}"</p>
                          <p className="text-[9px] text-slate-400 font-mono tracking-tighter">{format(new Date(r.createdAt), "dd MMM yyyy HH:mm")}</p>
                        </div>
                      ))}
                      {payments.filter(p => p.userId === currentUser?.id).map((p) => (
                        <div key={p.id} className="p-4 bg-emerald-50/30 rounded-2xl border border-emerald-100/50 flex flex-col gap-2">
                          <div className="flex justify-between items-start">
                            <span className="text-[10px] font-black uppercase text-emerald-600">Pembayaran DANA</span>
                            <StatusBadge status={p.status} />
                          </div>
                          <p className="text-sm font-black text-slate-800">Rp {p.amount.toLocaleString()}</p>
                          <p className="text-[9px] text-slate-400 font-mono tracking-tighter">{format(new Date(p.createdAt), "dd MMM yyyy HH:mm")}</p>
                        </div>
                      ))}
                      {reports.length === 0 && payments.length === 0 && (
                        <div className="py-12 text-center text-slate-300 italic text-sm">Tidak ada riwayat.</div>
                      )}
                    </div>
                  </div>
                </div>
              </div>

              {/* Sidebar Info/Status */}
              <div className="col-span-1 space-y-6">
                <div className="bg-emerald-500 rounded-3xl p-6 text-white shadow-lg shadow-emerald-200">
                  <h4 className="font-black text-lg mb-2 uppercase tracking-tight">Koneksi Fiber</h4>
                  <div className="flex items-center gap-3 bg-white/20 p-3 rounded-2xl border border-white/10">
                    <div className="w-10 h-10 bg-white/20 rounded-xl grid place-items-center">
                      <Zap size={20} />
                    </div>
                    <div>
                      <p className="text-xs font-bold uppercase tracking-widest opacity-80 leading-none mb-1">Status Link</p>
                      <p className="text-sm font-black">TERHUBUNG</p>
                    </div>
                  </div>
                </div>

                <div className="bg-white rounded-3xl p-8 border border-slate-100 shadow-sm">
                  <h4 className="font-black text-base mb-4 flex items-center gap-2">
                    <AlertTriangle size={18} className="text-amber-500" /> Pengumuman
                  </h4>
                  <div className="space-y-4">
                    <div className="pb-4 border-b border-slate-50 last:border-0">
                      <p className="text-xs font-bold text-slate-800 mb-1">Maintenance Area A</p>
                      <p className="text-[10px] text-slate-500 leading-relaxed">Akan ada pemeliharaan rutin pada 12 Mei 2024 pukul 01:00-04:00 WITA.</p>
                    </div>
                    <div className="pb-4 border-b border-slate-50 last:border-0">
                      <p className="text-xs font-bold text-slate-800 mb-1">Promo Upgrade 1:1</p>
                      <p className="text-[10px] text-slate-500 leading-relaxed">Nikmati kecepatan upload sama dengan download hanya dengan tambah Rp 50.000.</p>
                    </div>
                  </div>
                </div>
              </div>
            </div>
          ) : (
            <div className="space-y-8 animate-in fade-in duration-500 pb-20">
               <div className="grid grid-cols-1 md:grid-cols-2 gap-8">
                 {/* Reports Admin */}
                <div className="bg-white rounded-[32px] border border-slate-100 overflow-hidden shadow-sm flex flex-col">
                  <div className="p-6 bg-slate-50/50 border-b border-slate-100 flex justify-between items-center">
                    <h3 className="font-black text-lg flex items-center gap-2"><AlertTriangle size={20} className="text-amber-500" /> Antrian Laporan</h3>
                  </div>
                  <div className="divide-y divide-slate-50 overflow-y-auto custom-scrollbar flex-1">
                    {reports.map((r) => (
                      <div key={r.id} className="p-6 hover:bg-slate-50 transition-colors group">
                        <div className="flex justify-between items-start mb-3">
                          <div>
                            <span className="text-[10px] font-black uppercase text-slate-400 font-mono tracking-tighter">User: {r.userName}</span>
                            <h4 className="font-black text-slate-800 uppercase tracking-tight">{r.category}</h4>
                          </div>
                          <StatusBadge status={r.status} />
                        </div>
                        <div className="p-4 bg-red-50/30 border border-red-100/50 rounded-2xl mb-4 italic text-sm text-red-800">
                          "{r.description}"
                        </div>
                        <div className="flex justify-between items-center">
                          <span className="text-[10px] text-slate-400 font-mono italic">{format(new Date(r.createdAt), "PPP p")}</span>
                          <button className="text-[10px] font-black uppercase tracking-widest text-indigo-600 hover:bg-indigo-50 px-3 py-1.5 rounded-lg transition-colors border border-indigo-100">Resolve Now</button>
                        </div>
                      </div>
                    ))}
                    {reports.length === 0 && (
                      <div className="p-20 text-center text-slate-300 italic text-sm">Semua sistem normal.</div>
                    )}
                  </div>
                </div>

                {/* Payments Admin */}
                <div className="bg-white rounded-[32px] border border-slate-100 overflow-hidden shadow-sm flex flex-col">
                  <div className="p-6 bg-slate-50/50 border-b border-slate-100 flex justify-between items-center">
                    <h3 className="font-black text-lg flex items-center gap-2"><CreditCard size={20} className="text-indigo-500" /> Verifikasi Pembayaran</h3>
                  </div>
                  <div className="divide-y divide-slate-50 overflow-y-auto custom-scrollbar flex-1">
                    {payments.map((p) => (
                      <div key={p.id} className="p-6 hover:bg-slate-50 transition-colors">
                        <div className="flex justify-between items-center">
                          <div className="space-y-1">
                            <p className="text-[10px] font-bold text-slate-400 font-mono tracking-widest uppercase">TXID-{p.id.slice(0,8)}</p>
                            <h4 className="font-black text-xl text-slate-900 tracking-tighter">Rp {p.amount.toLocaleString()}</h4>
                            <div className="flex items-center gap-3 text-[10px] font-bold text-slate-500 uppercase">
                              <span className="bg-slate-100 px-2 py-0.5 rounded">Unit: {p.unitCode}</span>
                              <span className="bg-indigo-50 text-indigo-600 px-2 py-0.5 rounded">DANA: {p.danaNumber}...</span>
                            </div>
                          </div>
                          <div className="flex flex-col items-end gap-3">
                            <StatusBadge status={p.status} />
                            {p.status === PaymentStatus.WAITING && (
                              <button className="p-3 bg-slate-900 text-white rounded-xl hover:bg-black transition-all shadow-lg shadow-slate-200">
                                <CheckCircle2 size={18} />
                              </button>
                            )}
                          </div>
                        </div>
                        <p className="text-[9px] text-slate-400 font-mono mt-4 italic text-right">{format(new Date(p.createdAt), "PPP p")}</p>
                      </div>
                    ))}
                    {payments.length === 0 && (
                      <div className="p-20 text-center text-slate-300 italic text-sm">Belum ada aktivitas pembayaran.</div>
                    )}
                  </div>
                </div>
               </div>

               {/* Stats Tables Area */}
               <div className="bg-white rounded-[32px] border border-slate-100 shadow-sm overflow-hidden">
                  <div className="p-8 border-b border-slate-50 flex justify-between items-center">
                    <div>
                      <h3 className="font-black text-xl tracking-tight uppercase">Manajemen Pelanggan</h3>
                      <p className="text-xs text-slate-500">Monitor seluruh unit dan paket aktif</p>
                      <div className="mt-4 flex gap-6 items-end">
                        <div className="flex flex-col">
                          <span className="text-[10px] font-black text-slate-400 uppercase tracking-widest">Total User</span>
                          <span className="text-lg font-black font-mono">{users.length}</span>
                        </div>
                        <div className="flex flex-col">
                          <span className="text-[10px] font-black text-indigo-400 uppercase tracking-widest">Total Uang Masuk/Tagihan</span>
                          <span className="text-lg font-black font-mono text-indigo-600">Rp {users.reduce((acc, curr) => acc + (curr.balance || 0), 0).toLocaleString()}</span>
                        </div>
                        <div className="flex-1 max-w-xs ml-4">
                          <input 
                            type="text"
                            placeholder="Cari nama atau PPPOE..."
                            value={searchTerm}
                            onChange={(e) => setSearchTerm(e.target.value)}
                            className="w-full bg-slate-50 border border-slate-100 rounded-xl px-4 py-2 text-sm font-medium focus:outline-none focus:ring-2 focus:ring-indigo-500/20 transition-all"
                          />
                        </div>
                      </div>
                    </div>
                    <div className="flex gap-4">
                      <button 
                        onClick={clearAllData}
                        className="bg-red-50 text-red-600 border border-red-100 px-4 py-3 rounded-2xl font-black text-[10px] uppercase tracking-widest hover:bg-red-100 transition-all"
                      >
                        Hapus Semua Data
                      </button>
                      <input 
                        type="file" 
                        ref={fileInputRef} 
                        onChange={handleExcelImport} 
                        accept=".xlsx, .xls" 
                        className="hidden" 
                      />
                      <button 
                        onClick={downloadTemplate}
                        className="bg-white border border-slate-200 text-indigo-600 px-4 py-3 rounded-2xl font-black text-[10px] uppercase tracking-widest hover:bg-slate-50 transition-all flex items-center gap-2"
                        title="Download Format Excel"
                      >
                        <FileDown size={14} /> Template
                      </button>
                      <button 
                        onClick={() => fileInputRef.current?.click()}
                        className="bg-white border border-slate-200 text-slate-700 px-6 py-3 rounded-2xl font-black text-xs uppercase tracking-widest hover:bg-slate-50 transition-all flex items-center gap-2 shadow-sm"
                      >
                        <Users size={16} /> Import Excel
                      </button>
                      <button 
                        onClick={() => setShowAddUserModal(true)}
                        className="bg-indigo-600 hover:bg-indigo-700 text-white px-6 py-3 rounded-2xl font-black text-xs uppercase tracking-widest shadow-lg shadow-indigo-100 transition-all transition-transform active:scale-95 flex items-center gap-2"
                      >
                        <Users size={16} /> Tambah User
                      </button>
                    </div>
                  </div>
                  <div className="overflow-x-auto">
                    <table className="w-full text-left whitespace-nowrap">
                      <thead className="bg-slate-50/50 text-[10px] uppercase text-slate-400 font-bold tracking-[0.2em]">
                        <tr>
                          <th className="px-6 py-4">No</th>
                          <th className="px-6 py-4">Nama</th>
                          <th className="px-6 py-4">Pemasangan</th>
                          <th className="px-6 py-4">Janji</th>
                          <th className="px-6 py-4">CASH</th>
                          <th className="px-6 py-4">TF</th>
                          <th className="px-6 py-4">Harga</th>
                          <th className="px-6 py-4">Total</th>
                          <th className="px-6 py-4">Telpon/WA</th>
                          <th className="px-6 py-4">Screet PPPOE</th>
                          <th className="px-6 py-4 text-right">Aksi</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-50">
                        {users.filter(u => 
                          u.name.toLowerCase().includes(searchTerm.toLowerCase()) || 
                          u.unitCode.toLowerCase().includes(searchTerm.toLowerCase())
                        ).map((u, idx) => (
                          <tr key={u.id} className="hover:bg-slate-50/50 transition-colors group">
                            <td className="px-6 py-4 text-[10px] font-mono text-slate-400">{idx + 1}</td>
                            <td className="px-6 py-4">
                              <p className="font-black text-slate-800 leading-tight text-sm uppercase tracking-tight">{u.name}</p>
                            </td>
                            <td className="px-6 py-4 text-xs font-medium text-slate-600 font-mono tracking-tighter">{u.installDate}</td>
                            <td className="px-6 py-4 text-[11px] text-slate-500 italic">{u.paymentPromise || "-"}</td>
                            <td className="px-6 py-4 text-[11px] text-slate-500 font-mono">{u.paymentCash || "-"}</td>
                            <td className="px-6 py-4 text-[11px] text-orange-600 font-black font-mono">{u.paymentTf || "-"}</td>
                            <td className="px-6 py-4 text-xs font-bold text-slate-600 font-mono">Rp {(u.price || u.balance || 0).toLocaleString()}</td>
                            <td className="px-6 py-4 text-xs font-black text-indigo-600 font-mono">Rp {(u.balance || 0).toLocaleString()}</td>
                            <td className="px-6 py-4 text-[10px] text-indigo-500 font-bold font-mono">{u.phone}</td>
                            <td className="px-6 py-4 text-[10px] text-slate-500 font-mono uppercase font-bold">{u.unitCode}</td>
                            <td className="px-6 py-4 text-right">
                              <div className="flex justify-end gap-3">
                                <button 
                                  onClick={() => {
                                    setEditingUser(u);
                                    setShowEditModal(true);
                                  }}
                                  className="flex items-center gap-1 text-indigo-600 font-black text-[10px] uppercase tracking-widest hover:underline bg-indigo-50/50 px-2 py-1 rounded-md transition-colors"
                                >
                                  <Edit2 size={10} /> Edit
                                </button>
                                <button 
                                  onClick={() => deleteUser(u.id)}
                                  className="flex items-center gap-1 text-red-500 font-black text-[10px] uppercase tracking-widest hover:underline bg-red-50/50 px-2 py-1 rounded-md transition-colors"
                                >
                                  <Trash2 size={10} /> Hapus
                                </button>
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
        </div>
      </main>

      {/* Payment Modal */}
      <AnimatePresence>
        {showPayModal && (
          <div className="fixed inset-0 z-[60] grid place-items-center p-4">
            <motion.div 
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              onClick={() => setShowPayModal(false)}
              className="absolute inset-0 bg-slate-900/60 backdrop-blur-md"
            />
            <motion.div 
              initial={{ opacity: 0, scale: 0.95, y: 20 }}
              animate={{ opacity: 1, scale: 1, y: 0 }}
              exit={{ opacity: 0, scale: 0.95, y: 20 }}
              className="bg-white w-full max-w-md rounded-[40px] p-10 relative shadow-2xl overflow-hidden border border-slate-100"
              onClick={(e) => e.stopPropagation()}
            >
              <div className="absolute top-0 right-0 w-40 h-40 bg-orange-400/10 rounded-full blur-3xl -mr-20 -mt-20 opacity-50" />
              <div className="absolute bottom-0 left-0 w-40 h-40 bg-indigo-400/10 rounded-full blur-3xl -ml-20 -mb-20 opacity-50" />
              
              <div className="flex justify-between items-start mb-8 relative z-10">
                <div className="p-5 bg-slate-900 rounded-2xl text-white shadow-xl shadow-slate-200">
                  <CreditCard size={32} />
                </div>
                <button onClick={() => setShowPayModal(false)} className="p-2 hover:bg-slate-100 rounded-full transition-colors text-slate-400 hover:text-slate-900">
                  <X size={20} />
                </button>
              </div>

              <h3 className="text-3xl font-black mb-2 tracking-tight text-slate-900">Pembayaran DANA</h3>
              <p className="text-slate-500 text-sm mb-8 leading-relaxed">Selesaikan pembayaran Anda menggunakan aplikasi DANA atau dompet digital lainnya.</p>

              <div className="bg-slate-900 rounded-3xl p-8 space-y-6 shadow-xl relative overflow-hidden group">
                <div className="absolute -right-4 -top-4 w-24 h-24 bg-indigo-700/50 rounded-full blur-2xl transition-transform group-hover:scale-110" />
                
                <div className="space-y-1 text-center relative z-10">
                  <p className="text-[10px] uppercase font-black text-indigo-300 tracking-[0.2em] mb-2 px-1">Nomor Tujuan DANA</p>
                  <p className="text-2xl font-mono font-bold tracking-[0.1em] text-white">08123456789<span className="text-orange-400 underline underline-offset-4 decoration-4">{currentUser?.unitCode}</span></p>
                </div>
                
                <div className="h-px bg-white/10 w-full" />
                
                <div className="flex justify-between items-center text-sm relative z-10">
                  <span className="text-indigo-200 font-bold uppercase tracking-widest text-[10px]">Tagihan Anda</span>
                  <span className="font-black text-xl text-white tracking-tighter">Rp {currentUser?.balance.toLocaleString()}</span>
                </div>
              </div>

              <div className="mt-8 space-y-4">
                <div className="flex gap-4 p-3 bg-slate-50 rounded-2xl">
                   <div className="w-8 h-8 bg-white rounded-xl shadow-sm grid place-items-center font-black text-indigo-600 text-[10px]">1</div>
                   <p className="text-xs text-slate-600 font-bold leading-snug">Kirim ke nomor DANA di atas melalui aplikasi e-wallet Anda.</p>
                </div>
                <div className="flex gap-4 p-3 bg-orange-50/50 rounded-2xl">
                   <div className="w-8 h-8 bg-white rounded-xl shadow-sm grid place-items-center font-black text-orange-600 text-[10px]">2</div>
                   <p className="text-xs text-orange-800 font-bold leading-snug px-1">Pastikan nominal transfer <span className="underline decoration-2">tepat</span> dan masukkan Kode Unit di akhir nomor.</p>
                </div>
              </div>

              <button 
                onClick={handlePayment}
                className="w-full mt-10 bg-indigo-600 text-white py-5 rounded-[24px] font-black text-xs uppercase tracking-widest hover:bg-indigo-700 transition-all shadow-xl shadow-indigo-100 flex items-center justify-center gap-3 active:scale-[0.98]"
              >
                KONFIRMASI PEMBAYARAN
                <MessageSquare size={16} />
              </button>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Edit User Modal */}
      <AnimatePresence>
        {showEditModal && editingUser && (
          <div className="fixed inset-0 z-[60] grid place-items-center p-4">
            <motion.div 
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              onClick={() => setShowEditModal(false)}
              className="absolute inset-0 bg-slate-900/60 backdrop-blur-md"
            />
            <motion.div 
              initial={{ opacity: 0, scale: 0.95, y: 20 }}
              animate={{ opacity: 1, scale: 1, y: 0 }}
              exit={{ opacity: 0, scale: 0.95, y: 20 }}
              className="bg-white w-full max-w-2xl rounded-[40px] p-10 relative shadow-2xl overflow-hidden border border-slate-100"
              onClick={(e) => e.stopPropagation()}
            >
              <div className="flex justify-between items-start mb-8">
                <div>
                  <h3 className="text-3xl font-black tracking-tight text-slate-900">Edit Pelanggan</h3>
                  <p className="text-slate-500 text-sm">Update informasi data pelanggan</p>
                </div>
                <button onClick={() => setShowEditModal(false)} className="p-2 hover:bg-slate-100 rounded-full transition-colors">
                  <X size={20} />
                </button>
              </div>

              <form onSubmit={handleEditUser} className="grid grid-cols-1 md:grid-cols-2 gap-6">
                <div className="space-y-4">
                  <div className="space-y-1">
                    <label className="text-[10px] font-bold uppercase text-slate-400 tracking-widest px-1">Nama Lengkap</label>
                    <input 
                      required
                      type="text"
                      value={editingUser.name}
                      onChange={(e) => setEditingUser({ ...editingUser, name: e.target.value })}
                      className="w-full bg-slate-50 border border-slate-100 rounded-xl px-4 py-3 text-sm focus:ring-2 focus:ring-indigo-500 outline-none"
                    />
                  </div>
                  <div className="space-y-1">
                    <label className="text-[10px] font-bold uppercase text-slate-400 tracking-widest px-1">Alamat</label>
                    <input 
                      required
                      type="text"
                      value={editingUser.address}
                      onChange={(e) => setEditingUser({ ...editingUser, address: e.target.value })}
                      className="w-full bg-slate-50 border border-slate-100 rounded-xl px-4 py-3 text-sm focus:ring-2 focus:ring-indigo-500 outline-none"
                    />
                  </div>
                  <div className="space-y-1">
                    <label className="text-[10px] font-bold uppercase text-slate-400 tracking-widest px-1">Nomor Telpon/WA</label>
                    <input 
                      required
                      type="text"
                      value={editingUser.phone}
                      onChange={(e) => setEditingUser({ ...editingUser, phone: e.target.value })}
                      className="w-full bg-slate-50 border border-slate-100 rounded-xl px-4 py-3 text-sm focus:ring-2 focus:ring-indigo-500 outline-none"
                    />
                  </div>
                  <div className="space-y-1">
                    <label className="text-[10px] font-bold uppercase text-slate-400 tracking-widest px-1">SCREET PPPOE / Unit Code</label>
                    <input 
                      required
                      type="text"
                      value={editingUser.unitCode}
                      onChange={(e) => setEditingUser({ ...editingUser, unitCode: e.target.value })}
                      className="w-full bg-slate-50 border border-slate-100 rounded-xl px-4 py-3 text-sm font-bold focus:ring-2 focus:ring-indigo-500 outline-none"
                    />
                  </div>
                </div>

                <div className="space-y-4">
                  <div className="grid grid-cols-2 gap-4">
                    <div className="space-y-1">
                      <label className="text-[10px] font-bold uppercase text-slate-400 tracking-widest px-1">Jatuh Tempo</label>
                      <input 
                        required
                        type="text"
                        value={editingUser.dueDate}
                        onChange={(e) => setEditingUser({ ...editingUser, dueDate: e.target.value })}
                        className="w-full bg-slate-50 border border-slate-100 rounded-xl px-4 py-3 text-sm font-mono focus:ring-2 focus:ring-indigo-500 outline-none"
                      />
                    </div>
                    <div className="space-y-1">
                      <label className="text-[10px] font-bold uppercase text-slate-400 tracking-widest px-1">Tggl Pasang</label>
                      <input 
                        required
                        type="text"
                        value={editingUser.installDate}
                        onChange={(e) => setEditingUser({ ...editingUser, installDate: e.target.value })}
                        className="w-full bg-slate-50 border border-slate-100 rounded-xl px-4 py-3 text-sm font-mono focus:ring-2 focus:ring-indigo-500 outline-none"
                      />
                    </div>
                  </div>
                  <div className="space-y-1">
                    <label className="text-[10px] font-bold uppercase text-slate-400 tracking-widest px-1">Paket Kecepatan</label>
                    <select 
                      value={editingUser.packageType}
                      onChange={(e) => setEditingUser({ ...editingUser, packageType: e.target.value as PackageType })}
                      className="w-full bg-slate-50 border border-slate-100 rounded-xl px-4 py-3 text-sm font-bold focus:ring-2 focus:ring-indigo-500 outline-none"
                    >
                      <option value={PackageType.PK_150}>150 Mbps</option>
                      <option value={PackageType.PK_300}>300 Mbps</option>
                    </select>
                  </div>
                  <div className="grid grid-cols-2 gap-4">
                    <div className="space-y-1">
                      <label className="text-[10px] font-bold uppercase text-slate-400 tracking-widest px-1">Harga Layanan</label>
                      <input 
                        required
                        type="number"
                        value={editingUser.price}
                        onChange={(e) => setEditingUser({ ...editingUser, price: Number(e.target.value) })}
                        className="w-full bg-slate-50 border border-slate-100 rounded-xl px-4 py-3 text-sm font-black focus:ring-2 focus:ring-indigo-500 outline-none"
                      />
                    </div>
                    <div className="space-y-1">
                      <label className="text-[10px] font-bold uppercase text-slate-400 tracking-widest px-1">Tagihan/Balance</label>
                      <input 
                        required
                        type="number"
                        value={editingUser.balance}
                        onChange={(e) => setEditingUser({ ...editingUser, balance: Number(e.target.value) })}
                        className="w-full bg-slate-50 border border-slate-100 rounded-xl px-4 py-3 text-sm font-black focus:ring-2 focus:ring-indigo-500 outline-none"
                      />
                    </div>
                  </div>
                </div>

                <div className="col-span-full pt-4">
                  <button className="w-full bg-indigo-600 text-white font-black py-4 rounded-2xl text-sm uppercase tracking-[0.2em] hover:bg-indigo-700 transition-all shadow-xl shadow-indigo-100 active:scale-[0.98]">
                    Simpan Perubahan
                  </button>
                </div>
              </form>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Add User Modal */}
      <AnimatePresence>
        {showAddUserModal && (
          <div className="fixed inset-0 z-[60] grid place-items-center p-4">
            <motion.div 
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              onClick={() => setShowAddUserModal(false)}
              className="absolute inset-0 bg-slate-900/60 backdrop-blur-md"
            />
            <motion.div 
              initial={{ opacity: 0, scale: 0.95, y: 20 }}
              animate={{ opacity: 1, scale: 1, y: 0 }}
              exit={{ opacity: 0, scale: 0.95, y: 20 }}
              className="bg-white w-full max-w-2xl rounded-[40px] p-10 relative shadow-2xl overflow-hidden border border-slate-100"
              onClick={(e) => e.stopPropagation()}
            >
              <div className="flex justify-between items-start mb-8">
                <div>
                  <h3 className="text-3xl font-black tracking-tight text-slate-900">Tambah Pelanggan Baru</h3>
                  <p className="text-slate-500 text-sm">Input data manual untuk registrasi unit baru</p>
                </div>
                <button onClick={() => setShowAddUserModal(false)} className="p-2 hover:bg-slate-100 rounded-full transition-colors">
                  <X size={20} />
                </button>
              </div>

              <form onSubmit={handleAddUser} className="grid grid-cols-1 md:grid-cols-2 gap-6">
                <div className="space-y-4">
                  <div className="space-y-1">
                    <label className="text-[10px] font-bold uppercase text-slate-400 tracking-widest px-1">Nama Lengkap</label>
                    <input 
                      required
                      type="text"
                      value={newUserForm.name}
                      onChange={(e) => setNewUserForm({ ...newUserForm, name: e.target.value })}
                      className="w-full bg-slate-50 border border-slate-100 rounded-xl px-4 py-3 text-sm focus:ring-2 focus:ring-indigo-500 outline-none"
                      placeholder="Contoh: Budi Santoso"
                    />
                  </div>
                  <div className="space-y-1">
                    <label className="text-[10px] font-bold uppercase text-slate-400 tracking-widest px-1">Alamat</label>
                    <input 
                      required
                      type="text"
                      value={newUserForm.address}
                      onChange={(e) => setNewUserForm({ ...newUserForm, address: e.target.value })}
                      className="w-full bg-slate-50 border border-slate-100 rounded-xl px-4 py-3 text-sm focus:ring-2 focus:ring-indigo-500 outline-none"
                      placeholder="Jl. Merdeka No. 10"
                    />
                  </div>
                  <div className="space-y-1">
                    <label className="text-[10px] font-bold uppercase text-slate-400 tracking-widest px-1">Nomor Telpon/WA</label>
                    <input 
                      required
                      type="text"
                      value={newUserForm.phone}
                      onChange={(e) => setNewUserForm({ ...newUserForm, phone: e.target.value })}
                      className="w-full bg-slate-50 border border-slate-100 rounded-xl px-4 py-3 text-sm focus:ring-2 focus:ring-indigo-500 outline-none"
                      placeholder="0812xxxx"
                    />
                  </div>
                  <div className="space-y-1">
                    <label className="text-[10px] font-bold uppercase text-slate-400 tracking-widest px-1">SCREET PPPOE / Unit Code</label>
                    <input 
                      required
                      type="text"
                      value={newUserForm.unitCode}
                      onChange={(e) => setNewUserForm({ ...newUserForm, unitCode: e.target.value })}
                      className="w-full bg-slate-50 border border-slate-100 rounded-xl px-4 py-3 text-sm font-bold focus:ring-2 focus:ring-indigo-500 outline-none"
                      placeholder="Contoh: 01budisantoso"
                    />
                  </div>
                </div>

                <div className="space-y-4">
                  <div className="grid grid-cols-2 gap-4">
                    <div className="space-y-1">
                      <label className="text-[10px] font-bold uppercase text-slate-400 tracking-widest px-1">Jatuh Tempo</label>
                      <input 
                        required
                        type="text"
                        value={newUserForm.dueDate}
                        onChange={(e) => setNewUserForm({ ...newUserForm, dueDate: e.target.value })}
                        className="w-full bg-slate-50 border border-slate-100 rounded-xl px-4 py-3 text-sm font-mono focus:ring-2 focus:ring-indigo-500 outline-none"
                        placeholder="dd/mm/yyyy"
                      />
                    </div>
                    <div className="space-y-1">
                      <label className="text-[10px] font-bold uppercase text-slate-400 tracking-widest px-1">Tggl Pasang</label>
                      <input 
                        required
                        type="text"
                        value={newUserForm.installDate}
                        onChange={(e) => setNewUserForm({ ...newUserForm, installDate: e.target.value })}
                        className="w-full bg-slate-50 border border-slate-100 rounded-xl px-4 py-3 text-sm font-mono focus:ring-2 focus:ring-indigo-500 outline-none"
                        placeholder="dd/mm/yyyy"
                      />
                    </div>
                  </div>
                  <div className="space-y-1">
                    <label className="text-[10px] font-bold uppercase text-slate-400 tracking-widest px-1">Paket Kecepatan</label>
                    <select 
                      value={newUserForm.packageType}
                      onChange={(e) => setNewUserForm({ ...newUserForm, packageType: e.target.value as PackageType })}
                      className="w-full bg-slate-50 border border-slate-100 rounded-xl px-4 py-3 text-sm font-bold focus:ring-2 focus:ring-indigo-500 outline-none"
                    >
                      <option value={PackageType.PK_150}>150 Mbps</option>
                      <option value={PackageType.PK_300}>300 Mbps</option>
                    </select>
                  </div>
                  <div className="grid grid-cols-2 gap-4">
                    <div className="space-y-1">
                      <label className="text-[10px] font-bold uppercase text-slate-400 tracking-widest px-1">Harga Layanan</label>
                      <input 
                        required
                        type="number"
                        value={newUserForm.price}
                        onChange={(e) => setNewUserForm({ ...newUserForm, price: e.target.value })}
                        className="w-full bg-slate-50 border border-slate-100 rounded-xl px-4 py-3 text-sm font-black focus:ring-2 focus:ring-indigo-500 outline-none"
                      />
                    </div>
                    <div className="space-y-1">
                      <label className="text-[10px] font-bold uppercase text-slate-400 tracking-widest px-1">Tagihan Awal</label>
                      <input 
                        required
                        type="number"
                        value={newUserForm.balance}
                        onChange={(e) => setNewUserForm({ ...newUserForm, balance: e.target.value })}
                        className="w-full bg-slate-50 border border-slate-100 rounded-xl px-4 py-3 text-sm font-black focus:ring-2 focus:ring-indigo-500 outline-none"
                      />
                    </div>
                  </div>
                </div>

                <div className="col-span-full pt-4">
                  <button className="w-full bg-indigo-600 text-white font-black py-4 rounded-2xl text-sm uppercase tracking-[0.2em] hover:bg-indigo-700 transition-all shadow-xl shadow-indigo-100 active:scale-[0.98]">
                    Simpan Pelanggan
                  </button>
                </div>
              </form>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Admin PIN Modal */}
      <AnimatePresence>
        {showPinModal && (
          <div className="fixed inset-0 z-[100] grid place-items-center p-4">
            <motion.div 
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              onClick={() => setShowPinModal(false)}
              className="absolute inset-0 bg-slate-900/80 backdrop-blur-xl"
            />
            <motion.div 
              initial={{ opacity: 0, scale: 0.9, y: 20 }}
              animate={{ opacity: 1, scale: 1, y: 0 }}
              exit={{ opacity: 0, scale: 0.9, y: 20 }}
              className="bg-white w-full max-w-sm rounded-[40px] p-10 relative shadow-2xl overflow-hidden border border-slate-100 text-center"
              onClick={(e) => e.stopPropagation()}
            >
              <div className="w-20 h-20 bg-indigo-100 text-indigo-600 rounded-3xl mx-auto flex items-center justify-center mb-6 shadow-lg shadow-indigo-100">
                <ShieldAlert size={40} />
              </div>
              <h3 className="text-2xl font-black tracking-tight text-slate-900 mb-2">Akses Terbatas</h3>
              <p className="text-slate-500 text-sm mb-8">Silahkan masukkan PIN Admin untuk melanjutkan</p>
              
              <form onSubmit={handlePinSubmit} className="space-y-6">
                <input 
                  autoFocus
                  type="password"
                  value={pinInput}
                  onChange={(e) => setPinInput(e.target.value)}
                  placeholder="••••••"
                  className="w-full text-center text-4xl tracking-[0.5em] font-black bg-slate-50 border-2 border-slate-100 rounded-2xl p-4 focus:border-indigo-500 outline-none transition-all placeholder:text-slate-200"
                  maxLength={6}
                />
                <button className="w-full bg-indigo-600 text-white font-black py-4 rounded-2xl text-sm uppercase tracking-[0.2em] hover:bg-indigo-700 transition-all shadow-xl shadow-indigo-100">
                  Verifikasi PIN
                </button>
              </form>
            </motion.div>
          </div>
        )}
      </AnimatePresence>
    </div>
  );
}

