
import React, { useState, useRef, useEffect } from 'react';
import { WhatsAppData, MessageStatus, ExcelRow } from './types';
import { PhoneIcon, UploadIcon, SendIcon, CheckIcon, DownloadIcon } from './components/Icons';

declare const XLSX: any;

const STORAGE_KEY_DATA = 'wa_bulk_sender_data_v1';
const STORAGE_KEY_MSG = 'wa_bulk_sender_message_v1';
const DEFAULT_MESSAGE = "Selamat malam, permisi mau tanya tentang kosannya, untuk harga tahunan nya berapa ya dan fasilitas yang di sediakan ada apa saja ya?";

const App: React.FC = () => {
  // Initialize state from local storage or defaults
  const [data, setData] = useState<WhatsAppData[]>(() => {
    const saved = localStorage.getItem(STORAGE_KEY_DATA);
    return saved ? JSON.parse(saved) : [];
  });
  
  const [message, setMessage] = useState(() => {
    const saved = localStorage.getItem(STORAGE_KEY_MSG);
    return saved !== null ? saved : DEFAULT_MESSAGE;
  });

  const [isProcessing, setIsProcessing] = useState(false);
  const [currentIndex, setCurrentIndex] = useState<number | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);

  // Sync state to local storage
  useEffect(() => {
    localStorage.setItem(STORAGE_KEY_DATA, JSON.stringify(data));
  }, [data]);

  useEffect(() => {
    localStorage.setItem(STORAGE_KEY_MSG, message);
  }, [message]);

  // Format phone number to 62... format
  const formatPhone = (phone: string): string => {
    let cleaned = phone.replace(/\D/g, '');
    if (cleaned.startsWith('0')) {
      cleaned = '62' + cleaned.substring(1);
    } else if (cleaned.startsWith('8')) {
      cleaned = '62' + cleaned;
    }
    return cleaned;
  };

  // Generate WA link
  const generateWALink = (phone: string, msg: string): string => {
    const formattedPhone = formatPhone(phone);
    return `https://wa.me/${formattedPhone}?text=${encodeURIComponent(msg)}`;
  };

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (event) => {
      try {
        const bstr = event.target?.result;
        const workbook = XLSX.read(bstr, { type: 'binary' });
        const sheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheetName];
        const json = XLSX.utils.sheet_to_json(worksheet) as ExcelRow[];

        const formattedData: WhatsAppData[] = json
          .map((row, index) => {
            const phoneStr = String(row["nomor_telepon"] || '').trim();
            const namaKos = String(row["nama_kos"] || 'N/A').trim();
            const excelId = String(row["id"] || index + 1).trim();
            
            if (!phoneStr) return null;
            
            return {
              id: `row-${index}-${Date.now()}`,
              excelId,
              namaKos,
              phone: phoneStr,
              link: generateWALink(phoneStr, message),
              status: MessageStatus.IDLE
            };
          })
          .filter((item): item is WhatsAppData => item !== null);

        setData(formattedData);
        setCurrentIndex(null);
        if (fileInputRef.current) fileInputRef.current.value = '';
      } catch (error) {
        console.error("Error parsing excel:", error);
        alert("Gagal membaca file Excel. Pastikan terdapat kolom: id, nama_kos, nomor_telepon.");
      }
    };
    reader.readAsBinaryString(file);
  };

  // Update all links if the message changes
  useEffect(() => {
    setData(prev => prev.map(item => ({
      ...item,
      link: generateWALink(item.phone, message)
    })));
  }, [message]);

  const updateStatus = (id: string, status: MessageStatus) => {
    setData(prev => prev.map(item => item.id === id ? { ...item, status } : item));
  };

  const handleStatusToggle = (id: string, currentStatus: MessageStatus) => {
    // Cycles through: Idle -> Sent -> Failed -> Idle
    const nextStatus = 
      currentStatus === MessageStatus.IDLE ? MessageStatus.SENT :
      currentStatus === MessageStatus.SENT ? MessageStatus.FAILED :
      MessageStatus.IDLE;
    updateStatus(id, nextStatus);
  };

  const sendSingleMessage = (item: WhatsAppData, index: number) => {
    updateStatus(item.id, MessageStatus.SENDING);
    setCurrentIndex(index);
    window.open(item.link, '_blank');
    setTimeout(() => {
      updateStatus(item.id, MessageStatus.SENT);
    }, 2000);
  };

  const startAutomatedSending = async () => {
    if (data.length === 0) return;
    setIsProcessing(true);

    for (let i = 0; i < data.length; i++) {
      if (data[i].status === MessageStatus.SENT) continue;
      
      setCurrentIndex(i);
      updateStatus(data[i].id, MessageStatus.SENDING);
      window.open(data[i].link, '_blank');
      
      // Delay to allow browser to handle multiple tabs and avoid spam detection
      await new Promise(resolve => setTimeout(resolve, 5000));
      updateStatus(data[i].id, MessageStatus.SENT);
    }

    setIsProcessing(false);
    setCurrentIndex(null);
  };

  const downloadTemplate = () => {
    const templateData = [
      { "id": "1", "nama_kos": "Kos Mawar", "nomor_telepon": "08123456789" },
      { "id": "2", "nama_kos": "Kos Melati", "nomor_telepon": "628987654321" }
    ];
    const ws = XLSX.utils.json_to_sheet(templateData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Template");
    XLSX.writeFile(wb, "Template_WA_Broadcast_Pro.xlsx");
  };

  const clearData = () => {
    if (window.confirm("Apakah Anda yakin ingin menghapus semua data? Ini juga akan menghapus data yang tersimpan di browser Anda.")) {
      setData([]);
      localStorage.removeItem(STORAGE_KEY_DATA);
    }
  };

  const stats = {
    total: data.length,
    sentCount: data.filter(d => d.status === MessageStatus.SENT).length,
    pending: data.filter(d => d.status === MessageStatus.IDLE).length
  };

  return (
    <div className="max-w-7xl mx-auto px-4 py-12 sm:px-6 lg:px-8">
      <header className="mb-12 text-center">
        <div className="flex justify-center mb-6">
          <div className="p-4 bg-emerald-500 rounded-3xl shadow-xl shadow-emerald-200 animate-in fade-in zoom-in duration-500">
            <PhoneIcon className="w-12 h-12 text-white" />
          </div>
        </div>
        <h1 className="text-4xl font-extrabold text-slate-900 tracking-tight mb-3 sm:text-5xl">WA Bulk Sender Pro</h1>
        <p className="text-slate-500 max-w-2xl mx-auto text-lg">
          Broadcast pesan ke daftar Kos dengan data lengkap menggunakan sistem otomatis yang cerdas dan efisien.
        </p>
      </header>

      <div className="grid grid-cols-1 xl:grid-cols-4 gap-8">
        <div className="xl:col-span-1 space-y-6">
          {/* Message Editor */}
          <section className="glass-morphism p-6 rounded-[2rem] shadow-sm border border-emerald-100 ring-1 ring-emerald-50/50">
            <h3 className="font-bold text-slate-800 mb-4 flex items-center gap-2">
              <span className="p-1.5 bg-emerald-100 rounded-lg"><SendIcon className="w-4 h-4 text-emerald-600" /></span>
              Pesan Broadcast
            </h3>
            <textarea
              value={message}
              onChange={(e) => setMessage(e.target.value)}
              className="w-full h-56 p-4 text-sm bg-white/50 border border-slate-200 rounded-2xl focus:ring-4 focus:ring-emerald-500/10 focus:border-emerald-500 outline-none transition-all resize-none font-medium text-slate-700 placeholder-slate-400"
              placeholder="Tulis pesan untuk kos di sini..."
            />
            <div className="mt-3 flex justify-between items-center px-1">
              <span className="text-[10px] text-emerald-600 font-bold uppercase tracking-widest bg-emerald-50 px-2 py-0.5 rounded">Auto-Saved Draft</span>
              <span className="text-xs font-medium text-slate-400">{message.length} chars</span>
            </div>
          </section>

          {/* Action Controls */}
          <section className="glass-morphism p-6 rounded-[2rem] shadow-sm space-y-4 border border-slate-100">
            <button 
              onClick={() => fileInputRef.current?.click()}
              className="w-full py-3.5 px-4 bg-slate-900 hover:bg-slate-800 text-white rounded-2xl font-semibold transition-all flex items-center justify-center gap-3 shadow-lg active:scale-95"
            >
              <UploadIcon className="w-5 h-5 text-emerald-400" /> Unggah Excel
            </button>
            <input 
              type="file" 
              ref={fileInputRef} 
              onChange={handleFileUpload} 
              accept=".xlsx, .xls" 
              className="hidden" 
            />

            <button 
              onClick={startAutomatedSending}
              disabled={isProcessing || data.length === 0}
              className={`w-full py-3.5 px-4 rounded-2xl font-bold transition-all flex items-center justify-center gap-3 active:scale-95 ${
                isProcessing || data.length === 0 
                ? 'bg-slate-100 text-slate-400 cursor-not-allowed border border-slate-200' 
                : 'bg-emerald-600 hover:bg-emerald-700 text-white shadow-xl shadow-emerald-100'
              }`}
            >
              <SendIcon className="w-5 h-5" /> {isProcessing ? 'Memproses...' : 'Kirim Semua'}
            </button>

            <div className="grid grid-cols-1 gap-2 pt-2">
               <button 
                onClick={downloadTemplate}
                className="w-full py-2.5 text-xs font-semibold text-slate-600 hover:text-emerald-600 hover:bg-emerald-50 rounded-xl transition-all flex items-center justify-center gap-2 border border-transparent hover:border-emerald-100"
              >
                <DownloadIcon className="w-4 h-4" /> Download Template
              </button>
              <button 
                onClick={clearData}
                disabled={data.length === 0}
                className="w-full py-2.5 text-xs font-semibold text-red-500 hover:text-red-600 hover:bg-red-50 rounded-xl transition-all flex items-center justify-center gap-2 disabled:opacity-30 disabled:pointer-events-none"
              >
                Hapus Semua Data
              </button>
            </div>
          </section>

          {/* Stats Display */}
          <section className="glass-morphism p-6 rounded-[2rem] shadow-sm border border-slate-100">
            <h3 className="font-bold text-slate-800 mb-5">Statistik Pengiriman</h3>
            <div className="space-y-4">
              <div className="flex justify-between items-center bg-slate-50/50 p-3 rounded-2xl">
                <span className="text-sm font-medium text-slate-500">Total Kontak</span>
                <span className="text-base font-bold text-slate-800">{stats.total}</span>
              </div>
              <div className="flex justify-between items-center bg-emerald-50/50 p-3 rounded-2xl">
                <span className="text-sm font-medium text-emerald-600">Berhasil Terkirim</span>
                <span className="text-base font-bold text-emerald-700">{stats.sentCount}</span>
              </div>
              <div className="px-1 pt-2">
                <div className="flex justify-between mb-2">
                   <span className="text-[10px] font-bold text-slate-400 uppercase tracking-widest">Progress Bar</span>
                   <span className="text-[10px] font-bold text-emerald-600">{Math.round(stats.total > 0 ? (stats.sentCount / stats.total) * 100 : 0)}%</span>
                </div>
                <div className="w-full bg-slate-100 h-3 rounded-full overflow-hidden shadow-inner border border-slate-200/50">
                  <div 
                    className="bg-emerald-500 h-full transition-all duration-700 ease-out" 
                    style={{ width: `${stats.total > 0 ? (stats.sentCount / stats.total) * 100 : 0}%` }}
                  />
                </div>
              </div>
            </div>
          </section>
        </div>

        <div className="xl:col-span-3">
          <div className="glass-morphism rounded-[2.5rem] shadow-xl overflow-hidden border border-slate-100 min-h-[700px] flex flex-col bg-white/60 backdrop-blur-md">
            {data.length === 0 ? (
              <div className="flex-1 flex flex-col items-center justify-center p-12 text-slate-400">
                <div className="bg-emerald-50/50 p-10 rounded-full mb-8 ring-1 ring-emerald-100/50 animate-pulse">
                   <PhoneIcon className="w-20 h-20 opacity-30 text-emerald-600" />
                </div>
                <h3 className="text-2xl font-bold text-slate-700">Database Belum Terisi</h3>
                <p className="text-slate-500 max-w-xs text-center mt-3 text-base leading-relaxed">Silakan unggah file Excel Anda dengan format kolom: <code className="bg-emerald-50 text-emerald-600 px-1.5 py-0.5 rounded font-bold">id</code>, <code className="bg-emerald-50 text-emerald-600 px-1.5 py-0.5 rounded font-bold">nama_kos</code>, dan <code className="bg-emerald-50 text-emerald-600 px-1.5 py-0.5 rounded font-bold">nomor_telepon</code>.</p>
              </div>
            ) : (
              <div className="overflow-x-auto flex-1 custom-scrollbar">
                <table className="w-full text-left border-separate border-spacing-0">
                  <thead className="sticky top-0 z-10">
                    <tr className="bg-slate-50/90 backdrop-blur-md border-b border-slate-200">
                      <th className="px-6 py-5 text-[11px] font-extrabold text-slate-400 uppercase tracking-widest w-20 text-center whitespace-nowrap">ID</th>
                      <th className="px-6 py-5 text-[11px] font-extrabold text-slate-400 uppercase tracking-widest whitespace-nowrap">Nama Properti Kos</th>
                      <th className="px-6 py-5 text-[11px] font-extrabold text-slate-400 uppercase tracking-widest whitespace-nowrap">Nomor Telepon</th>
                      <th className="px-6 py-5 text-[11px] font-extrabold text-slate-400 uppercase tracking-widest whitespace-nowrap">Status Pengiriman</th>
                      <th className="px-6 py-5 text-[11px] font-extrabold text-slate-400 uppercase tracking-widest text-right whitespace-nowrap">Aksi Cepat</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {data.map((item, index) => (
                      <tr key={item.id} className={`${currentIndex === index ? 'bg-emerald-50/60 ring-1 ring-inset ring-emerald-200/50' : 'hover:bg-slate-50/40'} transition-all duration-300 group`}>
                        <td className="px-6 py-5 text-xs text-slate-400 font-mono text-center whitespace-nowrap font-bold">{item.excelId}</td>
                        <td className="px-6 py-5 whitespace-nowrap">
                          <div className="text-sm font-bold text-slate-800 group-hover:text-emerald-700 transition-colors">{item.namaKos}</div>
                        </td>
                        <td className="px-6 py-5 whitespace-nowrap">
                          <div className="text-sm font-semibold text-slate-600 font-mono flex items-center gap-2">
                             <div className="w-1.5 h-1.5 rounded-full bg-slate-300"></div>
                             {item.phone}
                          </div>
                        </td>
                        <td className="px-6 py-5 whitespace-nowrap">
                          <button 
                            onClick={() => handleStatusToggle(item.id, item.status)}
                            className="focus:outline-none transition-transform active:scale-95"
                            title="Klik untuk ubah status manual"
                          >
                            {item.status === MessageStatus.IDLE && (
                              <span className="inline-flex items-center px-3 py-1 rounded-full text-[10px] font-extrabold bg-slate-100 text-slate-500 uppercase tracking-tight shadow-sm border border-slate-200/30">Menunggu</span>
                            )}
                            {item.status === MessageStatus.SENDING && (
                              <span className="inline-flex items-center px-3 py-1 rounded-full text-[10px] font-extrabold bg-amber-100 text-amber-700 uppercase tracking-tight animate-pulse shadow-sm border border-amber-200/50">Memproses...</span>
                            )}
                            {item.status === MessageStatus.SENT && (
                              <span className="inline-flex items-center px-3 py-1 rounded-full text-[10px] font-extrabold bg-emerald-100 text-emerald-700 uppercase tracking-tight shadow-sm border border-emerald-200/50">
                                <CheckIcon className="w-3.5 h-3.5 mr-1.5" /> Terkirim
                              </span>
                            )}
                            {item.status === MessageStatus.FAILED && (
                              <span className="inline-flex items-center px-3 py-1 rounded-full text-[10px] font-extrabold bg-red-100 text-red-700 uppercase tracking-tight shadow-sm border border-red-200/50">Gagal</span>
                            )}
                          </button>
                        </td>
                        <td className="px-6 py-5 text-right whitespace-nowrap">
                          <button 
                            onClick={() => sendSingleMessage(item, index)}
                            disabled={isProcessing}
                            className={`p-2.5 rounded-2xl transition-all active:scale-90 ${
                              item.status === MessageStatus.SENT 
                              ? 'text-emerald-500 bg-emerald-50 shadow-inner' 
                              : 'text-slate-400 bg-slate-50 hover:text-emerald-600 hover:bg-emerald-100 hover:shadow-md'
                            }`}
                            title="Kirim pesan sekarang"
                          >
                            {item.status === MessageStatus.SENT ? <CheckIcon className="w-5 h-5" /> : <SendIcon className="w-5 h-5" />}
                          </button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        </div>
      </div>

      <footer className="mt-20 text-center border-t border-slate-200 pt-10">
        <p className="text-sm font-medium text-slate-400">© 2024 WA Bulk Sender Pro. Crafted for property management excellence.</p>
        <p className="text-[10px] text-slate-300 mt-2 uppercase tracking-[0.2em]">Privacy-focused • Persistent Storage • Seamless Automation</p>
      </footer>

      <style>{`
        .custom-scrollbar::-webkit-scrollbar {
          width: 8px;
          height: 8px;
        }
        .custom-scrollbar::-webkit-scrollbar-track {
          background: transparent;
        }
        .custom-scrollbar::-webkit-scrollbar-thumb {
          background: #e2e8f0;
          border-radius: 10px;
        }
        .custom-scrollbar::-webkit-scrollbar-thumb:hover {
          background: #cbd5e1;
        }
      `}</style>
    </div>
  );
};

export default App;
