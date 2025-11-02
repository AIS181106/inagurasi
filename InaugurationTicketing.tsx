import React, { useState, useEffect, useRef } from 'react';
import { QrCode, Users, CheckCircle, XCircle, Download, Upload, Scan, Home, Settings, FileText, Camera, X, FileSpreadsheet, Trash2 } from 'lucide-react';
import * as XLSX from 'xlsx';
import { BrowserQRCodeReader } from '@zxing/browser';

const InaugurationTicketing = () => {
  const [activeView, setActiveView] = useState('dashboard');
  const [db, setDb] = useState({
    event: { id: 'INAU2025', name: 'INAUGURASI 2025' },
    guests: [],
    logs: []
  });
  const [scannerActive, setScannerActive] = useState(false);
  const [scanResult, setScanResult] = useState(null);
  const videoRef = useRef(null);
  const streamRef = useRef(null);
  const qrReaderRef = useRef(null);

  // Load data from memory on mount
  useEffect(() => {
    const saved = localStorage.getItem('INAU_DB_V1');
    if (saved) {
      try {
        setDb(JSON.parse(saved));
      } catch (e) {
        console.error('Failed to load data', e);
      }
    }
  }, []);

  // Save to localStorage whenever db changes
  useEffect(() => {
    localStorage.setItem('INAU_DB_V1', JSON.stringify(db));
  }, [db]);

  const logAction = (action, payload = {}) => {
    setDb(prev => ({
      ...prev,
      logs: [...prev.logs, { time: Date.now(), action, ...payload }]
    }));
  };

  const generateUID = (len = 8) => {
    const chars = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
    return Array.from({ length: len }, () => chars[Math.floor(Math.random() * chars.length)]).join('');
  };

  const handleImportExcel = async (file) => {
    if (!file) return;
    
    const reader = new FileReader();
    reader.onload = async (e) => {
      try {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(firstSheet, { defval: '' });
        
        if (rows.length === 0) {
          alert('File Excel kosong atau format tidak sesuai');
          return;
        }
        
        const newGuests = rows.map(row => ({
          code: String(row.Kode || row.code || '').trim() || generateUID(),
          name: String(row.Nama || row.name || '').trim(),
          org: String(row.Instansi || row.org || row.organization || '').trim(),
          phone: String(row.NoHP || row.phone || '').trim(),
          email: String(row.Email || row.email || '').trim(),
          category: String(row.Kategori || row.category || '').trim(),
          seat: String(row.Kursi || row.seat || '').trim(),
          note: String(row.Catatan || row.note || '').trim(),
          qr: '',
          checked_in: false,
          checked_at: null
        }));
        
        // Merge with existing guests, update if code exists
        setDb(prev => {
          const existingMap = new Map(prev.guests.map(g => [g.code, g]));
          
          newGuests.forEach(guest => {
            if (existingMap.has(guest.code)) {
              // Update existing guest, preserve check-in status
              const existing = existingMap.get(guest.code);
              existingMap.set(guest.code, {
                ...guest,
                checked_in: existing.checked_in,
                checked_at: existing.checked_at,
                qr: existing.qr
              });
            } else {
              existingMap.set(guest.code, guest);
            }
          });
          
          return {
            ...prev,
            guests: Array.from(existingMap.values())
          };
        });
        
        logAction('import_guests', { info: `${newGuests.length} tamu diimport` });
        alert(`✅ Berhasil import ${newGuests.length} tamu`);
      } catch (error) {
        console.error('Import error:', error);
        alert('❌ Gagal import file. Pastikan format Excel sesuai template.');
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const generateQRCodes = () => {
    if (db.guests.length === 0) {
      alert('❌ Tidak ada tamu. Import data tamu terlebih dahulu.');
      return;
    }
    
    const eventId = db.event.id || 'INAU2025';
    const secret = 'ganti-dengan-kunci-anda-2025';
    
    setDb(prev => ({
      ...prev,
      guests: prev.guests.map(g => {
        const code = g.code || generateUID();
        // Build QR payload: EVENTID|CODE|SIGNATURE
        const signature = btoa(`${eventId}.${code}.${secret}`).slice(0, 10);
        return {
          ...g,
          code: code,
          qr: `${eventId}|${code}|${signature}`
        };
      })
    }));
    
    logAction('generate_qr', { info: `QR code dibuat untuk ${db.guests.length} tamu` });
    alert(`✅ Berhasil membuat QR code untuk ${db.guests.length} tamu`);
  };

  const handleCheckIn = (code, via = 'manual') => {
    const guest = db.guests.find(g => 
      (g.code || '').toUpperCase() === code.toUpperCase() ||
      (g.name || '').toUpperCase() === code.toUpperCase()
    );

    if (!guest) {
      setScanResult({ success: false, message: 'Guest not found' });
      logAction('checkin_failed', { code, info: 'not_found' });
      return;
    }

    if (guest.checked_in) {
      setScanResult({ success: false, message: `Already checked in: ${guest.name}` });
      logAction('checkin_duplicate', { code: guest.code, name: guest.name });
      return;
    }

    setDb(prev => ({
      ...prev,
      guests: prev.guests.map(g => 
        g.code === guest.code 
          ? { ...g, checked_in: true, checked_at: Date.now() }
          : g
      )
    }));

    setScanResult({ success: true, message: `Welcome, ${guest.name}!`, guest });
    logAction('checkin_ok', { code: guest.code, name: guest.name, info: via });
  }
  // Process scanned QR payload and call handleCheckIn with code
  const processScannedText = (text) => {
    try {
      const raw = String(text || '').trim();
      if (!raw) return;
      let code = raw;
      // Parse payload: EVENTID|CODE|SIGNATURE
      if (raw.includes('|')) {
        const [eventId, c, signature] = raw.split('|');
        const secret = 'ganti-dengan-kunci-anda-2025';
        const expected = btoa(`${eventId}.${c}.${secret}`).slice(0, 10);
        if (signature === expected) {
          code = c;
        } else {
          setScanResult({ success: false, message: 'QR tidak valid' });
          logAction('qr_invalid', { code: c, info: 'bad_signature' });
          return;
        }
      }
      handleCheckIn(code, 'qr_camera');
    } catch (e) {
      console.error('QR parse error:', e);
      setScanResult({ success: false, message: 'Gagal membaca QR' });
    }
  };
;

  const exportData = () => {
    const dataStr = JSON.stringify(db, null, 2);
    const blob = new Blob([dataStr], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'inauguration_data.json';
    a.click();
    URL.revokeObjectURL(url);
  };

  const clearAllData = () => {
    if (confirm('Yakin ingin menghapus SEMUA data tamu dan log?')) {
      setDb({
        event: { id: 'INAU2025', name: 'INAUGURASI 2025' },
        guests: [],
        logs: []
      });
      logAction('clear_all_data', { info: 'Semua data dihapus' });
      alert('✅ Semua data telah dihapus');
    }
  };

  const resetCheckInStatus = () => {
    if (confirm('Yakin ingin reset status check-in SEMUA tamu?')) {
      setDb(prev => ({
        ...prev,
        guests: prev.guests.map(g => ({
          ...g,
          checked_in: false,
          checked_at: null
        }))
      }));
      logAction('reset_checkin', { info: 'Status check-in direset' });
      alert('✅ Status check-in semua tamu telah direset');
    }
  };

  const stats = {
    total: db.guests.length,
    checkedIn: db.guests.filter(g => g.checked_in).length,
    pending: db.guests.filter(g => !g.checked_in).length
  };

  // Dashboard View
  const DashboardView = () => (
    <div className="space-y-6">
      <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
        <div className="bg-gradient-to-br from-teal-900 to-teal-800 rounded-xl p-6 shadow-lg">
          <div className="flex items-center justify-between">
            <div>
              <p className="text-teal-200 text-sm">Total Guests</p>
              <p className="text-4xl font-bold text-white mt-2">{stats.total}</p>
            </div>
            <Users className="text-teal-300" size={40} />
          </div>
        </div>

        <div className="bg-gradient-to-br from-green-900 to-green-800 rounded-xl p-6 shadow-lg">
          <div className="flex items-center justify-between">
            <div>
              <p className="text-green-200 text-sm">Checked In</p>
              <p className="text-4xl font-bold text-white mt-2">{stats.checkedIn}</p>
            </div>
            <CheckCircle className="text-green-300" size={40} />
          </div>
        </div>

        <div className="bg-gradient-to-br from-amber-900 to-amber-800 rounded-xl p-6 shadow-lg">
          <div className="flex items-center justify-between">
            <div>
              <p className="text-amber-200 text-sm">Pending</p>
              <p className="text-4xl font-bold text-white mt-2">{stats.pending}</p>
            </div>
            <XCircle className="text-amber-300" size={40} />
          </div>
        </div>
      </div>

      <div className="bg-slate-800 rounded-xl p-6 shadow-lg border border-slate-700">
        <h2 className="text-xl font-semibold text-white mb-4">Recent Activity</h2>
        <div className="overflow-x-auto">
          {db.logs.length === 0 ? (
            <p className="text-slate-400">No activity yet</p>
          ) : (
            <table className="w-full">
              <thead>
                <tr className="text-left text-slate-400 text-sm border-b border-slate-700">
                  <th className="pb-3">Time</th>
                  <th className="pb-3">Action</th>
                  <th className="pb-3">Code</th>
                  <th className="pb-3">Name</th>
                </tr>
              </thead>
              <tbody>
                {db.logs.slice(-10).reverse().map((log, idx) => (
                  <tr key={idx} className="border-b border-slate-700/50 text-slate-300">
                    <td className="py-3 text-sm">{new Date(log.time).toLocaleString()}</td>
                    <td className="py-3 text-sm">{log.action}</td>
                    <td className="py-3 text-sm">{log.code || '-'}</td>
                    <td className="py-3 text-sm">{log.name || '-'}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          )}
        </div>
      </div>
    </div>
  );

  // Admin View
  const AdminView = () => {
    const fileInputRef = useRef(null);
    const [eventName, setEventName] = useState(db.event.name);
    const [eventId, setEventId] = useState(db.event.id);
    const [isImporting, setIsImporting] = useState(false);

    const downloadTemplate = () => {
      const template = [
        {
          Kode: 'G001',
          Nama: 'Contoh Nama',
          Instansi: 'Nama Perusahaan/Instansi',
          NoHP: '081234567890',
          Email: 'email@contoh.com',
          Kategori: 'VIP',
          Kursi: 'A1',
          Catatan: 'Catatan tambahan'
        }
      ];
      
      const ws = XLSX.utils.json_to_sheet(template);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Template Tamu');
      XLSX.writeFile(wb, 'Template_Tamu_Inaugurasi.xlsx');
    };

    const handleFileSelect = async (e) => {
      const file = e.target.files?.[0];
      if (file) {
        setIsImporting(true);
        await handleImportExcel(file);
        setIsImporting(false);
        // Reset input
        if (fileInputRef.current) {
          fileInputRef.current.value = '';
        }
      }
    };

    return (
      <div className="space-y-6">
        <div className="bg-slate-800 rounded-xl p-6 shadow-lg border border-slate-700">
          <h2 className="text-xl font-semibold text-white mb-4 flex items-center gap-2">
            <FileSpreadsheet size={24} />
            Import Data Tamu
          </h2>
          <p className="text-slate-400 text-sm mb-4">
            Upload file Excel dengan kolom: Kode, Nama, Instansi, NoHP, Email, Kategori, Kursi, Catatan
          </p>
          <input
            ref={fileInputRef}
            type="file"
            accept=".xlsx,.xls"
            onChange={handleFileSelect}
            className="hidden"
          />
          <div className="flex gap-3 flex-wrap">
            <button
              onClick={() => fileInputRef.current?.click()}
              disabled={isImporting}
              className="flex items-center gap-2 bg-teal-600 hover:bg-teal-700 disabled:bg-slate-600 text-white px-4 py-2 rounded-lg transition"
            >
              <Upload size={18} />
              {isImporting ? 'Importing...' : 'Import Excel'}
            </button>
            <button
              onClick={downloadTemplate}
              className="flex items-center gap-2 bg-slate-700 hover:bg-slate-600 text-white px-4 py-2 rounded-lg transition"
            >
              <Download size={18} />
              Download Template
            </button>
            <button
              onClick={exportData}
              className="flex items-center gap-2 bg-slate-700 hover:bg-slate-600 text-white px-4 py-2 rounded-lg transition"
            >
              <Download size={18} />
              Export Data JSON
            </button>
          </div>
        </div>

        <div className="bg-slate-800 rounded-xl p-6 shadow-lg border border-slate-700">
          <h2 className="text-xl font-semibold text-white mb-4 flex items-center gap-2">
            <Settings size={24} />
            Pengaturan Acara
          </h2>
          <div className="grid grid-cols-1 md:grid-cols-2 gap-4 mb-4">
            <div>
              <label className="block text-slate-400 text-sm mb-2">Nama Acara</label>
              <input
                type="text"
                value={eventName}
                onChange={(e) => setEventName(e.target.value)}
                className="w-full bg-slate-900 border border-slate-700 rounded-lg px-4 py-2 text-white focus:outline-none focus:border-teal-500"
                placeholder="INAUGURASI 2025"
              />
            </div>
            <div>
              <label className="block text-slate-400 text-sm mb-2">Kode Acara (ID)</label>
              <input
                type="text"
                value={eventId}
                onChange={(e) => setEventId(e.target.value)}
                className="w-full bg-slate-900 border border-slate-700 rounded-lg px-4 py-2 text-white focus:outline-none focus:border-teal-500"
                placeholder="INAU2025"
              />
            </div>
          </div>
          <div className="flex gap-3 flex-wrap">
            <button
              onClick={() => {
                setDb(prev => ({ ...prev, event: { name: eventName, id: eventId } }));
                logAction('update_settings', { info: 'Pengaturan acara diperbarui' });
                alert('✅ Pengaturan acara disimpan');
              }}
              className="bg-teal-600 hover:bg-teal-700 text-white px-4 py-2 rounded-lg transition"
            >
              Simpan Pengaturan
            </button>
            <button
              onClick={generateQRCodes}
              className="flex items-center gap-2 bg-teal-600 hover:bg-teal-700 text-white px-4 py-2 rounded-lg transition"
            >
              <QrCode size={18} />
              Generate QR Codes
            </button>
          </div>
        </div>

        <div className="bg-slate-800 rounded-xl p-6 shadow-lg border border-slate-700">
          <div className="flex justify-between items-center mb-4">
            <h2 className="text-xl font-semibold text-white flex items-center gap-2">
              <Users size={24} />
              Daftar Tamu ({db.guests.length})
            </h2>
            <div className="flex gap-2">
              <button
                onClick={resetCheckInStatus}
                className="flex items-center gap-2 bg-amber-600 hover:bg-amber-700 text-white px-3 py-2 rounded-lg transition text-sm"
              >
                <XCircle size={16} />
                Reset Check-in
              </button>
              <button
                onClick={clearAllData}
                className="flex items-center gap-2 bg-red-600 hover:bg-red-700 text-white px-3 py-2 rounded-lg transition text-sm"
              >
                <Trash2 size={16} />
                Hapus Semua
              </button>
            </div>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full">
              <thead>
                <tr className="text-left text-slate-400 text-sm border-b border-slate-700">
                  <th className="pb-3 pr-4">#</th>
                  <th className="pb-3 pr-4">Kode</th>
                  <th className="pb-3 pr-4">Nama</th>
                  <th className="pb-3 pr-4">Instansi</th>
                  <th className="pb-3 pr-4">Kategori</th>
                  <th className="pb-3 pr-4">Kursi</th>
                  <th className="pb-3 pr-4">QR</th>
                  <th className="pb-3">Status</th>
                </tr>
              </thead>
              <tbody>
                {db.guests.map((guest, idx) => (
                  <tr key={idx} className="border-b border-slate-700/50 text-slate-300 hover:bg-slate-700/30">
                    <td className="py-3 pr-4 text-sm text-slate-500">{idx + 1}</td>
                    <td className="py-3 pr-4 text-sm font-mono text-teal-400">{guest.code}</td>
                    <td className="py-3 pr-4 text-sm font-medium">{guest.name}</td>
                    <td className="py-3 pr-4 text-sm text-slate-400">{guest.org || '-'}</td>
                    <td className="py-3 pr-4 text-sm">
                      <span className="inline-block bg-slate-700 px-2 py-1 rounded text-xs">
                        {guest.category || '-'}
                      </span>
                    </td>
                    <td className="py-3 pr-4 text-sm">{guest.seat || '-'}</td>
                    <td className="py-3 pr-4 text-sm">
                      {guest.qr ? (
                        <span className="text-green-400 font-bold">✓</span>
                      ) : (
                        <span className="text-slate-600">✗</span>
                      )}
                    </td>
                    <td className="py-3 text-sm">
                      {guest.checked_in ? (
                        <span className="inline-flex items-center gap-1 text-green-300 bg-green-900/40 px-3 py-1 rounded-full text-xs font-medium">
                          <CheckCircle size={12} />
                          Check-in
                        </span>
                      ) : (
                        <span className="inline-flex items-center gap-1 text-amber-300 bg-amber-900/40 px-3 py-1 rounded-full text-xs font-medium">
                          <XCircle size={12} />
                          Pending
                        </span>
                      )}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
            {db.guests.length === 0 && (
              <div className="text-center py-12">
                <FileSpreadsheet className="mx-auto text-slate-600 mb-3" size={48} />
                <p className="text-slate-400 mb-2">Belum ada data tamu</p>
                <p className="text-slate-500 text-sm">Import file Excel untuk menambahkan tamu</p>
              </div>
            )}
          </div>
        </div>
      </div>
    );
  };

  // QR Scanner functionality
  const startScanner = async () => {
    try {
      // Check if running in secure context
      if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
        alert('⚠️ Kamera tidak tersedia di environment ini.\n\nGunakan alternatif:\n• Upload foto QR code\n• Manual check-in dengan kode');
        return;
      }

      const stream = await navigator.mediaDevices.getUserMedia({ 
        video: { facingMode: 'environment' } 
      });
      if (videoRef.current) {
        videoRef.current.srcObject = stream;
        streamRef.current = stream;
        setScannerActive(true);
        try {
          const reader = new BrowserQRCodeReader();
          qrReaderRef.current = reader;
          await reader.decodeFromVideoDevice(undefined, videoRef.current, (result, err) => {
            if (result) {
              const text = result.getText ? result.getText() : String(result);
              processScannedText(text);
            }
          });
        } catch (e) {
          console.error('ZXing init error:', e);
        }
      }
    } catch (error) {
      console.error('Camera error:', error);
      alert('⚠️ Tidak bisa mengakses kamera.\n\nAlasan mungkin:\n• Browser memblokir akses kamera\n• Tidak ada izin kamera\n• Perlu HTTPS/localhost\n\nSilakan gunakan:\n• Upload foto QR code\n• Manual check-in');
    }
  };

  const stopScanner = () => {
    if (qrReaderRef.current) {
      try { qrReaderRef.current.reset(); } catch (e) { /* noop */ }
      qrReaderRef.current = null;
    }
    if (streamRef.current) {
      streamRef.current.getTracks().forEach(track => track.stop());
      streamRef.current = null;
    }
    if (videoRef.current) {
      videoRef.current.srcObject = null;
    }
    setScannerActive(false);
  };

  // Simulate QR code detection from image
  const handleImageUpload = (file) => {
    if (!file) return;
    
    const reader = new FileReader();
    reader.onload = (e) => {
      // In production, use jsQR or similar library to decode
      // For now, we'll simulate with a prompt
      const code = prompt('QR code terdeteksi!\n\nMasukkan kode tamu dari QR:');
      if (code) {
        handleCheckIn(code.trim(), 'qr_upload');
      }
    };
    reader.readAsDataURL(file);
  };

  // Quick check-in shortcut
  const quickCheckIn = (guestCode) => {
    handleCheckIn(guestCode, 'quick');
  };

  // Check-in View
  const CheckInView = () => {
    const [manualCode, setManualCode] = useState('');
    const fileInputRef = useRef(null);

    useEffect(() => {
      return () => {
        stopScanner();
      };
    }, []);

    return (
      <div className="space-y-6">
        {/* Quick Access Pending Guests */}
        <div className="bg-slate-800 rounded-xl p-6 shadow-lg border border-slate-700">
          <h2 className="text-xl font-semibold text-white mb-4 flex items-center gap-2">
            <Users size={24} />
            Quick Check-in - Tamu Pending ({db.guests.filter(g => !g.checked_in).length})
          </h2>
          <div className="grid grid-cols-2 md:grid-cols-3 lg:grid-cols-4 gap-2 max-h-64 overflow-y-auto">
            {db.guests.filter(g => !g.checked_in).slice(0, 20).map((guest, idx) => (
              <button
                key={idx}
                onClick={() => quickCheckIn(guest.code)}
                className="bg-slate-700 hover:bg-teal-700 text-left px-3 py-2 rounded-lg transition text-sm"
              >
                <div className="font-mono text-teal-400 text-xs">{guest.code}</div>
                <div className="text-white font-medium truncate">{guest.name}</div>
                <div className="text-slate-400 text-xs truncate">{guest.category}</div>
              </button>
            ))}
          </div>
          {db.guests.filter(g => !g.checked_in).length === 0 && (
            <p className="text-slate-400 text-center py-4">Semua tamu sudah check-in! 🎉</p>
          )}
        </div>

        {/* QR Scanner Section */}
        <div className="bg-slate-800 rounded-xl p-6 shadow-lg border border-slate-700">
          <h2 className="text-xl font-semibold text-white mb-4 flex items-center gap-2">
            <Camera size={24} />
            QR Code Scanner
          </h2>
          
          <div className="bg-amber-900/20 border border-amber-700/50 rounded-lg p-4 mb-4">
            <p className="text-amber-200 text-sm">
              ⚠️ <strong>Catatan:</strong> Kamera tidak tersedia di environment ini. Gunakan alternatif di bawah:
            </p>
          </div>

          {!scannerActive ? (
            <div className="space-y-4">
              <div className="bg-slate-900 rounded-lg p-8 text-center border-2 border-dashed border-slate-700">
                <Camera className="mx-auto text-slate-600 mb-4" size={64} />
                <p className="text-slate-400 mb-4">Scan guest QR codes untuk instant check-in</p>
                <div className="flex gap-3 justify-center flex-wrap">
                  <button
                    onClick={startScanner}
                    className="flex items-center gap-2 bg-slate-600 hover:bg-slate-700 text-white px-6 py-3 rounded-lg transition"
                    
                  >
                    <Camera size={20} />
                    Start Camera
                  </button>
                  <button
                    onClick={() => fileInputRef.current?.click()}
                    className="flex items-center gap-2 bg-teal-600 hover:bg-teal-700 text-white px-6 py-3 rounded-lg transition"
                  >
                    <Upload size={20} />
                    Upload Foto QR Code
                  </button>
                </div>
                <p className="text-slate-500 text-xs mt-4">
                  Atau gunakan Quick Check-in atau Manual Check-in di bawah
                </p>
              </div>
              <input
                ref={fileInputRef}
                type="file"
                accept="image/*"
                onChange={(e) => e.target.files[0] && handleImageUpload(e.target.files[0])}
                className="hidden"
              />
            </div>
          ) : (
            <div className="space-y-4">
              <div className="relative bg-black rounded-lg overflow-hidden" style={{ height: '400px' }}>
                <video
                  ref={videoRef}
                  autoPlay
                  playsInline
                  muted
                  className="w-full h-full object-cover"
                />
                <div className="absolute inset-0 flex items-center justify-center pointer-events-none">
                  <div className="w-64 h-64 border-4 border-teal-500 rounded-lg shadow-lg shadow-teal-500/50">
                    <div className="absolute top-0 left-0 w-8 h-8 border-t-4 border-l-4 border-teal-400"></div>
                    <div className="absolute top-0 right-0 w-8 h-8 border-t-4 border-r-4 border-teal-400"></div>
                    <div className="absolute bottom-0 left-0 w-8 h-8 border-b-4 border-l-4 border-teal-400"></div>
                    <div className="absolute bottom-0 right-0 w-8 h-8 border-b-4 border-r-4 border-teal-400"></div>
                  </div>
                </div>
                <div className="absolute bottom-0 left-0 right-0 bg-gradient-to-t from-black/80 to-transparent p-4">
                  <p className="text-white text-center font-medium">Position QR code dalam frame</p>
                </div>
              </div>
              <div className="flex gap-3">
                <button
                  onClick={stopScanner}
                  className="flex-1 flex items-center justify-center gap-2 bg-red-600 hover:bg-red-700 text-white px-6 py-3 rounded-lg transition"
                >
                  <X size={20} />
                  Stop Scanner
                </button>
                <button
                  onClick={() => fileInputRef.current?.click()}
                  className="flex items-center gap-2 bg-slate-700 hover:bg-slate-600 text-white px-6 py-3 rounded-lg transition"
                >
                  <Upload size={20} />
                  Upload Image
                </button>
              </div>
            </div>
          )}
        </div>

        {/* Manual Check-in Section */}
        <div className="bg-slate-800 rounded-xl p-6 shadow-lg border border-slate-700">
          <h2 className="text-xl font-semibold text-white mb-4">Manual Check-in</h2>
          <div className="flex gap-3">
            <input
              type="text"
              value={manualCode}
              onChange={(e) => setManualCode(e.target.value)}
              placeholder="Masukkan kode tamu atau nama"
              className="flex-1 bg-slate-900 border border-slate-700 rounded-lg px-4 py-2 text-white focus:outline-none focus:border-teal-500"
              onKeyPress={(e) => {
                if (e.key === 'Enter' && manualCode) {
                  handleCheckIn(manualCode, 'manual');
                  setManualCode('');
                }
              }}
            />
            <button
              onClick={() => {
                if (manualCode) {
                  handleCheckIn(manualCode, 'manual');
                  setManualCode('');
                }
              }}
              className="flex items-center gap-2 bg-teal-600 hover:bg-teal-700 text-white px-6 py-2 rounded-lg transition"
            >
              <CheckCircle size={18} />
              Check In
            </button>
          </div>
        </div>

        {/* Result Notification */}
        {scanResult && (
          <div className={`rounded-xl p-6 shadow-lg animate-pulse ${scanResult.success ? 'bg-green-900/50 border border-green-700' : 'bg-red-900/50 border border-red-700'}`}>
            <div className="flex items-start justify-between">
              <div className="flex-1">
                <div className="flex items-center gap-3 mb-2">
                  {scanResult.success ? (
                    <CheckCircle className="text-green-400" size={32} />
                  ) : (
                    <XCircle className="text-red-400" size={32} />
                  )}
                  <p className={`text-xl font-bold ${scanResult.success ? 'text-green-200' : 'text-red-200'}`}>
                    {scanResult.message}
                  </p>
                </div>
                {scanResult.guest && (
                  <div className="mt-4 grid grid-cols-2 gap-3 text-sm">
                    <div className="bg-slate-900/50 rounded-lg p-3">
                      <p className="text-slate-400 text-xs mb-1">Kode Tamu</p>
                      <p className="text-white font-semibold">{scanResult.guest.code}</p>
                    </div>
                    <div className="bg-slate-900/50 rounded-lg p-3">
                      <p className="text-slate-400 text-xs mb-1">Kategori</p>
                      <p className="text-white font-semibold">{scanResult.guest.category}</p>
                    </div>
                    <div className="bg-slate-900/50 rounded-lg p-3">
                      <p className="text-slate-400 text-xs mb-1">Organisasi</p>
                      <p className="text-white font-semibold">{scanResult.guest.org}</p>
                    </div>
                    <div className="bg-slate-900/50 rounded-lg p-3">
                      <p className="text-slate-400 text-xs mb-1">Kursi</p>
                      <p className="text-white font-semibold">{scanResult.guest.seat || 'N/A'}</p>
                    </div>
                  </div>
                )}
              </div>
              <button onClick={() => setScanResult(null)} className="text-slate-400 hover:text-white ml-4">
                <X size={24} />
              </button>
            </div>
          </div>
        )}

        {/* Quick Stats */}
        <div className="bg-slate-800 rounded-xl p-6 shadow-lg border border-slate-700">
          <h2 className="text-xl font-semibold text-white mb-4">Statistik Hari Ini</h2>
          <div className="grid grid-cols-2 gap-4">
            <div className="bg-gradient-to-br from-green-900/50 to-green-800/50 rounded-lg p-4 border border-green-700">
              <p className="text-green-200 text-sm mb-1">Sudah Check-in</p>
              <p className="text-4xl font-bold text-white">{stats.checkedIn}</p>
            </div>
            <div className="bg-gradient-to-br from-amber-900/50 to-amber-800/50 rounded-lg p-4 border border-amber-700">
              <p className="text-amber-200 text-sm mb-1">Masih Pending</p>
              <p className="text-4xl font-bold text-white">{stats.pending}</p>
            </div>
          </div>
        </div>
      </div>
    );
  };

  return (
    <div className="min-h-screen bg-gradient-to-br from-slate-950 via-slate-900 to-teal-950">
      {/* Header */}
      <header className="bg-slate-900/80 backdrop-blur-lg border-b border-slate-800 sticky top-0 z-50">
        <div className="max-w-7xl mx-auto px-4 py-4">
          <div className="flex items-center justify-between">
            <div className="flex items-center gap-3">
              <div className="bg-teal-600 p-2 rounded-lg">
                <QrCode className="text-white" size={24} />
              </div>
              <div>
                <h1 className="text-xl font-bold text-white">{db.event.name}</h1>
                <p className="text-sm text-slate-400">Ticketing System</p>
              </div>
            </div>
          </div>
        </div>
      </header>

      {/* Navigation */}
      <nav className="bg-slate-900/50 backdrop-blur border-b border-slate-800">
        <div className="max-w-7xl mx-auto px-4">
          <div className="flex gap-1">
            <button
              onClick={() => setActiveView('dashboard')}
              className={`flex items-center gap-2 px-4 py-3 transition ${
                activeView === 'dashboard'
                  ? 'text-teal-400 border-b-2 border-teal-400'
                  : 'text-slate-400 hover:text-white'
              }`}
            >
              <Home size={18} />
              Dashboard
            </button>
            <button
              onClick={() => setActiveView('admin')}
              className={`flex items-center gap-2 px-4 py-3 transition ${
                activeView === 'admin'
                  ? 'text-teal-400 border-b-2 border-teal-400'
                  : 'text-slate-400 hover:text-white'
              }`}
            >
              <Settings size={18} />
              Admin
            </button>
            <button
              onClick={() => setActiveView('checkin')}
              className={`flex items-center gap-2 px-4 py-3 transition ${
                activeView === 'checkin'
                  ? 'text-teal-400 border-b-2 border-teal-400'
                  : 'text-slate-400 hover:text-white'
              }`}
            >
              <Scan size={18} />
              Check-in
            </button>
          </div>
        </div>
      </nav>

      {/* Main Content */}
      <main className="max-w-7xl mx-auto px-4 py-8">
        {activeView === 'dashboard' && <DashboardView />}
        {activeView === 'admin' && <AdminView />}
        {activeView === 'checkin' && <CheckInView />}
      </main>

      {/* Footer */}
      <footer className="bg-slate-900/50 backdrop-blur border-t border-slate-800 mt-12">
        <div className="max-w-7xl mx-auto px-4 py-6">
          <p className="text-center text-slate-400 text-sm">
            Last updated: {new Date().toLocaleString()} • Build 2025-11-02
          </p>
        </div>
      </footer>
    </div>
  );
};

export default InaugurationTicketing;