import React, { useState, useEffect, useRef } from 'react';
import {
  LayoutDashboard,
  Presentation,
  FileText,
  History,
  LayoutTemplate,
  KeyRound,
  BookOpen,
  ShieldCheck,
  Sparkles,
  Download,
  Eye,
  Save,
  Trash2,
  Plus,
  ArrowUp,
  ArrowDown,
  Wand2,
  CheckCircle2,
  XCircle,
  Loader2,
  Settings,
  User,
  Menu,
  X,
  Search,
  RefreshCw,
  FileSpreadsheet,
  AlignLeft,
  AlignCenter,
  AlignRight,
  AlignJustify,
  Printer,
  ChevronRight,
  Lock,
  Unlock,
  AlertTriangle,
  Info,
  Layers,
  Palette,
  Sliders,
  Upload,
  Check,
  Copy,
  Activity
} from 'lucide-react';

// ============================================================================
// KONFIGURASI & DATA TEMPLATE BAWAAN
// ============================================================================

const PPT_TEMPLATES = [
  { id: 'corp', name: 'Professional Corporate', bg: '#0F172A', accent: '#6366F1', text: '#F8FAFC', card: '#1E293B', badge: 'Bisnis & Korporat' },
  { id: 'edu', name: 'Modern Education', bg: '#FFFFFF', accent: '#4F46E5', text: '#1E293B', card: '#F1F5F9', badge: 'Pendidikan' },
  { id: 'acad', name: 'Academic Presentation', bg: '#F8FAFC', accent: '#1E3A8A', text: '#0F172A', card: '#E2E8F0', badge: 'Akademik & Sidang' },
  { id: 'min', name: 'Minimalist', bg: '#FFFFFF', accent: '#18181B', text: '#27272A', card: '#F4F4F5', badge: 'Bersih & Modern' },
  { id: 'med', name: 'Medical and Healthcare', bg: '#F0FDFA', accent: '#0D9488', text: '#134E4A', card: '#CCFBF1', badge: 'Kesehatan & Medis' },
  { id: 'biz', name: 'Business and Entrepreneurship', bg: '#1E1B4B', accent: '#8B5CF6', text: '#EEF2FF', card: '#312E81', badge: 'Startup & Pitch' },
  { id: 'tech', name: 'Technology and Digital', bg: '#090D16', accent: '#3B82F6', text: '#E2E8F0', card: '#111827', badge: 'IT & Digital' },
  { id: 'res', name: 'Research Presentation', bg: '#FFFFFF', accent: '#312E81', text: '#1E293B', card: '#EEF2FF', badge: 'Riset & Data' },
  { id: 'info', name: 'Creative Infographic', bg: '#FAF5FF', accent: '#9333EA', text: '#3B0764', card: '#F3E8FF', badge: 'Kreatif & Visual' },
  { id: 'sem', name: 'Elegant Seminar', bg: '#172554', accent: '#A855F7', text: '#F8FAFC', card: '#1E3A8A', badge: 'Seminar & Konferensi' },
];

const WORD_DOC_TYPES = [
  'Makalah',
  'Artikel Ilmiah',
  'Proposal Penelitian',
  'Skripsi',
  'Laporan Penelitian',
  'Laporan Kegiatan',
  'Modul Pembelajaran',
  'Rencana Pembelajaran Semester (RPS)',
  'Rencana Tugas Mahasiswa (RTM)',
  'Buku Ajar',
  'Surat Resmi',
  'Berita Acara',
  'Undangan',
  'Laporan Administrasi',
  'SOP',
  'Instrumen Penelitian',
  'Kisi-Kisi Soal',
  'Dokumen Bebas sesuai instruksi pengguna'
];

const GEMINI_MODELS = [
  { id: 'gemini-3-flash-preview', name: 'Gemini 3 Flash (Cepat & Efisien - Rekomendasi)' },
  { id: 'gemini-2.5-flash', name: 'Gemini 2.5 Flash (Stabil & Seimbang)' },
  { id: 'gemini-2.5-pro', name: 'Gemini 2.5 Pro (Analisis Akademik Mendalam)' },
];

// ============================================================================
// KOMPONEN UTAMA APLIKASI
// ============================================================================

export default function App() {
  // State Navigasi & UI
  const [activeMenu, setActiveMenu] = useState('dashboard');
  const [sidebarOpen, setSidebarOpen] = useState(false);
  const [appIdentity, setAppIdentity] = useState({
    name: 'RIVORA SMART OFFICE',
    subtitle: 'SMART OFFICE AI',
    userName: 'Dr. Ardiansyah Pratama',
    userRole: 'Senior Researcher & Educator'
  });

  // State Notifikasi Toast (Pengganti alert/confirm)
  const [notification, setNotification] = useState(null);
  const showNotify = (message, type = 'info') => {
    setNotification({ message, type });
    setTimeout(() => setNotification(null), 4500);
  };

  // State Library Eksternal (PptxGenJS & docx)
  const [libsLoaded, setLibsLoaded] = useState({ pptx: false, docx: false });

  useEffect(() => {
    // Memuat PptxGenJS dari CDN untuk pembuatan file .PPTX asli
    const scriptPptx = document.createElement('script');
    scriptPptx.src = 'https://cdn.jsdelivr.net/npm/pptxgenjs@3.12.0/dist/pptxgen.bundle.js';
    scriptPptx.async = true;
    scriptPptx.onload = () => setLibsLoaded(prev => ({ ...prev, pptx: true }));
    document.body.appendChild(scriptPptx);

    // Memuat docx.js dari CDN untuk pembuatan file .DOCX asli
    const scriptDocx = document.createElement('script');
    scriptDocx.src = 'https://unpkg.com/docx@8.5.0/build/index.umd.js';
    scriptDocx.async = true;
    scriptDocx.onload = () => setLibsLoaded(prev => ({ ...prev, docx: true }));
    document.body.appendChild(scriptDocx);

    return () => {
      if (document.body.contains(scriptPptx)) document.body.removeChild(scriptPptx);
      if (document.body.contains(scriptDocx)) document.body.removeChild(scriptDocx);
    };
  }, []);

  // State Konfigurasi API Gemini
  const [apiKey, setApiKey] = useState('');
  const [apiKeyInput, setApiKeyInput] = useState('');
  const [selectedModel, setSelectedModel] = useState('gemini-3-flash-preview');
  const [apiStatus, setApiStatus] = useState({
    connected: true,
    message: 'Terhubung (Mode AI Terpadu Siap Digunakan)',
    lastTested: new Date().toLocaleTimeString('id-ID')
  });
  const [isTestingApi, setIsTestingApi] = useState(false);

  // State Riwayat Dokumen & Log Sistem
  const [documentsHistory, setDocumentsHistory] = useState([
    {
      id: 'doc-init-1',
      title: 'Transformasi Digital dan Kecerdasan Buatan di Pendidikan Tinggi',
      type: 'PPT',
      subType: 'Academic Presentation',
      createdAt: '31 Des 2026, 00:30',
      author: 'Dr. Ardiansyah Pratama',
      data: {
        meta: {
          title: 'Transformasi Digital dan Kecerdasan Buatan di Pendidikan Tinggi',
          subtitle: 'Strategi Implementasi Kurikulum Adaptif Era 5.0',
          author: 'Dr. Ardiansyah Pratama',
          institution: 'Universitas Teknologi Nusantara',
          templateId: 'acad',
          ratio: '16:9'
        },
        slides: [
          {
            id: 's1',
            title: 'Transformasi Digital & AI di Pendidikan Tinggi',
            subtitle: 'Strategi Implementasi Kurikulum Adaptif Era 5.0',
            points: [
              'Disusun oleh: Dr. Ardiansyah Pratama',
              'Institusi: Universitas Teknologi Nusantara',
              'Fokus: Integrasi AI yang Etis, Produktif, dan Inklusif'
            ],
            visualRecommendation: 'Ilustrasi kampus pintar dengan jaringan data dan mahasiswa berkolaborasi.',
            speakerNotes: 'Selamat pagi Bapak/Ibu peserta seminar. Hari ini kita akan membahas bagaimana AI mengubah lanskap pendidikan tinggi secara fundamental.'
          },
          {
            id: 's2',
            title: 'Latar Belakang & Urgensi Perubahan',
            subtitle: 'Mengapa Perguruan Tinggi Harus Beradaptasi Sekarang?',
            points: [
              'Perubahan kebutuhan kompetensi industri global yang menuntut literasi AI.',
              'Personalisasi pembelajaran berbasis analitik data mahasiswa secara real-time.',
              'Efisiensi tata kelola akademik dan akselerasi publikasi riset ilmiah.'
            ],
            visualRecommendation: 'Grafik batang peningkatan adopsi teknologi AI di sektor pendidikan 2022–2026.',
            speakerNotes: 'Tekankan bahwa AI bukan pengganti dosen, melainkan akselerator kualitas pembelajaran dan penelitian.'
          },
          {
            id: 's3',
            title: 'Kesimpulan & Rekomendasi Strategis',
            subtitle: 'Langkah Konkret Menuju Kampus Cerdas',
            points: [
              'Penyusunan pedoman etika penggunaan AI generatif di lingkungan akademik.',
              'Pelatihan berkelanjutan bagi dosen dan tenaga kependidikan.',
              'Kolaborasi riset multidisiplin berbasis kecerdasan buatan.'
            ],
            visualRecommendation: 'Diagram alur 3 pilar implementasi kampus cerdas.',
            speakerNotes: 'Sebagai penutup, mari kita mulai langkah kecil dari kelas kita masing-masing dengan tetap menjunjung integritas akademik.'
          }
        ]
      }
    },
    {
      id: 'doc-init-2',
      title: 'Proposal Penelitian: Analisis Efektivitas Pembelajaran Berbasis AI',
      type: 'WORD',
      subType: 'Proposal Penelitian',
      createdAt: '30 Des 2026, 21:15',
      author: 'Dr. Ardiansyah Pratama',
      data: {
        meta: {
          title: 'ANALISIS EFEKTIVITAS PEMBELAJARAN BERBASIS KECERDASAN BUATAN TERHADAP KEMAMPUAN BERPIKIR KRITIS MAHASISWA',
          docType: 'Proposal Penelitian',
          author: 'Dr. Ardiansyah Pratama',
          institution: 'Fakultas Ilmu Komputer - Universitas Teknologi Nusantara',
          year: '2026'
        },
        formatting: {
          paperSize: 'A4',
          marginTop: 3,
          marginBottom: 3,
          marginLeft: 4,
          marginRight: 3,
          fontFamily: 'Times New Roman',
          fontSize: 12,
          lineSpacing: 1.5,
          textAlign: 'justify',
          showPageNumbers: true,
          headerText: 'Proposal Penelitian - Rivora Smart Office',
          footerText: 'Universitas Teknologi Nusantara | 2026'
        },
        sections: [
          {
            id: 'sec-1',
            heading: 'BAB I PENDAHULUAN',
            subHeading: '1.1 Latar Belakang Masalah',
            content: 'Perkembangan teknologi kecerdasan buatan (Artificial Intelligence) telah membawa transformasi signifikan dalam berbagai sektor, termasuk pendidikan tinggi. Integrasi sistem cerdas dalam proses pembelajaran memungkinkan penyajian materi yang lebih adaptif sesuai dengan karakteristik dan kecepatan belajar masing-masing mahasiswa.\n\nNamun, pemanfaatan teknologi ini juga memunculkan tantangan baru terkait bagaimana menjaga dan meningkatkan kemampuan berpikir kritis (critical thinking) mahasiswa agar tidak bergantung secara pasif pada otomasi. Oleh karena itu, diperlukan kajian empiris yang sistematis untuk mengukur efektivitas model pembelajaran berbantuan AI.',
            table: {
              headers: ['Aspek Evaluasi', 'Metode Konvensional', 'Metode Berbantuan AI'],
              rows: [
                ['Umpan Balik Tugas', 'Berkala (1-2 minggu)', 'Seketika (Real-time)'],
                ['Personalisasi Materi', 'Seragam untuk seluruh kelas', 'Adaptif sesuai capaian'],
                ['Fokus Peran Dosen', 'Penyampaian materi dasar', 'Mentoring & diskusi kritis']
              ]
            }
          },
          {
            id: 'sec-2',
            heading: 'BAB II TINJAUAN PUSTAKA',
            subHeading: '2.1 Konsep Pembelajaran Adaptif Berbasis AI',
            content: 'Pembelajaran adaptif merupakan pendekatan pedagogis yang memanfaatkan algoritma cerdas untuk menyesuaikan alur instruksional berdasarkan respons peserta didik. Dalam konteks pendidikan tinggi di Indonesia, penerapan teknologi ini selaras dengan kebijakan transformasi digital pendidikan nasional.\n\n[Catatan Akademik: Referensi literatur spesifik dan DOI wajib diverifikasi kembali melalui basis data jurnal terindeks seperti Scopus, SINTA, atau Google Scholar sebelum publikasi final.]',
            table: null
          }
        ]
      }
    }
  ]);

  const [systemLogs, setSystemLogs] = useState([
    { id: 1, time: '00:45:12', user: 'Admin', action: 'Sistem Rivora Smart Office AI berhasil diinisialisasi', status: 'Sukses' },
    { id: 2, time: '00:30:05', user: 'Dr. Ardiansyah', action: 'Membuat Presentasi PPT: Transformasi Digital & AI', status: 'Sukses' },
    { id: 3, time: '21:15:40', user: 'Dr. Ardiansyah', action: 'Membuat Dokumen Word: Proposal Penelitian AI', status: 'Sukses' },
  ]);

  const addLog = (action, status = 'Sukses', user = appIdentity.userName) => {
    setSystemLogs(prev => [
      { id: Date.now(), time: new Date().toLocaleTimeString('id-ID'), user, action, status },
      ...prev.slice(0, 49)
    ]);
  };

  // ============================================================================
  // FUNGSI HELPER PANGGILAN GOOGLE GEMINI API (DENGAN EXPONENTIAL BACKOFF)
  // ============================================================================

  const callGeminiAPI = async (prompt, systemInstruction, responseSchema = null) => {
    const activeKey = apiKey.trim(); // Jika kosong, runtime environment menyuntikkan key otomatis
    const url = `https://generativelanguage.googleapis.com/v1beta/models/${selectedModel}:generateContent?key=${activeKey}`;

    const payload = {
      contents: [{ parts: [{ text: prompt }] }],
      systemInstruction: {
        parts: [{ text: systemInstruction }]
      }
    };

    if (responseSchema) {
      payload.generationConfig = {
        responseMimeType: 'application/json',
        responseSchema: responseSchema
      };
    }

    let delay = 1000;
    for (let attempt = 0; attempt < 4; attempt++) {
      try {
        const response = await fetch(url, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify(payload)
        });

        const data = await response.json();

        if (!response.ok) {
          const errMsg = data?.error?.message || `HTTP Error ${response.status}`;
          if (response.status === 400 || response.status === 401 || response.status === 403) {
            throw new Error(`API Key tidak valid atau akses ditolak: ${errMsg}`);
          }
          if (response.status === 429) {
            throw new Error(`Kuota API Gemini habis atau terlalu banyak permintaan (Rate Limit): ${errMsg}`);
          }
          throw new Error(errMsg);
        }

        const textResult = data?.candidates?.[0]?.content?.parts?.[0]?.text;
        if (!textResult) {
          throw new Error('Respons dari Gemini AI kosong atau tidak sesuai format.');
        }

        return textResult;
      } catch (err) {
        if (attempt === 3 || err.message.includes('API Key tidak valid')) {
          throw err;
        }
        await new Promise(res => setTimeout(res, delay));
        delay *= 2;
      }
    }
  };

  // Tes Koneksi API Key
  const handleTestApiConnection = async (keyToTest = apiKeyInput || apiKey) => {
    setIsTestingApi(true);
    try {
      const url = `https://generativelanguage.googleapis.com/v1beta/models/${selectedModel}:generateContent?key=${keyToTest.trim()}`;
      const res = await fetch(url, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          contents: [{ parts: [{ text: 'Balas dengan satu kata: OK' }] }]
        })
      });
      const data = await res.json();
      if (!res.ok) {
        throw new Error(data?.error?.message || 'Koneksi gagal.');
      }
      setApiStatus({
        connected: true,
        message: `Terhubung ke model ${selectedModel}`,
        lastTested: new Date().toLocaleTimeString('id-ID')
      });
      showNotify('Koneksi ke Google Gemini API berhasil diverifikasi!', 'success');
      addLog(`Tes koneksi API berhasil (${selectedModel})`, 'Sukses');
    } catch (error) {
      setApiStatus({
        connected: false,
        message: error.message,
        lastTested: new Date().toLocaleTimeString('id-ID')
      });
      showNotify(`Gagal terhubung: ${error.message}`, 'error');
      addLog(`Tes koneksi API gagal: ${error.message}`, 'Gagal');
    } finally {
      setIsTestingApi(false);
    }
  };

  // ============================================================================
  // STATE & LOGIKA GENERATOR POWERPOINT (.PPTX)
  // ============================================================================

  const [pptForm, setPptForm] = useState({
    title: '',
    topic: '',
    description: '',
    purpose: 'Edukasi & Pemahaman Mendalam',
    audience: 'Mahasiswa, Akademisi, dan Praktisi',
    slideCount: 6,
    customSlideCount: '',
    language: 'Bahasa Indonesia (Formal & Komunikatif)',
    templateId: 'corp',
    ratio: '16:9',
    depth: 'Mendalam & Analitis',
    includeVisuals: 'Ya, sertakan rekomendasi ilustrasi, grafik & diagram',
    author: 'Dr. Ardiansyah Pratama',
    institution: 'Rivora Institute of Technology'
  });

  const [isGeneratingPpt, setIsGeneratingPpt] = useState(false);
  const [pptStepText, setPptStepText] = useState('');
  const [generatedPpt, setGeneratedPpt] = useState(null);
  const [selectedSlideIdx, setSelectedSlideIdx] = useState(0);
  const [pptMode, setPptMode] = useState('form'); // 'form' | 'editor' | 'preview'
  const [isRegeneratingSlide, setIsRegeneratingSlide] = useState(false);

  const handleGeneratePpt = async (e) => {
    e.preventDefault();
    if (!pptForm.title.trim() || !pptForm.topic.trim()) {
      showNotify('Harap isi Judul Presentasi dan Topik/Materi terlebih dahulu.', 'error');
      return;
    }

    const totalSlides = pptForm.slideCount === 'custom'
      ? Math.max(3, Math.min(35, parseInt(pptForm.customSlideCount) || 8))
      : parseInt(pptForm.slideCount);

    setIsGeneratingPpt(true);
    setPptStepText('Menganalisis topik dan menyusun kerangka presentasi...');

    const systemInstruction = `Anda adalah Senior Presentation Architect dan Pakar Komunikasi Visual.
Tugas Anda adalah menyusun struktur presentasi PowerPoint yang sistematis, padat, tajam, tidak berulang antar-slide, dan menggunakan ${pptForm.language} yang baik dan benar.
Aturan ketat:
1. Buat TEPAT ${totalSlides} slide.
2. Slide 1 adalah slide judul utama (pendahuluan pembuka).
3. Slide-slide tengah berisi pembahasan sistematis sesuai tingkat kedalaman "${pptForm.depth}".
4. Slide terakhir berisi kesimpulan, rekomendasi, atau referensi (jika menyertakan referensi ilmiah, JANGAN PERNAH mengarang nama penulis, judul artikel, jurnal, DOI, tahun, atau URL; berikan penanda "[Perlu Verifikasi Sumber Asli]").
5. Setiap slide memiliki judul jelas, subjudul singkat, 3-5 poin utama yang ringkas (maksimal 15-20 kata per poin agar tidak penuh sesak di slide), rekomendasi visual/diagram/tabel, dan catatan pembicara (speaker notes) yang komprehensif.`;

    const prompt = `Buatkan presentasi PowerPoint lengkap dengan detail berikut:
- Judul Presentasi: ${pptForm.title}
- Topik/Materi Utama: ${pptForm.topic}
- Deskripsi/Instruksi Tambahan: ${pptForm.description || 'Tidak ada'}
- Tujuan Presentasi: ${pptForm.purpose}
- Sasaran Audiens: ${pptForm.audience}
- Jumlah Slide: ${totalSlides} slide
- Kedalaman Materi: ${pptForm.depth}
- Kebutuhan Visual: ${pptForm.includeVisuals}
- Pemateri: ${pptForm.author}
- Institusi: ${pptForm.institution}`;

    const schema = {
      type: 'OBJECT',
      properties: {
        presentationTitle: { type: 'STRING' },
        presentationSubtitle: { type: 'STRING' },
        slides: {
          type: 'ARRAY',
          items: {
            type: 'OBJECT',
            properties: {
              title: { type: 'STRING' },
              subtitle: { type: 'STRING' },
              points: {
                type: 'ARRAY',
                items: { type: 'STRING' }
              },
              visualRecommendation: { type: 'STRING' },
              speakerNotes: { type: 'STRING' }
            },
            required: ['title', 'subtitle', 'points', 'visualRecommendation', 'speakerNotes']
          }
        }
      },
      required: ['presentationTitle', 'presentationSubtitle', 'slides']
    };

    try {
      setPptStepText(`Menghasilkan ${totalSlides} slide berkualitas tinggi dengan Gemini AI...`);
      const rawJson = await callGeminiAPI(prompt, systemInstruction, schema);
      const parsed = JSON.parse(rawJson);

      const newPptData = {
        meta: {
          title: parsed.presentationTitle || pptForm.title,
          subtitle: parsed.presentationSubtitle || pptForm.topic,
          author: pptForm.author,
          institution: pptForm.institution,
          templateId: pptForm.templateId,
          ratio: pptForm.ratio,
          fontSizeScale: 1
        },
        slides: (parsed.slides || []).map((s, idx) => ({
          id: `slide-${Date.now()}-${idx}`,
          title: s.title,
          subtitle: s.subtitle,
          points: s.points || [],
          visualRecommendation: s.visualRecommendation || '',
          speakerNotes: s.speakerNotes || '',
          customImage: null
        }))
      };

      setGeneratedPpt(newPptData);
      setSelectedSlideIdx(0);
      setPptMode('editor');
      showNotify(`Presentasi "${newPptData.meta.title}" (${newPptData.slides.length} slide) berhasil dibuat!`, 'success');
      addLog(`Generate PPT: ${newPptData.meta.title} (${newPptData.slides.length} slide)`, 'Sukses');
    } catch (error) {
      showNotify(`Gagal membuat PPT: ${error.message}`, 'error');
      addLog(`Gagal Generate PPT: ${error.message}`, 'Gagal');
    } finally {
      setIsGeneratingPpt(false);
      setPptStepText('');
    }
  };

  // Regenerasi 1 slide tertentu dengan AI
  const handleRegenerateSingleSlide = async (idx) => {
    if (!generatedPpt) return;
    const currentSlide = generatedPpt.slides[idx];
    setIsRegeneratingSlide(true);
    try {
      const systemInstruction = `Anda adalah pakar desain presentasi. Perbarui dan tingkatkan kualitas 1 slide presentasi berikut agar lebih tajam, menarik, terstruktur, dan bebas pengulangan. Gunakan bahasa Indonesia yang baik dan benar.`;
      const prompt = `Konteks Presentasi: "${generatedPpt.meta.title}" (${generatedPpt.meta.subtitle}).
Slide ke-${idx + 1} dari ${generatedPpt.slides.length}.
Judul saat ini: "${currentSlide.title}"
Subjudul saat ini: "${currentSlide.subtitle}"
Poin saat ini: ${currentSlide.points.join('; ')}

Buat ulang konten slide ini agar jauh lebih berbobot, jelas, dan profesional.`;

      const schema = {
        type: 'OBJECT',
        properties: {
          title: { type: 'STRING' },
          subtitle: { type: 'STRING' },
          points: { type: 'ARRAY', items: { type: 'STRING' } },
          visualRecommendation: { type: 'STRING' },
          speakerNotes: { type: 'STRING' }
        },
        required: ['title', 'subtitle', 'points', 'visualRecommendation', 'speakerNotes']
      };

      const raw = await callGeminiAPI(prompt, systemInstruction, schema);
      const updated = JSON.parse(raw);

      setGeneratedPpt(prev => {
        const slidesCopy = [...prev.slides];
        slidesCopy[idx] = {
          ...slidesCopy[idx],
          title: updated.title,
          subtitle: updated.subtitle,
          points: updated.points,
          visualRecommendation: updated.visualRecommendation,
          speakerNotes: updated.speakerNotes
        };
        return { ...prev, slides: slidesCopy };
      });
      showNotify(`Slide #${idx + 1} berhasil diperbarui oleh AI!`, 'success');
    } catch (err) {
      showNotify(`Gagal memperbarui slide: ${err.message}`, 'error');
    } finally {
      setIsRegeneratingSlide(false);
    }
  };

  // Ekspor ke file asli Microsoft PowerPoint (.PPTX) menggunakan PptxGenJS
  const handleDownloadPptx = async () => {
    if (!generatedPpt) return;
    if (!window.PptxGenJS) {
      showNotify('Library PptxGenJS sedang dimuat, silakan coba beberapa detik lagi.', 'error');
      return;
    }

    try {
      const pres = new window.PptxGenJS();
      pres.layout = generatedPpt.meta.ratio === '4:3' ? 'LAYOUT_4x3' : 'LAYOUT_16x9';
      pres.author = generatedPpt.meta.author;
      pres.company = generatedPpt.meta.institution;
      pres.title = generatedPpt.meta.title;

      const tpl = PPT_TEMPLATES.find(t => t.id === generatedPpt.meta.templateId) || PPT_TEMPLATES[0];
      const bgHex = tpl.bg.replace('#', '');
      const accentHex = tpl.accent.replace('#', '');
      const textHex = tpl.text.replace('#', '');
      const cardHex = tpl.card.replace('#', '');

      generatedPpt.slides.forEach((slideData, index) => {
        const slide = pres.addSlide();
        slide.background = { color: bgHex };

        // Aksen garis header atas
        slide.addShape(pres.ShapeType.rect, {
          x: 0, y: 0, w: '100%', h: 0.14,
          fill: { color: accentHex }
        });

        if (index === 0) {
          // Layout Slide Judul (Cover)
          slide.addShape(pres.ShapeType.rect, {
            x: 0.7, y: 1.3, w: 0.12, h: 2.8,
            fill: { color: accentHex }
          });

          slide.addText(slideData.title, {
            x: 1.0, y: 1.3, w: '82%', h: 1.5,
            fontSize: 32,
            bold: true,
            color: textHex,
            fontFace: 'Calibri',
            valign: 'top'
          });

          slide.addText(slideData.subtitle || generatedPpt.meta.subtitle, {
            x: 1.0, y: 2.9, w: '80%', h: 0.9,
            fontSize: 18,
            color: accentHex,
            fontFace: 'Calibri'
          });

          const metaFooter = `${generatedPpt.meta.author}  |  ${generatedPpt.meta.institution}`;
          slide.addText(metaFooter, {
            x: 1.0, y: 4.5, w: '82%', h: 0.5,
            fontSize: 14,
            color: textHex,
            fontFace: 'Calibri'
          });
        } else {
          // Layout Slide Konten
          slide.addText(slideData.title, {
            x: 0.6, y: 0.35, w: '88%', h: 0.65,
            fontSize: 24,
            bold: true,
            color: textHex,
            fontFace: 'Calibri'
          });

          if (slideData.subtitle) {
            slide.addText(slideData.subtitle, {
              x: 0.6, y: 0.98, w: '88%', h: 0.4,
              fontSize: 14,
              italic: true,
              color: accentHex,
              fontFace: 'Calibri'
            });
          }

          // Kotak konten utama
          const hasImage = Boolean(slideData.customImage);
          const contentWidth = hasImage ? '54%' : '88%';

          slide.addShape(pres.ShapeType.roundRect, {
            x: 0.6, y: 1.5, w: contentWidth, h: 3.3,
            fill: { color: cardHex },
            rectRadius: 0.08
          });

          const bulletItems = (slideData.points || []).map(pt => ({
            text: pt,
            options: {
              bullet: { type: 'bullet', color: accentHex },
              color: textHex,
              fontSize: 15,
              paraSpaceAfter: 10,
              fontFace: 'Calibri'
            }
          }));

          slide.addText(bulletItems, {
            x: 0.8, y: 1.65, w: hasImage ? '50%' : '84%', h: 3.0,
            valign: 'top'
          });

          // Jika pengguna mengunggah gambar kustom pada slide
          if (hasImage) {
            slide.addImage({
              data: slideData.customImage,
              x: 6.3, y: 1.5, w: 3.1, h: 3.3,
              sizing: { type: 'contain', w: 3.1, h: 3.3 }
            });
          }

          // Catatan rekomendasi visual di bagian bawah
          if (slideData.visualRecommendation) {
            slide.addText(`Saran Visual: ${slideData.visualRecommendation}`, {
              x: 0.6, y: 4.92, w: '80%', h: 0.35,
              fontSize: 10,
              italic: true,
              color: textHex,
              fontFace: 'Calibri'
            });
          }

          // Nomor Slide
          slide.addText(`${index + 1} / ${generatedPpt.slides.length}`, {
            x: 8.8, y: 4.92, w: 0.8, h: 0.35,
            fontSize: 10,
            align: 'right',
            color: accentHex,
            bold: true
          });
        }

        // Speaker Notes asli PowerPoint
        if (slideData.speakerNotes) {
          slide.addNotes(slideData.speakerNotes);
        }
      });

      const safeFileName = generatedPpt.meta.title.replace(/[^a-zA-Z0-9-_ ]/g, '').trim() || 'Presentasi_Rivora_AI';
      await pres.writeFile({ fileName: `${safeFileName}.pptx` });
      showNotify(`File "${safeFileName}.pptx" berhasil diunduh!`, 'success');
      addLog(`Unduh PPTX: ${safeFileName}.pptx`, 'Sukses');
    } catch (err) {
      showNotify(`Gagal mengekspor PPTX: ${err.message}`, 'error');
    }
  };

  // ============================================================================
  // STATE & LOGIKA GENERATOR WORD (.DOCX)
  // ============================================================================

  const [wordForm, setWordForm] = useState({
    title: '',
    docType: 'Makalah',
    topic: '',
    purpose: 'Memenuhi kajian akademis dan analisis komprehensif',
    instructions: '',
    pageEstimate: 5,
    language: 'Bahasa Indonesia (Formal & Akademis)',
    author: 'Dr. Ardiansyah Pratama',
    institution: 'Universitas Teknologi Nusantara',
    year: '2026',
    citationStyle: 'APA 7th Edition',
    referenceText: ''
  });

  const [wordFormatting, setWordFormatting] = useState({
    paperSize: 'A4',
    marginTop: 3,
    marginBottom: 3,
    marginLeft: 4,
    marginRight: 3,
    fontFamily: 'Times New Roman',
    fontSize: 12,
    lineSpacing: 1.5,
    textAlign: 'justify',
    showPageNumbers: true,
    headerText: 'RIVORA SMART OFFICE - Dokumen Resmi',
    footerText: 'Dihasilkan dengan Smart Office AI | 2026'
  });

  const [isGeneratingWord, setIsGeneratingWord] = useState(false);
  const [wordStepText, setWordStepText] = useState('');
  const [generatedWord, setGeneratedWord] = useState(null);
  const [wordMode, setWordMode] = useState('form'); // 'form' | 'editor' | 'preview'
  const [aiEditingSectionIdx, setAiEditingSectionIdx] = useState(null);

  // Membaca file referensi unggahan (.txt / teks)
  const handleReferenceFileUpload = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (event) => {
      const content = event.target?.result || '';
      setWordForm(prev => ({
        ...prev,
        referenceText: String(content).slice(0, 6000)
      }));
      showNotify(`Referensi "${file.name}" berhasil dimuat ke konteks AI.`, 'success');
    };
    reader.readAsText(file);
  };

  const handleGenerateWord = async (e) => {
    e.preventDefault();
    if (!wordForm.title.trim() || !wordForm.topic.trim()) {
      showNotify('Harap isi Judul Dokumen dan Topik Pembahasan terlebih dahulu.', 'error');
      return;
    }

    setIsGeneratingWord(true);
    setWordStepText('Menyusun struktur bab, sub-bab, kata pengantar, dan analisis akademis...');

    const sectionTarget = Math.max(3, Math.min(10, Math.ceil(Number(wordForm.pageEstimate) / 1.5)));

    const systemInstruction = `Anda adalah Senior Academic Writer, Editor Profesional, dan Pakar Penyusunan Dokumen Resmi Indonesia.
Tugas Anda adalah menyusun dokumen "${wordForm.docType}" secara sistematis, formal, mendalam, terstruktur rapi, dan siap pakai dalam ${wordForm.language}.
Aturan Penting:
1. Sesuaikan struktur bab/bagian dengan jenis dokumen "${wordForm.docType}" (misalnya: untuk Makalah/Skripsi/Proposal gunakan BAB I Pendahuluan, BAB II Tinjauan Pustaka, BAB III Pembahasan/Metodologi, BAB IV Penutup; untuk SOP gunakan Tujuan, Ruang Lingkup, Definisi, Prosedur Kerja, Indikator Keberhasilan; untuk RPS/RTM/Modul/Surat Resmi sesuaikan standar baku masing-masing).
2. Buat sekitar ${sectionTarget} bagian/BAB utama yang kaya informasi, paragraf akademis yang koheren (gunakan pemisah baris ganda \\n\\n antar-paragraf), dan sertakan minimal 1-2 tabel terstruktur jika relevan.
3. Buat Kata Pengantar yang formal dan Daftar Pustaka di bagian akhir.
4. ATURAN INTEGRITAS ILMIAH: Jika menyusun Daftar Pustaka atau referensi ilmiah, JANGAN PERNAH mengarang nama penulis, judul artikel, jurnal, DOI, tahun, atau URL fiktif. Tulis kerangka referensi umum atau topik kajian dan berikan penanda eksplisit "[Catatan: Sumber referensi dan DOI wajib diverifikasi secara manual sebelum publikasi resmi]".`;

    const prompt = `Susun dokumen Microsoft Word lengkap dengan rincian berikut:
- Judul Dokumen: ${wordForm.title}
- Jenis Dokumen: ${wordForm.docType}
- Topik Pembahasan: ${wordForm.topic}
- Tujuan Pembuatan: ${wordForm.purpose}
- Instruksi Khusus: ${wordForm.instructions || 'Sesuaikan standar akademik/profesional terbaik'}
- Target Ketebalan: Sekitar ${wordForm.pageEstimate} halaman
- Penyusun: ${wordForm.author}
- Institusi: ${wordForm.institution}
- Tahun: ${wordForm.year}
- Gaya Penulisan: ${wordForm.citationStyle}
${wordForm.referenceText ? `- Kutipan Dokumen Referensi Pengguna:\n${wordForm.referenceText}` : ''}`;

    const schema = {
      type: 'OBJECT',
      properties: {
        documentTitle: { type: 'STRING' },
        preface: { type: 'STRING' },
        sections: {
          type: 'ARRAY',
          items: {
            type: 'OBJECT',
            properties: {
              heading: { type: 'STRING' },
              subHeading: { type: 'STRING' },
              content: { type: 'STRING' },
              hasTable: { type: 'BOOLEAN' },
              tableHeaders: { type: 'ARRAY', items: { type: 'STRING' } },
              tableRows: {
                type: 'ARRAY',
                items: {
                  type: 'ARRAY',
                  items: { type: 'STRING' }
                }
              }
            },
            required: ['heading', 'subHeading', 'content', 'hasTable']
          }
        },
        bibliography: {
          type: 'ARRAY',
          items: { type: 'STRING' }
        }
      },
      required: ['documentTitle', 'preface', 'sections', 'bibliography']
    };

    try {
      setWordStepText('Menulis draf lengkap, tabel data, dan daftar isi otomatis...');
      const rawJson = await callGeminiAPI(prompt, systemInstruction, schema);
      const parsed = JSON.parse(rawJson);

      const newWordDoc = {
        meta: {
          title: parsed.documentTitle || wordForm.title,
          docType: wordForm.docType,
          author: wordForm.author,
          institution: wordForm.institution,
          year: wordForm.year
        },
        formatting: { ...wordFormatting },
        preface: parsed.preface || '',
        sections: (parsed.sections || []).map((sec, i) => ({
          id: `sec-${Date.now()}-${i}`,
          heading: sec.heading,
          subHeading: sec.subHeading,
          content: sec.content,
          image: null,
          table: sec.hasTable && sec.tableHeaders?.length
            ? { headers: sec.tableHeaders, rows: sec.tableRows || [] }
            : null
        })),
        bibliography: parsed.bibliography || []
      };

      setGeneratedWord(newWordDoc);
      setWordMode('editor');
      showNotify(`Dokumen "${newWordDoc.meta.docType}" berhasil disusun oleh AI!`, 'success');
      addLog(`Generate Word (${wordForm.docType}): ${newWordDoc.meta.title}`, 'Sukses');
    } catch (err) {
      showNotify(`Gagal menghasilkan dokumen Word: ${err.message}`, 'error');
      addLog(`Gagal Generate Word: ${err.message}`, 'Gagal');
    } finally {
      setIsGeneratingWord(false);
      setWordStepText('');
    }
  };

  // Alat Penyuntingan AI Per Bagian (Parafrase, Tata Bahasa, Kembangkan, Ringkas)
  const handleAiSectionAction = async (secIdx, actionType) => {
    if (!generatedWord) return;
    const section = generatedWord.sections[secIdx];
    setAiEditingSectionIdx(secIdx);

    const actionPrompts = {
      paraphrase: 'Lakukan parafrase akademis pada teks berikut agar kalimatnya lebih bervariasi, elegan, bebas plagiarisme, namun mempertahankan makna aslinya secara utuh.',
      grammar: 'Perbaiki tata bahasa, ejaan (EYD V), tanda baca, dan kohesi antar-kalimat pada teks berikut sesuai kaidah Bahasa Indonesia baku dan formal.',
      expand: 'Kembangkan dan perdalam penjelasan pada teks berikut dengan analisis yang lebih komprehensif, argumen logis, dan contoh aplikatif yang relevan.',
      summarize: 'Ringkas teks berikut menjadi inti sari yang padat, jelas, dan langsung ke pokok permasalahan tanpa menghilangkan poin krusial.'
    };

    try {
      const systemInstruction = 'Anda adalah Editor Bahasa Indonesia Akademik Senior. Berikan langsung hasil teks yang sudah disunting tanpa kalimat pengantar atau penutup tambahan.';
      const prompt = `${actionPrompts[actionType]}\n\nTeks asli:\n${section.content}`;
      const resultText = await callGeminiAPI(prompt, systemInstruction);

      setGeneratedWord(prev => {
        const updatedSecs = [...prev.sections];
        updatedSecs[secIdx] = { ...updatedSecs[secIdx], content: resultText.trim() };
        return { ...prev, sections: updatedSecs };
      });
      showNotify('Bagian dokumen berhasil disunting oleh AI!', 'success');
    } catch (err) {
      showNotify(`Gagal menyunting dengan AI: ${err.message}`, 'error');
    } finally {
      setAiEditingSectionIdx(null);
    }
  };

  // Ekspor ke file asli Microsoft Word (.DOCX) menggunakan library docx
  const handleDownloadDocx = async () => {
    if (!generatedWord) return;
    if (!window.docx) {
      showNotify('Library docx.js sedang dimuat, silakan coba beberapa saat lagi.', 'error');
      return;
    }

    try {
      const {
        Document, Packer, Paragraph, TextRun, HeadingLevel,
        AlignmentType, Table, TableRow, TableCell, WidthType,
        BorderStyle, PageBreak, Header, Footer, PageNumber, TableOfContents
      } = window.docx;

      const fmt = generatedWord.formatting;
      const cmToTwip = (cm) => Math.round(cm * 566.93);
      const halfPt = fmt.fontSize * 2;
      const lineSpacingTwip = Math.round(fmt.lineSpacing * 240);

      const alignMap = {
        left: AlignmentType.LEFT,
        center: AlignmentType.CENTER,
        right: AlignmentType.RIGHT,
        justify: AlignmentType.JUSTIFIED
      };
      const bodyAlignment = alignMap[fmt.textAlign] || AlignmentType.JUSTIFIED;

      // Ukuran Kertas (Twips)
      const pageSizes = {
        A4: { width: cmToTwip(21.0), height: cmToTwip(29.7) },
        F4: { width: cmToTwip(21.5), height: cmToTwip(33.0) },
        Letter: { width: cmToTwip(21.59), height: cmToTwip(27.94) }
      };
      const selectedPageSize = pageSizes[fmt.paperSize] || pageSizes.A4;

      const children = [];

      // 1. HALAMAN SAMPUL (COVER)
      children.push(
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 1200, after: 400 },
          children: [
            new TextRun({
              text: generatedWord.meta.docType.toUpperCase(),
              bold: true,
              size: (fmt.fontSize + 4) * 2,
              font: fmt.fontFamily,
              color: '1E3A8A'
            })
          ]
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 400, after: 1800 },
          children: [
            new TextRun({
              text: generatedWord.meta.title.toUpperCase(),
              bold: true,
              size: (fmt.fontSize + 6) * 2,
              font: fmt.fontFamily
            })
          ]
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 1200, after: 200 },
          children: [
            new TextRun({
              text: 'Disusun Oleh:',
              size: halfPt,
              font: fmt.fontFamily
            })
          ]
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 2400 },
          children: [
            new TextRun({
              text: generatedWord.meta.author,
              bold: true,
              size: (fmt.fontSize + 2) * 2,
              font: fmt.fontFamily
            })
          ]
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 150 },
          children: [
            new TextRun({
              text: generatedWord.meta.institution.toUpperCase(),
              bold: true,
              size: (fmt.fontSize + 2) * 2,
              font: fmt.fontFamily
            })
          ]
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [
            new TextRun({
              text: generatedWord.meta.year,
              bold: true,
              size: (fmt.fontSize + 2) * 2,
              font: fmt.fontFamily
            }),
            new PageBreak()
          ]
        })
      );

      // 2. KATA PENGANTAR
      if (generatedWord.preface) {
        children.push(
          new Paragraph({
            heading: HeadingLevel.HEADING_1,
            alignment: AlignmentType.CENTER,
            spacing: { before: 200, after: 300 },
            children: [
              new TextRun({
                text: 'KATA PENGANTAR',
                bold: true,
                size: (fmt.fontSize + 2) * 2,
                font: fmt.fontFamily
              })
            ]
          })
        );

        generatedWord.preface.split('\n\n').forEach(p => {
          if (p.trim()) {
            children.push(
              new Paragraph({
                alignment: bodyAlignment,
                spacing: { line: lineSpacingTwip, after: 200 },
                indent: { firstLine: 567 },
                children: [
                  new TextRun({
                    text: p.trim(),
                    size: halfPt,
                    font: fmt.fontFamily
                  })
                ]
              })
            );
          }
        });

        children.push(new Paragraph({ children: [new PageBreak()] }));
      }

      // 3. DAFTAR ISI OTOMATIS
      children.push(
        new Paragraph({
          heading: HeadingLevel.HEADING_1,
          alignment: AlignmentType.CENTER,
          spacing: { before: 200, after: 300 },
          children: [
            new TextRun({
              text: 'DAFTAR ISI',
              bold: true,
              size: (fmt.fontSize + 2) * 2,
              font: fmt.fontFamily
            })
          ]
        }),
        new TableOfContents('Daftar Isi', {
          hyperlink: true,
          headingStyleRange: '1-3'
        }),
        new Paragraph({
          spacing: { before: 200, after: 200 },
          children: [
            new TextRun({
              text: '(Klik kanan pada Daftar Isi di Microsoft Word lalu pilih "Update Field" untuk memperbarui nomor halaman otomatis)',
              italics: true,
              size: 18,
              color: '64748B',
              font: fmt.fontFamily
            }),
            new PageBreak()
          ]
        })
      );

      // 4. BAB & SUB-BAB KONTEN UTAMA
      generatedWord.sections.forEach((sec) => {
        children.push(
          new Paragraph({
            heading: HeadingLevel.HEADING_1,
            alignment: AlignmentType.CENTER,
            spacing: { before: 300, after: 200 },
            children: [
              new TextRun({
                text: sec.heading.toUpperCase(),
                bold: true,
                size: (fmt.fontSize + 2) * 2,
                font: fmt.fontFamily,
                color: '0F172A'
              })
            ]
          })
        );

        if (sec.subHeading) {
          children.push(
            new Paragraph({
              heading: HeadingLevel.HEADING_2,
              alignment: AlignmentType.LEFT,
              spacing: { before: 200, after: 150 },
              children: [
                new TextRun({
                  text: sec.subHeading,
                  bold: true,
                  size: halfPt,
                  font: fmt.fontFamily
                })
              ]
            })
          );
        }

        // Paragraf isi
        (sec.content || '').split('\n\n').forEach(para => {
          if (para.trim()) {
            children.push(
              new Paragraph({
                alignment: bodyAlignment,
                spacing: { line: lineSpacingTwip, after: 180 },
                indent: { firstLine: 567 },
                children: [
                  new TextRun({
                    text: para.trim(),
                    size: halfPt,
                    font: fmt.fontFamily
                  })
                ]
              })
            );
          }
        });

        // Tabel jika tersedia
        if (sec.table && sec.table.headers?.length) {
          const headerRow = new TableRow({
            tableHeader: true,
            children: sec.table.headers.map(h => new TableCell({
              shading: { fill: '1E3A8A' },
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  children: [
                    new TextRun({
                      text: h,
                      bold: true,
                      color: 'FFFFFF',
                      size: (fmt.fontSize - 1) * 2,
                      font: fmt.fontFamily
                    })
                  ]
                })
              ]
            }))
          });

          const bodyRows = (sec.table.rows || []).map(row => new TableRow({
            children: row.map(cellVal => new TableCell({
              children: [
                new Paragraph({
                  children: [
                    new TextRun({
                      text: String(cellVal),
                      size: (fmt.fontSize - 1) * 2,
                      font: fmt.fontFamily
                    })
                  ]
                })
              ]
            }))
          }));

          children.push(
            new Paragraph({ spacing: { before: 150 }, children: [] }),
            new Table({
              width: { size: 100, type: WidthType.PERCENTAGE },
              rows: [headerRow, ...bodyRows]
            }),
            new Paragraph({ spacing: { after: 200 }, children: [] })
          );
        }
      });

      // 5. DAFTAR PUSTAKA
      if (generatedWord.bibliography?.length) {
        children.push(
          new Paragraph({ children: [new PageBreak()] }),
          new Paragraph({
            heading: HeadingLevel.HEADING_1,
            alignment: AlignmentType.CENTER,
            spacing: { before: 200, after: 300 },
            children: [
              new TextRun({
                text: 'DAFTAR PUSTAKA',
                bold: true,
                size: (fmt.fontSize + 2) * 2,
                font: fmt.fontFamily
              })
            ]
          })
        );

        generatedWord.bibliography.forEach(ref => {
          children.push(
            new Paragraph({
              alignment: AlignmentType.LEFT,
              spacing: { line: lineSpacingTwip, after: 150 },
              indent: { left: 567, hanging: 567 },
              children: [
                new TextRun({
                  text: ref,
                  size: halfPt,
                  font: fmt.fontFamily
                })
              ]
            })
          );
        });
      }

      const doc = new Document({
        features: { updateFields: true },
        sections: [{
          properties: {
            page: {
              size: selectedPageSize,
              margin: {
                top: cmToTwip(fmt.marginTop),
                bottom: cmToTwip(fmt.marginBottom),
                left: cmToTwip(fmt.marginLeft),
                right: cmToTwip(fmt.marginRight)
              }
            }
          },
          headers: {
            default: new Header({
              children: [
                new Paragraph({
                  alignment: AlignmentType.RIGHT,
                  children: [
                    new TextRun({
                      text: fmt.headerText || '',
                      size: 18,
                      color: '64748B',
                      font: fmt.fontFamily
                    })
                  ]
                })
              ]
            })
          },
          footers: {
            default: new Footer({
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  children: [
                    new TextRun({
                      text: `${fmt.footerText || ''}   ${fmt.showPageNumbers ? '|   Halaman ' : ''}`,
                      size: 18,
                      color: '64748B',
                      font: fmt.fontFamily
                    }),
                    ...(fmt.showPageNumbers ? [new TextRun({ children: [PageNumber.CURRENT], size: 18, bold: true })] : [])
                  ]
                })
              ]
            })
          },
          children
        }]
      });

      const blob = await Packer.toBlob(doc);
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      const safeFileName = generatedWord.meta.title.replace(/[^a-zA-Z0-9-_ ]/g, '').trim().slice(0, 50) || 'Dokumen_Rivora_AI';
      link.href = url;
      link.download = `${safeFileName}.docx`;
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      URL.revokeObjectURL(url);

      showNotify(`Dokumen "${safeFileName}.docx" berhasil diunduh!`, 'success');
      addLog(`Unduh DOCX: ${safeFileName}.docx`, 'Sukses');
    } catch (err) {
      showNotify(`Gagal mengekspor DOCX: ${err.message}`, 'error');
    }
  };

  // ============================================================================
  // FUNGSI SIMPAN KE RIWAYAT & RIWAYAT DOKUMEN
  // ============================================================================

  const [historySearch, setHistorySearch] = useState('');
  const [historyFilter, setHistoryFilter] = useState('ALL');

  const saveCurrentToHistory = (type) => {
    if (type === 'PPT' && generatedPpt) {
      const entry = {
        id: `ppt-${Date.now()}`,
        title: generatedPpt.meta.title,
        type: 'PPT',
        subType: PPT_TEMPLATES.find(t => t.id === generatedPpt.meta.templateId)?.name || 'Presentasi',
        createdAt: new Date().toLocaleString('id-ID', { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' }),
        author: generatedPpt.meta.author,
        data: JSON.parse(JSON.stringify(generatedPpt))
      };
      setDocumentsHistory(prev => [entry, ...prev]);
      showNotify('Presentasi berhasil disimpan ke Riwayat Dokumen!', 'success');
      addLog(`Simpan PPT ke Riwayat: ${entry.title}`, 'Sukses');
    } else if (type === 'WORD' && generatedWord) {
      const entry = {
        id: `word-${Date.now()}`,
        title: generatedWord.meta.title,
        type: 'WORD',
        subType: generatedWord.meta.docType,
        createdAt: new Date().toLocaleString('id-ID', { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' }),
        author: generatedWord.meta.author,
        data: JSON.parse(JSON.stringify(generatedWord))
      };
      setDocumentsHistory(prev => [entry, ...prev]);
      showNotify('Dokumen Word berhasil disimpan ke Riwayat Dokumen!', 'success');
      addLog(`Simpan Word ke Riwayat: ${entry.title}`, 'Sukses');
    }
  };

  const openDocumentFromHistory = (docItem) => {
    if (docItem.type === 'PPT') {
      setGeneratedPpt(JSON.parse(JSON.stringify(docItem.data)));
      setSelectedSlideIdx(0);
      setPptMode('editor');
      setActiveMenu('ppt');
      showNotify(`Membuka presentasi "${docItem.title}" di Editor.`, 'info');
    } else {
      setGeneratedWord(JSON.parse(JSON.stringify(docItem.data)));
      setWordMode('editor');
      setActiveMenu('word');
      showNotify(`Membuka dokumen "${docItem.title}" di Editor.`, 'info');
    }
  };

  // ============================================================================
  // STATE ADMIN PANEL (DILINDUNGI AUTENTIKASI)
  // ============================================================================

  const [isAdminAuthenticated, setIsAdminAuthenticated] = useState(false);
  const [adminPasswordInput, setAdminPasswordInput] = useState('');
  const [adminSettings, setAdminSettings] = useState({
    dailyLimitPerUser: 50,
    maxStorageMB: 2048,
    allowGuestAccess: true,
    maintenanceMode: false
  });
  const [usersList, setUsersList] = useState([
    { id: 1, name: 'Dr. Ardiansyah Pratama', email: 'ardiansyah@rivora.id', role: 'Administrator', docsCount: 18, status: 'Aktif' },
    { id: 2, name: 'Siti Rahmawati, M.Kom', email: 'siti.rahma@rivora.id', role: 'Dosen / Peneliti', docsCount: 12, status: 'Aktif' },
    { id: 3, name: 'Budi Santoso', email: 'budi.s@mahasiswa.ac.id', role: 'Pengguna Standar', docsCount: 5, status: 'Aktif' },
  ]);

  const handleAdminLogin = (e) => {
    e.preventDefault();
    if (adminPasswordInput === 'admin123' || adminPasswordInput === 'rivora2026') {
      setIsAdminAuthenticated(true);
      setAdminPasswordInput('');
      showNotify('Autentikasi Administrator berhasil.', 'success');
      addLog('Login ke Admin Panel', 'Sukses', 'Administrator');
    } else {
      showNotify('Kata sandi Administrator salah! (Gunakan: admin123)', 'error');
      addLog('Percobaan login Admin Panel gagal', 'Peringatan', 'Unknown');
    }
  };

  // ============================================================================
  // RENDER MENU NAVIGASI
  // ============================================================================

  const navItems = [
    { id: 'dashboard', label: 'Dashboard', icon: LayoutDashboard },
    { id: 'ppt', label: 'Generator PowerPoint', icon: Presentation, badge: 'PPTX' },
    { id: 'word', label: 'Generator Word', icon: FileText, badge: 'DOCX' },
    { id: 'history', label: 'Riwayat Dokumen', icon: History, count: documentsHistory.length },
    { id: 'templates', label: 'Template Dokumen', icon: LayoutTemplate },
    { id: 'api', label: 'Pengaturan API Key', icon: KeyRound },
    { id: 'guide', label: 'Panduan Penggunaan', icon: BookOpen },
    { id: 'admin', label: 'Admin Panel', icon: ShieldCheck },
  ];

  const totalPptDocs = documentsHistory.filter(d => d.type === 'PPT').length;
  const totalWordDocs = documentsHistory.filter(d => d.type === 'WORD').length;

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 flex flex-col md:flex-row font-sans">
      {/* STYLE PRINT UNTUK PDF */}
      <style>{`
        @media print {
          .no-print { display: none !important; }
          .print-area {
            box-shadow: none !important;
            border: none !important;
            width: 100% !important;
            margin: 0 !important;
            padding: 0 !important;
          }
          body { background: white !important; }
        }
      `}</style>

      {/* NOTIFIKASI TOAST */}
      {notification && (
        <div className="fixed bottom-5 right-5 z-50 max-w-md animate-bounce no-print">
          <div className={`flex items-center gap-3 px-4 py-3 rounded-xl shadow-2xl border text-sm font-medium ${
            notification.type === 'success' ? 'bg-emerald-950 text-emerald-100 border-emerald-700' :
            notification.type === 'error' ? 'bg-rose-950 text-rose-100 border-rose-700' :
            'bg-slate-900 text-white border-indigo-600'
          }`}>
            {notification.type === 'success' && <CheckCircle2 className="w-5 h-5 text-emerald-400 shrink-0" />}
            {notification.type === 'error' && <XCircle className="w-5 h-5 text-rose-400 shrink-0" />}
            {notification.type === 'info' && <Sparkles className="w-5 h-5 text-purple-400 shrink-0" />}
            <span>{notification.message}</span>
          </div>
        </div>
      )}

      {/* OVERLAY MOBILE SIDEBAR */}
      {sidebarOpen && (
        <div
          className="fixed inset-0 bg-slate-950/60 backdrop-blur-xs z-30 md:hidden no-print"
          onClick={() => setSidebarOpen(false)}
        />
      )}

      {/* SIDEBAR NAVIGASI KIRI (NAVY & UNGU) */}
      <aside className={`fixed md:sticky top-0 left-0 z-40 h-screen w-72 bg-[#0B1120] text-slate-200 flex flex-col border-r border-slate-800/80 transition-transform duration-300 no-print ${
        sidebarOpen ? 'translate-x-0' : '-translate-x-full md:translate-x-0'
      }`}>
        {/* Brand Logo */}
        <div className="p-5 border-b border-slate-800/80 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 rounded-xl bg-gradient-to-br from-indigo-500 via-purple-600 to-blue-700 flex items-center justify-center shadow-lg shadow-purple-900/40">
              <Sparkles className="w-5 h-5 text-white" />
            </div>
            <div>
              <h1 className="font-bold text-white tracking-tight text-sm leading-tight">{appIdentity.name}</h1>
              <span className="text-[11px] font-semibold tracking-wider text-purple-400 uppercase">{appIdentity.subtitle}</span>
            </div>
          </div>
          <button onClick={() => setSidebarOpen(false)} className="md:hidden text-slate-400 hover:text-white p-1">
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Status AI Singkat di Sidebar */}
        <div className="px-4 pt-4">
          <div className="bg-slate-900/90 border border-slate-800 rounded-xl p-3 flex items-center justify-between">
            <div className="flex items-center gap-2.5">
              <span className={`w-2.5 h-2.5 rounded-full ${apiStatus.connected ? 'bg-emerald-400 animate-pulse' : 'bg-rose-500'}`} />
              <div>
                <p className="text-xs font-semibold text-white">Gemini AI Engine</p>
                <p className="text-[10px] text-slate-400 truncate max-w-[135px]">{selectedModel}</p>
              </div>
            </div>
            <button
              onClick={() => setActiveMenu('api')}
              className="text-[11px] text-purple-400 hover:text-purple-300 font-medium"
            >
              Atur
            </button>
          </div>
        </div>

        {/* Menu Navigasi */}
        <nav className="flex-1 px-3 py-4 space-y-1 overflow-y-auto">
          {navItems.map((item) => {
            const Icon = item.icon;
            const isActive = activeMenu === item.id;
            return (
              <button
                key={item.id}
                onClick={() => {
                  setActiveMenu(item.id);
                  setSidebarOpen(false);
                }}
                className={`w-full flex items-center justify-between px-3.5 py-2.5 rounded-xl text-sm font-medium transition-all ${
                  isActive
                    ? 'bg-gradient-to-r from-indigo-600 to-purple-600 text-white shadow-md shadow-indigo-950/50'
                    : 'text-slate-300 hover:bg-slate-800/70 hover:text-white'
                }`}
              >
                <div className="flex items-center gap-3">
                  <Icon className={`w-4 h-4 ${isActive ? 'text-white' : 'text-indigo-400'}`} />
                  <span>{item.label}</span>
                </div>
                {item.badge && (
                  <span className={`text-[10px] px-1.5 py-0.5 rounded-md font-bold ${
                    isActive ? 'bg-white/20 text-white' : 'bg-indigo-950 text-indigo-300 border border-indigo-800/60'
                  }`}>
                    {item.badge}
                  </span>
                )}
                {typeof item.count === 'number' && (
                  <span className="text-xs bg-slate-800 text-slate-300 px-2 py-0.5 rounded-full">
                    {item.count}
                  </span>
                )}
              </button>
            );
          })}
        </nav>

        {/* Footer Sidebar */}
        <div className="p-4 border-t border-slate-800/80 text-xs text-slate-400">
          <div className="flex items-center justify-between mb-1">
            <span>Engine Ekspor:</span>
            <span className="text-emerald-400 font-medium">
              {libsLoaded.pptx && libsLoaded.docx ? 'PPTX & DOCX Siap' : 'Memuat Library...'}
            </span>
          </div>
          <p className="text-[11px] text-slate-500">v2.6 Enterprise • Gemini Powered</p>
        </div>
      </aside>

      {/* AREA KONTEN UTAMA */}
      <div className="flex-1 flex flex-col min-w-0">
        {/* HEADER TOP BAR */}
        <header className="sticky top-0 z-20 bg-white/95 backdrop-blur-md border-b border-slate-200 px-4 md:px-8 py-3.5 flex items-center justify-between no-print">
          <div className="flex items-center gap-3">
            <button
              onClick={() => setSidebarOpen(true)}
              className="md:hidden p-2 rounded-lg bg-slate-100 text-slate-700 hover:bg-slate-200"
            >
              <Menu className="w-5 h-5" />
            </button>
            <div>
              <div className="flex items-center gap-2">
                <span className="font-extrabold text-slate-900 text-base md:text-lg tracking-tight">
                  {appIdentity.subtitle}
                </span>
                <span className="hidden sm:inline-flex items-center px-2 py-0.5 rounded-full text-xs font-semibold bg-purple-100 text-purple-800">
                  Terpadu
                </span>
              </div>
              <p className="text-xs text-slate-500 hidden sm:block">
                Generator Otomatis Microsoft PowerPoint (.PPTX) & Microsoft Word (.DOCX)
              </p>
            </div>
          </div>

          <div className="flex items-center gap-3">
            <button
              onClick={() => setActiveMenu('api')}
              title="Pengaturan API & Model"
              className="p-2 rounded-xl border border-slate-200 text-slate-600 hover:bg-slate-100 hover:text-indigo-700 transition-colors"
            >
              <Settings className="w-4 h-4" />
            </button>
            <div className="flex items-center gap-2.5 pl-3 border-l border-slate-200">
              <div className="w-9 h-9 rounded-full bg-gradient-to-tr from-indigo-900 to-purple-600 text-white flex items-center justify-center font-bold text-xs shadow-sm">
                AP
              </div>
              <div className="hidden lg:block text-left">
                <p className="text-xs font-bold text-slate-800 leading-none">{appIdentity.userName}</p>
                <p className="text-[11px] text-slate-500 mt-0.5">{appIdentity.userRole}</p>
              </div>
            </div>
          </div>
        </header>

        {/* BODY WORKSPACE */}
        <main className="flex-1 p-4 md:p-8 max-w-7xl w-full mx-auto">

          {/* ================================================================
              1. HALAMAN DASHBOARD UTAMA
             ================================================================ */}
          {activeMenu === 'dashboard' && (
            <div className="space-y-8">
              {/* Banner Selamat Datang */}
              <div className="rounded-2xl bg-gradient-to-r from-[#0F172A] via-[#1E1B4B] to-[#4C1D95] text-white p-6 md:p-8 shadow-xl relative overflow-hidden">
                <div className="relative z-10 max-w-2xl">
                  <div className="inline-flex items-center gap-2 px-3 py-1 rounded-full bg-white/10 border border-white/15 text-xs font-medium text-purple-200 mb-4">
                    <Sparkles className="w-3.5 h-3.5 text-purple-300" />
                    <span>Ditenagai Google Gemini AI & Native Office Engine</span>
                  </div>
                  <h2 className="text-2xl md:text-3xl font-extrabold tracking-tight mb-2">
                    Selamat Datang di {appIdentity.name}
                  </h2>
                  <p className="text-slate-300 text-sm md:text-base leading-relaxed">
                    Susun presentasi PowerPoint profesional dan dokumen Microsoft Word akademis maupun resmi dalam hitungan detik. Hasil dapat langsung diedit dan diunduh sebagai file asli <strong>.PPTX</strong> dan <strong>.DOCX</strong>.
                  </p>
                </div>
                <div className="hidden lg:block absolute right-8 bottom-0 opacity-15">
                  <Layers className="w-56 h-56 text-purple-300" />
                </div>
              </div>

              {/* DUA KARTU UTAMA PALING MENONJOL */}
              <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                {/* CARD 1 - GENERATE POWERPOINT */}
                <div className="group bg-white rounded-2xl border-2 border-indigo-100 hover:border-indigo-500 p-6 md:p-7 shadow-sm hover:shadow-xl transition-all flex flex-col justify-between">
                  <div>
                    <div className="w-14 h-14 rounded-2xl bg-indigo-950 text-white flex items-center justify-center mb-5 group-hover:scale-105 transition-transform shadow-md">
                      <Presentation className="w-7 h-7 text-purple-300" />
                    </div>
                    <div className="flex items-center gap-2 mb-2">
                      <h3 className="text-xl font-extrabold text-slate-900">GENERATE POWERPOINT</h3>
                      <span className="text-xs font-bold px-2.5 py-0.5 rounded-full bg-indigo-100 text-indigo-800">.PPTX</span>
                    </div>
                    <p className="text-slate-600 text-sm leading-relaxed mb-6">
                      Buat slide presentasi lengkap otomatis dengan struktur sistematis, poin ringkas, rekomendasi visual, catatan pembicara (speaker notes), serta 10 tema desain korporat & akademik.
                    </p>
                  </div>
                  <button
                    onClick={() => setActiveMenu('ppt')}
                    className="w-full py-3.5 px-5 rounded-xl bg-gradient-to-r from-[#0F172A] to-indigo-800 hover:from-indigo-800 hover:to-purple-700 text-white font-bold text-sm tracking-wide flex items-center justify-center gap-2 shadow-lg shadow-indigo-900/20 transition-all cursor-pointer"
                  >
                    <Presentation className="w-4 h-4" />
                    <span>BUAT PPT SEKARANG</span>
                    <ChevronRight className="w-4 h-4" />
                  </button>
                </div>

                {/* CARD 2 - GENERATE WORD */}
                <div className="group bg-white rounded-2xl border-2 border-purple-100 hover:border-purple-500 p-6 md:p-7 shadow-sm hover:shadow-xl transition-all flex flex-col justify-between">
                  <div>
                    <div className="w-14 h-14 rounded-2xl bg-purple-900 text-white flex items-center justify-center mb-5 group-hover:scale-105 transition-transform shadow-md">
                      <FileText className="w-7 h-7 text-indigo-200" />
                    </div>
                    <div className="flex items-center gap-2 mb-2">
                      <h3 className="text-xl font-extrabold text-slate-900">GENERATE WORD</h3>
                      <span className="text-xs font-bold px-2.5 py-0.5 rounded-full bg-purple-100 text-purple-800">.DOCX</span>
                    </div>
                    <p className="text-slate-600 text-sm leading-relaxed mb-6">
                      Susun 18 jenis dokumen resmi & ilmiah (Makalah, Skripsi, Proposal, RPS, Modul, SOP, Surat Resmi) lengkap dengan halaman sampul, daftar isi otomatis, tabel, dan pengaturan margin/kertas.
                    </p>
                  </div>
                  <button
                    onClick={() => setActiveMenu('word')}
                    className="w-full py-3.5 px-5 rounded-xl bg-gradient-to-r from-purple-700 to-indigo-700 hover:from-purple-600 hover:to-indigo-600 text-white font-bold text-sm tracking-wide flex items-center justify-center gap-2 shadow-lg shadow-purple-900/20 transition-all cursor-pointer"
                  >
                    <FileText className="w-4 h-4" />
                    <span>BUAT WORD SEKARANG</span>
                    <ChevronRight className="w-4 h-4" />
                  </button>
                </div>
              </div>

              {/* STATISTIK PENGGUNAAN & STATUS KONEKSI AI */}
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
                <div className="bg-white p-5 rounded-2xl border border-slate-200 shadow-xs">
                  <p className="text-xs font-semibold text-slate-500 uppercase">Total Presentasi (PPTX)</p>
                  <div className="mt-2 flex items-end justify-between">
                    <span className="text-3xl font-extrabold text-slate-900">{totalPptDocs}</span>
                    <span className="text-xs font-medium text-indigo-600 bg-indigo-50 px-2 py-1 rounded-lg">Siap Unduh</span>
                  </div>
                </div>
                <div className="bg-white p-5 rounded-2xl border border-slate-200 shadow-xs">
                  <p className="text-xs font-semibold text-slate-500 uppercase">Total Dokumen (DOCX)</p>
                  <div className="mt-2 flex items-end justify-between">
                    <span className="text-3xl font-extrabold text-slate-900">{totalWordDocs}</span>
                    <span className="text-xs font-medium text-purple-600 bg-purple-50 px-2 py-1 rounded-lg">Terformat</span>
                  </div>
                </div>
                <div className="bg-white p-5 rounded-2xl border border-slate-200 shadow-xs">
                  <p className="text-xs font-semibold text-slate-500 uppercase">Template Tersedia</p>
                  <div className="mt-2 flex items-end justify-between">
                    <span className="text-3xl font-extrabold text-slate-900">{PPT_TEMPLATES.length + WORD_DOC_TYPES.length}</span>
                    <span className="text-xs font-medium text-slate-600 bg-slate-100 px-2 py-1 rounded-lg">10 PPT • 18 Word</span>
                  </div>
                </div>
                <div className="bg-white p-5 rounded-2xl border border-slate-200 shadow-xs">
                  <p className="text-xs font-semibold text-slate-500 uppercase">Status Koneksi AI</p>
                  <div className="mt-2 flex items-center justify-between">
                    <div className="flex items-center gap-2">
                      <span className={`w-3 h-3 rounded-full ${apiStatus.connected ? 'bg-emerald-500' : 'bg-rose-500'}`} />
                      <span className="text-sm font-bold text-slate-900">{apiStatus.connected ? 'Aktif' : 'Terputus'}</span>
                    </div>
                    <button onClick={() => setActiveMenu('api')} className="text-xs text-indigo-600 font-semibold hover:underline">
                      Konfigurasi
                    </button>
                  </div>
                </div>
              </div>

              {/* DOKUMEN TERAKHIR DIBUAT & TEMPLATE POPULER */}
              <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
                {/* Dokumen Terakhir */}
                <div className="lg:col-span-2 bg-white rounded-2xl border border-slate-200 p-6 shadow-xs">
                  <div className="flex items-center justify-between mb-4">
                    <h3 className="font-bold text-slate-900 flex items-center gap-2">
                      <History className="w-4 h-4 text-indigo-600" />
                      <span>Dokumen Terakhir Dibuat</span>
                    </h3>
                    <button onClick={() => setActiveMenu('history')} className="text-xs font-semibold text-indigo-600 hover:underline">
                      Lihat Semua
                    </button>
                  </div>
                  <div className="space-y-3">
                    {documentsHistory.slice(0, 4).map(doc => (
                      <div key={doc.id} className="flex items-center justify-between p-3.5 rounded-xl bg-slate-50 hover:bg-indigo-50/50 border border-slate-200/80 transition-colors">
                        <div className="flex items-center gap-3 min-w-0">
                          <div className={`w-10 h-10 rounded-lg flex items-center justify-center shrink-0 ${
                            doc.type === 'PPT' ? 'bg-indigo-100 text-indigo-700' : 'bg-purple-100 text-purple-700'
                          }`}>
                            {doc.type === 'PPT' ? <Presentation className="w-5 h-5" /> : <FileText className="w-5 h-5" />}
                          </div>
                          <div className="min-w-0">
                            <p className="text-sm font-bold text-slate-900 truncate">{doc.title}</p>
                            <p className="text-xs text-slate-500">{doc.subType} • {doc.createdAt}</p>
                          </div>
                        </div>
                        <button
                          onClick={() => openDocumentFromHistory(doc)}
                          className="ml-3 px-3 py-1.5 rounded-lg bg-white border border-slate-300 text-xs font-semibold text-slate-700 hover:border-indigo-500 hover:text-indigo-700 shrink-0"
                        >
                          Buka & Edit
                        </button>
                      </div>
                    ))}
                  </div>
                </div>

                {/* Template Populer & Panduan Singkat */}
                <div className="bg-white rounded-2xl border border-slate-200 p-6 shadow-xs flex flex-col justify-between">
                  <div>
                    <h3 className="font-bold text-slate-900 flex items-center gap-2 mb-4">
                      <LayoutTemplate className="w-4 h-4 text-purple-600" />
                      <span>Template Populer</span>
                    </h3>
                    <div className="space-y-2.5">
                      {[
                        { title: 'Academic Presentation', type: 'PPT', desc: 'Cocok untuk sidang, kuliah & seminar' },
                        { title: 'Proposal Penelitian & Skripsi', type: 'WORD', desc: 'Format BAB I-III & Daftar Pustaka' },
                        { title: 'Rencana Pembelajaran Semester (RPS)', type: 'WORD', desc: 'Standar kurikulum pendidikan tinggi' },
                        { title: 'Professional Corporate', type: 'PPT', desc: 'Laporan eksekutif & pitch bisnis' }
                      ].map((tpl, i) => (
                        <div
                          key={i}
                          onClick={() => setActiveMenu(tpl.type === 'PPT' ? 'ppt' : 'word')}
                          className="p-3 rounded-xl border border-slate-200 hover:border-purple-400 cursor-pointer transition-all"
                        >
                          <div className="flex items-center justify-between">
                            <span className="text-xs font-bold text-slate-800">{tpl.title}</span>
                            <span className={`text-[10px] font-bold px-2 py-0.5 rounded ${
                              tpl.type === 'PPT' ? 'bg-indigo-100 text-indigo-800' : 'bg-purple-100 text-purple-800'
                            }`}>{tpl.type}</span>
                          </div>
                          <p className="text-[11px] text-slate-500 mt-1">{tpl.desc}</p>
                        </div>
                      ))}
                    </div>
                  </div>
                  <button
                    onClick={() => setActiveMenu('guide')}
                    className="mt-4 w-full py-2.5 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-bold flex items-center justify-center gap-2"
                  >
                    <BookOpen className="w-4 h-4" />
                    <span>Baca Panduan Lengkap</span>
                  </button>
                </div>
              </div>
            </div>
          )}

          {/* ================================================================
              2. GENERATOR POWERPOINT (.PPTX) + EDITOR + PREVIEW
             ================================================================ */}
          {activeMenu === 'ppt' && (
            <div className="space-y-6">
              {/* Sub-navigasi Mode PPT */}
              <div className="flex flex-wrap items-center justify-between gap-4 bg-white p-4 rounded-2xl border border-slate-200 shadow-xs no-print">
                <div className="flex items-center gap-2">
                  <button
                    onClick={() => setPptMode('form')}
                    className={`px-4 py-2 rounded-xl text-xs font-bold transition-all ${
                      pptMode === 'form' ? 'bg-indigo-950 text-white' : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                    }`}
                  >
                    1. Formulir Konfigurasi PPT
                  </button>
                  <button
                    disabled={!generatedPpt}
                    onClick={() => setPptMode('editor')}
                    className={`px-4 py-2 rounded-xl text-xs font-bold transition-all disabled:opacity-40 ${
                      pptMode === 'editor' ? 'bg-indigo-950 text-white' : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                    }`}
                  >
                    2. Editor Slide Interaktif
                  </button>
                  <button
                    disabled={!generatedPpt}
                    onClick={() => setPptMode('preview')}
                    className={`px-4 py-2 rounded-xl text-xs font-bold transition-all disabled:opacity-40 ${
                      pptMode === 'preview' ? 'bg-indigo-950 text-white' : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                    }`}
                  >
                    3. Preview & Ekspor
                  </button>
                </div>

                {generatedPpt && (
                  <div className="flex flex-wrap items-center gap-2">
                    <button
                      onClick={() => saveCurrentToHistory('PPT')}
                      className="px-3.5 py-2 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-800 text-xs font-bold flex items-center gap-1.5"
                    >
                      <Save className="w-3.5 h-3.5" />
                      <span>Simpan Riwayat</span>
                    </button>
                    <button
                      onClick={() => { setPptMode('preview'); setTimeout(() => window.print(), 300); }}
                      className="px-3.5 py-2 rounded-xl bg-purple-100 hover:bg-purple-200 text-purple-900 text-xs font-bold flex items-center gap-1.5"
                    >
                      <Printer className="w-3.5 h-3.5" />
                      <span>Download PDF</span>
                    </button>
                    <button
                      onClick={handleDownloadPptx}
                      className="px-4 py-2 rounded-xl bg-gradient-to-r from-indigo-700 to-purple-700 hover:from-indigo-600 hover:to-purple-600 text-white text-xs font-bold flex items-center gap-1.5 shadow-md"
                    >
                      <Download className="w-3.5 h-3.5" />
                      <span>Download PowerPoint (.PPTX)</span>
                    </button>
                  </div>
                )}
              </div>

              {/* INDIKATOR PROSES AI */}
              {isGeneratingPpt && (
                <div className="bg-indigo-950 text-white p-8 rounded-2xl shadow-xl flex flex-col items-center justify-center text-center space-y-4">
                  <Loader2 className="w-12 h-12 text-purple-400 animate-spin" />
                  <div>
                    <h3 className="text-lg font-bold">AI Sedang Menyusun Presentasi Anda...</h3>
                    <p className="text-sm text-indigo-200 mt-1">{pptStepText}</p>
                  </div>
                </div>
              )}

              {/* MODE 1: FORMULIR PEMBUATAN PPT */}
              {!isGeneratingPpt && pptMode === 'form' && (
                <form onSubmit={handleGeneratePpt} className="bg-white rounded-2xl border border-slate-200 p-6 md:p-8 shadow-xs space-y-6">
                  <div className="border-b border-slate-200 pb-4">
                    <h2 className="text-xl font-extrabold text-slate-900">Generator Presentasi PowerPoint AI</h2>
                    <p className="text-xs text-slate-500 mt-1">Lengkapi parameter di bawah ini agar Gemini AI menyusun struktur presentasi yang presisi dan siap pakai.</p>
                  </div>

                  <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1.5">Judul Presentasi *</label>
                      <input
                        type="text"
                        required
                        placeholder="Contoh: Implementasi Kecerdasan Buatan dalam Pelayanan Kesehatan"
                        value={pptForm.title}
                        onChange={e => setPptForm({ ...pptForm, title: e.target.value })}
                        className="w-full px-4 py-2.5 rounded-xl border border-slate-300 text-sm focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1.5">Topik atau Materi Utama *</label>
                      <input
                        type="text"
                        required
                        placeholder="Contoh: Diagnosis medis berbasis visi komputer, etika data pasien, studi kasus"
                        value={pptForm.topic}
                        onChange={e => setPptForm({ ...pptForm, topic: e.target.value })}
                        className="w-full px-4 py-2.5 rounded-xl border border-slate-300 text-sm focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none"
                      />
                    </div>

                    <div className="md:col-span-2">
                      <label className="block text-xs font-bold text-slate-700 mb-1.5">Deskripsi atau Instruksi Tambahan</label>
                      <textarea
                        rows={3}
                        placeholder="Tuliskan poin wajib, studi kasus spesifik, atau gaya penyampaian yang diinginkan..."
                        value={pptForm.description}
                        onChange={e => setPptForm({ ...pptForm, description: e.target.value })}
                        className="w-full px-4 py-2.5 rounded-xl border border-slate-300 text-sm focus:ring-2 focus:ring-indigo-500 outline-none"
                      />
                    </div>

                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1.5">Tujuan Presentasi</label>
                      <input
                        type="text"
                        value={pptForm.purpose}
                        onChange={e => setPptForm({ ...pptForm, purpose: e.target.value })}
                        className="w-full px-4 py-2.5 rounded-xl border border-slate-300 text-sm focus:ring-2 focus:ring-indigo-500 outline-none"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1.5">Sasaran Audiens</label>
                      <input
                        type="text"
                        value={pptForm.audience}
                        onChange={e => setPptForm({ ...pptForm, audience: e.target.value })}
                        className="w-full px-4 py-2.5 rounded-xl border border-slate-300 text-sm focus:ring-2 focus:ring-indigo-500 outline-none"
                      />
                    </div>

                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1.5">Jumlah Slide</label>
                      <div className="flex gap-2">
                        <select
                          value={pptForm.slideCount}
                          onChange={e => setPptForm({ ...pptForm, slideCount: e.target.value })}
                          className="flex-1 px-4 py-2.5 rounded-xl border border-slate-300 text-sm bg-white focus:ring-2 focus:ring-indigo-500 outline-none"
                        >
                          <option value={5}>5 Slide (Ringkas)</option>
                          <option value={6}>6 Slide (Standar)</option>
                          <option value={10}>10 Slide (Komprehensif)</option>
                          <option value={15}>15 Slide (Mendalam)</option>
                          <option value={20}>20 Slide (Seminar Panjang)</option>
                          <option value={25}>25 Slide (Kuliah Lengkap)</option>
                          <option value={30}>30 Slide (Workshop)</option>
                          <option value="custom">Sesuai Keinginan (Custom)</option>
                        </select>
                        {pptForm.slideCount === 'custom' && (
                          <input
                            type="number"
                            min={3}
                            max={35}
                            placeholder="Jml"
                            value={pptForm.customSlideCount}
                            onChange={e => setPptForm({ ...pptForm, customSlideCount: e.target.value })}
                            className="w-24 px-3 py-2.5 rounded-xl border border-slate-300 text-sm"
                          />
                        )}
                      </div>
                    </div>

                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1.5">Bahasa Presentasi</label>
                      <select
                        value={pptForm.language}
                        onChange={e => setPptForm({ ...pptForm, language: e.target.value })}
                        className="w-full px-4 py-2.5 rounded-xl border border-slate-300 text-sm bg-white"
                      >
                        <option>Bahasa Indonesia (Formal & Komunikatif)</option>
                        <option>Bahasa Indonesia (Akademis & Ilmiah)</option>
                        <option>Bahasa Inggris (Professional English)</option>
                        <option>Bilingual (Indonesia - Inggris)</option>
                      </select>
                    </div>

                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1.5">Rasio Slide</label>
                      <select
                        value={pptForm.ratio}
                        onChange={e => setPptForm({ ...pptForm, ratio: e.target.value })}
                        className="w-full px-4 py-2.5 rounded-xl border border-slate-300 text-sm bg-white"
                      >
                        <option value="16:9">16:9 (Widescreen Modern - Rekomendasi)</option>
                        <option value="4:3">4:3 (Standar Proyektor Klasik)</option>
                      </select>
                    </div>

                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1.5">Tingkat Kedalaman Materi</label>
                      <select
                        value={pptForm.depth}
                        onChange={e => setPptForm({ ...pptForm, depth: e.target.value })}
                        className="w-full px-4 py-2.5 rounded-xl border border-slate-300 text-sm bg-white"
                      >
                        <option>Pengantar / Gambaran Umum</option>
                        <option>Menengah & Aplikatif</option>
                        <option>Mendalam & Analitis</option>
                        <option>Sangat Teknis / Riset Lanjut</option>
                      </select>
                    </div>

                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1.5">Pilihan Penggunaan Gambar / Ilustrasi</label>
                      <select
                        value={pptForm.includeVisuals}
                        onChange={e => setPptForm({ ...pptForm, includeVisuals: e.target.value })}
                        className="w-full px-4 py-2.5 rounded-xl border border-slate-300 text-sm bg-white"
                      >
                        <option>Ya, sertakan rekomendasi ilustrasi, grafik & diagram</option>
                        <option>Fokus pada infografis dan tabel perbandingan</option>
                        <option>Minimalis (Fokus teks tajam tanpa banyak elemen)</option>
                      </select>
                    </div>

                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1.5">Nama Penyusun / Pemateri</label>
                      <input
                        type="text"
                        value={pptForm.author}
                        onChange={e => setPptForm({ ...pptForm, author: e.target.value })}
                        className="w-full px-4 py-2.5 rounded-xl border border-slate-300 text-sm"
                      />
                    </div>

                    <div className="md:col-span-2">
                      <label className="block text-xs font-bold text-slate-700 mb-1.5">Institusi / Organisasi</label>
                      <input
                        type="text"
                        value={pptForm.institution}
                        onChange={e => setPptForm({ ...pptForm, institution: e.target.value })}
                        className="w-full px-4 py-2.5 rounded-xl border border-slate-300 text-sm"
                      />
                    </div>
                  </div>

                  {/* Pilihan 10 Gaya Desain Template PPT */}
                  <div>
                    <label className="block text-xs font-bold text-slate-700 mb-2.5">Pilih Gaya Desain Presentasi (10 Template Profesional)</label>
                    <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-5 gap-3">
                      {PPT_TEMPLATES.map(tpl => {
                        const isSelected = pptForm.templateId === tpl.id;
                        return (
                          <div
                            key={tpl.id}
                            onClick={() => setPptForm({ ...pptForm, templateId: tpl.id })}
                            className={`p-3 rounded-xl border-2 cursor-pointer transition-all ${
                              isSelected ? 'border-purple-600 ring-2 ring-purple-200 bg-purple-50/40' : 'border-slate-200 hover:border-indigo-300'
                            }`}
                          >
                            <div
                              className="h-12 rounded-lg mb-2 p-2 flex flex-col justify-between border border-slate-300/40"
                              style={{ backgroundColor: tpl.bg }}
                            >
                              <div className="w-8 h-1.5 rounded" style={{ backgroundColor: tpl.accent }} />
                              <div className="w-14 h-1.5 rounded opacity-70" style={{ backgroundColor: tpl.text }} />
                            </div>
                            <p className="text-xs font-bold text-slate-800 leading-tight">{tpl.name}</p>
                            <p className="text-[10px] text-slate-500 mt-0.5">{tpl.badge}</p>
                          </div>
                        );
                      })}
                    </div>
                  </div>

                  <div className="pt-4 border-t border-slate-200 flex justify-end">
                    <button
                      type="submit"
                      className="px-7 py-3.5 rounded-xl bg-gradient-to-r from-[#0F172A] via-indigo-800 to-purple-700 hover:from-indigo-800 hover:to-purple-600 text-white font-bold text-sm flex items-center gap-2.5 shadow-lg cursor-pointer"
                    >
                      <Sparkles className="w-4 h-4 text-purple-300" />
                      <span>GENERATE PRESENTASI SEKARANG</span>
                    </button>
                  </div>
                </form>
              )}

              {/* MODE 2: EDITOR POWERPOINT INTERAKTIF */}
              {!isGeneratingPpt && pptMode === 'editor' && generatedPpt && (() => {
                const activeSlide = generatedPpt.slides[selectedSlideIdx] || generatedPpt.slides[0];
                const activeTheme = PPT_TEMPLATES.find(t => t.id === generatedPpt.meta.templateId) || PPT_TEMPLATES[0];

                const updateSlideField = (field, val) => {
                  setGeneratedPpt(prev => {
                    const copy = [...prev.slides];
                    copy[selectedSlideIdx] = { ...copy[selectedSlideIdx], [field]: val };
                    return { ...prev, slides: copy };
                  });
                };

                const moveSlide = (dir) => {
                  const newIdx = selectedSlideIdx + dir;
                  if (newIdx < 0 || newIdx >= generatedPpt.slides.length) return;
                  setGeneratedPpt(prev => {
                    const copy = [...prev.slides];
                    const [removed] = copy.splice(selectedSlideIdx, 1);
                    copy.splice(newIdx, 0, removed);
                    return { ...prev, slides: copy };
                  });
                  setSelectedSlideIdx(newIdx);
                };

                const addNewSlide = () => {
                  const newSlide = {
                    id: `slide-${Date.now()}`,
                    title: 'Judul Slide Baru',
                    subtitle: 'Subjudul Pembahasan',
                    points: ['Poin utama pertama', 'Poin pendukung kedua', 'Kesimpulan singkat bagian ini'],
                    visualRecommendation: 'Tambahkan ilustrasi atau diagram pendukung',
                    speakerNotes: 'Catatan pembicara untuk slide baru.',
                    customImage: null
                  };
                  setGeneratedPpt(prev => ({
                    ...prev,
                    slides: [...prev.slides, newSlide]
                  }));
                  setSelectedSlideIdx(generatedPpt.slides.length);
                  showNotify('Slide baru ditambahkan.', 'info');
                };

                const deleteSlide = (idx) => {
                  if (generatedPpt.slides.length <= 1) {
                    showNotify('Minimal harus terdapat 1 slide dalam presentasi.', 'error');
                    return;
                  }
                  setGeneratedPpt(prev => ({
                    ...prev,
                    slides: prev.slides.filter((_, i) => i !== idx)
                  }));
                  setSelectedSlideIdx(Math.max(0, idx - 1));
                  showNotify('Slide dihapus.', 'info');
                };

                const handleSlideImageUpload = (e) => {
                  const file = e.target.files?.[0];
                  if (!file) return;
                  const reader = new FileReader();
                  reader.onload = (ev) => {
                    updateSlideField('customImage', ev.target?.result);
                    showNotify('Gambar berhasil disematkan ke slide!', 'success');
                  };
                  reader.readAsDataURL(file);
                };

                return (
                  <div className="grid grid-cols-1 lg:grid-cols-12 gap-6">
                    {/* Daftar Thumbnail Slide Kiri */}
                    <div className="lg:col-span-3 bg-white rounded-2xl border border-slate-200 p-4 flex flex-col max-h-[760px]">
                      <div className="flex items-center justify-between mb-3">
                        <span className="text-xs font-extrabold text-slate-800 uppercase">Daftar Slide ({generatedPpt.slides.length})</span>
                        <button
                          onClick={addNewSlide}
                          className="p-1.5 rounded-lg bg-indigo-100 text-indigo-700 hover:bg-indigo-200"
                          title="Tambah Slide"
                        >
                          <Plus className="w-4 h-4" />
                        </button>
                      </div>
                      <div className="flex-1 overflow-y-auto space-y-2.5 pr-1">
                        {generatedPpt.slides.map((s, idx) => (
                          <div
                            key={s.id}
                            onClick={() => setSelectedSlideIdx(idx)}
                            className={`p-3 rounded-xl border-2 cursor-pointer transition-all ${
                              selectedSlideIdx === idx ? 'border-purple-600 bg-purple-50/50' : 'border-slate-200 hover:border-slate-300'
                            }`}
                          >
                            <div className="flex items-center justify-between mb-1">
                              <span className="text-[11px] font-extrabold text-indigo-700">Slide {idx + 1}</span>
                              <div className="flex items-center gap-1">
                                <button
                                  onClick={(e) => { e.stopPropagation(); deleteSlide(idx); }}
                                  className="text-slate-400 hover:text-rose-600 p-0.5"
                                  title="Hapus Slide"
                                >
                                  <Trash2 className="w-3.5 h-3.5" />
                                </button>
                              </div>
                            </div>
                            <p className="text-xs font-bold text-slate-800 line-clamp-2">{s.title}</p>
                          </div>
                        ))}
                      </div>
                    </div>

                    {/* Kanvas Pratinjau & Panel Edit */}
                    <div className="lg:col-span-9 space-y-5">
                      {/* Toolbar Tema & Urutan */}
                      <div className="bg-white rounded-2xl border border-slate-200 p-4 flex flex-wrap items-center justify-between gap-3">
                        <div className="flex items-center gap-2">
                          <Palette className="w-4 h-4 text-purple-600" />
                          <span className="text-xs font-bold text-slate-700">Tema:</span>
                          <select
                            value={generatedPpt.meta.templateId}
                            onChange={e => setGeneratedPpt({
                              ...generatedPpt,
                              meta: { ...generatedPpt.meta, templateId: e.target.value }
                            })}
                            className="px-3 py-1.5 rounded-lg border border-slate-300 text-xs font-semibold bg-white"
                          >
                            {PPT_TEMPLATES.map(t => (
                              <option key={t.id} value={t.id}>{t.name}</option>
                            ))}
                          </select>
                        </div>

                        <div className="flex items-center gap-2">
                          <button
                            onClick={() => moveSlide(-1)}
                            disabled={selectedSlideIdx === 0}
                            className="px-2.5 py-1.5 rounded-lg border border-slate-300 text-xs font-semibold disabled:opacity-40 hover:bg-slate-100 flex items-center gap-1"
                          >
                            <ArrowUp className="w-3.5 h-3.5" /> Naik
                          </button>
                          <button
                            onClick={() => moveSlide(1)}
                            disabled={selectedSlideIdx === generatedPpt.slides.length - 1}
                            className="px-2.5 py-1.5 rounded-lg border border-slate-300 text-xs font-semibold disabled:opacity-40 hover:bg-slate-100 flex items-center gap-1"
                          >
                            <ArrowDown className="w-3.5 h-3.5" /> Turun
                          </button>
                          <button
                            onClick={() => handleRegenerateSingleSlide(selectedSlideIdx)}
                            disabled={isRegeneratingSlide}
                            className="px-3 py-1.5 rounded-lg bg-purple-600 hover:bg-purple-700 text-white text-xs font-bold flex items-center gap-1.5"
                          >
                            {isRegeneratingSlide ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <Wand2 className="w-3.5 h-3.5" />}
                            <span>Buat Ulang Slide Ini (AI)</span>
                          </button>
                        </div>
                      </div>

                      {/* VISUAL SLIDE CANVAS */}
                      <div
                        className="rounded-2xl shadow-lg border border-slate-300 p-6 md:p-10 transition-all min-h-[340px] flex flex-col justify-between relative overflow-hidden"
                        style={{ backgroundColor: activeTheme.bg, color: activeTheme.text }}
                      >
                        <div className="absolute top-0 left-0 right-0 h-2" style={{ backgroundColor: activeTheme.accent }} />
                        <div>
                          <div className="flex items-center justify-between text-xs opacity-75 mb-3">
                            <span>{generatedPpt.meta.institution}</span>
                            <span>Slide {selectedSlideIdx + 1} / {generatedPpt.slides.length}</span>
                          </div>
                          <h3 className="text-2xl md:text-3xl font-extrabold leading-tight mb-2">{activeSlide.title}</h3>
                          <p className="text-sm md:text-base font-medium mb-6" style={{ color: activeTheme.accent }}>{activeSlide.subtitle}</p>

                          <div className="grid grid-cols-1 md:grid-cols-12 gap-4 items-start">
                            <div
                              className={`${activeSlide.customImage ? 'md:col-span-7' : 'md:col-span-12'} p-5 rounded-xl`}
                              style={{ backgroundColor: activeTheme.card }}
                            >
                              <ul className="space-y-2.5">
                                {activeSlide.points.map((pt, i) => (
                                  <li key={i} className="flex items-start gap-2.5 text-sm md:text-base">
                                    <span className="w-2 h-2 rounded-full mt-2 shrink-0" style={{ backgroundColor: activeTheme.accent }} />
                                    <span>{pt}</span>
                                  </li>
                                ))}
                              </ul>
                            </div>
                            {activeSlide.customImage && (
                              <div className="md:col-span-5 rounded-xl overflow-hidden border border-slate-400/30 bg-white/10">
                                <img src={activeSlide.customImage} alt="Slide Visual" className="w-full h-48 object-contain" />
                              </div>
                            )}
                          </div>
                        </div>

                        <div className="mt-6 pt-3 border-t border-current/10 flex items-center justify-between text-xs opacity-80">
                          <span>Rekomendasi Visual: {activeSlide.visualRecommendation}</span>
                          <span>{generatedPpt.meta.author}</span>
                        </div>
                      </div>

                      {/* FORM EDIT KONTEN SLIDE TERPILIH */}
                      <div className="bg-white rounded-2xl border border-slate-200 p-6 space-y-4">
                        <h4 className="text-sm font-extrabold text-slate-900">Edit Konten Slide #{selectedSlideIdx + 1}</h4>
                        <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                          <div>
                            <label className="block text-xs font-bold text-slate-600 mb-1">Judul Slide</label>
                            <input
                              type="text"
                              value={activeSlide.title}
                              onChange={e => updateSlideField('title', e.target.value)}
                              className="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm"
                            />
                          </div>
                          <div>
                            <label className="block text-xs font-bold text-slate-600 mb-1">Subjudul Slide</label>
                            <input
                              type="text"
                              value={activeSlide.subtitle}
                              onChange={e => updateSlideField('subtitle', e.target.value)}
                              className="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm"
                            />
                          </div>
                        </div>

                        <div>
                          <label className="block text-xs font-bold text-slate-600 mb-1">Poin-Poin Materi (Satu poin per baris)</label>
                          <textarea
                            rows={4}
                            value={activeSlide.points.join('\n')}
                            onChange={e => updateSlideField('points', e.target.value.split('\n'))}
                            className="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm"
                          />
                        </div>

                        <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                          <div>
                            <label className="block text-xs font-bold text-slate-600 mb-1">Catatan Pembicara (Speaker Notes)</label>
                            <textarea
                              rows={3}
                              value={activeSlide.speakerNotes}
                              onChange={e => updateSlideField('speakerNotes', e.target.value)}
                              className="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm"
                            />
                          </div>
                          <div>
                            <label className="block text-xs font-bold text-slate-600 mb-1">Sisipkan / Ganti Gambar Slide</label>
                            <div className="border-2 border-dashed border-slate-300 rounded-xl p-4 text-center">
                              <input
                                type="file"
                                accept="image/*"
                                onChange={handleSlideImageUpload}
                                className="text-xs text-slate-600 w-full"
                              />
                              {activeSlide.customImage && (
                                <button
                                  onClick={() => updateSlideField('customImage', null)}
                                  className="mt-2 text-xs text-rose-600 font-semibold hover:underline"
                                >
                                  Hapus Gambar
                                </button>
                              )}
                            </div>
                          </div>
                        </div>
                      </div>
                    </div>
                  </div>
                );
              })()}

              {/* MODE 3: PREVIEW SELURUH SLIDE & EKSPOR */}
              {!isGeneratingPpt && pptMode === 'preview' && generatedPpt && (() => {
                const activeTheme = PPT_TEMPLATES.find(t => t.id === generatedPpt.meta.templateId) || PPT_TEMPLATES[0];
                return (
                  <div className="space-y-6 print-area">
                    <div className="bg-white p-5 rounded-2xl border border-slate-200 flex flex-wrap items-center justify-between gap-4 no-print">
                      <div>
                        <h3 className="font-extrabold text-slate-900">Pratinjau Seluruh Slide ({generatedPpt.slides.length} Slide)</h3>
                        <p className="text-xs text-slate-500">Siap diunduh sebagai file Microsoft PowerPoint (.PPTX) atau dicetak ke PDF.</p>
                      </div>
                      <div className="flex gap-2">
                        <button
                          onClick={() => setPptMode('editor')}
                          className="px-4 py-2 rounded-xl border border-slate-300 text-xs font-bold text-slate-700 hover:bg-slate-100"
                        >
                          Edit Kembali
                        </button>
                        <button
                          onClick={handleDownloadPptx}
                          className="px-4 py-2 rounded-xl bg-indigo-900 text-white text-xs font-bold flex items-center gap-1.5"
                        >
                          <Download className="w-4 h-4" />
                          <span>Unduh .PPTX Asli</span>
                        </button>
                      </div>
                    </div>

                    <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                      {generatedPpt.slides.map((s, idx) => (
                        <div
                          key={s.id}
                          className="rounded-2xl border border-slate-300 p-6 shadow-sm flex flex-col justify-between min-h-[260px] relative overflow-hidden"
                          style={{ backgroundColor: activeTheme.bg, color: activeTheme.text }}
                        >
                          <div className="absolute top-0 left-0 right-0 h-1.5" style={{ backgroundColor: activeTheme.accent }} />
                          <div>
                            <div className="flex justify-between text-[11px] opacity-70 mb-2">
                              <span>{generatedPpt.meta.title}</span>
                              <span>#{idx + 1}</span>
                            </div>
                            <h4 className="text-lg font-extrabold mb-1">{s.title}</h4>
                            <p className="text-xs font-medium mb-3" style={{ color: activeTheme.accent }}>{s.subtitle}</p>
                            <ul className="space-y-1.5 text-xs">
                              {s.points.map((pt, i) => (
                                <li key={i} className="flex items-start gap-2">
                                  <span className="w-1.5 h-1.5 rounded-full mt-1.5 shrink-0" style={{ backgroundColor: activeTheme.accent }} />
                                  <span>{pt}</span>
                                </li>
                              ))}
                            </ul>
                          </div>
                          <div className="mt-4 pt-2 border-t border-current/10 text-[10px] opacity-75">
                            <strong>Speaker Notes:</strong> {s.speakerNotes}
                          </div>
                        </div>
                      ))}
                    </div>
                  </div>
                );
              })()}
            </div>
          )}

          {/* ================================================================
              3. GENERATOR MICROSOFT WORD (.DOCX) + EDITOR + PREVIEW
             ================================================================ */}
          {activeMenu === 'word' && (
            <div className="space-y-6">
              {/* Sub-navigasi Mode Word */}
              <div className="flex flex-wrap items-center justify-between gap-4 bg-white p-4 rounded-2xl border border-slate-200 shadow-xs no-print">
                <div className="flex items-center gap-2">
                  <button
                    onClick={() => setWordMode('form')}
                    className={`px-4 py-2 rounded-xl text-xs font-bold transition-all ${
                      wordMode === 'form' ? 'bg-purple-900 text-white' : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                    }`}
                  >
                    1. Formulir & Format Dokumen
                  </button>
                  <button
                    disabled={!generatedWord}
                    onClick={() => setWordMode('editor')}
                    className={`px-4 py-2 rounded-xl text-xs font-bold transition-all disabled:opacity-40 ${
                      wordMode === 'editor' ? 'bg-purple-900 text-white' : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                    }`}
                  >
                    2. Editor Dokumen & AI Tools
                  </button>
                  <button
                    disabled={!generatedWord}
                    onClick={() => setWordMode('preview')}
                    className={`px-4 py-2 rounded-xl text-xs font-bold transition-all disabled:opacity-40 ${
                      wordMode === 'preview' ? 'bg-purple-900 text-white' : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                    }`}
                  >
                    3. Preview Halaman & Ekspor
                  </button>
                </div>

                {generatedWord && (
                  <div className="flex flex-wrap items-center gap-2">
                    <button
                      onClick={() => saveCurrentToHistory('WORD')}
                      className="px-3.5 py-2 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-800 text-xs font-bold flex items-center gap-1.5"
                    >
                      <Save className="w-3.5 h-3.5" />
                      <span>Simpan Riwayat</span>
                    </button>
                    <button
                      onClick={() => { setWordMode('preview'); setTimeout(() => window.print(), 300); }}
                      className="px-3.5 py-2 rounded-xl bg-indigo-100 hover:bg-indigo-200 text-indigo-900 text-xs font-bold flex items-center gap-1.5"
                    >
                      <Printer className="w-3.5 h-3.5" />
                      <span>Download PDF</span>
                    </button>
                    <button
                      onClick={handleDownloadDocx}
                      className="px-4 py-2 rounded-xl bg-gradient-to-r from-purple-700 to-indigo-700 hover:from-purple-600 hover:to-indigo-600 text-white text-xs font-bold flex items-center gap-1.5 shadow-md"
                    >
                      <Download className="w-3.5 h-3.5" />
                      <span>Download Word (.DOCX)</span>
                    </button>
                  </div>
                )}
              </div>

              {/* INDIKATOR PROSES AI WORD */}
              {isGeneratingWord && (
                <div className="bg-purple-950 text-white p-8 rounded-2xl shadow-xl flex flex-col items-center justify-center text-center space-y-4">
                  <Loader2 className="w-12 h-12 text-indigo-300 animate-spin" />
                  <div>
                    <h3 className="text-lg font-bold">AI Sedang Menyusun Dokumen Word Anda...</h3>
                    <p className="text-sm text-purple-200 mt-1">{wordStepText}</p>
                  </div>
                </div>
              )}

              {/* MODE 1: FORMULIR PEMBUATAN WORD */}
              {!isGeneratingWord && wordMode === 'form' && (
                <form onSubmit={handleGenerateWord} className="space-y-6">
                  <div className="bg-white rounded-2xl border border-slate-200 p-6 md:p-8 shadow-xs space-y-5">
                    <div className="border-b border-slate-200 pb-4">
                      <h2 className="text-xl font-extrabold text-slate-900">Generator Dokumen Microsoft Word AI</h2>
                      <p className="text-xs text-slate-500 mt-1">Pilih dari 18 jenis dokumen akademis maupun administratif dengan format halaman profesional.</p>
                    </div>

                    <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
                      <div>
                        <label className="block text-xs font-bold text-slate-700 mb-1.5">Jenis Dokumen (18 Pilihan Tersedia) *</label>
                        <select
                          value={wordForm.docType}
                          onChange={e => setWordForm({ ...wordForm, docType: e.target.value })}
                          className="w-full px-4 py-2.5 rounded-xl border border-slate-300 text-sm bg-white font-semibold text-indigo-950"
                        >
                          {WORD_DOC_TYPES.map(dt => (
                            <option key={dt} value={dt}>{dt}</option>
                          ))}
                        </select>
                      </div>

                      <div>
                        <label className="block text-xs font-bold text-slate-700 mb-1.5">Judul Dokumen *</label>
                        <input
                          type="text"
                          required
                          placeholder="Contoh: Analisis Dampak Transformasi Digital terhadap Efisiensi Birokrasi"
                          value={wordForm.title}
                          onChange={e => setWordForm({ ...wordForm, title: e.target.value })}
                          className="w-full px-4 py-2.5 rounded-xl border border-slate-300 text-sm"
                        />
                      </div>

                      <div className="md:col-span-2">
                        <label className="block text-xs font-bold text-slate-700 mb-1.5">Topik Pembahasan & Ruang Lingkup *</label>
                        <input
                          type="text"
                          required
                          placeholder="Contoh: Latar belakang masalah, kerangka teori, metode analisis, serta rekomendasi implementasi"
                          value={wordForm.topic}
                          onChange={e => setWordForm({ ...wordForm, topic: e.target.value })}
                          className="w-full px-4 py-2.5 rounded-xl border border-slate-300 text-sm"
                        />
                      </div>

                      <div>
                        <label className="block text-xs font-bold text-slate-700 mb-1.5">Tujuan Pembuatan Dokumen</label>
                        <input
                          type="text"
                          value={wordForm.purpose}
                          onChange={e => setWordForm({ ...wordForm, purpose: e.target.value })}
                          className="w-full px-4 py-2.5 rounded-xl border border-slate-300 text-sm"
                        />
                      </div>

                      <div>
                        <label className="block text-xs font-bold text-slate-700 mb-1.5">Estimasi Jumlah Halaman</label>
                        <input
                          type="number"
                          min={1}
                          max={50}
                          value={wordForm.pageEstimate}
                          onChange={e => setWordForm({ ...wordForm, pageEstimate: e.target.value })}
                          className="w-full px-4 py-2.5 rounded-xl border border-slate-300 text-sm"
                        />
                      </div>

                      <div className="md:col-span-2">
                        <label className="block text-xs font-bold text-slate-700 mb-1.5">Deskripsi / Instruksi Khusus</label>
                        <textarea
                          rows={3}
                          placeholder="Tuliskan struktur khusus, variabel penelitian, mata kuliah (untuk RPS/RTM), atau poin penting yang harus dibahas..."
                          value={wordForm.instructions}
                          onChange={e => setWordForm({ ...wordForm, instructions: e.target.value })}
                          className="w-full px-4 py-2.5 rounded-xl border border-slate-300 text-sm"
                        />
                      </div>

                      <div>
                        <label className="block text-xs font-bold text-slate-700 mb-1.5">Bahasa Dokumen</label>
                        <select
                          value={wordForm.language}
                          onChange={e => setWordForm({ ...wordForm, language: e.target.value })}
                          className="w-full px-4 py-2.5 rounded-xl border border-slate-300 text-sm bg-white"
                        >
                          <option>Bahasa Indonesia (Formal & Akademis)</option>
                          <option>Bahasa Indonesia (Resmi Administratif / Birokrasi)</option>
                          <option>Bahasa Inggris (Academic & Formal English)</option>
                        </select>
                      </div>

                      <div>
                        <label className="block text-xs font-bold text-slate-700 mb-1.5">Format Penulisan / Sitasi</label>
                        <select
                          value={wordForm.citationStyle}
                          onChange={e => setWordForm({ ...wordForm, citationStyle: e.target.value })}
                          className="w-full px-4 py-2.5 rounded-xl border border-slate-300 text-sm bg-white"
                        >
                          <option>APA 7th Edition</option>
                          <option>IEEE Standard</option>
                          <option>Chicago / Turabian</option>
                          <option>Pedoman Tata Naskah Dinas Resmi</option>
                        </select>
                      </div>

                      <div>
                        <label className="block text-xs font-bold text-slate-700 mb-1.5">Nama Penyusun</label>
                        <input
                          type="text"
                          value={wordForm.author}
                          onChange={e => setWordForm({ ...wordForm, author: e.target.value })}
                          className="w-full px-4 py-2.5 rounded-xl border border-slate-300 text-sm"
                        />
                      </div>

                      <div className="grid grid-cols-3 gap-2">
                        <div className="col-span-2">
                          <label className="block text-xs font-bold text-slate-700 mb-1.5">Institusi</label>
                          <input
                            type="text"
                            value={wordForm.institution}
                            onChange={e => setWordForm({ ...wordForm, institution: e.target.value })}
                            className="w-full px-4 py-2.5 rounded-xl border border-slate-300 text-sm"
                          />
                        </div>
                        <div>
                          <label className="block text-xs font-bold text-slate-700 mb-1.5">Tahun</label>
                          <input
                            type="text"
                            value={wordForm.year}
                            onChange={e => setWordForm({ ...wordForm, year: e.target.value })}
                            className="w-full px-4 py-2.5 rounded-xl border border-slate-300 text-sm"
                          />
                        </div>
                      </div>

                      <div className="md:col-span-2">
                        <label className="block text-xs font-bold text-slate-700 mb-1.5">Upload Dokumen Referensi (TXT / Materi Pendukung Opsional)</label>
                        <div className="flex flex-col sm:flex-row items-start sm:items-center gap-3 p-3.5 rounded-xl border border-dashed border-slate-300 bg-slate-50">
                          <input
                            type="file"
                            accept=".txt,.md,.csv"
                            onChange={handleReferenceFileUpload}
                            className="text-xs text-slate-600"
                          />
                          {wordForm.referenceText && (
                            <span className="text-xs text-emerald-700 font-semibold flex items-center gap-1">
                              <Check className="w-4 h-4" /> Referensi termuat ({wordForm.referenceText.length} karakter)
                            </span>
                          )}
                        </div>
                      </div>
                    </div>
                  </div>

                  {/* PENGATURAN FORMAT HALAMAN WORD */}
                  <div className="bg-white rounded-2xl border border-slate-200 p-6 md:p-8 shadow-xs space-y-5">
                    <div className="flex items-center gap-2 border-b border-slate-200 pb-3">
                      <Sliders className="w-5 h-5 text-purple-600" />
                      <h3 className="text-base font-extrabold text-slate-900">Pengaturan Format Halaman & Tipografi (.DOCX)</h3>
                    </div>

                    <div className="grid grid-cols-2 sm:grid-cols-4 gap-4">
                      <div>
                        <label className="block text-xs font-bold text-slate-600 mb-1">Ukuran Kertas</label>
                        <select
                          value={wordFormatting.paperSize}
                          onChange={e => setWordFormatting({ ...wordFormatting, paperSize: e.target.value })}
                          className="w-full px-3 py-2 rounded-xl border border-slate-300 text-xs font-semibold bg-white"
                        >
                          <option value="A4">A4 (21 x 29.7 cm)</option>
                          <option value="F4">F4 / Folio (21.5 x 33 cm)</option>
                          <option value="Letter">Letter (21.6 x 27.9 cm)</option>
                        </select>
                      </div>

                      <div>
                        <label className="block text-xs font-bold text-slate-600 mb-1">Jenis Huruf (Font)</label>
                        <select
                          value={wordFormatting.fontFamily}
                          onChange={e => setWordFormatting({ ...wordFormatting, fontFamily: e.target.value })}
                          className="w-full px-3 py-2 rounded-xl border border-slate-300 text-xs font-semibold bg-white"
                        >
                          <option>Times New Roman</option>
                          <option>Calibri</option>
                          <option>Arial</option>
                          <option>Georgia</option>
                          <option>Garamond</option>
                        </select>
                      </div>

                      <div>
                        <label className="block text-xs font-bold text-slate-600 mb-1">Ukuran Huruf</label>
                        <select
                          value={wordFormatting.fontSize}
                          onChange={e => setWordFormatting({ ...wordFormatting, fontSize: Number(e.target.value) })}
                          className="w-full px-3 py-2 rounded-xl border border-slate-300 text-xs font-semibold bg-white"
                        >
                          <option value={10}>10 pt</option>
                          <option value={11}>11 pt</option>
                          <option value={12}>12 pt (Standar Akademik)</option>
                          <option value={14}>14 pt</option>
                        </select>
                      </div>

                      <div>
                        <label className="block text-xs font-bold text-slate-600 mb-1">Spasi Baris</label>
                        <select
                          value={wordFormatting.lineSpacing}
                          onChange={e => setWordFormatting({ ...wordFormatting, lineSpacing: Number(e.target.value) })}
                          className="w-full px-3 py-2 rounded-xl border border-slate-300 text-xs font-semibold bg-white"
                        >
                          <option value={1.0}>1,0 (Single)</option>
                          <option value={1.15}>1,15</option>
                          <option value={1.5}>1,5 (Standar Laporan)</option>
                          <option value={2.0}>2,0 (Double / Skripsi)</option>
                        </select>
                      </div>

                      <div>
                        <label className="block text-xs font-bold text-slate-600 mb-1">Margin Atas (cm)</label>
                        <input
                          type="number"
                          step="0.5"
                          value={wordFormatting.marginTop}
                          onChange={e => setWordFormatting({ ...wordFormatting, marginTop: Number(e.target.value) })}
                          className="w-full px-3 py-2 rounded-xl border border-slate-300 text-xs"
                        />
                      </div>
                      <div>
                        <label className="block text-xs font-bold text-slate-600 mb-1">Margin Bawah (cm)</label>
                        <input
                          type="number"
                          step="0.5"
                          value={wordFormatting.marginBottom}
                          onChange={e => setWordFormatting({ ...wordFormatting, marginBottom: Number(e.target.value) })}
                          className="w-full px-3 py-2 rounded-xl border border-slate-300 text-xs"
                        />
                      </div>
                      <div>
                        <label className="block text-xs font-bold text-slate-600 mb-1">Margin Kiri (cm)</label>
                        <input
                          type="number"
                          step="0.5"
                          value={wordFormatting.marginLeft}
                          onChange={e => setWordFormatting({ ...wordFormatting, marginLeft: Number(e.target.value) })}
                          className="w-full px-3 py-2 rounded-xl border border-slate-300 text-xs"
                        />
                      </div>
                      <div>
                        <label className="block text-xs font-bold text-slate-600 mb-1">Margin Kanan (cm)</label>
                        <input
                          type="number"
                          step="0.5"
                          value={wordFormatting.marginRight}
                          onChange={e => setWordFormatting({ ...wordFormatting, marginRight: Number(e.target.value) })}
                          className="w-full px-3 py-2 rounded-xl border border-slate-300 text-xs"
                        />
                      </div>

                      <div>
                        <label className="block text-xs font-bold text-slate-600 mb-1">Perataan Teks</label>
                        <select
                          value={wordFormatting.textAlign}
                          onChange={e => setWordFormatting({ ...wordFormatting, textAlign: e.target.value })}
                          className="w-full px-3 py-2 rounded-xl border border-slate-300 text-xs font-semibold bg-white"
                        >
                          <option value="justify">Rata Kiri-Kanan (Justify)</option>
                          <option value="left">Rata Kiri (Left)</option>
                          <option value="center">Rata Tengah (Center)</option>
                          <option value="right">Rata Kanan (Right)</option>
                        </select>
                      </div>

                      <div>
                        <label className="block text-xs font-bold text-slate-600 mb-1">Header Halaman</label>
                        <input
                          type="text"
                          value={wordFormatting.headerText}
                          onChange={e => setWordFormatting({ ...wordFormatting, headerText: e.target.value })}
                          className="w-full px-3 py-2 rounded-xl border border-slate-300 text-xs"
                        />
                      </div>

                      <div>
                        <label className="block text-xs font-bold text-slate-600 mb-1">Footer Halaman</label>
                        <input
                          type="text"
                          value={wordFormatting.footerText}
                          onChange={e => setWordFormatting({ ...wordFormatting, footerText: e.target.value })}
                          className="w-full px-3 py-2 rounded-xl border border-slate-300 text-xs"
                        />
                      </div>

                      <div className="flex items-end pb-2">
                        <label className="flex items-center gap-2 text-xs font-bold text-slate-700 cursor-pointer">
                          <input
                            type="checkbox"
                            checked={wordFormatting.showPageNumbers}
                            onChange={e => setWordFormatting({ ...wordFormatting, showPageNumbers: e.target.checked })}
                            className="rounded text-purple-600"
                          />
                          <span>Aktifkan Nomor Halaman</span>
                        </label>
                      </div>
                    </div>

                    <div className="pt-4 border-t border-slate-200 flex justify-end">
                      <button
                        type="submit"
                        className="px-7 py-3.5 rounded-xl bg-gradient-to-r from-purple-700 to-indigo-800 hover:from-purple-600 hover:to-indigo-700 text-white font-bold text-sm flex items-center gap-2.5 shadow-lg cursor-pointer"
                      >
                        <Sparkles className="w-4 h-4 text-purple-200" />
                        <span>GENERATE DOKUMEN WORD SEKARANG</span>
                      </button>
                    </div>
                  </div>
                </form>
              )}

              {/* MODE 2: EDITOR DOKUMEN WORD + AI WRITING TOOLS */}
              {!isGeneratingWord && wordMode === 'editor' && generatedWord && (
                <div className="space-y-6">
                  {/* Panel Kontrol Cepat Format Sebelum Unduh */}
                  <div className="bg-white p-4 rounded-2xl border border-slate-200 flex flex-wrap items-center justify-between gap-4">
                    <div className="flex flex-wrap items-center gap-3">
                      <span className="text-xs font-extrabold text-slate-700">Format Cepat:</span>
                      <select
                        value={generatedWord.formatting.paperSize}
                        onChange={e => setGeneratedWord({
                          ...generatedWord,
                          formatting: { ...generatedWord.formatting, paperSize: e.target.value }
                        })}
                        className="px-2.5 py-1.5 rounded-lg border border-slate-300 text-xs font-semibold bg-white"
                      >
                        <option value="A4">Kertas A4</option>
                        <option value="F4">Kertas F4</option>
                        <option value="Letter">Kertas Letter</option>
                      </select>
                      <select
                        value={generatedWord.formatting.fontFamily}
                        onChange={e => setGeneratedWord({
                          ...generatedWord,
                          formatting: { ...generatedWord.formatting, fontFamily: e.target.value }
                        })}
                        className="px-2.5 py-1.5 rounded-lg border border-slate-300 text-xs font-semibold bg-white"
                      >
                        <option>Times New Roman</option>
                        <option>Calibri</option>
                        <option>Arial</option>
                      </select>
                      <select
                        value={generatedWord.formatting.fontSize}
                        onChange={e => setGeneratedWord({
                          ...generatedWord,
                          formatting: { ...generatedWord.formatting, fontSize: Number(e.target.value) }
                        })}
                        className="px-2.5 py-1.5 rounded-lg border border-slate-300 text-xs font-semibold bg-white"
                      >
                        <option value={10}>10 pt</option>
                        <option value={11}>11 pt</option>
                        <option value={12}>12 pt</option>
                        <option value={14}>14 pt</option>
                      </select>
                      <select
                        value={generatedWord.formatting.lineSpacing}
                        onChange={e => setGeneratedWord({
                          ...generatedWord,
                          formatting: { ...generatedWord.formatting, lineSpacing: Number(e.target.value) }
                        })}
                        className="px-2.5 py-1.5 rounded-lg border border-slate-300 text-xs font-semibold bg-white"
                      >
                        <option value={1.0}>Spasi 1.0</option>
                        <option value={1.15}>Spasi 1.15</option>
                        <option value={1.5}>Spasi 1.5</option>
                        <option value={2.0}>Spasi 2.0</option>
                      </select>
                    </div>

                    <button
                      onClick={() => {
                        setGeneratedWord(prev => ({
                          ...prev,
                          sections: [
                            ...prev.sections,
                            {
                              id: `sec-${Date.now()}`,
                              heading: `BAB ${prev.sections.length + 1} BAGIAN TAMBAHAN`,
                              subHeading: 'Sub-bab Pembahasan Baru',
                              content: 'Tuliskan uraian paragraf akademis Anda di sini atau gunakan tombol AI di atas untuk mengembangkan materi.',
                              table: null
                            }
                          ]
                        }));
                        showNotify('BAB / Bagian baru ditambahkan ke dokumen.', 'info');
                      }}
                      className="px-3.5 py-1.5 rounded-xl bg-indigo-100 hover:bg-indigo-200 text-indigo-800 text-xs font-bold flex items-center gap-1.5"
                    >
                      <Plus className="w-3.5 h-3.5" />
                      <span>Tambah BAB / Bagian</span>
                    </button>
                  </div>

                  {/* Editor Metadata & Kata Pengantar */}
                  <div className="bg-white p-6 rounded-2xl border border-slate-200 space-y-4">
                    <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                      <div>
                        <label className="block text-xs font-bold text-slate-600 mb-1">Judul Utama Dokumen (Halaman Sampul)</label>
                        <input
                          type="text"
                          value={generatedWord.meta.title}
                          onChange={e => setGeneratedWord({ ...generatedWord, meta: { ...generatedWord.meta, title: e.target.value } })}
                          className="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm font-bold"
                        />
                      </div>
                      <div>
                        <label className="block text-xs font-bold text-slate-600 mb-1">Penyusun & Institusi</label>
                        <input
                          type="text"
                          value={`${generatedWord.meta.author} - ${generatedWord.meta.institution}`}
                          onChange={e => setGeneratedWord({ ...generatedWord, meta: { ...generatedWord.meta, author: e.target.value } })}
                          className="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm"
                        />
                      </div>
                    </div>

                    <div>
                      <label className="block text-xs font-bold text-slate-600 mb-1">Kata Pengantar</label>
                      <textarea
                        rows={3}
                        value={generatedWord.preface}
                        onChange={e => setGeneratedWord({ ...generatedWord, preface: e.target.value })}
                        className="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm"
                      />
                    </div>
                  </div>

                  {/* Editor Per BAB / Bagian + Alat AI */}
                  {generatedWord.sections.map((sec, idx) => (
                    <div key={sec.id} className="bg-white p-6 rounded-2xl border border-slate-200 shadow-xs space-y-4">
                      <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-100 pb-3">
                        <span className="text-xs font-extrabold text-purple-700 uppercase">Bagian #{idx + 1}</span>

                        {/* Tombol Penyuntingan AI */}
                        <div className="flex flex-wrap items-center gap-1.5">
                          {aiEditingSectionIdx === idx ? (
                            <span className="text-xs font-bold text-purple-700 flex items-center gap-1.5 px-3 py-1 bg-purple-50 rounded-lg">
                              <Loader2 className="w-3.5 h-3.5 animate-spin" /> AI sedang menyunting...
                            </span>
                          ) : (
                            <>
                              <button
                                onClick={() => handleAiSectionAction(idx, 'paraphrase')}
                                className="px-2.5 py-1 rounded-lg bg-indigo-50 hover:bg-indigo-100 text-indigo-800 text-[11px] font-bold"
                              >
                                ✨ Parafrase
                              </button>
                              <button
                                onClick={() => handleAiSectionAction(idx, 'grammar')}
                                className="px-2.5 py-1 rounded-lg bg-emerald-50 hover:bg-emerald-100 text-emerald-800 text-[11px] font-bold"
                              >
                                ✓ Tata Bahasa
                              </button>
                              <button
                                onClick={() => handleAiSectionAction(idx, 'expand')}
                                className="px-2.5 py-1 rounded-lg bg-purple-50 hover:bg-purple-100 text-purple-800 text-[11px] font-bold"
                              >
                                + Kembangkan
                              </button>
                              <button
                                onClick={() => handleAiSectionAction(idx, 'summarize')}
                                className="px-2.5 py-1 rounded-lg bg-amber-50 hover:bg-amber-100 text-amber-800 text-[11px] font-bold"
                              >
                                - Ringkas
                              </button>
                              {!sec.table && (
                                <button
                                  onClick={() => {
                                    setGeneratedWord(prev => {
                                      const copy = [...prev.sections];
                                      copy[idx] = {
                                        ...copy[idx],
                                        table: {
                                          headers: ['Komponen / Variabel', 'Deskripsi Analisis', 'Keterangan'],
                                          rows: [
                                            ['Aspek Pertama', 'Uraian indikator utama', 'Sesuai standar'],
                                            ['Aspek Kedua', 'Uraian indikator pendukung', 'Terverifikasi']
                                          ]
                                        }
                                      };
                                      return { ...prev, sections: copy };
                                    });
                                    showNotify('Tabel data ditambahkan ke bagian ini.', 'info');
                                  }}
                                  className="px-2.5 py-1 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-700 text-[11px] font-bold"
                                >
                                  + Tambah Tabel
                                </button>
                              )}
                              {generatedWord.sections.length > 1 && (
                                <button
                                  onClick={() => setGeneratedWord(prev => ({
                                    ...prev,
                                    sections: prev.sections.filter((_, i) => i !== idx)
                                  }))}
                                  className="p-1 text-slate-400 hover:text-rose-600"
                                  title="Hapus Bagian"
                                >
                                  <Trash2 className="w-4 h-4" />
                                </button>
                              )}
                            </>
                          )}
                        </div>
                      </div>

                      <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                        <div>
                          <label className="block text-xs font-bold text-slate-600 mb-1">Judul BAB / Heading 1</label>
                          <input
                            type="text"
                            value={sec.heading}
                            onChange={e => {
                              const copy = [...generatedWord.sections];
                              copy[idx] = { ...copy[idx], heading: e.target.value };
                              setGeneratedWord({ ...generatedWord, sections: copy });
                            }}
                            className="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm font-bold"
                          />
                        </div>
                        <div>
                          <label className="block text-xs font-bold text-slate-600 mb-1">Sub-BAB / Heading 2</label>
                          <input
                            type="text"
                            value={sec.subHeading}
                            onChange={e => {
                              const copy = [...generatedWord.sections];
                              copy[idx] = { ...copy[idx], subHeading: e.target.value };
                              setGeneratedWord({ ...generatedWord, sections: copy });
                            }}
                            className="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm font-semibold"
                          />
                        </div>
                      </div>

                      <div>
                        <label className="block text-xs font-bold text-slate-600 mb-1">Isi Paragraf</label>
                        <textarea
                          rows={6}
                          value={sec.content}
                          onChange={e => {
                            const copy = [...generatedWord.sections];
                            copy[idx] = { ...copy[idx], content: e.target.value };
                            setGeneratedWord({ ...generatedWord, sections: copy });
                          }}
                          className="w-full px-4 py-3 rounded-xl border border-slate-300 text-sm leading-relaxed"
                        />
                      </div>

                      {/* Editor Tabel jika ada */}
                      {sec.table && (
                        <div className="p-4 rounded-xl bg-slate-50 border border-slate-200 space-y-2">
                          <div className="flex items-center justify-between">
                            <span className="text-xs font-bold text-slate-700">Tabel Data Terstruktur</span>
                            <button
                              onClick={() => {
                                const copy = [...generatedWord.sections];
                                copy[idx] = { ...copy[idx], table: null };
                                setGeneratedWord({ ...generatedWord, sections: copy });
                              }}
                              className="text-xs text-rose-600 hover:underline"
                            >
                              Hapus Tabel
                            </button>
                          </div>
                          <div className="overflow-x-auto">
                            <table className="w-full text-xs border-collapse bg-white">
                              <thead>
                                <tr className="bg-indigo-950 text-white">
                                  {sec.table.headers.map((h, hIdx) => (
                                    <th key={hIdx} className="border border-slate-300 p-2 text-left">
                                      <input
                                        type="text"
                                        value={h}
                                        onChange={e => {
                                          const copy = [...generatedWord.sections];
                                          const newHeaders = [...copy[idx].table.headers];
                                          newHeaders[hIdx] = e.target.value;
                                          copy[idx].table.headers = newHeaders;
                                          setGeneratedWord({ ...generatedWord, sections: copy });
                                        }}
                                        className="bg-transparent text-white font-bold w-full outline-none"
                                      />
                                    </th>
                                  ))}
                                </tr>
                              </thead>
                              <tbody>
                                {sec.table.rows.map((row, rIdx) => (
                                  <tr key={rIdx}>
                                    {row.map((cell, cIdx) => (
                                      <td key={cIdx} className="border border-slate-300 p-2">
                                        <input
                                          type="text"
                                          value={cell}
                                          onChange={e => {
                                            const copy = [...generatedWord.sections];
                                            const newRows = copy[idx].table.rows.map(r => [...r]);
                                            newRows[rIdx][cIdx] = e.target.value;
                                            copy[idx].table.rows = newRows;
                                            setGeneratedWord({ ...generatedWord, sections: copy });
                                          }}
                                          className="w-full outline-none text-slate-800"
                                        />
                                      </td>
                                    ))}
                                  </tr>
                                ))}
                              </tbody>
                            </table>
                          </div>
                        </div>
                      )}
                    </div>
                  ))}

                  {/* Editor Daftar Pustaka */}
                  <div className="bg-white p-6 rounded-2xl border border-slate-200 space-y-3">
                    <label className="block text-xs font-extrabold text-slate-800 uppercase">Daftar Pustaka / Referensi (Satu entri per baris)</label>
                    <textarea
                      rows={4}
                      value={(generatedWord.bibliography || []).join('\n')}
                      onChange={e => setGeneratedWord({ ...generatedWord, bibliography: e.target.value.split('\n') })}
                      className="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-xs leading-relaxed"
                    />
                  </div>
                </div>
              )}

              {/* MODE 3: PREVIEW HALAMAN DOKUMEN WORD */}
              {!isGeneratingWord && wordMode === 'preview' && generatedWord && (
                <div className="space-y-6">
                  <div className="bg-white p-4 rounded-2xl border border-slate-200 flex items-center justify-between no-print">
                    <span className="text-xs font-bold text-slate-700">
                      Pratinjau Dokumen ({generatedWord.formatting.paperSize} • {generatedWord.formatting.fontFamily} {generatedWord.formatting.fontSize}pt • Spasi {generatedWord.formatting.lineSpacing})
                    </span>
                    <div className="flex gap-2">
                      <button
                        onClick={() => setWordMode('editor')}
                        className="px-4 py-2 rounded-xl border border-slate-300 text-xs font-bold text-slate-700 hover:bg-slate-100"
                      >
                        Edit Kembali
                      </button>
                      <button
                        onClick={handleDownloadDocx}
                        className="px-4 py-2 rounded-xl bg-purple-800 text-white text-xs font-bold flex items-center gap-1.5"
                      >
                        <Download className="w-4 h-4" />
                        <span>Unduh .DOCX Asli</span>
                      </button>
                    </div>
                  </div>

                  {/* Simulasi Lembar Kertas Microsoft Word */}
                  <div
                    className="bg-white mx-auto max-w-4xl shadow-xl border border-slate-300 p-10 md:p-16 print-area"
                    style={{
                      fontFamily: generatedWord.formatting.fontFamily,
                      fontSize: `${generatedWord.formatting.fontSize}pt`,
                      lineHeight: generatedWord.formatting.lineSpacing,
                      textAlign: generatedWord.formatting.textAlign
                    }}
                  >
                    {/* Header Dokumen */}
                    <div className="text-right text-xs text-slate-400 border-b border-slate-200 pb-2 mb-8">
                      {generatedWord.formatting.headerText}
                    </div>

                    {/* Halaman Sampul */}
                    <div className="text-center py-12 border-b-2 border-slate-300 mb-10">
                      <p className="font-bold text-indigo-900 uppercase tracking-widest mb-4">{generatedWord.meta.docType}</p>
                      <h1 className="text-2xl font-bold uppercase mb-10 leading-snug">{generatedWord.meta.title}</h1>
                      <p className="text-sm mb-1">Disusun Oleh:</p>
                      <p className="font-bold text-base mb-10">{generatedWord.meta.author}</p>
                      <p className="font-bold uppercase">{generatedWord.meta.institution}</p>
                      <p className="font-bold">{generatedWord.meta.year}</p>
                    </div>

                    {/* Kata Pengantar */}
                    {generatedWord.preface && (
                      <div className="mb-10">
                        <h2 className="text-center font-bold text-lg uppercase mb-4">KATA PENGANTAR</h2>
                        {generatedWord.preface.split('\n\n').map((p, i) => (
                          <p key={i} className="mb-3 indent-8">{p}</p>
                        ))}
                      </div>
                    )}

                    {/* Daftar Isi Ringkas */}
                    <div className="mb-10 p-5 bg-slate-50 rounded-xl border border-slate-200">
                      <h2 className="text-center font-bold text-base uppercase mb-3">DAFTAR ISI</h2>
                      <ul className="space-y-1 text-sm">
                        <li className="flex justify-between"><span>HALAMAN SAMPUL</span><span>i</span></li>
                        <li className="flex justify-between"><span>KATA PENGANTAR</span><span>ii</span></li>
                        {generatedWord.sections.map((s, idx) => (
                          <li key={s.id} className="flex justify-between">
                            <span className="font-semibold">{s.heading} — {s.subHeading}</span>
                            <span>{idx + 1}</span>
                          </li>
                        ))}
                        <li className="flex justify-between"><span>DAFTAR PUSTAKA</span><span>{generatedWord.sections.length + 1}</span></li>
                      </ul>
                    </div>

                    {/* Isi BAB */}
                    {generatedWord.sections.map((sec) => (
                      <div key={sec.id} className="mb-8">
                        <h2 className="text-center font-bold text-lg uppercase mb-3">{sec.heading}</h2>
                        {sec.subHeading && <h3 className="font-bold text-base mb-2 text-left">{sec.subHeading}</h3>}
                        {(sec.content || '').split('\n\n').map((p, i) => (
                          <p key={i} className="mb-3 indent-8">{p}</p>
                        ))}
                        {sec.table && (
                          <table className="w-full border-collapse border border-slate-400 my-4 text-sm">
                            <thead>
                              <tr className="bg-slate-100">
                                {sec.table.headers.map((h, i) => (
                                  <th key={i} className="border border-slate-400 p-2 font-bold text-center">{h}</th>
                                ))}
                              </tr>
                            </thead>
                            <tbody>
                              {sec.table.rows.map((r, rI) => (
                                <tr key={rI}>
                                  {r.map((c, cI) => (
                                    <td key={cI} className="border border-slate-400 p-2">{c}</td>
                                  ))}
                                </tr>
                              ))}
                            </tbody>
                          </table>
                        )}
                      </div>
                    ))}

                    {/* Daftar Pustaka */}
                    {generatedWord.bibliography?.length > 0 && (
                      <div className="mt-10 pt-6 border-t border-slate-300">
                        <h2 className="text-center font-bold text-lg uppercase mb-4">DAFTAR PUSTAKA</h2>
                        <div className="space-y-2 text-left text-sm">
                          {generatedWord.bibliography.map((ref, i) => (
                            <p key={i} className="pl-8 -indent-8">{ref}</p>
                          ))}
                        </div>
                      </div>
                    )}

                    {/* Footer Halaman */}
                    <div className="mt-12 pt-3 border-t border-slate-200 text-center text-xs text-slate-400">
                      {generatedWord.formatting.footerText} {generatedWord.formatting.showPageNumbers ? '• Halaman 1' : ''}
                    </div>
                  </div>
                </div>
              )}
            </div>
          )}

          {/* ================================================================
              4. RIWAYAT DOKUMEN
             ================================================================ */}
          {activeMenu === 'history' && (
            <div className="bg-white rounded-2xl border border-slate-200 p-6 md:p-8 shadow-xs space-y-6">
              <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4 border-b border-slate-200 pb-4">
                <div>
                  <h2 className="text-xl font-extrabold text-slate-900">Riwayat & Penyimpanan Dokumen</h2>
                  <p className="text-xs text-slate-500 mt-1">Kelola, buka kembali, edit ulang, atau unduh presentasi PPT dan dokumen Word Anda.</p>
                </div>
                <div className="flex flex-wrap items-center gap-2">
                  <div className="relative">
                    <Search className="w-4 h-4 text-slate-400 absolute left-3 top-2.5" />
                    <input
                      type="text"
                      placeholder="Cari nama atau jenis dokumen..."
                      value={historySearch}
                      onChange={e => setHistorySearch(e.target.value)}
                      className="pl-9 pr-4 py-2 rounded-xl border border-slate-300 text-xs w-56"
                    />
                  </div>
                  <select
                    value={historyFilter}
                    onChange={e => setHistoryFilter(e.target.value)}
                    className="px-3 py-2 rounded-xl border border-slate-300 text-xs font-semibold bg-white"
                  >
                    <option value="ALL">Semua Jenis</option>
                    <option value="PPT">PowerPoint (.PPTX)</option>
                    <option value="WORD">Microsoft Word (.DOCX)</option>
                  </select>
                </div>
              </div>

              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="border-b border-slate-200 text-xs font-extrabold text-slate-500 uppercase">
                      <th className="py-3 px-4">Nama Dokumen</th>
                      <th className="py-3 px-4">Jenis</th>
                      <th className="py-3 px-4">Kategori / Template</th>
                      <th className="py-3 px-4">Tanggal Dibuat</th>
                      <th className="py-3 px-4 text-right">Aksi</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 text-sm">
                    {documentsHistory
                      .filter(d => historyFilter === 'ALL' || d.type === historyFilter)
                      .filter(d =>
                        d.title.toLowerCase().includes(historySearch.toLowerCase()) ||
                        d.subType.toLowerCase().includes(historySearch.toLowerCase())
                      )
                      .map(doc => (
                        <tr key={doc.id} className="hover:bg-slate-50/80">
                          <td className="py-3.5 px-4 font-bold text-slate-900 max-w-xs truncate">{doc.title}</td>
                          <td className="py-3.5 px-4">
                            <span className={`text-xs font-bold px-2.5 py-1 rounded-lg ${
                              doc.type === 'PPT' ? 'bg-indigo-100 text-indigo-800' : 'bg-purple-100 text-purple-800'
                            }`}>
                              {doc.type}
                            </span>
                          </td>
                          <td className="py-3.5 px-4 text-xs text-slate-600">{doc.subType}</td>
                          <td className="py-3.5 px-4 text-xs text-slate-500">{doc.createdAt}</td>
                          <td className="py-3.5 px-4 text-right space-x-2">
                            <button
                              onClick={() => openDocumentFromHistory(doc)}
                              className="px-3 py-1.5 rounded-lg bg-indigo-950 text-white text-xs font-bold hover:bg-indigo-800"
                            >
                              Buka & Edit
                            </button>
                            <button
                              onClick={() => {
                                setDocumentsHistory(prev => prev.filter(item => item.id !== doc.id));
                                showNotify('Dokumen dihapus dari riwayat.', 'info');
                              }}
                              className="p-1.5 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50"
                              title="Hapus Dokumen"
                            >
                              <Trash2 className="w-4 h-4 inline" />
                            </button>
                          </td>
                        </tr>
                      ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* ================================================================
              5. TEMPLATE DOKUMEN (GALERI LENGKAP PPT & WORD)
             ================================================================ */}
          {activeMenu === 'templates' && (
            <div className="space-y-8">
              <div className="bg-white rounded-2xl border border-slate-200 p-6 md:p-8 shadow-xs">
                <h2 className="text-xl font-extrabold text-slate-900 mb-1">Galeri Template PowerPoint (10 Gaya Desain)</h2>
                <p className="text-xs text-slate-500 mb-6">Klik salah satu template di bawah ini untuk langsung memulai presentasi dengan gaya desain tersebut.</p>
                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-4">
                  {PPT_TEMPLATES.map(tpl => (
                    <div
                      key={tpl.id}
                      onClick={() => {
                        setPptForm({ ...pptForm, templateId: tpl.id });
                        setPptMode('form');
                        setActiveMenu('ppt');
                        showNotify(`Template "${tpl.name}" dipilih.`, 'info');
                      }}
                      className="rounded-2xl border border-slate-200 hover:border-purple-500 overflow-hidden cursor-pointer group transition-all shadow-xs hover:shadow-md"
                    >
                      <div className="h-24 p-4 flex flex-col justify-between" style={{ backgroundColor: tpl.bg }}>
                        <span className="text-[10px] font-bold px-2 py-0.5 rounded w-fit text-white" style={{ backgroundColor: tpl.accent }}>
                          {tpl.badge}
                        </span>
                        <div className="space-y-1">
                          <div className="h-2 w-3/4 rounded" style={{ backgroundColor: tpl.text }} />
                          <div className="h-1.5 w-1/2 rounded opacity-60" style={{ backgroundColor: tpl.text }} />
                        </div>
                      </div>
                      <div className="p-3.5 bg-white">
                        <p className="text-xs font-extrabold text-slate-900 group-hover:text-purple-700">{tpl.name}</p>
                        <p className="text-[11px] text-indigo-600 font-semibold mt-1">Gunakan Template →</p>
                      </div>
                    </div>
                  ))}
                </div>
              </div>

              <div className="bg-white rounded-2xl border border-slate-200 p-6 md:p-8 shadow-xs">
                <h2 className="text-xl font-extrabold text-slate-900 mb-1">Jenis Dokumen Microsoft Word (18 Struktur Baku)</h2>
                <p className="text-xs text-slate-500 mb-6">Pilih jenis dokumen akademis, pembelajaran, maupun administrasi untuk disusun otomatis oleh AI.</p>
                <div className="grid grid-cols-1 sm:grid-cols-2 md:grid-cols-3 gap-3.5">
                  {WORD_DOC_TYPES.map((dt, idx) => (
                    <div
                      key={dt}
                      onClick={() => {
                        setWordForm({ ...wordForm, docType: dt });
                        setWordMode('form');
                        setActiveMenu('word');
                        showNotify(`Jenis dokumen "${dt}" dipilih.`, 'info');
                      }}
                      className="p-4 rounded-xl border border-slate-200 hover:border-purple-500 hover:bg-purple-50/40 cursor-pointer flex items-center justify-between transition-all"
                    >
                      <div className="flex items-center gap-3">
                        <span className="w-7 h-7 rounded-lg bg-purple-100 text-purple-800 text-xs font-extrabold flex items-center justify-center">
                          {idx + 1}
                        </span>
                        <span className="text-xs font-bold text-slate-800">{dt}</span>
                      </div>
                      <ChevronRight className="w-4 h-4 text-slate-400" />
                    </div>
                  ))}
                </div>
              </div>
            </div>
          )}

          {/* ================================================================
              6. PENGATURAN API KEY GOOGLE GEMINI
             ================================================================ */}
          {activeMenu === 'api' && (
            <div className="max-w-3xl mx-auto bg-white rounded-2xl border border-slate-200 p-6 md:p-8 shadow-xs space-y-6">
              <div className="border-b border-slate-200 pb-4 flex items-center justify-between">
                <div>
                  <h2 className="text-xl font-extrabold text-slate-900">Pengaturan Google Gemini API Key</h2>
                  <p className="text-xs text-slate-500 mt-1">Konfigurasikan kunci API dari Google AI Studio dan pilih model AI yang digunakan.</p>
                </div>
                <span className={`px-3 py-1 rounded-full text-xs font-bold flex items-center gap-1.5 ${
                  apiStatus.connected ? 'bg-emerald-100 text-emerald-800' : 'bg-rose-100 text-rose-800'
                }`}>
                  <span className={`w-2 h-2 rounded-full ${apiStatus.connected ? 'bg-emerald-600' : 'bg-rose-600'}`} />
                  {apiStatus.connected ? 'Terhubung' : 'Terputus'}
                </span>
              </div>

              {/* Status Tersimpan (Tidak pernah menampilkan API Key secara terbuka) */}
              <div className="p-4 rounded-xl bg-slate-900 text-slate-200 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                <div className="flex items-center gap-3">
                  <KeyRound className="w-5 h-5 text-purple-400 shrink-0" />
                  <div>
                    <p className="text-xs font-bold text-white">Status Kunci API Saat Ini:</p>
                    <p className="text-xs text-slate-400 font-mono mt-0.5">
                      {apiKey ? 'AIza•••••••••••••••••••••••••••••••••••• (Tersimpan Aman di Sesi)' : 'Menggunakan Kunci Bawaan Sistem Terpadu'}
                    </p>
                  </div>
                </div>
                {apiKey && (
                  <button
                    onClick={() => {
                      setApiKey('');
                      setApiKeyInput('');
                      showNotify('API Key kustom telah dihapus dari sesi.', 'info');
                      addLog('Menghapus API Key kustom', 'Sukses');
                    }}
                    className="px-3 py-1.5 rounded-lg bg-rose-600/20 border border-rose-500/40 text-rose-300 hover:bg-rose-600 hover:text-white text-xs font-bold"
                  >
                    Hapus API Key
                  </button>
                )}
              </div>

              <div className="space-y-4">
                <div>
                  <label className="block text-xs font-bold text-slate-700 mb-1.5">Masukkan / Ganti Google Gemini API Key (Google AI Studio)</label>
                  <input
                    type="password"
                    placeholder="Masukkan API Key Anda (contoh: AIzaSy...)"
                    value={apiKeyInput}
                    onChange={e => setApiKeyInput(e.target.value)}
                    className="w-full px-4 py-2.5 rounded-xl border border-slate-300 text-sm font-mono"
                  />
                  <p className="text-[11px] text-slate-500 mt-1">
                    Kunci API tidak akan pernah ditampilkan secara terbuka setelah disimpan dan tidak ditanam di dalam source code.
                  </p>
                </div>

                <div>
                  <label className="block text-xs font-bold text-slate-700 mb-1.5">Konfigurasi Model Google Gemini</label>
                  <select
                    value={selectedModel}
                    onChange={e => setSelectedModel(e.target.value)}
                    className="w-full px-4 py-2.5 rounded-xl border border-slate-300 text-sm bg-white font-semibold"
                  >
                    {GEMINI_MODELS.map(m => (
                      <option key={m.id} value={m.id}>{m.name}</option>
                    ))}
                  </select>
                </div>

                <div className="flex flex-wrap gap-3 pt-2">
                  <button
                    type="button"
                    onClick={() => {
                      if (!apiKeyInput.trim()) {
                        showNotify('Masukkan API Key terlebih dahulu sebelum menyimpan.', 'error');
                        return;
                      }
                      setApiKey(apiKeyInput.trim());
                      setApiKeyInput('');
                      showNotify('API Key berhasil disimpan dengan aman!', 'success');
                      addLog('Memperbarui konfigurasi API Key', 'Sukses');
                    }}
                    className="px-5 py-2.5 rounded-xl bg-indigo-950 hover:bg-indigo-800 text-white text-xs font-bold flex items-center gap-2"
                  >
                    <Save className="w-4 h-4" />
                    <span>Simpan API Key</span>
                  </button>

                  <button
                    type="button"
                    disabled={isTestingApi}
                    onClick={() => handleTestApiConnection()}
                    className="px-5 py-2.5 rounded-xl bg-purple-700 hover:bg-purple-600 text-white text-xs font-bold flex items-center gap-2"
                  >
                    {isTestingApi ? <Loader2 className="w-4 h-4 animate-spin" /> : <RefreshCw className="w-4 h-4" />}
                    <span>Tes Koneksi API</span>
                  </button>
                </div>

                <div className={`p-4 rounded-xl border text-xs ${
                  apiStatus.connected ? 'bg-emerald-50 border-emerald-200 text-emerald-900' : 'bg-rose-50 border-rose-200 text-rose-900'
                }`}>
                  <p className="font-bold">Log Status Koneksi ({apiStatus.lastTested}):</p>
                  <p className="mt-0.5">{apiStatus.message}</p>
                </div>
              </div>
            </div>
          )}

          {/* ================================================================
              7. PANDUAN PENGGUNAAN
             ================================================================ */}
          {activeMenu === 'guide' && (
            <div className="bg-white rounded-2xl border border-slate-200 p-6 md:p-8 shadow-xs space-y-6">
              <div className="border-b border-slate-200 pb-4">
                <h2 className="text-xl font-extrabold text-slate-900">Panduan Penggunaan {appIdentity.name}</h2>
                <p className="text-xs text-slate-500 mt-1">Langkah cepat memaksimalkan pembuatan presentasi PowerPoint dan dokumen Word otomatis.</p>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                <div className="p-5 rounded-2xl bg-indigo-50/70 border border-indigo-100 space-y-2.5">
                  <h3 className="font-extrabold text-indigo-950 text-sm flex items-center gap-2">
                    <Presentation className="w-4 h-4 text-indigo-700" />
                    <span>1. Cara Membuat Presentasi PowerPoint (.PPTX)</span>
                  </h3>
                  <ol className="list-decimal list-inside text-xs text-slate-700 space-y-1.5 leading-relaxed">
                    <li>Buka menu <strong>Generator PowerPoint</strong> di sidebar kiri.</li>
                    <li>Isi Judul, Topik Utama, Sasaran Audiens, dan pilih jumlah slide (5–30 slide).</li>
                    <li>Pilih salah satu dari 10 tema desain korporat atau akademik.</li>
                    <li>Klik <strong>Generate Presentasi Sekarang</strong> dan tunggu AI menyusun slide.</li>
                    <li>Gunakan <strong>Editor Slide</strong> untuk mengubah teks, menyisipkan gambar, atau meminta AI membuat ulang slide tertentu.</li>
                    <li>Klik <strong>Download PowerPoint (.PPTX)</strong> untuk mengunduh file asli yang dapat diedit di Microsoft PowerPoint.</li>
                  </ol>
                </div>

                <div className="p-5 rounded-2xl bg-purple-50/70 border border-purple-100 space-y-2.5">
                  <h3 className="font-extrabold text-purple-950 text-sm flex items-center gap-2">
                    <FileText className="w-4 h-4 text-purple-700" />
                    <span>2. Cara Membuat Dokumen Microsoft Word (.DOCX)</span>
                  </h3>
                  <ol className="list-decimal list-inside text-xs text-slate-700 space-y-1.5 leading-relaxed">
                    <li>Buka menu <strong>Generator Word</strong> dan pilih dari 18 jenis dokumen (Makalah, Skripsi, RPS, SOP, dll).</li>
                    <li>Atur ukuran kertas (A4/F4/Letter), margin, jenis huruf, dan spasi baris.</li>
                    <li>Klik <strong>Generate Dokumen Word Sekarang</strong> untuk menghasilkan sampul, kata pengantar, daftar isi otomatis, BAB, dan tabel.</li>
                    <li>Gunakan tombol AI di editor (<em>Parafrase, Tata Bahasa, Kembangkan, Ringkas</em>) untuk menyempurnakan tiap bagian.</li>
                    <li>Klik <strong>Download Word (.DOCX)</strong> untuk mengunduh dokumen resmi siap cetak/edit di MS Word.</li>
                  </ol>
                </div>

                <div className="p-5 rounded-2xl bg-slate-50 border border-slate-200 space-y-2">
                  <h3 className="font-extrabold text-slate-900 text-sm flex items-center gap-2">
                    <KeyRound className="w-4 h-4 text-slate-700" />
                    <span>3. Mendapatkan API Key Google Gemini Gratis</span>
                  </h3>
                  <p className="text-xs text-slate-600 leading-relaxed">
                    Kunjungi <strong>Google AI Studio (aistudio.google.com)</strong>, masuk dengan akun Google Anda, klik menu <em>Get API Key → Create API Key</em>, lalu salin dan tempelkan ke menu <strong>Pengaturan API Key</strong> di aplikasi ini.
                  </p>
                </div>

                <div className="p-5 rounded-2xl bg-amber-50/80 border border-amber-200 space-y-2">
                  <h3 className="font-extrabold text-amber-950 text-sm flex items-center gap-2">
                    <AlertTriangle className="w-4 h-4 text-amber-700" />
                    <span>4. Verifikasi Referensi & Sitasi Ilmiah</span>
                  </h3>
                  <p className="text-xs text-amber-900 leading-relaxed">
                    Demi menjunjung tinggi integritas akademik, sistem AI dilarang mengarang DOI atau jurnal fiktif. Selalu verifikasi kembali daftar pustaka pada database jurnal resmi sebelum publikasi ilmiah.
                  </p>
                </div>
              </div>
            </div>
          )}

          {/* ================================================================
              8. ADMIN PANEL (DILINDUNGI AUTENTIKASI)
             ================================================================ */}
          {activeMenu === 'admin' && (
            <div>
              {!isAdminAuthenticated ? (
                <div className="max-w-md mx-auto bg-white rounded-2xl border border-slate-200 p-8 shadow-lg text-center space-y-5">
                  <div className="w-14 h-14 rounded-2xl bg-indigo-950 text-purple-300 flex items-center justify-center mx-auto">
                    <Lock className="w-7 h-7" />
                  </div>
                  <div>
                    <h2 className="text-xl font-extrabold text-slate-900">Akses Terbatas Administrator</h2>
                    <p className="text-xs text-slate-500 mt-1">Masukkan kata sandi Administrator untuk mengelola sistem, pengguna, batas kuota, dan log aktivitas.</p>
                  </div>
                  <form onSubmit={handleAdminLogin} className="space-y-4 text-left">
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">Kata Sandi Administrator</label>
                      <input
                        type="password"
                        required
                        placeholder="Masukkan sandi (default: admin123)"
                        value={adminPasswordInput}
                        onChange={e => setAdminPasswordInput(e.target.value)}
                        className="w-full px-4 py-2.5 rounded-xl border border-slate-300 text-sm"
                      />
                    </div>
                    <button
                      type="submit"
                      className="w-full py-3 rounded-xl bg-gradient-to-r from-indigo-950 to-purple-800 text-white font-bold text-sm"
                    >
                      Masuk ke Admin Panel
                    </button>
                  </form>
                </div>
              ) : (
                <div className="space-y-6">
                  {/* Header Admin */}
                  <div className="bg-slate-900 text-white p-6 rounded-2xl flex flex-wrap items-center justify-between gap-4">
                    <div className="flex items-center gap-3">
                      <ShieldCheck className="w-8 h-8 text-purple-400" />
                      <div>
                        <h2 className="text-lg font-extrabold">Panel Kontrol Administrator</h2>
                        <p className="text-xs text-slate-400">Manajemen Identitas Aplikasi, Hak Akses Pengguna, Kuota AI, dan Log Sistem</p>
                      </div>
                    </div>
                    <button
                      onClick={() => {
                        setIsAdminAuthenticated(false);
                        showNotify('Sesi Administrator dikunci kembali.', 'info');
                      }}
                      className="px-4 py-2 rounded-xl bg-rose-600 hover:bg-rose-700 text-white text-xs font-bold flex items-center gap-1.5"
                    >
                      <Lock className="w-3.5 h-3.5" />
                      <span>Kunci Sesi Admin</span>
                    </button>
                  </div>

                  {/* Statistik Admin */}
                  <div className="grid grid-cols-1 sm:grid-cols-4 gap-4">
                    <div className="bg-white p-5 rounded-2xl border border-slate-200">
                      <p className="text-xs text-slate-500 font-bold">Total Pengguna Terdaftar</p>
                      <p className="text-2xl font-extrabold text-slate-900 mt-1">{usersList.length} Akun</p>
                    </div>
                    <div className="bg-white p-5 rounded-2xl border border-slate-200">
                      <p className="text-xs text-slate-500 font-bold">Total PPT Dihasilkan</p>
                      <p className="text-2xl font-extrabold text-indigo-700 mt-1">{totalPptDocs} Presentasi</p>
                    </div>
                    <div className="bg-white p-5 rounded-2xl border border-slate-200">
                      <p className="text-xs text-slate-500 font-bold">Total Word Dihasilkan</p>
                      <p className="text-2xl font-extrabold text-purple-700 mt-1">{totalWordDocs} Dokumen</p>
                    </div>
                    <div className="bg-white p-5 rounded-2xl border border-slate-200">
                      <p className="text-xs text-slate-500 font-bold">Kapasitas Penyimpanan</p>
                      <p className="text-2xl font-extrabold text-emerald-700 mt-1">14% / {adminSettings.maxStorageMB} MB</p>
                    </div>
                  </div>

                  {/* Pengaturan Identitas Aplikasi & Batas Penggunaan */}
                  <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
                    <div className="bg-white p-6 rounded-2xl border border-slate-200 space-y-4">
                      <h3 className="text-sm font-extrabold text-slate-900">Identitas Aplikasi & Konfigurasi AI</h3>
                      <div>
                        <label className="block text-xs font-bold text-slate-600 mb-1">Nama Utama Aplikasi</label>
                        <input
                          type="text"
                          value={appIdentity.name}
                          onChange={e => setAppIdentity({ ...appIdentity, name: e.target.value })}
                          className="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm"
                        />
                      </div>
                      <div>
                        <label className="block text-xs font-bold text-slate-600 mb-1">Model AI Default Sistem</label>
                        <select
                          value={selectedModel}
                          onChange={e => setSelectedModel(e.target.value)}
                          className="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm bg-white"
                        >
                          {GEMINI_MODELS.map(m => (
                            <option key={m.id} value={m.id}>{m.name}</option>
                          ))}
                        </select>
                      </div>
                      <div className="grid grid-cols-2 gap-3">
                        <div>
                          <label className="block text-xs font-bold text-slate-600 mb-1">Batas Generasi / Hari</label>
                          <input
                            type="number"
                            value={adminSettings.dailyLimitPerUser}
                            onChange={e => setAdminSettings({ ...adminSettings, dailyLimitPerUser: Number(e.target.value) })}
                            className="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm"
                          />
                        </div>
                        <div>
                          <label className="block text-xs font-bold text-slate-600 mb-1">Kuota Storage (MB)</label>
                          <input
                            type="number"
                            value={adminSettings.maxStorageMB}
                            onChange={e => setAdminSettings({ ...adminSettings, maxStorageMB: Number(e.target.value) })}
                            className="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm"
                          />
                        </div>
                      </div>
                      <button
                        onClick={() => {
                          showNotify('Pengaturan sistem berhasil disimpan!', 'success');
                          addLog('Memperbarui konfigurasi sistem di Admin Panel', 'Sukses', 'Administrator');
                        }}
                        className="px-4 py-2 rounded-xl bg-indigo-950 text-white text-xs font-bold"
                      >
                        Simpan Konfigurasi Sistem
                      </button>
                    </div>

                    {/* Manajemen Pengguna & Hak Akses */}
                    <div className="bg-white p-6 rounded-2xl border border-slate-200 space-y-4">
                      <h3 className="text-sm font-extrabold text-slate-900">Manajemen Pengguna & Hak Akses</h3>
                      <div className="space-y-2.5">
                        {usersList.map(u => (
                          <div key={u.id} className="p-3 rounded-xl border border-slate-200 flex items-center justify-between">
                            <div>
                              <p className="text-xs font-bold text-slate-900">{u.name}</p>
                              <p className="text-[11px] text-slate-500">{u.email} • {u.docsCount} dokumen</p>
                            </div>
                            <select
                              value={u.role}
                              onChange={e => {
                                setUsersList(prev => prev.map(item => item.id === u.id ? { ...item, role: e.target.value } : item));
                                showNotify(`Hak akses ${u.name} diperbarui.`, 'info');
                              }}
                              className="px-2.5 py-1 rounded-lg border border-slate-300 text-xs font-semibold bg-white"
                            >
                              <option>Administrator</option>
                              <option>Dosen / Peneliti</option>
                              <option>Pengguna Standar</option>
                            </select>
                          </div>
                        ))}
                      </div>
                    </div>
                  </div>

                  {/* Log Aktivitas Sistem */}
                  <div className="bg-white p-6 rounded-2xl border border-slate-200 space-y-3">
                    <h3 className="text-sm font-extrabold text-slate-900 flex items-center gap-2">
                      <Activity className="w-4 h-4 text-purple-600" />
                      <span>Log Aktivitas Sistem Real-Time</span>
                    </h3>
                    <div className="max-h-56 overflow-y-auto divide-y divide-slate-100 text-xs">
                      {systemLogs.map(log => (
                        <div key={log.id} className="py-2.5 flex items-center justify-between">
                          <div>
                            <span className="font-mono text-slate-400 mr-2">[{log.time}]</span>
                            <span className="font-bold text-slate-800 mr-2">{log.user}:</span>
                            <span className="text-slate-600">{log.action}</span>
                          </div>
                          <span className={`px-2 py-0.5 rounded font-bold ${
                            log.status === 'Sukses' ? 'bg-emerald-100 text-emerald-800' : 'bg-rose-100 text-rose-800'
                          }`}>
                            {log.status}
                          </span>
                        </div>
                      ))}
                    </div>
                  </div>
                </div>
              )}
            </div>
          )}

        </main>
      </div>
    </div>
  );
}