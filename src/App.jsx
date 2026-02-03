import React, { useState, useEffect, useRef } from 'react';
import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';
import {
    BookOpen,
    PenTool,
    Mic,
    Search,
    FileText,
    ChevronRight,
    CheckCircle,
    Brain,
    Moon,
    Sun,
    Settings,
    Plus,
    Trash,
    Users,
    Lock,
    Upload,
    Download,
    FileSpreadsheet
} from './components/Icons';

// --- DEFAULT DATA ---
const defaultCategories = {
    "Sastra": {
        title: "Sastra & Penulisan Kreatif",
        description: "Anda memiliki jiwa seni yang kuat. Bakat Anda terletak pada pengolahan imajinasi menjadi karya tulis yang indah.",
        careers: "Novelis, Cerpenis, Penyair, Penulis Skenario, Content Writer Kreatif."
    },
    "Penyuntingan": {
        title: "Penyuntingan & Editorial",
        description: "Anda memiliki mata yang jeli dan ketelitian tinggi. Anda perfeksionis dalam hal kaidah bahasa.",
        careers: "Editor Buku, Proofreader, Copy Editor, Penerjemah."
    },
    "Linguistik": {
        title: "Linguistik & Penelitian Bahasa",
        description: "Anda adalah pemikir analitis. Anda tertarik membedah bahasa sebagai sebuah sistem dan ilmu pengetahuan.",
        careers: "Linguis, Peneliti Bahasa, Lexicographer (Penyusun Kamus), Dosen Bahasa."
    },
    "Retorika": {
        title: "Retorika & Public Speaking",
        description: "Kekuatan Anda ada pada lisan. Anda mampu memengaruhi dan menghibur orang lain melalui ucapan.",
        careers: "Juru Bicara, Pembawa Acara (MC), Negosiator, Guru/Pengajar, Politisi."
    },
    "Jurnalistik": {
        title: "Jurnalistik & Penulisan Faktual",
        description: "Anda memiliki rasa ingin tahu tinggi terhadap realitas. Anda suka menyampaikan informasi yang akurat.",
        careers: "Wartawan, Reporter, Penulis Artikel Berita, Technical Writer."
    },
    "Pengajaran": {
        title: "Pengajaran & Edukasi",
        description: "Anda memiliki kesabaran dan keinginan kuat untuk membagikan ilmu bahasa kepada orang lain.",
        careers: "Guru Bahasa Indonesia, Tutor BIPA, Pelatih Debat, Edukator."
    }
};

const defaultQuestions = [
    { id: 1, text: "Saya lebih suka membaca novel atau puisi daripada membaca berita koran.", category: "Sastra" },
    { id: 2, text: "Saya sering merasa terganggu jika melihat kesalahan ejaan atau tanda baca di media sosial.", category: "Penyuntingan" },
    { id: 3, text: "Saya suka menganalisis mengapa sebuah kalimat terdengar rancu atau tidak efektif.", category: "Linguistik" },
    { id: 4, text: "Saya merasa percaya diri ketika harus mempresentasikan ide di depan orang banyak.", category: "Retorika" },
    { id: 5, text: "Saya suka menulis tentang kejadian nyata yang sedang hangat diperbincangkan.", category: "Jurnalistik" },
    { id: 6, text: "Saya memiliki imajinasi yang kuat dan suka mengarang cerita fiksi.", category: "Sastra" },
    { id: 7, text: "Saya teliti dan sabar dalam membaca ulang sebuah teks panjang untuk mencari kesalahan.", category: "Penyuntingan" },
    { id: 8, text: "Saya penasaran dengan asal-usul kata (etimologi) dan perubahan makna kata.", category: "Linguistik" },
    { id: 9, text: "Saya pandai meyakinkan orang lain melalui argumen lisan dalam debat atau diskusi.", category: "Retorika" },
    { id: 10, text: "Saya lebih suka menyampaikan fakta objektif daripada opini pribadi.", category: "Jurnalistik" },
    { id: 11, text: "Saya bisa mengekspresikan perasaan mendalam melalui kata-kata kiasan atau metafora.", category: "Sastra" },
    { id: 12, text: "Saya tertarik mempelajari struktur tata bahasa (SPOK) secara mendalam.", category: "Linguistik" },
    { id: 13, text: "Saya ingin menjadi pembawa acara (MC) atau penyiar berita.", category: "Retorika" },
    { id: 14, text: "Saya menikmati proses memperbaiki naskah orang lain agar lebih enak dibaca.", category: "Penyuntingan" },
    { id: 15, text: "Saya suka mewawancarai orang untuk menggali informasi.", category: "Jurnalistik" },
    { id: 16, text: "Saya senang menjelaskan aturan tata bahasa kepada teman yang bertanya.", category: "Pengajaran" },
    { id: 17, text: "Saya merasa bangga ketika seseorang mengerti apa yang saya ajarkan.", category: "Pengajaran" }
];

function App() {
    // -- STATE MANAGEMENT --
    const [gameState, setGameState] = useState('welcome');

    // Load data from localStorage or use default
    const [categories, setCategories] = useState(() => {
        const saved = localStorage.getItem('minabahasa_categories');
        return saved ? JSON.parse(saved) : defaultCategories;
    });

    const [questions, setQuestions] = useState(() => {
        const saved = localStorage.getItem('minabahasa_questions');
        return saved ? JSON.parse(saved) : defaultQuestions;
    });

    // Password State
    const [adminPassword, setAdminPassword] = useState(() => {
        return localStorage.getItem('minabahasa_admin_pass') || 'admin123';
    });

    const [currentQuestion, setCurrentQuestion] = useState(0);
    const [userAnswers, setUserAnswers] = useState({});
    const [darkMode, setDarkMode] = useState(false);
    const [isTransitioning, setIsTransitioning] = useState(false);
    const [adminPassInput, setAdminPassInput] = useState('');
    const [adminError, setAdminError] = useState('');

    // Save changes
    useEffect(() => {
        localStorage.setItem('minabahasa_categories', JSON.stringify(categories));
    }, [categories]);

    useEffect(() => {
        localStorage.setItem('minabahasa_questions', JSON.stringify(questions));
    }, [questions]);

    useEffect(() => {
        localStorage.setItem('minabahasa_admin_pass', adminPassword);
    }, [adminPassword]);

    useEffect(() => {
        if (darkMode) {
            document.documentElement.classList.add('dark');
        } else {
            document.documentElement.classList.remove('dark');
        }
    }, [darkMode]);

    // -- HELPER FUNCTIONS --
    const getIconForCategory = (key) => {
        const iconProps = { className: "w-8 h-8 " + (darkMode ? "text-indigo-400" : "text-indigo-600") };
        switch (key) {
            case "Sastra": return <PenTool {...iconProps} className="w-8 h-8 text-purple-600 dark:text-purple-400" />;
            case "Penyuntingan": return <CheckCircle {...iconProps} className="w-8 h-8 text-green-600 dark:text-green-400" />;
            case "Linguistik": return <Search {...iconProps} className="w-8 h-8 text-blue-600 dark:text-blue-400" />;
            case "Retorika": return <Mic {...iconProps} className="w-8 h-8 text-red-600 dark:text-red-400" />;
            case "Jurnalistik": return <FileText {...iconProps} className="w-8 h-8 text-orange-600 dark:text-orange-400" />;
            case "Pengajaran": return <Users {...iconProps} className="w-8 h-8 text-teal-600 dark:text-teal-400" />;
            default: return <Brain {...iconProps} className="w-8 h-8 text-slate-600 dark:text-slate-400" />;
        }
    };

    const toggleTheme = () => setDarkMode(!darkMode);

    const handleStart = () => {
        setGameState('quiz');
        setCurrentQuestion(0);
        setUserAnswers({});
        setIsTransitioning(false);
    };

    const handleAnswer = (value) => {
        if (isTransitioning) return;
        setIsTransitioning(true);
        setUserAnswers(prev => ({ ...prev, [currentQuestion]: value }));

        if (currentQuestion < questions.length - 1) {
            setTimeout(() => {
                setCurrentQuestion(prev => prev + 1);
                setIsTransitioning(false);
            }, 200);
        } else {
            setGameState('result');
            setIsTransitioning(false);
        }
    };

    const handleBack = () => {
        if (isTransitioning) return;
        if (currentQuestion > 0) {
            setCurrentQuestion(prev => prev - 1);
        }
    };

    const calculateScores = () => {
        const finalScores = {};
        Object.keys(categories).forEach(cat => finalScores[cat] = 0);

        questions.forEach((q, index) => {
            const answerValue = userAnswers[index];
            if (answerValue !== undefined && finalScores[q.category] !== undefined) {
                finalScores[q.category] += answerValue;
            }
        });
        return finalScores;
    };

    const scores = calculateScores();

    const getDominantCategory = () => {
        let maxScore = -999;
        let dominant = Object.keys(categories)[0];
        Object.entries(scores).forEach(([key, value]) => {
            if (value > maxScore) {
                maxScore = value;
                dominant = key;
            }
        });
        return dominant;
    };

    const sortedCategories = Object.entries(scores).sort((a, b) => b[1] - a[1]);

    // -- ADMIN LOGIC --
    const handleAdminLogin = (e) => {
        e.preventDefault();
        if (adminPassInput === adminPassword) {
            setGameState('admin_dashboard');
            setAdminError('');
            setAdminPassInput(''); // Clear input after success
        } else {
            setAdminError('Password salah!');
        }
    };

    const AdminDashboard = () => {
        const [activeTab, setActiveTab] = useState('questions'); // 'questions', 'categories', 'settings'

        // Temp state for editing
        const [newCatKey, setNewCatKey] = useState('');
        const [newCatTitle, setNewCatTitle] = useState('');
        const [newCatDesc, setNewCatDesc] = useState('');
        const [newCatCareer, setNewCatCareer] = useState('');

        const [newQText, setNewQText] = useState('');
        const [newQCat, setNewQCat] = useState(Object.keys(categories)[0]);

        const fileInputRef = useRef(null);

        // Change Password State
        const [oldPass, setOldPass] = useState('');
        const [newPass, setNewPass] = useState('');
        const [confirmPass, setConfirmPass] = useState('');
        const [passMsg, setPassMsg] = useState({ text: '', type: '' });

        const handleChangePassword = (e) => {
            e.preventDefault();
            if (oldPass !== adminPassword) {
                setPassMsg({ text: 'Password lama salah.', type: 'error' });
                return;
            }
            if (newPass.length < 4) {
                setPassMsg({ text: 'Password baru minimal 4 karakter.', type: 'error' });
                return;
            }
            if (newPass !== confirmPass) {
                setPassMsg({ text: 'Konfirmasi password tidak cocok.', type: 'error' });
                return;
            }
            setAdminPassword(newPass);
            setPassMsg({ text: 'Password berhasil diubah!', type: 'success' });
            setOldPass(''); setNewPass(''); setConfirmPass('');
        };

        const addCategory = () => {
            if (!newCatKey || !newCatTitle) return;
            if (categories[newCatKey]) {
                alert("Nama kategori (ID) sudah ada!");
                return;
            }
            setCategories(prev => ({
                ...prev,
                [newCatKey]: {
                    title: newCatTitle,
                    description: newCatDesc,
                    careers: newCatCareer
                }
            }));
            setNewCatKey(''); setNewCatTitle(''); setNewCatDesc(''); setNewCatCareer('');
        };

        const deleteCategory = (key) => {
            if (confirm(`Yakin ingin menghapus kategori ${key}? Pertanyaan terkait mungkin menjadi invalid.`)) {
                const newCats = { ...categories };
                delete newCats[key];
                setCategories(newCats);
            }
        };

        const addQuestion = () => {
            if (!newQText) return;
            const newId = Math.max(...questions.map(q => q.id), 0) + 1;
            setQuestions(prev => [...prev, { id: newId, text: newQText, category: newQCat }]);
            setNewQText('');
        };

        const deleteQuestion = (id) => {
            setQuestions(prev => prev.filter(q => q.id !== id));
        };

        const updateQuestionText = (id, newText) => {
            setQuestions(prev => prev.map(q => q.id === id ? { ...q, text: newText } : q));
        };

        const updateQuestionCat = (id, newCat) => {
            setQuestions(prev => prev.map(q => q.id === id ? { ...q, category: newCat } : q));
        };

        const updateCategoryData = (key, field, value) => {
            setCategories(prev => ({
                ...prev,
                [key]: {
                    ...prev[key],
                    [field]: value
                }
            }));
        }

        // --- EXCEL IMPORT/EXPORT FUNCTIONS ---
        const downloadTemplate = async () => {
            // Use ExcelJS for creating file with Validation
            const wb = new ExcelJS.Workbook();
            const ws = wb.addWorksheet('Template');
            const catList = Object.keys(categories);

            // Add headers
            ws.columns = [
                { header: 'Pertanyaan', key: 'question', width: 50 },
                { header: 'Kategori', key: 'category', width: 30 }
            ];

            // Add sample data
            ws.addRow(['Saya suka membaca novel.', catList[0] || "Sastra"]);
            ws.addRow(['Tulis pertanyaan Anda di sini...', '']);

            // Add Hidden Reference Sheet for Categories
            const wsRef = wb.addWorksheet('Data', { state: 'hidden' });
            catList.forEach((cat, index) => {
                wsRef.getCell(`A${index + 1}`).value = cat;
            });

            // Add Data Validation to column B (rows 2-1000)
            for (let i = 2; i <= 1000; i++) {
                ws.getCell(`B${i}`).dataValidation = {
                    type: 'list',
                    allowBlank: true,
                    formulae: [`Data!$A$1:$A$${catList.length}`]
                };
            }

            // Save file
            const buffer = await wb.xlsx.writeBuffer();
            const blob = new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
            const url = window.URL.createObjectURL(blob);
            const anchor = document.createElement("a");
            anchor.href = url;
            anchor.download = "template_soal_minabahasa.xlsx";
            anchor.click();
            window.URL.revokeObjectURL(url);
        };

        const handleFileUpload = (e) => {
            const file = e.target.files[0];
            if (!file) return;

            const reader = new FileReader();
            reader.onload = (evt) => {
                try {
                    const bstr = evt.target.result;
                    const wb = XLSX.read(bstr, { type: 'binary' });
                    const wsname = wb.SheetNames[0]; // Assuming data is in first sheet
                    const ws = wb.Sheets[wsname];

                    // Get raw data
                    const data = XLSX.utils.sheet_to_json(ws);

                    if (data.length === 0) {
                        alert("File kosong atau format salah!");
                        return;
                    }

                    // Validation & ID Generation
                    const importedQuestions = [];
                    let currentMaxId = Math.max(...questions.map(q => q.id), 0);
                    let successCount = 0;

                    data.forEach(row => {
                        // Flexible column mapping
                        const text = row['Pertanyaan'] || row['pertanyaan'] || row['question'];
                        const cat = row['Kategori'] || row['kategori'] || row['category'];

                        if (text && cat) {
                            // Check if category exists (case insensitive)
                            let matchedCat = Object.keys(categories).find(c => c.toLowerCase() === cat.toLowerCase());

                            if (!matchedCat) {
                                matchedCat = cat; // Fallback: use string as is
                            }

                            currentMaxId++;
                            importedQuestions.push({
                                id: currentMaxId,
                                text: text,
                                category: matchedCat
                            });
                            successCount++;
                        }
                    });

                    if (successCount > 0) {
                        setQuestions(prev => [...prev, ...importedQuestions]);
                        alert(`Berhasil mengimpor ${successCount} pertanyaan baru!`);
                    } else {
                        alert("Tidak ada data valid ditemukan. Pastikan header kolom adalah 'Pertanyaan' dan 'Kategori'.");
                    }

                } catch (error) {
                    console.error(error);
                    alert("Gagal membaca file Excel.");
                }
            };
            reader.readAsBinaryString(file);

            // Reset input
            if (fileInputRef.current) fileInputRef.current.value = "";
        };


        return (
            <div className="h-full flex flex-col">
                <div className="flex justify-between items-center mb-6">
                    <h2 className={`text-xl font-bold ${darkMode ? 'text-indigo-400' : 'text-indigo-900'}`}>Panel Guru</h2>
                    <button onClick={() => setGameState('welcome')} className="text-sm bg-slate-200 dark:bg-slate-700 px-3 py-1 rounded">Kembali ke Beranda</button>
                </div>

                {/* Tabs */}
                <div className="flex gap-2 mb-4 overflow-x-auto">
                    <button
                        onClick={() => setActiveTab('questions')}
                        className={`flex-1 py-2 px-3 whitespace-nowrap rounded-lg font-bold transition-colors ${activeTab === 'questions' ? (darkMode ? 'bg-indigo-600 text-white' : 'bg-indigo-100 text-indigo-800') : (darkMode ? 'bg-slate-800 text-slate-400' : 'bg-slate-100 text-slate-500')}`}
                    >
                        Edit Pertanyaan
                    </button>
                    <button
                        onClick={() => setActiveTab('categories')}
                        className={`flex-1 py-2 px-3 whitespace-nowrap rounded-lg font-bold transition-colors ${activeTab === 'categories' ? (darkMode ? 'bg-indigo-600 text-white' : 'bg-indigo-100 text-indigo-800') : (darkMode ? 'bg-slate-800 text-slate-400' : 'bg-slate-100 text-slate-500')}`}
                    >
                        Edit Kategori
                    </button>
                    <button
                        onClick={() => setActiveTab('settings')}
                        className={`flex-1 py-2 px-3 whitespace-nowrap rounded-lg font-bold transition-colors ${activeTab === 'settings' ? (darkMode ? 'bg-indigo-600 text-white' : 'bg-indigo-100 text-indigo-800') : (darkMode ? 'bg-slate-800 text-slate-400' : 'bg-slate-100 text-slate-500')}`}
                    >
                        <div className="flex items-center justify-center gap-2"><Settings size={16} /> Pengaturan</div>
                    </button>
                </div>

                <div className="flex-1 overflow-y-auto pr-2">
                    {activeTab === 'questions' && (
                        <div className="space-y-6">
                            {/* EXCEL IMPORT SECTION */}
                            <div className={`p-4 rounded-lg border flex flex-col gap-3 ${darkMode ? 'bg-green-900/20 border-green-800' : 'bg-green-50 border-green-200'}`}>
                                <div className="flex items-center gap-2">
                                    <FileSpreadsheet className="text-green-600" />
                                    <h3 className="font-bold text-green-800 dark:text-green-400">Import Excel</h3>
                                </div>
                                <div className="text-sm opacity-70">
                                    Unduh template, isi pertanyaan, lalu upload kembali untuk menambahkan banyak soal sekaligus.
                                </div>
                                <div className="flex gap-2">
                                    <button
                                        onClick={downloadTemplate}
                                        className={`flex-1 flex items-center justify-center gap-2 py-2 px-4 rounded text-sm font-bold transition-colors ${darkMode ? 'bg-slate-700 hover:bg-slate-600' : 'bg-white border border-slate-300 hover:bg-slate-50'}`}
                                    >
                                        <Download size={16} /> Download Template
                                    </button>
                                    <button
                                        onClick={() => fileInputRef.current.click()}
                                        className="flex-1 flex items-center justify-center gap-2 py-2 px-4 bg-green-600 hover:bg-green-700 text-white rounded text-sm font-bold transition-colors"
                                    >
                                        <Upload size={16} /> Upload Excel
                                    </button>
                                    <input
                                        type="file"
                                        ref={fileInputRef}
                                        onChange={handleFileUpload}
                                        accept=".xlsx, .xls"
                                        className="hidden"
                                    />
                                </div>
                            </div>

                            {/* Add New Question */}
                            <div className={`p-4 rounded-lg border-2 border-dashed ${darkMode ? 'border-slate-700 bg-slate-800/50' : 'border-slate-300 bg-slate-50'}`}>
                                <h3 className="font-bold text-sm mb-2 opacity-70">Tambah Pertanyaan Manual</h3>
                                <div className="flex gap-2 flex-col md:flex-row">
                                    <input
                                        type="text"
                                        value={newQText}
                                        onChange={(e) => setNewQText(e.target.value)}
                                        placeholder="Tulis pertanyaan..."
                                        className={`flex-1 p-2 rounded border ${darkMode ? 'bg-slate-700 border-slate-600' : 'bg-white border-slate-300'}`}
                                    />
                                    <select
                                        value={newQCat}
                                        onChange={(e) => setNewQCat(e.target.value)}
                                        className={`p-2 rounded border ${darkMode ? 'bg-slate-700 border-slate-600' : 'bg-white border-slate-300'}`}
                                    >
                                        {Object.keys(categories).map(key => (
                                            <option key={key} value={key}>{key}</option>
                                        ))}
                                    </select>
                                    <button onClick={addQuestion} className="bg-green-600 text-white p-2 rounded hover:bg-green-700"><Plus size={20} /></button>
                                </div>
                            </div>

                            {/* List Questions */}
                            <div className="space-y-3">
                                <div className="flex justify-between items-center px-1">
                                    <span className="text-sm font-bold opacity-50">Total: {questions.length} Pertanyaan</span>
                                    <button
                                        onClick={() => { if (confirm('Hapus semua pertanyaan?')) setQuestions([]); }}
                                        className="text-xs text-red-500 hover:underline"
                                    >
                                        Hapus Semua
                                    </button>
                                </div>
                                {questions.map((q, idx) => (
                                    <div key={q.id} className={`p-3 rounded-lg border flex gap-3 items-start ${darkMode ? 'bg-slate-800 border-slate-700' : 'bg-white border-slate-200'}`}>
                                        <span className="mt-2 text-xs font-bold opacity-50">#{idx + 1}</span>
                                        <div className="flex-1 space-y-2">
                                            <input
                                                type="text"
                                                value={q.text}
                                                onChange={(e) => updateQuestionText(q.id, e.target.value)}
                                                className={`w-full p-1 bg-transparent border-b focus:border-indigo-500 outline-none ${darkMode ? 'border-slate-600' : 'border-slate-300'}`}
                                            />
                                            <select
                                                value={q.category}
                                                onChange={(e) => updateQuestionCat(q.id, e.target.value)}
                                                className={`text-sm py-1 px-2 rounded ${darkMode ? 'bg-slate-700' : 'bg-slate-100'}`}
                                            >
                                                {Object.keys(categories).map(key => (
                                                    <option key={key} value={key}>{key}</option>
                                                ))}
                                            </select>
                                        </div>
                                        <button onClick={() => deleteQuestion(q.id)} className="text-red-400 hover:text-red-600 p-1"><Trash size={18} /></button>
                                    </div>
                                ))}
                            </div>
                        </div>
                    )}

                    {activeTab === 'categories' && (
                        <div className="space-y-6">
                            {/* Add New Category */}
                            <div className={`p-4 rounded-lg border-2 border-dashed ${darkMode ? 'border-slate-700 bg-slate-800/50' : 'border-slate-300 bg-slate-50'}`}>
                                <h3 className="font-bold text-sm mb-2 opacity-70">Tambah Cabang Potensi Baru</h3>
                                <div className="grid grid-cols-1 md:grid-cols-2 gap-2 mb-2">
                                    <input type="text" value={newCatKey} onChange={(e) => setNewCatKey(e.target.value)} placeholder="ID (Contoh: Filologi)" className={`p-2 rounded border ${darkMode ? 'bg-slate-700 border-slate-600' : 'bg-white border-slate-300'}`} />
                                    <input type="text" value={newCatTitle} onChange={(e) => setNewCatTitle(e.target.value)} placeholder="Judul Lengkap" className={`p-2 rounded border ${darkMode ? 'bg-slate-700 border-slate-600' : 'bg-white border-slate-300'}`} />
                                </div>
                                <input type="text" value={newCatDesc} onChange={(e) => setNewCatDesc(e.target.value)} placeholder="Deskripsi Singkat" className={`w-full p-2 mb-2 rounded border ${darkMode ? 'bg-slate-700 border-slate-600' : 'bg-white border-slate-300'}`} />
                                <input type="text" value={newCatCareer} onChange={(e) => setNewCatCareer(e.target.value)} placeholder="Rekomendasi Karir" className={`w-full p-2 mb-2 rounded border ${darkMode ? 'bg-slate-700 border-slate-600' : 'bg-white border-slate-300'}`} />
                                <button onClick={addCategory} className="w-full bg-green-600 text-white py-2 rounded hover:bg-green-700 flex justify-center items-center gap-2"><Plus size={18} /> Tambah Kategori</button>
                            </div>

                            {/* List Categories */}
                            <div className="space-y-4">
                                {Object.entries(categories).map(([key, data]) => (
                                    <div key={key} className={`p-4 rounded-lg border ${darkMode ? 'bg-slate-800 border-slate-700' : 'bg-white border-slate-200'}`}>
                                        <div className="flex justify-between items-start mb-2">
                                            <div className="flex items-center gap-2">
                                                {getIconForCategory(key)}
                                                <span className="font-bold text-lg">{key}</span>
                                            </div>
                                            <button onClick={() => deleteCategory(key)} className="text-red-400 hover:text-red-600"><Trash size={18} /></button>
                                        </div>
                                        <div className="space-y-2">
                                            <div className="text-xs opacity-50 uppercase font-bold">Judul</div>
                                            <input type="text" value={data.title} onChange={(e) => updateCategoryData(key, 'title', e.target.value)} className={`w-full p-1 bg-transparent border-b ${darkMode ? 'border-slate-600' : 'border-slate-300'}`} />

                                            <div className="text-xs opacity-50 uppercase font-bold">Deskripsi</div>
                                            <textarea value={data.description} onChange={(e) => updateCategoryData(key, 'description', e.target.value)} className={`w-full p-1 bg-transparent border rounded h-20 text-sm ${darkMode ? 'border-slate-600' : 'border-slate-300'}`}></textarea>

                                            <div className="text-xs opacity-50 uppercase font-bold">Karir</div>
                                            <input type="text" value={data.careers} onChange={(e) => updateCategoryData(key, 'careers', e.target.value)} className={`w-full p-1 bg-transparent border-b ${darkMode ? 'border-slate-600' : 'border-slate-300'}`} />
                                        </div>
                                    </div>
                                ))}
                            </div>
                        </div>
                    )}

                    {activeTab === 'settings' && (
                        <div className="space-y-6">
                            <div className={`p-6 rounded-lg border ${darkMode ? 'bg-slate-800 border-slate-700' : 'bg-white border-slate-200'}`}>
                                <div className="flex items-center gap-3 mb-6">
                                    <div className="p-3 bg-indigo-100 dark:bg-indigo-900 rounded-full text-indigo-600 dark:text-indigo-400">
                                        <Lock size={24} />
                                    </div>
                                    <div>
                                        <h3 className="font-bold text-lg">Keamanan</h3>
                                        <p className="text-sm opacity-70">Ubah password akses panel guru</p>
                                    </div>
                                </div>

                                <form onSubmit={handleChangePassword} className="space-y-4 max-w-md">
                                    <div>
                                        <label className="block text-sm font-bold mb-1 opacity-70">Password Lama</label>
                                        <input
                                            type="password"
                                            value={oldPass}
                                            onChange={(e) => setOldPass(e.target.value)}
                                            className={`w-full p-2 rounded border ${darkMode ? 'bg-slate-700 border-slate-600' : 'bg-slate-50 border-slate-300'}`}
                                        />
                                    </div>
                                    <div>
                                        <label className="block text-sm font-bold mb-1 opacity-70">Password Baru</label>
                                        <input
                                            type="password"
                                            value={newPass}
                                            onChange={(e) => setNewPass(e.target.value)}
                                            className={`w-full p-2 rounded border ${darkMode ? 'bg-slate-700 border-slate-600' : 'bg-slate-50 border-slate-300'}`}
                                        />
                                    </div>
                                    <div>
                                        <label className="block text-sm font-bold mb-1 opacity-70">Konfirmasi Password Baru</label>
                                        <input
                                            type="password"
                                            value={confirmPass}
                                            onChange={(e) => setConfirmPass(e.target.value)}
                                            className={`w-full p-2 rounded border ${darkMode ? 'bg-slate-700 border-slate-600' : 'bg-slate-50 border-slate-300'}`}
                                        />
                                    </div>

                                    {passMsg.text && (
                                        <div className={`p-3 rounded text-sm ${passMsg.type === 'error' ? 'bg-red-100 text-red-700' : 'bg-green-100 text-green-700'}`}>
                                            {passMsg.text}
                                        </div>
                                    )}

                                    <button type="submit" className="px-6 py-2 bg-indigo-600 text-white rounded hover:bg-indigo-700 font-bold">
                                        Simpan Password
                                    </button>
                                </form>
                            </div>
                        </div>
                    )}
                </div>
            </div>
        );
    };

    // Styles
    const containerClass = darkMode ? "bg-slate-900 text-slate-100" : "bg-slate-50 text-slate-800";
    const cardClass = darkMode ? "bg-slate-800 text-slate-100 shadow-slate-900" : "bg-white text-slate-800 shadow-xl";
    const headingClass = darkMode ? "text-indigo-400" : "text-indigo-900";
    const subTextClass = darkMode ? "text-slate-400" : "text-slate-600";
    const buttonPrimaryClass = darkMode
        ? "bg-indigo-600 hover:bg-indigo-500 text-white shadow-lg shadow-indigo-900/50"
        : "bg-indigo-600 hover:bg-indigo-700 text-white shadow-lg";

    const quizButtonClass = (isActive) => {
        if (darkMode) {
            return isActive
                ? "border-indigo-500 bg-indigo-900/30"
                : "border-slate-700 hover:border-indigo-500 hover:bg-indigo-900/20 text-slate-300";
        }
        return isActive
            ? "border-indigo-500 bg-indigo-50"
            : "border-slate-200 hover:border-indigo-400 hover:bg-indigo-50 text-slate-800";
    };

    const currentQuestionData = questions[currentQuestion];

    return (
        <div className={`min-h-screen font-sans flex flex-col items-center py-8 px-4 transition-colors duration-300 ${containerClass}`}>
            <header className="w-full max-w-2xl flex items-center justify-between mb-8">
                <div className="flex items-center gap-3">
                    <div className="bg-indigo-600 p-2 rounded-lg">
                        <BookOpen className="text-white w-6 h-6" />
                    </div>
                    <h1 className={`text-2xl font-bold ${headingClass}`}>MinaBahasa</h1>
                </div>

                <button
                    onClick={toggleTheme}
                    className={`p-2 rounded-full transition-all ${darkMode ? 'bg-slate-700 text-yellow-400 hover:bg-slate-600' : 'bg-slate-200 text-slate-600 hover:bg-slate-300'}`}
                    title={darkMode ? "Aktifkan Mode Terang" : "Aktifkan Mode Gelap"}
                >
                    {darkMode ? <Sun size={20} /> : <Moon size={20} />}
                </button>
            </header>

            <main className={`w-full max-w-2xl rounded-2xl overflow-hidden transition-all duration-500 relative ${cardClass} ${gameState === 'admin_dashboard' ? 'h-[80vh]' : 'min-h-[500px]'}`}>

                {gameState === 'welcome' && (
                    <div className="p-8 text-center flex flex-col items-center space-y-6">
                        <div className={`p-6 rounded-full animate-bounce-slow ${darkMode ? 'bg-indigo-900/30' : 'bg-indigo-50'}`}>
                            <Brain className={`w-16 h-16 ${darkMode ? 'text-indigo-400' : 'text-indigo-600'}`} />
                        </div>
                        <div>
                            <h2 className={`text-3xl font-bold mb-3 ${darkMode ? 'text-slate-100' : 'text-slate-800'}`}>Temukan Potensi Bahasamu</h2>
                            <p className={`text-lg ${subTextClass}`}>
                                Apakah Anda calon penulis, editor, atau orator hebat?
                                Jawab pertanyaan berikut untuk mengetahui kecenderungan minat dan bakat Anda dalam cabang Bahasa Indonesia.
                            </p>
                        </div>
                        <div className={`grid grid-cols-2 gap-4 w-full max-w-md mt-4 text-left text-sm ${darkMode ? 'text-slate-400' : 'text-slate-500'}`}>
                            {Object.keys(categories).slice(0, 4).map(key => (
                                <div key={key} className="flex items-center gap-2">
                                    {getIconForCategory(key)} {key}
                                </div>
                            ))}
                        </div>
                        <button
                            onClick={handleStart}
                            className={`mt-6 font-bold py-4 px-10 rounded-full text-lg transform hover:scale-105 transition-all flex items-center gap-2 ${buttonPrimaryClass}`}
                        >
                            Mulai Tes <ChevronRight />
                        </button>
                    </div>
                )}

                {gameState === 'quiz' && (
                    <div className="flex flex-col h-full">
                        <div className="p-6 border-b flex justify-between items-center bg-opacity-50 dark:border-slate-700">
                            <button onClick={handleBack} disabled={currentQuestion === 0} className={`p-2 rounded-full hover:bg-gray-100 dark:hover:bg-slate-700 ${currentQuestion === 0 ? 'opacity-0 cursor-default' : 'opacity-100'}`}>
                                <ArrowLeft size={24} />
                            </button>
                            <div className="text-sm font-bold px-3 py-1 bg-slate-100 dark:bg-slate-700 rounded-full">
                                Soal {currentQuestion + 1} / {questions.length}
                            </div>
                            <div className="w-8"></div>
                        </div>

                        <div className="flex-1 p-8 flex flex-col justify-center items-center text-center animate-fade-in key={currentQuestion}">
                            <span className={`inline-block px-3 py-1 rounded text-xs font-bold uppercase mb-4 tracking-wide ${darkMode ? 'bg-indigo-900/50 text-indigo-300' : 'bg-indigo-50 text-indigo-600'}`}>
                                Minat & Preferensi
                            </span>
                            <h3 className="text-2xl font-medium leading-relaxed mb-8">
                                "{currentQuestionData.text}"
                            </h3>

                            <div className="grid grid-cols-1 md:grid-cols-2 gap-3 w-full max-w-lg">
                                {[
                                    { label: "Sangat Tidak Setuju", value: 1, color: "bg-red-100 text-red-700 border-red-200" },
                                    { label: "Tidak Setuju", value: 2, color: "bg-orange-100 text-orange-700 border-orange-200" },
                                    { label: "Netral", value: 3, color: "bg-yellow-100 text-yellow-700 border-yellow-200" },
                                    { label: "Setuju", value: 4, color: "bg-blue-100 text-blue-700 border-blue-200" },
                                    { label: "Sangat Setuju", value: 5, color: "bg-green-100 text-green-700 border-green-200" },
                                ].map((opt) => (
                                    <button
                                        key={opt.value}
                                        onClick={() => handleAnswer(opt.value)}
                                        className={`${opt.value === 5 ? "md:col-span-2" : ""} p-4 rounded-xl border-2 transition-all transform hover:scale-102 hover:shadow-md font-bold text-sm flex items-center justify-center gap-2 ${quizButtonClass(userAnswers[currentQuestion] === opt.value)}`}
                                    >
                                        {opt.label}
                                    </button>
                                ))}
                            </div>
                        </div>

                        <div className="h-2 bg-slate-100 w-full dark:bg-slate-700">
                            <div
                                className="h-full bg-indigo-500 transition-all duration-300 ease-out"
                                style={{ width: `${((currentQuestion + 1) / questions.length) * 100}%` }}
                            ></div>
                        </div>
                    </div>
                )}

                {gameState === 'result' && (
                    <div className="p-8 text-center animate-fade-in flex flex-col items-center h-full overflow-y-auto">
                        <div className="mb-6">
                            <Award className="w-20 h-20 text-yellow-500 mx-auto mb-2" />
                            <h2 className="text-3xl font-bold">Hasil Analisis</h2>
                            <p className={`text-sm ${subTextClass}`}>Berdasarkan jawaban Anda</p>
                        </div>

                        <div className={`p-6 rounded-2xl w-full mb-8 border-2 ${darkMode ? 'bg-indigo-900/20 border-indigo-500/50' : 'bg-indigo-50 border-indigo-100'}`}>
                            <h3 className="text-lg font-bold mb-2 uppercase tracking-wider opacity-70">Potensi Utama Anda</h3>
                            <div className="flex items-center justify-center gap-3 mb-2">
                                {getIconForCategory(getDominantCategory())}
                                <span className={`text-4xl font-extrabold ${headingClass}`}>{getDominantCategory()}</span>
                            </div>
                            <p className="text-lg font-medium mb-1">{categories[getDominantCategory()].title}</p>
                            <p className={`text-sm opacity-80 mb-4 ${subTextClass}`}>{categories[getDominantCategory()].description}</p>

                            <div className={`p-3 rounded-lg text-sm text-center ${darkMode ? 'bg-slate-800' : 'bg-white'}`}>
                                <strong>Rekomendasi Karir:</strong><br />
                                {categories[getDominantCategory()].careers}
                            </div>
                        </div>

                        <div className="w-full space-y-3 mb-8">
                            <h3 className="text-left font-bold text-sm uppercase opacity-50">Rincian Skor</h3>
                            {sortedCategories.map(([cat, score]) => (
                                <div key={cat} className="w-full">
                                    <div className="flex justify-between text-xs font-bold mb-1">
                                        <span>{cat}</span>
                                        <span>{score} Poin</span>
                                    </div>
                                    <div className={`h-2 rounded-full overflow-hidden ${darkMode ? 'bg-slate-700' : 'bg-slate-200'}`}>
                                        <div
                                            className="h-full bg-indigo-500 rounded-full"
                                            style={{ width: `${(score / (questions.filter(q => q.category === cat).length * 5)) * 100}%` }}
                                        ></div>
                                    </div>
                                </div>
                            ))}
                        </div>

                        <div className="flex gap-3 w-full">
                            <button
                                onClick={handleStart}
                                className={`flex-1 py-3 rounded-xl font-bold border-2 transition-all ${darkMode ? 'border-slate-600 hover:bg-slate-800' : 'border-slate-200 hover:bg-slate-50'}`}
                            >
                                <span className="flex items-center justify-center gap-2"><RefreshCcw size={18} /> Ulangi Tes</span>
                            </button>
                            <button
                                onClick={() => window.print()}
                                className={`flex-1 py-3 rounded-xl font-bold bg-slate-800 text-white hover:bg-slate-900 transition-all`}
                            >
                                Cetak Hasil
                            </button>
                        </div>
                    </div>
                )}

                {gameState === 'admin_dashboard' && <AdminDashboard />}

            </main>

            <footer className={`mt-8 text-center text-sm ${subTextClass}`}>
                <p className="mb-2">© 2026 MinaBahasa - Platform Analisis Bakat Bahasa</p>

                {gameState !== 'admin_dashboard' && (
                    <div className="flex justify-center items-center gap-2 mt-4">
                        <Lock size={12} className="opacity-50" />
                        <form onSubmit={handleAdminLogin} className="flex bg-transparent border-b border-gray-400 focus-within:border-indigo-500 pb-1 w-32">
                            <input
                                type="password"
                                placeholder="Kode Guru"
                                value={adminPassInput}
                                onChange={(e) => setAdminPassInput(e.target.value)}
                                className="bg-transparent text-xs w-full focus:outline-none"
                            />
                        </form>
                    </div>
                )}
                {adminError && <p className="text-xs text-red-500 mt-1">{adminError}</p>}
            </footer>
        </div>
    );
}

export default App;
