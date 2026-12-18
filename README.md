<!DOCTYPE html>
<html lang="id">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>iPusnas Analytics - Analisis Sentimen Ulasan (Naive Bayes)</title>
    <!-- Tailwind CSS -->
    <script src="https://cdn.tailwindcss.com"></script>
    <script>
        tailwind.config = {
            theme: {
                extend: {
                    fontFamily: { sans: ['Inter', 'sans-serif'] },
                    colors: {
                        ipusnas: {
                            50: '#eff6ff',
                            100: '#dbeafe',
                            500: '#3b82f6',
                            600: '#2563eb',
                            700: '#1d4ed8',
                            900: '#1e3a8a',
                        }
                    }
                }
            }
        }
    </script>
    <!-- Google Fonts: Inter -->
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap" rel="stylesheet">
    <!-- Font Awesome Icons -->
    <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.5.1/css/all.min.css">
    <!-- SheetJS (xlsx) untuk Baca & Export Excel/CSV -->
    <script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
    <!-- Chart.js untuk Visualisasi Grafik -->
    <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.1/dist/chart.umd.min.js"></script>
    <style>
        body { font-family: 'Inter', sans-serif; }
        .tab-active {
            background-color: #2563eb;
            color: #ffffff;
            box-shadow: 0 4px 12px rgba(37, 99, 235, 0.25);
        }
        .custom-scrollbar::-webkit-scrollbar { height: 6px; width: 6px; }
        .custom-scrollbar::-webkit-scrollbar-track { background: #f1f5f9; border-radius: 999px; }
        .custom-scrollbar::-webkit-scrollbar-thumb { background: #cbd5e1; border-radius: 999px; }
        .custom-scrollbar::-webkit-scrollbar-thumb:hover { background: #94a3b8; }
    </style>
</head>
<body class="bg-slate-50 text-slate-800 m-0 p-0">
    <!-- Toast Notification Container -->
    <div id="toast-container" class="fixed top-4 right-4 z-50 flex flex-col gap-2 max-w-sm w-full pointer-events-none px-4 sm:px-0"></div>

    <!-- Wrapper Full-Width agar aman di GitHub Pages -->
    <div class="w-full min-h-screen flex flex-col lg:flex-row">
        <!-- Sidebar Navigation -->
        <aside class="w-full lg:w-64 bg-slate-900 text-slate-300 flex flex-col shrink-0 lg:min-h-screen z-30">
            <div class="p-5 flex items-center gap-3 border-b border-slate-800">
                <i class="fa-solid fa-book-open-reader text-lg"></i>
            </div>
            <div>
                <h1 class="font-bold text-white text-base leading-tight">iPusnas Analytics</h1>
                <p class="text-[11px] text-slate-400">Naive Bayes Engine</p>
            </div>
        </div>

        <nav class="p-3 flex lg:flex-col gap-1.5 overflow-x-auto lg:overflow-x-visible">
            <button type="button" onclick="switchTab('pipeline')" id="nav-pipeline"
                class="tab-active flex items-center gap-3 px-4 py-3 rounded-xl text-sm font-medium transition whitespace-nowrap text-left w-full">
                <i class="fa-solid fa-file-import w-5 text-center"></i>
                <span>1. Import, Cleaning & Label</span>
            </button>
            <button type="button" onclick="switchTab('dashboard')" id="nav-dashboard"
                class="flex items-center gap-3 px-4 py-3 rounded-xl text-sm font-medium text-slate-300 hover:bg-slate-800 hover:text-white transition whitespace-nowrap text-left w-full">
                <i class="fa-solid fa-chart-pie w-5 text-center"></i>
                <span>2. Dashboard & Grafik</span>
            </button>
            <button type="button" onclick="switchTab('simulation')" id="nav-simulation"
                class="flex items-center gap-3 px-4 py-3 rounded-xl text-sm font-medium text-slate-300 hover:bg-slate-800 hover:text-white transition whitespace-nowrap text-left w-full">
                <i class="fa-solid fa-flask w-5 text-center"></i>
                <span>3. Uji Kalimat NB</span>
            </button>
            <button type="button" onclick="switchTab('evaluation')" id="nav-evaluation"
                class="flex items-center gap-3 px-4 py-3 rounded-xl text-sm font-medium text-slate-300 hover:bg-slate-800 hover:text-white transition whitespace-nowrap text-left w-full">
                <i class="fa-solid fa-bullseye w-5 text-center"></i>
                <span>4. Evaluasi & Akurasi</span>
            </button>
        </nav>

        <div class="hidden lg:block mt-auto p-4 border-t border-slate-800 text-xs text-slate-500">
            <p class="font-semibold text-slate-400">Kelompok 10</p>
            <p class="mt-0.5">Analisis Sentimen Ulasan iPusnas</p>
        </div>
        </aside>

        <!-- Main Content Area -->
        <main class="flex-1 min-w-0 p-4 sm:p-6 lg:p-8 max-w-full overflow-x-hidden space-y-6">

            <!-- ========================================================= -->
        <!-- TAB 1: IMPORT, CLEANING & PELABELAN                       -->
        <!-- ========================================================= -->
        <section id="tab-pipeline" class="space-y-6">
            <!-- Header & Quick Actions -->
            <div class="flex flex-col md:flex-row md:items-center justify-between gap-4">
                <div>
                    <h2 class="text-2xl font-bold text-slate-900">Import, Cleaning & Pelabelan Data</h2>
                    <p class="text-sm text-slate-500 mt-1">Alur pengolahan data mentah ulasan iPusnas menjadi dataset bersih dan berlabel siap unduh.</p>
                </div>
                <div class="flex flex-wrap gap-2">
                    <button type="button" onclick="downloadTemplateExcel()"
                        class="px-4 py-2 bg-white border border-slate-300 hover:bg-slate-50 text-slate-700 text-xs font-semibold rounded-xl shadow-sm transition">
                        <i class="fa-solid fa-download mr-1.5 text-emerald-600"></i>Contoh Excel Mentah
                    </button>
                    <button type="button" id="btn-download-cleaned" onclick="downloadCleanedDataset('xlsx')" disabled
                        class="px-4 py-2 bg-slate-200 text-slate-400 cursor-not-allowed text-xs font-semibold rounded-xl shadow-sm transition">
                        <i class="fa-solid fa-file-excel mr-1.5"></i>Download Data Bersih (.xlsx)
                    </button>
                    <button type="button" onclick="resetDefaultData()"
                        class="px-4 py-2 bg-slate-200 hover:bg-slate-300 text-slate-700 text-xs font-semibold rounded-xl transition">
                        <i class="fa-solid fa-rotate-left mr-1.5"></i>Reset Data Mentah
                    </button>
                </div>
            </div>

            <!-- Stepper 3 Tahap -->
            <div class="grid grid-cols-1 md:grid-cols-3 gap-4">
                <!-- Step 1: Import -->
                <div id="step-card-1" class="bg-white p-5 rounded-2xl border-2 border-ipusnas-500 shadow-sm relative transition">
                    <div class="flex items-center gap-3 mb-3">
                        <span class="w-8 h-8 rounded-full bg-ipusnas-600 text-white font-bold text-sm flex items-center justify-center shrink-0">1</span>
                        <div>
                            <h3 class="font-bold text-slate-800 text-sm">Import Data Mentah</h3>
                            <p class="text-[11px] text-slate-500">Excel (.xlsx) atau CSV (.csv)</p>
                        </div>
                    </div>
                    <label id="drop-zone" for="excel-file-input"
                        class="flex flex-col items-center justify-center w-full h-24 border-2 border-dashed border-slate-300 hover:border-ipusnas-500 rounded-xl cursor-pointer bg-slate-50 hover:bg-ipusnas-50 transition p-3 text-center">
                        <i class="fa-solid fa-cloud-arrow-up text-xl text-ipusnas-600 mb-1"></i>
                        <span class="text-xs font-medium text-slate-600">Klik atau seret file ke sini</span>
                        <span id="selected-file-info" class="text-[11px] text-ipusnas-700 font-semibold mt-1 truncate max-w-full"></span>
                        <input id="excel-file-input" type="file" accept=".xlsx,.xls,.csv,.txt" class="hidden" onchange="handleFileImport(event)">
                    </label>
                </div>

                <!-- Step 2: Cleaning -->
                <div id="step-card-2" class="bg-white p-5 rounded-2xl border-2 border-amber-400 shadow-sm relative flex flex-col justify-between transition">
                    <div>
                        <div class="flex items-center gap-3 mb-2">
                            <span class="w-8 h-8 rounded-full bg-amber-500 text-white font-bold text-sm flex items-center justify-center shrink-0">2</span>
                            <div>
                                <h3 class="font-bold text-slate-800 text-sm">Cleaning Data di Web</h3>
                                <p class="text-[11px] text-slate-500">Hapus blank, translasi emoji & slang</p>
                            </div>
                        </div>
                        <ul class="text-[11px] text-slate-600 space-y-1 mb-3 pl-1">
                            <li><i class="fa-solid fa-check text-amber-500 mr-1"></i>Hapus baris kosong / spasi saja</li>
                            <li><i class="fa-solid fa-check text-amber-500 mr-1"></i>Arti emoji & kata tidak baku/slang</li>
                        </ul>
                    </div>
                    <button type="button" id="btn-run-cleaning" onclick="runDataCleaning()"
                        class="w-full py-2.5 px-3 bg-amber-500 hover:bg-amber-600 text-white text-xs font-semibold rounded-xl shadow-sm transition">
                        <i class="fa-solid fa-broom mr-1.5"></i>Jalankan Cleaning Data
                    </button>
                </div>

                <!-- Step 3: Labeling -->
                <div id="step-card-3" class="bg-white p-5 rounded-2xl border-2 border-slate-200 shadow-sm relative flex flex-col justify-between transition">
                    <div>
                        <div class="flex items-center gap-3 mb-2">
                            <span class="w-8 h-8 rounded-full bg-emerald-600 text-white font-bold text-sm flex items-center justify-center shrink-0">3</span>
                            <div>
                                <h3 class="font-bold text-slate-800 text-sm">Pelabelan Naive Bayes</h3>
                                <p class="text-[11px] text-slate-500">Klasifikasi Positif, Negatif, Netral</p>
                            </div>
                        </div>
                        <p class="text-[11px] text-slate-600 mb-3">
                            Tombol aktif setelah data dibersihkan agar pelabelan dihitung dari teks bersih hasil translasi.
                        </p>
                    </div>
                    <button type="button" id="btn-run-labeling" onclick="runNaiveBayesLabeling()" disabled
                        class="w-full py-2.5 px-3 bg-slate-200 text-slate-400 cursor-not-allowed text-xs font-semibold rounded-xl transition">
                        <i class="fa-solid fa-tags mr-1.5"></i>Mulai Pelabelan (Naive Bayes)
                    </button>
                </div>
            </div>

            <!-- Ringkasan Hasil Cleaning (Muncul setelah Tahap 2 dijalankan) -->
            <div id="cleaning-summary-box" class="hidden bg-amber-50 border border-amber-200 rounded-2xl p-4 flex flex-wrap items-center justify-between gap-4">
                <div class="flex items-center gap-3">
                    <div class="w-10 h-10 rounded-xl bg-amber-500 text-white flex items-center justify-center shrink-0">
                        <i class="fa-solid fa-check-double"></i>
                    </div>
                    <div>
                        <h4 class="text-sm font-bold text-amber-900">Proses Cleaning Data Selesai!</h4>
                        <p id="cleaning-summary-text" class="text-xs text-amber-800 mt-0.5"></p>
                    </div>
                </div>
                <div class="flex flex-wrap gap-2">
                    <button type="button" onclick="downloadCleanedDataset('xlsx')"
                        class="px-4 py-2 bg-white border border-amber-300 hover:bg-amber-100 text-amber-900 text-xs font-bold rounded-xl shadow-sm transition">
                        <i class="fa-solid fa-file-excel mr-1 text-emerald-600"></i>Download Excel Bersih
                    </button>
                    <button type="button" onclick="downloadCleanedDataset('csv')"
                        class="px-4 py-2 bg-white border border-amber-300 hover:bg-amber-100 text-amber-900 text-xs font-bold rounded-xl shadow-sm transition">
                        <i class="fa-solid fa-file-csv mr-1 text-blue-600"></i>Download CSV
                    </button>
                    <button type="button" onclick="runNaiveBayesLabeling()"
                        class="px-4 py-2 bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-bold rounded-xl shadow transition">
                        Lanjut Pelabelan Sekarang <i class="fa-solid fa-arrow-right ml-1"></i>
                    </button>
                </div>
            </div>

            <!-- Tabel Data Dinamis -->
            <div class="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden">
                <div class="p-4 sm:p-5 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3">
                    <div>
                        <h3 class="font-bold text-slate-800 text-base">Tabel Dataset Ulasan iPusnas (<span id="row-count-badge">0</span> Baris)</h3>
                        <p id="table-stage-desc" class="text-xs text-slate-500 mt-0.5">Menampilkan data mentah asli hasil import.</p>
                    </div>
                    <div class="flex flex-wrap items-center gap-2">
                        <button type="button" id="btn-download-table-csv" onclick="downloadCleanedDataset('csv')" disabled
                            class="px-3 py-1.5 bg-slate-100 text-slate-400 cursor-not-allowed rounded-lg text-xs font-semibold transition">
                            <i class="fa-solid fa-file-csv mr-1"></i>CSV
                        </button>
                        <span id="pipeline-status-pill" class="px-3 py-1 rounded-full text-xs font-bold bg-slate-200 text-slate-700">
                            STATUS: 1. DATA MENTAH
                        </span>
                    </div>
                </div>
                <div class="overflow-x-auto max-h-[520px] custom-scrollbar">
                    <table class="w-full text-xs text-left border-collapse">
                        <thead id="review-table-head" class="bg-slate-50 text-slate-600 uppercase sticky top-0 z-10 border-b border-slate-200"></thead>
                        <tbody id="review-table-body" class="divide-y divide-slate-100"></tbody>
                    </table>
                </div>
            </div>
        </section>

        <!-- ========================================================= -->
        <!-- TAB 2: DASHBOARD & GRAFIK                                 -->
        <!-- ========================================================= -->
        <section id="tab-dashboard" class="hidden space-y-6">
            <div>
                <h2 class="text-2xl font-bold text-slate-900">Dashboard & Visualisasi Sentimen</h2>
                <p class="text-sm text-slate-500 mt-1">Ringkasan statistik dan distribusi kata dominan dari ulasan iPusnas yang telah dilabeli.</p>
            </div>

            <div id="dashboard-unlabeled-alert" class="bg-amber-50 border border-amber-200 text-amber-800 p-4 rounded-2xl text-sm flex items-center gap-3">
                <i class="fa-solid fa-triangle-exclamation text-amber-500 text-lg"></i>
                <span>Data belum dilabeli. Silakan jalankan <strong>Tahap 2 (Cleaning Data)</strong> dan <strong>Tahap 3 (Pelabelan Naive Bayes)</strong> pada tab Import untuk menampilkan grafik.</span>
            </div>

            <!-- KPI Cards -->
            <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
                <div class="bg-white p-5 rounded-2xl border border-slate-200 shadow-sm">
                    <p class="text-xs font-semibold text-slate-500 uppercase">Total Data Aktif</p>
                    <p id="kpi-total" class="text-3xl font-extrabold text-slate-900 mt-1">0</p>
                </div>
                <div class="bg-white p-5 rounded-2xl border border-emerald-200 shadow-sm">
                    <p class="text-xs font-semibold text-emerald-600 uppercase">Sentimen Positif</p>
                    <p id="kpi-positif" class="text-3xl font-extrabold text-emerald-600 mt-1">0</p>
                </div>
                <div class="bg-white p-5 rounded-2xl border border-rose-200 shadow-sm">
                    <p class="text-xs font-semibold text-rose-600 uppercase">Sentimen Negatif</p>
                    <p id="kpi-negatif" class="text-3xl font-extrabold text-rose-600 mt-1">0</p>
                </div>
                <div class="bg-white p-5 rounded-2xl border border-amber-200 shadow-sm">
                    <p class="text-xs font-semibold text-amber-600 uppercase">Sentimen Netral</p>
                    <p id="kpi-netral" class="text-3xl font-extrabold text-amber-600 mt-1">0</p>
                </div>
            </div>

            <!-- Charts Grid -->
            <div class="grid grid-cols-1 lg:grid-cols-2 gap-6">
                <div class="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm">
                    <h3 class="font-bold text-slate-800 mb-4">Proporsi Sentimen Ulasan</h3>
                    <div class="h-64 flex items-center justify-center">
                        <canvas id="sentimentChart"></canvas>
                    </div>
                </div>
                <div class="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm">
                    <h3 class="font-bold text-slate-800 mb-4">10 Kata Kunci Paling Dominan</h3>
                    <div class="h-64">
                        <canvas id="wordChart"></canvas>
                    </div>
                </div>
            </div>
        </section>

        <!-- ========================================================= -->
        <!-- TAB 3: UJI KALIMAT NAIVE BAYES                            -->
        <!-- ========================================================= -->
        <section id="tab-simulation" class="hidden space-y-6">
            <div>
                <h2 class="text-2xl font-bold text-slate-900">Uji Prediksi Kalimat (Naive Bayes)</h2>
                <p class="text-sm text-slate-500 mt-1">Uji bagaimana sistem membersihkan teks, mengartikan emoji/slang, dan menghitung probabilitas sentimen.</p>
            </div>

            <div class="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm space-y-4">
                <div>
                    <label for="sim-input" class="block text-sm font-semibold text-slate-700 mb-2">Masukkan Kalimat Ulasan</label>
                    <textarea id="sim-input" rows="3" placeholder="Contoh: Apk nya mantul bgt 😍 pinjem buku gratis ga ribet 👍"
                        class="w-full px-4 py-3 text-sm border border-slate-300 rounded-xl focus:ring-2 focus:ring-ipusnas-500 outline-none"></textarea>
                </div>
                <button type="button" onclick="simulateSentence()"
                    class="px-5 py-2.5 bg-ipusnas-600 hover:bg-ipusnas-700 text-white text-sm font-semibold rounded-xl shadow transition">
                    <i class="fa-solid fa-play mr-1.5"></i>Analisis Kalimat
                </button>

                <div id="sim-result-box" class="hidden mt-4 p-5 rounded-2xl bg-slate-50 border border-slate-200 space-y-3">
                    <div class="flex flex-wrap items-center justify-between gap-2">
                        <span class="text-xs font-semibold text-slate-500 uppercase">Hasil Prediksi Sentimen:</span>
                        <span id="sim-badge" class="px-3 py-1 rounded-full text-xs font-bold uppercase"></span>
                    </div>
                    <div>
                        <p class="text-xs text-slate-500">Teks Bersih (Hasil Translasi Emoji & Slang):</p>
                        <p id="sim-cleaned" class="text-sm font-mono text-ipusnas-700 bg-white border border-slate-200 rounded-lg px-3 py-2 mt-1"></p>
                    </div>
                    <div class="grid grid-cols-3 gap-3 pt-1">
                        <div class="bg-emerald-50 border border-emerald-200 rounded-xl p-3 text-center">
                            <p class="text-[11px] font-semibold text-emerald-700">Positif</p>
                            <p id="sim-prob-pos" class="text-lg font-extrabold text-emerald-700">0%</p>
                        </div>
                        <div class="bg-rose-50 border border-rose-200 rounded-xl p-3 text-center">
                            <p class="text-[11px] font-semibold text-rose-700">Negatif</p>
                            <p id="sim-prob-neg" class="text-lg font-extrabold text-rose-700">0%</p>
                        </div>
                        <div class="bg-amber-50 border border-amber-200 rounded-xl p-3 text-center">
                            <p class="text-[11px] font-semibold text-amber-700">Netral</p>
                            <p id="sim-prob-net" class="text-lg font-extrabold text-amber-700">0%</p>
                        </div>
                    </div>
                </div>
            </div>
        </section>

        <!-- ========================================================= -->
        <!-- TAB 4: EVALUASI & AKURASI MODEL                           -->
        <!-- ========================================================= -->
        <section id="tab-evaluation" class="hidden space-y-6">
            <div>
                <h2 class="text-2xl font-bold text-slate-900">Evaluasi & Akurasi Model</h2>
                <p class="text-sm text-slate-500 mt-1">Pengukuran performa Naive Bayes menggunakan Confusion Matrix berdasarkan kolom label aktual (jika tersedia).</p>
            </div>

            <div class="grid grid-cols-2 lg:grid-cols-4 gap-4">
                <div class="bg-white p-5 rounded-2xl border border-slate-200 shadow-sm">
                    <p class="text-xs font-semibold text-slate-500 uppercase">Accuracy</p>
                    <p id="eval-accuracy" class="text-3xl font-extrabold text-ipusnas-600 mt-1">0%</p>
                </div>
                <div class="bg-white p-5 rounded-2xl border border-slate-200 shadow-sm">
                    <p class="text-xs font-semibold text-slate-500 uppercase">Precision</p>
                    <p id="eval-precision" class="text-3xl font-extrabold text-emerald-600 mt-1">0%</p>
                </div>
                <div class="bg-white p-5 rounded-2xl border border-slate-200 shadow-sm">
                    <p class="text-xs font-semibold text-slate-500 uppercase">Recall</p>
                    <p id="eval-recall" class="text-3xl font-extrabold text-amber-600 mt-1">0%</p>
                </div>
                <div class="bg-white p-5 rounded-2xl border border-slate-200 shadow-sm">
                    <p class="text-xs font-semibold text-slate-500 uppercase">F1-Score</p>
                    <p id="eval-f1" class="text-3xl font-extrabold text-indigo-600 mt-1">0%</p>
                </div>
            </div>

            <div class="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden">
                <div class="p-5 border-b border-slate-200">
                    <h3 class="font-bold text-slate-800">Tabel Confusion Matrix</h3>
                    <p id="eval-sample-info" class="text-xs text-slate-500 mt-0.5">Menghitung dari data berlabel aktual.</p>
                </div>
                <div class="overflow-x-auto">
                    <table class="w-full text-sm text-center">
                        <thead class="bg-slate-50 text-slate-600 text-xs uppercase border-b border-slate-200">
                            <tr>
                                <th class="p-4 text-left">Aktual \ Prediksi</th>
                                <th class="p-4 text-emerald-700">Prediksi Positif</th>
                                <th class="p-4 text-rose-700">Prediksi Negatif</th>
                                <th class="p-4 text-amber-700">Prediksi Netral</th>
                            </tr>
                        </thead>
                        <tbody id="confusion-matrix-body" class="divide-y divide-slate-200"></tbody>
                    </table>
                </div>
            </div>
        </section>

        </main>
    </div>

    <!-- ============================================================= -->
    <!-- JAVASCRIPT ENGINE                                             -->
    <!-- ============================================================= -->
    <script>
        // State Global Aplikasi
        let rawHeaders = [];
        let currentDataset = [];
        let textColIndex = 1;
        let labelColIndex = -1;
        let pipelineStage = 'RAW'; // 'RAW' | 'CLEANED' | 'LABELED'
        let sentimentChartInstance = null;
        let wordChartInstance = null;

        // Kamus Translasi Emoji -> Kata Bermakna
        const EMOJI_MAP = {
            '😍': ' suka kagum bagus ',
            '👍': ' bagus mantap setuju ',
            '❤️': ' suka cinta bagus ',
            '❤': ' suka cinta bagus ',
            '🥰': ' suka senang puas ',
            '😊': ' senang bagus puas ',
            '😁': ' senang mantap bagus ',
            '🔥': ' keren mantap bagus ',
            '⭐': ' bagus bintang terbaik ',
            '🌟': ' bagus terbaik ',
            '👏': ' hebat bagus mantap ',
            '🙏': ' terima kasih tolong ',
            '😡': ' marah kesal kecewa buruk ',
            '😠': ' marah kesal buruk ',
            '😭': ' sedih kecewa gagal ',
            '😢': ' sedih kecewa ',
            '👎': ' buruk jelek kecewa ',
            '💔': ' kecewa buruk ',
            '😤': ' kesal marah ',
            '😞': ' kecewa buruk ',
            '🤮': ' buruk jelek parah ',
            '😐': ' biasa standar netral ',
            '🙂': ' biasa cukup baik ',
            '🤔': ' bingung tanya ',
            '😶': ' biasa netral '
        };

        // Kamus Normalisasi Kata Slang / Tidak Baku
        const SLANG_MAP = {
            'gk': 'tidak', 'gak': 'tidak', 'ga': 'tidak', 'nggak': 'tidak', 'ngga': 'tidak', 'tdk': 'tidak',
            'bgt': 'banget', 'bgtt': 'banget', 'bgs': 'bagus', 'bgus': 'bagus',
            'mantul': 'mantap betul', 'ok': 'oke', 'sip': 'bagus', 'jos': 'bagus',
            'lemot': 'lambat', 'lelet': 'lambat', 'ngelag': 'lambat', 'lag': 'lambat',
            'eror': 'error', 'fc': 'keluar sendiri', 'crash': 'error rusak',
            'bug': 'error rusak', 'zonk': 'buruk kecewa', 'parah': 'buruk',
            'susah': 'sulit', 'ribet': 'sulit', 'donlot': 'unduh', 'download': 'unduh',
            'pinjem': 'pinjam', 'minjem': 'pinjam', 'antri': 'antre',
            'apk': 'aplikasi', 'app': 'aplikasi', 'apps': 'aplikasi',
            'nya': '', 'yg': 'yang', 'dgn': 'dengan', 'dg': 'dengan', 'tp': 'tapi',
            'trus': 'terus', 'blm': 'belum', 'udh': 'sudah', 'udah': 'sudah',
            'skrg': 'sekarang', 'bkn': 'bukan', 'krn': 'karena', 'dr': 'dari',
            'bikin': 'membuat', 'liat': 'lihat', 'pake': 'pakai', 'aja': 'saja',
            'tuh': '', 'sih': '', 'kok': '', 'dong': '', 'eh': ''
        };

        // Stopwords Bahasa Indonesia
        const STOPWORDS = new Set([
            'yang', 'dan', 'di', 'ke', 'dari', 'ini', 'itu', 'untuk', 'dengan',
            'ada', 'juga', 'sudah', 'saya', 'aku', 'bisa', 'kalau', 'kalo',
            'saja', 'lagi', 'mau', 'pada', 'atau', 'dalam', 'akan', 'oleh',
            'sebagai', 'adalah', 'kami', 'kita', 'mereka', 'saat', 'karena',
            'jika', 'tetapi', 'tapi', 'namun', 'pas', 'buat', 'pun', 'ya'
        ]);

        // Corpus Data Latih Dasar (Multinomial Naive Bayes)
        const BASE_TRAINING_CORPUS = [
            { text: 'aplikasi bagus sangat membantu membaca buku gratis koleksi lengkap mantap puas suka', label: 'positif' },
            { text: 'memudahkan mahasiswa mencari referensi jurnal novel bagus cepat nyaman terbaik', label: 'positif' },
            { text: 'tampilan segar mudah digunakan pinjam buku cepat gratis tanpa biaya keren', label: 'positif' },
            { text: 'mantap betul perpustakaan digital resmi terbaik suka kagum bagus', label: 'positif' },
            { text: 'sering error rusak saat membuka buku aplikasi keluar sendiri kecewa buruk', label: 'negatif' },
            { text: 'antre buku terlalu lama stok sedikit server lambat gagal unduh marah kesal', label: 'negatif' },
            { text: 'gagal login terus password benar sangat mengecewakan jelek buruk parah', label: 'negatif' },
            { text: 'lambat sulit login unduh buku error rusak tidak bisa dibuka kecewa', label: 'negatif' },
            { text: 'aplikasi perpustakaan digital milik perpusnas untuk meminjam buku', label: 'netral' },
            { text: 'durasi peminjaman buku selama lima hari standar aplikasi baca biasa', label: 'netral' },
            { text: 'tersedia berbagai kategori buku fiksi dan nonfiksi di katalog biasa netral', label: 'netral' }
        ];

        // Fungsi Pembersihan Teks + Translasi Emoji & Slang
        function cleanAndTranslateText(raw) {
            if (!raw || typeof raw !== 'string') return '';
            let text = raw;

            // 1. Translasi Emoji ke Kata Bermakna
            for (const [emoji, replacement] of Object.entries(EMOJI_MAP)) {
                if (text.includes(emoji)) {
                    text = text.split(emoji).join(replacement);
                }
            }

            // 2. Case Folding & Hapus karakter non-huruf
            text = text.toLowerCase().replace(/[^a-z\s]/g, ' ');

            // 3. Tokenisasi, Normalisasi Slang, Stopword Removal
            const rawTokens = text.split(/\s+/).filter(Boolean);
            const finalTokens = [];

            for (const token of rawTokens) {
                const mapped = Object.prototype.hasOwnProperty.call(SLANG_MAP, token) ? SLANG_MAP[token] : token;
                const subTokens = mapped.split(/\s+/).filter(Boolean);
                for (const st of subTokens) {
                    if (!STOPWORDS.has(st) && st.length > 2) {
                        finalTokens.push(st);
                    }
                }
            }

            return finalTokens.join(' ');
        }

        // Mesin Klasifikasi Multinomial Naive Bayes
        const nbClassifier = {
            classes: ['positif', 'negatif', 'netral'],
            priors: {},
            wordCounts: {},
            totalWords: {},
            vocab: new Set(),

            train(docs) {
                this.priors = {};
                this.wordCounts = { positif: {}, negatif: {}, netral: {} };
                this.totalWords = { positif: 0, negatif: 0, netral: 0 };
                this.vocab = new Set();

                const docCounts = { positif: 0, negatif: 0, netral: 0 };
                const totalDocs = docs.length;

                docs.forEach(doc => {
                    const cls = doc.label;
                    if (!this.classes.includes(cls)) return;
                    docCounts[cls]++;
                    const tokens = (doc.cleaned || cleanAndTranslateText(doc.text)).split(/\s+/).filter(Boolean);
                    tokens.forEach(t => {
                        this.vocab.add(t);
                        this.wordCounts[cls][t] = (this.wordCounts[cls][t] || 0) + 1;
                        this.totalWords[cls]++;
                    });
                });

                this.classes.forEach(cls => {
                    this.priors[cls] = (docCounts[cls] + 1) / (totalDocs + this.classes.length);
                });
            },

            predict(cleanedText) {
                const tokens = (cleanedText || '').split(/\s+/).filter(Boolean);
                const vocabSize = Math.max(this.vocab.size, 1);
                const logScores = {};

                this.classes.forEach(cls => {
                    let logProb = Math.log(this.priors[cls] || 0.33);
                    const denom = this.totalWords[cls] + vocabSize;
                    tokens.forEach(t => {
                        const freq = this.wordCounts[cls][t] || 0;
                        logProb += Math.log((freq + 1) / denom);
                    });
                    logScores[cls] = logProb;
                });

                const maxLog = Math.max(...Object.values(logScores));
                let sumExp = 0;
                const expScores = {};
                this.classes.forEach(cls => {
                    expScores[cls] = Math.exp(logScores[cls] - maxLog);
                    sumExp += expScores[cls];
                });

                const probs = {};
                this.classes.forEach(cls => {
                    probs[cls] = parseFloat(((expScores[cls] / sumExp) * 100).toFixed(2));
                });

                let bestClass = 'netral';
                let bestScore = -1;
                this.classes.forEach(cls => {
                    if (probs[cls] > bestScore) {
                        bestScore = probs[cls];
                        bestClass = cls;
                    }
                });

                return { label: bestClass, confidence: bestScore, probabilities: probs };
            }
        };

        // Helper: Konversi Nomor Serial Tanggal Excel ke String Tanggal Terbaca
        function formatExcelDateIfSerial(headerName, val) {
            const h = String(headerName || '').toLowerCase();
            if ((h.includes('date') || h.includes('tgl') || h.includes('tanggal') || h.includes('time') || h.includes('waktu')) &&
                typeof val === 'number' && val > 20000 && val < 80000) {
                const utcDays = Math.floor(val - 25569);
                const utcValue = utcDays * 86400;
                const dateInfo = new Date(utcValue * 1000);
                const fractionalDay = val - Math.floor(val) + 0.0000001;
                let totalSeconds = Math.floor(86400 * fractionalDay);
                const seconds = totalSeconds % 60;
                totalSeconds -= seconds;
                const hours = Math.floor(totalSeconds / 3600);
                const minutes = Math.floor(totalSeconds / 60) % 60;
                const pad = n => String(n).padStart(2, '0');
                return `${dateInfo.getUTCFullYear()}-${pad(dateInfo.getUTCMonth() + 1)}-${pad(dateInfo.getUTCDate())} ${pad(hours)}:${pad(minutes)}:${pad(seconds)}`;
            }
            return val === null || val === undefined ? '' : String(val);
        }

        // Toast Notification
        function showToast(message, type = 'success') {
            const container = document.getElementById('toast-container');
            if (!container) return;
            const toast = document.createElement('div');
            const colors = {
                success: 'bg-emerald-600 text-white',
                warning: 'bg-amber-500 text-white',
                error: 'bg-rose-600 text-white'
            };
            toast.className = `${colors[type] || colors.success} px-4 py-3 rounded-xl shadow-lg text-xs font-semibold flex items-center justify-between gap-3 pointer-events-auto transition transform`;
            toast.innerHTML = `<span>${message}</span>`;
            container.appendChild(toast);
            setTimeout(() => {
                toast.style.opacity = '0';
                setTimeout(() => toast.remove(), 300);
            }, 3500);
        }

        // Navigasi Tab
        function switchTab(tabName) {
            const tabs = ['pipeline', 'dashboard', 'simulation', 'evaluation'];
            tabs.forEach(t => {
                document.getElementById(`tab-${t}`).classList.toggle('hidden', t !== tabName);
                const btn = document.getElementById(`nav-${t}`);
                if (t === tabName) {
                    btn.classList.add('tab-active');
                    btn.classList.remove('text-slate-300', 'hover:bg-slate-800', 'hover:text-white');
                } else {
                    btn.classList.remove('tab-active');
                    btn.classList.add('text-slate-300', 'hover:bg-slate-800', 'hover:text-white');
                }
            });
            if (tabName === 'dashboard') updateDashboard();
            if (tabName === 'evaluation') updateEvaluation();
        }
        window.switchTab = switchTab;

        // Data Mentah Default
        function initDefaultRawData() {
            rawHeaders = ['nama', 'ulasan', 'label'];
            textColIndex = 1;
            labelColIndex = 2;
            const sampleRows = [
                ['Ahmad Fauzi', 'Apk nya mantul bgt 😍 pinjem buku gratis ga pake ribet 👍', 'positif'],
                ['Baris Kosong', '', ''],
                ['Nadia Putri', 'Sering fc dan gagal donlot buku padahal wifi bgs 😡😭', 'negatif'],
                ['Reza Mahendra', 'Koleksi buku lengkap dan mudah minjem di perpus digital ini ❤️', 'positif'],
                ['Spasi Saja', '     ', ''],
                ['Clara Sinta', 'Apk dari perpusnas buat pinjam buku digital selama 5 hari 🙂', 'netral'],
                ['Taufik Hidayat', 'Lemot bgt pas buka halaman buku dan susah login 👎', 'negatif']
            ];
            currentDataset = sampleRows.map(cells => ({
                rawCells: cells,
                ulasanAsli: cells[1],
                ulasanBersih: '',
                actualLabel: cells[2] ? cells[2].toLowerCase() : null,
                sentiment: null,
                confidence: null
            }));
        }

        // Render Tabel Dinamis
        function renderReviewTable() {
            const thead = document.getElementById('review-table-head');
            const tbody = document.getElementById('review-table-body');
            const badge = document.getElementById('row-count-badge');
            badge.textContent = currentDataset.length;

            let headHtml = '<tr><th class="px-4 py-3 font-semibold">#</th>';
            rawHeaders.forEach(h => {
                headHtml += `<th class="px-4 py-3 font-semibold whitespace-nowrap">${escapeHtml(h)}</th>`;
            });
            if (pipelineStage === 'CLEANED' || pipelineStage === 'LABELED') {
                headHtml += '<th class="px-4 py-3 font-semibold text-indigo-700 bg-indigo-50 whitespace-nowrap">HASIL CLEANING (EMOJI & SLANG)</th>';
            }
            if (pipelineStage === 'LABELED') {
                headHtml += '<th class="px-4 py-3 font-semibold text-emerald-700 bg-emerald-50 whitespace-nowrap">LABEL SENTIMEN (NB)</th>';
                headHtml += '<th class="px-4 py-3 font-semibold text-emerald-700 bg-emerald-50 whitespace-nowrap">CONFIDENCE</th>';
            }
            headHtml += '</tr>';
            thead.innerHTML = headHtml;

            const maxPreview = 200;
            const rowsToRender = currentDataset.slice(0, maxPreview);
            let bodyHtml = '';

            rowsToRender.forEach((item, idx) => {
                const isBlank = !item.ulasanAsli || item.ulasanAsli.trim() === '';
                bodyHtml += `<tr class="${isBlank ? 'bg-rose-50/60' : 'hover:bg-slate-50'}">`;
                bodyHtml += `<td class="px-4 py-3 text-slate-400 font-mono">${idx + 1}</td>`;

                rawHeaders.forEach((_, cIdx) => {
                    const cellVal = item.rawCells[cIdx] !== undefined ? String(item.rawCells[cIdx]) : '';
                    if (cIdx === textColIndex && cellVal.trim() === '') {
                        bodyHtml += `<td class="px-4 py-3 text-rose-500 italic font-medium">[DATA KOSONG / BLANK]</td>`;
                    } else {
                        bodyHtml += `<td class="px-4 py-3 max-w-xs break-words">${escapeHtml(cellVal)}</td>`;
                    }
                });

                if (pipelineStage === 'CLEANED' || pipelineStage === 'LABELED') {
                    bodyHtml += `<td class="px-4 py-3 font-mono text-[11px] text-indigo-700 bg-indigo-50/40 max-w-xs break-words">${escapeHtml(item.ulasanBersih || '')}</td>`;
                }
                if (pipelineStage === 'LABELED') {
                    const badgeClass = item.sentiment === 'positif'
                        ? 'bg-emerald-100 text-emerald-700'
                        : (item.sentiment === 'negatif' ? 'bg-rose-100 text-rose-700' : 'bg-amber-100 text-amber-700');
                    bodyHtml += `<td class="px-4 py-3 bg-emerald-50/40"><span class="px-2.5 py-1 rounded-full text-[11px] font-bold uppercase ${badgeClass}">${item.sentiment || '-'}</span></td>`;
                    bodyHtml += `<td class="px-4 py-3 font-mono bg-emerald-50/40">${item.confidence !== null ? item.confidence + '%' : '-'}</td>`;
                }
                bodyHtml += '</tr>';
            });

            if (currentDataset.length > maxPreview) {
                bodyHtml += `<tr><td colspan="${rawHeaders.length + 4}" class="px-4 py-3 text-center text-slate-500 italic bg-slate-50">Menampilkan ${maxPreview} dari total ${currentDataset.length} baris. Seluruh ${currentDataset.length} baris tetap ikut diproses dan diunduh.</td></tr>`;
            }

            tbody.innerHTML = bodyHtml;
        }

        function escapeHtml(str) {
            return String(str)
                .replace(/&/g, '&amp;')
                .replace(/</g, '&lt;')
                .replace(/>/g, '&gt;')
                .replace(/"/g, '&quot;');
        }

        // Perbarui tampilan tombol & status stepper
        function updatePipelineUIState() {
            const btnClean = document.getElementById('btn-run-cleaning');
            const btnLabel = document.getElementById('btn-run-labeling');
            const btnDownloadXlsx = document.getElementById('btn-download-cleaned');
            const btnDownloadCsv = document.getElementById('btn-download-table-csv');
            const step1 = document.getElementById('step-card-1');
            const step2 = document.getElementById('step-card-2');
            const step3 = document.getElementById('step-card-3');
            const pill = document.getElementById('pipeline-status-pill');
            const desc = document.getElementById('table-stage-desc');
            const dashAlert = document.getElementById('dashboard-unlabeled-alert');

            step1.className = 'bg-white p-5 rounded-2xl border-2 border-slate-200 shadow-sm relative transition';
            step2.className = 'bg-white p-5 rounded-2xl border-2 border-slate-200 shadow-sm relative flex flex-col justify-between transition';
            step3.className = 'bg-white p-5 rounded-2xl border-2 border-slate-200 shadow-sm relative flex flex-col justify-between transition';

            if (pipelineStage === 'RAW') {
                step1.classList.replace('border-slate-200', 'border-ipusnas-500');
                step2.classList.replace('border-slate-200', 'border-amber-400');

                btnClean.disabled = false;
                btnClean.className = 'w-full py-2.5 px-3 bg-amber-500 hover:bg-amber-600 text-white text-xs font-semibold rounded-xl shadow-sm transition';

                btnLabel.disabled = true;
                btnLabel.className = 'w-full py-2.5 px-3 bg-slate-200 text-slate-400 cursor-not-allowed text-xs font-semibold rounded-xl transition';

                if (btnDownloadXlsx) {
                    btnDownloadXlsx.disabled = true;
                    btnDownloadXlsx.className = 'px-4 py-2 bg-slate-200 text-slate-400 cursor-not-allowed text-xs font-semibold rounded-xl shadow-sm transition';
                }
                if (btnDownloadCsv) {
                    btnDownloadCsv.disabled = true;
                    btnDownloadCsv.className = 'px-3 py-1.5 bg-slate-100 text-slate-400 cursor-not-allowed rounded-lg text-xs font-semibold transition';
                }

                pill.className = 'px-3 py-1 rounded-full text-xs font-bold bg-slate-200 text-slate-700';
                pill.textContent = 'STATUS: 1. DATA MENTAH (BELUM CLEANING)';
                desc.textContent = 'Menampilkan data mentah asli hasil import (termasuk baris blank, kata tidak baku, dan emoji).';
                dashAlert.classList.remove('hidden');
            } else if (pipelineStage === 'CLEANED') {
                step2.classList.replace('border-slate-200', 'border-amber-500');
                step3.classList.replace('border-slate-200', 'border-emerald-500');

                btnLabel.disabled = false;
                btnLabel.className = 'w-full py-2.5 px-3 bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold rounded-xl shadow-sm transition';

                if (btnDownloadXlsx) {
                    btnDownloadXlsx.disabled = false;
                    btnDownloadXlsx.className = 'px-4 py-2 bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold rounded-xl shadow-sm transition';
                }
                if (btnDownloadCsv) {
                    btnDownloadCsv.disabled = false;
                    btnDownloadCsv.className = 'px-3 py-1.5 bg-blue-50 hover:bg-blue-100 text-blue-700 border border-blue-200 rounded-lg text-xs font-semibold transition';
                }

                pill.className = 'px-3 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800';
                pill.textContent = 'STATUS: 2. DATA BERSIH (SIAP DOWNLOAD & LABEL)';
                desc.textContent = 'Data kosong sudah dihapus, emoji dan kata slang sudah diartikan. Anda bisa Download Excel/CSV atau lanjut Pelabelan.';
                dashAlert.classList.remove('hidden');
            } else if (pipelineStage === 'LABELED') {
                step3.classList.replace('border-slate-200', 'border-emerald-500');

                btnLabel.disabled = false;
                btnLabel.className = 'w-full py-2.5 px-3 bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold rounded-xl shadow-sm transition';

                if (btnDownloadXlsx) {
                    btnDownloadXlsx.disabled = false;
                    btnDownloadXlsx.className = 'px-4 py-2 bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold rounded-xl shadow-sm transition';
                }
                if (btnDownloadCsv) {
                    btnDownloadCsv.disabled = false;
                    btnDownloadCsv.className = 'px-3 py-1.5 bg-blue-50 hover:bg-blue-100 text-blue-700 border border-blue-200 rounded-lg text-xs font-semibold transition';
                }

                pill.className = 'px-3 py-1 rounded-full text-xs font-bold bg-emerald-100 text-emerald-800';
                pill.textContent = 'STATUS: 3. SUDAH DILABELI (SIAP DOWNLOAD)';
                desc.textContent = 'Seluruh data bersih telah diklasifikasikan ke dalam label Positif, Negatif, atau Netral dan siap diunduh.';
                dashAlert.classList.add('hidden');
            }
        }

        // Handle File Import (.xlsx, .xls, .csv)
        function handleFileImport(event) {
            const file = event.target.files[0];
            if (!file) return;

            document.getElementById('selected-file-info').textContent = `${file.name} (${(file.size / 1024).toFixed(1)} KB)`;

            const reader = new FileReader();
            reader.onload = function(e) {
                try {
                    const data = new Uint8Array(e.target.result);
                    const wb = XLSX.read(data, { type: 'array', cellDates: false });
                    const sheet = wb.Sheets[wb.SheetNames[0]];
                    const matrix = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: '' });

                    if (matrix.length <= 1) {
                        showToast('File kosong atau tidak memiliki baris data.', 'error');
                        return;
                    }

                    rawHeaders = matrix[0].map(h => String(h || 'Kolom'));
                    // Deteksi prioritas kolom TEXT/ulasan
                    textColIndex = -1;
                    labelColIndex = -1;
                    rawHeaders.forEach((h, i) => {
                        const lower = h.toLowerCase().trim();
                        if (textColIndex === -1 && (lower === 'text' || lower === 'content' || lower === 'ulasan' || lower === 'review' || lower.includes('ulasan') || lower.includes('komentar') || lower.includes('review'))) {
                            textColIndex = i;
                        }
                        if (labelColIndex === -1 && (lower.includes('label') || lower.includes('sentimen'))) {
                            labelColIndex = i;
                        }
                    });
                    if (textColIndex === -1) textColIndex = Math.min(1, rawHeaders.length - 1);

                    currentDataset = matrix.slice(1).map(row => {
                        const formattedCells = rawHeaders.map((h, i) => formatExcelDateIfSerial(h, row[i]));
                        const actRaw = labelColIndex !== -1 ? String(formattedCells[labelColIndex] || '').toLowerCase().trim() : '';
                        const validAct = ['positif', 'negatif', 'netral'].includes(actRaw) ? actRaw : null;
                        return {
                            rawCells: formattedCells,
                            ulasanAsli: formattedCells[textColIndex] || '',
                            ulasanBersih: '',
                            actualLabel: validAct,
                            sentiment: null,
                            confidence: null
                        };
                    });

                    pipelineStage = 'RAW';
                    document.getElementById('cleaning-summary-box').classList.add('hidden');
                    updatePipelineUIState();
                    renderReviewTable();
                    showToast(`Berhasil mengimpor ${currentDataset.length} baris data mentah dari ${file.name}!`);
                } catch (err) {
                    console.error(err);
                    showToast('Gagal membaca file Excel/CSV: ' + err.message, 'error');
                } finally {
                    event.target.value = '';
                }
            };
            reader.readAsArrayBuffer(file);
        }
        window.handleFileImport = handleFileImport;

        // Tahap 2: Jalankan Cleaning Data
        function runDataCleaning() {
            const totalBefore = currentDataset.length;
            const cleanedList = [];
            let removedCount = 0;

            currentDataset.forEach(item => {
                const rawText = String(item.ulasanAsli || '');
                const cleaned = cleanAndTranslateText(rawText);
                if (!rawText.trim() || !cleaned) {
                    removedCount++;
                } else {
                    cleanedList.push({ ...item, ulasanBersih: cleaned });
                }
            });

            currentDataset = cleanedList;
            pipelineStage = 'CLEANED';

            const summaryBox = document.getElementById('cleaning-summary-box');
            const summaryText = document.getElementById('cleaning-summary-text');
            summaryText.textContent = `Dari ${totalBefore} baris data mentah, ${removedCount} baris kosong/tidak valid dihapus. Tersisa ${currentDataset.length} baris data bersih siap unduh atau dilabeli.`;
            summaryBox.classList.remove('hidden');

            updatePipelineUIState();
            renderReviewTable();
            showToast(`Cleaning selesai! ${removedCount} baris kosong dihapus.`);
        }
        window.runDataCleaning = runDataCleaning;

        // Tahap 3: Jalankan Pelabelan Naive Bayes
        function runNaiveBayesLabeling() {
            if (pipelineStage === 'RAW') {
                showToast('Jalankan Tahap 2 (Cleaning Data) terlebih dahulu!', 'warning');
                return;
            }

            // Gabungkan corpus dasar dengan data berlabel aktual (jika ada)
            const trainingDocs = [...BASE_TRAINING_CORPUS];
            currentDataset.forEach(item => {
                if (item.actualLabel && item.ulasanBersih) {
                    trainingDocs.push({ text: item.ulasanAsli, cleaned: item.ulasanBersih, label: item.actualLabel });
                }
            });

            nbClassifier.train(trainingDocs);

            currentDataset.forEach(item => {
                const pred = nbClassifier.predict(item.ulasanBersih);
                item.sentiment = pred.label;
                item.confidence = pred.confidence;
            });

            pipelineStage = 'LABELED';
            document.getElementById('cleaning-summary-box').classList.add('hidden');
            updatePipelineUIState();
            renderReviewTable();
            updateDashboard();
            updateEvaluation();
            showToast(`Pelabelan Naive Bayes selesai untuk ${currentDataset.length} ulasan!`);
        }
        window.runNaiveBayesLabeling = runNaiveBayesLabeling;

        // Download Contoh Excel Mentah
        function downloadTemplateExcel() {
            try {
                if (typeof XLSX === 'undefined') {
                    showToast('Library Excel sedang memuat, silakan coba beberapa detik lagi.', 'warning');
                    return;
                }
                const sampleData = [
                    { nama: "Ahmad Fauzi", ulasan: "Apk nya mantul bgt 😍 pinjem buku gratis ga pake ribet 👍", label: "positif" },
                    { nama: "Baris Kosong", ulasan: "", label: "" },
                    { nama: "Nadia Putri", ulasan: "Sering fc dan gagal donlot buku padahal wifi bgs 😡😭", label: "negatif" },
                    { nama: "Reza Mahendra", ulasan: "Koleksi buku lengkap dan mudah minjem di perpus digital ini ❤️", label: "positif" },
                    { nama: "Spasi Saja", ulasan: "     ", label: "" },
                    { nama: "Clara Sinta", ulasan: "Apk dari perpusnas buat pinjam buku digital selama 5 hari 🙂", label: "netral" },
                    { nama: "Taufik Hidayat", ulasan: "Lemot bgt pas buka halaman buku dan susah login 👎", label: "negatif" }
                ];
                const ws = XLSX.utils.json_to_sheet(sampleData);
                const wb = XLSX.utils.book_new();
                XLSX.utils.book_append_sheet(wb, ws, "Data_Mentah_iPusnas");
                XLSX.writeFile(wb, "Contoh_Data_Mentah_iPusnas.xlsx");
                showToast('Contoh_Data_Mentah_iPusnas.xlsx berhasil diunduh!');
            } catch (err) {
                console.error(err);
                showToast('Gagal mengunduh file Excel: ' + err.message, 'error');
            }
        }
        window.downloadTemplateExcel = downloadTemplateExcel;

        // Download Dataset Hasil Cleaning / Pelabelan
        function downloadCleanedDataset(format = 'xlsx') {
            try {
                if (typeof XLSX === 'undefined') {
                    showToast('Library Excel sedang memuat, silakan coba beberapa detik lagi.', 'warning');
                    return;
                }
                if (pipelineStage === 'RAW') {
                    showToast('Jalankan Tahap 2 (Cleaning Data) terlebih dahulu sebelum mengunduh!', 'warning');
                    return;
                }
                if (!currentDataset || currentDataset.length === 0) {
                    showToast('Tidak ada data bersih untuk diunduh.', 'error');
                    return;
                }

                const exportRows = currentDataset.map((item, idx) => {
                    const rowObj = { No: idx + 1 };
                    rawHeaders.forEach((headerName, colIdx) => {
                        rowObj[headerName] = item.rawCells[colIdx] !== undefined ? String(item.rawCells[colIdx]) : '';
                    });
                    rowObj['Hasil_Cleaning'] = item.ulasanBersih || '';
                    if (pipelineStage === 'LABELED') {
                        rowObj['Label_Sentimen'] = item.sentiment || '';
                        rowObj['Confidence_Persen'] = item.confidence !== null ? item.confidence : '';
                    }
                    return rowObj;
                });

                const ws = XLSX.utils.json_to_sheet(exportRows);
                const wb = XLSX.utils.book_new();
                const sheetName = pipelineStage === 'LABELED' ? 'Dataset_Bersih_Berlabel' : 'Dataset_Bersih';
                XLSX.utils.book_append_sheet(wb, ws, sheetName);

                const filename = pipelineStage === 'LABELED'
                    ? `iPusnas_Bersih_Berlabel.${format}`
                    : `iPusnas_Data_Bersih.${format}`;

                if (format === 'csv') {
                    XLSX.writeFile(wb, filename, { bookType: 'csv' });
                } else {
                    XLSX.writeFile(wb, filename);
                }
                showToast(`Berhasil mengunduh ${filename} (${currentDataset.length} baris)!`);
            } catch (err) {
                console.error(err);
                showToast('Gagal mengunduh dataset: ' + err.message, 'error');
            }
        }
        window.downloadCleanedDataset = downloadCleanedDataset;

        // Reset ke Data Mentah Awal
        function resetDefaultData() {
            initDefaultRawData();
            pipelineStage = 'RAW';
            document.getElementById('cleaning-summary-box').classList.add('hidden');
            document.getElementById('excel-file-input').value = '';
            document.getElementById('selected-file-info').textContent = '';
            updatePipelineUIState();
            renderReviewTable();
            updateDashboard();
            showToast('Data berhasil direset ke Data Mentah awal.');
        }
        window.resetDefaultData = resetDefaultData;

        // Simulasi Uji Kalimat Tunggal (Tab 3)
        function simulateSentence() {
            const input = document.getElementById('sim-input').value.trim();
            if (!input) {
                showToast('Masukkan kalimat ulasan terlebih dahulu.', 'warning');
                return;
            }
            nbClassifier.train(BASE_TRAINING_CORPUS);
            const cleaned = cleanAndTranslateText(input);
            const res = nbClassifier.predict(cleaned);

            document.getElementById('sim-result-box').classList.remove('hidden');
            document.getElementById('sim-cleaned').textContent = cleaned || '(kosong)';
            document.getElementById('sim-prob-pos').textContent = res.probabilities.positif + '%';
            document.getElementById('sim-prob-neg').textContent = res.probabilities.negatif + '%';
            document.getElementById('sim-prob-net').textContent = res.probabilities.netral + '%';

            const badge = document.getElementById('sim-badge');
            badge.textContent = `${res.label} (${res.confidence}%)`;
            badge.className = 'px-3 py-1 rounded-full text-xs font-bold uppercase ' +
                (res.label === 'positif' ? 'bg-emerald-100 text-emerald-700' :
                 res.label === 'negatif' ? 'bg-rose-100 text-rose-700' : 'bg-amber-100 text-amber-700');
        }
        window.simulateSentence = simulateSentence;

        // Update Dashboard & Charts (Tab 2)
        function updateDashboard() {
            const labeled = currentDataset.filter(d => d.sentiment);
            const pos = labeled.filter(d => d.sentiment === 'positif').length;
            const neg = labeled.filter(d => d.sentiment === 'negatif').length;
            const net = labeled.filter(d => d.sentiment === 'netral').length;

            document.getElementById('kpi-total').textContent = currentDataset.length;
            document.getElementById('kpi-positif').textContent = pos;
            document.getElementById('kpi-negatif').textContent = neg;
            document.getElementById('kpi-netral').textContent = net;

            if (typeof Chart === 'undefined') return;

            const ctxSent = document.getElementById('sentimentChart');
            if (sentimentChartInstance) sentimentChartInstance.destroy();
            sentimentChartInstance = new Chart(ctxSent, {
                type: 'doughnut',
                data: {
                    labels: ['Positif', 'Negatif', 'Netral'],
                    datasets: [{
                        data: [pos, neg, net],
                        backgroundColor: ['#10b981', '#f43f5e', '#f59e0b'],
                        borderWidth: 0
                    }]
                },
                options: { responsive: true, maintainAspectRatio: false }
            });

            const freq = {};
            currentDataset.forEach(d => {
                (d.ulasanBersih || '').split(/\s+/).filter(Boolean).forEach(w => {
                    freq[w] = (freq[w] || 0) + 1;
                });
            });
            const top = Object.entries(freq).sort((a, b) => b[1] - a[1]).slice(0, 10);

            const ctxWord = document.getElementById('wordChart');
            if (wordChartInstance) wordChartInstance.destroy();
            wordChartInstance = new Chart(ctxWord, {
                type: 'bar',
                data: {
                    labels: top.map(x => x[0]),
                    datasets: [{
                        label: 'Frekuensi',
                        data: top.map(x => x[1]),
                        backgroundColor: '#2563eb',
                        borderRadius: 6
                    }]
                },
                options: { responsive: true, maintainAspectRatio: false, scales: { y: { beginAtZero: true } } }
            });
        }

        // Update Evaluasi & Confusion Matrix (Tab 4)
        function updateEvaluation() {
            const evalData = currentDataset.filter(d => d.actualLabel && d.sentiment);
            const classes = ['positif', 'negatif', 'netral'];
            const matrix = {
                positif: { positif: 0, negatif: 0, netral: 0 },
                negatif: { positif: 0, negatif: 0, netral: 0 },
                netral: { positif: 0, negatif: 0, netral: 0 }
            };

            let correct = 0;
            evalData.forEach(d => {
                if (matrix[d.actualLabel] && matrix[d.actualLabel][d.sentiment] !== undefined) {
                    matrix[d.actualLabel][d.sentiment]++;
                    if (d.actualLabel === d.sentiment) correct++;
                }
            });

            const total = evalData.length;
            const acc = total > 0 ? ((correct / total) * 100).toFixed(1) : '0.0';

            let sumPrec = 0, sumRec = 0, sumF1 = 0;
            classes.forEach(cls => {
                const tp = matrix[cls][cls];
                let fp = 0, fn = 0;
                classes.forEach(o => {
                    if (o !== cls) {
                        fp += matrix[o][cls];
                        fn += matrix[cls][o];
                    }
                });
                const prec = (tp + fp) > 0 ? tp / (tp + fp) : 0;
                const rec = (tp + fn) > 0 ? tp / (tp + fn) : 0;
                const f1 = (prec + rec) > 0 ? (2 * prec * rec) / (prec + rec) : 0;
                sumPrec += prec;
                sumRec += rec;
                sumF1 += f1;
            });

            document.getElementById('eval-accuracy').textContent = acc + '%';
            document.getElementById('eval-precision').textContent = total > 0 ? ((sumPrec / 3) * 100).toFixed(1) + '%' : '0%';
            document.getElementById('eval-recall').textContent = total > 0 ? ((sumRec / 3) * 100).toFixed(1) + '%' : '0%';
            document.getElementById('eval-f1').textContent = total > 0 ? ((sumF1 / 3) * 100).toFixed(1) + '%' : '0%';
            document.getElementById('eval-sample-info').textContent = `Berdasarkan ${total} data yang memiliki label aktual dan hasil prediksi Naive Bayes.`;

            const tbody = document.getElementById('confusion-matrix-body');
            tbody.innerHTML = classes.map(act => `
                <tr>
                    <td class="p-4 text-left font-semibold capitalize">Aktual ${act}</td>
                    <td class="p-4 font-bold">${matrix[act].positif}</td>
                    <td class="p-4 font-bold">${matrix[act].negatif}</td>
                    <td class="p-4 font-bold">${matrix[act].netral}</td>
                </tr>
            `).join('');
        }

        // Inisialisasi saat halaman selesai dimuat
        window.addEventListener('DOMContentLoaded', () => {
            initDefaultRawData();
            updatePipelineUIState();
            renderReviewTable();
            updateEvaluation();
        });
    </script>
</body>
</html>
