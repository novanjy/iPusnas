
<html lang="id">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Analisis Sentimen Ulasan iPusnas - Naive Bayes</title>
    <!-- Tailwind CSS -->
    <script src="https://cdn.tailwindcss.com"></script>
    <!-- Chart.js untuk Grafik -->
    <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
    <!-- SheetJS (XLSX) untuk membaca file Excel secara langsung -->
    <script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
    <!-- Google Fonts: Inter -->
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&display=swap" rel="stylesheet">
    <!-- Font Awesome Icons -->
    <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css">
    <script>
        tailwind.config = {
            theme: {
                extend: {
                    fontFamily: { sans: ['Inter', 'sans-serif'] },
                    colors: {
                        ipusnas: {
                            50: '#eff6ff',
                            100: '#dbeafe',
                            500: '#2563eb',
                            600: '#1d4ed8',
                            700: '#1e40af',
                            900: '#1e3a8a',
                        }
                    }
                }
            }
        }
    </script>
</head>
<body class="bg-slate-50 text-slate-800 font-sans antialiased">

    <!-- Notifikasi Toast -->
    <div id="toast-container" class="fixed top-5 right-5 z-50 flex flex-col gap-2"></div>

    <!-- ===================================================================== -->
    <!-- HALAMAN 1: LOGIN ADMINISTRATOR                                        -->
    <!-- ===================================================================== -->
    <div id="login-screen" class="min-h-screen flex items-center justify-center bg-gradient-to-br from-ipusnas-900 via-ipusnas-700 to-blue-500 p-4">
        <div class="bg-white rounded-2xl shadow-2xl w-full max-w-md p-8 transition-all">
            <div class="text-center mb-8">
                <div class="inline-flex items-center justify-center w-16 h-16 rounded-2xl bg-ipusnas-100 text-ipusnas-600 mb-4 shadow-sm">
                    <i class="fa-solid fa-book-open-reader text-3xl"></i>
                </div>
                <h1 class="text-2xl font-bold text-slate-900">Sistem Analisis iPusnas</h1>
                <p class="text-sm text-slate-500 mt-1">Klasifikasi Sentimen Ulasan Metode Naive Bayes</p>
            </div>

            <form id="login-form" class="space-y-5">
                <div>
                    <label class="block text-sm font-medium text-slate-700 mb-1">Email Administrator</label>
                    <div class="relative">
                        <span class="absolute inset-y-0 left-0 pl-3.5 flex items-center text-slate-400">
                            <i class="fa-solid fa-envelope"></i>
                        </span>
                        <input type="email" id="login-email" value="admin@ipusnas.id" required
                            class="w-full pl-10 pr-4 py-2.5 border border-slate-300 rounded-xl focus:ring-2 focus:ring-ipusnas-500 focus:border-ipusnas-500 outline-none transition"
                            placeholder="admin@ipusnas.id">
                    </div>
                </div>

                <div>
                    <label class="block text-sm font-medium text-slate-700 mb-1">Kata Sandi</label>
                    <div class="relative">
                        <span class="absolute inset-y-0 left-0 pl-3.5 flex items-center text-slate-400">
                            <i class="fa-solid fa-lock"></i>
                        </span>
                        <input type="password" id="login-password" value="admin123" required
                            class="w-full pl-10 pr-4 py-2.5 border border-slate-300 rounded-xl focus:ring-2 focus:ring-ipusnas-500 focus:border-ipusnas-500 outline-none transition"
                            placeholder="••••••••">
                    </div>
                </div>

                <div class="bg-blue-50 border border-blue-100 rounded-xl p-3 text-xs text-blue-700 flex items-center gap-2">
                    <i class="fa-solid fa-circle-info text-blue-500 text-base"></i>
                    <span>Akun Demo: <b>admin@ipusnas.id</b> | Sandi: <b>admin123</b></span>
                </div>

                <button type="submit"
                    class="w-full bg-ipusnas-600 hover:bg-ipusnas-700 text-white font-semibold py-3 rounded-xl shadow-md hover:shadow-lg transition flex items-center justify-center gap-2">
                    <span>Masuk ke Dashboard</span>
                    <i class="fa-solid fa-arrow-right"></i>
                </button>
            </form>
        </div>
    </div>

    <!-- ===================================================================== -->
    <!-- HALAMAN 2: APLIKASI UTAMA (DASHBOARD ADMIN)                           -->
    <!-- ===================================================================== -->
    <div id="app-screen" class="hidden min-h-screen flex flex-col md:flex-row">
        
        <!-- Sidebar Navigasi -->
        <aside class="w-full md:w-64 bg-slate-900 text-white flex flex-col justify-between shrink-0">
            <div>
                <div class="p-6 flex items-center gap-3 border-b border-slate-800">
                    <div class="w-10 h-10 rounded-xl bg-ipusnas-500 flex items-center justify-center text-white font-bold shadow">
                        <i class="fa-solid fa-book-bookmark"></i>
                    </div>
                    <div>
                        <h2 class="font-bold text-lg leading-tight">iPusnas Analytics</h2>
                        <span class="text-xs text-slate-400">Naive Bayes Pipeline</span>
                    </div>
                </div>

                <nav class="p-4 space-y-1.5">
                    <button onclick="switchTab('dataset')" id="nav-dataset"
                        class="nav-btn w-full flex items-center gap-3 px-4 py-3 rounded-xl text-sm font-medium bg-ipusnas-600 text-white transition">
                        <i class="fa-solid fa-list-check w-5"></i>
                        <span>1. Import, Cleaning & Label</span>
                    </button>
                    <button onclick="switchTab('dashboard')" id="nav-dashboard"
                        class="nav-btn w-full flex items-center gap-3 px-4 py-3 rounded-xl text-sm font-medium text-slate-300 hover:bg-slate-800 hover:text-white transition">
                        <i class="fa-solid fa-chart-pie w-5"></i>
                        <span>2. Dashboard & Grafik</span>
                    </button>
                    <button onclick="switchTab('uji')" id="nav-uji"
                        class="nav-btn w-full flex items-center gap-3 px-4 py-3 rounded-xl text-sm font-medium text-slate-300 hover:bg-slate-800 hover:text-white transition">
                        <i class="fa-solid fa-flask w-5"></i>
                        <span>3. Uji Kalimat & Emoji</span>
                    </button>
                    <button onclick="switchTab('evaluasi')" id="nav-evaluasi"
                        class="nav-btn w-full flex items-center gap-3 px-4 py-3 rounded-xl text-sm font-medium text-slate-300 hover:bg-slate-800 hover:text-white transition">
                        <i class="fa-solid fa-bullseye w-5"></i>
                        <span>4. Evaluasi & Kamus</span>
                    </button>
                </nav>
            </div>

            <div class="p-4 border-t border-slate-800">
                <div class="flex items-center gap-3 px-3 py-2 mb-3">
                    <div class="w-9 h-9 rounded-full bg-slate-700 flex items-center justify-center text-sm font-bold">AD</div>
                    <div class="overflow-hidden">
                        <p class="text-sm font-medium truncate">Administrator</p>
                        <p class="text-xs text-slate-400 truncate">admin@ipusnas.id</p>
                    </div>
                </div>
                <button onclick="logout()"
                    class="w-full flex items-center justify-center gap-2 px-4 py-2.5 rounded-xl text-sm font-medium bg-rose-500/10 text-rose-400 hover:bg-rose-500 hover:text-white transition">
                    <i class="fa-solid fa-right-from-bracket"></i>
                    <span>Keluar</span>
                </button>
            </div>
        </aside>

        <!-- Konten Utama -->
        <main class="flex-1 p-4 md:p-8 overflow-y-auto">
            
            <!-- ================================================================= -->
            <!-- TAB 1: ALUR PIPELINE (IMPORT MENTAH -> CLEANING -> PELABELAN NB)  -->
            <!-- ================================================================= -->
            <section id="tab-dataset" class="space-y-6">
                <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-4">
                    <div>
                        <h1 class="text-2xl font-bold text-slate-900">Pipeline Pengolahan Data Ulasan iPusnas</h1>
                        <p class="text-sm text-slate-500">Tahap 1: Import Data Mentah ➔ Tahap 2: Cleaning (Blank, Slang & Emoji) ➔ Tahap 3: Pelabelan Naive Bayes</p>
                    </div>
                    <div class="flex gap-2">
                        <button type="button" onclick="downloadTemplateExcel()" class="px-4 py-2 bg-white border border-slate-300 hover:bg-slate-50 text-slate-700 text-xs font-semibold rounded-xl shadow-sm transition">
                            <i class="fa-solid fa-download mr-1.5 text-emerald-600"></i>Contoh Excel Mentah
                        </button>
                        <button type="button" onclick="resetDefaultData()" class="px-4 py-2 bg-slate-200 hover:bg-slate-300 text-slate-700 text-xs font-semibold rounded-xl transition">
                            <i class="fa-solid fa-rotate-left mr-1.5"></i>Reset Data Mentah
                        </button>
                    </div>
                </div>

                <!-- Stepper Status Pipeline -->
                <div class="grid grid-cols-1 md:grid-cols-3 gap-4">
                    <!-- Langkah 1: Import Data Mentah -->
                    <div id="step-card-1" class="bg-white p-5 rounded-2xl border-2 border-ipusnas-500 shadow-sm relative">
                        <div class="flex items-center justify-between mb-2">
                            <span class="px-2.5 py-0.5 rounded-full text-xs font-bold bg-ipusnas-100 text-ipusnas-700">TAHAP 1</span>
                            <i class="fa-solid fa-file-import text-ipusnas-600"></i>
                        </div>
                        <h3 class="font-bold text-slate-800 text-sm">Import Data Mentah</h3>
                        <p class="text-xs text-slate-500 mt-1">Data masuk masih asli (terdapat baris kosong, kata slang, dan emoji).</p>
                        <div class="mt-4">
                            <button type="button" onclick="document.getElementById('excel-input').click()"
                                class="w-full py-2 px-3 bg-ipusnas-600 hover:bg-ipusnas-700 text-white text-xs font-semibold rounded-xl transition">
                                <i class="fa-solid fa-folder-open mr-1.5"></i>Pilih File Excel (.xlsx / .csv)
                            </button>
                            <input type="file" id="excel-input" accept=".xlsx,.xls,.csv" class="hidden" onchange="handleExcelUpload(event)">
                        </div>
                    </div>

                    <!-- Langkah 2: Cleaning Data -->
                    <div id="step-card-2" class="bg-white p-5 rounded-2xl border-2 border-slate-200 shadow-sm relative">
                        <div class="flex items-center justify-between mb-2">
                            <span class="px-2.5 py-0.5 rounded-full text-xs font-bold bg-amber-100 text-amber-700">TAHAP 2</span>
                            <i class="fa-solid fa-broom text-amber-600"></i>
                        </div>
                        <h3 class="font-bold text-slate-800 text-sm">Cleaning Data (In-App)</h3>
                        <p class="text-xs text-slate-500 mt-1">Hapus baris kosong/blank, artikan emoji, & bakukan kata slang.</p>
                        <div class="mt-4">
                            <button type="button" id="btn-run-cleaning" onclick="runDataCleaning()"
                                class="w-full py-2 px-3 bg-amber-500 hover:bg-amber-600 text-white text-xs font-semibold rounded-xl shadow-sm transition">
                                <i class="fa-solid fa-wand-magic-sparkles mr-1.5"></i>Jalankan Cleaning Data
                            </button>
                        </div>
                    </div>

                    <!-- Langkah 3: Pelabelan Naive Bayes -->
                    <div id="step-card-3" class="bg-white p-5 rounded-2xl border-2 border-slate-200 shadow-sm relative">
                        <div class="flex items-center justify-between mb-2">
                            <span class="px-2.5 py-0.5 rounded-full text-xs font-bold bg-emerald-100 text-emerald-700">TAHAP 3</span>
                            <i class="fa-solid fa-tags text-emerald-600"></i>
                        </div>
                        <h3 class="font-bold text-slate-800 text-sm">Pelabelan Sentimen (NB)</h3>
                        <p class="text-xs text-slate-500 mt-1">Klasifikasi Positif, Negatif, Netral dari data yang sudah bersih.</p>
                        <div class="mt-4">
                            <button type="button" id="btn-run-labeling" onclick="runNaiveBayesLabeling()" disabled
                                class="w-full py-2 px-3 bg-slate-300 text-slate-500 cursor-not-allowed text-xs font-semibold rounded-xl transition">
                                <i class="fa-solid fa-robot mr-1.5"></i>Mulai Pelabelan Naive Bayes
                            </button>
                        </div>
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
                    <button onclick="runNaiveBayesLabeling()" class="px-4 py-2 bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-bold rounded-xl shadow transition">
                        Lanjut Pelabelan Sekarang <i class="fa-solid fa-arrow-right ml-1"></i>
                    </button>
                </div>

                <!-- Drop Zone & Info File -->
                <div id="drop-zone" class="bg-white border-2 border-dashed border-slate-300 hover:border-ipusnas-500 rounded-2xl p-5 text-center transition">
                    <p class="text-xs text-slate-600">
                        <i class="fa-solid fa-file-excel text-emerald-600 mr-1"></i>
                        Tarik & lepas file Excel ke kotak ini atau gunakan tombol <b>Pilih File Excel</b> di atas.
                        <span id="selected-file-badge" class="hidden ml-2 px-2.5 py-0.5 rounded bg-blue-100 text-blue-700 font-semibold"></span>
                    </p>
                </div>

                <!-- Tabel Data Ulasan (Menampilkan perubahan dari Data Mentah -> Data Bersih -> Label) -->
                <div class="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden">
                    <div class="p-5 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
                        <div>
                            <h3 class="font-bold text-slate-800">Tabel Dataset Ulasan (<span id="dataset-count">0</span> baris)</h3>
                            <p id="table-stage-desc" class="text-xs text-slate-500">Status saat ini: Menampilkan Data Mentah (Belum dibersihkan & belum dilabeli)</p>
                        </div>
                        <span id="pipeline-status-pill" class="px-3 py-1 rounded-full text-xs font-bold bg-slate-100 text-slate-600">
                            STATUS: DATA MENTAH
                        </span>
                    </div>
                    <div class="overflow-x-auto max-h-[520px]">
                        <table class="w-full text-left border-collapse">
                            <thead id="full-dataset-head" class="sticky top-0 bg-slate-50 border-b border-slate-200 text-xs uppercase text-slate-600 z-10">
                                <tr>
                                    <th class="py-3 px-4 w-12">No</th>
                                    <th class="py-3 px-4">Pengguna</th>
                                    <th class="py-3 px-4">Data Mentah (Asli + Emoji + Slang)</th>
                                    <th class="py-3 px-4">Hasil Cleaning (Emoji & Slang Diartikan)</th>
                                    <th class="py-3 px-4">Label Sentimen</th>
                                    <th class="py-3 px-4">Confidence</th>
                                </tr>
                            </thead>
                            <tbody id="full-dataset-body" class="divide-y divide-slate-100 text-sm"></tbody>
                        </table>
                    </div>
                </div>
            </section>

            <!-- ================================================================= -->
            <!-- TAB 2: DASHBOARD & GRAFIK                                         -->
            <!-- ================================================================= -->
            <section id="tab-dashboard" class="hidden space-y-6">
                <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-4">
                    <div>
                        <h1 class="text-2xl font-bold text-slate-900">Dashboard Hasil Analisis Sentimen iPusnas</h1>
                        <p class="text-sm text-slate-500">Visualisasi distribusi sentimen berdasarkan data yang telah dibersihkan dan dilabeli Naive Bayes</p>
                    </div>
                    <button onclick="switchTab('dataset')"
                        class="px-4 py-2.5 bg-ipusnas-600 hover:bg-ipusnas-700 text-white text-sm font-medium rounded-xl shadow-sm transition flex items-center gap-2">
                        <i class="fa-solid fa-sliders"></i>
                        <span>Kelola Data & Cleaning</span>
                    </button>
                </div>

                <!-- Peringatan jika belum dilabeli -->
                <div id="dashboard-unlabeled-alert" class="hidden bg-amber-50 border border-amber-200 p-4 rounded-2xl flex items-center justify-between">
                    <div class="flex items-center gap-3 text-amber-800 text-sm">
                        <i class="fa-solid fa-triangle-exclamation text-amber-500 text-lg"></i>
                        <span>Data saat ini masih berupa <b>Data Mentah</b>. Silakan jalankan <b>Cleaning Data</b> dan <b>Pelabelan Naive Bayes</b> terlebih dahulu agar grafik terisi.</span>
                    </div>
                    <button onclick="switchTab('dataset')" class="px-3 py-1.5 bg-amber-500 text-white text-xs font-bold rounded-lg">Proses Sekarang</button>
                </div>

                <!-- Kartu Statistik -->
                <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
                    <div class="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm">
                        <div class="flex items-center justify-between">
                            <span class="text-sm font-medium text-slate-500">Total Data Bersih</span>
                            <span class="w-10 h-10 rounded-xl bg-blue-50 text-blue-600 flex items-center justify-center">
                                <i class="fa-solid fa-comments"></i>
                            </span>
                        </div>
                        <p id="stat-total" class="text-3xl font-bold text-slate-900 mt-3">0</p>
                        <p id="stat-blank-removed" class="text-xs text-slate-400 mt-1">0 baris kosong dihapus</p>
                    </div>

                    <div class="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm">
                        <div class="flex items-center justify-between">
                            <span class="text-sm font-medium text-slate-500">Sentimen Positif</span>
                            <span class="w-10 h-10 rounded-xl bg-emerald-50 text-emerald-600 flex items-center justify-center">
                                <i class="fa-solid fa-face-smile"></i>
                            </span>
                        </div>
                        <p id="stat-positif" class="text-3xl font-bold text-emerald-600 mt-3">0</p>
                        <p id="stat-positif-pct" class="text-xs text-emerald-600 font-medium mt-1">0% dari data bersih</p>
                    </div>

                    <div class="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm">
                        <div class="flex items-center justify-between">
                            <span class="text-sm font-medium text-slate-500">Sentimen Negatif</span>
                            <span class="w-10 h-10 rounded-xl bg-rose-50 text-rose-600 flex items-center justify-center">
                                <i class="fa-solid fa-face-frown"></i>
                            </span>
                        </div>
                        <p id="stat-negatif" class="text-3xl font-bold text-rose-600 mt-3">0</p>
                        <p id="stat-negatif-pct" class="text-xs text-rose-600 font-medium mt-1">0% dari data bersih</p>
                    </div>

                    <div class="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm">
                        <div class="flex items-center justify-between">
                            <span class="text-sm font-medium text-slate-500">Sentimen Netral</span>
                            <span class="w-10 h-10 rounded-xl bg-amber-50 text-amber-600 flex items-center justify-center">
                                <i class="fa-solid fa-face-meh"></i>
                            </span>
                        </div>
                        <p id="stat-netral" class="text-3xl font-bold text-amber-600 mt-3">0</p>
                        <p id="stat-netral-pct" class="text-xs text-amber-600 font-medium mt-1">0% dari data bersih</p>
                    </div>
                </div>

                <!-- Baris Grafik -->
                <div class="grid grid-cols-1 lg:grid-cols-2 gap-6">
                    <div class="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm">
                        <h3 class="text-base font-bold text-slate-800 mb-1">Proporsi Sentimen Ulasan iPusnas</h3>
                        <p class="text-xs text-slate-500 mb-4">Hasil pelabelan setelah translasi emoji & normalisasi slang</p>
                        <div class="relative h-64 w-full flex items-center justify-center">
                            <canvas id="sentimentPieChart"></canvas>
                        </div>
                    </div>

                    <div class="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm">
                        <h3 class="text-base font-bold text-slate-800 mb-1">Kata Kunci Dominan (Hasil Cleaning)</h3>
                        <p class="text-xs text-slate-500 mb-4">Termasuk makna kata hasil konversi emoji & kata tidak baku</p>
                        <div class="relative h-64 w-full">
                            <canvas id="keywordsBarChart"></canvas>
                        </div>
                    </div>
                </div>

                <!-- Tabel Ringkasan -->
                <div class="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden">
                    <div class="p-6 border-b border-slate-200">
                        <h3 class="text-base font-bold text-slate-800">Sampel Hasil Klasifikasi Akhir</h3>
                        <p class="text-xs text-slate-500">Perbandingan teks mentah, teks hasil cleaning, dan label sentimen</p>
                    </div>
                    <div class="overflow-x-auto">
                        <table class="w-full text-left border-collapse">
                            <thead>
                                <tr class="bg-slate-50 text-slate-600 text-xs uppercase tracking-wider border-b border-slate-200">
                                    <th class="py-3.5 px-4">No</th>
                                    <th class="py-3.5 px-4">Pengguna</th>
                                    <th class="py-3.5 px-4">Ulasan Mentah</th>
                                    <th class="py-3.5 px-4">Teks Bersih</th>
                                    <th class="py-3.5 px-4">Label Sentimen</th>
                                    <th class="py-3.5 px-4">Probabilitas</th>
                                </tr>
                            </thead>
                            <tbody id="dashboard-table-body" class="divide-y divide-slate-100 text-sm"></tbody>
                        </table>
                    </div>
                </div>
            </section>

            <!-- ================================================================= -->
            <!-- TAB 3: UJI KALIMAT, SLANG & EMOJI                                 -->
            <!-- ================================================================= -->
            <section id="tab-uji" class="hidden space-y-6">
                <div>
                    <h1 class="text-2xl font-bold text-slate-900">Simulasi Cleaning & Klasifikasi Kalimat</h1>
                    <p class="text-sm text-slate-500">Uji bagaimana sistem mengartikan kata slang dan emoji sebelum memberi label sentimen</p>
                </div>

                <div class="grid grid-cols-1 lg:grid-cols-2 gap-6">
                    <div class="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm space-y-4">
                        <label class="block text-sm font-semibold text-slate-700">Masukkan Ulasan (Boleh pakai bahasa gaul/slang & emoji):</label>
                        <textarea id="test-review-input" rows="4"
                            class="w-full p-4 border border-slate-300 rounded-xl focus:ring-2 focus:ring-ipusnas-500 focus:border-ipusnas-500 outline-none text-sm"
                            placeholder="Contoh: Apk nya mantul bgt 😍 pinjem buku gratis ga pake ribet 👍"></textarea>
                        
                        <div class="flex flex-wrap gap-2">
                            <button onclick="setSampleText('Apk nya mantul bgt 😍 pinjem buku gratis ga pake ribet 👍')"
                                class="text-xs bg-emerald-50 text-emerald-700 px-3 py-1.5 rounded-lg hover:bg-emerald-100 transition">Contoh Slang + Emoji Positif</button>
                            <button onclick="setSampleText('Lemot bgt parah 😡 mau donlot buku aja eror mulu 😭👎')"
                                class="text-xs bg-rose-50 text-rose-700 px-3 py-1.5 rounded-lg hover:bg-rose-100 transition">Contoh Slang + Emoji Negatif</button>
                            <button onclick="setSampleText('Baru install apk perpusnas buat liat katalog buku 🤔')"
                                class="text-xs bg-amber-50 text-amber-700 px-3 py-1.5 rounded-lg hover:bg-amber-100 transition">Contoh Slang + Emoji Netral</button>
                        </div>

                        <button onclick="runSinglePrediction()"
                            class="w-full py-3 bg-ipusnas-600 hover:bg-ipusnas-700 text-white font-semibold rounded-xl shadow transition">
                            <i class="fa-solid fa-wand-magic-sparkles mr-2"></i>Proses Cleaning & Klasifikasi
                        </button>
                    </div>

                    <div id="prediction-result-card" class="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm flex flex-col justify-center">
                        <div class="text-center text-slate-400 py-8">
                            <i class="fa-solid fa-language text-4xl mb-3"></i>
                            <p class="text-sm">Ketik ulasan yang mengandung kata tidak baku atau emoji untuk melihat bagaimana sistem menerjemahkannya.</p>
                        </div>
                    </div>
                </div>
            </section>

            <!-- ================================================================= -->
            <!-- TAB 4: EVALUASI MODEL & KAMUS SLANG / EMOJI                       -->
            <!-- ================================================================= -->
            <section id="tab-evaluasi" class="hidden space-y-6">
                <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-4">
                    <div>
                        <h1 class="text-2xl font-bold text-slate-900">Evaluasi Model & Kamus Normalisasi</h1>
                        <p class="text-sm text-slate-500">Performa klasifikasi Naive Bayes serta daftar kamus penerjemah slang dan emoji</p>
                    </div>
                    <span id="eval-sample-badge" class="px-3.5 py-1.5 bg-blue-50 text-blue-700 border border-blue-200 rounded-xl text-xs font-semibold">
                        0 Data Uji Berlabel
                    </span>
                </div>

                <!-- Metrik Akurasi -->
                <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
                    <div class="bg-white p-5 rounded-2xl border border-slate-200 shadow-sm">
                        <p class="text-xs font-semibold uppercase tracking-wider text-slate-400">Accuracy (Akurasi)</p>
                        <p id="metric-accuracy" class="text-3xl font-bold text-ipusnas-600 mt-2">0%</p>
                        <p class="text-xs text-slate-500 mt-1">Ketepatan prediksi keseluruhan</p>
                    </div>
                    <div class="bg-white p-5 rounded-2xl border border-slate-200 shadow-sm">
                        <p class="text-xs font-semibold uppercase tracking-wider text-slate-400">Macro Precision</p>
                        <p id="metric-precision" class="text-3xl font-bold text-emerald-600 mt-2">0%</p>
                        <p class="text-xs text-slate-500 mt-1">Ketepatan prediksi per kelas</p>
                    </div>
                    <div class="bg-white p-5 rounded-2xl border border-slate-200 shadow-sm">
                        <p class="text-xs font-semibold uppercase tracking-wider text-slate-400">Macro Recall</p>
                        <p id="metric-recall" class="text-3xl font-bold text-amber-600 mt-2">0%</p>
                        <p class="text-xs text-slate-500 mt-1">Sensitivitas deteksi kelas</p>
                    </div>
                    <div class="bg-white p-5 rounded-2xl border border-slate-200 shadow-sm">
                        <p class="text-xs font-semibold uppercase tracking-wider text-slate-400">Macro F1-Score</p>
                        <p id="metric-f1" class="text-3xl font-bold text-indigo-600 mt-2">0%</p>
                        <p class="text-xs text-slate-500 mt-1">Harmonik Precision & Recall</p>
                    </div>
                </div>

                <!-- Confusion Matrix & Kamus Slang/Emoji -->
                <div class="grid grid-cols-1 lg:grid-cols-2 gap-6">
                    <div class="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm">
                        <h3 class="text-base font-bold text-slate-800 mb-1">Confusion Matrix (3x3)</h3>
                        <p class="text-xs text-slate-500 mb-4">Perbandingan label aktual vs hasil pelabelan Naive Bayes</p>
                        <div class="overflow-x-auto">
                            <table class="w-full text-center border-collapse text-sm">
                                <thead>
                                    <tr class="bg-slate-50 text-slate-600 text-xs uppercase border-b border-slate-200">
                                        <th class="p-3 text-left">Aktual \ Prediksi</th>
                                        <th class="p-3 text-emerald-700">Pred. Positif</th>
                                        <th class="p-3 text-rose-700">Pred. Negatif</th>
                                        <th class="p-3 text-amber-700">Pred. Netral</th>
                                    </tr>
                                </thead>
                                <tbody id="confusion-matrix-body" class="divide-y divide-slate-100"></tbody>
                            </table>
                        </div>
                    </div>

                    <!-- Kamus Translasi Emoji & Slang -->
                    <div class="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm">
                        <h3 class="text-base font-bold text-slate-800 mb-1">Kamus Penerjemah Emoji & Slang Aktif</h3>
                        <p class="text-xs text-slate-500 mb-4">Contoh pemetaan otomatis yang digunakan saat tahap Cleaning Data</p>
                        <div class="grid grid-cols-2 gap-3 text-xs max-h-60 overflow-y-auto pr-1" id="dictionary-preview-list"></div>
                    </div>
                </div>
            </section>

        </main>
    </div>

    <!-- ===================================================================== -->
    <!-- LOGIKA JAVASCRIPT: RAW IMPORT -> CLEANING (BLANK/SLANG/EMOJI) -> NB   -->
    <!-- ===================================================================== -->
    <script>
        // 1. Kamus Translasi Emoji ke Kata Bermakna Sentimen
        const EMOJI_DICTIONARY = {
            '😍': 'suka kagum bagus',
            '🥰': 'suka sayang bagus',
            '😊': 'senang puas bagus',
            '😄': 'senang gembira bagus',
            '😁': 'senang bagus',
            '👍': 'bagus mantap setuju',
            '👍🏻': 'bagus mantap setuju',
            '👏': 'bagus apresiasi mantap',
            '❤️': 'suka cinta bagus',
            '❤': 'suka cinta bagus',
            '💖': 'suka bagus',
            '🔥': 'keren mantap luar biasa',
            '⭐': 'bagus bintang',
            '🌟': 'bagus terbaik',
            '🙌': 'senang mantap',
            '👌': 'oke bagus baik',
            '💯': 'sempurna bagus',
            '😡': 'marah kesal kecewa',
            '🤬': 'marah benci buruk',
            '😭': 'sedih kecewa parah',
            '😢': 'sedih kecewa',
            '😞': 'kecewa buruk',
            '😔': 'kecewa sedih',
            '😒': 'kesal buruk',
            '😤': 'kesal marah',
            '👎': 'buruk jelek kecewa',
            '👎🏻': 'buruk jelek kecewa',
            '💔': 'kecewa sakit buruk',
            '💩': 'buruk sampah jelek',
            '🤮': 'buruk jijik jelek',
            '😫': 'lelah susah sulit',
            '😩': 'susah lelah',
            '🤯': 'pusing error rusak',
            '😐': 'biasa standar netral',
            '😑': 'biasa datar',
            '🤔': 'bertanya ragu pikir',
            '🙂': 'cukup baik biasa'
        };

        // 2. Kamus Normalisasi Kata Slang / Tidak Baku / Singkatan
        const SLANG_DICTIONARY = {
            'gk': 'tidak', 'gak': 'tidak', 'nggak': 'tidak', 'ga': 'tidak', 'g': 'tidak', 'tdk': 'tidak', 'kagak': 'tidak',
            'bgt': 'banget', 'bgtt': 'banget', 'bngt': 'banget',
            'bgus': 'bagus', 'bgs': 'bagus',
            'mantul': 'mantap betul', 'mantap': 'mantap bagus', 'gokil': 'keren bagus', 'keren': 'keren bagus',
            'lemot': 'lambat', 'lelet': 'lambat', 'ngelag': 'lambat macet', 'lag': 'lambat macet',
            'eror': 'error rusak', 'error': 'error rusak', 'bug': 'error rusak', 'ngebug': 'error rusak',
            'fc': 'keluar sendiri error', 'forceclose': 'keluar sendiri error',
            'susah': 'sulit', 'ribet': 'sulit rumit',
            'antri': 'antre', 'ngantri': 'antre',
            'pinjem': 'pinjam', 'minjem': 'pinjam',
            'donlot': 'unduh', 'download': 'unduh', 'unduh': 'unduh',
            'apk': 'aplikasi', 'app': 'aplikasi', 'apps': 'aplikasi',
            'bosen': 'bosan', 'kecewa': 'kecewa buruk', 'zonk': 'buruk kecewa', 'parah': 'buruk parah',
            'sy': 'saya', 'aq': 'saya', 'gw': 'saya', 'gue': 'saya',
            'yg': 'yang', 'dg': 'dengan', 'dgn': 'dengan', 'utk': 'untuk', 'buat': 'untuk',
            'klo': 'kalau', 'kalo': 'kalau', 'krn': 'karena', 'tp': 'tetapi', 'tapi': 'tetapi',
            'sdh': 'sudah', 'udh': 'sudah', 'udah': 'sudah', 'blm': 'belum', 'blum': 'belum',
            'bnyk': 'banyak', 'byk': 'banyak', 'bbrp': 'beberapa',
            'liat': 'lihat', 'pake': 'pakai', 'make': 'pakai', 'mulu': 'terus', 'doang': 'saja', 'aja': 'saja',
            'skrg': 'sekarang', 'skg': 'sekarang', 'bener': 'benar', 'beneran': 'benar'
        };

        // 3. Stopwords Bahasa Indonesia
        const STOPWORDS = new Set([
            'yang', 'di', 'ke', 'dari', 'dan', 'ini', 'itu', 'untuk', 'dengan', 'pada',
            'adalah', 'saya', 'aku', 'kamu', 'dia', 'kami', 'kita', 'mereka', 'ada',
            'juga', 'sudah', 'akan', 'bisa', 'saat', 'oleh', 'sebagai', 'karena', 'jika',
            'atau', 'tetapi', 'namun', 'masih', 'sangat', 'sekali', 'nya', 'sih', 'saja', 'terus', 'banget'
        ]);

        // 4. Data Latih Dasar (Corpus Ulasan iPusnas)
        const BASE_TRAINING_CORPUS = [
            { text: "Aplikasi iPusnas sangat bagus dan bermanfaat untuk membaca buku gratis suka puas", label: "positif" },
            { text: "Koleksi buku lengkap mudah dipinjam dan sangat membantu mahasiswa mantap", label: "positif" },
            { text: "Mantap betul perpustakaan digital resmi terbaik gratis tanpa biaya keren", label: "positif" },
            { text: "Suka membaca novel dan buku pelajaran di aplikasi ini lancar senang", label: "positif" },
            { text: "Tampilan baru lebih ringan dan nyaman dipakai membaca buku setiap hari bagus", label: "positif" },
            { text: "Aplikasi sering error rusak dan keluar sendiri saat buka buku marah kecewa", label: "negatif" },
            { text: "Sulit login server lambat macet dan gagal mengunduh buku buruk", label: "negatif" },
            { text: "Antrean terlalu lama dan sering macet error rusak parah kecewa", label: "negatif" },
            { text: "Gagal membuka epub padahal koneksi internet lancar sangat buruk sedih", label: "negatif" },
            { text: "Aplikasi perpustakaan digital milik perpusnas untuk meminjam buku biasa", label: "netral" },
            { text: "Durasi peminjaman buku selama lima hari standar aplikasi baca cukup", label: "netral" },
            { text: "Tersedia berbagai kategori buku fiksi dan nonfiksi di katalog lihat", label: "netral" }
        ];

        // 5. Data Mentah Awal (Sengaja mengandung baris kosong/blank, slang, dan emoji)
        const INITIAL_RAW_REVIEWS = [
            { nama: "Rina Wulandari", ulasan: "Apk nya mantul bgt 😍 pinjem buku gratis ga pake ribet 👍", label: "positif" },
            { nama: "Anonim", ulasan: "   ", label: null }, // Baris kosong/blank untuk diuji saat cleaning
            { nama: "Dimas Pratama", ulasan: "Sering eror & fc pas lagi seru baca novel 😡 tolong diperbaiki bug-nya", label: "negatif" },
            { nama: "Siti Nurhaliza", ulasan: "Sangat bermanfaat buat pelajar yg mau baca buku tanpa beli ❤️😊", label: "positif" },
            { nama: "User_Kosong", ulasan: "", label: null }, // Baris blank
            { nama: "Budi Santoso", ulasan: "Apk perpustakaan digital dari Perpusnas dgn masa pinjam 5 hari 🙂", label: "netral" },
            { nama: "Anisa Rahma", ulasan: "Server lemot bgt dan gagal donlot buku mulu padahal sinyal bgs 😭👎", label: "negatif" },
            { nama: "Fajar Nugroho", ulasan: "Keren bgt fiturnya mudah dipake dan bnyk buku baru yg bgs 🔥", label: "positif" },
            { nama: "Dewi Lestari", ulasan: "Baru install apk perpusnas buat liat katalog buku 🤔", label: "netral" },
            { nama: "Hendra Wijaya", ulasan: "Susah login stlh update, sering ngelag di halaman awal 😤", label: "negatif" }
        ];

        // State Aplikasi
        let rawHeaders = ['Pengguna', 'Ulasan']; // Menyimpan header asli sesuai file Excel/CSV
        let rawDataset = [];       // Menyimpan data mentah hasil import beserta kolom aslinya
        let currentDataset = [];   // Menyimpan data yang ditampilkan di tabel
        let pipelineStage = 'RAW'; // 'RAW' | 'CLEANED' | 'LABELED'
        let removedBlankCount = 0;
        let translatedEmojiCount = 0;
        let normalizedSlangCount = 0;

        let pieChartInstance = null;
        let barChartInstance = null;

        // =========================================================================
        // FUNGSI CLEANING & TRANSLASI EMOJI + SLANG
        // =========================================================================
        function cleanAndTranslateText(rawText) {
            let text = String(rawText || '');
            let emojiHits = 0;
            let slangHits = 0;

            // 1. Translasi Emoji ke kata bermakna sentimen
            for (const [emoji, meaning] of Object.entries(EMOJI_DICTIONARY)) {
                if (text.includes(emoji)) {
                    const count = text.split(emoji).length - 1;
                    emojiHits += count;
                    text = text.split(emoji).join(` ${meaning} `);
                }
            }

            // 2. Case folding (huruf kecil) & hapus simbol/angka/tanda baca
            text = text.toLowerCase().replace(/[^a-z\s]/g, ' ');

            // 3. Tokenizing & Normalisasi Kata Slang + Stopword Removal
            const rawTokens = text.split(/\s+/).filter(Boolean);
            const cleanTokens = [];

            rawTokens.forEach(token => {
                let normalized = token;
                if (Object.prototype.hasOwnProperty.call(SLANG_DICTIONARY, token)) {
                    normalized = SLANG_DICTIONARY[token];
                    slangHits++;
                }

                // Pecah jika hasil normalisasi terdiri dari lebih dari 1 kata (misal: "mantap betul")
                normalized.split(/\s+/).forEach(subToken => {
                    if (subToken.length > 1 && !STOPWORDS.has(subToken)) {
                        cleanTokens.push(subToken);
                    }
                });
            });

            return {
                cleanedText: cleanTokens.join(' '),
                tokens: cleanTokens,
                emojiHits,
                slangHits
            };
        }

        // =========================================================================
        // ALGORITMA MULTINOMIAL NAIVE BAYES
        // =========================================================================
        const nbClassifier = {
            classes: ['positif', 'negatif', 'netral'],
            priors: {},
            wordCounts: {},
            totalWordsPerClass: {},
            vocabulary: new Set(),

            train(trainingCorpus) {
                const docCounts = { positif: 0, negatif: 0, netral: 0 };
                this.wordCounts = { positif: {}, negatif: {}, netral: {} };
                this.totalWordsPerClass = { positif: 0, negatif: 0, netral: 0 };
                this.vocabulary = new Set();

                let totalDocs = 0;

                trainingCorpus.forEach(doc => {
                    const cls = doc.label;
                    if (!this.classes.includes(cls)) return;

                    docCounts[cls]++;
                    totalDocs++;

                    const { tokens } = cleanAndTranslateText(doc.text);
                    tokens.forEach(token => {
                        this.vocabulary.add(token);
                        this.wordCounts[cls][token] = (this.wordCounts[cls][token] || 0) + 1;
                        this.totalWordsPerClass[cls]++;
                    });
                });

                this.classes.forEach(cls => {
                    this.priors[cls] = (docCounts[cls] + 1) / (totalDocs + this.classes.length);
                });
            },

            predictFromCleanTokens(tokens) {
                if (this.vocabulary.size === 0) {
                    this.train(BASE_TRAINING_CORPUS);
                }

                const vocabSize = Math.max(this.vocabulary.size, 1);
                const logScores = {};

                this.classes.forEach(cls => {
                    let logProb = Math.log(this.priors[cls] || (1 / 3));
                    const denominator = this.totalWordsPerClass[cls] + vocabSize;

                    tokens.forEach(token => {
                        const freq = this.wordCounts[cls][token] || 0;
                        const likelihood = (freq + 1) / denominator;
                        logProb += Math.log(likelihood);
                    });

                    logScores[cls] = logProb;
                });

                // Konversi log-likelihood ke persentase Softmax
                const maxLog = Math.max(...Object.values(logScores));
                const expScores = {};
                let sumExp = 0;

                this.classes.forEach(cls => {
                    expScores[cls] = Math.exp(logScores[cls] - maxLog);
                    sumExp += expScores[cls];
                });

                const probabilities = {};
                this.classes.forEach(cls => {
                    probabilities[cls] = Number(((expScores[cls] / sumExp) * 100).toFixed(1));
                });

                const sorted = Object.entries(probabilities).sort((a, b) => b[1] - a[1]);
                const bestClass = sorted[0][0];

                return {
                    sentiment: bestClass,
                    confidence: probabilities[bestClass],
                    probabilities
                };
            }
        };

        // Fungsi Notifikasi Toast
        function showToast(message, type = 'success') {
            const container = document.getElementById('toast-container');
            const toast = document.createElement('div');
            const bg = type === 'success' ? 'bg-emerald-600' : (type === 'warning' ? 'bg-amber-600' : 'bg-rose-600');
            toast.className = `${bg} text-white px-5 py-3 rounded-xl shadow-lg text-sm font-medium flex items-center gap-2 transition-all duration-300`;
            toast.innerHTML = `<i class="fa-solid ${type === 'success' ? 'fa-circle-check' : 'fa-circle-info'}"></i><span>${message}</span>`;
            container.appendChild(toast);
            setTimeout(() => {
                toast.style.opacity = '0';
                setTimeout(() => toast.remove(), 300);
            }, 3500);
        }

        // =========================================================================
        // TAHAP 1: IMPORT DATA MENTAH (TAMPILKAN APA ADANYA SESUAI KOLOM EXCEL)
        // =========================================================================
        function loadRawDataset(rows, customHeaders = null) {
            rawHeaders = customHeaders && customHeaders.length > 0 ? customHeaders : ['Pengguna', 'Ulasan'];

            rawDataset = rows.map((r, idx) => {
                // Jika r sudah membawa rawCells (dari file Excel/CSV), gunakan persis seperti aslinya
                const cells = Array.isArray(r.rawCells)
                    ? r.rawCells
                    : [r.nama || `Pengguna #${idx + 1}`, r.ulasan !== undefined ? String(r.ulasan) : ''];

                return {
                    id: idx + 1,
                    rawCells: cells,
                    nama: r.nama || `Pengguna #${idx + 1}`,
                    ulasanMentah: r.ulasan !== undefined && r.ulasan !== null ? String(r.ulasan) : '',
                    ulasanBersih: null,
                    tokens: [],
                    sentiment: null,
                    confidence: null,
                    actualLabel: r.label || null,
                    isBlank: String(r.ulasan || '').trim() === ''
                };
            });

            currentDataset = [...rawDataset];
            pipelineStage = 'RAW';
            removedBlankCount = 0;
            translatedEmojiCount = 0;
            normalizedSlangCount = 0;

            updatePipelineUIState();
            renderAllTablesAndCharts();
        }

        // =========================================================================
        // TAHAP 2: CLEANING DATA (HAPUS BLANK, ARTIKAN EMOJI & KATA SLANG)
        // =========================================================================
        function runDataCleaning() {
            if (rawDataset.length === 0) {
                showToast('Tidak ada data mentah untuk dibersihkan.', 'error');
                return;
            }

            let blankRemoved = 0;
            let totalEmojiTranslated = 0;
            let totalSlangNormalized = 0;
            const cleanedList = [];

            rawDataset.forEach(item => {
                // 1. Cek data kosong / blank
                if (item.ulasanMentah.trim() === '') {
                    blankRemoved++;
                    return;
                }

                // 2. Jalankan cleaning (translasi emoji + normalisasi slang + hapus stopwords)
                const res = cleanAndTranslateText(item.ulasanMentah);

                // Jika setelah dibersihkan tidak menyisakan kata bermakna, anggap blank/noise
                if (res.cleanedText.trim() === '') {
                    blankRemoved++;
                    return;
                }

                totalEmojiTranslated += res.emojiHits;
                totalSlangNormalized += res.slangHits;

                cleanedList.push({
                    ...item,
                    ulasanBersih: res.cleanedText,
                    tokens: res.tokens,
                    sentiment: null, // Belum dilabeli sebelum Tahap 3
                    confidence: null,
                    isBlank: false
                });
            });

            currentDataset = cleanedList;
            removedBlankCount = blankRemoved;
            translatedEmojiCount = totalEmojiTranslated;
            normalizedSlangCount = totalSlangNormalized;
            pipelineStage = 'CLEANED';

            // Tampilkan ringkasan hasil cleaning
            const summaryBox = document.getElementById('cleaning-summary-box');
            const summaryText = document.getElementById('cleaning-summary-text');
            summaryBox.classList.remove('hidden');
            summaryText.innerHTML = `Dihapus <b>${blankRemoved} data kosong/blank</b>, diterjemahkan <b>${totalEmojiTranslated} emoji</b>, dan dibakukan <b>${totalSlangNormalized} kata slang</b>. Data siap dilabeli!`;

            updatePipelineUIState();
            renderAllTablesAndCharts();
            showToast(`Cleaning selesai! ${blankRemoved} baris kosong dihapus, ${totalEmojiTranslated} emoji & ${totalSlangNormalized} kata slang diartikan.`);
        }

        // =========================================================================
        // TAHAP 3: PELABELAN NAIVE BAYES (SETELAH DATA BERSIH)
        // =========================================================================
        function runNaiveBayesLabeling() {
            if (pipelineStage === 'RAW') {
                showToast('Harap jalankan Cleaning Data (Tahap 2) terlebih dahulu!', 'warning');
                return;
            }

            // Latih model Naive Bayes menggunakan korpus + data berlabel yang sudah bersih
            const extraTraining = currentDataset
                .filter(d => ['positif', 'negatif', 'netral'].includes(d.actualLabel))
                .map(d => ({ text: d.ulasanBersih, label: d.actualLabel }));

            nbClassifier.train([...BASE_TRAINING_CORPUS, ...extraTraining]);

            // Lakukan pelabelan pada data bersih
            currentDataset = currentDataset.map(item => {
                const pred = nbClassifier.predictFromCleanTokens(item.tokens);
                return {
                    ...item,
                    sentiment: pred.sentiment,
                    confidence: pred.confidence
                };
            });

            pipelineStage = 'LABELED';
            document.getElementById('cleaning-summary-box').classList.add('hidden');

            updatePipelineUIState();
            renderAllTablesAndCharts();
            showToast(`Pelabelan Naive Bayes selesai untuk ${currentDataset.length} ulasan bersih!`);
        }

        // Perbarui tampilan tombol & status stepper
        function updatePipelineUIState() {
            const btnClean = document.getElementById('btn-run-cleaning');
            const btnLabel = document.getElementById('btn-run-labeling');
            const step1 = document.getElementById('step-card-1');
            const step2 = document.getElementById('step-card-2');
            const step3 = document.getElementById('step-card-3');
            const pill = document.getElementById('pipeline-status-pill');
            const desc = document.getElementById('table-stage-desc');
            const dashAlert = document.getElementById('dashboard-unlabeled-alert');

            step1.className = 'bg-white p-5 rounded-2xl border-2 border-slate-200 shadow-sm relative';
            step2.className = 'bg-white p-5 rounded-2xl border-2 border-slate-200 shadow-sm relative';
            step3.className = 'bg-white p-5 rounded-2xl border-2 border-slate-200 shadow-sm relative';

            if (pipelineStage === 'RAW') {
                step1.classList.replace('border-slate-200', 'border-ipusnas-500');
                step2.classList.replace('border-slate-200', 'border-amber-400');

                btnClean.disabled = false;
                btnClean.className = 'w-full py-2 px-3 bg-amber-500 hover:bg-amber-600 text-white text-xs font-semibold rounded-xl shadow-sm transition';

                btnLabel.disabled = true;
                btnLabel.className = 'w-full py-2 px-3 bg-slate-200 text-slate-400 cursor-not-allowed text-xs font-semibold rounded-xl transition';

                pill.className = 'px-3 py-1 rounded-full text-xs font-bold bg-slate-200 text-slate-700';
                pill.textContent = 'STATUS: 1. DATA MENTAH (BELUM CLEANING)';
                desc.textContent = 'Menampilkan data mentah asli hasil import (termasuk baris blank, kata tidak baku, dan emoji).';
                dashAlert.classList.remove('hidden');
            } else if (pipelineStage === 'CLEANED') {
                step2.classList.replace('border-slate-200', 'border-amber-500');
                step3.classList.replace('border-slate-200', 'border-emerald-500');

                btnLabel.disabled = false;
                btnLabel.className = 'w-full py-2 px-3 bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold rounded-xl shadow-sm transition';

                pill.className = 'px-3 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800';
                pill.textContent = 'STATUS: 2. DATA BERSIH (SIAP PELABELAN)';
                desc.textContent = 'Data kosong sudah dihapus, emoji dan kata slang sudah diartikan. Klik "Mulai Pelabelan Naive Bayes".';
                dashAlert.classList.remove('hidden');
            } else if (pipelineStage === 'LABELED') {
                step3.classList.replace('border-slate-200', 'border-emerald-500');

                btnLabel.disabled = false;
                btnLabel.className = 'w-full py-2 px-3 bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold rounded-xl shadow-sm transition';

                pill.className = 'px-3 py-1 rounded-full text-xs font-bold bg-emerald-100 text-emerald-800';
                pill.textContent = 'STATUS: 3. SUDAH DILABELI (NAIVE BAYES)';
                desc.textContent = 'Seluruh data bersih telah diklasifikasikan ke dalam label Positif, Negatif, atau Netral.';
                dashAlert.classList.add('hidden');
            }
        }

        // Render Tabel Utama, Dashboard & Grafik
        function renderAllTablesAndCharts() {
            document.getElementById('dataset-count').textContent = currentDataset.length;

            // 1. Render Header & Isi Tabel Utama di Tab 1 (Dinamis sesuai kolom asli Excel/CSV)
            const fullHead = document.getElementById('full-dataset-head');
            const fullBody = document.getElementById('full-dataset-body');

            let headHtml = `<tr><th class="py-3 px-4 w-12">No</th>`;
            rawHeaders.forEach(h => {
                headHtml += `<th class="py-3 px-4 whitespace-nowrap">${escapeHtml(h)}</th>`;
            });
            if (pipelineStage !== 'RAW') {
                headHtml += `<th class="py-3 px-4 bg-indigo-50/70 text-indigo-700 whitespace-nowrap">Hasil Cleaning (Emoji & Slang)</th>`;
            }
            if (pipelineStage === 'LABELED') {
                headHtml += `<th class="py-3 px-4 bg-emerald-50/70 text-emerald-700 whitespace-nowrap">Label Sentimen (NB)</th>`;
                headHtml += `<th class="py-3 px-4 bg-emerald-50/70 text-emerald-700 whitespace-nowrap">Confidence</th>`;
            }
            headHtml += `</tr>`;
            fullHead.innerHTML = headHtml;

            fullBody.innerHTML = currentDataset.map((item, idx) => {
                const isBlankRow = item.isBlank;
                const rowClass = isBlankRow ? 'bg-rose-50/60' : 'hover:bg-slate-50';

                let rowHtml = `<tr class="${rowClass}"><td class="py-3 px-4 text-slate-400 text-xs">${idx + 1}</td>`;

                // Tampilkan setiap kolom asli persis seperti di Excel/CSV
                rawHeaders.forEach((_, colIdx) => {
                    const cellVal = item.rawCells[colIdx] !== undefined ? String(item.rawCells[colIdx]) : '';
                    if (cellVal.trim() === '') {
                        rowHtml += `<td class="py-3 px-4"><span class="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-rose-100 text-rose-700 text-xs font-semibold"><i class="fa-solid fa-ban"></i> [KOSONG]</span></td>`;
                    } else {
                        rowHtml += `<td class="py-3 px-4 max-w-xs text-slate-700">${escapeHtml(cellVal)}</td>`;
                    }
                });

                // Tambahkan kolom Hasil Cleaning jika sudah masuk Tahap 2 atau Tahap 3
                if (pipelineStage !== 'RAW') {
                    rowHtml += `<td class="py-3 px-4 max-w-xs bg-indigo-50/20"><span class="text-xs font-mono text-indigo-700 bg-indigo-50 px-2 py-1 rounded inline-block">${escapeHtml(item.ulasanBersih || '')}</span></td>`;
                }

                // Tambahkan kolom Label & Confidence jika sudah masuk Tahap 3
                if (pipelineStage === 'LABELED') {
                    const badge = {
                        positif: 'bg-emerald-100 text-emerald-700 border-emerald-200',
                        negatif: 'bg-rose-100 text-rose-700 border-rose-200',
                        netral: 'bg-amber-100 text-amber-700 border-amber-200'
                    }[item.sentiment] || 'bg-slate-100 text-slate-600';

                    rowHtml += `<td class="py-3 px-4 bg-emerald-50/20"><span class="px-2.5 py-1 rounded-full text-xs font-bold uppercase border ${badge}">${item.sentiment}</span></td>`;
                    rowHtml += `<td class="py-3 px-4 bg-emerald-50/20 font-mono text-xs font-semibold text-slate-700">${item.confidence}%</td>`;
                }

                rowHtml += `</tr>`;
                return rowHtml;
            }).join('');

            // 2. Hitung Statistik Dashboard (Hanya menghitung data yang sudah dilabeli)
            const labeledItems = currentDataset.filter(d => d.sentiment !== null);
            const totalLabeled = labeledItems.length;
            const positif = labeledItems.filter(r => r.sentiment === 'positif').length;
            const negatif = labeledItems.filter(r => r.sentiment === 'negatif').length;
            const netral = labeledItems.filter(r => r.sentiment === 'netral').length;

            document.getElementById('stat-total').textContent = pipelineStage === 'RAW' ? 0 : currentDataset.length;
            document.getElementById('stat-blank-removed').textContent = `${removedBlankCount} baris kosong/blank dihapus`;

            document.getElementById('stat-positif').textContent = positif;
            document.getElementById('stat-negatif').textContent = negatif;
            document.getElementById('stat-netral').textContent = netral;

            document.getElementById('stat-positif-pct').textContent = totalLabeled ? `${((positif/totalLabeled)*100).toFixed(1)}% dari data bersih` : '0%';
            document.getElementById('stat-negatif-pct').textContent = totalLabeled ? `${((negatif/totalLabeled)*100).toFixed(1)}% dari data bersih` : '0%';
            document.getElementById('stat-netral-pct').textContent = totalLabeled ? `${((netral/totalLabeled)*100).toFixed(1)}% dari data bersih` : '0%';

            // 3. Tabel Sampel di Dashboard
            const dashBody = document.getElementById('dashboard-table-body');
            if (labeledItems.length === 0) {
                dashBody.innerHTML = `<tr><td colspan="6" class="py-8 text-center text-slate-400 text-sm">Belum ada data yang dilabeli. Jalankan Tahap 2 (Cleaning) dan Tahap 3 (Pelabelan Naive Bayes).</td></tr>`;
            } else {
                dashBody.innerHTML = labeledItems.slice(0, 6).map((item, idx) => {
                    const badge = {
                        positif: 'bg-emerald-100 text-emerald-700 border-emerald-200',
                        negatif: 'bg-rose-100 text-rose-700 border-rose-200',
                        netral: 'bg-amber-100 text-amber-700 border-amber-200'
                    }[item.sentiment];
                    return `
                        <tr class="hover:bg-slate-50">
                            <td class="py-3 px-4 text-slate-400 text-xs">${idx + 1}</td>
                            <td class="py-3 px-4 font-medium text-slate-800">${escapeHtml(item.nama)}</td>
                            <td class="py-3 px-4 max-w-xs truncate text-slate-600">${escapeHtml(item.ulasanMentah)}</td>
                            <td class="py-3 px-4 max-w-xs truncate text-xs font-mono text-indigo-700">${escapeHtml(item.ulasanBersih)}</td>
                            <td class="py-3 px-4"><span class="px-2.5 py-1 rounded-full text-xs font-bold uppercase border ${badge}">${item.sentiment}</span></td>
                            <td class="py-3 px-4 font-mono text-xs font-semibold text-slate-700">${item.confidence}%</td>
                        </tr>
                    `;
                }).join('');
            }

            updateCharts(positif, negatif, netral);
        }

        // Perbarui Grafik
        function updateCharts(pos, neg, net) {
            const pieCtx = document.getElementById('sentimentPieChart').getContext('2d');
            if (pieChartInstance) pieChartInstance.destroy();
            pieChartInstance = new Chart(pieCtx, {
                type: 'doughnut',
                data: {
                    labels: ['Positif', 'Negatif', 'Netral'],
                    datasets: [{
                        data: [pos, neg, net],
                        backgroundColor: ['#10b981', '#f43f5e', '#f59e0b'],
                        borderWidth: 0
                    }]
                },
                options: {
                    responsive: true,
                    maintainAspectRatio: false,
                    plugins: { legend: { position: 'bottom' } }
                }
            });

            const cleanedItems = currentDataset.filter(d => d.ulasanBersih);
            const allCleanedText = cleanedItems.map(r => r.ulasanBersih).join(' ');
            const words = allCleanedText.split(/\s+/).filter(w => w.length > 2);
            const freq = {};
            words.forEach(w => freq[w] = (freq[w] || 0) + 1);
            const sortedWords = Object.entries(freq).sort((a,b) => b[1] - a[1]).slice(0, 8);

            const barCtx = document.getElementById('keywordsBarChart').getContext('2d');
            if (barChartInstance) barChartInstance.destroy();
            barChartInstance = new Chart(barCtx, {
                type: 'bar',
                data: {
                    labels: sortedWords.map(w => w[0]),
                    datasets: [{
                        label: 'Frekuensi Kata Bersih',
                        data: sortedWords.map(w => w[1]),
                        backgroundColor: '#2563eb',
                        borderRadius: 8
                    }]
                },
                options: {
                    responsive: true,
                    maintainAspectRatio: false,
                    plugins: { legend: { display: false } },
                    scales: { y: { beginAtZero: true, ticks: { precision: 0 } } }
                }
            });
        }

        // Handler Upload Excel (Memuat sebagai Data Mentah terlebih dahulu)
        function processExcelFile(file) {
            if (!file) return;

            const fileBadge = document.getElementById('selected-file-badge');
            if (fileBadge) {
                fileBadge.textContent = `${file.name} (${(file.size / 1024).toFixed(1)} KB)`;
                fileBadge.classList.remove('hidden');
            }

            const reader = new FileReader();
            reader.onload = function(e) {
                try {
                    const data = new Uint8Array(e.target.result);
                    const workbook = XLSX.read(data, { type: 'array', cellDates: true });
                    const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
                    // raw: false menjaga format teks/tanggal persis seperti yang ditampilkan di Excel
                    const rawMatrix = XLSX.utils.sheet_to_json(firstSheet, { header: 1, defval: "", raw: false });

                    if (rawMatrix.length === 0) {
                        showToast('File Excel kosong!', 'error');
                        return;
                    }

                    const firstRowLower = rawMatrix[0].map(c => String(c).toLowerCase().trim());
                    const hasHeader = firstRowLower.some(c =>
                        ['ulasan', 'review', 'komentar', 'teks', 'text', 'content', 'nama', 'user', 'username', 'rating', 'score', 'tanggal', 'date', 'at', 'label', 'sentimen'].some(k => c.includes(k))
                    );

                    let ulasanIdx = -1;
                    let namaIdx = -1;
                    let labelIdx = -1;
                    let dateIdx = -1;
                    let startIndex = 0;
                    let detectedHeaders = [];

                    if (hasHeader) {
                        startIndex = 1;
                        detectedHeaders = rawMatrix[0].map((c, i) => String(c).trim() || `Kolom ${i + 1}`);
                        namaIdx = firstRowLower.findIndex(c => ['nama', 'user', 'username', 'pengguna', 'author', 'userName'].some(k => c === k || c.includes(k)));
                        // Prioritaskan kecocokan persis (exact match) untuk kolom ulasan/text agar tidak tertukar dengan ID
                        ulasanIdx = firstRowLower.findIndex(c => ['ulasan', 'review', 'komentar', 'teks', 'text', 'content'].includes(c));
                        if (ulasanIdx === -1) {
                            ulasanIdx = firstRowLower.findIndex(c => ['ulasan', 'review', 'komentar', 'teks', 'text', 'content'].some(k => c.includes(k)));
                        }
                        labelIdx = firstRowLower.findIndex(c => c.includes('label') || c.includes('sentimen') || c.includes('kelas'));
                        dateIdx = firstRowLower.findIndex(c => ['date', 'tanggal', 'at', 'waktu', 'created_at', 'reviewCreatedVersion'].some(k => c === k || c.includes('date') || c.includes('tanggal')));
                    } else {
                        detectedHeaders = rawMatrix[0].map((_, i) => `Kolom ${i + 1}`);
                    }

                    if (ulasanIdx === -1) {
                        // Hitung rata-rata panjang teks dari 10 baris pertama agar akurat memilih kolom ulasan
                        const sampleRows = rawMatrix.slice(startIndex, startIndex + 10).filter(r => r.some(c => String(c).trim() !== ''));
                        let bestAvgLen = -1;
                        detectedHeaders.forEach((_, idx) => {
                            if (idx === dateIdx || idx === namaIdx || idx === labelIdx) return;
                            const totalLen = sampleRows.reduce((sum, r) => sum + String(r[idx] ?? '').trim().length, 0);
                            const avgLen = sampleRows.length ? totalLen / sampleRows.length : 0;
                            if (avgLen > bestAvgLen) {
                                bestAvgLen = avgLen;
                                ulasanIdx = idx;
                            }
                        });
                        if (ulasanIdx === -1) ulasanIdx = 0;
                        if (namaIdx === -1 && detectedHeaders.length > 1 && ulasanIdx !== 0) namaIdx = 0;
                    }

                    // Helper konversi jika masih ada angka serial tanggal Excel (misal 45782.329)
                    const formatExcelDateCell = (val, colIdx) => {
                        const str = val !== undefined && val !== null ? String(val).trim() : '';
                        if (colIdx === dateIdx && /^\d{5}(\.\d+)?$/.test(str)) {
                            const serial = parseFloat(str);
                            const utcDays = Math.floor(serial - 25569);
                            const dateObj = new Date(utcDays * 86400 * 1000);
                            const fracDay = serial - Math.floor(serial);
                            const totalSeconds = Math.round(fracDay * 86400);
                            const hrs = String(Math.floor(totalSeconds / 3600)).padStart(2, '0');
                            const mins = String(Math.floor((totalSeconds % 3600) / 60)).padStart(2, '0');
                            const secs = String(totalSeconds % 60).padStart(2, '0');
                            const yyyy = dateObj.getUTCFullYear();
                            const mm = String(dateObj.getUTCMonth() + 1).padStart(2, '0');
                            const dd = String(dateObj.getUTCDate()).padStart(2, '0');
                            return `${yyyy}-${mm}-${dd} ${hrs}:${mins}:${secs}`;
                        }
                        return str;
                    };

                    // Simpan SEMUA baris dan SEMUA kolom asli persis seperti di Excel/CSV
                    const importedRawRows = [];
                    for (let i = startIndex; i < rawMatrix.length; i++) {
                        const row = rawMatrix[i];
                        const namaUser = (namaIdx !== -1 && String(row[namaIdx] ?? '').trim())
                            ? String(row[namaIdx]).trim()
                            : `Pengguna #${i + 1 - startIndex}`;
                        const teksMentah = row[ulasanIdx] !== undefined ? String(row[ulasanIdx]) : '';
                        const rawLabel = labelIdx !== -1 ? String(row[labelIdx] ?? '').toLowerCase().trim() : '';
                        const validLabel = ['positif', 'negatif', 'netral'].includes(rawLabel) ? rawLabel : null;

                        // Pastikan panjang cell setiap baris sejajar dengan jumlah header & format tanggal rapi
                        const alignedCells = detectedHeaders.map((_, colIdx) =>
                            formatExcelDateCell(row[colIdx], colIdx)
                        );

                        importedRawRows.push({
                            rawCells: alignedCells,
                            nama: namaUser,
                            ulasan: teksMentah,
                            label: validLabel
                        });
                    }

                    loadRawDataset(importedRawRows, detectedHeaders);
                    showToast(`Berhasil mengimpor ${importedRawRows.length} baris (${detectedHeaders.length} kolom asli). Silakan lanjutkan ke Tahap 2 (Cleaning Data).`);
                } catch (err) {
                    console.error(err);
                    showToast('Gagal membaca file Excel.', 'error');
                }
            };
            reader.readAsArrayBuffer(file);
        }

        function handleExcelUpload(event) {
            processExcelFile(event.target.files[0]);
            event.target.value = '';
        }

        // Drag & Drop Setup
        const dropZone = document.getElementById('drop-zone');
        if (dropZone) {
            ['dragenter', 'dragover'].forEach(evt => {
                dropZone.addEventListener(evt, e => {
                    e.preventDefault();
                    dropZone.classList.add('border-ipusnas-500', 'bg-blue-50/50');
                });
            });
            ['dragleave', 'drop'].forEach(evt => {
                dropZone.addEventListener(evt, e => {
                    e.preventDefault();
                    dropZone.classList.remove('border-ipusnas-500', 'bg-blue-50/50');
                });
            });
            dropZone.addEventListener('drop', e => {
                if (e.dataTransfer.files[0]) processExcelFile(e.dataTransfer.files[0]);
            });
        }

        // Download Contoh Excel Mentah (Berisi baris kosong, slang, dan emoji)
        function downloadTemplateExcel() {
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
        }

        // Simulasi Uji Kalimat Tunggal (Tab 3)
        function setSampleText(txt) {
            document.getElementById('test-review-input').value = txt;
        }

        function runSinglePrediction() {
            const text = document.getElementById('test-review-input').value;
            if (!text.trim()) {
                showToast('Teks kosong/blank tidak dapat diproses. Masukkan kalimat ulasan.', 'error');
                return;
            }

            nbClassifier.train(BASE_TRAINING_CORPUS);
            const cleanRes = cleanAndTranslateText(text);
            const pred = nbClassifier.predictFromCleanTokens(cleanRes.tokens);

            const badgeColor = {
                positif: 'text-emerald-600 bg-emerald-50 border-emerald-200',
                negatif: 'text-rose-600 bg-rose-50 border-rose-200',
                netral: 'text-amber-600 bg-amber-50 border-amber-200'
            }[pred.sentiment];

            document.getElementById('prediction-result-card').innerHTML = `
                <div class="space-y-4">
                    <div class="flex items-center justify-between border-b border-slate-100 pb-3">
                        <span class="text-xs font-semibold uppercase tracking-wider text-slate-400">Hasil Pelabelan Akhir</span>
                        <span class="px-3 py-1 rounded-full text-xs font-bold uppercase border ${badgeColor}">
                            ${pred.sentiment} (${pred.confidence}%)
                        </span>
                    </div>
                    <div class="grid grid-cols-2 gap-2 text-xs">
                        <div class="p-2.5 bg-amber-50 border border-amber-100 rounded-xl text-amber-800">
                            <b>Emoji Diartikan:</b> ${cleanRes.emojiHits} emoji
                        </div>
                        <div class="p-2.5 bg-blue-50 border border-blue-100 rounded-xl text-blue-800">
                            <b>Slang Dibakukan:</b> ${cleanRes.slangHits} kata
                        </div>
                    </div>
                    <div>
                        <p class="text-xs text-slate-500 mb-1">Hasil Cleaning (Setelah Emoji & Slang Diartikan):</p>
                        <div class="p-3 bg-slate-50 rounded-xl text-xs font-mono text-indigo-700">
                            ${escapeHtml(cleanRes.cleanedText) || '(tidak ada kata kunci tersisa)'}
                        </div>
                    </div>
                    <div class="space-y-2">
                        <p class="text-xs font-semibold text-slate-600">Probabilitas Naive Bayes:</p>
                        <div>
                            <div class="flex justify-between text-xs mb-1"><span>Positif</span><span class="font-bold">${pred.probabilities.positif}%</span></div>
                            <div class="w-full bg-slate-100 h-2 rounded-full overflow-hidden"><div class="bg-emerald-500 h-full" style="width:${pred.probabilities.positif}%"></div></div>
                        </div>
                        <div>
                            <div class="flex justify-between text-xs mb-1"><span>Negatif</span><span class="font-bold">${pred.probabilities.negatif}%</span></div>
                            <div class="w-full bg-slate-100 h-2 rounded-full overflow-hidden"><div class="bg-rose-500 h-full" style="width:${pred.probabilities.negatif}%"></div></div>
                        </div>
                        <div>
                            <div class="flex justify-between text-xs mb-1"><span>Netral</span><span class="font-bold">${pred.probabilities.netral}%</span></div>
                            <div class="w-full bg-slate-100 h-2 rounded-full overflow-hidden"><div class="bg-amber-500 h-full" style="width:${pred.probabilities.netral}%"></div></div>
                        </div>
                    </div>
                </div>
            `;
        }

        // Update Halaman Evaluasi & Kamus (Tab 4)
        function updateEvaluationUI() {
            const classes = ['positif', 'negatif', 'netral'];
            nbClassifier.train(BASE_TRAINING_CORPUS);

            const labeledItems = currentDataset.filter(r => r.sentiment && classes.includes(r.actualLabel));
            const evalDataset = labeledItems.length > 0
                ? labeledItems.map(r => ({ actual: r.actualLabel, predicted: r.sentiment }))
                : BASE_TRAINING_CORPUS.map(c => {
                    const res = cleanAndTranslateText(c.text);
                    return { actual: c.label, predicted: nbClassifier.predictFromCleanTokens(res.tokens).sentiment };
                });

            document.getElementById('eval-sample-badge').textContent = `${evalDataset.length} Data Uji Berlabel`;

            const matrix = {
                positif: { positif: 0, negatif: 0, netral: 0 },
                negatif: { positif: 0, negatif: 0, netral: 0 },
                netral:  { positif: 0, negatif: 0, netral: 0 }
            };

            let correct = 0;
            evalDataset.forEach(item => {
                matrix[item.actual][item.predicted]++;
                if (item.actual === item.predicted) correct++;
            });

            const total = evalDataset.length || 1;
            const accuracy = ((correct / total) * 100).toFixed(1);

            let sumPrec = 0, sumRec = 0, sumF1 = 0;
            classes.forEach(cls => {
                const tp = matrix[cls][cls];
                const fp = classes.reduce((acc, r) => r !== cls ? acc + matrix[r][cls] : acc, 0);
                const fn = classes.reduce((acc, c) => c !== cls ? acc + matrix[cls][c] : acc, 0);
                const prec = (tp + fp) > 0 ? tp / (tp + fp) : 0;
                const rec = (tp + fn) > 0 ? tp / (tp + fn) : 0;
                const f1 = (prec + rec) > 0 ? (2 * prec * rec) / (prec + rec) : 0;
                sumPrec += prec; sumRec += rec; sumF1 += f1;
            });

            document.getElementById('metric-accuracy').textContent = `${accuracy}%`;
            document.getElementById('metric-precision').textContent = `${((sumPrec / 3) * 100).toFixed(1)}%`;
            document.getElementById('metric-recall').textContent = `${((sumRec / 3) * 100).toFixed(1)}%`;
            document.getElementById('metric-f1').textContent = `${((sumF1 / 3) * 100).toFixed(1)}%`;

            document.getElementById('confusion-matrix-body').innerHTML = classes.map(rowCls => `
                <tr class="hover:bg-slate-50">
                    <td class="p-3 text-left font-semibold capitalize text-slate-700">Aktual ${rowCls}</td>
                    <td class="p-3 font-bold ${rowCls === 'positif' ? 'bg-emerald-50 text-emerald-700' : 'text-slate-600'}">${matrix[rowCls].positif}</td>
                    <td class="p-3 font-bold ${rowCls === 'negatif' ? 'bg-rose-50 text-rose-700' : 'text-slate-600'}">${matrix[rowCls].negatif}</td>
                    <td class="p-3 font-bold ${rowCls === 'netral' ? 'bg-amber-50 text-amber-700' : 'text-slate-600'}">${matrix[rowCls].netral}</td>
                </tr>
            `).join('');

            // Tampilkan contoh kamus Emoji & Slang
            const dictPreview = document.getElementById('dictionary-preview-list');
            const emojiSample = Object.entries(EMOJI_DICTIONARY).slice(0, 8).map(([k, v]) =>
                `<div class="p-2 bg-slate-50 rounded-lg border border-slate-100 flex justify-between"><span>${k}</span><span class="font-mono text-indigo-600">➔ ${v}</span></div>`
            );
            const slangSample = Object.entries(SLANG_DICTIONARY).slice(0, 8).map(([k, v]) =>
                `<div class="p-2 bg-slate-50 rounded-lg border border-slate-100 flex justify-between"><span class="font-mono text-rose-600">${k}</span><span class="font-mono text-emerald-700">➔ ${v}</span></div>`
            );
            dictPreview.innerHTML = [...emojiSample, ...slangSample].join('');
        }

        // Navigasi Tab
        function switchTab(tabId) {
            ['dataset', 'dashboard', 'uji', 'evaluasi'].forEach(id => {
                const sec = document.getElementById(`tab-${id}`);
                const btn = document.getElementById(`nav-${id}`);
                if (sec) sec.classList.toggle('hidden', id !== tabId);
                if (btn) {
                    btn.className = id === tabId
                        ? 'nav-btn w-full flex items-center gap-3 px-4 py-3 rounded-xl text-sm font-medium bg-ipusnas-600 text-white transition'
                        : 'nav-btn w-full flex items-center gap-3 px-4 py-3 rounded-xl text-sm font-medium text-slate-300 hover:bg-slate-800 hover:text-white transition';
                }
            });
            if (tabId === 'evaluasi') updateEvaluationUI();
        }

        // Login & Logout
        document.getElementById('login-form').addEventListener('submit', function(e) {
            e.preventDefault();
            const email = document.getElementById('login-email').value.trim();
            const pass = document.getElementById('login-password').value.trim();
            if (email === 'admin@ipusnas.id' && pass === 'admin123') {
                document.getElementById('login-screen').classList.add('hidden');
                document.getElementById('app-screen').classList.remove('hidden');
                showToast('Berhasil masuk! Data mentah awal telah dimuat.');
                resetDefaultData();
            } else {
                showToast('Email atau kata sandi salah!', 'error');
            }
        });

        function logout() {
            document.getElementById('app-screen').classList.add('hidden');
            document.getElementById('login-screen').classList.remove('hidden');
        }

        function resetDefaultData() {
            document.getElementById('cleaning-summary-box').classList.add('hidden');
            loadRawDataset(INITIAL_RAW_REVIEWS, ['Pengguna', 'Ulasan']);
            showToast('Data mentah awal (termasuk baris blank, slang & emoji) telah dimuat.');
        }

        function escapeHtml(str) {
            return String(str)
                .replace(/&/g, '&amp;')
                .replace(/</g, '&lt;')
                .replace(/>/g, '&gt;')
                .replace(/"/g, '&quot;');
        }

        window.addEventListener('DOMContentLoaded', () => {
            loadRawDataset(INITIAL_RAW_REVIEWS, ['Pengguna', 'Ulasan']);
        });
    </script>
</body>
</html>
