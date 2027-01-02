<!DOCTYPE html>
<html lang="id">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>@doelPro Studio v5.3 — Master Drive, Auto-Rangkai & PDF</title>
  <meta name="theme-color" content="#1f2a1a">
  <link rel="icon" type="image/png" href="icon.png">
  <link rel="apple-touch-icon" href="assets/apple-touch-icon.png">
  <link rel="manifest" href="manifest.json">
  <script src="https://cdn.tailwindcss.com/3.4.17"></script>
  <script src="https://unpkg.com/lucide@0.460.0/dist/umd/lucide.min.js"></script>
  <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.1/dist/chart.umd.min.js"></script>
  <script src="https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js"></script>
  <script src="https://cdn.jsdelivr.net/npm/mammoth@1.8.0/mammoth.browser.min.js"></script>
  <script src="https://cdn.jsdelivr.net/npm/docx@8.5.0/build/index.umd.js"></script>
  <script src="https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js"></script>
  <script src="https://cdnjs.cloudflare.com/ajax/libs/html2pdf.js/0.10.1/html2pdf.bundle.min.js"></script>
  <script src="https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/tesseract.min.js"></script>
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap" rel="stylesheet">
  <style>
    :root {
      --tni-dark: #182214;
      --tni-olive: #2f3e24;
      --tni-mid: #435733;
      --tni-gold: #d4af37;
      --tni-sand: #f3f2ec;
    }
    body {
      font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
      background-color: var(--tni-sand);
      color: #1c2419;
      -webkit-font-smoothing: antialiased;
    }
    .tni-camo-bar {
      background:
        radial-gradient(ellipse 140px 60px at 12% 35%, rgba(92, 112, 66, 0.32) 0%, transparent 70%),
        radial-gradient(ellipse 180px 75px at 45% 80%, rgba(22, 30, 18, 0.55) 0%, transparent 70%),
        radial-gradient(ellipse 150px 55px at 78% 25%, rgba(110, 126, 78, 0.25) 0%, transparent 70%),
        radial-gradient(ellipse 120px 60px at 92% 85%, rgba(26, 36, 20, 0.45) 0%, transparent 70%),
        linear-gradient(105deg, #161f12 0%, #27351e 48%, #3c4e2e 100%);
    }
    .paper-sheet {
      background: #ffffff;
      box-shadow: 0 12px 32px -12px rgba(24, 34, 20, 0.22), 0 2px 8px rgba(24, 34, 20, 0.08);
      border: 1px solid #d6d3c4;
      min-height: 760px;
      width: 100%;
      max-width: 794px;
      margin: 0 auto;
      overflow-wrap: break-word;
    }
    .paper-sheet h1 {
      font-weight: 800;
      text-align: center;
      margin-bottom: 0.12rem;
      line-height: 1.25;
      font-size: 1.25em;
    }
    .paper-sheet h2 {
      font-weight: 700;
      margin-top: 1.15rem;
      margin-bottom: 0.4rem;
      border-bottom: 1.5px solid #cbd5c0;
      padding-bottom: 0.18rem;
      font-size: 1.05em;
    }
    .paper-sheet h3 {
      font-weight: 700;
      margin-top: 0.85rem;
      margin-bottom: 0.3rem;
      font-size: 1em;
    }
    .paper-sheet p { margin-bottom: 0.55rem; text-align: justify; }
    .paper-sheet ul, .paper-sheet ol { margin-left: 1.5rem; margin-bottom: 0.6rem; }
    .paper-sheet li { margin-bottom: 0.25rem; text-align: justify; }
    .paper-sheet table { width: 100%; border-collapse: collapse; margin: 0.7rem 0; font-size: 0.92em; }
    .paper-sheet th, .paper-sheet td { border: 1px solid #8b9482; padding: 5px 8px; text-align: left; vertical-align: top; }
    .paper-sheet th { background-color: #ecebe2; font-weight: 700; }
    .paper-sheet table.no-border,
    .paper-sheet table.no-border td,
    .paper-sheet table.no-border th { border: none !important; background: transparent !important; padding: 2px 6px; }
    .paper-sheet table.sig-table,
    .paper-sheet table.sig-table td { border: none !important; background: transparent !important; text-align: center; padding: 8px 12px; }
    .tab-btn.active {
      background: linear-gradient(135deg, #f6e27a, #d4af37);
      color: #161f12;
      box-shadow: 0 2px 8px rgba(0, 0, 0, 0.28);
    }
    .legal-clause {
      border-left: 3px solid #d4af37;
      padding-left: 10px;
      margin: 0.55rem 0;
      background: #fefce8;
    }
    .slide-canvas {
      aspect-ratio: 16 / 9;
      background: linear-gradient(135deg, #161f12 0%, #27351e 60%, #435733 100%);
      color: #ffffff;
      border-radius: 12px;
      overflow: hidden;
      border: 2px solid rgba(212, 175, 55, 0.45);
    }
    .slide-canvas.light {
      background: linear-gradient(135deg, #ffffff 0%, #f7f6f0 100%);
      color: #1c2419;
      border: 1px solid #d6d3c4;
    }
    .custom-scroll::-webkit-scrollbar { width: 6px; height: 6px; }
    .custom-scroll::-webkit-scrollbar-thumb { background: #b8bca9; border-radius: 999px; }
    @media print {
      body * { visibility: hidden !important; }
      #printAreaActive, #printAreaActive * { visibility: visible !important; }
      #printAreaActive {
        position: absolute; left: 0; top: 0; width: 100%;
        box-shadow: none !important; border: none !important;
        padding: 0 !important; margin: 0 !important;
      }
      @page { size: A4; margin: 2.5cm 2.5cm 2.5cm 3cm; }
    }
  </style>
</head>
<body class="min-h-screen flex flex-col">

  <!-- HEADER TNI EDITION v5.0 -->
  <header class="sticky top-0 z-30 tni-camo-bar text-white shadow-lg border-b-2 border-[#d4af37]/70">
    <div class="max-w-[1440px] mx-auto px-3 sm:px-6 h-16 flex items-center justify-between gap-2">
      <div class="flex items-center gap-2 min-w-0">
        <img id="headerLogo" src="icon.png" alt="@doelPro" class="w-9 h-9 rounded-full object-cover border-2 border-[#d4af37]/90 shadow-md shrink-0 bg-[#141414]">
        <div class="min-w-0">
          <div class="flex items-center gap-1.5">
            <h1 class="text-sm sm:text-base font-extrabold tracking-tight text-white truncate">@doelPro Studio</h1>
            <span class="px-1.5 py-0.5 rounded bg-[#d4af37] text-[#161f12] text-[10px] font-black tracking-wide shrink-0">v5.3</span>
          </div>
          <p class="hidden md:block text-[10px] text-[#e5e8d8] leading-none mt-0.5">Legal Practice Edition · TNI Theme · Drive Template Library · AI Gemini</p>
        </div>
      </div>

      <!-- Navigation Tabs -->
      <nav class="flex items-center gap-1 bg-black/25 p-1 rounded-xl border border-[#d4af37]/30 shrink-0">
        <button id="tabBtnLegal" onclick="switchTab('legal')" class="tab-btn active px-2.5 sm:px-3 py-1.5 rounded-lg text-xs font-bold flex items-center gap-1 transition">
          <i data-lucide="scale" class="w-3.5 h-3.5"></i>
          <span class="hidden sm:inline">Dokumen Hukum</span>
          <span class="sm:hidden">Hukum</span>
        </button>
        <button id="tabBtnGeneral" onclick="switchTab('general')" class="tab-btn px-2.5 sm:px-3 py-1.5 rounded-lg text-xs font-semibold text-[#e6e9da] hover:text-white flex items-center gap-1 transition">
          <i data-lucide="file-text" class="w-3.5 h-3.5"></i>
          <span class="hidden sm:inline">Dokumen Umum</span>
          <span class="sm:hidden">Umum</span>
        </button>
        <button id="tabBtnBundle" onclick="switchTab('bundle')" class="tab-btn px-2.5 sm:px-3 py-1.5 rounded-lg text-xs font-semibold text-[#e6e9da] hover:text-white flex items-center gap-1 transition">
          <i data-lucide="layers" class="w-3.5 h-3.5"></i>
          <span class="hidden sm:inline">Gabung &amp; Arsip</span>
          <span class="sm:hidden">Arsip</span>
        </button>
        <button id="tabBtnProposal" onclick="switchTab('proposal')" class="tab-btn px-2.5 sm:px-3 py-1.5 rounded-lg text-xs font-semibold text-[#e6e9da] hover:text-white flex items-center gap-1 transition">
          <i data-lucide="briefcase" class="w-3.5 h-3.5"></i>
          <span class="hidden sm:inline">Proposal &amp; RAB</span>
          <span class="sm:hidden">Proposal</span>
        </button>
      </nav>

      <!-- AI Key Button -->
      <div class="flex items-center gap-1.5 shrink-0">
        <button onclick="openAiModal()" class="px-2.5 py-1.5 rounded-lg bg-white/10 hover:bg-white/20 border border-[#d4af37]/50 text-[#f5e396] text-xs font-bold flex items-center gap-1.5 transition" title="Atur Kunci AI Gemini">
          <i data-lucide="key-round" class="w-3.5 h-3.5"></i>
          <span id="aiStatusLabel" class="hidden sm:inline">AI Engine</span>
        </button>
      </div>
    </div>
  </header>

  <!-- MAIN CONTENT -->
  <main class="flex-1 max-w-[1440px] w-full mx-auto px-3 sm:px-6 py-4 sm:py-5">

    <!-- ======================= VIEW: STUDIO DOKUMEN HUKUM LENGKAP (v5.0) ======================= -->
    <section id="viewLegal" class="grid grid-cols-1 xl:grid-cols-12 gap-5 items-start">

      <!-- Left Form Panel -->
      <div class="xl:col-span-5 space-y-4">

        <!-- Legal Library Banner -->
        <div class="rounded-2xl p-4 tni-camo-bar text-white shadow-md border-l-4 border-[#d4af37] space-y-2.5">
          <div class="flex items-start justify-between gap-2">
            <div>
              <div class="flex items-center gap-2">
                <i data-lucide="scale" class="w-4 h-4 text-[#f6e27a]"></i>
                <span class="text-sm font-extrabold">Studio Dokumen Hukum Lengkap</span>
              </div>
              <p class="text-[11px] text-[#e2e7d5] mt-1 leading-relaxed">
                Hasil jadi mengacu langsung pada <strong>Master Dokumen Asli</strong> dari repositori <strong>Surat Praktek Persidangan Lengkap</strong> (8 kategori, 50+ jenis dokumen). Isi identitas &amp; perkara lalu susun instan atau sempurnakan dengan AI Gemini.
              </p>
            </div>
            <span class="px-2 py-0.5 rounded-full text-[10px] font-black bg-[#d4af37] text-[#161f12] shrink-0">HUKUM</span>
          </div>
          <div class="flex flex-wrap items-center gap-2 pt-0.5">
            <button type="button" onclick="fillLegalSample()" class="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-[#d4af37] hover:bg-[#c5a02d] text-[#161f12] text-[11px] font-black transition">
              <i data-lucide="sparkles" class="w-3.5 h-3.5"></i>
              Isi Contoh Kasus
            </button>
            <button type="button" onclick="openMasterQuick('skk')" class="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-white/15 hover:bg-white/25 border border-white/30 text-white text-[11px] font-bold transition">
              📜 Surat Kuasa Khusus
            </button>
            <button type="button" onclick="openMasterQuick('proses')" class="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-amber-500/25 hover:bg-amber-500/35 border border-[#f6e27a]/60 text-[#f6e27a] text-[11px] font-bold transition">
              ⚖️ Proses Perkara
            </button>
            <button type="button" onclick="resetLegalForm()" class="inline-flex items-center gap-1 px-2 py-1.5 rounded-lg bg-white/10 hover:bg-white/20 text-white text-[11px] font-semibold transition">
              <i data-lucide="rotate-ccw" class="w-3 h-3"></i>
              Reset
            </button>
          </div>
        </div>

        <!-- A. Pilih Kategori & Template -->
        <div id="legalCardCategory" class="bg-white rounded-2xl border border-[#d6d3c4] p-4 shadow-sm space-y-3">
          <div id="legalCatTplTopGroup" class="space-y-3">
          <div class="flex items-center justify-between border-b border-[#ecebe2] pb-2">
            <h2 class="text-xs sm:text-sm font-bold text-[#1c2419] flex items-center gap-2">
              <i data-lucide="book-open-check" class="w-4 h-4 text-[#2f3e24]"></i>
              1. Pilih Kategori &amp; Template Hukum
            </h2>
            <span id="legalTplCount" class="text-[10px] font-bold px-2 py-0.5 rounded-full bg-[#ecebe2] text-[#27351e]">8 Kategori · 52 Dok</span>
          </div>

          <div class="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
            <div>
              <label for="legalCat" class="block text-[11px] font-semibold text-slate-600 mb-1">Kategori Praktik</label>
              <select id="legalCat" onchange="onLegalCategoryChange()" class="w-full rounded-xl border border-[#d6d3c4] bg-[#f8f7f2] px-2.5 py-2 text-xs font-semibold text-[#1c2419]"></select>
            </div>
            <div>
              <label for="legalTpl" class="block text-[11px] font-semibold text-slate-600 mb-1">Jenis Dokumen Hukum</label>
              <select id="legalTpl" onchange="onLegalTemplateChange()" class="w-full rounded-xl border border-[#d6d3c4] bg-[#f8f7f2] px-2.5 py-2 text-xs font-semibold text-[#1c2419]"></select>
            </div>
          </div>

          <!-- Template Info Card -->
          <div id="legalTplInfo" class="rounded-xl bg-[#f8f7f2] border border-[#d6d3c4] p-3 text-[11px] space-y-1">
            <div class="flex flex-wrap items-center justify-between gap-1">
              <span id="tplBasisBadge" class="font-bold text-[#27351e]"></span>
              <span id="tplDriveRef" class="text-[10px] text-slate-500 font-medium"></span>
            </div>
            <p id="tplAnatomyDesc" class="text-slate-600 leading-relaxed"></p>
          </div>

          <!-- Proses Pencarian Dokumen & Checklist Kebutuhan (Tepat di bawah Dasar & Anatomi) -->
          <div id="docSourceAnalyzerPanel" class="rounded-xl bg-[#eef3e6] border-2 border-[#435733]/50 p-3 space-y-2.5">
            <div class="flex flex-wrap items-center justify-between gap-2">
              <span id="srcAnalyzerTitle" class="text-[11px] font-extrabold text-[#1c2419] flex items-center gap-1.5">
                🔍 Proses Pencarian Dokumen Master
              </span>
              <div class="flex items-center gap-1.5">
                <label class="cursor-pointer px-2 py-1 rounded-lg bg-white hover:bg-[#f8f7f2] border border-[#435733]/60 text-[#1c2419] text-[9.5px] font-bold shrink-0" title="Opsional: unggah berkas sumber untuk diisi AI">
                  + Unggah Berkas
                  <input id="srcAnalyzerFileInput" type="file" multiple accept=".pdf,.docx,.doc,.jpg,.jpeg,.png,.txt,.md" class="hidden" onchange="onSrcAnalyzerFileSelected(this.files); this.value='';">
                </label>
                <button type="button" onclick="analyzeSourceDataForCurrentDoc()" class="px-2 py-1 rounded-lg bg-[#27351e] hover:bg-[#384b2c] text-[#f6e27a] text-[9.5px] font-extrabold shrink-0">
                  Analisis AI
                </button>
              </div>
            </div>

            <!-- Progress bar bergaya download (berjalan otomatis saat pilih Kategori / Jenis Dokumen) -->
            <div id="docScanProgressWrap" class="space-y-1">
              <div class="flex items-center justify-between text-[10px] font-bold text-[#27351e]">
                <span id="docScanStatusText">Siap memindai dokumen master...</span>
                <span id="docScanPercent">100%</span>
              </div>
              <div class="w-full h-2.5 rounded-full bg-white border border-[#c5cdb5] overflow-hidden">
                <div id="docScanBar" class="h-full rounded-full bg-gradient-to-r from-[#27351e] via-[#435733] to-[#d4af37] transition-all duration-150" style="width:100%"></div>
              </div>
            </div>

            <!-- Hasil checklist kolom & dokumen yang wajib diisi -->
            <div id="docScanChecklist" class="hidden rounded-lg bg-white border border-[#c5cdb5] p-2.5 space-y-1.5 text-[10.5px] text-[#1c2419]"></div>

            <div id="srcAnalyzerFileStatus" class="hidden text-[10px] text-emerald-900 bg-emerald-50 border border-emerald-200 rounded-lg px-2.5 py-1.5 font-semibold"></div>
            <div id="srcAnalyzerResult" class="hidden text-[10.5px] text-[#1c2419] bg-white border border-[#c5cdb5] rounded-lg p-2.5 space-y-1.5"></div>
          </div>

          </div>

          <!-- Blangko Kop Surat Kantor Hukum (Opsional) -->
          <div class="rounded-xl bg-[#f4f6ef] border border-[#c5cdb5] p-3 space-y-2">
            <div class="flex flex-wrap items-center justify-between gap-2">
              <label class="flex items-center gap-2 cursor-pointer text-[11px] font-extrabold text-[#1c2419]">
                <input id="useKopSurat" type="checkbox" onchange="toggleKopSurat()" class="w-4 h-4 accent-[#27351e]">
                Gunakan Kop Surat Kantor Hukum
              </label>
              <label class="flex items-center gap-1.5 cursor-pointer text-[10px] font-bold text-amber-900 bg-amber-50 border border-amber-200 px-2 py-0.5 rounded-lg">
                <input id="useBlangkoMode" type="checkbox" onchange="generateLegalDoc(true)" class="accent-[#27351e]">
                Mode Blangko Kosong
              </label>
            </div>
            <div id="kopSuratFields" class="hidden space-y-1.5 pt-1">
              <div class="grid grid-cols-1 sm:grid-cols-2 gap-1.5">
                <input id="kopName" type="text" placeholder="Nama Kantor Hukum (mis. LAW FIRM PRATAMA & REKAN)" class="w-full rounded-lg border border-[#d6d3c4] bg-white px-2.5 py-1.5 text-[11px] font-semibold">
                <input id="kopTagline" type="text" placeholder="Sub-judul (Advokat & Konsultan Hukum)" class="w-full rounded-lg border border-[#d6d3c4] bg-white px-2.5 py-1.5 text-[11px]">
              </div>
              <input id="kopAddr" type="text" placeholder="Alamat lengkap kantor hukum..." class="w-full rounded-lg border border-[#d6d3c4] bg-white px-2.5 py-1.5 text-[11px]">
              <input id="kopContact" type="text" placeholder="Telp / Email / Website" class="w-full rounded-lg border border-[#d6d3c4] bg-white px-2.5 py-1.5 text-[11px]">
              <div class="grid grid-cols-2 gap-1.5 items-center">
                <div class="flex items-center gap-1">
                  <label class="flex-1 cursor-pointer text-center px-2 py-1.5 rounded-lg bg-white border border-dashed border-[#435733] text-[10px] font-bold text-[#27351e] hover:bg-[#ecebe2]">
                    <span id="kopLogoLabel">Logo Kiri</span>
                    <input type="file" accept="image/*" class="hidden" onchange="handleKopLogo(this)">
                  </label>
                  <button type="button" id="kopLogoLeftClear" onclick="clearKopLogo('left')" class="hidden px-1.5 py-1.5 rounded-lg bg-rose-50 border border-rose-200 text-rose-700 text-[10px] font-bold" title="Hapus Logo Kiri">✕</button>
                </div>
                <div class="flex items-center gap-1">
                  <label class="flex-1 cursor-pointer text-center px-2 py-1.5 rounded-lg bg-white border border-dashed border-[#435733] text-[10px] font-bold text-[#27351e] hover:bg-[#ecebe2]">
                    <span id="kopLogoRightLabel">Logo Kanan</span>
                    <input type="file" accept="image/*" class="hidden" onchange="handleKopLogoRight(this)">
                  </label>
                  <button type="button" id="kopLogoRightClear" onclick="clearKopLogo('right')" class="hidden px-1.5 py-1.5 rounded-lg bg-rose-50 border border-rose-200 text-rose-700 text-[10px] font-bold" title="Hapus Logo Kanan">✕</button>
                </div>
              </div>
              <details class="rounded-lg bg-white border border-[#d6d3c4] px-2.5 py-1.5">
                <summary class="cursor-pointer text-[10px] font-bold text-[#27351e]">Atur Font, Ukuran &amp; Spasi Tiap Baris Kop</summary>
                <div id="kopFieldStylesLegal" class="pt-2 space-y-1.5"></div>
              </details>
              <div class="flex flex-wrap items-center justify-between gap-2 pt-1">
                <span class="text-[10px] font-bold text-[#27351e]">Perataan Teks Header Kop:</span>
                <div class="flex items-center gap-1">
                  <button type="button" data-kop-align="left" onclick="setKopAlign('left')" class="kop-align-btn px-2.5 py-1 rounded-lg text-[10px] font-bold bg-[#27351e] text-[#f6e27a] border border-[#27351e]">Rata Kiri</button>
                  <button type="button" data-kop-align="center" onclick="setKopAlign('center')" class="kop-align-btn px-2.5 py-1 rounded-lg text-[10px] font-bold bg-white text-[#1c2419] border border-[#c5cdb5]">Tengah</button>
                  <button type="button" data-kop-align="right" onclick="setKopAlign('right')" class="kop-align-btn px-2.5 py-1 rounded-lg text-[10px] font-bold bg-white text-[#1c2419] border border-[#c5cdb5]">Rata Kanan</button>
                </div>
              </div>
              <div class="flex flex-wrap items-center justify-between gap-2 pt-1.5 mt-1 border-t border-[#d6d3c4]">
                <label class="flex items-center gap-2 cursor-pointer text-[10.5px] font-extrabold text-[#1c2419]">
                  <input id="kopStandby" type="checkbox" onchange="toggleKopStandby()" class="w-4 h-4 accent-[#27351e]">
                  <span>Standby (Selalu Terisi &amp; Tersimpan)</span>
                </label>
                <span id="kopStandbyBadge" class="hidden px-2 py-0.5 rounded-full text-[9.5px] font-bold bg-emerald-100 text-emerald-800 border border-emerald-300">● Standby Aktif</span>
              </div>
            </div>
          </div>

          <div id="legCityDateNormalSlot">
            <div id="legCityDateRow" class="grid grid-cols-2 gap-2">
              <div>
                <label for="legCity" class="block text-[11px] font-semibold text-slate-600 mb-1">Kota Pembuatan</label>
                <input id="legCity" type="text" value="" placeholder="mis. Tangerang / Jakarta Selatan" class="w-full rounded-xl border border-[#d6d3c4] bg-white px-2.5 py-1.5 text-xs">
              </div>
              <div>
                <label for="legDate" class="block text-[11px] font-semibold text-slate-600 mb-1">Tanggal Dokumen</label>
                <input id="legDate" type="date" class="w-full rounded-xl border border-[#d6d3c4] bg-white px-2.5 py-1.5 text-xs">
              </div>
            </div>
          </div>

          <div id="legalCatTplBottomGroup" class="space-y-3">
          <div class="grid grid-cols-1 sm:grid-cols-2 gap-2">
            <div id="legNumberWrap">
              <label id="legNumberLabel" for="legNumber" class="block text-[11px] font-semibold text-slate-600 mb-1">Nomor Surat / Perkara</label>
              <input id="legNumber" type="text" placeholder="Contoh: 042/PDT.G/2026/PN.Jkt.Sel" class="w-full rounded-xl border border-[#d6d3c4] px-2.5 py-1.5 text-xs">
            </div>
            <div id="legCourtWrap">
              <label id="legCourtLabel" for="legCourt" class="block text-[11px] font-semibold text-slate-600 mb-1">Pengadilan / Instansi Tujuan</label>
              <input id="legCourt" type="text" placeholder="Contoh: Pengadilan Negeri Jakarta Selatan" class="w-full rounded-xl border border-[#d6d3c4] px-2.5 py-1.5 text-xs">
            </div>
          </div>

          <div class="grid grid-cols-1 sm:grid-cols-2 gap-2">
            <div id="legSubjectWrap">
              <label id="legSubjectLabel" for="legSubject" class="block text-[11px] font-semibold text-slate-600 mb-1">Perihal / Objek Sengketa</label>
              <input id="legSubject" type="text" placeholder="Contoh: Gugatan Perbuatan Melawan Hukum" class="w-full rounded-xl border border-[#d6d3c4] px-2.5 py-1.5 text-xs">
            </div>
            <div id="legValueWrap">
              <label id="legValueLabel" for="legValue" class="block text-[11px] font-semibold text-slate-600 mb-1">Nilai Sengketa / Kontrak (Rp)</label>
              <input id="legValue" type="number" step="100000" placeholder="0 (opsional)" class="w-full rounded-xl border border-[#d6d3c4] px-2.5 py-1.5 text-xs">
            </div>
          </div>
          </div>
        </div>

        <!-- Master Surat Kuasa Khusus Suite (Standar SEMA 6/1994 & Praktik Advokat Profesional) -->
        <div id="skkSuitePanel" class="hidden rounded-2xl bg-[#f4f6ef] border-2 border-[#435733]/50 p-3.5 space-y-2.5 shadow-sm">
          <div class="flex flex-wrap items-center justify-between gap-2 border-b border-[#c5cdb5] pb-2">
            <span class="text-[11px] font-extrabold text-[#1c2419] flex items-center gap-1.5">
              📜 Master Surat Kuasa Khusus Profesional (SEMA No. 6/1994)
            </span>
            <div class="flex items-center gap-1.5">
              <span class="px-2 py-0.5 rounded-full bg-[#27351e] text-[#f6e27a] text-[9px] font-bold">Mode Fokus SKK</span>
              <button type="button" onclick="setSkkFocusMode(false)" class="px-2 py-0.5 rounded-full bg-white border border-[#435733] text-[#1c2419] text-[9px] font-bold hover:bg-[#eef1e8]">← Semua Dokumen</button>
            </div>
          </div>
          <!-- Slot Kota Pembuatan & Tanggal Dokumen (dipindahkan otomatis di Mode Fokus SKK) -->
          <div id="legCityDateSkkSlot"></div>

          <!-- Nomor Surat SKK Otomatis (Bisa Diedit) -->
          <div class="rounded-xl bg-white border border-[#c5cdb5] p-2.5 flex flex-wrap items-end gap-2">
            <div class="flex-1 min-w-[200px]">
              <label for="skkNumberInput" class="block text-[10px] font-bold text-[#27351e] mb-0.5">Nomor Surat SKK (Otomatis &amp; Bisa Diedit):</label>
              <input id="skkNumberInput" type="text" oninput="syncSkkNumber(this.value)" placeholder="mis. 001/SKK/ACK/XII/2026" class="w-full rounded-lg border border-[#d6d3c4] bg-[#f8f7f2] px-2.5 py-1.5 text-[11px] font-semibold text-[#1c2419]">
            </div>
            <button type="button" onclick="autoGenerateSkkNumber()" class="px-2.5 py-1.5 rounded-lg bg-[#27351e] hover:bg-[#384b2c] text-[#f6e27a] text-[10px] font-bold shrink-0">↻ Nomor Auto</button>
          </div>

          <!-- Pengadilan / Instansi Tujuan khusus Mode Fokus SKK (Opsional, tidak otomatis terisi) -->
          <div class="rounded-xl bg-amber-50/70 border-2 border-[#d4af37]/70 p-2.5">
            <label for="skkCourtInput" class="block text-[10.5px] font-extrabold text-[#1c2419] mb-1">🏛️ Pengadilan / Instansi Tujuan (Isi Manual — Opsional):</label>
            <input id="skkCourtInput" type="text" oninput="generateLegalDoc(true)" placeholder="Contoh: Pengadilan Negeri Tangerang / PHI pada PN Serang" class="w-full rounded-lg border border-[#c5cdb5] bg-white px-2.5 py-1.5 text-[11px] font-semibold text-[#1c2419]">
          </div>

          <div class="grid grid-cols-1 sm:grid-cols-2 gap-2">
            <div>
              <label for="skkVariant" class="block text-[10px] font-bold text-[#27351e] mb-0.5">Pilih Jenis / Contoh SKK Profesional:</label>
              <select id="skkVariant" onchange="applySkkVariant(this.value)" class="w-full rounded-lg border border-[#c5cdb5] bg-white px-2.5 py-1.5 text-[11px] font-semibold text-[#1c2419]">
                <option value="perdata">1. SKK Perdata (Penggugat / Tergugat — PMH / Wanprestasi / Tanah)</option>
                <option value="pidana">2. SKK Pidana &amp; Praperadilan (Master Drive: 1. SURAT KUASA HUKUM.docx)</option>
                <option value="phi">3. SKK Hubungan Industrial / PHI (Bipartit, Mediasi Disnaker, Gugatan)</option>
                <option value="pa">4. SKK Pengadilan Agama (Cerai Gugat/Talak, Waris, Harta Bersama)</option>
                <option value="ptun">5. SKK PTUN (Gugatan Keputusan Tata Usaha Negara)</option>
                <option value="nonlit">6. SKK Non-Litigasi (Somasi, Negosiasi &amp; Perjanjian)</option>
              </select>
            </div>
            <div>
              <label for="skkExtraClauses" class="block text-[10px] font-bold text-[#27351e] mb-0.5">Klausul Wajib Advokat:</label>
              <select id="skkExtraClauses" onchange="generateLegalDoc(true)" class="w-full rounded-lg border border-[#c5cdb5] bg-white px-2.5 py-1.5 text-[11px]">
                <option value="full">Lengkap: Substitusi + Retensi + Domisili + Upaya Hukum (Banding/Kasasi)</option>
                <option value="sub_ret">Substitusi + Retensi + Domisili Hukum</option>
                <option value="sub_only">Hak Substitusi Standar (Tingkat Pertama)</option>
              </select>
            </div>
          </div>
          <!-- Multi Pemberi Kuasa -->
          <div class="rounded-xl bg-white border border-[#c5cdb5] p-3 space-y-2">
            <div class="flex items-center justify-between gap-2">
              <span class="text-[11px] font-extrabold text-[#1c2419]">👥 Daftar Pemberi Kuasa (Bisa &gt; 1 Orang)</span>
              <button type="button" onclick="addSkkGrantor()" class="px-2 py-0.5 rounded-lg bg-[#27351e] hover:bg-[#384b2c] text-[#f6e27a] text-[10px] font-bold">+ Tambah Pemberi Kuasa</button>
            </div>
            <div id="skkGrantorsList" class="space-y-2"></div>
            <div>
              <label for="skkCapacity" class="block text-[10px] font-bold text-[#27351e] mb-0.5">Kapasitas / Kedudukan Pemberi Kuasa (Opsional):</label>
              <input id="skkCapacity" type="text" oninput="generateLegalDoc(true)" placeholder="mis. bertindak untuk diri sendiri / selaku Direktur PT ... / Pasangan Calon ..." class="w-full rounded-lg border border-[#d6d3c4] px-2.5 py-1.5 text-[11px]">
            </div>
          </div>

          <!-- Multi Penerima Kuasa / Advokat -->
          <div class="rounded-xl bg-amber-50/70 border border-amber-200 p-3 space-y-2">
            <div class="flex items-center justify-between gap-2">
              <span class="text-[11px] font-extrabold text-amber-950">⚖️ Daftar Penerima Kuasa / Advokat (Bisa &gt; 1 Orang)</span>
              <button type="button" onclick="addSkkAdvocate()" class="px-2 py-0.5 rounded-lg bg-[#27351e] hover:bg-[#384b2c] text-[#f6e27a] text-[10px] font-bold">+ Tambah Advokat</button>
            </div>
            <div id="skkAdvocatesList" class="space-y-1.5"></div>
            <div class="grid grid-cols-1 sm:grid-cols-2 gap-2 pt-1">
              <input id="skkFirmName" type="text" oninput="generateLegalDoc(true)" placeholder="Nama Kantor Hukum / Law Office" class="w-full rounded-lg border border-amber-200 bg-white px-2.5 py-1.5 text-[11px]">
              <input id="skkFirmAddr" type="text" oninput="generateLegalDoc(true)" placeholder="Alamat Lengkap Kantor Hukum" class="w-full rounded-lg border border-amber-200 bg-white px-2.5 py-1.5 text-[11px]">
            </div>
          </div>

          <!-- Kolom Khusus Sesuai Jenis Perkara (Berubah Otomatis per Varian SKK) -->
          <div class="rounded-xl bg-[#eef2e6] border border-[#435733]/40 p-3 space-y-2">
            <span id="skkDynTitle" class="block text-[11px] font-extrabold text-[#1c2419]">📌 Rincian Khusus Perkara (Menyesuaikan Jenis SKK)</span>
            <div id="skkDynamicFields" class="grid grid-cols-1 sm:grid-cols-2 gap-2"></div>
          </div>

          <!-- Pokok / Objek Kuasa Ringkas -->
          <div class="rounded-xl bg-white border border-[#c5cdb5] p-3 space-y-1.5">
            <label for="skkCustomScope" class="block text-[10px] font-bold text-[#27351e]">Uraian Singkat Pokok / Objek Perkara (Opsional — kosongkan untuk teks otomatis):</label>
            <textarea id="skkCustomScope" rows="2" oninput="generateLegalDoc(true)" placeholder="mis. mengajukan Gugatan Perbuatan Melawan Hukum melawan PT X di Pengadilan Negeri Jakarta Selatan..." class="w-full rounded-lg border border-[#d6d3c4] px-2.5 py-1.5 text-[11px]"></textarea>
          </div>

          <div class="text-[10px] text-slate-700 leading-relaxed bg-white/80 rounded-xl p-2.5 border border-[#d6d3c4]">
            <div class="font-bold text-[#1c2419] mb-1">🔗 Sumber Master &amp; Referensi Praktik Advokat / Pengadilan:</div>
            <div class="flex flex-wrap gap-1.5">
              <a href="https://www.pn-parepare.go.id/berita/artikel-hukum/syarat-surat-kuasa-dalam-persidangan" target="_blank" rel="noopener" class="px-2 py-0.5 rounded bg-[#eef1e8] text-[#1c2419] border border-[#c5cdb5] font-semibold hover:underline">Syarat SKK PN Parepare</a>
              <a href="https://pa-girimenang.go.id/surat-kuasa-khusus/" target="_blank" rel="noopener" class="px-2 py-0.5 rounded bg-[#eef1e8] text-[#1c2419] border border-[#c5cdb5] font-semibold hover:underline">SEMA 6/1994 PA Giri Menang</a>
              <a href="https://ptun-makassar.go.id/wp-content/uploads/2017/08/Contoh-Surat-Kuasa-Khusus.doc" target="_blank" rel="noopener" class="px-2 py-0.5 rounded bg-[#eef1e8] text-[#1c2419] border border-[#c5cdb5] font-semibold hover:underline">Contoh PTUN Makassar</a>
              <a href="https://www.mkri.id/public/berkas/27512_SURAT%20KUASA.pdf" target="_blank" rel="noopener" class="px-2 py-0.5 rounded bg-[#eef1e8] text-[#1c2419] border border-[#c5cdb5] font-semibold hover:underline">Contoh SKK Advokat MK RI</a>
              <a href="https://www.hukumonline.com/klinik/a/cara-membuat-surat-kuasa-yang-baik-dan-benar-beserta-contohnya-lt60c89de291ae9/" target="_blank" rel="noopener" class="px-2 py-0.5 rounded bg-[#eef1e8] text-[#1c2419] border border-[#c5cdb5] font-semibold hover:underline">Panduan Hukumonline</a>
            </div>
          </div>
        </div>

        <!-- B. Identitas Para Pihak & Kuasa Hukum -->
        <div id="legalCardIdentity" class="bg-white rounded-2xl border border-[#d6d3c4] p-4 shadow-sm space-y-3">
          <h2 class="text-xs sm:text-sm font-bold text-[#1c2419] flex items-center gap-2 border-b border-[#ecebe2] pb-2">
            <i data-lucide="users" class="w-4 h-4 text-[#2f3e24]"></i>
            2. Kolom Identitas Para Pihak
          </h2>

          <!-- Pihak I -->
          <div class="rounded-xl bg-[#f8f7f2] border border-[#d6d3c4] p-3 space-y-2">
            <div class="flex items-center justify-between gap-2">
              <span id="p1Title" class="text-[11px] font-extrabold uppercase tracking-wider text-[#27351e]">Pihak I (Penggugat / Pemohon)</span>
              <div class="flex items-center gap-1.5 shrink-0">
                <label class="cursor-pointer px-2 py-0.5 rounded-lg bg-white hover:bg-[#eef3e6] border border-[#435733] text-[#1c2419] text-[10px] font-bold">
                  📷 Foto / Scan KTP
                  <input type="file" accept="image/*" capture="environment" class="hidden" onchange="scanKtpToParty(this.files, 'p1'); this.value='';">
                </label>
                <button type="button" onclick="addExtraP1()" class="px-2 py-0.5 rounded-lg bg-[#27351e] hover:bg-[#384b2c] text-[#f6e27a] text-[10px] font-bold">+ Tambah Pihak I</button>
              </div>
            </div>
            <div id="p1KtpStatus" class="hidden text-[10px] font-semibold rounded-lg px-2.5 py-1.5"></div>
            <div class="grid grid-cols-1 sm:grid-cols-2 gap-2">
              <input id="p1Name" type="text" placeholder="Nama Lengkap / PT / CV" class="w-full rounded-lg border border-[#d6d3c4] bg-white px-2.5 py-1.5 text-xs">
              <input id="p1Id" type="text" placeholder="NIK / No. KTP / NIB" class="w-full rounded-lg border border-[#d6d3c4] bg-white px-2.5 py-1.5 text-xs">
            </div>
            <div class="grid grid-cols-2 gap-2">
              <input id="p1Birth" type="text" placeholder="Tempat, Tgl Lahir" class="w-full rounded-lg border border-[#d6d3c4] bg-white px-2.5 py-1.5 text-xs">
              <input id="p1Religion" type="text" placeholder="Agama (mis. Islam)" class="w-full rounded-lg border border-[#d6d3c4] bg-white px-2.5 py-1.5 text-xs">
            </div>
            <div class="grid grid-cols-2 gap-2">
              <input id="p1Job" type="text" placeholder="Pekerjaan / Jabatan" class="w-full rounded-lg border border-[#d6d3c4] bg-white px-2.5 py-1.5 text-xs">
              <input id="p1Edu" type="text" placeholder="Pendidikan (opsional)" class="w-full rounded-lg border border-[#d6d3c4] bg-white px-2.5 py-1.5 text-xs">
            </div>
            <textarea id="p1Address" rows="2" placeholder="Alamat lengkap sesuai KTP / domisili hukum..." class="w-full rounded-lg border border-[#d6d3c4] bg-white px-2.5 py-1.5 text-xs"></textarea>
            <input id="p1Contact" type="text" placeholder="Telepon / Email (opsional)" class="w-full rounded-lg border border-[#d6d3c4] bg-white px-2.5 py-1.5 text-xs">
            <div id="extraP1List" class="space-y-2 pt-1"></div>
          </div>

          <!-- Pihak II -->
          <div id="p2IdentityBox" class="rounded-xl bg-[#f8f7f2] border border-[#d6d3c4] p-3 space-y-2">
            <div class="flex items-center justify-between gap-2">
              <span id="p2Title" class="text-[11px] font-extrabold uppercase tracking-wider text-[#27351e]">Pihak II (Tergugat / Termohon)</span>
              <div class="flex items-center gap-1.5 shrink-0">
                <label class="cursor-pointer px-2 py-0.5 rounded-lg bg-white hover:bg-[#eef3e6] border border-[#435733] text-[#1c2419] text-[10px] font-bold">
                  📷 Foto / Scan KTP
                  <input type="file" accept="image/*" capture="environment" class="hidden" onchange="scanKtpToParty(this.files, 'p2'); this.value='';">
                </label>
                <button type="button" onclick="addExtraP2()" class="px-2 py-0.5 rounded-lg bg-[#27351e] hover:bg-[#384b2c] text-[#f6e27a] text-[10px] font-bold">+ Tambah Pihak II</button>
              </div>
            </div>
            <div id="p2KtpStatus" class="hidden text-[10px] font-semibold rounded-lg px-2.5 py-1.5"></div>
            <div class="grid grid-cols-1 sm:grid-cols-2 gap-2">
              <input id="p2Name" type="text" placeholder="Nama Lengkap / Badan Hukum" class="w-full rounded-lg border border-[#d6d3c4] bg-white px-2.5 py-1.5 text-xs">
              <input id="p2Id" type="text" placeholder="NIK / Jabatan / Identitas" class="w-full rounded-lg border border-[#d6d3c4] bg-white px-2.5 py-1.5 text-xs">
            </div>
            <input id="p2Job" type="text" placeholder="Pekerjaan / Instansi / Kedudukan" class="w-full rounded-lg border border-[#d6d3c4] bg-white px-2.5 py-1.5 text-xs">
            <textarea id="p2Address" rows="2" placeholder="Alamat lengkap / domisili hukum Pihak II..." class="w-full rounded-lg border border-[#d6d3c4] bg-white px-2.5 py-1.5 text-xs"></textarea>
            <div id="extraP2List" class="space-y-2 pt-1"></div>
          </div>

          <!-- Kuasa Hukum Optional -->
          <div id="counselCardBox" class="rounded-xl bg-amber-50/70 border border-amber-200 p-3 space-y-2">
            <label class="flex items-center justify-between cursor-pointer">
              <span id="counselCardTitle" class="text-[11px] font-extrabold uppercase tracking-wider text-amber-900">Gunakan Kuasa Hukum / Advokat</span>
              <input id="useCounsel" type="checkbox" checked onchange="toggleCounselFields()" class="w-4 h-4 accent-[#27351e]">
            </label>
            <div id="counselFields" class="space-y-2 pt-1">
              <div class="grid grid-cols-1 sm:grid-cols-2 gap-2">
                <input id="cName" type="text" placeholder="Nama Advokat &amp; Gelar (S.H., M.H.)" class="w-full rounded-lg border border-amber-200 bg-white px-2.5 py-1.5 text-xs">
                <input id="cKta" type="text" placeholder="No. KTA / NIA Advokat" class="w-full rounded-lg border border-amber-200 bg-white px-2.5 py-1.5 text-xs">
              </div>
              <div class="grid grid-cols-1 sm:grid-cols-2 gap-2">
                <input id="cFirm" type="text" placeholder="Nama Kantor Hukum" class="w-full rounded-lg border border-amber-200 bg-white px-2.5 py-1.5 text-xs">
                <input id="cPoaDate" type="date" title="Tanggal Surat Kuasa Khusus" class="w-full rounded-lg border border-amber-200 bg-white px-2.5 py-1.5 text-xs">
              </div>
              <input id="cAddress" type="text" placeholder="Alamat Kantor Hukum" class="w-full rounded-lg border border-amber-200 bg-white px-2.5 py-1.5 text-xs">
              <div class="flex items-center justify-between pt-1">
                <span class="text-[10px] font-bold text-amber-900">Advokat / Kuasa Hukum Tambahan (jika lebih dari 1):</span>
                <button type="button" onclick="addExtraCounsel()" class="px-2 py-0.5 rounded-lg bg-[#27351e] hover:bg-[#384b2c] text-[#f6e27a] text-[10px] font-bold shrink-0">+ Tambah Advokat</button>
              </div>
              <div id="extraCounselList" class="space-y-1.5"></div>
            </div>
          </div>
        </div>

        <!-- C. Penambahan Perkara / Posita / Petitum / Alat Bukti -->
        <div id="legalCardMatter" class="bg-white rounded-2xl border border-[#d6d3c4] p-4 shadow-sm space-y-3">
          <div class="flex flex-wrap items-center justify-between gap-2 border-b border-[#ecebe2] pb-2">
            <h2 class="text-xs sm:text-sm font-bold text-[#1c2419] flex items-center gap-2">
              <i data-lucide="file-plus-2" class="w-4 h-4 text-[#2f3e24]"></i>
              3. Penambahan Perkara, Tuntutan &amp; Alat Bukti
            </h2>
            <span id="legalMatterContextBadge" class="text-[9.5px] font-bold px-2 py-0.5 rounded-full bg-[#f4f6ef] border border-[#c5cdb5] text-[#27351e]">Menyesuaikan Kategori</span>
          </div>

          <!-- Dynamic Poin Penting Builder (Otomatis Merangkai Kalimat Posita, Petitum & Pasal) -->
          <div class="rounded-xl bg-[#f4f6ef] border border-[#435733]/40 p-3 space-y-2">
            <div class="flex flex-wrap items-center justify-between gap-2">
              <span id="dynamicKeyPointsTitle" class="text-[11px] font-extrabold text-[#1c2419] flex items-center gap-1.5">
                <i data-lucide="list-checks" class="w-3.5 h-3.5 text-[#2f3e24]"></i>
                Kolom Kelengkapan Dokumen (Sesuai Template Master)
              </span>
              <button type="button" onclick="composeFromKeyPoints()" class="px-2.5 py-1 rounded-lg bg-[#27351e] hover:bg-[#384b2c] text-[#f6e27a] text-[10px] font-extrabold shadow-sm">
                ✨ Rangkai Otomatis ke Posita &amp; Petitum
              </button>
            </div>
            <p id="dynamicKeyPointsDesc" class="text-[10px] text-slate-600 leading-snug">Kolom di bawah otomatis menyesuaikan <strong>Master Dokumen</strong> yang dipilih. Cukup lengkapi bagian yang diperlukan, lalu tekan <strong>Rangkai Otomatis</strong>.</p>
            <div id="dynamicKeyPoints" class="grid grid-cols-1 sm:grid-cols-2 gap-2"></div>
          </div>

          <div id="legFactsWrap">
            <div class="flex flex-wrap items-center justify-between gap-1.5 mb-1">
              <label id="legFactsLabel" for="legFacts" class="text-[11px] font-semibold text-slate-600">Duduk Perkara / Kronologi / Pokok Kesepakatan (Posita):</label>
              <button type="button" onclick="composeFromKeyPoints('facts')" class="px-2.5 py-1 rounded-lg bg-[#27351e] hover:bg-[#384b2c] text-[#f6e27a] text-[10px] font-extrabold shadow-sm">✨ Proses Posita</button>
            </div>
            <textarea id="legFacts" rows="5" placeholder="Tulis kronologi kejadian, tanggal penting, perjanjian yang dilanggar, atau klik ✨ Proses Posita untuk merangkai otomatis dari poin di atas..." class="w-full rounded-xl border border-[#d6d3c4] p-2.5 text-xs leading-relaxed focus:outline-none focus:ring-2 focus:ring-[#435733]/40 custom-scroll"></textarea>
          </div>

          <div id="legPetitumWrap">
            <div class="flex flex-wrap items-center justify-between gap-1.5 mb-1">
              <label id="legPetitumLabel" for="legPetitum" class="text-[11px] font-semibold text-slate-600">Tuntutan / Petitum / Klausul Tambahan (1 poin per baris):</label>
              <button type="button" onclick="composeFromKeyPoints('petitum')" class="px-2.5 py-1 rounded-lg bg-[#27351e] hover:bg-[#384b2c] text-[#f6e27a] text-[10px] font-extrabold shadow-sm">✨ Proses Petitum</button>
            </div>
            <textarea id="legPetitum" rows="4" placeholder="Klik ✨ Proses Petitum untuk mengisi rincian tuntutan/hak secara otomatis dari poin &amp; kalkulator di atas..." class="w-full rounded-xl border border-[#d6d3c4] p-2.5 text-xs leading-relaxed focus:outline-none focus:ring-2 focus:ring-[#435733]/40 custom-scroll"></textarea>
          </div>

          <div>
            <div class="flex flex-wrap items-center justify-between gap-1.5 mb-1">
              <label for="legExtra" class="text-[11px] font-semibold text-slate-600">Catatan Hukum / Pasal Khusus / Permintaan Tambahan (Opsional):</label>
              <button type="button" onclick="composeFromKeyPoints('extra')" class="px-2.5 py-1 rounded-lg bg-[#27351e] hover:bg-[#384b2c] text-[#f6e27a] text-[10px] font-extrabold shadow-sm">✨ Proses Pasal</button>
            </div>
            <input id="legExtra" type="text" placeholder="Klik ✨ Proses Pasal untuk mengisi dasar hukum &amp; pasal otomatis..." class="w-full rounded-xl border border-[#d6d3c4] px-2.5 py-2 text-xs">
          </div>

          <!-- Dedicated Multi-File Reference Document Uploader (Perjanjian / Akta / Somasi) -->
          <div class="rounded-xl border-2 border-dashed border-[#435733]/50 bg-[#f4f6ef] p-3 space-y-2">
            <div class="flex items-center justify-between gap-2">
              <span class="text-[11px] font-extrabold text-[#1c2419] flex items-center gap-1.5">
                <i data-lucide="paperclip" class="w-3.5 h-3.5 text-[#2f3e24]"></i>
                Lampirkan Dokumen Sumber (Perjanjian, Akta, Somasi, Putusan)
              </span>
              <label class="cursor-pointer px-2.5 py-1 rounded-lg bg-[#27351e] hover:bg-[#384b2c] text-[#f6e27a] text-[10px] font-bold shrink-0">
                + Pilih File
                <input id="legalRefFileInput" type="file" multiple accept=".pdf,.docx,.doc,.jpg,.jpeg,.png,.txt,.md" class="hidden" onchange="handleLegalRefFiles(this.files); this.value='';">
              </label>
            </div>
            <p class="text-[10px] text-slate-600 leading-snug">Bisa unggah lebih dari 1 file (PDF, Word .docx, JPG/PNG OCR, TXT). Seluruh isi dokumen otomatis dibaca &amp; diolah bersama oleh AI Gemini saat penyusunan.</p>
            <div id="legalRefList" class="space-y-1.5 max-h-36 overflow-y-auto custom-scroll"></div>
          </div>

          <!-- Dynamic Evidence Table -->
          <div class="rounded-xl border border-[#d6d3c4] bg-[#f8f7f2] p-3 space-y-2">
            <div class="flex items-center justify-between">
              <span class="text-[11px] font-extrabold text-[#27351e]">Daftar Alat Bukti / Lampiran</span>
              <button type="button" onclick="addEvidenceRow()" class="px-2 py-1 rounded-lg bg-[#27351e] text-[#f6e27a] text-[10px] font-bold">+ Tambah Bukti</button>
            </div>
            <div id="evidenceRows" class="space-y-1.5 max-h-48 overflow-y-auto custom-scroll"></div>
          </div>

        </div>

        <!-- Panel Kontrol Tipografi, Bahasa & AI (Selalu Tampil termasuk Mode SKK) -->
        <div id="legalCardActions" class="bg-white rounded-2xl border border-[#d6d3c4] shadow-sm p-4 space-y-3">
          <!-- Typography quick selectors for Legal -->
          <div class="grid grid-cols-3 gap-2 pt-1">
            <div>
              <label for="legFont" class="block text-[10px] font-semibold text-slate-600 mb-0.5">Font</label>
              <select id="legFont" onchange="applyLegalTypography()" class="w-full rounded-lg border border-[#d6d3c4] bg-[#f8f7f2] px-2 py-1.5 text-[11px]">
                <option value="'Times New Roman', Times, serif" selected>Times New Roman</option>
                <option value="Georgia, serif">Georgia</option>
                <option value="Calibri, Arial, sans-serif">Calibri</option>
                <option value="Arial, sans-serif">Arial</option>
              </select>
            </div>
            <div>
              <label for="legSize" class="block text-[10px] font-semibold text-slate-600 mb-0.5">Ukuran</label>
              <select id="legSize" onchange="applyLegalTypography()" class="w-full rounded-lg border border-[#d6d3c4] bg-[#f8f7f2] px-2 py-1.5 text-[11px]">
                <option value="11">11 pt</option>
                <option value="12" selected>12 pt</option>
                <option value="13">13 pt</option>
              </select>
            </div>
            <div>
              <label for="legSpacing" class="block text-[10px] font-semibold text-slate-600 mb-0.5">Spasi</label>
              <select id="legSpacing" onchange="applyLegalTypography()" class="w-full rounded-lg border border-[#d6d3c4] bg-[#f8f7f2] px-2 py-1.5 text-[11px]">
                <option value="1.15">1.15</option>
                <option value="1.5" selected>1.5</option>
                <option value="2">2.0</option>
              </select>
            </div>
          </div>

          <!-- Bahasa & Terjemahan Output Dokumen Hukum -->
          <div class="flex flex-wrap items-center gap-2 pt-1">
            <div class="flex-1 min-w-[160px]">
              <label for="legLang" class="block text-[10px] font-semibold text-slate-600 mb-0.5">Bahasa Hasil / Terjemahan</label>
              <select id="legLang" class="w-full rounded-lg border border-[#d6d3c4] bg-[#f8f7f2] px-2 py-1.5 text-[11px] font-semibold">
                <option value="id">Bahasa Indonesia (Asli / KBBI)</option>
                <option value="en">English (International Legal)</option>
                <option value="ar">Bahasa Arab (العربية)</option>
                <option value="ja">Bahasa Jepang (日本語)</option>
                <option value="zh">Bahasa Mandarin (中文)</option>
                <option value="fr">Bahasa Prancis (Français)</option>
                <option value="de">Bahasa Jerman (Deutsch)</option>
                <option value="es">Bahasa Spanyol (Español)</option>
              </select>
            </div>
            <button type="button" onclick="translateLegalWithAI()" class="mt-3.5 px-3 py-1.5 rounded-lg bg-[#27351e] hover:bg-[#384b2c] text-[#f6e27a] text-[11px] font-bold shrink-0">
              🌐 Terjemahkan AI
            </button>
          </div>

                    <!-- Dual Action Buttons -->
          <div class="grid grid-cols-1 sm:grid-cols-2 gap-2 pt-1">
            <button type="button" onclick="generateLegalDoc()" class="py-3 rounded-xl tni-camo-bar hover:opacity-95 text-[#f6e27a] border border-[#d4af37]/60 font-extrabold text-xs shadow-md flex items-center justify-center gap-1.5 transition">
              <i data-lucide="zap" class="w-4 h-4"></i>
              Susun Instan (Template)
            </button>
            <button type="button" onclick="enhanceLegalWithAI()" class="py-3 rounded-xl bg-gradient-to-r from-[#d4af37] to-[#b89226] hover:opacity-95 text-[#161f12] font-extrabold text-xs shadow-md flex items-center justify-center gap-1.5 transition">
              <i data-lucide="sparkles" class="w-4 h-4"></i>
              Sempurnakan AI
            </button>
          </div>
          <div id="legalStatusNote" class="hidden text-[11px] text-[#27351e] bg-[#ecebe2] border border-[#d6d3c4] rounded-xl px-3 py-2 font-medium"></div>
        </div>

      </div>

      <!-- Right Legal Preview Panel -->
      <div class="xl:col-span-7 space-y-4">
        <div class="bg-white rounded-2xl border border-[#d6d3c4] p-3.5 shadow-sm flex flex-wrap items-center justify-between gap-2">
          <div class="flex flex-wrap items-center gap-2 text-xs">
            <span class="px-2.5 py-1 rounded-lg bg-[#ecebe2] text-[#1c2419] font-semibold">Kata: <strong id="legStatWords">0</strong></span>
            <span class="px-2.5 py-1 rounded-lg bg-amber-50 text-amber-900 font-semibold">Bukti: <strong id="legStatEvidence">0</strong></span>
            <span id="legModeBadge" class="px-2.5 py-1 rounded-lg bg-emerald-50 text-emerald-800 font-bold">Template Siap</span>
          </div>
          <div class="flex flex-wrap items-center gap-1.5">
            <button type="button" onclick="exportLegalWord()" class="px-3 py-1.5 rounded-lg bg-blue-700 hover:bg-blue-800 text-white text-xs font-bold flex items-center gap-1"><i data-lucide="file-down" class="w-3.5 h-3.5"></i> Word</button>
            <button type="button" onclick="exportLegalPDF()" class="px-3 py-1.5 rounded-lg bg-rose-700 hover:bg-rose-800 text-white text-xs font-bold flex items-center gap-1"><i data-lucide="printer" class="w-3.5 h-3.5"></i> PDF</button>
            <button type="button" onclick="openPptModal('legal')" class="px-3 py-1.5 rounded-lg bg-[#d4af37] hover:bg-[#c29e2f] text-[#161f12] text-xs font-black flex items-center gap-1"><i data-lucide="presentation" class="w-3.5 h-3.5"></i> PPT</button>
            <button type="button" onclick="copyLegalDoc()" class="px-2.5 py-1.5 rounded-lg bg-[#ecebe2] hover:bg-[#dfddd0] text-[#1c2419] text-xs font-bold" title="Salin Teks"><i data-lucide="copy" class="w-3.5 h-3.5"></i></button>
          </div>
        </div>

        <div class="bg-[#e3e2d8] rounded-2xl p-3 sm:p-5 overflow-x-auto border border-[#cbc8b8]">
          <div id="legalPrintArea" class="paper-sheet rounded-sm p-7 sm:p-11" contenteditable="true" spellcheck="false" style="font-family:'Times New Roman',Times,serif;font-size:12pt;line-height:1.5;"></div>
        </div>

        <p class="text-[11px] text-slate-600 bg-white/80 border border-[#d6d3c4] rounded-xl px-3.5 py-2.5 leading-relaxed">
          <strong>Catatan Praktik:</strong> Seluruh draf disusun sebagai referensi kerja berdasarkan struktur umum repositori <em>Surat Praktek Persidangan Lengkap</em>. Harap periksa kembali pasal, tenggat waktu, yurisdiksi, dan fakta perkara bersama advokat/penasihat hukum sebelum pengajuan resmi ke pengadilan atau penandatanganan.
        </p>
      </div>
    </section>

    <!-- ======================= VIEW: DOKUMEN UMUM ======================= -->
    <section id="viewProcessor" class="hidden grid grid-cols-1 xl:grid-cols-12 gap-5 items-start">
      <div class="xl:col-span-5 space-y-4">
        <div class="rounded-2xl p-4 tni-camo-bar text-white shadow-md border-l-4 border-[#d4af37] flex items-start justify-between gap-3">
          <div>
            <div class="flex items-center gap-2">
              <i data-lucide="shield-check" class="w-4 h-4 text-[#d4af37]"></i>
              <span class="text-sm font-bold">Mode Dokumen Umum (SLI-2023)</span>
            </div>
            <p class="text-xs text-[#e2e7d5] mt-1 leading-relaxed">
              Unggah PDF, Word (.docx), atau JPG/PNG. Disusun ulang rapi sesuai Pedoman SLI-2023 Badan Bahasa &amp; KBBI VI atau diterjemahkan oleh AI Gemini.
            </p>
          </div>
          <span class="px-2.5 py-1 rounded-full text-[10px] font-black bg-[#d4af37] text-[#161f12] shrink-0">UMUM</span>
        </div>

        <div class="bg-white rounded-2xl border border-[#d6d3c4] p-4 shadow-sm space-y-3">
          <div class="flex items-center justify-between gap-2">
            <h2 class="text-sm font-bold text-[#1c2419] flex items-center gap-2">
              <i data-lucide="folder-open" class="w-4 h-4 text-[#2f3e24]"></i>
              1. Pilih Kategori, Jenis &amp; Kop Dokumen
            </h2>
            <span id="genCodeBadge" class="px-2 py-0.5 rounded-full text-[10px] font-bold bg-[#ecebe2] text-[#27351e] border border-[#c5cdb5]">Kode: BA-01</span>
          </div>

          <div class="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
            <div>
              <label for="genCat" class="block text-[11px] font-semibold text-slate-600 mb-1">Kategori Dokumen Umum</label>
              <select id="genCat" onchange="onGenCatChange()" class="w-full rounded-xl border border-[#d6d3c4] bg-[#f8f7f2] px-2.5 py-2 text-xs font-medium">
                <option value="berita_acara">Berita Acara (BA)</option>
                <option value="surat_resmi">Surat Resmi &amp; Korespondensi (SR)</option>
                <option value="pernyataan_kuasa">Surat Pernyataan &amp; Kuasa Umum (SP)</option>
                <option value="keterangan">Surat Keterangan &amp; Rekomendasi (SK)</option>
                <option value="sdm_org">Administrasi SDM &amp; Organisasi (SDM)</option>
                <option value="publikasi">Makalah, Laporan &amp; Publikasi (ML)</option>
              </select>
            </div>
            <div>
              <label for="genTpl" class="block text-[11px] font-semibold text-slate-600 mb-1">Jenis Dokumen Umum</label>
              <select id="genTpl" onchange="onGenTplChange()" class="w-full rounded-xl border border-[#d6d3c4] bg-[#f8f7f2] px-2.5 py-2 text-xs font-medium">
                <option value="ba_rapat">1. Berita Acara Rapat / Musyawarah</option>
                <option value="ba_serah_terima">2. Berita Acara Serah Terima (BAST)</option>
                <option value="ba_pemeriksaan">3. Berita Acara Pemeriksaan / Verifikasi</option>
                <option value="ba_kejadian">4. Berita Acara Kejadian / Klarifikasi</option>
                <option value="ba_kehilangan">5. Berita Acara Kehilangan / Kerusakan</option>
              </select>
            </div>
          </div>

          <div id="genTplInfo" class="rounded-xl bg-[#f4f6ef] border border-[#c5cdb5] px-3 py-2 text-[11px] text-[#27351e] leading-relaxed"><strong>Berita Acara · Berita Acara Rapat / Musyawarah</strong><br><span class="text-slate-600">Struktur: Kop Surat → Judul &amp; Nomor → Hari/Tanggal/Tempat/Pimpinan → Daftar Hadir → Pokok Pembahasan → Kesimpulan/Keputusan → Tanda Tangan</span></div>

          <!-- Kop Surat & Mode Blangko Kosong (Dokumen Umum) -->
          <div class="rounded-xl bg-[#f4f6ef] border border-[#c5cdb5] p-3 space-y-2">
            <div class="flex flex-wrap items-center justify-between gap-2">
              <label class="flex items-center gap-2 cursor-pointer text-[11px] font-extrabold text-[#1c2419]">
                <input id="genUseKopSurat" type="checkbox" onchange="toggleGenKopSurat()" class="w-4 h-4 accent-[#27351e]">
                Gunakan Kop Surat / Instansi
              </label>
              <label class="flex items-center gap-1.5 cursor-pointer text-[10px] font-bold text-amber-900 bg-amber-50 border border-amber-200 px-2 py-0.5 rounded-lg">
                <input id="genUseBlangkoMode" type="checkbox" onchange="syncBlangkoFromGeneral()" class="accent-[#27351e]">
                Mode Blangko Kosong
              </label>
            </div>
            <div id="genKopSuratFields" class="hidden space-y-1.5 pt-1">
              <div class="grid grid-cols-1 sm:grid-cols-2 gap-1.5">
                <input id="genKopName" type="text" oninput="syncKopFromGeneral()" placeholder="Nama Instansi / Perusahaan / Organisasi" class="w-full rounded-lg border border-[#d6d3c4] bg-white px-2.5 py-1.5 text-[11px] font-semibold">
                <input id="genKopTagline" type="text" oninput="syncKopFromGeneral()" placeholder="Sub-judul / Unit Kerja / Bidang" class="w-full rounded-lg border border-[#d6d3c4] bg-white px-2.5 py-1.5 text-[11px]">
              </div>
              <input id="genKopAddr" type="text" oninput="syncKopFromGeneral()" placeholder="Alamat lengkap instansi / kantor..." class="w-full rounded-lg border border-[#d6d3c4] bg-white px-2.5 py-1.5 text-[11px]">
              <input id="genKopContact" type="text" oninput="syncKopFromGeneral()" placeholder="Telp / Email / Website" class="w-full rounded-lg border border-[#d6d3c4] bg-white px-2.5 py-1.5 text-[11px]">
              <div class="grid grid-cols-2 gap-1.5 items-center">
                <div class="flex items-center gap-1">
                  <label class="flex-1 cursor-pointer text-center px-2 py-1.5 rounded-lg bg-white border border-dashed border-[#435733] text-[10px] font-bold text-[#27351e] hover:bg-[#ecebe2]">
                    <span id="genKopLogoLabel">Logo Kiri</span>
                    <input type="file" accept="image/*" class="hidden" onchange="handleKopLogo(this)">
                  </label>
                  <button type="button" id="genKopLogoLeftClear" onclick="clearKopLogo('left')" class="hidden px-1.5 py-1.5 rounded-lg bg-rose-50 border border-rose-200 text-rose-700 text-[10px] font-bold" title="Hapus Logo Kiri">✕</button>
                </div>
                <div class="flex items-center gap-1">
                  <label class="flex-1 cursor-pointer text-center px-2 py-1.5 rounded-lg bg-white border border-dashed border-[#435733] text-[10px] font-bold text-[#27351e] hover:bg-[#ecebe2]">
                    <span id="genKopLogoRightLabel">Logo Kanan</span>
                    <input type="file" accept="image/*" class="hidden" onchange="handleKopLogoRight(this)">
                  </label>
                  <button type="button" id="genKopLogoRightClear" onclick="clearKopLogo('right')" class="hidden px-1.5 py-1.5 rounded-lg bg-rose-50 border border-rose-200 text-rose-700 text-[10px] font-bold" title="Hapus Logo Kanan">✕</button>
                </div>
              </div>
              <details class="rounded-lg bg-white border border-[#d6d3c4] px-2.5 py-1.5">
                <summary class="cursor-pointer text-[10px] font-bold text-[#27351e]">Atur Font, Ukuran &amp; Spasi Tiap Baris Kop</summary>
                <div id="kopFieldStylesGeneral" class="pt-2 space-y-1.5"></div>
              </details>
              <div class="flex flex-wrap items-center justify-between gap-2 pt-1">
                <span class="text-[10px] font-bold text-[#27351e]">Perataan Teks Header Kop:</span>
                <div class="flex items-center gap-1">
                  <button type="button" data-kop-align="left" onclick="setKopAlign('left')" class="kop-align-btn px-2.5 py-1 rounded-lg text-[10px] font-bold bg-[#27351e] text-[#f6e27a] border border-[#27351e]">Rata Kiri</button>
                  <button type="button" data-kop-align="center" onclick="setKopAlign('center')" class="kop-align-btn px-2.5 py-1 rounded-lg text-[10px] font-bold bg-white text-[#1c2419] border border-[#c5cdb5]">Tengah</button>
                  <button type="button" data-kop-align="right" onclick="setKopAlign('right')" class="kop-align-btn px-2.5 py-1 rounded-lg text-[10px] font-bold bg-white text-[#1c2419] border border-[#c5cdb5]">Rata Kanan</button>
                </div>
              </div>
              <div class="flex flex-wrap items-center justify-between gap-2 pt-1.5 mt-1 border-t border-[#d6d3c4]">
                <label class="flex items-center gap-2 cursor-pointer text-[10.5px] font-extrabold text-[#1c2419]">
                  <input id="genKopStandby" type="checkbox" onchange="toggleGenKopStandby()" class="w-4 h-4 accent-[#27351e]">
                  <span>Standby (Selalu Terisi &amp; Tersimpan)</span>
                </label>
                <span id="genKopStandbyBadge" class="hidden px-2 py-0.5 rounded-full text-[9.5px] font-bold bg-emerald-100 text-emerald-800 border border-emerald-300">● Standby Aktif</span>
              </div>
            </div>
          </div>

          <div class="grid grid-cols-1 sm:grid-cols-3 gap-2">
            <div>
              <label for="genDocNumber" class="block text-[11px] font-semibold text-slate-600 mb-1">Nomor Dokumen / Surat</label>
              <input id="genDocNumber" type="text" placeholder="mis. 012/BA/I/2027" class="w-full rounded-xl border border-[#d6d3c4] bg-white px-2.5 py-1.5 text-xs">
            </div>
            <div>
              <label for="genCity" class="block text-[11px] font-semibold text-slate-600 mb-1">Kota Pembuatan</label>
              <input id="genCity" type="text" placeholder="mis. Tangerang" class="w-full rounded-xl border border-[#d6d3c4] bg-white px-2.5 py-1.5 text-xs">
            </div>
            <div>
              <label for="genDate" class="block text-[11px] font-semibold text-slate-600 mb-1">Tanggal Dokumen</label>
              <input id="genDate" type="date" class="w-full rounded-xl border border-[#d6d3c4] bg-white px-2.5 py-1.5 text-xs">
            </div>
          </div>

          <div id="genDynamicFieldsWrap" class="rounded-xl bg-[#f8f7f2] border border-[#d6d3c4] p-3 space-y-2.5">
            <div class="flex items-center justify-between gap-2">
              <span id="genDynamicTitle" class="text-[11px] font-extrabold text-[#27351e]">Isian Khusus Sesuai Jenis Dokumen</span>
              <span class="text-[9.5px] font-bold px-2 py-0.5 rounded-full bg-[#ecebe2] text-[#435733]">Otomatis</span>
            </div>
            <div id="genDynamicFields" class="grid grid-cols-1 sm:grid-cols-2 gap-2"></div>
          </div>
        </div>

        <div class="bg-white rounded-2xl border border-[#d6d3c4] p-4 shadow-sm space-y-3.5">
          <h2 class="text-sm font-bold text-[#1c2419] flex items-center gap-2">
            <i data-lucide="sliders-horizontal" class="w-4 h-4 text-[#2f3e24]"></i>
            2. Standar, Gaya Bahasa &amp; Tipografi
          </h2>

          <div>
            <label class="block text-[11px] font-semibold text-slate-600 mb-1.5">Gaya Bahasa Output</label>
            <div class="grid grid-cols-3 gap-2">
              <button type="button" data-tone="formal" onclick="setTone('formal')" class="tone-btn py-2 rounded-xl text-xs font-bold bg-[#27351e] text-[#f6e27a] border border-[#27351e]">Formal</button>
              <button type="button" data-tone="semiformal" onclick="setTone('semiformal')" class="tone-btn py-2 rounded-xl text-xs font-semibold bg-[#f4f3ec] text-slate-700 border border-[#d6d3c4]">Semi Formal</button>
              <button type="button" data-tone="informal" onclick="setTone('informal')" class="tone-btn py-2 rounded-xl text-xs font-semibold bg-[#f4f3ec] text-slate-700 border border-[#d6d3c4]">Informal</button>
            </div>
          </div>

          <div class="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
            <div>
              <label for="writingStandard" class="block text-[11px] font-semibold text-slate-600 mb-1">Standar Penulisan</label>
              <select id="writingStandard" onchange="onStandardChange()" class="w-full rounded-xl border border-[#d6d3c4] bg-[#f8f7f2] px-2.5 py-2 text-xs font-medium">
                <option value="SLI-2023 (Badan Bahasa)" selected>Pedoman Makalah SLI-2023 (Badan Bahasa)</option>
                <option value="EYD V / KBBI VI">EYD V / KBBI VI (Resmi ID)</option>
                <option value="Tata Naskah Dinas RI">Tata Naskah Dinas / Surat Resmi</option>
                <option value="APA 7th Edition">APA 7th Edition</option>
                <option value="Legal Drafting Standard">Legal Drafting (Kontrak/UU)</option>
              </select>
            </div>
            <div>
              <label for="targetLang" class="block text-[11px] font-semibold text-slate-600 mb-1">Bahasa Hasil</label>
              <select id="targetLang" class="w-full rounded-xl border border-[#d6d3c4] bg-[#f8f7f2] px-2.5 py-2 text-xs font-medium">
                <option value="id">Bahasa Indonesia (KBBI)</option>
                <option value="en">English (International)</option>
                <option value="ar">Bahasa Arab (العربية)</option>
                <option value="ja">Bahasa Jepang (日本語)</option>
                <option value="zh">Bahasa Mandarin (中文)</option>
                <option value="fr">Bahasa Prancis</option>
                <option value="de">Bahasa Jerman</option>
                <option value="es">Bahasa Spanyol</option>
              </select>
            </div>
          </div>

          <div class="grid grid-cols-3 gap-2">
            <div>
              <label for="fontFamily" class="block text-[11px] font-semibold text-slate-600 mb-1">Font</label>
              <select id="fontFamily" onchange="applyTypography()" class="w-full rounded-xl border border-[#d6d3c4] bg-[#f8f7f2] px-2 py-2 text-xs">
                <option value="'Times New Roman', Times, serif" selected>Times New Roman</option>
                <option value="Calibri, Arial, sans-serif">Calibri</option>
                <option value="Arial, sans-serif">Arial</option>
                <option value="Georgia, serif">Georgia</option>
                <option value="Garamond, serif">Garamond</option>
              </select>
            </div>
            <div>
              <label for="fontSize" class="block text-[11px] font-semibold text-slate-600 mb-1">Ukuran</label>
              <select id="fontSize" onchange="applyTypography()" class="w-full rounded-xl border border-[#d6d3c4] bg-[#f8f7f2] px-2 py-2 text-xs">
                <option value="10">10 pt</option>
                <option value="11">11 pt</option>
                <option value="12" selected>12 pt</option>
                <option value="13">13 pt</option>
                <option value="14">14 pt</option>
              </select>
            </div>
            <div>
              <label for="lineSpacing" class="block text-[11px] font-semibold text-slate-600 mb-1">Spasi</label>
              <select id="lineSpacing" onchange="applyTypography()" class="w-full rounded-xl border border-[#d6d3c4] bg-[#f8f7f2] px-2 py-2 text-xs">
                <option value="1.15">1.15</option>
                <option value="1.5" selected>1.5</option>
                <option value="2">2.0</option>
              </select>
            </div>
          </div>

          <button id="processBtn" type="button" onclick="processDocument()" class="w-full py-3 rounded-xl tni-camo-bar hover:opacity-95 text-[#f6e27a] border border-[#d4af37]/60 font-extrabold text-sm shadow-md flex items-center justify-center gap-2 transition">
            <i data-lucide="wand-2" class="w-4 h-4"></i>
            <span id="processBtnLabel">Proses &amp; Susun Ulang Rapi</span>
          </button>

          <div id="processNote" class="hidden text-[11px] text-[#27351e] bg-[#ecebe2] border border-[#d6d3c4] rounded-xl px-3 py-2 font-medium"></div>
        </div>

        <div class="bg-white rounded-2xl border border-[#d6d3c4] p-4 shadow-sm space-y-2">
          <div class="flex items-center justify-between">
            <h3 class="text-xs font-bold uppercase tracking-wider text-[#27351e]">Log Audit KBBI &amp; SLI-2023</h3>
            <span id="auditBadge" class="text-[10px] font-bold px-2 py-0.5 rounded-full bg-[#ecebe2] text-[#27351e]">Siap</span>
          </div>
          <div id="auditList" class="text-xs text-slate-600 max-h-44 overflow-y-auto custom-scroll space-y-1">
            <p class="italic text-slate-400">Hasil koreksi typo, cetak miring asing, dan audit SLI-2023 akan tampil di sini.</p>
          </div>
        </div>
      </div>

      <div class="xl:col-span-7 space-y-4">
        <div class="bg-white rounded-2xl border border-[#d6d3c4] p-3.5 shadow-sm flex flex-wrap items-center justify-between gap-2">
          <div class="flex flex-wrap items-center gap-2 text-xs">
            <span class="px-2.5 py-1 rounded-lg bg-[#ecebe2] text-[#1c2419] font-semibold">Kata: <strong id="statWords">0</strong></span>
            <span class="px-2.5 py-1 rounded-lg bg-emerald-50 text-emerald-800 font-semibold">Typo: <strong id="statTypos">0</strong></span>
            <span class="px-2.5 py-1 rounded-lg bg-amber-50 text-amber-900 font-semibold">Miring: <strong id="statItalics">0</strong></span>
          </div>
          <div class="flex flex-wrap items-center gap-1.5">
            <button type="button" onclick="exportWord()" class="px-3 py-1.5 rounded-lg bg-blue-700 hover:bg-blue-800 text-white text-xs font-bold flex items-center gap-1"><i data-lucide="file-down" class="w-3.5 h-3.5"></i> Word</button>
            <button type="button" onclick="exportPDF()" class="px-3 py-1.5 rounded-lg bg-rose-700 hover:bg-rose-800 text-white text-xs font-bold flex items-center gap-1"><i data-lucide="printer" class="w-3.5 h-3.5"></i> PDF</button>
            <button type="button" onclick="openPptModal('general')" class="px-3 py-1.5 rounded-lg bg-[#d4af37] hover:bg-[#c29e2f] text-[#161f12] text-xs font-black flex items-center gap-1"><i data-lucide="presentation" class="w-3.5 h-3.5"></i> PPT</button>
            <button type="button" onclick="copyDoc()" class="px-2.5 py-1.5 rounded-lg bg-[#ecebe2] hover:bg-[#dfddd0] text-[#1c2419] text-xs font-bold"><i data-lucide="copy" class="w-3.5 h-3.5"></i></button>
          </div>
        </div>

        <div class="bg-[#e3e2d8] rounded-2xl p-3 sm:p-5 overflow-x-auto border border-[#cbc8b8]">
          <div id="printArea" class="paper-sheet rounded-sm p-8 sm:p-12" contenteditable="true" spellcheck="false" style="font-family:'Times New Roman',Times,serif;font-size:12pt;line-height:1.5;">
            <div style="text-align:center;border-bottom:2.5px double #182214;padding-bottom:12px;margin-bottom:16px;">
              <p style="text-align:center;font-size:0.78em;letter-spacing:0.16em;text-transform:uppercase;color:#435733;margin-bottom:4px;">@DOELPRO STUDIO v5.1 · MASTER DRIVE EDITION</p>
              <h1>DOKUMEN UMUM &amp; TERJEMAHAN RESMI</h1>
              <p style="text-align:center;font-size:10pt;color:#475569;margin-top:4px;">Standar: <strong>Pedoman Makalah SLI-2023 (Badan Bahasa)</strong> · TNR 12 pt · Spasi 1,5 · A4</p>
            </div>
            <h2>I. PENDAHULUAN</h2>
            <p>Unggah file PDF, Word (.docx), atau JPG/PNG di panel kiri lalu tekan <strong>Proses &amp; Susun Ulang Rapi</strong>. Untuk penulisan ulang atau terjemahan penuh oleh AI, aktifkan kunci Gemini gratis pada tombol <strong>AI Engine</strong>.</p>
          </div>
        </div>
      </div>
    </section>

    <!-- ======================= VIEW: PROPOSAL & RAB ======================= -->
    <!-- ==================== TAB: GABUNG & ARSIP DOKUMEN ==================== -->
    <section id="viewBundle" class="hidden grid grid-cols-1 xl:grid-cols-12 gap-5 items-start">
      <div class="xl:col-span-5 space-y-4">
        <div class="rounded-2xl p-4 tni-camo-bar text-white shadow-md border-l-4 border-[#d4af37] flex items-start justify-between gap-3">
          <div>
            <div class="flex items-center gap-2">
              <i data-lucide="layers" class="w-4 h-4 text-[#d4af37]"></i>
              <span class="text-sm font-bold">Pusat Gabung &amp; Arsip Dokumen</span>
            </div>
            <p class="text-xs text-[#e2e7d5] mt-1 leading-relaxed">
              Unggah dokumen terpisah satu per satu, pilih <strong>Pertahankan Asli</strong> atau <strong>Rapihkan Dokumen</strong> di tiap file, lalu simpan sebagai <strong>Arsip</strong> atau gabungkan menjadi 1 dokumen utuh.
            </p>
          </div>
          <span class="px-2.5 py-1 rounded-full text-[10px] font-black bg-[#d4af37] text-[#161f12] shrink-0">ARSIP</span>
        </div>

        <div class="bg-white rounded-2xl border border-[#d6d3c4] p-4 shadow-sm space-y-3">
          <div class="flex items-center justify-between gap-2">
            <h2 class="text-sm font-bold text-[#1c2419] flex items-center gap-2">
              <i data-lucide="file-plus-2" class="w-4 h-4 text-[#2f3e24]"></i>
              1. Tambah Dokumen (Satu per Satu)
            </h2>
            <button type="button" onclick="addManualBundleItem()" class="text-[11px] font-bold px-2.5 py-1 rounded-md bg-[#ecebe2] text-[#27351e] hover:bg-[#dfddd0]">+ Teks Manual</button>
          </div>

          <div id="bundleDropZone" onclick="document.getElementById('bundleFileInput').click()" class="border-2 border-dashed border-[#a3ab95] hover:border-[#2f3e24] rounded-xl p-4 text-center cursor-pointer bg-[#f8f7f2] transition">
            <input id="bundleFileInput" type="file" multiple accept=".docx,.doc,.pdf,.jpg,.jpeg,.png,.txt,.md" class="hidden" onchange="handleBundleFiles(this.files); this.value='';">
            <div class="flex flex-col items-center gap-1">
              <i data-lucide="folder-plus" class="w-6 h-6 text-[#2f3e24]"></i>
              <p class="text-xs font-bold text-[#1c2419]">Unggah PDF, Word (.docx), JPG/PNG, atau TXT</p>
              <p class="text-[11px] text-slate-500">Bisa klik berkali-kali atau pilih banyak file sekaligus</p>
            </div>
          </div>
          <div id="bundleUploadStatus" class="hidden text-[11px] font-semibold px-3 py-2 rounded-xl bg-slate-100 border border-slate-200 text-slate-700"></div>
        </div>

        <div class="bg-white rounded-2xl border border-[#d6d3c4] p-4 shadow-sm space-y-3">
          <div class="flex items-center justify-between">
            <h2 class="text-sm font-bold text-[#1c2419] flex items-center gap-2">
              <i data-lucide="list-checks" class="w-4 h-4 text-[#2f3e24]"></i>
              2. Daftar Dokumen &amp; Pilihan Per File
            </h2>
            <span id="bundleCountBadge" class="px-2 py-0.5 rounded-full text-[10px] font-bold bg-[#ecebe2] text-[#27351e]">0 dok</span>
          </div>
          <div id="bundleItemsList" class="space-y-2.5">
            <p class="text-xs italic text-slate-400 text-center py-4">Belum ada dokumen. Unggah file di atas untuk memulai.</p>
          </div>
        </div>

        <div class="bg-white rounded-2xl border border-[#d6d3c4] p-4 shadow-sm space-y-3.5">
          <h2 class="text-sm font-bold text-[#1c2419] flex items-center gap-2">
            <i data-lucide="sliders-horizontal" class="w-4 h-4 text-[#2f3e24]"></i>
            3. Standar, Gaya Bahasa &amp; Tipografi
          </h2>
          <div>
            <label class="block text-[11px] font-semibold text-slate-600 mb-1.5">Gaya Bahasa Output</label>
            <div class="grid grid-cols-3 gap-2">
              <button type="button" data-btone="formal" onclick="setBundleTone('formal')" class="btone-btn py-2 rounded-xl text-xs font-bold bg-[#27351e] text-[#f6e27a] border border-[#27351e]">Formal</button>
              <button type="button" data-btone="semiformal" onclick="setBundleTone('semiformal')" class="btone-btn py-2 rounded-xl text-xs font-semibold bg-[#f4f3ec] text-slate-700 border border-[#d6d3c4]">Semi Formal</button>
              <button type="button" data-btone="informal" onclick="setBundleTone('informal')" class="btone-btn py-2 rounded-xl text-xs font-semibold bg-[#f4f3ec] text-slate-700 border border-[#d6d3c4]">Informal</button>
            </div>
          </div>
          <div class="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
            <div>
              <label for="bundleWritingStandard" class="block text-[11px] font-semibold text-slate-600 mb-1">Standar Penulisan</label>
              <select id="bundleWritingStandard" onchange="onBundleStandardChange()" class="w-full rounded-xl border border-[#d6d3c4] bg-[#f8f7f2] px-2.5 py-2 text-xs font-medium">
                <option value="SLI-2023 (Badan Bahasa)" selected>Pedoman Makalah SLI-2023 (Badan Bahasa)</option>
                <option value="EYD V / KBBI VI">EYD V / KBBI VI (Resmi ID)</option>
                <option value="Tata Naskah Dinas RI">Tata Naskah Dinas / Surat Resmi</option>
                <option value="APA 7th Edition">APA 7th Edition</option>
                <option value="Legal Drafting Standard">Legal Drafting (Kontrak/UU)</option>
              </select>
            </div>
            <div>
              <label for="bundleTargetLang" class="block text-[11px] font-semibold text-slate-600 mb-1">Bahasa Hasil</label>
              <select id="bundleTargetLang" class="w-full rounded-xl border border-[#d6d3c4] bg-[#f8f7f2] px-2.5 py-2 text-xs font-medium">
                <option value="id">Bahasa Indonesia (KBBI)</option>
                <option value="en">English (International)</option>
                <option value="ar">Bahasa Arab (العربية)</option>
                <option value="ja">Bahasa Jepang (日本語)</option>
                <option value="zh">Bahasa Mandarin (中文)</option>
                <option value="fr">Bahasa Prancis</option>
                <option value="de">Bahasa Jerman</option>
                <option value="es">Bahasa Spanyol</option>
              </select>
            </div>
          </div>
          <div class="grid grid-cols-3 gap-2">
            <div>
              <label for="bundleFontFamily" class="block text-[11px] font-semibold text-slate-600 mb-1">Font</label>
              <select id="bundleFontFamily" onchange="applyBundleTypography()" class="w-full rounded-xl border border-[#d6d3c4] bg-[#f8f7f2] px-2 py-2 text-xs">
                <option value="'Times New Roman', Times, serif" selected>Times New Roman</option>
                <option value="Calibri, Arial, sans-serif">Calibri</option>
                <option value="Arial, sans-serif">Arial</option>
                <option value="Georgia, serif">Georgia</option>
                <option value="Garamond, serif">Garamond</option>
              </select>
            </div>
            <div>
              <label for="bundleFontSize" class="block text-[11px] font-semibold text-slate-600 mb-1">Ukuran</label>
              <select id="bundleFontSize" onchange="applyBundleTypography()" class="w-full rounded-xl border border-[#d6d3c4] bg-[#f8f7f2] px-2 py-2 text-xs">
                <option value="10">10 pt</option>
                <option value="11">11 pt</option>
                <option value="12" selected>12 pt</option>
                <option value="13">13 pt</option>
                <option value="14">14 pt</option>
              </select>
            </div>
            <div>
              <label for="bundleLineSpacing" class="block text-[11px] font-semibold text-slate-600 mb-1">Spasi</label>
              <select id="bundleLineSpacing" onchange="applyBundleTypography()" class="w-full rounded-xl border border-[#d6d3c4] bg-[#f8f7f2] px-2 py-2 text-xs">
                <option value="1.15">1.15</option>
                <option value="1.5" selected>1.5</option>
                <option value="2">2.0</option>
              </select>
            </div>
          </div>
        </div>

        <div class="bg-white rounded-2xl border border-[#d6d3c4] p-4 shadow-sm space-y-3">
          <h2 class="text-sm font-bold text-[#1c2419] flex items-center gap-2">
            <i data-lucide="archive" class="w-4 h-4 text-[#2f3e24]"></i>
            4. Tindakan Akhir
          </h2>
          <div>
            <label for="bundleNameInput" class="block text-[11px] font-semibold text-slate-600 mb-1">Nama Bundel / Arsip</label>
            <input id="bundleNameInput" type="text" placeholder="mis. Bundel Pemilihan Ketua RT 009" class="w-full rounded-xl border border-[#d6d3c4] bg-[#f8f7f2] px-3 py-2 text-xs font-medium">
          </div>
          <div class="flex flex-wrap gap-3 text-[11px] font-semibold text-[#27351e]">
            <label class="flex items-center gap-1.5 cursor-pointer">
              <input id="bundleUseKop" type="checkbox" class="accent-[#27351e]">
              Sertakan Kop Surat
            </label>
            <label class="flex items-center gap-1.5 cursor-pointer">
              <input id="bundleIncludeToc" type="checkbox" checked class="accent-[#27351e]">
              Sertakan Daftar Isi
            </label>
          </div>
          <div class="grid grid-cols-1 sm:grid-cols-2 gap-2">
            <button type="button" onclick="saveBundleToArchive()" class="py-2.5 px-3 rounded-xl border border-[#27351e] bg-[#f4f6ef] hover:bg-[#e7ecdc] text-[#27351e] font-bold text-xs flex items-center justify-center gap-1.5 transition">
              <i data-lucide="archive" class="w-4 h-4"></i>
              Arsipkan
            </button>
            <button type="button" onclick="mergeBundleToPreview()" class="py-2.5 px-3 rounded-xl bg-[#27351e] hover:bg-[#1f2b17] text-[#f6e27a] font-bold text-xs flex items-center justify-center gap-1.5 shadow transition">
              <i data-lucide="combine" class="w-4 h-4"></i>
              Gabungkan Jadi 1 Dokumen
            </button>
          </div>
          <p id="bundleActionNote" class="hidden text-[11px] font-semibold text-[#27351e] text-center"></p>
        </div>

        <div class="bg-white rounded-2xl border border-[#d6d3c4] p-4 shadow-sm space-y-2.5">
          <div class="flex items-center justify-between">
            <h3 class="text-xs font-bold uppercase tracking-wider text-[#27351e]">Arsip Tersimpan</h3>
            <span id="archiveCountBadge" class="text-[10px] font-bold px-2 py-0.5 rounded-full bg-[#ecebe2] text-[#27351e]">0 arsip</span>
          </div>
          <div id="bundleArchiveList" class="space-y-2 max-h-60 overflow-y-auto custom-scroll">
            <p class="text-[11px] italic text-slate-400">Belum ada arsip tersimpan.</p>
          </div>
        </div>
      </div>

      <div class="xl:col-span-7 space-y-3">
        <div class="bg-white rounded-2xl border border-[#d6d3c4] p-3 shadow-sm flex flex-wrap items-center justify-between gap-2">
          <div class="flex items-center gap-2 text-xs font-bold text-[#27351e]">
            <i data-lucide="file-stack" class="w-4 h-4 text-[#435733]"></i>
            <span>Pratinjau Dokumen Gabungan (A4)</span>
          </div>
          <div class="flex items-center gap-1.5">
            <button type="button" onclick="exportBundleWord()" class="px-2.5 py-1.5 rounded-lg bg-blue-600 hover:bg-blue-700 text-white text-[11px] font-bold">Word</button>
            <button type="button" onclick="exportBundlePdf()" class="px-2.5 py-1.5 rounded-lg bg-rose-600 hover:bg-rose-700 text-white text-[11px] font-bold">PDF</button>
            <button type="button" onclick="window.print()" class="px-2.5 py-1.5 rounded-lg bg-[#27351e] hover:bg-[#1b2514] text-[#f6e27a] text-[11px] font-bold">Cetak</button>
          </div>
        </div>

        <div class="bg-[#e8e6db] rounded-2xl p-3 sm:p-5 border border-[#d6d3c4] overflow-x-auto">
          <div id="bundlePrintArea" class="paper-sheet mx-auto shadow-lg" style="font-family:'Times New Roman', Times, serif;font-size:12pt;line-height:1.5;">
            <div style="text-align:center;border-bottom:2.5px double #182214;padding-bottom:10px;margin-bottom:14px;">
              <h1>GABUNGAN &amp; ARSIP DOKUMEN</h1>
              <p style="text-align:center;font-size:0.85em;color:#475569;">@doelPro Studio · Pusat Gabung &amp; Arsip Dokumen</p>
            </div>
            <p>Unggah dokumen terpisah satu per satu di panel kiri, pilih <strong>Pertahankan Asli</strong> atau <strong>Rapihkan Dokumen</strong> pada masing-masing file, lalu klik <strong>Arsipkan</strong> atau <strong>Gabungkan Jadi 1 Dokumen</strong>.</p>
          </div>
        </div>
      </div>
    </section>

    <section id="viewProposal" class="hidden grid grid-cols-1 xl:grid-cols-12 gap-5 items-start">
      <div class="xl:col-span-4 space-y-4">
        <div class="bg-white rounded-2xl border border-[#d6d3c4] p-4 shadow-sm space-y-3">
          <h2 class="text-sm font-bold text-[#1c2419] flex items-center gap-2 border-b border-[#ecebe2] pb-2">
            <i data-lucide="file-spreadsheet" class="w-4 h-4 text-[#2f3e24]"></i>
            Generator Proposal Lengkap &amp; RAB
          </h2>
          <div>
            <label for="propTitle" class="block text-[11px] font-semibold text-slate-600 mb-1">Judul Proposal</label>
            <input id="propTitle" type="text" value="Pengembangan Sistem Informasi & Digitalisasi Layanan Terpadu" class="w-full rounded-xl border border-[#d6d3c4] px-3 py-2 text-xs">
          </div>
          <div class="grid grid-cols-2 gap-2">
            <div>
              <label for="propCategory" class="block text-[11px] font-semibold text-slate-600 mb-1">Kategori</label>
              <select id="propCategory" class="w-full rounded-xl border border-[#d6d3c4] bg-[#f8f7f2] px-2 py-2 text-xs">
                <option value="teknologi">Teknologi</option>
                <option value="bisnis">Bisnis</option>
                <option value="event">Kegiatan / Event</option>
                <option value="pengadaan">Pengadaan</option>
                <option value="sosial">Sosial / CSR</option>
              </select>
            </div>
            <div>
              <label for="propDuration" class="block text-[11px] font-semibold text-slate-600 mb-1">Durasi</label>
              <input id="propDuration" type="text" value="4 Bulan (16 Minggu)" class="w-full rounded-xl border border-[#d6d3c4] px-2.5 py-2 text-xs">
            </div>
          </div>
          <div class="grid grid-cols-2 gap-2">
            <input id="propOrg" type="text" value="PT Aksara Digital Nusantara" placeholder="Pengusul" class="w-full rounded-xl border border-[#d6d3c4] px-2.5 py-2 text-xs">
            <input id="propClient" type="text" value="Direksi & Tim Manajemen Mitra" placeholder="Penerima" class="w-full rounded-xl border border-[#d6d3c4] px-2.5 py-2 text-xs">
          </div>
          <div class="grid grid-cols-2 gap-2">
            <input id="propBudget" type="number" step="1000000" value="150000000" class="w-full rounded-xl border border-[#d6d3c4] px-2.5 py-2 text-xs font-bold">
            <input id="propLocation" type="text" value="Jakarta Selatan" class="w-full rounded-xl border border-[#d6d3c4] px-2.5 py-2 text-xs">
          </div>
          <textarea id="propGoal" rows="3" class="w-full rounded-xl border border-[#d6d3c4] p-2.5 text-xs">Meningkatkan efisiensi operasional hingga 40%, mempercepat pelaporan real-time, dan mengintegrasikan layanan dalam satu platform terpadu.</textarea>
          <label class="flex items-center justify-between text-xs font-semibold bg-[#f4f3ec] px-3 py-2 rounded-xl border border-[#d6d3c4]">
            <span>Hitung PPN 11%</span>
            <input id="propPpn" type="checkbox" checked onchange="renderRabTable()">
          </label>
          <button type="button" onclick="generateProposal()" class="w-full py-2.5 rounded-xl tni-camo-bar text-[#f6e27a] font-extrabold text-sm border border-[#d4af37]/60 shadow">
            Buat Proposal Lengkap &amp; RAB
          </button>
        </div>

        <div class="bg-white rounded-2xl border border-[#d6d3c4] p-4 shadow-sm">
          <h3 class="text-xs font-bold uppercase tracking-wider text-[#27351e] mb-2">Grafik Alokasi RAB</h3>
          <div class="relative h-56"><canvas id="rabChart"></canvas></div>
        </div>
      </div>

      <div class="xl:col-span-8 space-y-4">
        <div class="bg-white rounded-2xl border border-[#d6d3c4] p-3 shadow-sm flex flex-wrap items-center justify-between gap-2">
          <span class="px-3 py-1 rounded-lg bg-[#ecebe2] text-[#1c2419] text-xs font-extrabold">Grand Total: <span id="propGrandTotalBadge">Rp 0</span></span>
          <div class="flex flex-wrap gap-1.5">
            <button type="button" onclick="exportProposalWord()" class="px-3 py-1.5 rounded-lg bg-blue-700 text-white text-xs font-bold">Word</button>
            <button type="button" onclick="exportProposalPDF()" class="px-3 py-1.5 rounded-lg bg-rose-700 text-white text-xs font-bold">PDF</button>
            <button type="button" onclick="openPptModal('proposal')" class="px-3 py-1.5 rounded-lg bg-[#d4af37] text-[#161f12] text-xs font-black">PPT</button>
          </div>
        </div>

        <div class="bg-white rounded-2xl border border-[#d6d3c4] p-4 shadow-sm">
          <div class="flex items-center justify-between mb-2">
            <h3 class="text-sm font-bold text-[#1c2419]">Tabel RAB Interaktif</h3>
            <button type="button" onclick="addRabRow()" class="px-2.5 py-1 rounded-lg bg-[#ecebe2] text-[#27351e] text-xs font-bold">+ Item</button>
          </div>
          <div class="overflow-x-auto">
            <table class="w-full text-xs border-collapse">
              <thead><tr class="bg-[#ecebe2]"><th class="p-2 border border-[#d6d3c4]">No</th><th class="p-2 border border-[#d6d3c4] text-left">Uraian</th><th class="p-2 border border-[#d6d3c4]">Vol</th><th class="p-2 border border-[#d6d3c4]">Satuan</th><th class="p-2 border border-[#d6d3c4] text-right">Harga</th><th class="p-2 border border-[#d6d3c4] text-right">Jumlah</th><th class="p-2 border border-[#d6d3c4]">Aksi</th></tr></thead>
              <tbody id="rabTableBody"></tbody>
              <tfoot id="rabTableFoot"></tfoot>
            </table>
          </div>
        </div>

        <div class="bg-[#e3e2d8] rounded-2xl p-3 sm:p-5 overflow-x-auto border border-[#cbc8b8]">
          <div id="proposalPreviewSheet" class="paper-sheet rounded-sm p-8 sm:p-12" style="font-family:'Times New Roman',Times,serif;font-size:11.5pt;line-height:1.5;"></div>
        </div>
      </div>
    </section>
  </main>

  <!-- FOOTER TNI EDITION -->
  <footer class="mt-8 tni-camo-bar text-white border-t-2 border-[#d4af37]/70">
    <div class="max-w-[1440px] mx-auto px-4 sm:px-6 py-4 flex flex-col sm:flex-row items-center justify-between gap-2 text-xs">
      <div class="flex items-center gap-2">
        <img src="icon.png" alt="@doelPro" class="w-7 h-7 rounded-full object-cover border border-[#d4af37]/80 shadow-sm bg-[#141414]">
        <div>
          <p class="font-extrabold text-white">@doelPro Studio <span class="text-[#f6e27a]">v5.3 — Master Drive, Auto-Rangkai & PDF</span></p>
          <p class="text-[10px] text-[#dce2ce]">8 Kategori Hukum · Drive Template Library · AI Gemini · Ekspor .docx Asli</p>
        </div>
      </div>
      <p class="text-[11px] text-[#dce2ce]">© 2026 @doelPro Studio v5.0 — Live Auto-Update</p>
    </div>
  </footer>

  <!-- AI API KEY MODAL -->
  <div id="aiModal" class="hidden fixed inset-0 z-50 bg-black/65 backdrop-blur-sm flex items-center justify-center p-4">
    <div class="bg-white rounded-2xl max-w-md w-full overflow-hidden shadow-2xl border border-[#d4af37]/50">
      <div class="tni-camo-bar px-5 py-3.5 text-white flex items-center justify-between">
        <h3 class="text-sm font-bold flex items-center gap-2"><i data-lucide="key-round" class="w-4 h-4 text-[#f6e27a]"></i> Pengaturan AI Engine (Gemini)</h3>
        <button type="button" onclick="closeAiModal()" class="text-white/80 hover:text-white"><i data-lucide="x" class="w-5 h-5"></i></button>
      </div>
      <div class="p-5 space-y-3 text-xs text-slate-700">
        <p class="leading-relaxed">Masukkan <strong>Google Gemini API Key</strong> (gratis dari Google AI Studio) agar penyempurnaan dokumen hukum, terjemahan, &amp; penyusunan ulang PDF berjalan dengan <strong>AI Gemini live</strong>. Kunci disimpan <em>hanya</em> di perangkat Anda sendiri.</p>
        <input id="geminiKeyInput" type="password" placeholder="Tempel API Key Gemini Anda..." class="w-full rounded-xl border border-[#d6d3c4] px-3 py-2.5 text-xs font-mono focus:outline-none focus:ring-2 focus:ring-[#435733]">
        <div class="flex items-center justify-end gap-2 pt-1">
          <button type="button" onclick="clearAiKey()" class="px-3 py-2 rounded-lg bg-slate-100 text-slate-700 font-semibold">Hapus Key</button>
          <button type="button" onclick="saveAiKey()" class="px-4 py-2 rounded-lg tni-camo-bar text-[#f6e27a] font-bold border border-[#d4af37]/60">Simpan &amp; Aktifkan</button>
        </div>
      </div>
    </div>
  </div>

  <!-- PPT MODAL -->
  <div id="pptModal" class="hidden fixed inset-0 z-50 bg-black/70 backdrop-blur-sm flex items-center justify-center p-4">
    <div class="bg-white rounded-2xl max-w-4xl w-full overflow-hidden shadow-2xl flex flex-col max-h-[90vh]">
      <div class="px-5 py-3 border-b border-slate-200 flex items-center justify-between">
        <h3 class="text-sm font-bold">Ringkasan Presentasi (PPT Deck)</h3>
        <div class="flex gap-2">
          <button type="button" onclick="downloadPptDeck()" class="px-3 py-1.5 rounded-lg bg-[#d4af37] text-[#161f12] text-xs font-black">Unduh Deck</button>
          <button type="button" onclick="closePptModal()" class="p-1 text-slate-500"><i data-lucide="x" class="w-5 h-5"></i></button>
        </div>
      </div>
      <div class="p-5 bg-[#e3e2d8] flex-1 overflow-y-auto"><div id="slideStage" class="slide-canvas max-w-3xl mx-auto p-8 flex flex-col justify-between"></div></div>
      <div class="px-5 py-3 border-t flex items-center justify-between text-xs">
        <button type="button" onclick="prevSlide()" class="px-3 py-1.5 rounded-lg border font-semibold">Sebelumnya</button>
        <span id="slideCounter" class="font-bold">1 / 4</span>
        <button type="button" onclick="nextSlide()" class="px-3 py-1.5 rounded-lg tni-camo-bar text-[#f6e27a] font-bold">Selanjutnya</button>
      </div>
    </div>
  </div>

  <div id="toastContainer" class="fixed bottom-5 right-5 z-50 space-y-2 pointer-events-none"></div>

  <script>
    /* =====================================================================
       LEGAL PRACTICE TEMPLATE LIBRARY (Grounded in Google Drive Folder:
       1aINoThTXGNRXHASZ2hU0ji2qo1oeQz2Y — SURAT PRAKTEK PERSIDANGAN LENGKAP)
       ===================================================================== */
    const LEGAL_LIBRARY = {
      pn_perdata: {
        name: 'Pengadilan Negeri — Perdata',
        driveUrl: 'https://drive.google.com/drive/folders/1CZQKH_TNhBV-FVM5Owz6tJIUcWJYC53f',
        defaultCourt: 'Pengadilan Negeri Jakarta Selatan',
        p1Role: 'Penggugat', p2Role: 'Tergugat',
        sample: {
          subject: 'Gugatan Perbuatan Melawan Hukum (PMH)',
          number: '042/PDT.G/2026/PN.Jkt.Sel',
          value: 450000000,
          p1Name: 'Hendra Wijaya', p1Id: '3174011205820004', p1Birth: 'Jakarta, 12 Mei 1982', p1Religion: 'Islam', p1Job: 'Wiraswasta', p1Edu: 'S1 Ekonomi', p1Address: 'Jl. Fatmawati Raya No. 28, Cilandak, Jakarta Selatan', p1Contact: '0812-8800-1122',
          p2Name: 'PT Karya Mandiri Sentosa', p2Id: 'AHU-0049218.AH.01.01', p2Job: 'Perseroan Terbatas / Developer', p2Address: 'Jl. TB Simatupang Kav. 14, Pasar Minggu, Jakarta Selatan',
          cName: 'R. Arif Pratama, S.H., M.H.', cKta: '18.04291/PERADI', cFirm: 'Kantor Hukum Pratama & Rekan', cAddress: 'Gedung Graha Kirana Lt. 5, Jakarta Selatan',
          facts: 'Bahwa pada tanggal 10 Januari 2025, Penggugat telah melakukan pembayaran uang muka sebesar Rp 350.000.000,- kepada Tergugat untuk pembelian 1 (satu) unit ruko sesuai kuitansi dan Surat Pesanan Unit.\nBahwa Tergugat menjanjikan serah terima unit paling lambat 12 (dua belas) bulan sejak tanggal pemesanan, namun hingga gugatan ini diajukan tidak ada pembangunan maupun pengembalian dana.\nBahwa Penggugat telah melayangkan Somasi I dan Somasi II tertanggal 15 September 2026 dan 5 Oktober 2026, namun Tergugat tidak menunjukkan itikad baik.\nBahwa perbuatan Tergugat tersebut memenuhi unsur Perbuatan Melawan Hukum sebagaimana diatur dalam Pasal 1365 KUHPerdata dan menimbulkan kerugian materiil serta immateriil bagi Penggugat.',
          petitum: 'Mengabulkan gugatan Penggugat untuk seluruhnya;\nMenyatakan Tergugat telah melakukan Perbuatan Melawan Hukum (PMH);\nMenghukum Tergugat untuk mengembalikan uang muka dan ganti rugi materiil sebesar Rp 450.000.000,- (empat ratus lima puluh juta rupiah) secara tunai dan seketika;\nMenghukum Tergugat membayar uang paksa (dwangsom) sebesar Rp 1.000.000,- per hari keterlambatan pelaksanaan putusan sejak berkekuatan hukum tetap;\nMembebankan seluruh biaya perkara kepada Tergugat.',
          extra: 'Mohon agar diletakkan sita jaminan (conservatoir beslag) atas aset objek sengketa guna menjamin terpenuhinya gugatan.',
          evidence: [
            { code: 'P-1', title: 'Fotokopi KTP Penggugat', desc: 'Membuktikan kedudukan hukum (legal standing) Penggugat', stamp: 'Ya' },
            { code: 'P-2', title: 'Surat Pesanan & Kuitansi Pembayaran Rp 350.000.000', desc: 'Membuktikan hubungan hukum dan setoran dana', stamp: 'Ya' },
            { code: 'P-3', title: 'Salinan Somasi I & II beserta Bukti Kirim', desc: 'Membuktikan Penggugat telah memberi teguran resmi', stamp: 'Ya' }
          ]
        },
        templates: [
          { id: 'pmh', name: '1. Gugatan Perbuatan Melawan Hukum (PMH)', ref: '1. Gugatan Perbuatan Melawan Hukum.docx', basis: 'Pasal 1365 KUHPerdata, Pasal 118 HIR', mode: 'court_gugatan', sec1: 'A. DUDUK PERKARA / POSITA', sec2: 'B. PETITUM / TUNTUTAN', anatomy: 'Perihal & Alamat Pengadilan → Identitas Para Pihak & Kuasa → Posita (Fakta & Unsur PMH) → Daftar Bukti → Petitum Primair & Subsidair (ex aequo et bono).' },
          { id: 'wanprestasi', name: '2. Gugatan Wanprestasi (Ingkar Janji)', ref: '2. Gugatan Inkar Janji.docx', basis: 'Pasal 1243 & 1267 KUHPerdata, Pasal 118 HIR', mode: 'court_gugatan', sec1: 'A. DUDUK PERKARA / POSITA', sec2: 'B. PETITUM / TUNTUTAN', anatomy: 'Dasar Perjanjian → Bukti Cidera Janji & Somasi → Perhitungan Kerugian → Petitum Primair & Subsidair.' },
          { id: 'hutang', name: '3. Gugatan Hutang Piutang', ref: '9. Contoh gugatan Hutang Piutang.docx', basis: 'Pasal 1754 & 1243 KUHPerdata', mode: 'court_gugatan', sec1: 'A. URAIAN HUTANG PIUTANG (POSITA)', sec2: 'B. PETITUM / TUNTUTAN', anatomy: 'Kronologi Pinjaman & Jatuh Tempo → Teguran Pembayaran → Total Pokok & Bunga → Petitum Pelunasan.' },
          { id: 'tanah_pn', name: '4. Gugatan Kepemilikan Tanah (PN)', ref: '10. Contoh Gugatan Kepemilikan Tanah.docx', basis: 'UUPA No. 5/1960 & Pasal 1365 KUHPerdata', mode: 'court_gugatan', sec1: 'A. OBJEK SENGKETA & POSITA', sec2: 'B. PETITUM / TUNTUTAN', anatomy: 'Batas-batas Tanah → Riwayat Perolehan Hak → Penguasaan Tanpa Hak → Petitum Pengosongan & Sita.' },
          { id: 'jawaban_rek', name: '5. Jawaban, Eksepsi & Rekonvensi', ref: '4. Jawaban Disertai Gugat Balas& eksepsi.docx', basis: 'Pasal 118 ayat (1) HIR (actor sequitur forum rei)', mode: 'court_jawaban', sec1: 'I. DALAM KONVENSI (EKSEPSI & POKOK PERKARA)', sec2: 'II. PETITUM KONVENSI & REKONVENSI', anatomy: 'Dalam Konvensi: Eksepsi Kewenangan/Obscuur Libel & Pokok Perkara → Dalam Rekonvensi → Petitum.' },
          { id: 'replik_pn', name: '6. Replik Perdata', ref: '5. Replik.docx', basis: 'Hukum Acara Perdata (HIR/RBg)', mode: 'court_gugatan', sec1: 'I. TANGGAPAN ATAS EKSEPSI & JAWABAN TERGUGAT', sec2: 'II. PERMOHONAN / PETITUM REPLIK', anatomy: 'Menangkis Eksepsi → Mempertahankan Dalil Posita → Meneguhkan Petitum Gugatan Awal.' },
          { id: 'duplik_pn', name: '7. Duplik Perdata', ref: '6. Duplik.docx', basis: 'Hukum Acara Perdata (HIR/RBg)', mode: 'court_jawaban', sec1: 'I. TANGGAPAN ATAS REPLIK PENGGUGAT', sec2: 'II. PERMOHONAN / PETITUM DUPLIK', anatomy: 'Menegaskan Kembali Eksepsi & Jawaban → Menolak Dalil Replik → Memohon Penolakan Gugatan.' },
          { id: 'alat_bukti', name: '8. Daftar Inventaris Alat Bukti (P-1..P-n)', ref: '7. Inventaris Alat Bukti.docx', basis: 'Pasal 164 HIR / Pasal 1866 KUHPerdata & UU Bea Meterai', mode: 'evidence_only', sec1: 'PENGANTAR PENYERAHAN ALAT BUKTI', sec2: 'CATATAN PEMBUKTIAN', anatomy: 'Header Nomor Perkara → Tabel Kode Bukti (P-1..P-n), Jenis Dokumen, Keterangan Pembuktian & Status Meterai.' },
          { id: 'penipuan_pn', name: '9. Gugatan Perbuatan Melawan Hukum / Penipuan', ref: '11. Contoh Gugatan Penipuan.docx', basis: 'Pasal 1365 KUHPerdata & Pasal 378 KUHP', mode: 'court_gugatan', sec1: 'A. DUDUK PERKARA / POSITA', sec2: 'B. PETITUM / TUNTUTAN', anatomy: 'Kronologi Tipu Muslihat → Bukti Kerugian → Tuntutan Ganti Rugi.' },
          { id: 'jawaban_biasa', name: '10. Jawaban Gugatan Perdata', ref: '3. Contoh Jawaban.docx', basis: 'HIR/RBg & Pasal 118 ayat (1) HIR', mode: 'court_jawaban', sec1: 'I. DALAM EKSEPSI & POKOK PERKARA', sec2: 'II. PETITUM JAWABAN', anatomy: 'Eksepsi → Tanggapan Dalil Posita → Petitum Tolak Gugatan.' },
          { id: 'kesimpulan_pn', name: '11. Kesimpulan Perdata', ref: '8. Kesimpulan.docx', basis: 'Tahap Akhir Pembuktian (HIR/RBg)', mode: 'court_gugatan', sec1: 'I. RANGKUMAN FAKTA & PEMBUKTIAN PERSIDANGAN', sec2: 'II. KESIMPULAN & PERMOHONAN PUTUSAN', anatomy: 'Ringkasan Gugatan-Jawaban → Analisis Bukti Surat & Saksi → Kesimpulan Akhir → Petitum.' }
        ]
      },
      pn_pidana: {
        name: 'Pengadilan Negeri — Pidana',
        driveUrl: 'https://drive.google.com/drive/folders/1wgqyc4aDJ_ZPRpRXQLcZl6VycphuKeM7',
        defaultCourt: 'Pengadilan Negeri Jakarta Pusat',
        p1Role: 'Penasihat Hukum / Pemberi Kuasa', p2Role: 'Terdakwa / Penerima Kuasa',
        sample: {
          subject: 'Nota Keberatan (Eksepsi) atas Surat Dakwaan',
          number: 'Reg. Perkara: 215/Pid.B/2026/PN.Jkt.Pst',
          value: 0,
          p1Name: 'Dian Kurniawan, S.H., M.H.', p1Id: '17.01182/PERADI', p1Birth: 'Bandung, 3 Maret 1985', p1Religion: 'Islam', p1Job: 'Advokat / Penasihat Hukum', p1Edu: 'S2 Ilmu Hukum', p1Address: 'Jl. Cikini Raya No. 88, Menteng, Jakarta Pusat', p1Contact: '0811-2233-4455',
          p2Name: 'Budi Santoso bin Slamet', p2Id: '3171021409880002', p2Job: 'Karyawan Swasta', p2Address: 'Jl. Tanah Abang II No. 19, Jakarta Pusat',
          cName: 'Dian Kurniawan, S.H., M.H.', cKta: '17.01182/PERADI', cFirm: 'LBH & Kantor Hukum Kurniawan', cAddress: 'Jl. Cikini Raya No. 88, Jakarta Pusat',
          facts: 'Bahwa Surat Dakwaan Penuntut Umum tidak menguraikan secara cermat, jelas, dan lengkap (obscuur libel) waktu kejadian (tempus delicti) serta lokasi kejadian (locus delicti) sebagaimana diwajibkan Pasal 143 ayat (2) huruf b KUHAP.\nBahwa uraian perbuatan dalam dakwaan primair bertentangan dengan Berita Acara Pemeriksaan (BAP) saksi di tingkat penyidikan sehingga merugikan hak pembelaan Terdakwa.',
          petitum: 'Menerima dan mengabulkan Nota Keberatan (Eksepsi) Penasihat Hukum Terdakwa untuk seluruhnya;\nMenyatakan Surat Dakwaan Penuntut Umum batal demi hukum (nietig van rechtswege) atau setidak-tidaknya tidak dapat diterima;\nMemerintahkan agar Terdakwa dibebaskan dari tahanan dan memulihkan hak-hak Terdakwa dalam kemampuan, kedudukan, harkat, serta martabatnya.',
          extra: 'Mengacu pada Pasal 143 ayat (2) & (3) serta Pasal 156 ayat (1) KUHAP.',
          evidence: [
            { code: 'T-1', title: 'Salinan Surat Kuasa Khusus Pidana', desc: 'Dasar kewenangan Penasihat Hukum mendampingi Terdakwa', stamp: 'Ya' },
            { code: 'T-2', title: 'Salinan Surat Dakwaan Penuntut Umum', desc: 'Objek keberatan / eksepsi', stamp: 'Tidak' }
          ]
        },
        templates: [
          { id: 'sk_pidana', name: '1. Surat Kuasa Khusus Pidana', ref: '1. SURAT KUASA HUKUM.docx', basis: 'Pasal 1792–1795 KUHPerdata & Pasal 54–56 KUHAP', mode: 'poa', sec1: 'RUANG LINGKUP PEMBERIAN KUASA (KHUSUS)', sec2: 'HAK SUBSTITUSI & KETENTUAN', anatomy: 'Identitas Pemberi Kuasa → Identitas Penerima Kuasa (Advokat) → Klausul KHUSUS Pendampingan/Pembelaan → Hak Substitusi.' },
          { id: 'dakwaan', name: '2. Surat Dakwaan (Tunggal/Subsidair/Alternatif)', ref: '3. DAKWAAN..docx', basis: 'Pasal 143 ayat (2) KUHAP', mode: 'court_gugatan', sec1: 'I. IDENTITAS, PENAHANAN & URAIAN PERISTIWA', sec2: 'II. PERUMUSAN DAKWAAN (PRIMAIR / SUBSIDAIR)', anatomy: 'Identitas Lengkap Terdakwa → Status Penahanan → Locus & Tempus Delicti → Rumusan Pasal Primair/Subsidair.' },
          { id: 'eksepsi_pid', name: '3. Eksepsi / Nota Keberatan Terdakwa', ref: '4. EKSEPSI TERDAKWA.docx', basis: 'Pasal 137–140, 143 & 156 KUHAP', mode: 'court_jawaban', sec1: 'I. KEBERATAN ATAS SURAT DAKWAAN (OBSCUUR LIBEL)', sec2: 'II. PETITUM PUTUSAN SELA', anatomy: 'Pendahuluan → Dasar Hukum Keberatan → Analisis Cacat Formil/Materiil Dakwaan → Permohonan Batal Demi Hukum.' },
          { id: 'pledoi', name: '4. Pledoi / Nota Pembelaan Penasihat Hukum', ref: '10. PLEDOOI PENASEHAT HUKUM.docx', basis: 'Pasal 182 ayat (1) huruf b & Pasal 184 KUHAP', mode: 'court_gugatan', sec1: 'I. FAKTA PERSIDANGAN & ANALISIS YURIDIS', sec2: 'II. PERMOHONAN / PETITUM PEMBELAAN', anatomy: 'Tanggapan atas Surat Tuntutan (P-42) → Evaluasi Alat Bukti Sah → Pembelaan Unsur Pasal → Permohonan Bebas/Keringanan.' },
          { id: 'dakwaan_sub', name: '5. Surat Dakwaan Subsidair', ref: 'DAKWAAN SUBSIDAIR.docx', basis: 'Pasal 143 ayat (2) KUHAP', mode: 'court_gugatan', sec1: 'I. IDENTITAS & DAKWAAN PRIMAIR', sec2: 'II. DAKWAAN SUBSIDAIR', anatomy: 'Lapisan Primair (Berat) → Subsidair (Ringan) sesuai KUHAP.' },
          { id: 'dakwaan_alt', name: '6. Surat Dakwaan Alternatif', ref: 'DAKWAAN ALTERNATIF.docx', basis: 'Pasal 143 ayat (2) KUHAP', mode: 'court_gugatan', sec1: 'I. DAKWAAN PERTAMA (ATAU)', sec2: 'II. DAKWAAN KEDUA', anatomy: 'Alternatif Pertama / Kedua sesuai fakta persidangan.' },
          { id: 'replik_pid', name: '7. Replik / Duplik Perkara Pidana', ref: '12. R E P L I K PENUNTUT UMUM.docx', basis: 'Pasal 182 ayat (1) huruf c KUHAP', mode: 'court_gugatan', sec1: 'I. TANGGAPAN YURIDIS ATAS PEMBELAAN / TUNTUTAN', sec2: 'II. PERMOHONAN AKHIR', anatomy: 'Tanggapan Poin demi Poin → Penegasan Alat Bukti → Permohonan Putusan Majelis Hakim.' }
        ]
      },
      contract: {
        name: 'Perjanjian / Contract Drafting',
        driveUrl: 'https://drive.google.com/drive/folders/19bOTFvjOFMdkyGYHubSD9UXDwQRkyLJh',
        defaultCourt: 'Pengadilan Negeri Jakarta Selatan',
        p1Role: 'Pihak Pertama', p2Role: 'Pihak Kedua',
        sample: {
          subject: 'Perjanjian Kerja Sama (PKS) Penyediaan Layanan Digital',
          number: '018/PKS-LGL/XII/2026',
          value: 180000000,
          p1Name: 'PT Nusantara Solusi Terpadu', p1Id: 'NIB: 9120004821931', p1Birth: 'Akta No. 12 Tahun 2020', p1Religion: '-', p1Job: 'Direktur Utama (Andi Saputra)', p1Edu: '-', p1Address: 'Jl. Gatot Subroto Kav. 52, Kuningan, Jakarta Selatan', p1Contact: 'legal@nusantarasolusi.co.id',
          p2Name: 'CV Mitra Kreatif Digital', p2Id: 'NIB: 8120309921044', p2Job: 'Direktur (Siti Aminah)', p2Address: 'Jl. Diponegoro No. 45, Bandung',
          cName: '', cKta: '', cFirm: '', cAddress: '',
          facts: 'Pihak Pertama menunjuk Pihak Kedua untuk merancang, membangun, dan memelihara sistem aplikasi manajemen dokumen berbasis web selama 12 (dua belas) bulan kalender.\nNilai total pekerjaan disepakati sebesar Rp 180.000.000,- dengan skema pembayaran 3 (tiga) termin: 30% saat penandatanganan, 40% saat uji coba (UAT), dan 30% setelah serah terima akhir.\nSeluruh hak kekayaan intelektual hasil pekerjaan beralih penuh kepada Pihak Pertama setelah pelunasan termin ketiga.',
          petitum: 'Masing-masing pihak wajib menjaga kerahasiaan data dan informasi bisnis selama masa perjanjian dan 2 (dua) tahun setelah berakhir;\nApabila terjadi keadaan kahar (force majeure), pihak yang terdampak wajib memberitahukan secara tertulis paling lambat 7x24 jam;\nSegala perselisihan diselesaikan secara musyawarah mufakat dalam 30 hari, atau melalui Pengadilan Negeri Jakarta Selatan.',
          extra: 'Perjanjian dibuat rangkap 2 (dua) asli bermeterai cukup yang memiliki kekuatan hukum sama.',
          evidence: [
            { code: 'L-1', title: 'Lampiran I: Ruang Lingkup Pekerjaan (SoW)', desc: 'Rincian fitur, SLA, dan jadwal serah terima', stamp: 'Tidak' },
            { code: 'L-2', title: 'Lampiran II: Skema Termin Pembayaran', desc: 'Jadwal tagihan dan rekening resmi Pihak Kedua', stamp: 'Tidak' }
          ]
        },
        templates: [
          { id: 'pks', name: '1. Perjanjian Kerja Sama (PKS / MoA)', ref: 'Salinan PERJANJIAN KERJASAMA (PKS).docx', basis: 'Pasal 1320 & 1338 KUHPerdata', mode: 'contract', sec1: 'PASAL 1 — RUANG LINGKUP & KESEPAKATAN', sec2: 'PASAL 2 — KETENTUAN TAMBAHAN, FORCE MAJEURE & SENGKETA', anatomy: 'Komparisi Para Pihak → Latar Belakang (Recitals) → Ruang Lingkup, Nilai & Termin → Kerahasiaan & Force Majeure → Tanda Tangan & Meterai.' },
          { id: 'mou', name: '2. Nota Kesepahaman (MoU)', ref: 'Salinan NOTA KESEPAHAMAN (MOU).docx', basis: 'Pasal 1320 & 1338 KUHPerdata (Asas Kebebasan Berkontrak)', mode: 'contract', sec1: 'PASAL 1 — MAKSUD, TUJUAN & RUANG LINGKUP', sec2: 'PASAL 2 — JANGKA WAKTU & TINDAK LANJUT PKS', anatomy: 'Para Pihak → Maksud & Tujuan → Komitmen Awal → Masa Berlaku → Klausul Non-Binding / Tindak Lanjut.' },
          { id: 'jual_beli', name: '3. Perjanjian Jual Beli', ref: 'Salinan PERJANJIAN JUAL BELI.docx', basis: 'Pasal 1457–1540 KUHPerdata', mode: 'contract', sec1: 'PASAL 1 — OBJEK, HARGA & TATA CARA PEMBAYARAN', sec2: 'PASAL 2 — SERAH TERIMA, JAMINAN & SENGKETA', anatomy: 'Identitas Penjual & Pembeli → Spesifikasi Objek → Harga & Cara Bayar → Jaminan Bebas Sengketa → Force Majeure.' },
          { id: 'sewa', name: '4. Perjanjian Sewa Menyewa', ref: 'Salinan PERJANJIAN SEWA MENYEWA.docx', basis: 'Pasal 1548–1600 KUHPerdata', mode: 'contract', sec1: 'PASAL 1 — OBJEK SEWA, MASA & NILAI SEWA', sec2: 'PASAL 2 — KEWAJIBAN, PEMELIHARAAN & PENGAKHIRAN', anatomy: 'Para Pihak → Deskripsi Objek Sewa → Deposit & Jadwal Sewa → Larangan Alih Sewa → Penyelesaian Sengketa.' },
          { id: 'pkwt', name: '5. Perjanjian Kerja Waktu Tertentu (PKWT)', ref: 'Salinan PERJANJIAN KERJA WAKTU TERTENTU.docx', basis: 'UU Ketenagakerjaan jo. UU Cipta Kerja & PP 35/2021', mode: 'contract', sec1: 'PASAL 1 — JABATAN, MASA KERJA & UPAH', sec2: 'PASAL 2 — HAK, TATA TERTIB & KOMPENSASI PKWT', anatomy: 'Identitas Perusahaan & Pekerja → Posisi & Durasi → Komponen Upah → Tata Tertib, PHK & Uang Kompensasi.' },
          { id: 'retainer', name: '6. Perjanjian Retainer Hukum (Advokat)', ref: 'Salinan PERJANJIAN RETAINER HUKUM.docx', basis: 'UU Advokat No. 18/2003 & Pasal 1338 KUHPerdata', mode: 'contract', sec1: 'PASAL 1 — RUANG LINGKUP JASA HUKUM & HONORARIUM', sec2: 'PASAL 2 — KERAHASIAAN, BATASAN & PENGAKHIRAN', anatomy: 'Klien & Kantor Hukum → Lingkup Nasihat/Litigasi → Retainer Fee & Out-of-Pocket → Kerahasiaan Advokat.' },
          { id: 'pkwtt', name: '7. Perjanjian Kerja Waktu Tidak Tertentu (PKWTT)', ref: 'Salinan PERJANJIAN KERJA WAKTU TIDAK TERTENTU.docx', basis: 'UU Ketenagakerjaan jo. UU Cipta Kerja', mode: 'contract', sec1: 'PASAL 1 — STATUS TETAP, JABATAN & UPAH', sec2: 'PASAL 2 — HAK, KEWAJIBAN & PENGAKHIRAN', anatomy: 'Identitas Perusahaan & Karyawan Tetap → Masa Percobaan → Upah & Tunjangan.' },
          { id: 'gadai', name: '8. Perjanjian Gadai Menggadai', ref: 'Salinan PERJANJIAN GADAI MENGGADAI.docx', basis: 'Pasal 1150–1160 KUHPerdata', mode: 'contract', sec1: 'PASAL 1 — OBJEK GADAI & NILAI PINJAMAN', sec2: 'PASAL 2 — JANGKA WAKTU, PELUNASAN & EKSEKUSI', anatomy: 'Pemberi & Penerima Gadai → Spesifikasi Jaminan → Skema Tebus/Lelang.' },
          { id: 'sp', name: '9. Surat Peringatan (SP I / II / III)', ref: 'Salinan SURAT PERINGATAN 1.docx', basis: 'UU No. 13/2003 jo. UU Cipta Kerja & Peraturan Perusahaan', mode: 'notice', sec1: 'I. URAIAN PELANGGARAN / DASAR PERINGATAN', sec2: 'II. PERINTAH PERBAIKAN & KONSEKUENSI', anatomy: 'Kop & Nomor Surat → Identitas Pekerja → Rincian Pelanggaran & Pasal PP → Tenggat Evaluasi → Tanda Terima.' }
        ]
      },
      pa: {
        name: 'Pengadilan Agama (PA)',
        driveUrl: 'https://drive.google.com/drive/folders/1dC651TMRw0QF0I0lB9-dnQu02s9ohab9',
        defaultCourt: 'Pengadilan Agama Jakarta Selatan',
        p1Role: 'Penggugat / Pemohon', p2Role: 'Tergugat / Termohon',
        sample: {
          subject: 'Cerai Gugat & Hak Asuh Anak (Hadhanah)',
          number: 'Permohonan Gugatan Cerai',
          value: 0,
          p1Name: 'Siti Nurhaliza binti Ahmad', p1Id: '3174054802900001', p1Birth: 'Depok, 8 Februari 1990', p1Religion: 'Islam', p1Job: 'Karyawan Swasta', p1Edu: 'S1 Manajemen', p1Address: 'Jl. Kebagusan Raya No. 12, Pasar Minggu, Jakarta Selatan', p1Contact: '0813-4455-6677',
          p2Name: 'Rizky Hidayat bin Hasan', p2Id: '3174051004880003', p2Job: 'Wiraswasta', p2Address: 'Jl. Raya Lenteng Agung No. 54, Jagakarsa, Jakarta Selatan',
          cName: '', cKta: '', cFirm: '', cAddress: '',
          facts: 'Bahwa Penggugat dan Tergugat adalah suami istri sah yang menikah pada tanggal 14 Juni 2018 sesuai Kutipan Akta Nikah KUA Pasar Minggu.\nBahwa dari perkawinan tersebut telah dikaruniai 1 (satu) orang anak berusia 6 (enam) tahun yang saat ini tinggal bersama Penggugat.\nBahwa sejak awal tahun 2024 ketenteraman rumah tangga mulai goyah karena terjadi perselisihan dan pertengkaran terus-menerus serta Tergugat tidak lagi memberikan nafkah lahir yang layak.\nBahwa sejak Januari 2026 antara Penggugat dan Tergugat telah pisah tempat tinggal selama lebih dari 10 bulan dan upaya mediasi keluarga tidak berhasil.',
          petitum: 'Mengabulkan gugatan Penggugat untuk seluruhnya;\nMenjatuhkan talak satu ba’in sughra Tergugat terhadap Penggugat;\nMenetapkan anak hasil perkawinan berada di bawah pengasuhan (hadhanah) Penggugat dengan tetap memberi akses Tergugat untuk bertemu anak;\nMembebankan biaya perkara sesuai ketentuan hukum yang berlaku.',
          extra: 'Mengacu pada Pasal 19 huruf f PP No. 9/1975 jo. Pasal 116 huruf f Kompilasi Hukum Islam (KHI).',
          evidence: [
            { code: 'P-1', title: 'Fotokopi KTP Penggugat', desc: 'Membuktikan domisili & kewenangan relatif Pengadilan Agama', stamp: 'Ya' },
            { code: 'P-2', title: 'Kutipan Akta Nikah Asli', desc: 'Membuktikan perkawinan sah secara hukum & agama', stamp: 'Ya' },
            { code: 'P-3', title: 'Fotokopi Kutipan Akta Kelahiran Anak', desc: 'Membuktikan status anak untuk permohonan hadhanah', stamp: 'Ya' }
          ]
        },
        templates: [
          { id: 'cerai_gugat', name: '1. Cerai Gugat (Biasa / Hadhanah / Prodeo)', ref: '06. Cerai Gugat.docx', basis: 'UU No. 1/1974 jo. UU 16/2019, PP 9/1975 & KHI', mode: 'court_gugatan', sec1: 'A. DUDUK PERKARA (POSITA)', sec2: 'B. PETITUM / TUNTUTAN', anatomy: 'Identitas Istri & Suami → Riwayat Nikah & Anak → Kronologi Perselisihan → Petitum Talak Ba’in Sughra & Hadhanah.' },
          { id: 'cerai_talak', name: '2. Permohonan Cerai Talak', ref: '13. Cerai Talak.docx', basis: 'Pasal 66 UU Peradilan Agama & Pasal 116 KHI', mode: 'court_gugatan', sec1: 'A. DUDUK PERKARA (POSITA)', sec2: 'B. PETITUM PERMOHONAN', anatomy: 'Identitas Pemohon (Suami) & Termohon (Istri) → Alasan Syar’i/Hukum → Petitum Izin Ikrar Talak.' },
          { id: 'harta_bersama', name: '3. Gugatan Harta Bersama (Gono-Gini)', ref: '01 . Gugat Harta Bersama.docx', basis: 'Pasal 35–37 UU 1/1974 & Pasal 85–97 KHI', mode: 'court_gugatan', sec1: 'A. DAFTAR OBJEK HARTA BERSAMA & POSITA', sec2: 'B. PETITUM PEMBAGIAN HARTA', anatomy: 'Bukti Putusnya Perkawinan → Rincian Aset Bergerak/Tidak Bergerak → Tuntutan Pembagian 1/2 Bagian.' },
          { id: 'waris', name: '4. Gugatan Waris / Penetapan Ahli Waris', ref: '02. Gugat Harta Waris.docx', basis: 'Pasal 171–193 KHI & UU Peradilan Agama', mode: 'court_gugatan', sec1: 'A. SILSILAH PEWARIS, AHLI WARIS & OBJEK WARIS', sec2: 'B. PETITUM PENETAPAN / PEMBAGIAN WARIS', anatomy: 'Status Wafat Pewaris → Daftar Ahli Waris Sah → Rincian Harta Peninggalan → Petitum Porsi Faraidh.' },
          { id: 'itsbat', name: '5. Permohonan Itsbat Nikah', ref: '19. Itsbat Nikah.docx', basis: 'Pasal 7 ayat (2)-(3) KHI', mode: 'court_gugatan', sec1: 'A. URAIAN PERNIKAHAN & ALASAN ITSBAT', sec2: 'B. PETITUM PENGESAHAN NIKAH', anatomy: 'Identitas Suami-Istri → Kronologi Akad, Wali & Saksi → Alasan Belum Tercatat → Petitum Sah Menurut Hukum.' },
          { id: 'penetapan_waris', name: '6. Permohonan Penetapan Ahli Waris', ref: '03. Penetapan Ahli Waris.docx', basis: 'Pasal 171–193 KHI & UU Peradilan Agama', mode: 'court_gugatan', sec1: 'A. SILSILAH PEWARIS & AHLI WARIS', sec2: 'B. PETITUM PENETAPAN', anatomy: 'Akta Kematian Pewaris → Susunan Ahli Waris → Petitum Penetapan PA.' },
          { id: 'dispensasi', name: '7. Permohonan Dispensasi Nikah / Perwalian', ref: '24. Dispensasi Nikah.docx', basis: 'UU No. 16/2019 & Perma No. 5/2019', mode: 'court_gugatan', sec1: 'A. ALASAN MENDESAK & KESIAPAN CALON', sec2: 'B. PETITUM PENETAPAN', anatomy: 'Identitas Pemohon & Anak → Alasan Sangat Mendesak → Bukti Pendukung → Petitum Penetapan.' }
        ]
      },
      ptun: {
        name: 'Pengadilan TUN (PTUN)',
        driveUrl: 'https://drive.google.com/drive/folders/1-rdMZF6afByO8EcDDPb9dObhy9heCnXJ',
        defaultCourt: 'Pengadilan Tata Usaha Negara Jakarta',
        p1Role: 'Penggugat', p2Role: 'Tergugat (Pejabat TUN)',
        sample: {
          subject: 'Gugatan Pembatalan Keputusan Tata Usaha Negara (KTUN)',
          number: 'Permohonan Gugatan TUN',
          value: 0,
          p1Name: 'Ir. Bambang Suryono', p1Id: '3175041103700008', p1Birth: 'Surabaya, 11 Maret 1970', p1Religion: 'Islam', p1Job: 'Konsultan Teknik', p1Edu: 'S1 Teknik Sipil', p1Address: 'Jl. Rawamangun Muka No. 15, Jakarta Timur', p1Contact: '0816-7788-9900',
          p2Name: 'Kepala Kantor Pertanahan Kota Administrasi', p2Id: 'Pejabat Tata Usaha Negara', p2Job: 'Pejabat TUN', p2Address: 'Jl. Dr. Sumarno No. 1, Cakung, Jakarta Timur',
          cName: 'R. Arif Pratama, S.H., M.H.', cKta: '18.04291/PERADI', cFirm: 'Kantor Hukum Pratama & Rekan', cAddress: 'Gedung Graha Kirana Lt. 5, Jakarta Selatan',
          facts: 'Bahwa objek sengketa adalah Surat Keputusan (KTUN) yang bersifat konkret, individual, dan final sebagaimana dimaksud Pasal 1 angka 9 UU No. 51/2009.\nBahwa Penggugat telah menempuh upaya administratif berupa keberatan dan banding administratif sesuai Perma No. 6/2018 jo. UU No. 30/2014 tentang Administrasi Pemerintahan.\nBahwa gugatan diajukan masih dalam tenggang waktu 90 (sembilan puluh) hari sebagaimana diatur Pasal 55 UU No. 5/1986.\nBahwa penerbitan objek sengketa bertentangan dengan peraturan perundang-undangan dan Asas-Asas Umum Pemerintahan yang Baik (AUPB).',
          petitum: 'Mengabulkan gugatan Penggugat untuk seluruhnya;\nMenyatakan batal atau tidak sah Keputusan Tata Usaha Negara (KTUN) objek sengketa;\nMewajibkan Tergugat untuk mencabut objek sengketa tersebut;\nMenghukum Tergugat membayar biaya perkara.',
          extra: 'Mohon penundaan pelaksanaan KTUN selama pemeriksaan perkara sesuai Pasal 67 UU No. 5/1986.',
          evidence: [
            { code: 'P-1', title: 'Salinan KTUN Objek Sengketa', desc: 'Membuktikan objek sengketa konkret, individual & final', stamp: 'Ya' },
            { code: 'P-2', title: 'Surat Keberatan / Upaya Administratif', desc: 'Membuktikan syarat formil Perma No. 6/2018 terpenuhi', stamp: 'Ya' }
          ]
        },
        templates: [
          { id: 'tun_gugatan', name: '1. Gugatan KTUN (Perorangan / Badan Hukum)', ref: '01 Gugatan Tanpa Kuasa Hukum.doc', basis: 'UU 5/1986 jo. UU 9/2004 jo. UU 51/2009 & Perma 6/2018', mode: 'court_gugatan', sec1: 'I. OBJEK SENGKETA, UPAYA ADMINISTRATIF & POSITA', sec2: 'II. PETITUM / TUNTUTAN', anatomy: 'Objek Sengketa KTUN → Tenggang Waktu 90 Hari → Upaya Administratif → Pelanggaran UU & AUPB → Petitum Batal & Cabut.' },
          { id: 'tun_jawaban', name: '2. Surat Jawaban Tergugat TUN', ref: '09 Surat Jawaban tergugat.doc', basis: 'UU Peradilan Tata Usaha Negara', mode: 'court_jawaban', sec1: 'I. DALAM EKSEPSI & POKOK PERKARA', sec2: 'II. PETITUM TERGUGAT', anatomy: 'Eksepsi Kewenangan/Tenggang Waktu/Legal Standing → Bantahan AUPB → Petitum Tolak Gugatan.' },
          { id: 'tun_intervensi', name: '3. Permohonan Intervensi / Pencabutan', ref: '11 Permohonan Intervensi.docx', basis: 'Pasal 83 / Pasal 76 UU No. 5/1986', mode: 'court_gugatan', sec1: 'I. ALASAN KEPENTINGAN HUKUM', sec2: 'II. PETITUM PERMOHONAN', anatomy: 'Kepentingan Pihak Ketiga / Alasan Pencabutan → Petitum Ditetapkan sebagai Pihak Intervensi / Dicabut.' },
          { id: 'tun_sk', name: '4. Surat Kuasa Khusus TUN', ref: '14. Surat Kuasa Khusus.doc', basis: 'Pasal 57 UU No. 5/1986', mode: 'poa', sec1: 'RUANG LINGKUP KUASA KHUSUS PTUN', sec2: 'HAK SUBSTITUSI', anatomy: 'Pemberi Kuasa → Penerima Kuasa (Advokat/ASN) → Kewenangan Beracara di PTUN.' }
        ]
      },
      agraria: {
        name: 'Pertanahan & Agraria (BPN)',
        driveUrl: 'https://drive.google.com/drive/folders/1lnN8TBAaz_JuQqO4O7QY0N_676o48XkP',
        defaultCourt: 'Kepala Kantor Pertanahan setempat',
        p1Role: 'Pemohon / Penggugat', p2Role: 'Termohon / Pihak Terkait',
        sample: {
          subject: 'Surat Keberatan atas Penerbitan Sertifikat Hak Atas Tanah',
          number: '011/KBR-AGR/XII/2026',
          value: 0,
          p1Name: 'H. Ahmad Fauzi', p1Id: '3275011206650004', p1Birth: 'Bekasi, 12 Juni 1965', p1Religion: 'Islam', p1Job: 'Wiraswasta', p1Edu: 'SLTA', p1Address: 'Jl. Cut Mutia No. 9, Bekasi Timur', p1Contact: '0812-3344-5566',
          p2Name: 'Kepala Kantor Pertanahan Kota Bekasi', p2Id: 'Instansi ATR/BPN', p2Job: 'Pejabat Pertanahan', p2Address: 'Jl. Chairil Anwar No. 25, Bekasi',
          cName: '', cKta: '', cFirm: '', cAddress: '',
          facts: 'Bahwa Pemohon adalah pemilik sah sebidang tanah seluas 350 m² berdasarkan bukti kepemilikan dan penguasaan fisik secara terus-menerus sejak tahun 1998 tanpa sengketa.\nBahwa Pemohon menemukan adanya proses/penerbitan sertifikat di atas sebagian bidang tanah milik Pemohon tanpa adanya persetujuan batas (contradictoire delimitatie).\nBahwa tindakan tersebut merugikan hak hukum Pemohon dan melanggar ketentuan PP No. 24/1997 tentang Pendaftaran Tanah.',
          petitum: 'Menerima dan mencatat keberatan administratif Pemohon atas bidang tanah tersebut;\nMenangguhkan sementara segala peralihan hak atau penerbitan sertifikat hingga dilakukan pengukuran ulang bersama para pihak;\nMelakukan pemeriksaan warkah dan mediasi penyelesaian batas tanah sesuai ketentuan ATR/BPN.',
          extra: 'Lampirkan fotokopi Girik/SHM, PBB terakhir, dan sketsa batas tanah.',
          evidence: [
            { code: 'L-1', title: 'Fotokopi Alas Hak / Girik / SHM', desc: 'Dasar kepemilikan Pemohon', stamp: 'Tidak' },
            { code: 'L-2', title: 'SPPT PBB 5 Tahun Terakhir', desc: 'Bukti penguasaan & kewajiban pajak', stamp: 'Tidak' }
          ]
        },
        templates: [
          { id: 'agr_keberatan', name: '1. Surat Keberatan Sertifikat / Pengukuran / Batas', ref: 'SURAT KEBERATAN ATAS PENERBITAN SERTIFIKAT HAK ATAS TANAH.docx', basis: 'UU No. 5/1960 (UUPA) & PP No. 24/1997', mode: 'notice', sec1: 'I. URAIAN TANAH & ALASAN KEBERATAN', sec2: 'II. PERMOHONAN PENYELESAIAN', anatomy: 'Tujuan BPN → Identitas Pemohon → Letak, Luas & Batas Tanah → Keberatan Formil/Fisik → Permohonan Ukur Ulang/Blokir.' },
          { id: 'agr_ppjb', name: '2. Gugatan Pembatalan PPJB / Pengosongan Tanah', ref: 'SURAT GUGATAN PENGOSONGAN TANAH.docx', basis: 'KUHPerdata & UUPA No. 5/1960', mode: 'court_gugatan', sec1: 'A. OBJEK TANAH & POSITA', sec2: 'B. PETITUM PEMBATALAN / PENGOSONGAN', anatomy: 'Riwayat Tanah & PPJB → Wanprestasi/Penguasaan Tanpa Hak → Petitum Pengosongan.' },
          { id: 'agr_blokir', name: '3. Permohonan Blokir / Sita / Roya Hak Atas Tanah', ref: 'Permohonan Pencatatan Blokir Hak Atas Tanah.docx', basis: 'Permen ATR/BPN tentang Pencatatan Blokir', mode: 'notice', sec1: 'I. DATA SERTIFIKAT & DASAR HUKUM', sec2: 'II. PERMOHONAN PENCATATAN', anatomy: 'Tujuan Kepala Kantah → Data SHM/HGB & Pemegang → Alasan Mendesak → Lampiran.' },
          { id: 'agr_jual_beli', name: '4. Surat Perjanjian Jual Beli / Sewa Tanah', ref: 'SURAT PERJANJIAN JUAL BELI TANAH.docx', basis: 'UUPA No. 5/1960 & Pasal 1457 KUHPerdata', mode: 'contract', sec1: 'PASAL 1 — OBJEK TANAH, LUAS, BATAS & HARGA', sec2: 'PASAL 2 — BALIK NAMA & PENYERAHAN', anatomy: 'Identitas Penjual & Pembeli → Alas Hak/SHM/Batas → Pembayaran & PPAT.' },
          { id: 'agr_lo', name: '5. Legal Opinion Sengketa SHM vs Girik', ref: 'PENDAPAT HUKUM MENGENAI SENGKETA KEPEMILIKAN TANAH ANTARA PEMEGANG GIRIK DAN PEMEGANG SERTIFIKAT HAK MILIK (SHM).docx', basis: 'UUPA No. 5/1960 & PP No. 24/1997', mode: 'opinion', sec1: 'I. POSISI KASUS & ISU HUKUM', sec2: 'II. ANALISIS YURIDIS & REKOMENDASI', anatomy: 'Executive Summary → Fakta & Bukti → Kedudukan SHM vs Girik → Rekomendasi Litigasi/Non-Litigasi.' }
        ]
      },
      phi: {
        name: 'Hubungan Industrial (PHI / Naker)',
        driveUrl: 'https://drive.google.com/drive/folders/1799NCIQ4HuRUBYsSNfjxy6XkxKfyZ7Ay',
        defaultCourt: 'Pengadilan Hubungan Industrial pada PN Jakarta Pusat',
        p1Role: 'Pekerja / Penggugat', p2Role: 'Perusahaan / Tergugat',
        sample: {
          subject: 'Permohonan Perundingan Bipartit Penyelesaian Perselisihan PHK',
          number: '005/BIP-NKR/XII/2026',
          value: 65000000,
          p1Name: 'Eko Prasetyo', p1Id: '3173061508920005', p1Birth: 'Semarang, 15 Agustus 1992', p1Religion: 'Islam', p1Job: 'Supervisor Operasional', p1Edu: 'S1 Teknik', p1Address: 'Jl. Daan Mogot Km. 12, Jakarta Barat', p1Contact: '0857-1122-3344',
          p2Name: 'PT Maju Logistik Indonesia', p2Id: 'HRD / Manajemen', p2Job: 'Perusahaan Logistik', p2Address: 'Kawasan Industri Pulogadung Blok B-4, Jakarta Timur',
          cName: '', cKta: '', cFirm: '', cAddress: '',
          facts: 'Bahwa Pekerja telah bekerja pada Perusahaan sejak 1 Februari 2021 dengan masa kerja lebih dari 5 (lima) tahun dan upah terakhir Rp 8.500.000,- per bulan.\nBahwa pada tanggal 20 November 2026, Perusahaan menyampaikan pemberitahuan Pemutusan Hubungan Kerja (PHK) sepihak tanpa melalui tahapan perundingan dan tanpa alasan yang sah menurut PP No. 35/2021.\nBahwa berdasarkan Pasal 3 ayat (1) UU No. 2/2004, setiap perselisihan hubungan industrial wajib diupayakan penyelesaian terlebih dahulu melalui perundingan bipartit secara musyawarah untuk mufakat.',
          petitum: 'Menjadwalkan perundingan bipartit secara tertulis dalam waktu paling lambat 7 (tujuh) hari kerja sejak surat ini diterima;\nMenyelesaikan hak-hak Pekerja berupa uang pesangon, uang penghargaan masa kerja, dan uang penggantian hak sebesar Rp 65.000.000,- sesuai PP No. 35/2021;\nMenuangkan hasil perundingan dalam Risalah / Perjanjian Bersama.',
          extra: 'Mengacu pada UU No. 2 Tahun 2004 tentang PPHI jo. PP No. 35 Tahun 2021.',
          evidence: [
            { code: 'P-1', title: 'Perjanjian Kerja & Slip Gaji Terakhir', desc: 'Membuktikan masa kerja & komponen upah', stamp: 'Tidak' },
            { code: 'P-2', title: 'Surat Pemberitahuan PHK dari Perusahaan', desc: 'Objek perselisihan hubungan industrial', stamp: 'Tidak' }
          ]
        },
        templates: [
          { id: 'phi_bipartit', name: '1. Permohonan Bipartit / Tripartit', ref: 'Salinan DRAFT PERMOHONAN BIPARTIT.docx', basis: 'UU No. 2/2004 (PPHI) jo. PP No. 35/2021', mode: 'notice', sec1: 'I. DASAR HUBUNGAN KERJA & PERSELISIHAN', sec2: 'II. USULAN PENYELESAIAN & JADWAL PERUNDINGAN', anatomy: 'Identitas Pekerja/SP & Perusahaan → Kronologi Perselisihan → Tuntutan Hak → Usulan Jadwal Bipartit/Mediasi Disnaker.' },
          { id: 'phi_gugatan', name: '2. Gugatan Ketenagakerjaan (PHI)', ref: 'Salinan GUGATAN KETENAGAKERJAAN.docx', basis: 'UU No. 2/2004 & UU Ketenagakerjaan jo. PP 35/2021', mode: 'court_gugatan', sec1: 'A. DUDUK PERKARA & RINCIAN HAK (POSITA)', sec2: 'B. PETITUM PHI', anatomy: 'Riwayat Bipartit & Anjuran Disnaker → Perhitungan Pesangon/UPMK/UPH → Petitum.' },
          { id: 'phi_jawaban', name: '3. Jawaban / Replik / Duplik / Kesimpulan PHI', ref: 'Salinan JAWABAN DALAM PERADILAN HUBUNGAN INDUSTRIAL.docx', basis: 'UU No. 2/2004 tentang PPHI', mode: 'court_jawaban', sec1: 'I. TANGGAPAN & EKSEPSI PHI', sec2: 'II. PETITUM', anatomy: 'Tanggapan Dalil → Perhitungan Hak Versi Pihak → Petitum.' },
          { id: 'phi_tripartit', name: '4. Permohonan Mediasi Tripartit (Disnaker)', ref: 'Salinan DRAFT PERMOHONAN TRIPARTIT.docx', basis: 'Pasal 4 UU No. 2/2004 tentang PPHI', mode: 'notice', sec1: 'I. RINGKASAN GAGALNYA BIPARTIT', sec2: 'II. PERMOHONAN MEDIASI TRIPARTIT', anatomy: 'Risalah Bipartit → Pokok Perselisihan → Permohonan Pencatatan Disnaker.' },
          { id: 'phi_phk', name: '5. Draft Pemutusan Hubungan Kerja (PHK) & NDA', ref: 'Salinan DRAFT PEMUTUSAN HUBUNGAN KERJA.docx', basis: 'PP No. 35 Tahun 2021', mode: 'notice', sec1: 'I. PEMBERITAHUAN & DASAR PHK', sec2: 'II. HAK KOMPENSASI & KERAHASIAAN', anatomy: 'Identitas Pekerja → Dasar & Tanggal Efektif PHK → Rincian Hak Normatif → Serah Terima Aset.' }
        ]
      },
      opinion_upaya: {
        name: 'Legal Opinion & Upaya Hukum',
        driveUrl: 'https://drive.google.com/drive/folders/1H4XZNqYICHvNxeHkhD_TSl9_7nNlvg0s',
        defaultCourt: 'Pengadilan Tinggi / Mahkamah Agung RI',
        p1Role: 'Klien / Pemohon / Pengirim Somasi', p2Role: 'Pihak Lawan / Termohon / Tujuan Somasi',
        sample: {
          subject: 'Surat Teguran Hukum (Somasi I) & Permintaan Pelunasan',
          number: '029/SOM-I/LGL/XII/2026',
          value: 120000000,
          p1Name: 'Rina Marlina', p1Id: '3174085509870002', p1Birth: 'Yogyakarta, 15 September 1987', p1Religion: 'Islam', p1Job: 'Pengusaha', p1Edu: 'S1 Akuntansi', p1Address: 'Jl. Kemang Utara No. 21, Jakarta Selatan', p1Contact: '0812-9988-7766',
          p2Name: 'Sdr. Gunawan Wibowo', p2Id: '3172010202850007', p2Job: 'Wiraswasta', p2Address: 'Jl. Boulevard Barat Raya No. 10, Jakarta Utara',
          cName: 'R. Arif Pratama, S.H., M.H.', cKta: '18.04291/PERADI', cFirm: 'Kantor Hukum Pratama & Rekan', cAddress: 'Gedung Graha Kirana Lt. 5, Jakarta Selatan',
          facts: 'Bahwa berdasarkan Surat Perjanjian Pinjaman tertanggal 10 Januari 2026, Saudara telah menerima dana sebesar Rp 120.000.000,- dengan janji pelunasan paling lambat 10 Oktober 2026.\nBahwa hingga batas waktu jatuh tempo tersebut berakhir, Saudara belum melaksanakan kewajiban pembayaran meskipun telah diingatkan secara kekeluargaan.',
          petitum: 'Menyelesaikan seluruh kewajiban pembayaran sebesar Rp 120.000.000,- dalam waktu paling lambat 7 (tujuh) hari kalender sejak tanggal surat ini diterima;\nMenghubungi Kuasa Hukum kami untuk konfirmasi jadwal pelunasan;\nApabila dalam jangka waktu tersebut tidak diindahkan, kami akan menempuh langkah hukum perdata dan/atau pidana yang tersedia.',
          extra: 'Somasi I ini dikirimkan melalui kurir tercatat dan pesan elektronik resmi.',
          evidence: [
            { code: 'L-1', title: 'Salinan Surat Kuasa Khusus', desc: 'Dasar bertindak Kuasa Hukum', stamp: 'Tidak' },
            { code: 'L-2', title: 'Surat Perjanjian Pinjaman & Bukti Transfer', desc: 'Bukti kewajiban yang telah jatuh tempo', stamp: 'Tidak' }
          ]
        },
        templates: [
          { id: 'somasi', name: '1. Somasi / Teguran Hukum Resmi', ref: 'Folder 4. Somasi (Upaya Hukum)', basis: 'Pasal 1238 & 1243 KUHPerdata', mode: 'notice', sec1: 'I. FAKTA & DASAR HUKUM TEGURAN', sec2: 'II. PERINGATAN & TENGGAT WAKTU', anatomy: 'Identitas Kuasa/Pengirim → Tujuan Somasi → Kronologi & Kewajiban → Tenggat 7–14 Hari → Konsekuensi Hukum.' },
          { id: 'lo_umum', name: '2. Legal Opinion (Perdata / Pidana / Naker)', ref: 'LEGAL OPINION PERDATA.docx', basis: 'Metodologi Analisis Yuridis & Yurisprudensi', mode: 'opinion', sec1: 'I. POSISI KASUS & ISU HUKUM', sec2: 'II. ANALISIS HUKUM, KESIMPULAN & REKOMENDASI', anatomy: 'Isu Hukum → Fakta Materiil → Inventarisasi Peraturan → Analisis Risiko → Kesimpulan & Langkah Strategis.' },
          { id: 'lo_pidana', name: '3. Legal Opinion Pidana / Ketenagakerjaan', ref: 'LEGAL OPINION PIDANA (BESERTA CONTOH).docx', basis: 'KUHP, KUHAP & UU Ketenagakerjaan', mode: 'opinion', sec1: 'I. FAKTA HUKUM & UNSUR PASAL', sec2: 'II. ANALISIS RISIKO & REKOMENDASI', anatomy: 'Posisi Kasus → Unsur Tindak Pidana / Ketenagakerjaan → Rekomendasi.' },
          { id: 'banding', name: '4. Memori Banding / Kasasi / Verzet', ref: 'Folder 1–3 Upaya Hukum', basis: 'UU Kekuasaan Kehakiman & HIR / KUHAP', mode: 'court_gugatan', sec1: 'I. KEBERATAN ATAS PERTIMBANGAN HUKUM (JUDEX FACTI)', sec2: 'II. PETITUM UPAYA HUKUM', anatomy: 'Tenggang Waktu Upaya Hukum → Poin Keberatan Putusan → Analisis Kekeliruan Hukum → Petitum Membatalkan Putusan.' }
        ]
      }
    };

    const KBBI_TYPOS = {
      'aktifitas':'aktivitas','analisa':'analisis','apotik':'apotek','antri':'antre','atlit':'atlet',
      'detil':'detail','diagnosa':'diagnosis','efektifitas':'efektivitas','ekstrim':'ekstrem',
      'fotocopy':'fotokopi','frekwensi':'frekuensi','hakekat':'hakikat','himbau':'imbau',
      'hipotesa':'hipotesis','hutang':'utang','ijasah':'ijazah','ijin':'izin','karir':'karier',
      'karna':'karena','katagori':'kategori','kawatir':'khawatir','komersil':'komersial',
      'komplit':'komplet','konkrit':'konkret','kreatifitas':'kreativitas','kwalitas':'kualitas',
      'kwitansi':'kuitansi','legalisir':'legalisasi','lembab':'lembap','materai':'meterai',
      'merubah':'mengubah','metoda':'metode','milyar':'miliar','nasehat':'nasihat','nopember':'November',
      'obyek':'objek','omset':'omzet','orisinil':'orisinal','pondasi':'fondasi','praktek':'praktik',
      'produktifitas':'produktivitas','propinsi':'provinsi','rapih':'rapi','realita':'realitas',
      'resiko':'risiko','respon':'respons','sekedar':'sekadar','sekertaris':'sekretaris',
      'seksama':'saksama','silahkan':'silakan','sistim':'sistem','standarisasi':'standardisasi',
      'standard':'standar','subyek':'subjek','syah':'sah','tekhnik':'teknik','tehnologi':'teknologi',
      'terimakasih':'terima kasih','terlanjur':'telanjur','terpercaya':'tepercaya','trilyun':'triliun',
      'walikota':'wali kota','jaman':'zaman','yg':'yang','dgn':'dengan','utk':'untuk','dlm':'dalam',
      'pd':'pada','tsb':'tersebut','krn':'karena','tp':'tetapi','tdk':'tidak','sbg':'sebagai'
    };

    const FOREIGN_TERMS = [
      'force majeure','mutatis mutandis','per se','mens rea','de facto','de jure','ad hoc','pro bono',
      'prima facie','bona fide','mala fide','status quo','due diligence','arbitration','workflow',
      'feedback','stakeholder','dashboard','framework','software','hardware','database','real-time',
      'best practice','key performance indicator','standard operating procedure','milestone','roadmap',
      'deliverable','invoice','budget','workshop','online','offline','update','review','draft','typo',
      'obscuur libel','conservatoir beslag','dwangsom','ex aequo et bono','legal standing','hadhanah',
      'tempus delicti','locus delicti','judex facti','actor sequitur forum rei'
    ];

    let currentTab = 'legal', currentTone = 'formal', rabItems = [], rabChart = null, pptSlides = [], slideIdx = 0;
    let evidenceList = [];
    let legalRefDocs = [];

    window.addEventListener('DOMContentLoaded', () => {
      try { lucide.createIcons(); } catch (e) { console.error('lucide init:', e); }
      try { setupDrop(); } catch (e) { console.error('setupDrop:', e); }
      try { updateAiLabel(); } catch (e) { console.error('updateAiLabel:', e); }
      try { initLegalStudio(); } catch (e) { console.error('initLegalStudio:', e); }
      try { initGeneralStudio(); } catch (e) { console.error('initGeneralStudio:', e); }
      try { initDefaultRab(); } catch (e) { console.error('initDefaultRab:', e); }
      try { generateProposal(true); } catch (e) { console.error('generateProposal:', e); }
    });

    function showToast(msg, type = 'success') {
      const c = document.getElementById('toastContainer');
      const bg = { success:'bg-[#27351e] border-[#d4af37]', info:'bg-slate-800 border-slate-500', warn:'bg-amber-700 border-amber-300', error:'bg-rose-700 border-rose-300' }[type] || 'bg-slate-800';
      const el = document.createElement('div');
      el.className = `pointer-events-auto px-4 py-2.5 rounded-xl border text-white text-xs font-bold shadow-xl ${bg}`;
      el.textContent = msg;
      c.appendChild(el);
      setTimeout(() => el.remove(), 3200);
    }

    function escapeHtml(s) { return String(s || '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;'); }
    function formatRp(n) { return 'Rp ' + Math.round(n || 0).toLocaleString('id-ID'); }
    function formatDateId(iso) {
      if (!iso) return '....................';
      const d = new Date(iso + 'T00:00:00');
      if (isNaN(d)) return iso;
      return d.toLocaleDateString('id-ID', { day:'numeric', month:'long', year:'numeric' });
    }

    // AI API Key Management
    function getAiKey() { try { return localStorage.getItem('doelpro_gemini_key') || ''; } catch (e) { return ''; } }
    function updateAiLabel() {
      const has = !!getAiKey();
      document.getElementById('aiStatusLabel').textContent = has ? 'AI Aktif ✓' : 'AI Engine';
      document.getElementById('processBtnLabel').textContent = has ? 'Proses dengan AI Gemini' : 'Proses & Susun Ulang Rapi';
    }
    function openAiModal() { document.getElementById('geminiKeyInput').value = getAiKey(); document.getElementById('aiModal').classList.remove('hidden'); }
    function closeAiModal() { document.getElementById('aiModal').classList.add('hidden'); }
    function saveAiKey() {
      const k = document.getElementById('geminiKeyInput').value.trim();
      try { localStorage.setItem('doelpro_gemini_key', k); } catch (e) {}
      updateAiLabel(); closeAiModal();
      showToast(k ? 'AI Gemini diaktifkan! Siap menyempurnakan dokumen.' : 'Mode offline aktif.', 'success');
    }
    function clearAiKey() {
      try { localStorage.removeItem('doelpro_gemini_key'); } catch (e) {}
      document.getElementById('geminiKeyInput').value = '';
      updateAiLabel(); closeAiModal();
      showToast('Kunci API dihapus. Kembali ke mode template/lokal.', 'info');
    }

    // Tab Navigation
    function switchTab(tab) {
      currentTab = tab;
      ['tabBtnLegal','tabBtnGeneral','tabBtnBundle','tabBtnProposal'].forEach(id => {
        const b = document.getElementById(id);
        b.classList.remove('active');
        b.classList.add('text-[#e6e9da]');
      });
      const activeId = tab === 'legal' ? 'tabBtnLegal' : tab === 'general' ? 'tabBtnGeneral' : tab === 'bundle' ? 'tabBtnBundle' : 'tabBtnProposal';
      document.getElementById(activeId).classList.add('active');
      document.getElementById(activeId).classList.remove('text-[#e6e9da]');

      document.getElementById('viewLegal').classList.toggle('hidden', tab !== 'legal');
      document.getElementById('viewProcessor').classList.toggle('hidden', tab !== 'general');
      document.getElementById('viewBundle')?.classList.toggle('hidden', tab !== 'bundle');
      document.getElementById('viewProposal').classList.toggle('hidden', tab !== 'proposal');
      if (tab === 'bundle') { try { renderBundleItems(); renderBundleArchives(); } catch (e) { console.error(e); } }
      if (tab === 'proposal') setTimeout(renderRabChart, 60);
    }

    /* ==================== STUDIO DOKUMEN HUKUM LENGKAP ==================== */

    let kopLogoDataUrl = '';
    const CATEGORY_KEY_FIELDS = {
      pn_perdata: {
        pasal: 'Pasal 1365 KUHPerdata (PMH) / Pasal 1243 KUHPerdata (Wanprestasi), Pasal 118 HIR, & Pasal 180 HIR.',
        fields: [
          { k:'tgl_awal', label:'Tanggal Perjanjian / Awal Kejadian', ph:'mis. 10 Januari 2025' },
          { k:'objek', label:'Objek Sengketa (Barang/Tanah/Dana)', ph:'mis. 1 unit ruko / uang muka Rp 350 jt' },
          { k:'pelanggaran', label:'Perbuatan / Kelalaian Tergugat', ph:'mis. tidak menyerahkan unit hingga batas waktu' },
          { k:'somasi', label:'Tanggal Somasi / Teguran', ph:'mis. 15 Sept 2026 & 5 Okt 2026' },
          { k:'kerugian', label:'Total Kerugian / Tuntutan (Rp)', ph:'mis. Rp 450.000.000' },
          { k:'tambahan', label:'Sita / Dwangsom (Opsional)', ph:'mis. dwangsom Rp 1.000.000/hari' }
        ]
      },
      pn_pidana: {
        pasal: 'Pasal 54–56, Pasal 143 ayat (2), Pasal 156 ayat (1), & Pasal 182–184 KUHAP.',
        fields: [
          { k:'nomor_lp', label:'No. LP / Dakwaan / Register', ph:'mis. LP/B/123/2026 atau Reg. 215/Pid.B' },
          { k:'tempus', label:'Waktu & Tempat Kejadian', ph:'mis. 12 Mei 2026 di Jakarta Pusat' },
          { k:'pasal_sangka', label:'Pasal yang Disangkakan/Didakwakan', ph:'mis. Pasal 378 KUHP' },
          { k:'keberatan', label:'Poin Keberatan / Pembelaan Utama', ph:'mis. uraian dakwaan tidak cermat / alibi' }
        ]
      },
      contract: {
        pasal: 'Pasal 1320 & Pasal 1338 KUHPerdata (Asas Kebebasan Berkontrak & Pacta Sunt Servanda).',
        fields: [
          { k:'ruang_lingkup', label:'Ruang Lingkup Pekerjaan / Objek', ph:'mis. pembuatan & pemeliharaan aplikasi web' },
          { k:'durasi', label:'Jangka Waktu / Masa Berlaku', ph:'mis. 12 bulan sejak penandatanganan' },
          { k:'nilai_skema', label:'Nilai & Skema Pembayaran', ph:'mis. Rp 180 jt (termin 30%-40%-30%)' },
          { k:'kerahasiaan', label:'Masa Kerahasiaan / Denda', ph:'mis. rahasia 2 tahun, denda 1%/minggu' }
        ]
      },
      pa: {
        pasal: 'UU No. 1/1974 jo. UU No. 16/2019, Pasal 19 huruf f PP No. 9/1975, & Pasal 116 huruf f KHI.',
        fields: [
          { k:'tgl_nikah', label:'Tanggal Nikah & KUA', ph:'mis. 14 Juni 2018 di KUA Pasar Minggu' },
          { k:'no_akta', label:'Nomor Kutipan Akta Nikah', ph:'mis. 0412/088/VI/2018' },
          { k:'anak', label:'Jumlah & Usia Anak', ph:'mis. 1 anak usia 6 tahun' },
          { k:'awal_konflik', label:'Mulai Konflik & Pisah Rumah', ph:'mis. konflik 2024, pisah Jan 2026' },
          { k:'penyebab', label:'Penyebab Utama Perselisihan', ph:'mis. nafkah tidak layak / perselisihan terus-menerus' },
          { k:'hak_asuh', label:'Permohonan Hak Asuh / Nafkah', ph:'mis. hadhanah pada Penggugat' }
        ]
      },
      ptun: {
        pasal: 'Pasal 1 angka 9, 10, 12 UU 51/2009, Pasal 53 & 55 UU 5/1986, UU 30/2014 AP & Perma 6/2018.',
        fields: [
          { k:'ktun', label:'Nomor & Tentang KTUN Sengketa', ph:'mis. SK No. 45/2026 tgl 10 Juli 2026' },
          { k:'tgl_tahu', label:'Tanggal Diketahui Penggugat', ph:'mis. 20 Juli 2026' },
          { k:'upaya_adm', label:'Tanggal Upaya Administratif', ph:'mis. Keberatan tgl 1 Agustus 2026' },
          { k:'uu_dilanggar', label:'Pasal UU / AUPB yang Dilanggar', ph:'mis. asas kecermatan & kepastian hukum' }
        ]
      },
      agraria: {
        pasal: 'Pasal 19 UU No. 5 Tahun 1960 (UUPA) & Pasal 32 PP No. 24 Tahun 1997 tentang Pendaftaran Tanah.',
        fields: [
          { k:'alas_hak', label:'Jenis & No. Sertifikat / Girik', ph:'mis. SHM No. 1234 / Girik C.22' },
          { k:'luas_letak', label:'Luas & Letak Tanah', ph:'mis. 350 m² di Kel. Margahayu, Bekasi' },
          { k:'riwayat', label:'Asal / Tahun Penguasaan', ph:'mis. dikuasai terus-menerus sejak 1998' },
          { k:'masalah', label:'Dugaan Masalah / Keberatan', ph:'mis. tumpang tindih batas tanpa persetujuan' }
        ]
      },
      phi: {
        pasal: 'UU No. 2 Tahun 2004 tentang PPHI, UU No. 6 Tahun 2023 (Cipta Kerja) jo. Putusan MK No. 168/PUU-XXI/2023, serta PP No. 35 Tahun 2021 (Pasal 40 ayat 1–5 & Pasal 41–57).',
        fields: [
          { k:'tgl_masuk', label:'Tanggal Mulai Kerja', ph:'mis. 17 November 2008' },
          { k:'tgl_phk', label:'Tanggal Kejadian / PHK', ph:'mis. 20 Oktober 2025' },
          { k:'upah_pokok', label:'Upah Pokok / Bulan (Rp) ✓', ph:'mis. 40000000', num: true },
          { k:'tunj_tetap', label:'Tunjangan Tetap / Bulan (Rp) ✓', ph:'mis. 13000000 (jabatan/keluarga tetap)', num: true },
          { k:'tunj_tidak_tetap', label:'Tunjangan Tidak Tetap (Rp) — bukan dasar', ph:'mis. 3000000 (makan/transport/lembur)', num: true },
          { k:'alasan_phk', label:'Alasan PHK (Faktor Pengali UP)', type: 'select', options: [
            { v: '1', t: '1× UP — PHK sepihak / efisiensi mencegah rugi / tutup bukan rugi / merger' },
            { v: '0.5', t: '0,5× UP — Efisiensi rugi / pailit / pelanggaran SP-3 / force majeure tutup' },
            { v: '1.75', t: '1,75× UP — Pensiun usia pensiun (Pasal 56 PP 35/2021)' },
            { v: '2', t: '2× UP — Meninggal dunia / sakit berkepanjangan ≥ 12 bln akibat kerja' },
            { v: '0', t: '0× UP & 0× UPMK — Resign sukarela / mangkir (hanya UPH & uang pisah)' }
          ]},
          { k:'sisa_cuti', label:'Sisa Cuti Belum Diambil (Hari)', ph:'mis. 6', num: true },
          { k:'uph_lain', label:'Ongkos Pulang / Hak Lain PK-PP-PKB (Rp)', ph:'mis. 0', num: true },
          { k:'tenggat', label:'Tenggat Jadwal Bipartit', ph:'mis. 7 hari kerja' }
        ]
      },
      opinion_upaya: {
        pasal: 'Pasal 1238 & Pasal 1243 KUHPerdata (Somasi & Wanprestasi) serta ketentuan hukum terkait.',
        fields: [
          { k:'dasar_hub', label:'Dasar Perjanjian / Hubungan', ph:'mis. Surat Perjanjian Pinjaman tgl 10 Jan 2026' },
          { k:'nominal', label:'Kewajiban / Nominal Tertunggak', ph:'mis. Rp 120.000.000' },
          { k:'jatuh_tempo', label:'Tanggal Jatuh Tempo', ph:'mis. 10 Oktober 2026' },
          { k:'tenggat_som', label:'Tenggat Tanggapan Somasi', ph:'mis. 7 hari kalender' }
        ]
      }
    };

    const ID_MONTHS = { januari:0, februari:1, pebruari:1, maret:2, april:3, mei:4, juni:5, juli:6, agustus:7, september:8, oktober:9, november:10, nopember:10, desember:11, jan:0, feb:1, mar:2, apr:3, jun:5, jul:6, agu:7, ags:7, sep:8, okt:9, nov:10, des:11 };

    function parseIdDate(str) {
      if (!str) return null;
      const s = String(str).trim().toLowerCase();
      let m = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
      if (m) return new Date(+m[1], +m[2]-1, +m[3]);
      m = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
      if (m) return new Date(+m[3], +m[2]-1, +m[1]);
      m = s.match(/(\d{1,2})\s+([a-z]+)\s+(\d{4})/);
      if (m && ID_MONTHS[m[2]] !== undefined) return new Date(+m[3], ID_MONTHS[m[2]], +m[1]);
      const d = new Date(str);
      return isNaN(d.getTime()) ? null : d;
    }

    function parseRp(str) {
      if (!str) return 0;
      const cleaned = String(str).replace(/[^\d]/g, '');
      return cleaned ? parseInt(cleaned, 10) : 0;
    }

    function fmtRp(n) {
      return 'Rp ' + Math.round(n || 0).toLocaleString('id-ID');
    }

    function calcPhiRights() {
      const dStart = parseIdDate(kpVal('tgl_masuk'));
      const dEnd = parseIdDate(kpVal('tgl_phk'));
      let years = 0, months = 0, days = 0, masaValid = false;
      if (dStart && dEnd && dEnd >= dStart) {
        masaValid = true;
        years = dEnd.getFullYear() - dStart.getFullYear();
        months = dEnd.getMonth() - dStart.getMonth();
        days = dEnd.getDate() - dStart.getDate();
        if (days < 0) { months -= 1; days += 30; }
        if (months < 0) { years -= 1; months += 12; }
      }
      const upahPokok = parseRp(kpVal('upah_pokok'));
      const tunjTetap = parseRp(kpVal('tunj_tetap'));
      const tunjTidakTetap = parseRp(kpVal('tunj_tidak_tetap'));
      const upahDasar = upahPokok + tunjTetap;

      const faktorEl = document.getElementById('kp_alasan_phk');
      const faktor = faktorEl ? parseFloat(faktorEl.value) : 1;
      const alasanText = faktorEl ? faktorEl.options[faktorEl.selectedIndex].text : '1× UP';

      // Pasal 40 ayat (2) PP 35/2021 — Uang Pesangon (UP)
      let upBulan = 0;
      if (masaValid) {
        if (years < 1) upBulan = 1;
        else if (years < 2) upBulan = 2;
        else if (years < 3) upBulan = 3;
        else if (years < 4) upBulan = 4;
        else if (years < 5) upBulan = 5;
        else if (years < 6) upBulan = 6;
        else if (years < 7) upBulan = 7;
        else if (years < 8) upBulan = 8;
        else upBulan = 9;
      }

      // Pasal 40 ayat (3) PP 35/2021 — UPMK
      let upmkBulan = 0;
      if (masaValid && years >= 3) {
        if (years < 6) upmkBulan = 2;
        else if (years < 9) upmkBulan = 3;
        else if (years < 12) upmkBulan = 4;
        else if (years < 15) upmkBulan = 5;
        else if (years < 18) upmkBulan = 6;
        else if (years < 21) upmkBulan = 7;
        else if (years < 24) upmkBulan = 8;
        else upmkBulan = 10;
      }

      const upFaktor = faktor;
      const upmkFaktor = faktor === 0 ? 0 : 1;
      const nilaiUP = upBulan * upFaktor * upahDasar;
      const nilaiUPMK = upmkBulan * upmkFaktor * upahDasar;

      const sisaCuti = parseRp(kpVal('sisa_cuti'));
      const uphCuti = upahDasar > 0 && sisaCuti > 0 ? Math.round((sisaCuti / 25) * upahDasar) : 0;
      const uphLain = parseRp(kpVal('uph_lain'));
      const nilaiUPH = uphCuti + uphLain;
      const total = nilaiUP + nilaiUPMK + nilaiUPH;

      return { masaValid, years, months, days, upahPokok, tunjTetap, tunjTidakTetap, upahDasar, faktor, alasanText, upBulan, upmkBulan, upmkFaktor, nilaiUP, nilaiUPMK, sisaCuti, uphCuti, uphLain, nilaiUPH, total };
    }

    function updatePhiCalcPreview() {
      const panel = document.getElementById('phiCalcSummary');
      if (!panel) return;
      const c = calcPhiRights();
      const masaStr = c.masaValid ? `${c.years} tahun ${c.months} bulan ${c.days} hari` : 'Isi Tgl Mulai & Tgl PHK (mis. 17 November 2008)';
      panel.innerHTML = `
        <div class="text-[10px] font-extrabold text-[#1c2419] flex items-center justify-between border-b border-[#c5cdb5] pb-1 mb-1.5">
          <span>📊 Rincian Otomatis Dasar Upah &amp; Hak PHK (PP 35/2021 jo. Putusan MK 168/PUU-XXI/2023)</span>
        </div>
        <div class="grid grid-cols-1 sm:grid-cols-2 gap-x-3 gap-y-0.5 text-[10px] text-slate-700">
          <div>• <strong>Masa Kerja:</strong> ${escapeHtml(masaStr)}</div>
          <div>• <strong>Upah Dasar Pesangon / bln:</strong> <span class="font-bold text-[#1c2419]">${fmtRp(c.upahDasar)}</span> <span class="text-slate-500">(Pokok + Tunj. Tetap)</span></div>
          <div class="text-slate-500 sm:col-span-2">↳ <em>Tidak masuk dasar pesangon:</em> Tunjangan Tidak Tetap ${fmtRp(c.tunjTidakTetap)} (Pasal 40 ayat 5 PP 35/2021)</div>
          <div>• <strong>Uang Pesangon (UP):</strong> ${c.upBulan} bln × ${String(c.faktor).replace('.',',')}× = <strong class="text-[#1c2419]">${fmtRp(c.nilaiUP)}</strong></div>
          <div>• <strong>UPMK (Penghargaan Masa Kerja):</strong> ${c.upmkBulan} bln × ${c.upmkFaktor}× = <strong class="text-[#1c2419]">${fmtRp(c.nilaiUPMK)}</strong></div>
          <div>• <strong>UPH (Penggantian Hak):</strong> Cuti (${c.sisaCuti}/25) ${fmtRp(c.uphCuti)} + Lain ${fmtRp(c.uphLain)} = <strong class="text-[#1c2419]">${fmtRp(c.nilaiUPH)}</strong></div>
          <div class="bg-[#27351e] text-[#f6e27a] rounded-lg px-2 py-1 font-extrabold flex items-center justify-between">
            <span>TOTAL (paling sedikit):</span>
            <span>${fmtRp(c.total)}</span>
          </div>
        </div>
        <p class="text-[9px] text-slate-500 mt-1 leading-tight">Catatan hukum terbaru: Komponen penggantian perumahan/pengobatan 15% sudah dihapus dalam PP 35/2021. Putusan MK No. 168/PUU-XXI/2023 menegaskan perhitungan di atas adalah batas <em>paling sedikit</em> (jika PK/PP/PKB menetapkan lebih tinggi, berlaku yang lebih menguntungkan pekerja).</p>
      `;
    }

    const TEMPLATE_KEY_FIELDS = {
      // Daftar Alat Bukti
      alat_bukti: {
        title: 'Kelengkapan Daftar Inventaris Alat Bukti',
        desc: 'Cukup lengkapi Nomor Perkara, Pengadilan, dan daftar bukti surat (P-1 s.d. P-n) di bawah.',
        hideFacts: true, hidePetitum: true,
        fields: [
          { k:'pihak_pengaju', label:'Pihak yang Mengajukan Bukti', ph:'Penggugat / Tergugat / Pemohon' },
          { k:'status_bukti', label:'Status Legalisasi / Meterai', ph:'Semua bermeterai cukup & dicocokkan asli' }
        ]
      },
      // Replik
      replik_pn: {
        title: 'Kelengkapan Replik Perdata',
        desc: 'Tanggapan Penggugat atas Eksepsi dan Jawaban Tergugat.',
        factsLabel: 'Tanggapan atas Eksepsi & Jawaban Tergugat:',
        petitumLabel: 'Penegasan Petitum Replik (1 poin per baris):',
        fields: [
          { k:'tgl_jawaban', label:'Tanggal Jawaban yang Ditanggapi', ph:'mis. 12 Desember 2026' },
          { k:'poin_eksepsi', label:'Eksepsi yang Ditolak', ph:'mis. Kewenangan relatif / Obscuur libel' },
          { k:'dalil_tetap', label:'Dalil Gugatan yang Dipertahankan', ph:'mis. Bukti kepemilikan & wanprestasi' },
          { k:'tuntutan_replik', label:'Permohonan Akhir Replik', ph:'Menolak eksepsi & mengabulkan gugatan' }
        ]
      },
      replik_pid: {
        title: 'Kelengkapan Replik / Duplik Pidana',
        desc: 'Tanggapan Penuntut Umum atas Pledoi atau Duplik Penasihat Hukum.',
        factsLabel: 'Tanggapan Yuridis & Fakta Persidangan:',
        petitumLabel: 'Permohonan Akhir (1 poin per baris):',
        fields: [
          { k:'tgl_pledoi', label:'Tanggal Pledoi / Replik yang Ditanggapi', ph:'mis. 18 Desember 2026' },
          { k:'pasal_dakwa', label:'Pasal yang Dipertahankan / Dibantah', ph:'mis. Pasal 378 KUHP' },
          { k:'fakta_kunci', label:'Fakta Persidangan / Saksi Kunci', ph:'mis. Keterangan saksi & barang bukti' },
          { k:'sikap_akhir', label:'Kesimpulan Sikap Akhir', ph:'Tetap pada tuntutan / pembelaan' }
        ]
      },
      // Kesimpulan
      kesimpulan_pn: {
        title: 'Kelengkapan Kesimpulan Perdata',
        desc: 'Ringkasan seluruh fakta persidangan, bukti surat, dan saksi sebelum putusan.',
        factsLabel: 'Ringkasan Fakta & Analisis Alat Bukti:',
        petitumLabel: 'Permohonan Putusan Akhir (1 poin per baris):',
        fields: [
          { k:'tgl_sidang_akhir', label:'Tanggal Sidang Kesimpulan', ph:'mis. 20 Januari 2027' },
          { k:'bukti_utama', label:'Alat Bukti Surat & Saksi Kunci', ph:'mis. Bukti P-1 s.d. P-5 & 2 saksi' },
          { k:'fakta_terbukti', label:'Fakta Hukum yang Terbukti', ph:'mis. Wanprestasi & kerugian materiil' },
          { k:'simpulan', label:'Ringkasan Permohonan Akhir', ph:'Mengabulkan gugatan seluruhnya' }
        ]
      },
      // Pledoi
      pledoi: {
        title: 'Kelengkapan Pledoi / Nota Pembelaan',
        desc: 'Pembelaan atas surat dakwaan & tuntutan Jaksa Penuntut Umum.',
        factsLabel: 'Analisis Fakta Persidangan & Pembelaan Yuridis:',
        petitumLabel: 'Permohonan Putusan Pembelaan (1 poin per baris):',
        fields: [
          { k:'pasal_tuntut', label:'Pasal Dakwaan / Tuntutan JPU', ph:'mis. Pasal 378 KUHP (2 tahun)' },
          { k:'bantahan_unsur', label:'Unsur Pasal yang Tidak Terbukti', ph:'mis. Tidak ada niat jahat / tipu muslihat' },
          { k:'hal_meringankan', label:'Hal-Hal yang Meringankan Terdakwa', ph:'mis. Bersikap sopan, tulang punggung keluarga' },
          { k:'permohonan_vonis', label:'Permohonan Amar Putusan', ph:'Bebas (vrijspraak) / hukuman seringan-ringannya' }
        ]
      },
      // Dakwaan
      dakwaan: {
        title: 'Kelengkapan Surat Dakwaan (Pasal 143 KUHAP)',
        desc: 'Wajib memuat identitas lengkap terdakwa, waktu & tempat kejadian, serta uraian perbuatan.',
        factsLabel: 'Uraian Cermat, Jelas & Lengkap Perbuatan Pidana:',
        petitumLabel: 'Rumusan Pasal yang Didakwakan:',
        fields: [
          { k:'tempus', label:'Waktu Kejadian (Tempus Delicti)', ph:'mis. Sekira bulan Mei 2026' },
          { k:'locus', label:'Tempat Kejadian (Locus Delicti)', ph:'mis. Jl. Raya Serang Km 12, Tangerang' },
          { k:'perbuatan', label:'Ringkasan Perbuatan Pidana', ph:'mis. Melakukan penipuan jual beli' },
          { k:'pasal_dakwa', label:'Pasal yang Didakwakan', ph:'mis. Pasal 378 KUHP' }
        ]
      },
      // Upaya Hukum / Banding / Kasasi
      banding: {
        title: 'Kelengkapan Memori Banding / Kasasi / Verzet',
        desc: 'Keberatan yuridis atas pertimbangan hukum (ratio decidendi) putusan tingkat sebelumnya.',
        factsLabel: 'Keberatan atas Pertimbangan Hukum Putusan:',
        petitumLabel: 'Petitum Banding / Kasasi (1 poin per baris):',
        fields: [
          { k:'no_putusan', label:'Nomor & Tgl Putusan yang Dibanding', ph:'mis. 123/Pdt.G/2026 tgl 10 Des 2026' },
          { k:'tgl_nyata', label:'Tanggal Pernyataan Banding / Kasasi', ph:'mis. 18 Des 2026 (masih tenggang waktu)' },
          { k:'alasan_keberatan', label:'Alasan Keberatan Hakim / Judex Facti', ph:'mis. Salah menerapkan hukum pembuktian' },
          { k:'amar_dimohon', label:'Amar yang Dimohonkan', ph:'Membatalkan putusan PN & mengadili sendiri' }
        ]
      },
      // Somasi
      somasi: {
        title: 'Kelengkapan Somasi / Surat Teguran Hukum',
        desc: 'Teguran resmi sebelum upaya hukum pidana/perdata dengan batas waktu pemenuhan.',
        factsLabel: 'Kronologi Kewajiban & Wanprestasi:',
        petitumLabel: 'Tuntutan Pemenuhan & Konsekuensi Hukum:',
        fields: [
          { k:'dasar_tagihan', label:'Dasar Perjanjian / Invoice / Akta', ph:'mis. Perjanjian Pinjaman tgl 10 Jan 2026' },
          { k:'nominal', label:'Total Kewajiban / Tagihan (Rp)', ph:'mis. Rp 150.000.000' },
          { k:'batas_hari', label:'Batas Waktu Tanggapan (Hari Kerja)', ph:'mis. 7 (tujuh) hari kalender' },
          { k:'tindak_lanjut', label:'Langkah Hukum Jika Diabaikan', ph:'Gugatan PMH/Wanprestasi atau Laporan Polisi' }
        ]
      },
      // Surat Peringatan
      sp: {
        title: 'Kelengkapan Surat Peringatan (SP I / II / III)',
        desc: 'Peringatan tertulis sesuai Peraturan Perusahaan / PKB & UU Ketenagakerjaan.',
        factsLabel: 'Uraian Pelanggaran Disiplin / Tata Tertib:',
        petitumLabel: 'Sanksi, Masa Berlaku & Pembinaan:',
        fields: [
          { k:'tingkat_sp', label:'Tingkat SP', ph:'SP I / SP II / SP III' },
          { k:'pelanggaran', label:'Bentuk & Tanggal Pelanggaran', ph:'mis. Mangkir kerja 3 hari berturut-turut' },
          { k:'pasal_pp', label:'Pasal PP / PKB yang Dilanggar', ph:'mis. Pasal 24 ayat (2) PP Perusahaan' },
          { k:'masa_berlaku', label:'Masa Berlaku SP', ph:'6 (enam) bulan sejak diterbitkan' }
        ]
      },
      // Cerai Gugat / Talak
      cerai_gugat: {
        title: 'Kelengkapan Permohonan Cerai Gugat / Talak',
        desc: 'Data Akta Nikah, alasan perceraian, anak, serta nafkah bila diminta.',
        factsLabel: 'Kronologi Rumah Tangga & Alasan Perceraian:',
        petitumLabel: 'Petitum Perceraian / Hadhanah / Nafkah:',
        fields: [
          { k:'no_nikah', label:'No. & Tanggal Akta Nikah / KUA', ph:'mis. 123/45/VI/2019 KUA Rajeg' },
          { k:'alasan_cerai', label:'Alasan Perceraian (Pasal 116 KHI)', ph:'mis. Perselisihan terus-menerus sejak 2024' },
          { k:'data_anak', label:'Nama & Umur Anak (jika ada)', ph:'mis. A (6 thn), tinggal bersama Ibu' },
          { k:'nafkah', label:'Permintaan Nafkah / Hak Asuh', ph:'mis. Hak asuh & nafkah anak Rp 2 jt/bln' }
        ]
      },
      // Blokir / Keberatan Tanah
      agr_blokir: {
        title: 'Kelengkapan Permohonan Blokir / Keberatan Tanah',
        desc: 'Identitas sertifikat, luas, letak bidang tanah, dan alasan sengketa/blokir.',
        factsLabel: 'Uraian Kepemilikan & Alasan Keberatan/Blokir:',
        petitumLabel: 'Permohonan kepada Kepala Kantor Pertanahan:',
        fields: [
          { k:'no_shm', label:'Jenis & Nomor Hak (SHM/HGB/Girik)', ph:'mis. SHM No. 01234/Rajeg' },
          { k:'luas_letak', label:'Luas & Letak Tanah', ph:'mis. 250 m² di Ds. Rajeg Mulya' },
          { k:'dasar_klaim', label:'Dasar Hak / Sengketa', ph:'mis. Akta Jual Beli / gugatan terdaftar' },
          { k:'jangka_blokir', label:'Tujuan Permohonan', ph:'Pencatatan blokir / penundaan penerbitan SHM' }
        ]
      },
      // Itsbat / Dispensasi
      itsbat: {
        title: 'Kelengkapan Permohonan Itsbat Nikah / Dispensasi',
        desc: 'Data peristiwa pernikahan atau alasan mendesak dispensasi kawin.',
        factsLabel: 'Uraian Peristiwa & Alasan Permohonan:',
        petitumLabel: 'Permohonan Penetapan Pengadilan:',
        fields: [
          { k:'tgl_peristiwa', label:'Tanggal Pernikahan / Rencana Nikah', ph:'mis. 10 Januari 2020' },
          { k:'wali_saksi', label:'Nama Wali & 2 Saksi Nikah', ph:'mis. Wali ayah kandung; saksi Bpk. A & B' },
          { k:'alasan_perm', label:'Alasan Pengajuan ke PA', ph:'mis. Belum tercatat di KUA / untuk akta anak' },
          { k:'kua_tujuan', label:'KUA Tujuan Pencatatan', ph:'mis. KUA Kec. Rajeg' }
        ]
      },
      // Generic per mode fallback
      _contract: {
        title: 'Kelengkapan Draf Perjanjian / Kontrak',
        desc: 'Rincian inti kesepakatan yang wajib masuk ke pasal-pasal perjanjian.',
        factsLabel: 'Ruang Lingkup, Hak & Kewajiban Para Pihak:',
        petitumLabel: 'Ketentuan Khusus, Sanksi & Penyelesaian Sengketa:',
        fields: [
          { k:'objek_pks', label:'Objek / Ruang Lingkup Perjanjian', ph:'mis. Jasa konsultasi / jual beli / sewa ruko' },
          { k:'jangka_waktu', label:'Jangka Waktu / Tanggal Mulai–Akhir', ph:'mis. 12 bulan (1 Jan – 31 Des 2027)' },
          { k:'skema_bayar', label:'Skema Pembayaran / Nilai', ph:'mis. Termin 50% DP & 50% selesai' },
          { k:'sanksi_batal', label:'Sanksi Wanprestasi / Pengakhiran', ph:'mis. Denda 1‰/hari & musyawarah/PN' }
        ]
      },
      _jawaban: {
        title: 'Kelengkapan Jawaban / Eksepsi / Duplik',
        desc: 'Tanggapan pihak Tergugat / Termohon atas gugatan atau dakwaan yang terdaftar.',
        factsLabel: 'Eksepsi & Jawaban atas Pokok Perkara:',
        petitumLabel: 'Petitum Tergugat / Permohonan Penolakan:',
        fields: [
          { k:'tgl_gugatan', label:'Tanggal Gugatan / Dakwaan yang Ditanggapi', ph:'mis. 05 Januari 2027' },
          { k:'poin_eksepsi', label:'Poin Eksepsi (jika ada)', ph:'mis. Kompetensi absolut/relatif, kurang pihak' },
          { k:'bantahan_pokok', label:'Dalil Bantahan Pokok Perkara', ph:'mis. Tidak ada wanprestasi / sudah lunas' },
          { k:'rekonvensi', label:'Gugat Balik / Rekonvensi (opsional)', ph:'Kosongkan jika tidak ada rekonvensi' }
        ]
      },
      _opinion: {
        title: 'Kelengkapan Legal Opinion (Pendapat Hukum)',
        desc: 'Struktur analisis yuridis: posisi kasus, isu hukum, dasar hukum, risiko & rekomendasi.',
        factsLabel: 'Posisi Kasus & Fakta Hukum Utama:',
        petitumLabel: 'Kesimpulan, Analisis Risiko & Rekomendasi:',
        fields: [
          { k:'isu_hukum', label:'Isu Hukum Utama (Legal Issues)', ph:'mis. Apakah klien dapat digugat wanprestasi?' },
          { k:'dasar_aturan', label:'UU / Yurisprudensi Acuan', ph:'mis. Pasal 1243 KUHPerdata, Putusan MA...' },
          { k:'risiko_hukum', label:'Tingkat & Peta Risiko', ph:'mis. Sedang — potensi tuntutan ganti rugi' },
          { k:'rekomendasi', label:'Rekomendasi Langkah Strategis', ph:'mis. Mediasi terlebih dahulu & addendum' }
        ]
      }
    };

    function getTemplateFieldConfig(catKey, tpl) {
      const id = (tpl && tpl.id) || '';
      const mode = (tpl && tpl.mode) || '';
      if (TEMPLATE_KEY_FIELDS[id]) return TEMPLATE_KEY_FIELDS[id];
      if (id === 'dakwaan_sub' || id === 'dakwaan_alt') return TEMPLATE_KEY_FIELDS.dakwaan;
      if (id === 'cerai_talak') return TEMPLATE_KEY_FIELDS.cerai_gugat;
      if (id === 'agr_keberatan') return TEMPLATE_KEY_FIELDS.agr_blokir;
      if (id === 'dispensasi') return TEMPLATE_KEY_FIELDS.itsbat;
      if (mode === 'contract') return TEMPLATE_KEY_FIELDS._contract;
      if (mode === 'opinion') return TEMPLATE_KEY_FIELDS._opinion;
      if (mode === 'court_jawaban') return TEMPLATE_KEY_FIELDS._jawaban;
      if (mode === 'notice' && id !== 'phi_bipartit' && id !== 'phi_tripartit' && id !== 'phi_phk') return TEMPLATE_KEY_FIELDS.somasi;
      return CATEGORY_KEY_FIELDS[catKey] || CATEGORY_KEY_FIELDS.pn_perdata;
    }

    function renderDynamicKeyPoints() {
      const catKey = document.getElementById('legalCat').value;
      const cat = LEGAL_LIBRARY[catKey];
      const tplId = document.getElementById('legalTpl') ? document.getElementById('legalTpl').value : '';
      const tpl = cat && cat.templates ? (cat.templates.find(t => t.id === tplId) || cat.templates[0]) : null;
      const cfg = getTemplateFieldConfig(catKey, tpl);
      const box = document.getElementById('dynamicKeyPoints');
      const titleEl = document.getElementById('dynamicKeyPointsTitle');
      const descEl = document.getElementById('dynamicKeyPointsDesc');
      const factsWrap = document.getElementById('legFactsWrap');
      const petWrap = document.getElementById('legPetitumWrap');
      const factsLbl = document.getElementById('legFactsLabel');
      const petLbl = document.getElementById('legPetitumLabel');
      if (!box) return;

      if (titleEl) {
        titleEl.innerHTML = `<i data-lucide="list-checks" class="w-3.5 h-3.5 text-[#2f3e24]"></i> ${escapeHtml(cfg.title || 'Kolom Kelengkapan Dokumen (Sesuai Template Master)')}`;
      }
      if (descEl) {
        descEl.textContent = cfg.desc || (tpl ? `Mengacu pada master "${tpl.ref}". Lengkapi poin di bawah sesuai kebutuhan dokumen ini.` : 'Lengkapi poin singkat di bawah sesuai dokumen yang dipilih.');
      }
      if (factsWrap) factsWrap.classList.toggle('hidden', !!cfg.hideFacts);
      if (petWrap) petWrap.classList.toggle('hidden', !!cfg.hidePetitum);
      if (factsLbl) factsLbl.textContent = cfg.factsLabel || 'Duduk Perkara / Kronologi / Pokok Kesepakatan (Posita):';
      if (petLbl) petLbl.textContent = cfg.petitumLabel || 'Tuntutan / Petitum / Klausul Tambahan (1 poin per baris):';

      const poaJump = (tpl && tpl.mode === 'poa')
        ? `<div class="sm:col-span-2 rounded-xl bg-amber-50 border border-[#d4af37]/70 p-2.5 flex flex-wrap items-center justify-between gap-2">
            <span class="text-[10.5px] font-bold text-[#1c2419]">📜 Dokumen ini adalah <strong>Surat Kuasa Khusus</strong> — gunakan panel khusus agar kolom Pemberi Kuasa, Advokat &amp; Tahapan Kuasa lebih lengkap.</span>
            <button type="button" onclick="openMasterQuick('skk')" class="px-2.5 py-1 rounded-lg bg-[#27351e] text-[#f6e27a] text-[10px] font-bold shrink-0">Buka Mode SKK</button>
          </div>`
        : '';

      const isPhiCalc = (catKey === 'phi' && (!TEMPLATE_KEY_FIELDS[tplId]));
      box.innerHTML = poaJump + cfg.fields.map(f => {
        if (f.type === 'select') {
          return `<div class="sm:col-span-2">
            <label for="kp_${f.k}" class="block text-[10px] font-bold text-[#27351e] mb-0.5">${escapeHtml(f.label)}</label>
            <select id="kp_${f.k}" onchange="updatePhiCalcPreview()" class="w-full rounded-lg border border-[#c5cdb5] bg-white px-2.5 py-1.5 text-[11px] focus:outline-none focus:ring-2 focus:ring-[#435733]/40">
              ${f.options.map(o => `<option value="${o.v}">${escapeHtml(o.t)}</option>`).join('')}
            </select>
          </div>`;
        }
        const ev = isPhiCalc ? ' oninput="updatePhiCalcPreview()"' : '';
        return `<div>
          <label for="kp_${f.k}" class="block text-[10px] font-bold text-[#27351e] mb-0.5">${escapeHtml(f.label)}</label>
          <input id="kp_${f.k}" type="text"${ev} placeholder="${escapeHtml(f.ph)}" class="w-full rounded-lg border border-[#c5cdb5] bg-white px-2.5 py-1.5 text-[11px] focus:outline-none focus:ring-2 focus:ring-[#435733]/40">
        </div>`;
      }).join('') + (isPhiCalc ? `<div id="phiCalcSummary" class="sm:col-span-2 mt-1 rounded-xl bg-white border border-[#435733]/40 p-2.5"></div>` : '');
      if (isPhiCalc) updatePhiCalcPreview();
      if (window.lucide) lucide.createIcons();
    }

    function kpVal(k) {
      const el = document.getElementById('kp_' + k);
      return el ? el.value.trim() : '';
    }

    function composeFromKeyPoints(target = 'all') {
      const catKey = document.getElementById('legalCat').value;
      const cat = LEGAL_LIBRARY[catKey];
      const cfg = CATEGORY_KEY_FIELDS[catKey] || CATEGORY_KEY_FIELDS.pn_perdata;
      const p1 = document.getElementById('p1Name').value.trim() || cat.p1Role;
      const p2 = document.getElementById('p2Name').value.trim() || cat.p2Role;
      const facts = [];
      const petitum = [];

      if (catKey === 'pn_perdata') {
        if (kpVal('tgl_awal') || kpVal('objek')) facts.push(`Bahwa pada ${kpVal('tgl_awal') || 'tanggal sebagaimana bukti terlampir'}, antara ${p1} (${cat.p1Role}) dan ${p2} (${cat.p2Role}) telah terdapat hubungan hukum mengenai ${kpVal('objek') || 'objek sengketa'}.`);
        if (kpVal('pelanggaran')) facts.push(`Bahwa namun demikian, ${p2} telah melakukan tindakan/kelalaian berupa ${kpVal('pelanggaran')} yang menimbulkan kerugian nyata bagi ${p1}.`);
        if (kpVal('somasi')) facts.push(`Bahwa ${p1} telah berupaya menyelesaikan secara baik serta mengirimkan teguran resmi (somasi) pada ${kpVal('somasi')}, namun tidak diindahkan oleh ${p2}.`);
        if (kpVal('kerugian')) facts.push(`Bahwa akibat tindakan tersebut, ${p1} menderita kerugian sebesar ${kpVal('kerugian')}.`);
        petitum.push(`Mengabulkan gugatan ${cat.p1Role} untuk seluruhnya;`);
        petitum.push(`Menyatakan perbuatan ${cat.p2Role} melawan hukum / wanprestasi yang merugikan ${cat.p1Role};`);
        if (kpVal('kerugian')) petitum.push(`Menghukum ${cat.p2Role} membayar ganti rugi sebesar ${kpVal('kerugian')} secara tunai dan seketika;`);
        if (kpVal('tambahan')) petitum.push(`Menghukum ${cat.p2Role} memenuhi ketentuan ${kpVal('tambahan')};`);
        petitum.push(`Membebankan seluruh biaya perkara kepada ${cat.p2Role}.`);
      } else if (catKey === 'pn_pidana') {
        if (kpVal('nomor_lp')) facts.push(`Bahwa perkara ini terdaftar/berdasarkan pada ${kpVal('nomor_lp')}.`);
        if (kpVal('tempus')) facts.push(`Bahwa peristiwa yang dipersoalkan disebutkan terjadi pada ${kpVal('tempus')}.`);
        if (kpVal('pasal_sangka')) facts.push(`Bahwa ketentuan pasal yang disangkakan/didakwakan adalah ${kpVal('pasal_sangka')}.`);
        if (kpVal('keberatan')) facts.push(`Bahwa pokok keberatan/pembelaan dari ${p1} adalah ${kpVal('keberatan')}.`);
        petitum.push(`Menerima dan mengabulkan permohonan/keberatan/pembelaan untuk seluruhnya;`);
        petitum.push(`Membebaskan atau melepaskan Terdakwa dari segala dakwaan/tuntutan hukum atau menjatuhkan putusan yang seringan-ringannya;`);
        petitum.push(`Memulihkan hak-hak Terdakwa dalam kedudukan, harkat, dan martabatnya.`);
      } else if (catKey === 'contract') {
        if (kpVal('ruang_lingkup')) facts.push(`Para Pihak sepakat ruang lingkup perjanjian mencakup ${kpVal('ruang_lingkup')}.`);
        if (kpVal('durasi')) facts.push(`Jangka waktu pelaksanaan Perjanjian berlaku selama ${kpVal('durasi')}.`);
        if (kpVal('nilai_skema')) facts.push(`Nilai dan skema pembayaran disepakati sebesar ${kpVal('nilai_skema')}.`);
        if (kpVal('kerahasiaan')) petitum.push(`Para Pihak wajib mematuhi ketentuan kerahasiaan dan/atau denda keterlambatan: ${kpVal('kerahasiaan')};`);
        petitum.push(`Apabila terjadi keadaan kahar (force majeure), pihak terdampak wajib memberitahukan tertulis paling lambat 7x24 jam;`);
        petitum.push(`Segala perselisihan diselesaikan secara musyawarah mufakat, atau melalui pengadilan yang disepakati.`);
      } else if (catKey === 'pa') {
        if (kpVal('tgl_nikah')) facts.push(`Bahwa ${p1} dan ${p2} adalah suami istri sah yang melangsungkan pernikahan pada ${kpVal('tgl_nikah')}${kpVal('no_akta') ? ` sesuai Kutipan Akta Nikah Nomor ${kpVal('no_akta')}` : ''}.`);
        if (kpVal('anak')) facts.push(`Bahwa selama perkawinan tersebut telah dikaruniai ${kpVal('anak')}.`);
        if (kpVal('awal_konflik')) facts.push(`Bahwa keharmonisan rumah tangga mulai terganggu sejak ${kpVal('awal_konflik')}.`);
        if (kpVal('penyebab')) facts.push(`Bahwa penyebab utama perselisihan tersebut adalah ${kpVal('penyebab')}.`);
        petitum.push(`Mengabulkan gugatan/permohonan ${cat.p1Role} untuk seluruhnya;`);
        petitum.push(`Menjatuhkan talak satu ba’in sughra / memberi izin ikrar talak sesuai ketentuan hukum Islam dan perundang-undangan;`);
        if (kpVal('hak_asuh')) petitum.push(`Menetapkan ${kpVal('hak_asuh')};`);
        petitum.push(`Membebankan biaya perkara menurut hukum.`);
      } else if (catKey === 'ptun') {
        if (kpVal('ktun')) facts.push(`Bahwa objek sengketa adalah Keputusan Tata Usaha Negara berupa ${kpVal('ktun')}.`);
        if (kpVal('tgl_tahu')) facts.push(`Bahwa ${p1} mengetahui keberadaan objek sengketa tersebut pada ${kpVal('tgl_tahu')}.`);
        if (kpVal('upaya_adm')) facts.push(`Bahwa ${p1} telah menempuh upaya administratif melalui ${kpVal('upaya_adm')} sesuai Perma No. 6/2018.`);
        if (kpVal('uu_dilanggar')) facts.push(`Bahwa penerbitan objek sengketa melanggar ${kpVal('uu_dilanggar')}.`);
        petitum.push(`Mengabulkan gugatan Penggugat untuk seluruhnya;`);
        petitum.push(`Menyatakan batal atau tidak sah KTUN objek sengketa;`);
        petitum.push(`Mewajibkan Tergugat untuk mencabut KTUN objek sengketa tersebut;`);
        petitum.push(`Menghukum Tergugat membayar biaya perkara.`);
      } else if (catKey === 'agraria') {
        if (kpVal('alas_hak') || kpVal('luas_letak')) facts.push(`Bahwa ${p1} memiliki kepentingan hukum atas bidang tanah dengan alas hak ${kpVal('alas_hak') || 'sebagaimana terlampir'} seluas/berlokasi di ${kpVal('luas_letak') || 'lokasi objek'}.`);
        if (kpVal('riwayat')) facts.push(`Bahwa tanah tersebut diperoleh dan ${kpVal('riwayat')}.`);
        if (kpVal('masalah')) facts.push(`Bahwa diajukan keberatan/permohonan karena ${kpVal('masalah')}.`);
        petitum.push(`Menerima dan mencatat keberatan/permohonan resmi ini;`);
        petitum.push(`Melakukan pemeriksaan data fisik, data yuridis, dan warkah pendaftaran tanah;`);
        petitum.push(`Memberikan penjelasan tertulis serta mengambil tindakan administratif sesuai ketentuan ATR/BPN.`);
      } else if (catKey === 'phi') {
        const c = calcPhiRights();
        if (kpVal('tgl_masuk') || c.upahDasar > 0) {
          const masaText = c.masaValid ? ` (masa kerja ${c.years} tahun ${c.months} bulan ${c.days} hari hingga ${kpVal('tgl_phk')})` : '';
          facts.push(`Bahwa ${p1} bekerja pada ${p2} sejak ${kpVal('tgl_masuk') || '-'}${masaText}.`);
          if (c.upahDasar > 0) {
            facts.push(`Bahwa rincian upah terakhir per bulan ${p1} terdiri atas: Upah Pokok ${fmtRp(c.upahPokok)}, Tunjangan Tetap ${fmtRp(c.tunjTetap)}${c.tunjTidakTetap > 0 ? `, serta Tunjangan Tidak Tetap ${fmtRp(c.tunjTidakTetap)} (tidak dihitung sebagai dasar pesangon)` : ''}. Sesuai Pasal 40 ayat (5) PP No. 35 Tahun 2021 jo. Pasal 157 UU Ketenagakerjaan (UU No. 6/2023), Upah Dasar perhitungan pesangon adalah ${fmtRp(c.upahDasar)},- per bulan (Upah Pokok + Tunjangan Tetap).`);
          }
        }
        if (kpVal('tgl_phk')) facts.push(`Bahwa pada tanggal ${kpVal('tgl_phk')}, terjadi perselisihan/tindakan pemutusan hubungan kerja (${c.alasanText}) yang belum diselesaikan secara musyawarah.`);
        facts.push(`Bahwa sesuai Pasal 3 ayat (1) UU No. 2 Tahun 2004 tentang PPHI, perselisihan hubungan industrial wajib diupayakan penyelesaian terlebih dahulu melalui perundingan bipartit secara musyawarah untuk mufakat.`);
        facts.push(`Bahwa berdasarkan PP No. 35 Tahun 2021 (Pasal 40 ayat 1–4) jo. Putusan MK No. 168/PUU-XXI/2023 (yang menghidupkan kembali frasa "paling sedikit" pada perhitungan uang pesangon), hak-hak normatif yang wajib diperhitungkan meliputi Uang Pesangon (UP), Uang Penghargaan Masa Kerja (UPMK), dan Uang Penggantian Hak (UPH).`);

        petitum.push(`Menjadwalkan perundingan bipartit secara tertulis dalam waktu paling lambat ${kpVal('tenggat') || '7 (tujuh) hari kerja'} sejak surat ini diterima;`);
        if (c.upahDasar > 0 && c.masaValid) {
          petitum.push(`Membayarkan Uang Pesangon (UP) sesuai Pasal 40 ayat (2) PP No. 35/2021: ${c.upBulan} bulan × ${String(c.faktor).replace('.',',')}× × ${fmtRp(c.upahDasar)} = ${fmtRp(c.nilaiUP)},-;`);
          petitum.push(`Membayarkan Uang Penghargaan Masa Kerja (UPMK) sesuai Pasal 40 ayat (3) PP No. 35/2021: ${c.upmkBulan} bulan × ${c.upmkFaktor}× × ${fmtRp(c.upahDasar)} = ${fmtRp(c.nilaiUPMK)},-;`);
          petitum.push(`Membayarkan Uang Penggantian Hak (UPH) sesuai Pasal 40 ayat (4) PP No. 35/2021: sisa cuti tahunan ${c.sisaCuti} hari (${c.sisaCuti}/25 × ${fmtRp(c.upahDasar)} = ${fmtRp(c.uphCuti)}) + biaya pulang/hak lain (${fmtRp(c.uphLain)}) = ${fmtRp(c.nilaiUPH)},-;`);
          petitum.push(`Total akumulasi hak PHK (paling sedikit) yang wajib diselesaikan sebesar ${fmtRp(c.total)},- (sebelum potongan pajak/hak tambahan dalam PK/PP/PKB bila ada);`);
        } else {
          petitum.push(`Menyelesaikan hak-hak normatif Pekerja berupa Uang Pesangon (UP), Uang Penghargaan Masa Kerja (UPMK), dan Uang Penggantian Hak (UPH) sesuai PP No. 35/2021 jo. Putusan MK No. 168/PUU-XXI/2023;`);
        }
        petitum.push(`Menuangkan hasil perundingan dalam Risalah Perundingan / Perjanjian Bersama.`);
      } else {
        if (kpVal('dasar_hub')) facts.push(`Bahwa berdasarkan ${kpVal('dasar_hub')}, terdapat hubungan hukum yang mengikat antara ${p1} dan ${p2}.`);
        if (kpVal('nominal') || kpVal('jatuh_tempo')) facts.push(`Bahwa kewajiban sebesar ${kpVal('nominal') || 'sebagaimana diperjanjikan'} telah jatuh tempo pada ${kpVal('jatuh_tempo') || 'tanggal jatuh tempo'} namun belum dipenuhi.`);
        petitum.push(`Menyelesaikan seluruh kewajiban${kpVal('nominal') ? ` sebesar ${kpVal('nominal')}` : ''} dalam tenggat paling lambat ${kpVal('tenggat_som') || '7 (tujuh) hari kalender'} sejak surat ini diterima;`);
        petitum.push(`Menghubungi pengirim/kuasa hukum untuk konfirmasi penyelesaian;`);
        petitum.push(`Apabila tidak diindahkan, kami akan menempuh langkah hukum perdata dan/atau pidana yang berlaku.`);
      }

      if ((target === 'all' || target === 'facts') && facts.length) {
        document.getElementById('legFacts').value = facts.join('\n');
      }
      if ((target === 'all' || target === 'petitum') && petitum.length) {
        document.getElementById('legPetitum').value = petitum.join('\n');
      }
      if (target === 'all' || target === 'extra') {
        document.getElementById('legExtra').value = `Dasar Hukum Otomatis: ${cfg.pasal}`;
      }
      generateLegalDoc(true);
      const labelMap = { facts: 'Duduk Perkara (Posita)', petitum: 'Tuntutan / Petitum', extra: 'Catatan Hukum & Pasal', all: 'Posita, Petitum & Pasal' };
      showToast(`${labelMap[target] || 'Kalimat'} berhasil diproses & dirangkai rapi!`);
    }

    const KOP_STANDBY_KEY = 'doelpro_kop_standby_v1';

    let kopLogoRightDataUrl = '';
    const KOP_FONT_OPTIONS = [
      ["'Times New Roman', Times, serif", 'Times New Roman'],
      ['Arial, sans-serif', 'Arial'],
      ['Calibri, Arial, sans-serif', 'Calibri'],
      ['Georgia, serif', 'Georgia'],
      ['Garamond, serif', 'Garamond']
    ];
    const KOP_SIZE_OPTIONS = ['8', '9', '9.5', '10', '11', '12', '13', '14', '15', '16', '18', '20', '22'];
    const KOP_SPACE_OPTIONS = ['1.0', '1.1', '1.15', '1.2', '1.25', '1.3', '1.5', '1.8', '2.0'];
    const KOP_FIELD_META = [
      ['name', 'Nama Instansi / Kantor'],
      ['tag', 'Sub-judul / Unit Kerja'],
      ['addr', 'Alamat Lengkap'],
      ['contact', 'Telp / Email / Web']
    ];
    const defaultKopFieldStyles = () => ({
      name: { font: "'Times New Roman', Times, serif", size: '15', spacing: '1.2' },
      tag: { font: "'Times New Roman', Times, serif", size: '12', spacing: '1.2' },
      addr: { font: "'Times New Roman', Times, serif", size: '10', spacing: '1.25' },
      contact: { font: "'Times New Roman', Times, serif", size: '9.5', spacing: '1.2' }
    });
    let kopFieldStyles = defaultKopFieldStyles();

    function updateKopLogoUi() {
      const hasL = !!kopLogoDataUrl;
      const hasR = !!kopLogoRightDataUrl;
      ['kopLogoLabel', 'genKopLogoLabel'].forEach(id => {
        const el = document.getElementById(id);
        if (el) el.textContent = hasL ? '✓ Logo Kiri' : 'Logo Kiri';
      });
      ['kopLogoRightLabel', 'genKopLogoRightLabel'].forEach(id => {
        const el = document.getElementById(id);
        if (el) el.textContent = hasR ? '✓ Logo Kanan' : 'Logo Kanan';
      });
      ['kopLogoLeftClear', 'genKopLogoLeftClear'].forEach(id => document.getElementById(id)?.classList.toggle('hidden', !hasL));
      ['kopLogoRightClear', 'genKopLogoRightClear'].forEach(id => document.getElementById(id)?.classList.toggle('hidden', !hasR));
    }

    function renderKopStyleControls() {
      const htmlStr = KOP_FIELD_META.map(([k, lbl]) => {
        const st = kopFieldStyles[k] || defaultKopFieldStyles()[k];
        const fOpts = KOP_FONT_OPTIONS.map(([v, n]) => `<option value="${v.replace(/"/g, '&quot;')}" ${st.font === v ? 'selected' : ''}>${n}</option>`).join('');
        const sOpts = KOP_SIZE_OPTIONS.map(sz => `<option value="${sz}" ${String(st.size) === sz ? 'selected' : ''}>${sz} pt</option>`).join('');
        const lOpts = KOP_SPACE_OPTIONS.map(sp => `<option value="${sp}" ${String(st.spacing) === sp ? 'selected' : ''}>${sp}</option>`).join('');
        return `<div class="space-y-1 border-b border-slate-100 pb-1.5 last:border-b-0 last:pb-0">
          <div class="text-[9.5px] font-bold text-slate-600">${lbl}</div>
          <div class="grid grid-cols-3 gap-1">
            <select onchange="setKopFieldStyle('${k}','font',this.value)" class="rounded border border-[#d6d3c4] bg-[#f8f7f2] px-1.5 py-1 text-[10px]">${fOpts}</select>
            <select onchange="setKopFieldStyle('${k}','size',this.value)" class="rounded border border-[#d6d3c4] bg-[#f8f7f2] px-1.5 py-1 text-[10px]">${sOpts}</select>
            <select onchange="setKopFieldStyle('${k}','spacing',this.value)" class="rounded border border-[#d6d3c4] bg-[#f8f7f2] px-1.5 py-1 text-[10px]">${lOpts}</select>
          </div>
        </div>`;
      }).join('');
      ['kopFieldStylesLegal', 'kopFieldStylesGeneral'].forEach(id => {
        const el = document.getElementById(id);
        if (el) el.innerHTML = htmlStr;
      });
    }

    function setKopFieldStyle(field, prop, val) {
      if (!kopFieldStyles[field]) kopFieldStyles[field] = defaultKopFieldStyles()[field];
      kopFieldStyles[field][prop] = val;
      renderKopStyleControls();
      saveKopStandbyIfOn();
      generateLegalDoc(true);
    }

    function saveKopStandbyIfOn() {
      const sbEl = document.getElementById('kopStandby');
      if (!sbEl || !sbEl.checked) return;
      const base = {
        standby: true,
        useKopSurat: document.getElementById('useKopSurat').checked,
        kopName: document.getElementById('kopName').value,
        kopTagline: document.getElementById('kopTagline').value,
        kopAddr: document.getElementById('kopAddr').value,
        kopContact: document.getElementById('kopContact').value,
        kopAlignMode: kopAlignMode || 'left',
        kopFieldStyles
      };
      try {
        localStorage.setItem(KOP_STANDBY_KEY, JSON.stringify({
          ...base,
          kopLogoDataUrl: kopLogoDataUrl || '',
          kopLogoRightDataUrl: kopLogoRightDataUrl || ''
        }));
      } catch (e) {
        try {
          localStorage.setItem(KOP_STANDBY_KEY, JSON.stringify({ ...base, kopLogoDataUrl: '', kopLogoRightDataUrl: '' }));
        } catch (_) {}
      }
    }

    function updateKopStandbyBadge(on) {
      const b = document.getElementById('kopStandbyBadge');
      if (b) b.classList.toggle('hidden', !on);
      const gb = document.getElementById('genKopStandbyBadge');
      if (gb) gb.classList.toggle('hidden', !on);
    }

    function toggleKopStandby() {
      const on = document.getElementById('kopStandby').checked;
      updateKopStandbyBadge(on);
      if (on) {
        saveKopStandbyIfOn();
        showToast('Kop Surat diatur Standby — selalu terisi otomatis.', 'info');
      } else {
        try { localStorage.removeItem(KOP_STANDBY_KEY); } catch (_) {}
        showToast('Standby Kop Surat dimatikan.', 'info');
      }
    }

    function loadKopStandby() {
      try {
        const raw = localStorage.getItem(KOP_STANDBY_KEY);
        if (!raw) { renderKopStyleControls(); updateKopLogoUi(); return; }
        const d = JSON.parse(raw);
        if (!d || !d.standby) { renderKopStyleControls(); updateKopLogoUi(); return; }
        document.getElementById('kopStandby').checked = true;
        updateKopStandbyBadge(true);
        document.getElementById('useKopSurat').checked = d.useKopSurat !== false;
        document.getElementById('kopSuratFields').classList.toggle('hidden', d.useKopSurat === false);
        if (typeof d.kopName === 'string') document.getElementById('kopName').value = d.kopName;
        if (typeof d.kopTagline === 'string') document.getElementById('kopTagline').value = d.kopTagline;
        if (typeof d.kopAddr === 'string') document.getElementById('kopAddr').value = d.kopAddr;
        if (typeof d.kopContact === 'string') document.getElementById('kopContact').value = d.kopContact;
        if (d.kopLogoDataUrl) kopLogoDataUrl = d.kopLogoDataUrl;
        if (d.kopLogoRightDataUrl) kopLogoRightDataUrl = d.kopLogoRightDataUrl;
        if (d.kopFieldStyles) kopFieldStyles = Object.assign(defaultKopFieldStyles(), d.kopFieldStyles);
        if (d.kopAlignMode) {
          kopAlignMode = d.kopAlignMode;
          document.querySelectorAll('.kop-align-btn').forEach(btn => {
            const active = btn.dataset.kopAlign === kopAlignMode;
            btn.className = 'kop-align-btn px-2.5 py-1 rounded-lg text-[10px] font-bold border ' + (active ? 'bg-[#27351e] text-[#f6e27a] border-[#27351e]' : 'bg-white text-[#1c2419] border-[#c5cdb5]');
          });
        }
      } catch (_) {}
      renderKopStyleControls();
      updateKopLogoUi();
    }

    function toggleKopSurat() {
      const on = document.getElementById('useKopSurat').checked;
      document.getElementById('kopSuratFields').classList.toggle('hidden', !on);
      saveKopStandbyIfOn();
      generateLegalDoc(true);
    }

    function handleKopLogo(inputEl) {
      const f = inputEl.files && inputEl.files[0];
      if (!f) return;
      const reader = new FileReader();
      reader.onload = () => {
        kopLogoDataUrl = reader.result;
        updateKopLogoUi();
        saveKopStandbyIfOn();
        generateLegalDoc(true);
      };
      reader.readAsDataURL(f);
    }

    function handleKopLogoRight(inputEl) {
      const f = inputEl.files && inputEl.files[0];
      if (!f) return;
      const reader = new FileReader();
      reader.onload = () => {
        kopLogoRightDataUrl = reader.result;
        updateKopLogoUi();
        saveKopStandbyIfOn();
        generateLegalDoc(true);
      };
      reader.readAsDataURL(f);
    }

    function clearKopLogo(side) {
      if (side === 'right') kopLogoRightDataUrl = '';
      else kopLogoDataUrl = '';
      updateKopLogoUi();
      saveKopStandbyIfOn();
      generateLegalDoc(true);
    }

    let kopAlignMode = 'left';

    function setKopAlign(align) {
      kopAlignMode = align || 'left';
      document.querySelectorAll('.kop-align-btn').forEach(btn => {
        const active = btn.dataset.kopAlign === kopAlignMode;
        btn.className = 'kop-align-btn px-2.5 py-1 rounded-lg text-[10px] font-bold border ' + (active ? 'bg-[#27351e] text-[#f6e27a] border-[#27351e]' : 'bg-white text-[#1c2419] border-[#c5cdb5]');
      });
      saveKopStandbyIfOn();
      generateLegalDoc(true);
    }

    function buildKopTableHtml({ name, tag, addr, contact }) {
      const st = kopFieldStyles || defaultKopFieldStyles();
      const sName = st.name || { font: "'Times New Roman', Times, serif", size: '15', spacing: '1.2' };
      const sTag = st.tag || { font: "'Times New Roman', Times, serif", size: '12', spacing: '1.2' };
      const sAddr = st.addr || { font: "'Times New Roman', Times, serif", size: '10', spacing: '1.25' };
      const sContact = st.contact || { font: "'Times New Roman', Times, serif", size: '9.5', spacing: '1.2' };
      const logoLeft = kopLogoDataUrl ? `<td style="width:86px;padding:0 10px 0 0;text-align:left;vertical-align:middle;"><img src="${kopLogoDataUrl}" style="width:74px;height:74px;object-fit:contain;display:block;margin:0 auto 0 0;"></td>` : '';
      const logoRight = kopLogoRightDataUrl ? `<td style="width:86px;padding:0 0 0 10px;text-align:right;vertical-align:middle;"><img src="${kopLogoRightDataUrl}" style="width:74px;height:74px;object-fit:contain;display:block;margin:0 0 0 auto;"></td>` : '';
      return `
        <div class="kop-header-wrap" style="border-bottom:3px double #182214;padding-bottom:10px;margin-bottom:12px;">
          <table class="no-border kop-table" style="margin:0;width:100%;border-collapse:collapse;">
            <tr>
              ${logoLeft}
              <td style="text-align:${kopAlignMode};vertical-align:middle;">
                <div style="font-family:${sName.font};font-size:${sName.size}pt;line-height:${sName.spacing};font-weight:800;letter-spacing:0.04em;color:#182214;text-align:${kopAlignMode};">${escapeHtml(name.toUpperCase())}</div>
                ${tag ? `<div style="font-family:${sTag.font};font-size:${sTag.size}pt;line-height:${sTag.spacing};font-weight:600;color:#1e293b;text-align:${kopAlignMode};">${escapeHtml(tag)}</div>` : ''}
                ${addr ? `<div style="font-family:${sAddr.font};font-size:${sAddr.size}pt;line-height:${sAddr.spacing};color:#334155;text-align:${kopAlignMode};">${escapeHtml(addr)}</div>` : ''}
                ${contact ? `<div style="font-family:${sContact.font};font-size:${sContact.size}pt;line-height:${sContact.spacing};color:#475569;text-align:${kopAlignMode};">${escapeHtml(contact)}</div>` : ''}
              </td>
              ${logoRight}
            </tr>
          </table>
        </div>`;
    }

    function renderKopSuratHtml() {
      if (!document.getElementById('useKopSurat').checked) return '';
      const isBlank = document.getElementById('useBlangkoMode').checked;
      const name = document.getElementById('kopName').value.trim() || (isBlank ? '............................................................' : 'KANTOR HUKUM / ADVOKAT & KONSULTAN HUKUM');
      const tag = document.getElementById('kopTagline').value.trim() || (isBlank ? 'Advokat · Mediator · Konsultan Hukum' : 'Advokat & Konsultan Hukum');
      const addr = document.getElementById('kopAddr').value.trim() || (isBlank ? 'Alamat Kantor: ................................................................' : '');
      const contact = document.getElementById('kopContact').value.trim() || (isBlank ? 'Telp: ....................  |  Email: ....................' : '');
      return buildKopTableHtml({ name, tag, addr, contact });
    }

    const SKK_CASE_FIELDS = {
      perdata: {
        title: '📌 Rincian Khusus SKK Perdata (SEMA No. 6/1994)',
        fields: [
          { k:'posisi', label:'Kedudukan Pemberi Kuasa', ph:'Penggugat / Tergugat' },
          { k:'jenis_pdt', label:'Jenis Perkara Perdata', ph:'mis. Perbuatan Melawan Hukum / Wanprestasi / Tanah' },
          { k:'lawan', label:'Nama Pihak Lawan', ph:'mis. PT Karya Mandiri Sentosa' },
          { k:'no_perk', label:'Nomor Perkara (jika sudah terdaftar)', ph:'mis. 123/Pdt.G/2026/PN.Jkt.Sel' },
          { k:'objek', label:'Pokok / Objek Sengketa Singkat', ph:'mis. pembelian 1 unit ruko / tanah SHM No. ...', full:true }
        ]
      },
      pidana: {
        title: '📌 Rincian Khusus SKK Pidana & Praperadilan (KUHAP)',
        fields: [
          { k:'posisi', label:'Status Pemberi Kuasa', ph:'Tersangka / Terdakwa / Pemohon Praperadilan / Korban' },
          { k:'no_lp', label:'Nomor LP / Berkas / Perkara', ph:'mis. LP/B/123/XII/2026/SPKT' },
          { k:'pasal', label:'Pasal yang Disangkakan / Didakwakan', ph:'mis. Pasal 378 jo. 372 KUHP' },
          { k:'instansi', label:'Instansi Penyidik / Kejaksaan / PN', ph:'mis. Polda Metro Jaya / PN Jakarta Selatan' }
        ]
      },
      phi: {
        title: '📌 Rincian Khusus SKK Hubungan Industrial / PHI (UU 2/2004)',
        fields: [
          { k:'posisi', label:'Kedudukan Pemberi Kuasa', ph:'Pekerja / Perusahaan' },
          { k:'lawan', label:'Nama Pihak Lawan', ph:'mis. PT Maju Logistik Indonesia' },
          { k:'jenis_phi', label:'Jenis Perselisihan', type:'select', options: [
            'Perselisihan Pemutusan Hubungan Kerja (PHK) & Hak Normatif (UP, UPMK, UPH)',
            'Perselisihan Hak (Upah / Lembur / THR / Tunjangan / Cuti)',
            'Perselisihan PHK, Hak Normatif, & Upah Proses',
            'Perselisihan Kepentingan',
            'Perselisihan Antar Serikat Pekerja / Serikat Buruh'
          ]},
          { k:'tahap', label:'Tahapan Kuasa', type:'select', options: [
            'Bipartit, Mediasi Disnaker, Pengadilan HI, hingga Kasasi/Eksekusi',
            'Bipartit, Mediasi Disnaker, dan Pengadilan Hubungan Industrial (PHI)',
            'Hanya Perundingan Bipartit & Mediasi/Konsiliasi Disnaker',
            'Hanya Tingkat Pengadilan Hubungan Industrial (PHI) hingga Kasasi',
            'Hanya Tingkat Perundingan Bipartit & Perjanjian Bersama (PB)'
          ]}
        ]
      },
      pa: {
        title: '📌 Rincian Khusus SKK Pengadilan Agama',
        fields: [
          { k:'posisi', label:'Kedudukan Pemberi Kuasa', ph:'Penggugat / Pemohon / Tergugat' },
          { k:'jenis_pa', label:'Jenis Perkara Agama', ph:'Cerai Gugat / Cerai Talak / Waris / Harta Bersama' },
          { k:'lawan', label:'Nama Pihak Lawan', ph:'mis. Nama Pasangan / Ahli Waris Lain' },
          { k:'no_perk', label:'Nomor Perkara (opsional)', ph:'mis. 456/Pdt.G/2026/PA.JS' }
        ]
      },
      ptun: {
        title: '📌 Rincian Khusus SKK PTUN (UU 51/2009)',
        fields: [
          { k:'posisi', label:'Kedudukan Pemberi Kuasa', ph:'Penggugat / Tergugat Intervensi' },
          { k:'pejabat', label:'Pejabat / Instansi TUN Tergugat', ph:'mis. Kepala Kantor Pertanahan / Bupati / Menteri' },
          { k:'no_ktun', label:'Nomor & Tanggal KTUN', ph:'mis. SK No. 123/2026 tgl 10 Mei 2026' },
          { k:'objek', label:'Ringkasan Objek KTUN', ph:'mis. pembatalan SHM / pencabutan izin usaha', full:true }
        ]
      },
      nonlit: {
        title: '📌 Rincian Khusus SKK Non-Litigasi (Somasi / Negosiasi)',
        fields: [
          { k:'tujuan', label:'Tujuan Pemberian Kuasa', ph:'mis. Penerbitan Somasi / Negosiasi / Addendum' },
          { k:'lawan', label:'Nama Pihak Terkait', ph:'mis. PT Mitra Utama / Sdr. ...' },
          { k:'dasar', label:'Dasar Perjanjian / Urusan', ph:'mis. Perjanjian Pinjaman tgl 10 Jan 2026' },
          { k:'nominal', label:'Nilai / Kewajiban (opsional)', ph:'mis. Rp 120.000.000' }
        ]
      }
    };

    function skkF(k, fallback = '') {
      const el = document.getElementById('skkf_' + k);
      return (el && el.value.trim()) ? el.value.trim() : fallback;
    }

    function renderSkkDynamicFields(variantKey) {
      const cfg = SKK_CASE_FIELDS[variantKey] || SKK_CASE_FIELDS.perdata;
      const tEl = document.getElementById('skkDynTitle');
      const box = document.getElementById('skkDynamicFields');
      if (tEl) tEl.textContent = cfg.title;
      if (!box) return;
      box.innerHTML = cfg.fields.map(f => {
        if (f.type === 'select') {
          return `<div class="${f.full ? 'sm:col-span-2' : ''}">
            <label for="skkf_${f.k}" class="block text-[10px] font-bold text-[#27351e] mb-0.5">${escapeHtml(f.label)}</label>
            <select id="skkf_${f.k}" onchange="generateLegalDoc(true)" class="w-full rounded-lg border border-[#c5cdb5] bg-white px-2.5 py-1.5 text-[11px] font-medium text-[#1c2419]">
              ${f.options.map(opt => `<option value="${escapeHtml(opt)}">${escapeHtml(opt)}</option>`).join('')}
            </select>
          </div>`;
        }
        return `<div class="${f.full ? 'sm:col-span-2' : ''}">
          <label for="skkf_${f.k}" class="block text-[10px] font-bold text-[#27351e] mb-0.5">${escapeHtml(f.label)}</label>
          <input id="skkf_${f.k}" type="text" oninput="generateLegalDoc(true)" placeholder="${escapeHtml(f.ph)}" class="w-full rounded-lg border border-[#c5cdb5] bg-white px-2.5 py-1.5 text-[11px]">
        </div>`;
      }).join('');
    }

    function skkCourtText(d) {
      if (d && d.court && d.court.trim()) return d.court.trim();
      const blangko = document.getElementById('useBlangkoMode');
      return (blangko && blangko.checked) ? '........................................' : '[Pengadilan / Instansi Tujuan]';
    }

    const SKK_VARIANTS = {
      perdata: {
        title: 'SURAT KUASA KHUSUS',
        subtitle: 'PERKARA PERDATA (SEMA No. 6 Tahun 1994 jo. Pasal 123 HIR / 147 RBG)',
        courtDefault: 'Pengadilan Negeri Jakarta Selatan',
        scope: (d) => `Untuk bertindak secara sendiri-sendiri maupun bersama-sama mewakili dan membela kepentingan hukum Pemberi Kuasa sebagai ${skkF('posisi', 'PENGGUGAT / TERGUGAT')} dalam perkara perdata mengenai ${skkF('jenis_pdt', d.subject || 'Perbuatan Melawan Hukum (PMH) / Wanprestasi')}${skkF('objek') ? ` terkait ${skkF('objek')}` : ''}${skkF('no_perk') ? ` (Nomor Perkara: ${skkF('no_perk')})` : ''} melawan ${skkF('lawan', d.p2.name || 'Pihak Lawan')} di ${skkCourtText(d)}.`,
        powers: (d) => [
          `Menghadap dan menghadiri seluruh persidangan di ${skkCourtText(d)}, termasuk tahapan Mediasi (PERMA No. 1 Tahun 2016), pembacaan gugatan, jawaban, replik, duplik, pembuktian, kesimpulan, serta pembacaan putusan;`,
          `Membuat, mengajukan, menerima, dan menandatangani gugatan/jawaban, permohonan sita jaminan (conservatoir beslag), permohonan putusan serta merta (uitvoerbaar bij voorraad), daftar alat bukti, serta surat-surat lainnya yang relevan;`,
          `Mengajukan dan/atau menolak saksi-saksi, ahli, serta alat bukti surat, termasuk membaca berkas perkara (inzage) dan memohon salinan putusan resmi;`,
          `Menghadap instansi pemerintah, pejabat pertanahan (BPN/ATR), kepolisian, kejaksaan, notaris/PPAT, serta pihak ketiga terkait guna kelancaran pembuktian dan penyelesaian perkara;`,
          `Mengadakan perundingan damai/perdamaian (dading) dengan persetujuan tertulis Pemberi Kuasa, serta mengajukan permohonan pelaksanaan putusan (eksekusi).`
        ],
        basis: 'Pasal 123 ayat (1) HIR / Pasal 147 ayat (1) RBG, Pasal 1795 & 1812 KUHPerdata, SEMA No. 6 Tahun 1994, UU No. 18 Tahun 2003 (Advokat), UU No. 10 Tahun 2020 (Bea Meterai Rp10.000).'
      },
      pidana: {
        title: 'SURAT KUASA KHUSUS',
        subtitle: 'PERKARA PIDANA & PRAPERADILAN (Master Drive: 1. SURAT KUASA HUKUM.docx)',
        courtDefault: 'Pengadilan Negeri Jakarta Selatan',
        scope: (d) => `Untuk bertindak secara sendiri-sendiri maupun bersama-sama mendampingi, mewakili, dan membela hak serta kepentingan hukum Pemberi Kuasa selaku ${skkF('posisi', 'Tersangka / Terdakwa / Pemohon Praperadilan')} sehubungan dengan dugaan tindak pidana berdasarkan ${skkF('pasal', 'pasal yang disangkakan/didakwakan')}${skkF('no_lp') ? ` (${skkF('no_lp')})` : ''} pada ${skkF('instansi', skkCourtText(d) + ' serta Kepolisian dan Kejaksaan')}.`,
        powers: (d) => [
          `Menghadap dan menghadiri pemeriksaan pada tingkat Penyelidikan/Penyidikan di Kepolisian RI, Penuntutan di Kejaksaan RI, sidang Praperadilan, serta seluruh sidang pemeriksaan perkara pidana di ${skkCourtText(d)};`,
          `Mengajukan permohonan penangguhan/pengalihan penahanan, pembelaan (pledoi), eksepsi/nota keberatan, duplik, serta permohonan rehabilitasi dan pemulihan nama baik Pemberi Kuasa;`,
          `Membuat, menerima, mengajukan, dan menandatangani surat-surat, permohonan, akta-akta, berita acara, mengajukan saksi/ahli yang meringankan (a de charge) atau menolak saksi yang memberatkan;`,
          `Membaca dan meminta salinan Berita Acara Pemeriksaan (BAP), berkas perkara, surat dakwaan, tuntutan, serta salinan putusan pengadilan sesuai hak yang dijamin KUHAP;`,
          `Mengambil segala tindakan hukum lainnya yang dibenarkan oleh peraturan perundang-undangan demi kepentingan hukum Pemberi Kuasa.`
        ],
        basis: 'Pasal 54–56 & Pasal 69–74 KUHAP, UU No. 18 Tahun 2003 tentang Advokat, SEMA No. 6 Tahun 1994, UU No. 10 Tahun 2020 (Bea Meterai Rp10.000).'
      },
      phi: {
        title: 'SURAT KUASA KHUSUS',
        subtitle: 'PERSELISIHAN HUBUNGAN INDUSTRIAL / PHI (UU No. 2 Tahun 2004)',
        courtDefault: '',
        scope: (d) => {
          const tahap = skkF('tahap', 'Bipartit, Mediasi Disnaker, Pengadilan HI, hingga Kasasi/Eksekusi');
          const cTxt = skkCourtText(d);
          const lokasi = (tahap.includes('Pengadilan Hubungan Industrial') || tahap.includes('Pengadilan HI')) ? ` pada ${cTxt}` : '';
          return `Untuk bertindak secara sendiri-sendiri maupun bersama-sama mewakili dan membela kepentingan hukum Pemberi Kuasa selaku ${skkF('posisi', 'PEKERJA / PERUSAHAAN')} dalam penyelesaian Perselisihan Hubungan Industrial mengenai ${skkF('jenis_phi', 'Hak / PHK / Kepentingan')} terhadap ${skkF('lawan', d.p2.name || 'Pihak Lawan')} khusus pada tahapan ${tahap}${lokasi}.`;
        },
        powers: (d) => {
          const tahap = skkF('tahap', 'Bipartit, Mediasi Disnaker, Pengadilan HI, hingga Kasasi/Eksekusi');
          const cTxt = skkCourtText(d);
          const hakNormatif = `Melakukan perhitungan, negosiasi, dan penagihan hak-hak normatif pekerja meliputi Uang Pesangon (UP), Uang Penghargaan Masa Kerja (UPMK), dan Uang Penggantian Hak (UPH) sesuai PP No. 35/2021 jo. Putusan MK No. 168/PUU-XXI/2023;`;

          if (tahap === 'Hanya Tingkat Perundingan Bipartit & Perjanjian Bersama (PB)') {
            return [
              `Menghadiri dan mewakili Pemberi Kuasa khusus dalam perundingan Bipartit bersama pihak lawan/perusahaan/pekerja;`,
              `Membuat, mengajukan, membahas, dan menandatangani surat permohonan perundingan Bipartit, Risalah Perundingan Bipartit, serta Perjanjian Bersama (PB);`,
              hakNormatif,
              `Melakukan korespondensi dan pendaftaran Perjanjian Bersama (PB) pada instansi yang berwenang apabila telah tercapai kesepakatan.`
            ];
          }
          if (tahap === 'Hanya Perundingan Bipartit & Mediasi/Konsiliasi Disnaker') {
            return [
              `Menghadiri dan mewakili Pemberi Kuasa dalam perundingan Bipartit serta tahapan Mediasi/Konsiliasi di Dinas Ketenagakerjaan (Disnaker);`,
              `Membuat, mengajukan, dan menandatangani surat permohonan perundingan, pencatatan perselisihan pada Disnaker, Risalah Perundingan, tanggapan/alat bukti mediasi, serta Perjanjian Bersama (PB);`,
              hakNormatif,
              `Menghadap mediator/pejabat Dinas Ketenagakerjaan maupun BPJS Ketenagakerjaan terkait penyelesaian administrasi dan pendaftaran Perjanjian Bersama (PB).`
            ];
          }
          if (tahap === 'Hanya Tingkat Pengadilan Hubungan Industrial (PHI) hingga Kasasi') {
            return [
              `Menghadap dan menghadiri seluruh persidangan perkara Hubungan Industrial di ${cTxt} hingga tingkat Kasasi pada Mahkamah Agung RI;`,
              `Membuat, mengajukan, menerima, dan menandatangani Gugatan/Jawaban PHI, Replik, Duplik, daftar alat bukti, saksi/ahli, Kesimpulan, serta Memori/Kontra Memori Kasasi;`,
              hakNormatif,
              `Membaca berkas perkara (inzage) serta mengambil salinan resmi putusan pengadilan di Kepaniteraan.`
            ];
          }
          if (tahap === 'Bipartit, Mediasi Disnaker, dan Pengadilan Hubungan Industrial (PHI)') {
            return [
              `Menghadiri dan mewakili Pemberi Kuasa dalam perundingan Bipartit, Mediasi/Konsiliasi di Dinas Ketenagakerjaan (Disnaker), serta seluruh persidangan di ${cTxt};`,
              `Membuat, mengajukan, dan menandatangani surat permohonan perundingan, Risalah Perundingan, Perjanjian Bersama (PB), Gugatan/Jawaban PHI, Replik, Duplik, alat bukti, serta Kesimpulan;`,
              hakNormatif,
              `Menghadap pejabat instansi ketenagakerjaan, BPJS Ketenagakerjaan, serta Kepaniteraan ${cTxt} guna pengambilan salinan putusan atau pendaftaran Perjanjian Bersama (PB).`
            ];
          }
          return [
            `Menghadiri dan mewakili Pemberi Kuasa dalam perundingan Bipartit, Mediasi/Konsiliasi di Dinas Ketenagakerjaan (Disnaker), serta seluruh persidangan di ${cTxt} hingga tingkat Kasasi;`,
            `Membuat, mengajukan, dan menandatangani surat permohonan perundingan, Risalah Perundingan, Perjanjian Bersama (PB), Gugatan/Jawaban PHI, Replik, Duplik, alat bukti, Kesimpulan, serta Memori/Kontra Memori Kasasi;`,
            hakNormatif,
            `Menghadap pejabat instansi ketenagakerjaan, BPJS Ketenagakerjaan, maupun ${cTxt} guna pelaksanaan eksekusi putusan atau pendaftaran Perjanjian Bersama (PB).`
          ];
        },
        basis: 'UU No. 2 Tahun 2004 tentang PPHI, UU No. 6 Tahun 2023 jo. Putusan MK No. 168/PUU-XXI/2023, PP No. 35 Tahun 2021, SEMA No. 6 Tahun 1994.'
      },
      pa: {
        title: 'SURAT KUASA KHUSUS',
        subtitle: 'PERKARA PERADILAN AGAMA (Cerai Gugat/Talak, Waris, Harta Bersama)',
        courtDefault: 'Pengadilan Agama Jakarta Selatan',
        scope: (d) => `Untuk bertindak secara sendiri-sendiri maupun bersama-sama mewakili Pemberi Kuasa selaku ${skkF('posisi', 'PENGGUGAT / PEMOHON / TERGUGAT')} dalam perkara ${skkF('jenis_pa', d.subject || 'Cerai Gugat / Waris / Harta Bersama')}${skkF('no_perk') ? ` (Nomor Perkara: ${skkF('no_perk')})` : ''} melawan ${skkF('lawan', d.p2.name || 'Pihak Lawan')} di ${skkCourtText(d)}.`,
        powers: (d) => [
          `Menghadap dan menghadiri seluruh persidangan di ${skkCourtText(d)}, termasuk sidang Mediasi sesuai PERMA No. 1 Tahun 2016;`,
          `Membuat, menandatangani, dan mengajukan surat gugatan/permohonan, jawaban, replik, duplik, pembuktian, saksi-saksi, serta kesimpulan;`,
          `Mengajukan permohonan sita marital/harta bersama bila diperlukan, serta mengambil salinan penetapan, putusan, dan Akta Cerai di Kepaniteraan;`,
          `Menghadap KUA, Disdukcapil, dan instansi terkait lainnya guna kepentingan administrasi hukum Pemberi Kuasa.`
        ],
        basis: 'UU No. 7 Tahun 1989 jo. UU No. 50 Tahun 2009 tentang Peradilan Agama, KHI, SEMA No. 6 Tahun 1994, UU No. 10 Tahun 2020 (Bea Meterai Rp10.000).'
      },
      ptun: {
        title: 'SURAT KUASA KHUSUS',
        subtitle: 'PERKARA TATA USAHA NEGARA (PTUN — UU No. 51 Tahun 2009)',
        courtDefault: 'Pengadilan Tata Usaha Negara Jakarta',
        scope: (d) => `Untuk bertindak secara sendiri-sendiri maupun bersama-sama mewakili Pemberi Kuasa selaku ${skkF('posisi', 'Penggugat / Tergugat Intervensi')} dalam sengketa Tata Usaha Negara terkait Keputusan Tata Usaha Negara (KTUN) ${skkF('no_ktun', 'sebagaimana terlampir')}${skkF('objek') ? ` mengenai ${skkF('objek')}` : ''} yang diterbitkan oleh ${skkF('pejabat', d.p2.name || 'Pejabat TUN')} di ${skkCourtText(d)}.`,
        powers: (d) => [
          `Mengajukan upaya administratif (keberatan dan/atau banding administratif) kepada pejabat/atasan pejabat yang berwenang sesuai UU Administrasi Pemerintahan;`,
          `Menghadiri Pemeriksaan Persiapan, seluruh persidangan, pembuktian, dan pembacaan putusan di ${skkCourtText(d)};`,
          `Membuat dan menandatangani gugatan, replik, kesimpulan, permohonan penundaan pelaksanaan KTUN (schorsing), serta mengajukan dan memeriksa saksi/ahli dan alat bukti surat;`,
          `Memohon salinan putusan resmi serta mengupayakan pelaksanaan putusan TUN yang telah berkekuatan hukum tetap.`
        ],
        basis: 'UU No. 5 Tahun 1986 jo. UU No. 51 Tahun 2009 tentang PTUN, UU No. 30 Tahun 2014 tentang Administrasi Pemerintahan, SEMA No. 6 Tahun 1994.'
      },
      nonlit: {
        title: 'SURAT KUASA KHUSUS',
        subtitle: 'NON-LITIGASI (Somasi, Negosiasi & Pelaksanaan Perjanjian)',
        courtDefault: 'Instansi Terkait & Domisili Hukum Para Pihak',
        scope: (d) => `Untuk bertindak secara sendiri-sendiri maupun bersama-sama mewakili dan memberikan bantuan hukum kepada Pemberi Kuasa di luar pengadilan (non-litigasi) untuk ${skkF('tujuan', d.subject || 'penerbitan Somasi, negosiasi, dan penyelesaian kewajiban perjanjian')} terkait ${skkF('dasar', 'hubungan hukum Para Pihak')}${skkF('nominal') ? ` sebesar ${skkF('nominal')}` : ''} dengan ${skkF('lawan', d.p2.name || 'Pihak Lawan')}.`,
        powers: (d) => [
          `Melakukan pembahasan, negosiasi, musyawarah, serta menyampaikan dan/atau menerima informasi, data, dan korespondensi resmi terkait penyelesaian urusan tersebut;`,
          `Menyusun, menandatangani, dan mengirimkan Surat Teguran Hukum (Somasi I, II, dan III) maupun surat tanggapan hukum resmi kepada pihak terkait;`,
          `Meninjau, mengoreksi, dan menyiapkan draf Perjanjian Perdamaian, Akta Kesepakatan, maupun Addendum sesuai instruksi Pemberi Kuasa;`,
          `Menghadap instansi pemerintah, perbankan, lembaga pembiayaan, maupun pihak swasta terkait guna kelancaran penyelesaian hak dan kewajiban Pemberi Kuasa.`
        ],
        basis: 'Pasal 1792–1795 & Pasal 1812 KUHPerdata, UU No. 18 Tahun 2003 tentang Advokat, UU No. 10 Tahun 2020 (Bea Meterai Rp10.000).'
      }
    };

    function applySkkVariant(variantKey, silent = false) {
      const v = SKK_VARIANTS[variantKey] || SKK_VARIANTS.perdata;
      const courtEl = document.getElementById('legCourt');
      if (courtEl && !silent) courtEl.value = '';
      const skkCourtEl = document.getElementById('skkCourtInput');
      if (skkCourtEl && !silent) skkCourtEl.value = '';
      const extraEl = document.getElementById('legExtra');
      if (extraEl) extraEl.value = 'Dasar Hukum Otomatis: ' + v.basis;
      const skkSel = document.getElementById('skkVariant');
      if (skkSel) skkSel.value = variantKey;
      renderSkkDynamicFields(variantKey);
      generateLegalDoc(true);
      if (!silent) showToast(`Template SKK beralih ke: ${v.subtitle}`);
    }

    let isSkkFocusMode = false;
    let skkGrantors = [];
    let skkAdvocates = [];

    function toRomanMonth(m1to12) {
      return ['I','II','III','IV','V','VI','VII','VIII','IX','X','XI','XII'][(m1to12 - 1) % 12] || 'XII';
    }

    function autoGenerateSkkNumber() {
      const now = new Date();
      const roman = toRomanMonth(now.getMonth() + 1);
      const yr = now.getFullYear();
      const num = `001/SKK/ADV/${roman}/${yr}`;
      const skkIn = document.getElementById('skkNumberInput');
      if (skkIn) skkIn.value = num;
      generateLegalDoc(true);
    }

    function syncSkkNumber(val) {
      generateLegalDoc(true);
    }

    function initSkkMultiDefaults() {
      if (!skkGrantors.length) {
        skkGrantors = [{
          name: (document.getElementById('p1Name') && document.getElementById('p1Name').value.trim()) || '',
          ttl: (document.getElementById('p1Birth') && document.getElementById('p1Birth').value.trim()) || '',
          gender: '',
          religion: (document.getElementById('p1Religion') && document.getElementById('p1Religion').value.trim()) || '',
          job: (document.getElementById('p1Job') && document.getElementById('p1Job').value.trim()) || '',
          nat: 'Indonesia',
          addr: (document.getElementById('p1Address') && document.getElementById('p1Address').value.trim()) || ''
        }];
      }
      if (!skkAdvocates.length) {
        skkAdvocates = [{
          name: (document.getElementById('cName') && document.getElementById('cName').value.trim()) || '',
          kta: (document.getElementById('cKta') && document.getElementById('cKta').value.trim()) || ''
        }];
      }
      const fn = document.getElementById('skkFirmName');
      const fa = document.getElementById('skkFirmAddr');
      if (fn && !fn.value.trim() && document.getElementById('cFirm') && document.getElementById('cFirm').value.trim()) fn.value = document.getElementById('cFirm').value.trim();
      if (fa && !fa.value.trim() && document.getElementById('cAddress') && document.getElementById('cAddress').value.trim()) fa.value = document.getElementById('cAddress').value.trim();
      const skkNumEl = document.getElementById('skkNumberInput');
      const legNumEl = document.getElementById('legNumber');
      if (skkNumEl && !skkNumEl.value.trim()) {
        if (legNumEl && legNumEl.value.trim() && !legNumEl.value.includes('0075')) {
          skkNumEl.value = legNumEl.value.trim();
        } else {
          const now = new Date();
          const gen = `001/SKK/ADV/${toRomanMonth(now.getMonth() + 1)}/${now.getFullYear()}`;
          skkNumEl.value = gen;
        }
      }
      renderSkkGrantors();
      renderSkkAdvocates();
    }

    function addSkkGrantor() {
      skkGrantors.push({ name:'', ttl:'', gender:'Laki-laki', religion:'Islam', job:'', nat:'Indonesia', addr:'' });
      renderSkkGrantors();
      generateLegalDoc(true);
    }

    function removeSkkGrantor(idx) {
      if (skkGrantors.length <= 1) { showToast('Minimal harus ada 1 Pemberi Kuasa.', 'info'); return; }
      skkGrantors.splice(idx, 1);
      renderSkkGrantors();
      generateLegalDoc(true);
    }

    function updateSkkGrantor(idx, field, val) {
      if (!skkGrantors[idx]) return;
      skkGrantors[idx][field] = val;
      generateLegalDoc(true);
    }

    function renderSkkGrantors() {
      const box = document.getElementById('skkGrantorsList');
      if (!box) return;
      box.innerHTML = skkGrantors.map((g, i) => `
        <div class="rounded-lg bg-[#f8f7f2] border border-[#d6d3c4] p-2 space-y-1.5">
          <div class="flex items-center justify-between">
            <span class="text-[10px] font-extrabold text-[#27351e]">${i + 1}. Pemberi Kuasa ${i + 1}</span>
            ${skkGrantors.length > 1 ? `<button type="button" onclick="removeSkkGrantor(${i})" class="text-rose-600 text-[10px] font-bold hover:underline">Hapus</button>` : ''}
          </div>
          <div class="grid grid-cols-1 sm:grid-cols-2 gap-1.5">
            <input type="text" value="${escapeHtml(g.name)}" oninput="updateSkkGrantor(${i},'name',this.value)" placeholder="Nama Lengkap" class="rounded border border-[#d6d3c4] bg-white px-2 py-1 text-[11px]">
            <input type="text" value="${escapeHtml(g.ttl)}" oninput="updateSkkGrantor(${i},'ttl',this.value)" placeholder="Tempat / Tgl Lahir" class="rounded border border-[#d6d3c4] bg-white px-2 py-1 text-[11px]">
            <input type="text" value="${escapeHtml(g.gender)}" oninput="updateSkkGrantor(${i},'gender',this.value)" placeholder="Jenis Kelamin" class="rounded border border-[#d6d3c4] bg-white px-2 py-1 text-[11px]">
            <input type="text" value="${escapeHtml(g.religion)}" oninput="updateSkkGrantor(${i},'religion',this.value)" placeholder="Agama" class="rounded border border-[#d6d3c4] bg-white px-2 py-1 text-[11px]">
            <input type="text" value="${escapeHtml(g.job)}" oninput="updateSkkGrantor(${i},'job',this.value)" placeholder="Pekerjaan" class="rounded border border-[#d6d3c4] bg-white px-2 py-1 text-[11px]">
            <input type="text" value="${escapeHtml(g.nat)}" oninput="updateSkkGrantor(${i},'nat',this.value)" placeholder="Kewarganegaraan" class="rounded border border-[#d6d3c4] bg-white px-2 py-1 text-[11px]">
          </div>
          <input type="text" value="${escapeHtml(g.addr)}" oninput="updateSkkGrantor(${i},'addr',this.value)" placeholder="Alamat Lengkap" class="w-full rounded border border-[#d6d3c4] bg-white px-2 py-1 text-[11px]">
        </div>
      `).join('');
    }

    function addSkkAdvocate() {
      skkAdvocates.push({ name:'', kta:'' });
      renderSkkAdvocates();
      generateLegalDoc(true);
    }

    function removeSkkAdvocate(idx) {
      if (skkAdvocates.length <= 1) { showToast('Minimal harus ada 1 Penerima Kuasa / Advokat.', 'info'); return; }
      skkAdvocates.splice(idx, 1);
      renderSkkAdvocates();
      generateLegalDoc(true);
    }

    function updateSkkAdvocate(idx, field, val) {
      if (!skkAdvocates[idx]) return;
      skkAdvocates[idx][field] = val;
      generateLegalDoc(true);
    }

    function renderSkkAdvocates() {
      const box = document.getElementById('skkAdvocatesList');
      if (!box) return;
      box.innerHTML = skkAdvocates.map((a, i) => `
        <div class="flex items-center gap-1.5">
          <span class="text-[10px] font-bold text-amber-950 w-4 shrink-0">${i + 1}.</span>
          <input type="text" value="${escapeHtml(a.name)}" oninput="updateSkkAdvocate(${i},'name',this.value)" placeholder="Nama Advokat &amp; Gelar (S.H., M.H.)" class="flex-1 rounded border border-amber-200 bg-white px-2 py-1 text-[11px]">
          <input type="text" value="${escapeHtml(a.kta)}" oninput="updateSkkAdvocate(${i},'kta',this.value)" placeholder="NIA/KTA" class="w-28 rounded border border-amber-200 bg-white px-2 py-1 text-[11px]">
          ${skkAdvocates.length > 1 ? `<button type="button" onclick="removeSkkAdvocate(${i})" class="px-1.5 py-1 text-rose-600 text-[10px] font-bold">✕</button>` : ''}
        </div>
      `).join('');
    }



    function setSkkFocusMode(active) {
      isSkkFocusMode = !!active;
      const skkPanel = document.getElementById('skkSuitePanel');
      const matterCard = document.getElementById('legalCardMatter');
      const p2Box = document.getElementById('p2IdentityBox');
      const p1Title = document.getElementById('p1Title');
      const cTitle = document.getElementById('counselCardTitle');
      const useCounselEl = document.getElementById('useCounsel');
      const cFields = document.getElementById('counselFields');

      const idCard = document.getElementById('legalCardIdentity');
      const catTop = document.getElementById('legalCatTplTopGroup');
      const catBottom = document.getElementById('legalCatTplBottomGroup');
      const cityDateRow = document.getElementById('legCityDateRow');
      const cityDateNormalSlot = document.getElementById('legCityDateNormalSlot');
      const cityDateSkkSlot = document.getElementById('legCityDateSkkSlot');
      if (skkPanel) skkPanel.classList.toggle('hidden', !isSkkFocusMode);
      if (idCard) idCard.classList.toggle('hidden', isSkkFocusMode);
      if (matterCard) matterCard.classList.toggle('hidden', isSkkFocusMode);
      if (p2Box) p2Box.classList.toggle('hidden', isSkkFocusMode);
      if (catTop) catTop.classList.toggle('hidden', isSkkFocusMode);
      if (catBottom) catBottom.classList.toggle('hidden', isSkkFocusMode);
      if (cityDateNormalSlot) cityDateNormalSlot.classList.toggle('hidden', isSkkFocusMode);
      if (cityDateRow && cityDateSkkSlot && cityDateNormalSlot) {
        if (isSkkFocusMode) {
          cityDateSkkSlot.appendChild(cityDateRow);
          cityDateRow.className = 'grid grid-cols-2 gap-2 rounded-xl bg-white border border-[#c5cdb5] p-2.5';
        } else {
          cityDateNormalSlot.appendChild(cityDateRow);
          cityDateRow.className = 'grid grid-cols-2 gap-2';
        }
      }
      if (isSkkFocusMode) {
        ['legNumber', 'legCourt', 'legSubject', 'legValue'].forEach(id => {
          const el = document.getElementById(id);
          if (el) el.value = '';
        });
        initSkkMultiDefaults();
      }

      if (isSkkFocusMode) {
        if (p1Title) p1Title.textContent = 'PEMBERI KUASA (KLIEN)';
        if (cTitle) cTitle.textContent = 'PENERIMA KUASA (ADVOKAT / KUASA HUKUM)';
        if (useCounselEl) useCounselEl.checked = true;
        if (cFields) cFields.classList.remove('hidden');
      } else {
        const cat = LEGAL_LIBRARY[document.getElementById('legalCat').value];
        if (p1Title && cat) p1Title.textContent = `Pihak I (${cat.p1Role})`;
        if (cTitle) cTitle.textContent = 'Gunakan Kuasa Hukum / Advokat';
      }
      generateLegalDoc(true);
    }

    function openMasterQuick(type) {
      if (type === 'skk') {
        document.getElementById('legalCat').value = 'pn_pidana';
        onLegalCategoryChange(true);
        document.getElementById('legalTpl').value = 'sk_pidana';
        onLegalTemplateChange();
        document.getElementById('useKopSurat').checked = true;
        document.getElementById('kopSuratFields').classList.remove('hidden');
        ['legNumber', 'legCourt', 'legSubject', 'legValue'].forEach(id => {
          const el = document.getElementById(id);
          if (el) el.value = '';
        });
        const curV = document.getElementById('skkVariant') ? document.getElementById('skkVariant').value : 'perdata';
        setSkkFocusMode(true);
        applySkkVariant(curV, true);
        showToast('Master Surat Kuasa Khusus Profesional (6 Contoh + Sumber Resmi) aktif!');
      } else if (type === 'proses' || type === 'somasi') {
        setSkkFocusMode(false);
        if (type === 'somasi') {
          document.getElementById('legalCat').value = 'opinion_upaya';
          onLegalCategoryChange(true);
          document.getElementById('legalTpl').value = 'somasi';
        }
        onLegalTemplateChange();
        renderDynamicKeyPoints();
        generateLegalDoc(true);
        const catCard = document.getElementById('legalCardCategory');
        if (catCard) catCard.scrollIntoView({ behavior: 'smooth', block: 'start' });
        showToast('Mode Proses Perkara aktif — kolom menyesuaikan Kategori & Jenis Dokumen.');
      }
    }

    async function translateLegalWithAI() {
      const langSel = document.getElementById('legLang');
      const langVal = langSel.value;
      const langName = langSel.selectedOptions[0].text;
      if (langVal === 'id') {
        generateLegalDoc(true);
        showToast('Dokumen ditampilkan dalam Bahasa Indonesia asli.', 'info');
        return;
      }
      if (!getAiKey()) {
        openAiModal();
        showToast('Masukkan Gemini API Key gratis untuk terjemahan AI.', 'warn');
        return;
      }
      const note = document.getElementById('legalStatusNote');
      note.classList.remove('hidden');
      const currentText = document.getElementById('legalPrintArea').innerText;
      const prompt = `Anda adalah penerjemah hukum tersumpah (sworn legal translator). Terjemahkan SELURUH dokumen hukum berikut secara LENGKAP, AKURAT, dan RESMI ke dalam bahasa: ${langName}.
ATURAN WAJIB:
- Output HANYA HTML bersih (<h1>, <h2>, <h3>, <p>, <ol>, <ul>, <li>, <table>, <thead>, <tbody>, <tr>, <th>, <td>, <strong>, <em>, <u> tanpa markdown backtick).
- Jangan sisakan kalimat bahasa Indonesia (kecuali nama orang, instansi, nomor perkara, dan alamat).
- Pertahankan struktur tabel, daftar bernomor, nominal, tanggal, dan blok tanda tangan.

DOKUMEN:
${currentText.slice(0, 12000)}`;
      const r = await callGeminiWithDiscovery(prompt, note);
      if (r.ok) {
        document.getElementById('legalPrintArea').innerHTML = renderKopSuratHtml() + r.html;
        applyLegalTypography();
        document.getElementById('legStatWords').textContent = document.getElementById('legalPrintArea').innerText.trim().split(/\s+/).length;
        document.getElementById('legModeBadge').textContent = `Terjemahan ${langVal.toUpperCase()} ✓`;
        note.textContent = `✓ Berhasil diterjemahkan ke ${langName} oleh ${r.model}.`;
        showToast(`Diterjemahkan ke ${langName}!`);
      } else {
        note.textContent = `⚠ ${r.error}`;
        showToast('Gagal menerjemahkan — cek status di bawah tombol.', 'error');
      }
    }

    // Pure Native Vector PDF Generator (jsPDF) — 1:1 Precision Match with In-App Legal Preview
    function hasNonLatinScript(str) {
      return /[\u0600-\u06FF\u3040-\u30FF\u4E00-\u9FFF\uAC00-\uD7AF\u0E00-\u0E7F\u0400-\u04FF]/.test(str || '');
    }

    function normalizePdfText(str) {
      return String(str || '')
        .replace(/\u00A0/g, ' ')
        .replace(/[\u2018\u2019]/g, "'")
        .replace(/[\u201C\u201D]/g, '"')
        .replace(/[\u2013\u2014]/g, '-')
        .replace(/\u2022/g, '-')
        .replace(/\u2026/g, '...')
        .replace(/[\u2190-\u21FF\u2600-\u27BF\u{1F300}-\u{1FAFF}]/gu, '')
        .replace(/[ \t\r\n]+/g, ' ');
    }

    async function exportElementAsPdf(el, fileBaseName) {
      if (!el) return;
      const rawText = (el.innerText || el.textContent || '').trim();
      if (!rawText) {
        showToast('Belum ada isi dokumen untuk diekspor ke PDF.', 'error');
        return;
      }

      if (hasNonLatinScript(rawText)) {
        showToast('Teks non-Latin terdeteksi — membuka Cetak/Simpan PDF sistem agar semua huruf tampil sempurna.', 'info');
        const prevId = el.id;
        el.id = 'printAreaActive';
        setTimeout(() => { window.print(); el.id = prevId; }, 200);
        return;
      }

      const jsPDFCtor = (window.jspdf && window.jspdf.jsPDF) ? window.jspdf.jsPDF : (typeof window.jsPDF === 'function' ? window.jsPDF : null);
      if (!jsPDFCtor) {
        const prevId = el.id;
        el.id = 'printAreaActive';
        setTimeout(() => { window.print(); el.id = prevId; }, 150);
        return;
      }

      try {
        showToast(`Menyusun PDF presisi A4 (${fileBaseName}.pdf)...`, 'info');
        const doc = new jsPDFCtor({ orientation: 'portrait', unit: 'mm', format: 'a4' });
        const pageW = 210, pageH = 297;
        const mLeft = 22, mRight = 20, mTop = 18, mBottom = 22;
        const contentW = pageW - mLeft - mRight;
        let y = mTop;

        function ensureSpace(h) {
          if (y + h > pageH - mBottom) {
            doc.addPage();
            y = mTop;
          }
        }

        function getAlign(node) {
          if (!node || node.nodeType !== Node.ELEMENT_NODE) return 'left';
          const cls = typeof node.className === 'string' ? node.className : '';
          if (cls.includes('text-center')) return 'center';
          if (cls.includes('text-right')) return 'right';
          if (cls.includes('text-justify')) return 'justify';
          if (node.style && node.style.textAlign) return node.style.textAlign;
          try {
            const ta = window.getComputedStyle(node).textAlign;
            if (ta === 'start') return 'left';
            if (ta === 'end') return 'right';
            return ta || 'left';
          } catch (e) {
            return 'left';
          }
        }

        // Convert an element into array of visual lines, each line = array of styled word tokens [{text, bold, italic, underline}]
        function extractRichLines(rootNode) {
          const lines = [[]];
          function pushBreak() { lines.push([]); }
          function walkInline(n, st) {
            if (!n) return;
            if (n.nodeType === Node.TEXT_NODE) {
              const t = normalizePdfText(n.textContent);
              if (!t) return;
              const parts = t.split(' ');
              parts.forEach((word, idx) => {
                if (word.length > 0) {
                  lines[lines.length - 1].push({ text: word, bold: st.bold, italic: st.italic, underline: st.underline });
                }
                if (idx < parts.length - 1) {
                  const cur = lines[lines.length - 1];
                  if (cur.length > 0 && cur[cur.length - 1].text !== ' ') {
                    cur.push({ text: ' ', bold: st.bold, italic: st.italic, underline: st.underline });
                  }
                }
              });
              return;
            }
            if (n.nodeType !== Node.ELEMENT_NODE) return;
            const tag = n.tagName.toLowerCase();
            if (tag === 'br') { pushBreak(); return; }
            if (tag === 'script' || tag === 'style') return;
            const ns = {
              bold: st.bold || tag === 'strong' || tag === 'b' || (n.style && (n.style.fontWeight === 'bold' || parseInt(n.style.fontWeight, 10) >= 600)),
              italic: st.italic || tag === 'em' || tag === 'i',
              underline: st.underline || tag === 'u'
            };
            Array.from(n.childNodes).forEach(ch => walkInline(ch, ns));
          }
          Array.from(rootNode.childNodes).forEach(ch => walkInline(ch, { bold: false, italic: false, underline: false }));
          return lines;
        }

        function fontStyleOf(tok) {
          if (tok.bold && tok.italic) return 'bolditalic';
          if (tok.bold) return 'bold';
          if (tok.italic) return 'italic';
          return 'normal';
        }

        function measureTokens(tokens, fontSize) {
          doc.setFontSize(fontSize);
          let w = 0;
          for (const tok of tokens) {
            doc.setFont('times', fontStyleOf(tok));
            w += doc.getTextWidth(tok.text);
          }
          return w;
        }

        function wrapRichLine(tokens, maxW, fontSize) {
          // Trim leading/trailing spaces
          while (tokens.length && tokens[0].text === ' ') tokens.shift();
          while (tokens.length && tokens[tokens.length - 1].text === ' ') tokens.pop();
          if (!tokens.length) return [[]];

          // Group non-space tokens into atomic words to avoid breaking mid-word
          const words = [];
          let curWord = [];
          for (const tok of tokens) {
            if (tok.text === ' ') {
              if (curWord.length) { words.push(curWord); curWord = []; }
            } else {
              curWord.push(tok);
            }
          }
          if (curWord.length) words.push(curWord);

          doc.setFontSize(fontSize);
          doc.setFont('times', 'normal');
          const spaceW = doc.getTextWidth(' ');

          const wrapped = [];
          let lineWords = [];
          let lineW = 0;
          for (const wd of words) {
            const ww = measureTokens(wd, fontSize);
            if (lineWords.length > 0 && lineW + spaceW + ww > maxW) {
              wrapped.push(lineWords);
              lineWords = [wd];
              lineW = ww;
            } else {
              lineW += (lineWords.length > 0 ? spaceW : 0) + ww;
              lineWords.push(wd);
            }
          }
          if (lineWords.length) wrapped.push(lineWords);
          return wrapped;
        }

        function drawRichBlock(node, opts = {}) {
          const fontSize = opts.fontSize || 10.6;
          const lineH = opts.lineH || 5.0;
          const align = opts.align || getAlign(node);
          const indent = opts.indent || 0;
          const maxW = opts.maxW || (contentW - indent);
          const startX = mLeft + indent;
          const spaceAfter = opts.spaceAfter !== undefined ? opts.spaceAfter : 2.6;
          const baseBold = !!opts.baseBold;
          const baseItalic = !!opts.baseItalic;
          const baseUnderline = !!opts.baseUnderline;

          const rawLines = extractRichLines(node);
          doc.setTextColor(18, 22, 18);

          rawLines.forEach((rawLine) => {
            if (baseBold || baseItalic || baseUnderline) {
              rawLine = rawLine.map(t => ({
                text: t.text,
                bold: t.bold || baseBold,
                italic: t.italic || baseItalic,
                underline: t.underline || baseUnderline
              }));
            }
            const wrapped = wrapRichLine(rawLine, maxW, fontSize);
            wrapped.forEach((lineWords, wIdx) => {
              if (!lineWords.length) {
                y += lineH;
                return;
              }
              ensureSpace(lineH + 1);
              doc.setFontSize(fontSize);

              const wordWidths = lineWords.map(wd => measureTokens(wd, fontSize));
              const sumWordW = wordWidths.reduce((a, b) => a + b, 0);
              doc.setFont('times', 'normal');
              const baseSpaceW = doc.getTextWidth(' ');
              const totalLineW = sumWordW + baseSpaceW * Math.max(0, lineWords.length - 1);

              let x = startX;
              let gapW = baseSpaceW;
              const isLastWrapped = (wIdx === wrapped.length - 1);

              if (align === 'center') {
                x = startX + (maxW - totalLineW) / 2;
              } else if (align === 'right') {
                x = startX + maxW - totalLineW;
              } else if (align === 'justify' && !isLastWrapped && lineWords.length > 1) {
                gapW = (maxW - sumWordW) / (lineWords.length - 1);
              }

              lineWords.forEach((wd, wdIdx) => {
                wd.forEach(tok => {
                  const st = fontStyleOf(tok);
                  doc.setFont('times', st);
                  const tw = doc.getTextWidth(tok.text);
                  doc.text(tok.text, x, y);
                  if (tok.underline) {
                    doc.setLineWidth(0.25);
                    doc.setDrawColor(18, 22, 18);
                    doc.line(x, y + 0.65, x + tw, y + 0.65);
                  }
                  x += tw;
                });
                if (wdIdx < lineWords.length - 1) x += gapW;
              });
              y += lineH;
            });
          });
          y += spaceAfter;
        }

        function drawSimpleText(text, opts = {}) {
          const tmp = document.createElement('span');
          tmp.textContent = text;
          drawRichBlock(tmp, opts);
        }

        function drawTable(tbl) {
          const rows = Array.from(tbl.querySelectorAll('tr'));
          if (!rows.length) return;
          const tblCls = typeof tbl.className === 'string' ? tbl.className : '';
          // Special Kop Surat Table (logo on left + ALL text left-aligned beside logo!)
          if (tblCls.includes('kop-table')) {
            const imgs = Array.from(tbl.querySelectorAll('img'));
            const tds = Array.from(tbl.querySelectorAll('td'));
            const hasLeft = !!kopLogoDataUrl && imgs.length >= 1;
            const hasRight = !!kopLogoRightDataUrl && imgs.length >= (hasLeft ? 2 : 1);
            const leftSrc = hasLeft ? (imgs[0].getAttribute('src') || kopLogoDataUrl) : '';
            const rightSrc = hasRight ? (imgs[imgs.length - 1].getAttribute('src') || kopLogoRightDataUrl) : '';
            const logoSz = 20;
            const startY = y;
            if (leftSrc && leftSrc.startsWith('data:image/')) {
              try {
                const fmtL = leftSrc.includes('jpeg') || leftSrc.includes('jpg') ? 'JPEG' : 'PNG';
                doc.addImage(leftSrc, fmtL, mLeft, startY, logoSz, logoSz);
              } catch (e) {}
            }
            if (rightSrc && rightSrc.startsWith('data:image/')) {
              try {
                const fmtR = rightSrc.includes('jpeg') || rightSrc.includes('jpg') ? 'JPEG' : 'PNG';
                doc.addImage(rightSrc, fmtR, pageW - mRight - logoSz, startY, logoSz, logoSz);
              } catch (e) {}
            }
            const textX = mLeft + (leftSrc ? logoSz + 4 : 0);
            const textRight = pageW - mRight - (rightSrc ? logoSz + 4 : 0);
            const textW = Math.max(40, textRight - textX);
            const tdEl = tds.find(td => td.querySelectorAll('div').length > 0) || tds[0];
            let ty = startY + 4.4;
            const st = (typeof kopFieldStyles !== 'undefined' && kopFieldStyles) ? kopFieldStyles : {};
            const styleOrder = ['name', 'tag', 'addr', 'contact'];
            if (tdEl) {
              const divs = Array.from(tdEl.querySelectorAll('div'));
              divs.forEach((dv, idx) => {
                const txt = normalizePdfText(dv.innerText || dv.textContent || '').trim();
                if (!txt) return;
                const sk = styleOrder[idx] || 'contact';
                const fCfg = st[sk] || {};
                const ptSize = parseFloat(fCfg.size) || (idx === 0 ? 13 : (idx === 1 ? 10.5 : 9));
                const sp = parseFloat(fCfg.spacing) || 1.2;
                doc.setFont('times', idx === 0 ? 'bold' : (idx === 1 ? 'bold' : 'normal'));
                doc.setFontSize(Math.min(18, Math.max(7.5, ptSize * 0.9)));
                doc.setTextColor(idx === 0 ? 24 : 45, idx === 0 ? 34 : 52, idx === 0 ? 20 : 45);
                const lines = doc.splitTextToSize(txt, textW);
                const kAl = kopAlignMode || 'left';
                const drawX = kAl === 'center' ? (textX + textW / 2) : (kAl === 'right' ? textRight : textX);
                doc.text(lines, drawX, ty, { align: kAl });
                ty += lines.length * (ptSize * 0.3527 * sp + 0.5);
              });
            }
            y = Math.max(startY + ((leftSrc || rightSrc) ? logoSz : 0) + 1.5, ty + 1.0);
            doc.setDrawColor(24, 34, 20);
            doc.setLineWidth(0.7);
            doc.line(mLeft, y, pageW - mRight, y);
            doc.setLineWidth(0.25);
            doc.line(mLeft, y + 1.1, pageW - mRight, y + 1.1);
            y += 6.0;
            return;
          }

          const hasTh = tbl.querySelector('th') !== null;
          const maxCols = Math.max(...rows.map(r => r.querySelectorAll('th, td').length), 1);
          const rawTblTxt = (tbl.innerText || tbl.textContent || '').toLowerCase();
          const looksLikeSigTable = !tblCls.includes('kop-table') && rows.length <= 5 && maxCols <= 3 && /pimpinan rapat|notulis|saksi|mengetahui|hormat kami|pihak pertama|pihak kedua|yang menyatakan|bakal calon|\(\.{4,}\)/i.test(rawTblTxt) && !/\bdaftar hadir\b/i.test(rawTblTxt);
          const isExplicitNoBorder = tblCls.includes('no-border') || tblCls.includes('sig-table') || tblCls.includes('sig-grid') || looksLikeSigTable;
          if (isExplicitNoBorder && (tblCls.includes('sig-table') || tblCls.includes('sig-grid') || looksLikeSigTable)) {
            const estH = rows.length * 14 + 22;
            ensureSpace(Math.min(70, estH));
          }

          // Check 3-column or 4-column colon key-value table (ALWAYS borderless!)
          const isColon3 = !hasTh && maxCols === 3 && rows.some(r => {
            const cs = r.querySelectorAll('td');
            return cs.length === 3 && normalizePdfText(cs[1].textContent).trim() === ':';
          });
          const isColon4 = !hasTh && maxCols === 4 && rows.some(r => {
            const cs = r.querySelectorAll('td');
            return cs.length === 4 && normalizePdfText(cs[2].textContent).trim() === ':';
          });

          if (isColon4) {
            const numW = 7.5;
            const labelW = 39;
            const colonW = 4.2;
            const valW = contentW - numW - labelW - colonW;
            const lineH = 4.6;
            doc.setFontSize(10.3);
            doc.setTextColor(18, 22, 18);

            rows.forEach((tr, rIdx) => {
              const cs = Array.from(tr.querySelectorAll('td'));
              if (cs.length < 4) return;
              const numTxt = normalizePdfText(cs[0].innerText || cs[0].textContent || '').trim();
              const lblTxt = normalizePdfText(cs[1].innerText || cs[1].textContent || '').trim();
              const valTxt = normalizePdfText(cs[3].innerText || cs[3].textContent || '').trim();
              const isBoldVal = cs[3].querySelector('strong, b') !== null;

              doc.setFont('times', isBoldVal ? 'bold' : 'normal');
              const valLines = doc.splitTextToSize(valTxt || ' ', Math.max(20, valW));
              doc.setFont('times', 'normal');
              const lblLines = doc.splitTextToSize(lblTxt || ' ', Math.max(12, labelW - 1));
              const rowH = Math.max(valLines.length, lblLines.length, 1) * lineH + 0.8;
              ensureSpace(rowH);

              if (numTxt) {
                doc.setFont('times', 'bold');
                doc.text(numTxt, mLeft, y);
              }
              doc.setFont('times', 'normal');
              doc.text(lblLines, mLeft + numW, y);
              doc.text(':', mLeft + numW + labelW, y);
              doc.setFont('times', isBoldVal ? 'bold' : 'normal');
              doc.text(valLines, mLeft + numW + labelW + colonW, y);
              y += rowH;
            });
            y += 2.8;
            return;
          }

          if (isColon3) {
            const maxLabelLen = Math.max(...rows.map(r => {
              const c0 = r.querySelector('td');
              return c0 ? normalizePdfText(c0.textContent).trim().length : 0;
            }), 8);
            const labelW = maxLabelLen <= 12 ? 28 : 42;
            const colonW = 4.5;
            const valW = contentW - labelW - colonW;

            doc.setFontSize(10.5);
            const lineH = 4.7;
            rows.forEach(tr => {
              const cs = Array.from(tr.querySelectorAll('td'));
              if (cs.length < 3) return;
              const lbl = normalizePdfText(cs[0].innerText || cs[0].textContent || '').trim();
              const val = normalizePdfText(cs[2].innerText || cs[2].textContent || '').trim();
              const isBoldVal = cs[2].querySelector('strong, b') !== null;
              doc.setFont('times', isBoldVal ? 'bold' : 'normal');
              const valLines = doc.splitTextToSize(val || ' ', valW);
              doc.setFont('times', 'normal');
              const lblLines = doc.splitTextToSize(lbl || ' ', labelW - 1);
              const rowH = Math.max(valLines.length, lblLines.length, 1) * lineH + 0.9;
              ensureSpace(rowH);
              doc.setTextColor(18, 22, 18);
              doc.setFont('times', 'normal');
              doc.text(lblLines, mLeft, y);
              doc.text(':', mLeft + labelW, y);
              doc.setFont('times', isBoldVal ? 'bold' : 'normal');
              doc.text(valLines, mLeft + labelW + colonW, y);
              y += rowH;
            });
            y += 2.8;
            return;
          }

          // Borderless 2-column Signature Table (keeps <br> lines, Meterai box, underline & generous space!)
          if (isExplicitNoBorder && maxCols === 2) {
            const colW = contentW / 2;
            const row = rows[0];
            const cells = Array.from(row.querySelectorAll('td'));
            if (cells.length >= 2) {
              // Estimate height so signature block never splits awkwardly across pages
              const nameCountL = Math.max(1, cells[0].querySelectorAll('u').length);
              const nameCountR = Math.max(1, cells[1].querySelectorAll('u').length);
              const estH = 12 + Math.max(nameCountL, nameCountR) * 24;
              ensureSpace(Math.min(estH, 85));

              const startY = y;
              let maxEndY = startY;
              cells.slice(0, 2).forEach((cell, ci) => {
                const centerX = mLeft + ci * colW + colW / 2;
                let cy = startY + 2;

                // Header ("Yang diberi Kuasa," / "Yang memberi Kuasa,")
                const strongFirst = cell.querySelector('strong');
                const hdrTxt = strongFirst ? normalizePdfText(strongFirst.textContent).trim() : '';
                if (hdrTxt) {
                  doc.setFont('times', 'bold');
                  doc.setFontSize(10.5);
                  doc.setTextColor(18, 22, 18);
                  doc.text(hdrTxt, centerX, cy, { align: 'center' });
                  cy += 7;
                }

                // Collect each underlined signature name inside this column
                const uNodes = Array.from(cell.querySelectorAll('u'));
                const hasMeterai = (cell.textContent || '').includes('Meterai');
                uNodes.forEach((uNode, ui) => {
                  const sigName = normalizePdfText(uNode.textContent).trim();
                  if (hasMeterai && ui === 0) {
                    // Draw clean dashed Meterai box inside fixed 19mm slot
                    doc.setDrawColor(100, 116, 139);
                    doc.setLineWidth(0.25);
                    doc.setLineDashPattern([1.2, 1.0], 0);
                    doc.rect(centerX - 16, cy + 2, 32, 11);
                    doc.setLineDashPattern([], 0);
                    doc.setFont('times', 'normal');
                    doc.setFontSize(7.8);
                    doc.setTextColor(71, 85, 105);
                    doc.text('Meterai Rp 10.000', centerX, cy + 8.5, { align: 'center' });
                  }
                  cy += 24; // Identical slot height on BOTH columns so names NEVER zig-zag!

                  doc.setFont('times', 'bold');
                  doc.setFontSize(10.5);
                  doc.setTextColor(18, 22, 18);
                  const nameW = doc.getTextWidth(sigName);
                  doc.text(sigName, centerX, cy, { align: 'center' });
                  doc.setDrawColor(18, 22, 18);
                  doc.setLineWidth(0.3);
                  doc.line(centerX - nameW / 2, cy + 0.8, centerX + nameW / 2, cy + 0.8);
                  cy += 9;
                });

                if (cy > maxEndY) maxEndY = cy;
              });
              y = maxEndY + 4;
              return;
            }
          }

          // Standard Bordered Data / Evidence Table
          let colWidths = [];
          if (maxCols === 4) {
            colWidths = [12, 60, 24, contentW - 96];
          } else if (maxCols === 2) {
            colWidths = [contentW * 0.34, contentW * 0.66];
          } else if (maxCols === 3) {
            colWidths = [contentW * 0.14, contentW * 0.50, contentW * 0.36];
          } else {
            colWidths = Array(maxCols).fill(contentW / maxCols);
          }

          doc.setDrawColor(115, 122, 108);
          doc.setLineWidth(0.25);

          rows.forEach(tr => {
            const cells = Array.from(tr.querySelectorAll('th, td'));
            if (!cells.length) return;
            const isHeader = tr.querySelector('th') !== null;
            doc.setFont('times', isHeader ? 'bold' : 'normal');
            doc.setFontSize(9.5);
            const cellLineH = 4.1;
            const padX = 2.2, padY = 2.0;

            const wrappedCells = cells.map((c, ci) => {
              const cw = (colWidths[ci] || (contentW / maxCols)) - padX * 2;
              const txt = normalizePdfText(c.innerText || c.textContent || '').trim();
              return doc.splitTextToSize(txt || ' ', Math.max(8, cw));
            });

            const maxLines = Math.max(...wrappedCells.map(a => a.length), 1);
            const rowH = Math.max(6.8, maxLines * cellLineH + padY * 2);
            ensureSpace(rowH);

            let cx = mLeft;
            cells.forEach((c, ci) => {
              const cw = colWidths[ci] || (contentW / maxCols);
              if (isHeader) {
                doc.setFillColor(240, 240, 233);
                doc.rect(cx, y, cw, rowH, 'FD');
              } else {
                doc.setFillColor(255, 255, 255);
                doc.rect(cx, y, cw, rowH, 'S');
              }
              const boldCell = isHeader || (maxCols === 4 && ci === 2);
              const centerCell = isHeader ? (ci === 0 || ci === 2) : (maxCols === 4 && (ci === 0 || ci === 2));
              doc.setFont('times', boldCell ? 'bold' : 'normal');
              doc.setTextColor(18, 22, 18);
              const lines = wrappedCells[ci];
              lines.forEach((ln, li) => {
                const tx = centerCell ? (cx + cw / 2) : (cx + padX);
                doc.text(ln, tx, y + padY + 3.0 + li * cellLineH, { align: centerCell ? 'center' : 'left' });
              });
              cx += cw;
            });
            y += rowH;
          });
          y += 4.0;
        }

        function drawHr() {
          ensureSpace(4);
          doc.setDrawColor(45, 58, 36);
          doc.setLineWidth(0.5);
          doc.line(mLeft, y, pageW - mRight, y);
          y += 3.5;
        }

        function walkNode(node) {
          if (!node) return;
          if (node.nodeType === Node.TEXT_NODE) {
            const t = normalizePdfText(node.textContent).trim();
            if (t) drawSimpleText(t, { fontSize: 10.6, lineH: 5.0, align: 'justify' });
            return;
          }
          if (node.nodeType !== Node.ELEMENT_NODE) return;
          const tag = node.tagName.toLowerCase();
          if (tag === 'script' || tag === 'style' || tag === 'button' || tag === 'input' || tag === 'select' || tag === 'textarea') return;
          if (node.classList && node.classList.contains('hidden')) return;

          if (tag === 'hr') { drawHr(); return; }
          if (tag === 'table') { drawTable(node); return; }
          if (tag === 'img') {
            const src = node.getAttribute('src') || '';
            if (src.startsWith('data:image/')) {
              try {
                const fmt = src.includes('jpeg') || src.includes('jpg') ? 'JPEG' : 'PNG';
                ensureSpace(18);
                doc.addImage(src, fmt, mLeft, y, 14, 14);
                y += 16;
              } catch (e) {}
            }
            return;
          }
          if (tag === 'h1') {
            ensureSpace(16);
            y += 1.5;
            drawRichBlock(node, { fontSize: 13.5, lineH: 5.0, baseBold: true, align: getAlign(node) === 'justify' ? 'center' : getAlign(node), spaceAfter: 0.2 });
            return;
          }
          if (tag === 'h2') {
            ensureSpace(14);
            y += 1.5;
            drawRichBlock(node, { fontSize: 12, lineH: 5.2, baseBold: true, align: getAlign(node), spaceAfter: 2.5 });
            return;
          }
          if (tag === 'h3' || tag === 'h4') {
            ensureSpace(14); // prevent orphan heading at bottom
            y += 1.2;
            drawRichBlock(node, { fontSize: 10.8, lineH: 4.9, baseBold: true, align: getAlign(node), spaceAfter: 2.0 });
            return;
          }
          if (tag === 'p') {
            const ta = getAlign(node);
            const effAlign = (ta === 'left' && normalizePdfText(node.textContent).length > 100) ? 'justify' : ta;
            drawRichBlock(node, { fontSize: 10.6, lineH: 5.0, align: effAlign, spaceAfter: 2.5 });
            return;
          }
          if (tag === 'ol' || tag === 'ul') {
            const items = Array.from(node.children).filter(ch => ch.tagName && ch.tagName.toLowerCase() === 'li');
            items.forEach((li, idx) => {
              const prefix = tag === 'ol' ? `${idx + 1}. ` : '- ';
              ensureSpace(6);
              doc.setFont('times', 'normal');
              doc.setFontSize(10.6);
              doc.setTextColor(18, 22, 18);
              doc.text(prefix, mLeft + 2, y);
              drawRichBlock(li, { fontSize: 10.6, lineH: 4.9, align: 'justify', indent: 8, spaceAfter: 1.8 });
            });
            y += 1.8;
            return;
          }
          if (tag === 'div' || tag === 'section' || tag === 'article' || tag === 'header' || tag === 'footer') {
            const hasBlockChild = Array.from(node.children).some(ch => ['div','p','table','h1','h2','h3','h4','ul','ol','hr','section','article'].includes(ch.tagName.toLowerCase()));
            if (hasBlockChild) {
              Array.from(node.childNodes).forEach(ch => walkNode(ch));
              const nCls = typeof node.className === 'string' ? node.className : '';
              if (!nCls.includes('kop-header-wrap') && node.style && node.style.borderBottom && node.style.borderBottom !== 'none') drawHr();
            } else {
              drawRichBlock(node, { fontSize: 10.6, lineH: 5.0, align: getAlign(node), spaceAfter: 2.2 });
            }
            return;
          }
          drawRichBlock(node, { fontSize: 10.6, lineH: 5.0, align: getAlign(node), spaceAfter: 2.0 });
        }

        Array.from(el.childNodes).forEach(ch => walkNode(ch));

        // Add subtle centered footer page number
        const totalPages = doc.getNumberOfPages();
        for (let p = 1; p <= totalPages; p++) {
          doc.setPage(p);
          doc.setFont('times', 'italic');
          doc.setFontSize(8.5);
          doc.setTextColor(110, 118, 106);
          doc.text(`Halaman ${p} dari ${totalPages}`, pageW / 2, pageH - 10, { align: 'center' });
        }

        const pdfFileName = `${fileBaseName}.pdf`;
        if (window.AndroidDownloader && typeof window.AndroidDownloader.saveFile === 'function') {
          const pdfDataUri = doc.output('datauristring');
          window.AndroidDownloader.saveFile(pdfDataUri, pdfFileName, 'application/pdf');
        } else {
          doc.save(pdfFileName);
        }
        showToast(`PDF presisi A4 (${fileBaseName}.pdf, ${totalPages} hal.) berhasil diunduh!`);
      } catch (err) {
        console.error('jsPDF error:', err);
        showToast('Gagal membuat PDF langsung — membuka dialog cetak sistem.', 'error');
        const prevId = el.id;
        el.id = 'printAreaActive';
        setTimeout(() => { window.print(); el.id = prevId; }, 200);
      }
    }

    function initLegalStudio() {
      loadKopStandby();
      ['kopName','kopTagline','kopAddr','kopContact'].forEach(id => {
        const el = document.getElementById(id);
        if (el) el.addEventListener('input', () => { saveKopStandbyIfOn(); });
      });
      const today = new Date().toISOString().slice(0, 10);
      document.getElementById('legDate').value = today;
      document.getElementById('cPoaDate').value = today;

      const catSel = document.getElementById('legalCat');
      catSel.innerHTML = Object.entries(LEGAL_LIBRARY).map(([k, v]) => `<option value="${k}">${escapeHtml(v.name)}</option>`).join('');
      onLegalCategoryChange(true);
      renderLegalEvidence();
      generateLegalDoc(true);
    }

    function onLegalCategoryChange(silent = false) {
      const catKey = document.getElementById('legalCat').value;
      const cat = LEGAL_LIBRARY[catKey];
      const tplSel = document.getElementById('legalTpl');
      tplSel.innerHTML = cat.templates.map(t => `<option value="${t.id}">${escapeHtml(t.name)}</option>`).join('');
      document.getElementById('p1Title').textContent = `Pihak I (${cat.p1Role})`;
      document.getElementById('p2Title').textContent = `Pihak II (${cat.p2Role})`;
      document.getElementById('legCourt').value = '';
      onLegalTemplateChange();
      renderDynamicKeyPoints();
      const cfgAuto = CATEGORY_KEY_FIELDS[catKey]; if (cfgAuto && !silent) document.getElementById('legExtra').placeholder = 'Dasar hukum: ' + cfgAuto.pasal;
      if (!silent) { if (isSkkFocusMode) setSkkFocusMode(false); showToast(`Kategori beralih ke ${cat.name}`, 'info'); }
    }

    function updateRelevantLegalFields(catKey, tpl) {
      const cat = LEGAL_LIBRARY[catKey];
      if (!cat || !tpl) return;
      const numLbl = document.getElementById('legNumberLabel');
      const numEl = document.getElementById('legNumber');
      const courtWrap = document.getElementById('legCourtWrap');
      const courtLbl = document.getElementById('legCourtLabel');
      const courtEl = document.getElementById('legCourt');
      const subLbl = document.getElementById('legSubjectLabel');
      const subEl = document.getElementById('legSubject');
      const valWrap = document.getElementById('legValueWrap');
      const valLbl = document.getElementById('legValueLabel');
      const badge = document.getElementById('legalMatterContextBadge');

      // Reset visibility first
      if (courtWrap) courtWrap.classList.remove('hidden');
      if (valWrap) valWrap.classList.remove('hidden');

      const tName = (tpl.name || '').replace(/^\d+\.\s*/, '');
      const tId = (tpl.id || '').toLowerCase();
      const isContract = tpl.mode === 'contract' || tId.includes('perjanjian') || tId.includes('mou') || tId.includes('pks') || tId.includes('kontrak');
      const isSomasi = tpl.mode === 'notice' || tId.includes('somasi') || tId.includes('teguran');

      if (isContract) {
        if (numLbl) numLbl.textContent = 'Nomor Perjanjian / Akta';
        if (numEl) numEl.placeholder = 'Contoh: 012/PKS/2027';
        if (courtWrap) courtWrap.classList.add('hidden');
        if (subLbl) subLbl.textContent = 'Judul / Objek Perjanjian';
        if (subEl) subEl.placeholder = tName || 'Contoh: Perjanjian Kerja Sama';
        if (valLbl) valLbl.textContent = 'Nilai Kontrak / Transaksi (Rp)';
      } else if (isSomasi) {
        if (numLbl) numLbl.textContent = 'Nomor Surat Somasi';
        if (numEl) numEl.placeholder = 'Contoh: 015/SOM-I/2027';
        if (courtLbl) courtLbl.textContent = 'Tujuan / Pihak yang Disomasi';
        if (courtEl) courtEl.placeholder = 'Contoh: Direktur PT Maju Jaya';
        if (subLbl) subLbl.textContent = 'Perihal Somasi / Teguran';
        if (subEl) subEl.placeholder = tName || 'Somasi I (Surat Teguran Hukum Resmi)';
        if (valLbl) valLbl.textContent = 'Nilai Tagihan / Kewajiban (Rp)';
      } else if (catKey === 'pn_pidana') {
        if (numLbl) numLbl.textContent = 'Nomor LP / Reg. Perkara';
        if (numEl) numEl.placeholder = 'Contoh: 215/Pid.B/2027/PN...';
        if (courtLbl) courtLbl.textContent = 'Pengadilan / Penyidik Tujuan';
        if (courtEl) courtEl.placeholder = 'Contoh: Pengadilan Negeri Tangerang / Polda Metro Jaya';
        if (subLbl) subLbl.textContent = 'Dugaan Tindak Pidana / Pasal';
        if (subEl) subEl.placeholder = tName || 'Contoh: Pasal 378 jo. 372 KUHP';
        if (valWrap) valWrap.classList.add('hidden');
      } else if (catKey === 'ptun') {
        if (numLbl) numLbl.textContent = 'Nomor Perkara / SK KTUN';
        if (numEl) numEl.placeholder = 'Contoh: SK No. 123/2027';
        if (courtLbl) courtLbl.textContent = 'Pengadilan TUN / Pejabat Tujuan';
        if (courtEl) courtEl.placeholder = 'Contoh: Pengadilan Tata Usaha Negara Serang';
        if (subLbl) subLbl.textContent = 'Objek Sengketa KTUN';
        if (subEl) subEl.placeholder = tName || 'Contoh: Pembatalan SK / Izin';
        if (valWrap) valWrap.classList.add('hidden');
      } else if (catKey === 'pa') {
        if (numLbl) numLbl.textContent = 'Nomor Perkara / Surat';
        if (numEl) numEl.placeholder = 'Contoh: 456/Pdt.G/2027/PA...';
        if (courtLbl) courtLbl.textContent = 'Pengadilan Agama Tujuan';
        if (courtEl) courtEl.placeholder = 'Contoh: Pengadilan Agama Tangerang';
        if (subLbl) subLbl.textContent = 'Jenis Perkara (Cerai / Waris / Harta)';
        if (subEl) subEl.placeholder = tName || 'Contoh: Cerai Gugat';
        if (valLbl) valLbl.textContent = 'Nilai Harta / Nafkah (Rp — Opsional)';
      } else if (catKey === 'phi') {
        if (numLbl) numLbl.textContent = 'Nomor Surat / Perkara PHI';
        if (numEl) numEl.placeholder = 'Contoh: 012/Pdt.Sus-PHI/2027/PN...';
        if (courtLbl) courtLbl.textContent = 'Disnaker / Pengadilan HI Tujuan';
        if (courtEl) courtEl.placeholder = 'Contoh: Disnaker Kab. Tangerang / PHI pada PN Serang';
        if (subLbl) subLbl.textContent = 'Jenis Perselisihan (PHK / Hak / Upah)';
        if (subEl) subEl.placeholder = tName || 'Contoh: Perselisihan PHK & Hak Normatif';
        if (valLbl) valLbl.textContent = 'Nilai Hak Normatif / Pesangon (Rp)';
      } else if (catKey === 'opinion_upaya') {
        if (numLbl) numLbl.textContent = 'Nomor Perkara Tingkat Sebelumnya';
        if (numEl) numEl.placeholder = 'Contoh: Putusan No. 123/Pdt.G/2026/PN...';
        if (courtLbl) courtLbl.textContent = 'Pengadilan Tinggi / MA / Instansi Tujuan';
        if (courtEl) courtEl.placeholder = 'Contoh: Pengadilan Tinggi Banten / Mahkamah Agung RI';
        if (subLbl) subLbl.textContent = 'Perihal / Upaya Hukum';
        if (subEl) subEl.placeholder = tName || 'Contoh: Memori Banding / Kasasi';
        if (valLbl) valLbl.textContent = 'Nilai Sengketa (Rp — Opsional)';
      } else {
        if (numLbl) numLbl.textContent = 'Nomor Surat / Perkara';
        if (numEl) numEl.placeholder = 'Contoh: 042/PDT.G/2027/PN...';
        if (courtLbl) courtLbl.textContent = 'Pengadilan Negeri Tujuan';
        if (courtEl) courtEl.placeholder = 'Contoh: Pengadilan Negeri Tangerang';
        if (subLbl) subLbl.textContent = 'Perihal / Objek Sengketa';
        if (subEl) subEl.placeholder = tName || 'Contoh: Gugatan Perbuatan Melawan Hukum';
        if (valLbl) valLbl.textContent = 'Nilai Sengketa / Kerugian (Rp)';
      }

      if (badge) {
        const shortCat = (cat.name || '').split('—')[0].trim();
        badge.textContent = `Sesuai: ${shortCat} · ${tName.slice(0, 28)}${tName.length > 28 ? '…' : ''}`;
      }
    }

    let _docScanTimer = null;
    function getRequiredChecklistForDoc(catKey, tpl) {
      const cfg = getTemplateFieldConfig(catKey, tpl);
      const id = ((tpl && tpl.id) || '').toLowerCase();
      const mode = (tpl && tpl.mode) || '';
      const fieldItems = (cfg && cfg.fields ? cfg.fields : []).map(f => f.label);
      const common = [];
      if (mode === 'contract') {
        common.push('Identitas Pihak Pertama & Pihak Kedua (KTP/Akta)');
        common.push('Nomor Perjanjian, Tanggal, & Nilai Kontrak');
      } else if (id === 'alat_bukti') {
        common.push('Nomor Perkara & Pengadilan Tujuan');
        common.push('Daftar Bukti Surat (P-1 s.d. P-n) + status meterai');
      } else if (mode === 'poa') {
        common.push('Identitas Pemberi Kuasa & Penerima Kuasa (Advokat/KTA)');
        common.push('Perkara / Tahapan Kuasa khusus yang diberikan');
      } else {
        common.push('Identitas Para Pihak (Pihak I & Pihak II)');
        common.push('Kota, Tanggal, Nomor Surat/Perkara & Instansi Tujuan');
      }
      let docAttach = 'Dokumen pendukung / bukti surat relevan (jika ada)';
      if (id === 'jawaban_rek' || id === 'jawaban_biasa' || id === 'tun_jawaban' || id === 'phi_jawaban') docAttach = 'Surat Gugatan yang dijawab/dieksepsi';
      else if (id === 'replik_pn' || id === 'replik_pid') docAttach = 'Surat Jawaban / Eksepsi (atau Pledoi)';
      else if (id === 'duplik_pn') docAttach = 'Surat Replik Penggugat';
      else if (id === 'eksepsi_pid' || id === 'pledoi') docAttach = 'Surat Dakwaan / Tuntutan JPU';
      else if (id === 'banding') docAttach = 'Salinan Putusan Pengadilan';
      else if (id === 'phi_bipartit' || id === 'phi_tripartit') docAttach = 'Perjanjian Kerja, Slip Gaji / Bukti PHK, Risalah Bipartit';
      else if (id === 'somasi') docAttach = 'Perjanjian / Invoice / Bukti Tagihan';
      else if (mode === 'contract') docAttach = 'Draf awal / MoU / Penawaran (opsional)';
      return {
        title: `Kebutuhan Data: ${(tpl && tpl.name ? tpl.name.replace(/^\d+\.\s*/, '') : 'Dokumen')}`,
        items: [...common, ...fieldItems],
        attach: docAttach
      };
    }

    function updateSourceAnalyzerPrompt(catKey, tpl) {
      const titleEl = document.getElementById('srcAnalyzerTitle');
      const statusEl = document.getElementById('docScanStatusText');
      const pctEl = document.getElementById('docScanPercent');
      const barEl = document.getElementById('docScanBar');
      const chkEl = document.getElementById('docScanChecklist');
      if (!tpl || !barEl) return;

      if (_docScanTimer) { clearInterval(_docScanTimer); _docScanTimer = null; }
      const shortName = (tpl.name || '').replace(/^\d+\.\s*/, '');
      if (titleEl) titleEl.textContent = `🔍 Pencarian Dokumen: ${shortName}`;
      if (chkEl) chkEl.classList.add('hidden');

      let pct = 0;
      barEl.style.width = '0%';
      if (pctEl) pctEl.textContent = '0%';
      if (statusEl) statusEl.textContent = `Mencari master "${tpl.ref}"...`;

      _docScanTimer = setInterval(() => {
        pct = Math.min(100, pct + 18);
        barEl.style.width = pct + '%';
        if (pctEl) pctEl.textContent = pct + '%';
        if (statusEl) {
          if (pct < 45) statusEl.textContent = `Mencari master "${tpl.ref}"...`;
          else if (pct < 85) statusEl.textContent = 'Menyusun daftar kolom & kebutuhan data...';
          else if (pct < 100) statusEl.textContent = 'Menyesuaikan formulir di bawah...';
          else statusEl.textContent = `✓ Selesai — ${shortName} siap dilengkapi`;
        }
        if (pct >= 100) {
          clearInterval(_docScanTimer);
          _docScanTimer = null;
          if (chkEl) {
            const info = getRequiredChecklistForDoc(catKey, tpl);
            chkEl.innerHTML = `
              <div class="font-extrabold text-emerald-800 flex items-center justify-between gap-2">
                <span>✓ ${escapeHtml(info.title)}</span>
                <span class="text-[9px] font-bold px-1.5 py-0.5 rounded bg-emerald-100 text-emerald-800">${info.items.length} poin</span>
              </div>
              <div class="text-[9.5px] font-bold text-slate-600">Kolom yang perlu diisi di bawah:</div>
              <ul class="list-disc pl-4 space-y-0.5 text-slate-700">
                ${info.items.map(it => `<li>${escapeHtml(it)}</li>`).join('')}
              </ul>
              <div class="pt-1 border-t border-[#ecebe2] text-[10px] text-[#27351e]">
                <strong>Lampiran disarankan:</strong> ${escapeHtml(info.attach)}
              </div>
            `;
            chkEl.classList.remove('hidden');
          }
        }
      }, 65);

      syncSrcAnalyzerFileStatus();
    }

    function syncSrcAnalyzerFileStatus() {
      const st = document.getElementById('srcAnalyzerFileStatus');
      if (!st) return;
      if (!legalRefDocs.length) {
        st.classList.add('hidden');
        st.textContent = '';
        return;
      }
      st.classList.remove('hidden');
      const ready = legalRefDocs.filter(d => !d.loading && d.text);
      const loading = legalRefDocs.filter(d => d.loading);
      if (loading.length) {
        st.textContent = `⏳ Memproses ${loading.length} dokumen... (${loading[0].meta || 'membaca isi'})`;
      } else {
        const names = ready.map(d => `${d.name} (${d.words} kata)`).join(' · ');
        st.textContent = `✓ ${ready.length} dokumen siap dianalisis: ${names}`;
      }
    }

    async function onSrcAnalyzerFileSelected(files) {
      await handleLegalRefFiles(files);
      syncSrcAnalyzerFileStatus();
    }

    async function analyzeSourceDataForCurrentDoc() {
      const resEl = document.getElementById('srcAnalyzerResult');
      if (!resEl) return;
      if (!legalRefDocs.length) {
        resEl.classList.remove('hidden');
        resEl.innerHTML = '<span class="text-amber-800 font-semibold">⚠ Unggah dulu dokumen sumber (klik <strong>+ Unggah Dokumen</strong> di kanan atas kotak ini).</span>';
        return;
      }
      if (legalRefDocs.some(d => d.loading)) {
        resEl.classList.remove('hidden');
        resEl.innerHTML = '<span class="text-slate-600">⏳ Tunggu sebentar, dokumen masih sedang dibaca...</span>';
        return;
      }
      const catKey = document.getElementById('legalCat').value;
      const cat = LEGAL_LIBRARY[catKey];
      const tplId = document.getElementById('legalTpl').value;
      const tpl = cat.templates.find(t => t.id === tplId) || cat.templates[0];
      const combined = legalRefDocs.filter(d => d.text).map(d => `--- ${d.name} ---\n${d.text.slice(0, 6000)}`).join('\n\n').slice(0, 12000);

      resEl.classList.remove('hidden');
      resEl.innerHTML = '<span class="text-[#27351e] font-semibold">⏳ Menganalisis sumber data &amp; menyesuaikan kolom...</span>';

      const numMatch = combined.match(/\d{1,5}\/[A-Za-z0-9.\-]+\/\d{4}\/[A-Za-z0-9.\-]+/);
      const courtMatch = combined.match(/(Pengadilan\s+(?:Negeri|Agama|Tata Usaha Negara|Hubungan Industrial|Tinggi)[^\n,;.]*)/i);
      const rpMatch = combined.match(/Rp\.?\s*([\d.]+)/i);

      if (!getAiKey()) {
        if (numMatch && document.getElementById('legNumber')) document.getElementById('legNumber').value = numMatch[0];
        if (courtMatch && document.getElementById('legCourt')) document.getElementById('legCourt').value = courtMatch[1].trim();
        if (rpMatch && document.getElementById('legValue')) {
          const cleanVal = rpMatch[1].replace(/\./g, '');
          if (cleanVal) document.getElementById('legValue').value = cleanVal;
        }
        resEl.innerHTML = `<div class="font-bold text-[#1c2419]">✓ Ekstraksi cepat selesai (${legalRefDocs.length} dokumen):</div>
          <ul class="list-disc pl-4 space-y-0.5 text-slate-700">
            <li>Nomor ditemukan: <strong>${numMatch ? escapeHtml(numMatch[0]) : '— (isi manual)'}</strong></li>
            <li>Pengadilan/Instansi: <strong>${courtMatch ? escapeHtml(courtMatch[1].trim()) : '— (isi manual)'}</strong></li>
            <li>Nominal Rp: <strong>${rpMatch ? 'Rp ' + escapeHtml(rpMatch[1]) : '—'}</strong></li>
          </ul>
          <p class="text-[9.5px] text-amber-800 pt-1">Masukkan <strong>Gemini API Key</strong> di tombol <strong>AI Engine</strong> agar sistem otomatis membaca seluruh poin yang harus dijawab &amp; mengisi kolom di bawah.</p>`;
        generateLegalDoc(true);
        return;
      }

      const prompt = `Anda adalah asisten hukum Indonesia. Analisis dokumen sumber berikut untuk menyiapkan draf "${tpl.name}" (Kategori: ${cat.name}).
Jawab HANYA dalam format JSON valid (tanpa markdown backtick) dengan struktur:
{
  "nomor": "nomor perkara/surat/SK jika ada, atau kosong",
  "pengadilan": "nama pengadilan/instansi jika ada, atau kosong",
  "perihal": "perihal singkat dokumen ini",
  "nilai_rp": "angka saja tanpa titik jika ada nominal, atau kosong",
  "pihak1": "nama pihak I / klien / penggugat/pemohon jika terdeteksi",
  "pihak2": "nama pihak II / lawan / tergugat/termohon jika terdeteksi",
  "hal_perlu_dijawab": ["poin 1 yang harus dijawab/dilengkapi", "poin 2", "poin 3", "poin 4"],
  "draf_posita": "ringkasan 2-4 kalimat kronologi/tanggapan awal berdasarkan sumber",
  "draf_petitum": "2-4 poin tuntutan/permohonan dipisahkan baris baru"
}

DOKUMEN SUMBER:
${combined}`;

      const noteDummy = document.createElement('div');
      const r = await callGeminiWithDiscovery(prompt, noteDummy);
      if (!r.ok) {
        resEl.innerHTML = `<span class="text-rose-700 font-semibold">⚠ Gagal analisis AI: ${escapeHtml(r.error || 'cek API Key')}</span>`;
        return;
      }
      let data = null;
      try {
        const raw = (r.html || r.text || '').replace(/```json|```/gi, '').trim();
        const m = raw.match(/\{[\s\S]*\}/);
        data = JSON.parse(m ? m[0] : raw);
      } catch (e) {
        resEl.innerHTML = `<span class="text-amber-800">⚠ Hasil AI belum terformat rapi. Coba ulangi tombol Proses &amp; Sesuaikan.</span>`;
        return;
      }

      if (data.nomor && document.getElementById('legNumber')) document.getElementById('legNumber').value = data.nomor;
      if (data.pengadilan && document.getElementById('legCourt')) document.getElementById('legCourt').value = data.pengadilan;
      if (data.perihal && document.getElementById('legSubject')) document.getElementById('legSubject').value = data.perihal;
      if (data.nilai_rp && document.getElementById('legValue')) {
        const digits = String(data.nilai_rp).replace(/[^\d]/g, '');
        if (digits) document.getElementById('legValue').value = digits;
      }
      if (data.pihak1 && document.getElementById('p1Name')) document.getElementById('p1Name').value = data.pihak1;
      if (data.pihak2 && document.getElementById('p2Name')) document.getElementById('p2Name').value = data.pihak2;
      if (data.draf_posita && document.getElementById('legFacts')) document.getElementById('legFacts').value = data.draf_posita;
      if (data.draf_petitum && document.getElementById('legPetitum')) document.getElementById('legPetitum').value = data.draf_petitum;

      const pts = Array.isArray(data.hal_perlu_dijawab) ? data.hal_perlu_dijawab.filter(Boolean) : [];
      resEl.innerHTML = `
        <div class="font-extrabold text-emerald-800">✓ Sumber data dianalisis (${escapeHtml(r.model)}) — kolom di bawah sudah disesuaikan:</div>
        ${pts.length ? `<div class="text-[10px] font-bold text-[#1c2419] pt-0.5">Hal-hal yang perlu dijawab / dilengkapi:</div>
          <ul class="list-disc pl-4 space-y-0.5 text-slate-700">${pts.map(p => `<li>${escapeHtml(p)}</li>`).join('')}</ul>` : ''}
      `;
      generateLegalDoc(true);
      showToast('Sumber data berhasil dianalisis & kolom disesuaikan!');
    }

    function onLegalTemplateChange() {
      const catKey = document.getElementById('legalCat').value;
      const cat = LEGAL_LIBRARY[catKey];
      const tplId = document.getElementById('legalTpl').value;
      const tpl = cat.templates.find(t => t.id === tplId) || cat.templates[0];
      document.getElementById('tplBasisBadge').textContent = 'Dasar: ' + tpl.basis;
      document.getElementById('tplDriveRef').textContent = tpl.ref;
      document.getElementById('tplAnatomyDesc').textContent = 'Anatomi: ' + tpl.anatomy;
      document.getElementById('legSubject').placeholder = tpl.name.replace(/^\d+\.\s*/, '');
      updateRelevantLegalFields(catKey, tpl);
      renderDynamicKeyPoints();
      updateSourceAnalyzerPrompt(catKey, tpl);
    }

    function toggleCounselFields() {
      document.getElementById('counselFields').classList.toggle('hidden', !document.getElementById('useCounsel').checked);
    }

    function fillLegalSample(silent = false) {
      const cat = LEGAL_LIBRARY[document.getElementById('legalCat').value];
      const s = cat.sample;
      document.getElementById('legSubject').value = isSkkFocusMode ? '' : s.subject;
      document.getElementById('legNumber').value = isSkkFocusMode ? '' : s.number;
      document.getElementById('legValue').value = isSkkFocusMode ? '' : (s.value || '');
      document.getElementById('legCourt').value = isSkkFocusMode ? '' : cat.defaultCourt;
      document.getElementById('p1Name').value = s.p1Name;
      document.getElementById('p1Id').value = s.p1Id;
      document.getElementById('p1Birth').value = s.p1Birth;
      document.getElementById('p1Religion').value = s.p1Religion;
      document.getElementById('p1Job').value = s.p1Job;
      document.getElementById('p1Edu').value = s.p1Edu;
      document.getElementById('p1Address').value = s.p1Address;
      document.getElementById('p1Contact').value = s.p1Contact;
      document.getElementById('p2Name').value = s.p2Name;
      document.getElementById('p2Id').value = s.p2Id;
      document.getElementById('p2Job').value = s.p2Job;
      document.getElementById('p2Address').value = s.p2Address;

      const hasCounsel = !!s.cName;
      document.getElementById('useCounsel').checked = hasCounsel;
      toggleCounselFields();
      document.getElementById('cName').value = s.cName || '';
      document.getElementById('cKta').value = s.cKta || '';
      document.getElementById('cFirm').value = s.cFirm || '';
      document.getElementById('cAddress').value = s.cAddress || '';

      document.getElementById('legFacts').value = s.facts;
      document.getElementById('legPetitum').value = s.petitum;
      document.getElementById('legExtra').value = s.extra;
      evidenceList = (s.evidence || []).map(x => ({ ...x }));
      renderEvidenceRows();
      if (!silent) {
        generateLegalDoc(true);
        showToast('Contoh kasus berhasil dimuat & disusun!');
      }
    }

    function resetLegalForm() {
      ['legNumber','legSubject','legValue','p1Name','p1Id','p1Birth','p1Religion','p1Job','p1Edu','p1Address','p1Contact','p2Name','p2Id','p2Job','p2Address','cName','cKta','cFirm','cAddress','legFacts','legPetitum','legExtra'].forEach(id => {
        document.getElementById(id).value = '';
      });
      legalRefDocs = []; renderLegalRefList();
      evidenceList = [{ code: 'P-1', title: '', desc: '', stamp: 'Ya' }];
      renderEvidenceRows();
      generateLegalDoc(true);
      showToast('Formulir identitas & perkara dikosongkan.', 'info');
    }


    // Shared real file extractor (PDF.js / Mammoth.js / Tesseract OCR / TXT)
    async function extractTextFromUploadedFile(file, onProgress) {
      const ext = (file.name.split('.').pop() || '').toLowerCase();
      if (['txt','md','csv'].includes(ext)) {
        return { text: (await file.text()).trim(), meta: 'Teks terbaca' };
      }
      if (ext === 'pdf' && typeof pdfjsLib !== 'undefined') {
        pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
        const pdf = await pdfjsLib.getDocument({ data: await file.arrayBuffer() }).promise;
        const pages = [];
        for (let p = 1; p <= pdf.numPages; p++) {
          if (onProgress) onProgress(`Membaca halaman ${p}/${pdf.numPages}...`);
          const pg = await pdf.getPage(p);
          const tc = await pg.getTextContent();
          let lines = [], cur = '', lastY = null;
          for (const it of tc.items) {
            const y = it.transform ? it.transform[5] : null;
            if (lastY !== null && y !== null && Math.abs(y - lastY) > 6) {
              if (cur.trim()) lines.push(cur.trim());
              cur = it.str;
            } else {
              cur += (cur && !cur.endsWith(' ') && !it.str.startsWith(' ') ? ' ' : '') + it.str;
            }
            if (y !== null) lastY = y;
          }
          if (cur.trim()) lines.push(cur.trim());
          pages.push(lines.join('\n'));
        }
        return { text: pages.join('\n\n').trim(), meta: `PDF · ${pdf.numPages} hal` };
      }
      if (ext === 'docx' && typeof mammoth !== 'undefined') {
        const r = await mammoth.extractRawText({ arrayBuffer: await file.arrayBuffer() });
        return { text: (r.value || '').trim(), meta: 'Word (.docx)' };
      }
      if (['jpg','jpeg','png','webp'].includes(ext) && typeof Tesseract !== 'undefined') {
        if (onProgress) onProgress('Menjalankan OCR gambar...');
        const r = await Tesseract.recognize(file, 'ind+eng');
        return { text: (r.data.text || '').trim(), meta: 'OCR Gambar' };
      }
      throw new Error('Format file belum didukung.');
    }

    async function handleLegalRefFiles(fileList) {
      const files = Array.from(fileList || []);
      if (!files.length) return;
      for (const file of files) {
        const id = 'ref_' + Date.now() + '_' + Math.random().toString(36).slice(2, 6);
        legalRefDocs.push({ id, name: file.name, text: '', meta: 'Memproses...', words: 0, loading: true });
        renderLegalRefList();
        try {
          const res = await extractTextFromUploadedFile(file, (msg) => {
            const item = legalRefDocs.find(x => x.id === id);
            if (item) { item.meta = msg; renderLegalRefList(); }
          });
          const item = legalRefDocs.find(x => x.id === id);
          if (item) {
            item.text = res.text;
            item.meta = res.meta;
            item.words = res.text ? res.text.split(/\s+/).length : 0;
            item.loading = false;
          }
          showToast(`Dokumen sumber "${file.name}" siap diolah AI!`);
        } catch (err) {
          legalRefDocs = legalRefDocs.filter(x => x.id !== id);
          showToast(`Gagal membaca "${file.name}": ${err.message}`, 'error');
        }
        renderLegalRefList();
      }
    }

    function removeLegalRefDoc(id) {
      legalRefDocs = legalRefDocs.filter(x => x.id !== id);
      renderLegalRefList();
    }

    function renderLegalRefList() {
      const box = document.getElementById('legalRefList');
      if (!box) return;
      if (!legalRefDocs.length) {
        box.innerHTML = '';
        return;
      }
      syncSrcAnalyzerFileStatus();
      box.innerHTML = legalRefDocs.map(doc => `
        <div class="flex items-center justify-between gap-2 bg-white border border-[#d6d3c4] rounded-lg px-2.5 py-1.5 text-[11px]">
          <div class="min-w-0">
            <p class="font-bold text-[#1c2419] truncate">${escapeHtml(doc.name)}</p>
            <p class="text-[10px] ${doc.loading ? 'text-amber-700' : 'text-emerald-800'}">${escapeHtml(doc.meta)}${doc.loading ? '' : ` · ${doc.words} kata`}</p>
          </div>
          <button type="button" onclick="removeLegalRefDoc('${doc.id}')" class="text-rose-600 font-bold text-sm px-1">×</button>
        </div>
      `).join('');
    }

    async function handleEvidenceFile(idx, inputEl) {
      const file = inputEl.files && inputEl.files[0];
      if (!file || !evidenceList[idx]) return;
      evidenceList[idx].fileName = file.name;
      evidenceList[idx].fileMeta = 'Membaca...';
      renderEvidenceRows();
      try {
        const res = await extractTextFromUploadedFile(file);
        evidenceList[idx].fileText = res.text;
        evidenceList[idx].fileWords = res.text ? res.text.split(/\s+/).length : 0;
        evidenceList[idx].fileMeta = `${res.meta} · ${evidenceList[idx].fileWords} kata`;
        if (!evidenceList[idx].title.trim()) {
          evidenceList[idx].title = file.name.replace(/\.[^.]+$/, '');
        }
        showToast(`Lampiran bukti "${file.name}" berhasil dibaca!`);
      } catch (err) {
        evidenceList[idx].fileName = '';
        evidenceList[idx].fileMeta = '';
        showToast(`Gagal membaca lampiran bukti: ${err.message}`, 'error');
      }
      renderEvidenceRows();
    }

    function clearEvidenceFile(idx) {
      if (!evidenceList[idx]) return;
      evidenceList[idx].fileName = '';
      evidenceList[idx].fileText = '';
      evidenceList[idx].fileMeta = '';
      evidenceList[idx].fileWords = 0;
      renderEvidenceRows();
    }

    function renderEvidenceRows() {
      const box = document.getElementById('evidenceRows');
      box.innerHTML = evidenceList.map((ev, i) => `
        <div class="bg-white p-2 rounded-lg border border-[#d6d3c4] space-y-1.5">
          <div class="grid grid-cols-12 gap-1.5 items-center">
            <input value="${escapeHtml(ev.code)}" onchange="updateEvidence(${i},'code',this.value)" placeholder="P-${i+1}" class="col-span-2 rounded border border-[#d6d3c4] px-1.5 py-1 text-[11px] font-bold text-center">
            <input value="${escapeHtml(ev.title)}" onchange="updateEvidence(${i},'title',this.value)" placeholder="Nama / Jenis Bukti" class="col-span-4 rounded border border-[#d6d3c4] px-1.5 py-1 text-[11px]">
            <input value="${escapeHtml(ev.desc)}" onchange="updateEvidence(${i},'desc',this.value)" placeholder="Keterangan" class="col-span-3 rounded border border-[#d6d3c4] px-1.5 py-1 text-[11px]">
            <select onchange="updateEvidence(${i},'stamp',this.value)" class="col-span-2 rounded border border-[#d6d3c4] px-1 py-1 text-[10px] bg-[#f8f7f2]">
              <option value="Ya" ${ev.stamp==='Ya'?'selected':''}>Meterai</option>
              <option value="Tidak" ${ev.stamp==='Tidak'?'selected':''}>Non-Mtr</option>
            </select>
            <button type="button" onclick="removeEvidenceRow(${i})" class="col-span-1 text-rose-600 font-bold text-xs text-center">×</button>
          </div>
          <div class="flex items-center justify-between gap-2 text-[10px] pl-1">
            <label class="cursor-pointer inline-flex items-center gap-1 px-2 py-0.5 rounded bg-[#f4f6ef] hover:bg-[#e5ebd9] border border-[#c5cdb5] text-[#27351e] font-bold">
              <span>📎 ${ev.fileName ? 'Ganti File' : 'Lampirkan File'}</span>
              <input type="file" accept=".pdf,.docx,.doc,.jpg,.jpeg,.png,.txt,.md" class="hidden" onchange="handleEvidenceFile(${i}, this)">
            </label>
            ${ev.fileName ? `<div class="flex items-center gap-1.5 min-w-0 text-emerald-800 font-semibold"><span class="truncate">✓ ${escapeHtml(ev.fileName)} (${escapeHtml(ev.fileMeta || '')})</span><button type="button" onclick="clearEvidenceFile(${i})" class="text-rose-600 font-bold">×</button></div>` : `<span class="text-slate-400 italic">PDF / DOCX / JPG / TXT (opsional)</span>`}
          </div>
        </div>
      `).join('');
      document.getElementById('legStatEvidence').textContent = evidenceList.filter(x => x.title.trim()).length;
    }
    function addEvidenceRow() {
      const catKey = document.getElementById('legalCat').value;
      const prefix = catKey === 'contract' || catKey === 'agraria' || catKey === 'opinion_upaya' ? 'L' : catKey === 'pn_pidana' ? 'T' : 'P';
      evidenceList.push({ code: `${prefix}-${evidenceList.length + 1}`, title: '', desc: '', stamp: 'Ya' });
      renderEvidenceRows();
    }
    function removeEvidenceRow(i) {
      evidenceList.splice(i, 1);
      renderEvidenceRows();
    }
    function updateEvidence(i, k, v) {
      evidenceList[i][k] = v;
      document.getElementById('legStatEvidence').textContent = evidenceList.filter(x => x.title.trim()).length;
    }

    function applyLegalTypography() {
      const el = document.getElementById('legalPrintArea');
      el.style.fontFamily = document.getElementById('legFont').value;
      el.style.fontSize = document.getElementById('legSize').value + 'pt';
      el.style.lineHeight = document.getElementById('legSpacing').value;
    }

    let extraP1Items = [];
    let extraP2Items = [];
    let extraCounselItems = [];

    function addExtraP1() {
      extraP1Items.push({ name: '', id: '', job: '', addr: '' });
      renderExtraP1();
    }
    function removeExtraP1(idx) {
      extraP1Items.splice(idx, 1);
      renderExtraP1();
      generateLegalDoc(true);
    }
    function updateExtraP1(idx, key, val) {
      if (extraP1Items[idx]) extraP1Items[idx][key] = val;
      generateLegalDoc(true);
    }
    function renderExtraP1() {
      const box = document.getElementById('extraP1List');
      if (!box) return;
      box.innerHTML = extraP1Items.map((it, i) => `
        <div class="rounded-lg bg-white border border-[#c5cdb5] p-2 space-y-1.5">
          <div class="flex items-center justify-between">
            <span class="text-[10px] font-extrabold text-[#27351e]">Pihak I Tambahan #${i + 2}</span>
            <button type="button" onclick="removeExtraP1(${i})" class="text-[10px] font-bold text-rose-600 px-1">✕ Hapus</button>
          </div>
          <div class="grid grid-cols-1 sm:grid-cols-2 gap-1.5">
            <input type="text" value="${escapeHtml(it.name)}" oninput="updateExtraP1(${i},'name',this.value)" placeholder="Nama Lengkap / PT / CV" class="w-full rounded border border-[#d6d3c4] px-2 py-1 text-[11px]">
            <input type="text" value="${escapeHtml(it.id)}" oninput="updateExtraP1(${i},'id',this.value)" placeholder="NIK / No. KTP / NIB" class="w-full rounded border border-[#d6d3c4] px-2 py-1 text-[11px]">
          </div>
          <div class="grid grid-cols-1 sm:grid-cols-2 gap-1.5">
            <input type="text" value="${escapeHtml(it.job)}" oninput="updateExtraP1(${i},'job',this.value)" placeholder="Pekerjaan / Jabatan" class="w-full rounded border border-[#d6d3c4] px-2 py-1 text-[11px]">
            <input type="text" value="${escapeHtml(it.addr)}" oninput="updateExtraP1(${i},'addr',this.value)" placeholder="Alamat lengkap" class="w-full rounded border border-[#d6d3c4] px-2 py-1 text-[11px]">
          </div>
        </div>
      `).join('');
    }

    function addExtraP2() {
      extraP2Items.push({ name: '', id: '', addr: '' });
      renderExtraP2();
    }
    function removeExtraP2(idx) {
      extraP2Items.splice(idx, 1);
      renderExtraP2();
      generateLegalDoc(true);
    }
    function updateExtraP2(idx, key, val) {
      if (extraP2Items[idx]) extraP2Items[idx][key] = val;
      generateLegalDoc(true);
    }
    function renderExtraP2() {
      const box = document.getElementById('extraP2List');
      if (!box) return;
      box.innerHTML = extraP2Items.map((it, i) => `
        <div class="rounded-lg bg-white border border-[#c5cdb5] p-2 space-y-1.5">
          <div class="flex items-center justify-between">
            <span class="text-[10px] font-extrabold text-[#27351e]">Pihak II Tambahan #${i + 2}</span>
            <button type="button" onclick="removeExtraP2(${i})" class="text-[10px] font-bold text-rose-600 px-1">✕ Hapus</button>
          </div>
          <div class="grid grid-cols-1 sm:grid-cols-2 gap-1.5">
            <input type="text" value="${escapeHtml(it.name)}" oninput="updateExtraP2(${i},'name',this.value)" placeholder="Nama Lengkap / Badan Hukum" class="w-full rounded border border-[#d6d3c4] px-2 py-1 text-[11px]">
            <input type="text" value="${escapeHtml(it.id)}" oninput="updateExtraP2(${i},'id',this.value)" placeholder="NIK / Jabatan / Identitas" class="w-full rounded border border-[#d6d3c4] px-2 py-1 text-[11px]">
          </div>
          <input type="text" value="${escapeHtml(it.addr)}" oninput="updateExtraP2(${i},'addr',this.value)" placeholder="Alamat lengkap Pihak II" class="w-full rounded border border-[#d6d3c4] px-2 py-1 text-[11px]">
        </div>
      `).join('');
    }

    function addExtraCounsel() {
      extraCounselItems.push({ name: '', kta: '' });
      renderExtraCounsel();
    }
    function removeExtraCounsel(idx) {
      extraCounselItems.splice(idx, 1);
      renderExtraCounsel();
      generateLegalDoc(true);
    }
    function updateExtraCounsel(idx, key, val) {
      if (extraCounselItems[idx]) extraCounselItems[idx][key] = val;
      generateLegalDoc(true);
    }
    function renderExtraCounsel() {
      const box = document.getElementById('extraCounselList');
      if (!box) return;
      box.innerHTML = extraCounselItems.map((it, i) => `
        <div class="flex items-center gap-1.5">
          <span class="text-[10px] font-bold text-amber-950 w-4 shrink-0">${i + 2}.</span>
          <input type="text" value="${escapeHtml(it.name)}" oninput="updateExtraCounsel(${i},'name',this.value)" placeholder="Nama Advokat &amp; Gelar (S.H., M.H.)" class="flex-1 rounded border border-amber-200 bg-white px-2 py-1 text-[11px]">
          <input type="text" value="${escapeHtml(it.kta)}" oninput="updateExtraCounsel(${i},'kta',this.value)" placeholder="KTA / NIA" class="w-28 rounded border border-amber-200 bg-white px-2 py-1 text-[11px]">
          <button type="button" onclick="removeExtraCounsel(${i})" class="px-1.5 py-1 text-rose-600 text-[10px] font-bold">✕</button>
        </div>
      `).join('');
    }

    async function compressImageForOcr(file, maxDim = 1280, quality = 0.78) {
      return new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onerror = () => reject(new Error('Gagal membaca file gambar.'));
        reader.onload = () => {
          const img = new Image();
          img.onerror = () => {
            const parts = String(reader.result || '').split(',');
            resolve({ mime: (parts[0].match(/:(.*?);/) || [])[1] || 'image/jpeg', b64: parts[1] || '' });
          };
          img.onload = () => {
            let { width, height } = img;
            if (width > maxDim || height > maxDim) {
              const scale = maxDim / Math.max(width, height);
              width = Math.round(width * scale);
              height = Math.round(height * scale);
            }
            const canvas = document.createElement('canvas');
            canvas.width = width;
            canvas.height = height;
            const ctx = canvas.getContext('2d');
            ctx.fillStyle = '#ffffff';
            ctx.fillRect(0, 0, width, height);
            ctx.drawImage(img, 0, 0, width, height);
            const dataUrl = canvas.toDataURL('image/jpeg', quality);
            const b64 = dataUrl.split(',')[1] || '';
            resolve({ mime: 'image/jpeg', b64 });
          };
          img.src = reader.result;
        };
        reader.readAsDataURL(file);
      });
    }

    async function discoverVisionModels(apiKey) {
      const fallback = ['gemini-3.8-flash', 'gemini-2.5-flash-lite', 'gemini-2.5-flash', 'gemini-flash-latest'];
      try {
        const ctrl = new AbortController();
        const tid = setTimeout(() => ctrl.abort(), 5000);
        const res = await fetch(`https://generativelanguage.googleapis.com/v1beta/models?key=${encodeURIComponent(apiKey)}`, {
          signal: ctrl.signal,
          headers: { 'x-goog-api-key': apiKey }
        });
        clearTimeout(tid);
        if (res.ok) {
          const data = await res.json();
          const avail = (data.models || [])
            .filter(m => (m.supportedGenerationMethods || []).includes('generateContent') && /gemini/i.test(m.name || ''))
            .map(m => m.name.replace(/^models\//, ''))
            .filter(n => !/embedding|tts|imagen|veo|audio|gemini-1\.|gemini-2\.0|thinking/i.test(n));
          const lite = avail.filter(n => /flash-lite/i.test(n)).reverse();
          const flash = avail.filter(n => /flash/i.test(n) && !/flash-lite/i.test(n)).reverse();
          const combined = [...new Set([...lite, ...flash])];
          if (combined.length) return combined.slice(0, 4);
        }
      } catch (_) {}
      return fallback;
    }

    async function scanKtpToParty(files, target) {
      const file = files && files[0];
      if (!file) return;
      const stEl = document.getElementById(target === 'p1' ? 'p1KtpStatus' : 'p2KtpStatus');
      const setStatus = (msg, cls) => {
        if (!stEl) return;
        stEl.classList.remove('hidden');
        stEl.className = 'text-[10px] font-semibold rounded-lg px-2.5 py-1.5 ' + cls;
        stEl.textContent = msg;
      };
      const key = getAiKey();
      if (!key) {
        setStatus('⚠ Masukkan Gemini API Key di tombol AI Engine untuk scan KTP otomatis.', 'bg-amber-50 border border-amber-200 text-amber-900');
        openAiModal();
        showToast('Masukkan Gemini API Key untuk fitur Foto/Scan KTP otomatis.', 'warn');
        return;
      }
      const t0 = Date.now();
      let activeLabel = 'Mengompres foto';
      setStatus('⚡ Mengompres foto KTP agar proses cepat...', 'bg-slate-100 border border-slate-200 text-slate-700');
      const tick = setInterval(() => {
        const sec = Math.floor((Date.now() - t0) / 1000);
        setStatus(`⚡ ${activeLabel}... (${sec} dtk)`, 'bg-slate-100 border border-slate-200 text-slate-700');
      }, 1000);

      try {
        const { mime, b64 } = await compressImageForOcr(file, 1280, 0.78);
        if (!b64) throw new Error('Foto KTP gagal diproses.');

        let cached = '';
        try { cached = localStorage.getItem(DOELPRO_FAST_MODEL_KEY) || ''; } catch (_) {}
        if (/gemini-1\.|gemini-2\.0/i.test(cached)) cached = '';

        let candidates = cached ? [cached] : [];
        let discovered = false;
        const prompt = 'Baca foto KTP Indonesia ini. Kembalikan HANYA objek JSON valid: {"nama":"","nik":"","ttl":"Kota, DD Bulan YYYY","agama":"","pekerjaan":"","alamat":"Alamat lengkap RT/RW Kel/Desa Kec Kota/Kab"}. Kosongkan string jika tidak terbaca.';

        const tryVision = async (model, useNoThinking) => {
          activeLabel = `Membaca KTP (${model})`;
          const ctrl = new AbortController();
          const timer = setTimeout(() => ctrl.abort(), 12000);
          const genCfg = { temperature: 0, maxOutputTokens: 512, responseMimeType: 'application/json' };
          if (useNoThinking) genCfg.thinkingConfig = { thinkingBudget: 0 };
          try {
            const resp = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent?key=${encodeURIComponent(key)}`, {
              method: 'POST',
              headers: { 'Content-Type': 'application/json', 'x-goog-api-key': key },
              signal: ctrl.signal,
              body: JSON.stringify({
                contents: [{ parts: [{ text: prompt }, { inline_data: { mime_type: mime, data: b64 } }] }],
                generationConfig: genCfg
              })
            });
            clearTimeout(timer);
            const j = await resp.json().catch(() => ({}));
            if (!resp.ok) {
              const msg = (j.error && j.error.message) || ('HTTP ' + resp.status);
              return { ok: false, status: resp.status, error: msg };
            }
            const txt = (j.candidates && j.candidates[0] && j.candidates[0].content && j.candidates[0].content.parts && j.candidates[0].content.parts[0] && j.candidates[0].content.parts[0].text) || '';
            const m = txt.replace(/```json|```/gi, '').match(/\{[\s\S]*\}/);
            if (!m) return { ok: false, status: 200, error: 'Respon AI tidak berformat JSON.' };
            return { ok: true, parsed: JSON.parse(m[0]), model };
          } catch (err) {
            clearTimeout(timer);
            return { ok: false, status: 0, error: err.name === 'AbortError' ? 'Timeout (>12 dtk)' : (err.message || 'Gagal jaringan') };
          }
        };

        let parsed = null;
        let lastErr = '';
        let idx = 0;
        while (!parsed) {
          if (idx >= candidates.length) {
            if (discovered) break;
            activeLabel = 'Mencari model AI tercepat';
            const more = await discoverVisionModels(key);
            candidates = [...candidates, ...more.filter(m => !candidates.includes(m))];
            discovered = true;
            if (idx >= candidates.length) break;
          }
          const model = candidates[idx++];
          let r = await tryVision(model, true);
          if (!r.ok && /thinking|budget|unknown field/i.test(r.error || '')) {
            r = await tryVision(model, false);
          }
          if (r.ok) {
            parsed = r.parsed;
            try { localStorage.setItem(DOELPRO_FAST_MODEL_KEY, r.model); } catch (_) {}
            break;
          }
          lastErr = r.error;
          if (model === cached && (r.status === 404 || /no longer available|not found/i.test(r.error || ''))) {
            try { localStorage.removeItem(DOELPRO_FAST_MODEL_KEY); } catch (_) {}
          }
        }
        clearInterval(tick);
        if (!parsed) throw new Error(lastErr || 'Data KTP tidak terbaca.');

        const setVal = (id, val) => { const el = document.getElementById(id); if (el && val) el.value = String(val).trim(); };
        if (target === 'p1') {
          setVal('p1Name', parsed.nama);
          setVal('p1Id', parsed.nik);
          setVal('p1Birth', parsed.ttl);
          setVal('p1Religion', parsed.agama);
          setVal('p1Job', parsed.pekerjaan);
          setVal('p1Address', parsed.alamat);
        } else {
          setVal('p2Name', parsed.nama);
          setVal('p2Id', parsed.nik);
          setVal('p2Job', parsed.pekerjaan);
          setVal('p2Address', parsed.alamat);
        }
        const totalSec = ((Date.now() - t0) / 1000).toFixed(1);
        setStatus(`✓ KTP terbaca dalam ${totalSec} dtk & terisi otomatis: ${parsed.nama || '(nama tidak terbaca)'}`, 'bg-emerald-50 border border-emerald-200 text-emerald-900');
        generateLegalDoc(true);
        showToast(`Data KTP ${target === 'p1' ? 'Pihak I' : 'Pihak II'} berhasil diisi (${totalSec} dtk)!`);
      } catch (err) {
        clearInterval(tick);
        setStatus(`⚠ Gagal membaca KTP: ${err.message}`, 'bg-rose-50 border border-rose-200 text-rose-800');
        showToast('Gagal scan KTP — pastikan foto jelas & koneksi stabil.', 'error');
      }
    }

    function gatherLegalData() {
      const cat = LEGAL_LIBRARY[document.getElementById('legalCat').value];
      const tpl = cat.templates.find(t => t.id === document.getElementById('legalTpl').value) || cat.templates[0];
      return {
        cat, tpl,
        city: document.getElementById('legCity').value.trim() || (document.getElementById('useBlangkoMode').checked ? '................' : '[Kota Pembuatan]'),
        dateText: formatDateId(document.getElementById('legDate').value),
        number: document.getElementById('legNumber').value.trim(),
        court: isSkkFocusMode
          ? ((document.getElementById('skkCourtInput') && document.getElementById('skkCourtInput').value.trim()) || document.getElementById('legCourt').value.trim())
          : (document.getElementById('legCourt').value.trim() || cat.defaultCourt),
        subject: document.getElementById('legSubject').value.trim() || tpl.name.replace(/^\d+\.\s*/, ''),
        value: Number(document.getElementById('legValue').value) || 0,
        p1: {
          name: [document.getElementById('p1Name').value.trim(), ...extraP1Items.map(x => x.name.trim())].filter(Boolean).join('; ') || (document.getElementById('useBlangkoMode').checked ? '........................................' : `[Nama ${cat.p1Role}]`),
          id: document.getElementById('p1Id').value.trim(),
          birth: document.getElementById('p1Birth').value.trim(),
          religion: document.getElementById('p1Religion').value.trim(),
          job: document.getElementById('p1Job').value.trim(),
          edu: document.getElementById('p1Edu').value.trim(),
          address: document.getElementById('p1Address').value.trim() || '[Alamat Lengkap]',
          contact: document.getElementById('p1Contact').value.trim()
        },
        p2: {
          name: [document.getElementById('p2Name').value.trim(), ...extraP2Items.map(x => x.name.trim())].filter(Boolean).join('; ') || (document.getElementById('useBlangkoMode').checked ? '........................................' : `[Nama ${cat.p2Role}]`),
          id: document.getElementById('p2Id').value.trim(),
          job: document.getElementById('p2Job').value.trim(),
          address: document.getElementById('p2Address').value.trim() || '[Alamat Lengkap]'
        },
        useCounsel: document.getElementById('useCounsel').checked && !!document.getElementById('cName').value.trim(),
        counsel: {
          name: document.getElementById('cName').value.trim(),
          kta: [document.getElementById('cKta').value.trim(), ...extraCounselItems.map(x => x.kta.trim())].filter(Boolean).join('; '),
          firm: document.getElementById('cFirm').value.trim(),
          poaDate: formatDateId(document.getElementById('cPoaDate').value),
          address: document.getElementById('cAddress').value.trim()
        },
        facts: document.getElementById('legFacts').value.trim().split(/\r?\n/).map(s => s.trim()).filter(Boolean),
        petitum: document.getElementById('legPetitum').value.trim().split(/\r?\n/).map(s => s.trim()).filter(Boolean),
        extra: document.getElementById('legExtra').value.trim(),
        evidence: evidenceList.filter(x => x.title.trim())
      };
    }

    function idRow(label, val) {
      if (!val) return '';
      return `<tr><td style="width:28%;"><strong>${escapeHtml(label)}</strong></td><td style="width:3%;">:</td><td>${escapeHtml(val)}</td></tr>`;
    }


    /* ==================== REAL MASTER DRIVE TEMPLATE BUILDERS (v5.1) ====================
       Wording, sections, clauses, legal articles, checklists & signature blocks are pulled
       directly from the actual .docx/.doc master files in Google Drive folder:
       1aINoThTXGNRXHASZ2hU0ji2qo1oeQz2Y (SURAT PRAKTEK PERSIDANGAN LENGKAP)
    ===================================================================================== */
    function renderLinesAsOl(arr, fallback) {
      if (!arr || !arr.length) return `<p><em>${fallback}</em></p>`;
      return `<ol>${arr.map(x => `<li>${escapeHtml(x)}</li>`).join('')}</ol>`;
    }

    function renderMasterDocumentHtml(d) {
      const e = escapeHtml;
      const valRp = d.value > 0 ? formatRp(d.value) : 'Rp ....................';
      const counselIntro = d.useCounsel
        ? `<p>${e(d.counsel.name)}${d.counsel.kta ? ` (KTA/NIA: ${e(d.counsel.kta)})` : ''}, Pengacara/Advokat/Penasehat Hukum pada <strong>${e(d.counsel.firm || 'Kantor Hukum')}</strong>, berkantor di ${e(d.counsel.address || d.city)}, berdasarkan Surat Kuasa Khusus tertanggal ${e(d.counsel.poaDate)}, bertindak untuk dan atas nama serta mewakili:</p>`
        : `<p>Yang bertanda tangan di bawah ini:</p>`;

      const p1Tbl = `<table class="no-border">${idRow('Nama Lengkap', d.p1.name)}${idRow('NIK / Identitas', d.p1.id)}${idRow('Tempat / Tgl Lahir', d.p1.birth)}${idRow('Agama', d.p1.religion)}${idRow('Pekerjaan / Jabatan', d.p1.job)}${idRow('Pendidikan', d.p1.edu)}${idRow('Alamat Lengkap', d.p1.address)}${idRow('No. Telepon / Email', d.p1.contact)}</table>`;
      const p2Tbl = `<table class="no-border">${idRow('Nama / Badan Hukum', d.p2.name)}${idRow('NIK / Identitas', d.p2.id)}${idRow('Pekerjaan / Kedudukan', d.p2.job)}${idRow('Alamat Lengkap', d.p2.address)}</table>`;
      const evTbl = d.evidence.length
        ? `<table><thead><tr><th style="width:10%;text-align:center;">Nomor</th><th style="width:45%;">Alat Bukti / Dokumen</th><th style="width:20%;text-align:center;">Kode Bukti</th><th style="width:25%;">Keterangan / Meterai</th></tr></thead><tbody>${d.evidence.map((ev,i) => `<tr><td style="text-align:center;">${i+1}</td><td>${e(ev.title)}</td><td style="text-align:center;"><strong>${e(ev.code)}</strong></td><td>${e(ev.desc || '-')} (${e(ev.stamp === 'Ya' ? 'Bermeterai' : 'Non-Meterai')})</td></tr>`).join('')}</tbody></table>`
        : '';

      const tid = d.tpl.id;

      // 1. PN PERDATA — GUGATAN PMH (Master: 1. Gugatan Perbuatan Melawan Hukum.docx)
      if (tid === 'pmh') {
        return `
          <p style="text-align:right;">${e(d.city)}, ${e(d.dateText)}</p>
          <table class="no-border">
            ${d.number ? idRow('Nomor', d.number) : ''}
            ${idRow('Perihal', d.subject || 'Gugatan Perbuatan Melawan Hukum')}
            ${idRow('Lampiran', d.useCounsel ? 'Surat Kuasa Khusus' : (d.evidence.length ? `${d.evidence.length} berkas` : '-'))}
          </table>
          <p>Kepada Yang Terhormat:<br><strong>Ketua ${e(d.court)}</strong><br>di ${e(d.city)}</p>
          <p>Dengan Hormat,</p>
          ${counselIntro}
          ${p1Tbl}
          <p>Yang selanjutnya mohon disebut sebagai <strong>PENGGUGAT</strong>.</p>
          <p>Dengan ini mengajukan gugatan melawan:</p>
          ${p2Tbl}
          <p>Yang selanjutnya disebut sebagai <strong>TERGUGAT</strong>.</p>
          <p>Adapun mengenai duduk perkaranya adalah sebagai berikut:</p>
          ${renderLinesAsOl(d.facts, 'Isi kronologi fakta & unsur Perbuatan Melawan Hukum (Pasal 1365 KUHPerdata)...')}
          <p>Bahwa akibat perbuatan Tergugat tersebut di atas yang mengakibatkan Penggugat menderita kerugian karena tidak dapat menikmati apa yang menjadi haknya, maka berdasarkan ketentuan <strong>Pasal 1365 KUHPerdata</strong>, Tergugat wajib membayar ganti rugi${d.value > 0 ? ` sebesar <strong>${valRp}</strong>` : ''}.</p>
          ${d.extra ? `<p>Bahwa ${e(d.extra)}</p>` : `<p>Bahwa mengingat adanya kekhawatiran Tergugat akan mengalihkan objek sengketa, maka dapat kiranya Pengadilan meletakkan sita jaminan (<em>conservatoir beslag / revindikatoir beslag</em>) atas objek sengketa tersebut.</p>`}
          <p>Bahwa karena gugatan Penggugat ini didasarkan pada bukti-bukti yang autentik sebagaimana disyaratkan oleh <strong>Pasal 180 HIR</strong>, maka dapat kiranya dijatuhkan putusan yang dapat dijalankan terlebih dahulu (<em>uitvoerbaar bij voorraad</em>) walaupun ada bantahan, banding, ataupun kasasi.</p>
          ${evTbl ? `<h3>Bukti Awal / Lampiran:</h3>${evTbl}` : ''}
          <p>Maka, berdasarkan hal-hal yang terurai pada posita di atas, dapat kiranya Pengadilan menjatuhkan putusan sebagai berikut:</p>
          <h3>PRIMAIR</h3>
          ${renderLinesAsOl(d.petitum, 'Menerima dan mengabulkan gugatan Penggugat seluruhnya;')}
          <h3>SUBSIDAIR</h3>
          <p>Seandainya Pengadilan berpendapat lain, mohon putusan yang seadil-adilnya (<em>ex aequo et bono</em>).</p>
          <p style="text-align:right;margin-top:24px;">Hormat Kami,<br>${e(d.useCounsel ? 'Kuasa Hukum Penggugat' : 'Penggugat')},<br><br><br><br><br><br><strong><u>${e(d.useCounsel ? d.counsel.name : d.p1.name)}</u></strong></p>`;
      }

      // 2. PN PERDATA — GUGATAN WANPRESTASI (Master: 2. Gugatan Inkar Janji.docx)
      if (tid === 'wanprestasi' || tid === 'hutang') {
        return `
          <p style="text-align:right;">${e(d.city)}, ${e(d.dateText)}</p>
          <table class="no-border">${d.number ? idRow('Nomor', d.number) : ''}${idRow('Perihal', d.subject)}</table>
          <p>Kepada Yang Terhormat:<br><strong>Ketua ${e(d.court)}</strong><br>di ${e(d.city)}</p>
          <p>Dengan Hormat,</p>
          ${counselIntro}
          ${p1Tbl}
          <p>Dalam hal ini ${d.useCounsel ? 'telah memilih tempat kediaman hukum (domisili) di kantor kuasanya tersebut di atas ' : ''}hendak menandatangani dan memajukan surat gugat ini, selanjutnya akan disebut <strong>PENGGUGAT</strong>.</p>
          <p>Dengan ini Penggugat hendak mengajukan gugatan terhadap:</p>
          ${p2Tbl}
          <p>Selanjutnya akan disebut <strong>TERGUGAT</strong>.</p>
          <p>Adapun mengenai duduk persoalannya adalah sebagai berikut:</p>
          ${renderLinesAsOl(d.facts, 'Uraikan perjanjian, nilai kontrak, kewajiban jatuh tempo, dan somasi...')}
          <p>Bahwa atas kelalaian Tergugat tersebut, oleh Penggugat telah dilakukan teguran-teguran dan memberikan somasi kepada Tergugat, akan tetapi Tergugat tidak mengindahkannya sehingga telah terjadi <strong>wanprestasi (ingkar janji)</strong>${d.value > 0 ? ` dengan nilai kerugian sebesar <strong>${valRp}</strong>` : ''}.</p>
          ${d.extra ? `<p>Bahwa ${e(d.extra)}</p>` : ''}
          ${evTbl ? `<h3>Bukti / Rincian Pembayaran:</h3>${evTbl}` : ''}
          <p>Maka berdasarkan segala apa yang terurai di atas, Penggugat mohon dengan hormat sudilah kiranya ${e(d.court)} berkenan memutuskan:</p>
          <h3>PRIMAIR :</h3>
          ${renderLinesAsOl(d.petitum, 'Menerima dan mengabulkan gugatan Penggugat seluruhnya;')}
          <h3>SUBSIDAIR :</h3>
          <p>Seandainya Pengadilan berpendapat lain, mohon putusan yang seadil-adilnya (<em>ex aequo et bono</em>).</p>
          <p style="text-align:right;margin-top:24px;">Hormat Kami,<br>${e(d.useCounsel ? 'Kuasa Hukum Penggugat' : 'Penggugat')},<br><br><br><br><br><br><strong><u>${e(d.useCounsel ? d.counsel.name : d.p1.name)}</u></strong></p>`;
      }

      // 3. PN PERDATA — INVENTARIS ALAT BUKTI (Master: 7. Inventaris Alat Bukti.docx)
      if (tid === 'alat_bukti') {
        return `
          <h1 style="text-align:center;">INVENTARIS ALAT BUKTI</h1>
          <p style="text-align:right;">${e(d.city)}, ${e(d.dateText)}</p>
          <table class="no-border">${idRow('PERIHAL', d.subject || 'Alat Bukti Penggugat dalam Perkara Perdata')}${idRow('Nomor', d.number || '..../Pdt.G/2026/PN....')}</table>
          <p>Kepada Yth.<br><strong>Majelis Hakim ${e(d.court)}</strong><br>di ${e(d.city)}</p>
          <p>Dengan hormat,</p>
          <p>Perkenankanlah bersama ini <strong>${e(d.p1.name)}</strong> (${e(d.cat.p1Role)}) melawan <strong>${e(d.p2.name)}</strong> (${e(d.cat.p2Role)}) menyampaikan Daftar Bukti dalam perkara perdata Nomor: <strong>${e(d.number || '....................')}</strong>, sebagai berikut:</p>
          ${evTbl || '<p><em>Tambahkan daftar alat bukti pada panel kiri.</em></p>'}
          ${d.facts.length ? `<h3>Keterangan Tambahan:</h3>${renderLinesAsOl(d.facts, '')}` : ''}
          <p>Adapun seluruh dokumen-dokumen tertulis yang kami ajukan tersebut di atas telah lunas bea meterai dengan cara pemeteraian di kantor pos sebagaimana ditentukan ketentuan Bea Meterai yang berlaku (UU No. 10 Tahun 2020 tentang Bea Meterai).</p>
          <p style="text-align:right;margin-top:24px;">Hormat Kami,<br>${e(d.useCounsel ? 'Kuasa Hukum Penggugat' : 'Penggugat')},<br><br><br><br><br><br><strong><u>${e(d.useCounsel ? d.counsel.name : d.p1.name)}</u></strong></p>`;
      }

      // 4. MASTER SURAT KUASA KHUSUS (Format Autentik Advokat / MK RI — Multi Pemberi & Multi Penerima Kuasa)
      if (tid === 'sk_pidana' || tid === 'tun_sk') {
        const skkVarKey = (document.getElementById('skkVariant') && document.getElementById('skkVariant').value) || (tid === 'tun_sk' ? 'ptun' : 'perdata');
        const skkClauseMode = (document.getElementById('skkExtraClauses') && document.getElementById('skkExtraClauses').value) || 'full';
        const vObj = SKK_VARIANTS[skkVarKey] || SKK_VARIANTS.perdata;

        const grantors = (isSkkFocusMode && skkGrantors.length) ? skkGrantors : [{
          name: d.p1.name, ttl: d.p1.birth, gender: '-', religion: d.p1.religion, job: d.p1.job, nat: 'Indonesia', addr: d.p1.address
        }];
        const advocates = (isSkkFocusMode && skkAdvocates.length) ? skkAdvocates : [{
          name: d.useCounsel ? d.counsel.name : d.p2.name,
          kta: d.useCounsel ? d.counsel.kta : d.p2.id
        }];
        const firmName = (document.getElementById('skkFirmName') && document.getElementById('skkFirmName').value.trim()) || (d.useCounsel ? d.counsel.firm : 'Kantor Hukum / Advokat');
        const firmAddr = (document.getElementById('skkFirmAddr') && document.getElementById('skkFirmAddr').value.trim()) || (d.useCounsel ? d.counsel.address : d.city);
        const capTxt = (document.getElementById('skkCapacity') && document.getElementById('skkCapacity').value.trim()) || '';
        const customScope = (document.getElementById('skkCustomScope') && document.getElementById('skkCustomScope').value.trim()) || '';

        const pluralGrantor = grantors.length > 1 ? 'Para Pemberi Kuasa' : 'Pemberi Kuasa';
        const grantorBlocks = grantors.map((g, i) => `
          <table class="no-border" style="margin-bottom:6px;">
            <tr><td style="width:20px;vertical-align:top;font-weight:700;">${i + 1}.</td><td style="width:155px;vertical-align:top;">Nama</td><td style="width:12px;vertical-align:top;">:</td><td style="vertical-align:top;"><strong>${e((g.name || '................................').toUpperCase())}</strong></td></tr>
            <tr><td></td><td>Tempat/Tanggal Lahir</td><td>:</td><td>${e(g.ttl || '-')}</td></tr>
            <tr><td></td><td>Jenis Kelamin</td><td>:</td><td>${e(g.gender || '-')}</td></tr>
            <tr><td></td><td>Agama</td><td>:</td><td>${e(g.religion || '-')}</td></tr>
            <tr><td></td><td>Pekerjaan</td><td>:</td><td>${e(g.job || '-')}</td></tr>
            <tr><td></td><td>Kewarganegaraan</td><td>:</td><td>${e(g.nat || 'Indonesia')}</td></tr>
            <tr><td></td><td>Alamat</td><td>:</td><td>${e(g.addr || '-')}</td></tr>
          </table>
        `).join('');

        const advListHtml = `<div style="text-align:center;margin:10px 0;">${advocates.map((a) => `<p style="text-align:center;margin:3px 0;"><strong>${e((a.name || '................................').toUpperCase())}</strong>${a.kta ? ` <span style="font-weight:400;font-size:0.88em;">(NIA/KTA: ${e(a.kta)})</span>` : ''}</p>`).join('')}</div>`;

        const clauseText = skkClauseMode === 'full'
          ? `Demikian surat kuasa ini diberikan dengan <strong>Hak Substitusi</strong> (<em>recht van substitutie</em>), <strong>Hak Retensi</strong> (<em>recht van retentie</em>) sesuai Pasal 1812 KUHPerdata, dan melakukan segala upaya dan tindakan hukum hingga tingkat <strong>Banding, Kasasi, dan Peninjauan Kembali (PK)</strong> guna kepentingan <strong>${pluralGrantor.toUpperCase()}</strong>.`
          : skkClauseMode === 'sub_ret'
          ? `Demikian surat kuasa ini diberikan dengan <strong>Hak Substitusi</strong> (<em>recht van substitutie</em>) dan <strong>Hak Retensi</strong> (<em>recht van retentie</em>) guna kepentingan <strong>${pluralGrantor.toUpperCase()}</strong>.`
          : `Demikian surat kuasa ini diberikan dengan <strong>Hak Substitusi</strong> (<em>recht van substitutie</em>) guna kepentingan <strong>${pluralGrantor.toUpperCase()}</strong>.`;

        const recvSigHtml = advocates.map(a => `<div style="margin-bottom:14px;padding:0 12px;"><div style="height:62px;"></div><strong><u>${e(a.name || '................................')}</u></strong></div>`).join('');
        const grantSigHtml = grantors.map((g, i) => `<div style="margin-bottom:14px;padding:0 12px;">${i === 0 ? `<div style="height:62px;display:flex;align-items:center;justify-content:center;"><span style="font-size:0.75em;color:#475569;border:1px dashed #64748b;padding:4px 10px;">Meterai Rp 10.000</span></div>` : `<div style="height:62px;"></div>`}<strong><u>${e(g.name || '................................')}</u></strong></div>`).join('');

        return `
          <h1 style="text-align:center;text-decoration:underline;margin-top:4px;margin-bottom:0;line-height:1.15;">SURAT KUASA KHUSUS</h1>
          <p style="text-align:center;font-size:0.92em;margin-top:2px;margin-bottom:12px;line-height:1.2;">Nomor : <strong>${e((document.getElementById('skkNumberInput') && document.getElementById('skkNumberInput').value.trim()) || d.number || '001/SKK/ADV/' + toRomanMonth(new Date().getMonth() + 1) + '/' + new Date().getFullYear())}</strong></p>
          <p>Yang bertanda tangan di bawah ini :</p>
          ${grantorBlocks}
          ${capTxt ? `<p>Dalam hal ini bertindak dalam kapasitasnya sebagai ${e(capTxt)}, untuk selanjutnya disebut sebagai <strong>"${pluralGrantor}"</strong>.</p>` : `<p>Untuk selanjutnya disebut sebagai <strong>"${pluralGrantor}"</strong>.</p>`}
          <p>Dalam hal ini memilih domisili hukum di kantor kuasanya yang akan disebut di bawah ini, menerangkan bahwa dengan surat kuasa ini, ${pluralGrantor} memberikan Kuasa Penuh kepada:</p>
          ${advListHtml}
          <p><strong>${advocates.length > 1 ? 'PARA ADVOKAT &amp; KONSULTAN HUKUM' : 'ADVOKAT &amp; KONSULTAN HUKUM'}</strong> pada <strong>${e(firmName)}</strong> yang beralamat di ${e(firmAddr)}, dalam hal ini masing-masing dapat bertindak baik sendiri-sendiri maupun bersama-sama yang selanjutnya disebut sebagai <strong>"Penerima Kuasa"</strong>.</p>
          <p style="text-align:center;letter-spacing:0.22em;margin:12px 0;"><strong>------------------- K H U S U S -------------------</strong></p>
          <p>Untuk mewakili / mendampingi dan membela seluruh kepentingan ${pluralGrantor}:</p>
          <ul>
            ${customScope ? `<li>${e(customScope)}</li>` : `<li>${e(vObj.scope(d))}</li>`}
            ${vObj.powers(d).map(pw => `<li>${e(pw)}</li>`).join('')}
          </ul>
          <p>${clauseText}</p>
          <p style="text-align:center;margin-top:16px;">${e(d.city)}, ${e(d.dateText)}</p>
          <table class="no-border sig-grid" style="margin-top:12px;width:100%;border-collapse:collapse;">
            <tr>
              <td style="width:50%;text-align:center;vertical-align:top;padding:4px 18px;"><strong>Yang diberi Kuasa,</strong>${recvSigHtml}</td>
              <td style="width:50%;text-align:center;vertical-align:top;padding:4px 18px;"><strong>Yang memberi Kuasa,</strong>${grantSigHtml}</td>
            </tr>
          </table>`;
      }

      // 5. CONTRACT DRAFTING — PKS / MoA (Master: Salinan PERJANJIAN KERJASAMA (PKS).docx)
      if (tid === 'pks' || tid === 'mou') {
        const titleTxt = tid === 'mou' ? 'NOTA KESEPAHAMAN (MEMORANDUM OF UNDERSTANDING)' : 'MEMORANDUM OF AGREEMENT / PERJANJIAN PELAKSANAAN KERJA SAMA';
        return `
          <div style="text-align:center;border-bottom:3px double #182214;padding-bottom:10px;margin-bottom:14px;">
            <h1>${titleTxt}</h1>
            <p style="text-align:center;">Nomor: <strong>${e(d.number || '.../PKS/2026')}</strong></p>
          </div>
          <p>Pada hari ini, bertempat di <strong>${e(d.city)}</strong>, tanggal <strong>${e(d.dateText)}</strong>, telah dibuat dan ditandatangani Perjanjian ini oleh dan antara:</p>
          <h3>I. PIHAK PERTAMA</h3>
          ${p1Tbl}
          <p>Bertindak untuk dan atas nama tersebut, selanjutnya disebut <strong>"PIHAK PERTAMA"</strong>.</p>
          <h3>II. PIHAK KEDUA</h3>
          ${p2Tbl}
          <p>Bertindak untuk dan atas nama tersebut, selanjutnya disebut <strong>"PIHAK KEDUA"</strong>.</p>
          <p>PIHAK PERTAMA dan PIHAK KEDUA secara bersama-sama selanjutnya disebut <strong>"PARA PIHAK"</strong>. PARA PIHAK terlebih dahulu menerangkan:</p>
          <h2>MENIMBANG</h2>
          <ol>
            <li>bahwa PIHAK PERTAMA memiliki kompetensi, pengalaman, sumber daya, dan kapasitas terkait objek kerja sama;</li>
            <li>bahwa PIHAK KEDUA memiliki kompetensi, pengalaman, sumber daya, dan kapasitas untuk melaksanakan objek kerja sama;</li>
            <li>bahwa PARA PIHAK sepakat melaksanakan kerja sama berdasarkan prinsip itikad baik, profesionalitas, transparansi, akuntabilitas, dan kepatuhan hukum.</li>
          </ol>
          <h2>PASAL 1 — DEFINISI &amp; OBJEK PERJANJIAN</h2>
          <p>Objek Perjanjian adalah: <strong>${e(d.subject)}</strong>. Segala pengertian <em>Deliverables</em>, Hari Kerja, dan Keadaan Kahar merujuk pada ketentuan Perjanjian ini beserta seluruh lampirannya.</p>
          <h2>PASAL 2 — RUANG LINGKUP PEKERJAAN &amp; KESEPAKATAN</h2>
          ${renderLinesAsOl(d.facts, 'Isi ruang lingkup pekerjaan, jadwal, dan target deliverables...')}
          <h2>PASAL 3 — NILAI PERJANJIAN &amp; MEKANISME PEMBAYARAN</h2>
          <p>Nilai keseluruhan pelaksanaan Program berdasarkan Perjanjian ini adalah sebesar <strong>${valRp}</strong>. Pembayaran dilakukan melalui rekening resmi yang disepakati PARA PIHAK dan ketentuan perpajakan dilaksanakan sesuai peraturan perundang-undangan yang berlaku.</p>
          <h2>PASAL 4 — HAK, KEWAJIBAN, KERAHASIAAN &amp; HKI</h2>
          <p>PARA PIHAK wajib menjaga kerahasiaan seluruh informasi dan data pribadi yang diperoleh selama pelaksanaan Perjanjian dan tidak boleh diberikan kepada pihak ketiga tanpa persetujuan tertulis, kecuali diwajibkan berdasarkan hukum.</p>
          <h2>PASAL 5 — WANPRESTASI, GANTI KERUGIAN &amp; KEADAAN KAHAR</h2>
          ${renderLinesAsOl(d.petitum, 'Isi ketentuan tambahan, force majeure, dan sanksi wanprestasi...')}
          <h2>PASAL 6 — PENYELESAIAN PERSELISIHAN &amp; HUKUM YANG BERLAKU</h2>
          <p>Setiap perselisihan wajib terlebih dahulu diselesaikan melalui musyawarah untuk mufakat. Apabila tidak tercapai kesepakatan, PARA PIHAK memilih domisili hukum yang tetap dan umum pada <strong>${e(d.court)}</strong>. Perjanjian ini tunduk pada hukum Republik Indonesia.</p>
          <h2>PASAL 7 — KETENTUAN PENUTUP</h2>
          <p>${e(d.extra || 'Perjanjian dibuat dalam 2 (dua) rangkap asli bermeterai cukup yang masing-masing mempunyai kekuatan hukum yang sama, serta berlaku sejak tanggal ditandatangani PARA PIHAK.')}</p>
          ${evTbl ? `<h2>LAMPIRAN PERJANJIAN</h2>${evTbl}` : ''}
          <table class="sig-table" style="margin-top:20px;">
            <tr>
              <td style="width:50%;"><strong>PIHAK PERTAMA</strong><br><br><span style="font-size:0.8em;color:#64748b;">Materai Rp10.000</span><br><br><strong><u>${e(d.p1.name)}</u></strong><br><span style="font-size:0.85em;">${e(d.p1.job)}</span></td>
              <td style="width:50%;"><strong>PIHAK KEDUA</strong><br><br><span style="font-size:0.8em;color:#64748b;">Materai Rp10.000</span><br><br><strong><u>${e(d.p2.name)}</u></strong><br><span style="font-size:0.85em;">${e(d.p2.job)}</span></td>
            </tr>
          </table>`;
      }

      // 6. PENGADILAN AGAMA — CERAI GUGAT (Master: 06. Cerai Gugat.docx)
      if (tid === 'cerai_gugat' || tid === 'cerai_talak') {
        const isTalak = tid === 'cerai_talak';
        return `
          <p style="text-align:right;">${e(d.city)}, ${e(d.dateText)}</p>
          <p><strong>Perihal : ${e(d.subject || (isTalak ? 'Permohonan Cerai Talak' : 'Cerai Gugat'))}</strong></p>
          <p>Kepada<br><strong>Yth. Ketua ${e(d.court)}</strong><br>di ${e(d.city)}</p>
          <p><em>Assalamu'alaikum Wr. Wb.</em></p>
          <p>Dengan hormat, perkenankan saya yang bertanda tangan di bawah ini:</p>
          ${p1Tbl}
          <p>yang selanjutnya disebut sebagai <strong>${isTalak ? 'PEMOHON' : 'PENGGUGAT'}</strong>;</p>
          <p>Dengan ini mengajukan ${isTalak ? 'permohonan cerai talak terhadap istri saya' : 'gugat cerai terhadap suami saya'}:</p>
          ${p2Tbl}
          <p>yang selanjutnya disebut sebagai <strong>${isTalak ? 'TERMOHON' : 'TERGUGAT'}</strong>;</p>
          <p>Adapun Duduk Persoalannya adalah sebagai berikut:</p>
          ${renderLinesAsOl(d.facts, 'Isi riwayat pernikahan (KUA, Akta Nikah), anak, dan kronologi perselisihan...')}
          <p>Bahwa ${isTalak ? 'Pemohon' : 'Penggugat'} sudah berusaha mempertahankan keutuhan rumah tangga dengan meminta bantuan kepada orang tua, kerabat, dan pemuka agama akan tetapi usaha tersebut tidak berhasil;</p>
          <p>Bahwa ${isTalak ? 'Pemohon' : 'Penggugat'} sudah tidak sanggup lagi menjalani rumah tangga dengan ${isTalak ? 'Termohon' : 'Tergugat'}, karena dirasakan lebih banyak <em>madharat</em>-nya daripada manfaatnya, sehingga tidak ada harapan lagi untuk membina rumah tangga yang rukun dan harmonis;</p>
          ${evTbl ? `<h3>Bukti Pendukung:</h3>${evTbl}` : ''}
          <p>Bahwa berdasarkan hal-hal tersebut di atas, ${isTalak ? 'Pemohon' : 'Penggugat'} mohon kepada Ketua ${e(d.court)}, agar menerima, memeriksa, mengadili dan menjatuhkan putusan sebagai berikut:</p>
          ${renderLinesAsOl(d.petitum, 'Mengabulkan gugatan Penggugat; Menjatuhkan talak satu ba’in sughra; Menetapkan biaya perkara menurut hukum.')}
          ${d.extra ? `<p><em>${e(d.extra)}</em></p>` : ''}
          <p>Demikian atas terkabulnya ${isTalak ? 'permohonan' : 'gugatan'} ini, kami menyampaikan terima kasih. <em>Wassalamu'alaikum Wr. Wb.</em></p>
          <p style="text-align:right;margin-top:20px;">Hormat ${isTalak ? 'Pemohon' : 'Penggugat'},<br><br><br><strong><u>${e(d.useCounsel ? d.counsel.name : d.p1.name)}</u></strong></p>`;
      }

      // 7. PTUN — GUGATAN KTUN (Master: 01 Gugatan Tanpa Kuasa Hukum.doc)
      if (tid === 'tun_gugatan') {
        return `
          <p style="text-align:right;">${e(d.city)}, ${e(d.dateText)}</p>
          <p><strong>Perihal : ${e(d.subject || 'Gugatan Tata Usaha Negara')}</strong></p>
          <p>Kepada Yth.:<br><strong>Ketua ${e(d.court)}</strong><br>di ${e(d.city)}</p>
          <p>Dengan hormat,</p>
          ${counselIntro}
          ${p1Tbl}
          <p>Selanjutnya disebut sebagai <strong>PENGGUGAT</strong>.</p>
          <p>Mengajukan Gugatan Tata Usaha Negara Terhadap:</p>
          ${p2Tbl}
          <p>Selanjutnya disebut sebagai <strong>TERGUGAT</strong>.</p>
          <h2>I. OBJEK SENGKETA</h2>
          <p>Bahwa yang menjadi Objek Sengketa dalam perkara <em>a quo</em> adalah: <strong>${e(d.subject)}</strong>${d.number ? ` (Nomor: ${e(d.number)})` : ''}.</p>
          <h2>II. DASAR GUGATAN</h2>
          <h3>1. Kewenangan Pengadilan Tata Usaha Negara</h3>
          <p>Sengketa yang diajukan adalah sengketa Tata Usaha Negara sebagaimana dimaksud <strong>Pasal 47 jo. Pasal 50 UU No. 5/1986</strong>, <strong>Pasal 1 angka 9, 10, dan 12 UU No. 51/2009</strong> jo. <strong>Pasal 1 angka 7 dan Pasal 87 UU No. 30/2014</strong> tentang Administrasi Pemerintahan. Maka sengketa <em>a quo</em> merupakan kewenangan ${e(d.court)} untuk memeriksa, memutus, dan menyelesaikannya.</p>
          <h3>2. Kepentingan Penggugat yang Dirugikan &amp; Tenggang Waktu</h3>
          <p>Penggugat mengalami kerugian kepentingan langsung sebagaimana dimaksud <strong>Pasal 53 ayat (1) UU No. 9/2004</strong>. Penggugat juga telah menempuh Upaya Administratif sesuai <strong>Pasal 75–78 UU No. 30/2014 jo. Perma No. 6/2018</strong> serta masih dalam tenggang waktu pengajuan gugatan (<strong>Pasal 55 UU No. 5/1986</strong>).</p>
          <h2>III. ALASAN GUGATAN (POSITA)</h2>
          ${renderLinesAsOl(d.facts, 'Uraikan kronologis penerbitan KTUN, pasal UU yang dilanggar, dan AUPB yang dilanggar...')}
          ${evTbl ? `<h3>Daftar Bukti Awal:</h3>${evTbl}` : ''}
          <h2>IV. PETITUM / TUNTUTAN</h2>
          <p>Bahwa berdasarkan seluruh rangkaian uraian tersebut maka Penggugat mohon kepada Ketua ${e(d.court)} Cq. Majelis Hakim Pemeriksa Perkara <em>a quo</em> untuk memberikan putusan dengan amar sebagai berikut:</p>
          ${renderLinesAsOl(d.petitum, 'Mengabulkan gugatan Penggugat untuk seluruhnya; Menyatakan batal atau tidak sah KTUN objek sengketa; Mewajibkan Tergugat mencabut KTUN; Menghukum Tergugat membayar biaya perkara.')}
          ${d.extra ? `<p><strong>Permohonan Tambahan:</strong> ${e(d.extra)}</p>` : ''}
          <p style="text-align:right;margin-top:24px;">Hormat Kami,<br>${e(d.useCounsel ? 'Kuasa Hukum Penggugat' : 'Penggugat')},<br><br><br><br><br><br><strong><u>${e(d.useCounsel ? d.counsel.name : d.p1.name)}</u></strong></p>`;
      }

      // 8. AGRARIA/BPN — SURAT KEBERATAN SERTIFIKAT (Master: SURAT KEBERATAN ATAS PENERBITAN SERTIFIKAT HAK ATAS TANAH.docx)
      if (tid === 'agr_keberatan') {
        return `
          <h1 style="text-align:center;">SURAT KEBERATAN ATAS PENERBITAN SERTIFIKAT HAK ATAS TANAH</h1>
          <p>Nomor: <strong>${e(d.number || '.../KBR-AGR/2026')}</strong></p>
          <p>Kepada Yth.<br><strong>${e(d.court)}</strong><br>di Tempat</p>
          <p><strong>Perihal: ${e(d.subject || 'Keberatan atas Penerbitan Sertifikat Hak Atas Tanah')}</strong></p>
          <p>Dengan hormat, yang bertanda tangan di bawah ini:</p>
          ${p1Tbl}
          <p>Dalam hal ini bertindak selaku pihak yang memiliki kepentingan hukum terhadap bidang tanah objek keberatan, selanjutnya disebut sebagai <strong>PEMOHON KEBERATAN</strong>. Dengan ini mengajukan keberatan terhadap penerbitan/data pertanahan terkait pihak/objek:</p>
          ${p2Tbl}
          <p>Adapun alasan-alasan pengajuan keberatan ini adalah sebagai berikut:</p>
          ${renderLinesAsOl(d.facts, 'Uraikan letak/luas tanah, riwayat penguasaan, dan dugaan cacat administrasi...')}
          <p>Bahwa berdasarkan <strong>Pasal 19 UU No. 5 Tahun 1960 (UUPA)</strong>, pendaftaran tanah diselenggarakan untuk menjamin kepastian hukum. Berdasarkan <strong>Pasal 32 PP No. 24 Tahun 1997</strong>, sertifikat merupakan alat pembuktian yang kuat sepanjang data fisik dan data yuridis di dalamnya sesuai dengan surat ukur dan buku tanah yang bersangkutan.</p>
          <p>Berdasarkan uraian tersebut, Pemohon Keberatan memohon agar Kepala Kantor Pertanahan berkenan:</p>
          ${renderLinesAsOl(d.petitum, 'Menerima dan mencatat surat keberatan ini; Melakukan penelitian data fisik & yuridis; Memeriksa warkah & memanggil para pihak.')}
          ${evTbl ? `<h3>Lampiran Dokumen:</h3>${evTbl}` : ''}
          <p>Demikian surat keberatan ini disampaikan dengan itikad baik agar memperoleh pemeriksaan dan penyelesaian sebagaimana mestinya.</p>
          <p style="text-align:right;margin-top:18px;">${e(d.city)}, ${e(d.dateText)}<br>Hormat saya,<br>PEMOHON KEBERATAN,<br><br><span style="font-size:0.8em;color:#64748b;">Materai Rp10.000</span><br><br><strong><u>${e(d.p1.name)}</u></strong></p>`;
      }

      // 9. HUBUNGAN INDUSTRIAL — PERMOHONAN BIPARTIT (Master: Salinan DRAFT PERMOHONAN BIPARTIT.docx)
      if (tid === 'phi_bipartit') {
        return `
          <h1 style="text-align:center;">SURAT PERMINTAAN PERUNDINGAN BIPARTIT</h1>
          <p style="text-align:center;">Nomor: <strong>${e(d.number || '.../BIP-NKR/2026')}</strong></p>
          <p><strong>Perihal: ${e(d.subject || 'Permintaan Perundingan Bipartit atas Perselisihan Hubungan Industrial')}</strong></p>
          <p>Kepada Yth.<br><strong>${e(d.p2.name)}</strong> (${e(d.p2.job || 'Pimpinan/HRD')})<br>${e(d.p2.address)}</p>
          <p>Dengan hormat, yang bertanda tangan di bawah ini:</p>
          ${p1Tbl}
          <p>Dalam hal ini selanjutnya disebut sebagai <strong>PIHAK PERTAMA</strong>. Dengan ini menyampaikan permintaan dilaksanakannya perundingan bipartit dengan <strong>${e(d.p2.name)}</strong> (selanjutnya disebut <strong>PIHAK KEDUA</strong>).</p>
          <h2>I. DASAR PERMINTAAN PERUNDINGAN</h2>
          <ul><li>Undang-Undang Nomor 2 Tahun 2004 tentang Penyelesaian Perselisihan Hubungan Industrial;</li><li>Perjanjian Kerja, Peraturan Perusahaan / PKB yang berlaku;</li><li>Ketentuan peraturan perundang-undangan di bidang ketenagakerjaan yang berlaku.</li></ul>
          <h2>II. LATAR BELAKANG &amp; KRONOLOGI PERSELISIHAN</h2>
          ${renderLinesAsOl(d.facts, 'Uraikan hubungan kerja, tanggal kejadian, dan kronologi perselisihan...')}
          <h2>III. JENIS PERSELISIHAN</h2>
          <p>[ ] Perselisihan Hak &nbsp; [ ] Perselisihan Kepentingan &nbsp; [✓] Perselisihan Pemutusan Hubungan Kerja &nbsp; [ ] Perselisihan Antar Serikat Pekerja</p>
          <h2>IV. POSISI &amp; PERMINTAAN PIHAK PERTAMA</h2>
          ${renderLinesAsOl(d.petitum, 'Menjadwalkan perundingan bipartit; Menyelesaikan hak-hak normatif pekerja; Menuangkan hasil dalam Risalah Perundingan.')}
          <h2>V. RISALAH &amp; ITIKAD BAIK</h2>
          <p>Setiap pelaksanaan perundingan bipartit wajib dituangkan dalam risalah perundingan dan apabila tercapai kesepakatan dituangkan dalam Perjanjian Bersama. Apabila tidak mencapai kesepakatan, para pihak dapat menempuh mekanisme penyelesaian perselisihan hubungan industrial sesuai UU No. 2/2004. Surat ini bukan merupakan pelepasan hak hukum PIHAK PERTAMA.</p>
          ${evTbl ? `<h2>VI. DOKUMEN PENDUKUNG</h2>${evTbl}` : ''}
          <p style="text-align:right;margin-top:18px;">${e(d.city)}, ${e(d.dateText)}<br>Hormat kami,<br><strong>PIHAK PERTAMA</strong><br><br><br><strong><u>${e(d.p1.name)}</u></strong></p>
          <p style="font-size:0.88em;border-top:1px dashed #94a3b8;padding-top:8px;"><strong>Konfirmasi Kehadiran PIHAK KEDUA:</strong> &nbsp; [ ] Bersedia menghadiri &nbsp; [ ] Tidak bersedia &nbsp; [ ] Meminta perubahan jadwal</p>`;
      }

      // 10. LEGAL OPINION PERDATA (Master: LEGAL OPINION PERDATA.docx)
      if (tid === 'lo_umum' || tid === 'agr_lo') {
        return `
          <div style="text-align:center;border-bottom:3px double #182214;padding-bottom:10px;margin-bottom:14px;">
            <p style="text-align:center;font-weight:800;letter-spacing:0.15em;color:#435733;">LEGAL OPINION</p>
            <h1>${e(d.subject.toUpperCase())}</h1>
            <p style="text-align:center;">Nomor: <strong>${e(d.number || 'LO/LAW-IN-ACTION/2026')}</strong> · Tanggal: ${e(d.dateText)}</p>
          </div>
          <p><strong>Kepada Yth.:</strong> ${e(d.p1.name)} (${e(d.p1.address)})<br><strong>Pihak Terkait:</strong> ${e(d.p2.name)} (${e(d.p2.address)})</p>
          <h2>I. PENDAHULUAN</h2>
          <p>Legal Opinion ini disusun atas permintaan <strong>${e(d.p1.name)}</strong> (selanjutnya disebut "Klien") untuk mengidentifikasi hubungan hukum, menganalisis risiko, dan memberikan rekomendasi langkah hukum berdasarkan fakta dan dokumen yang tersedia.</p>
          <h2>II. FAKTA HUKUM</h2>
          ${renderLinesAsOl(d.facts, 'Uraikan fakta hukum dan kronologi perkara...')}
          <h2>III. ASUMSI DAN KUALIFIKASI</h2>
          <p>Seluruh dokumen yang disampaikan diasumsikan sah, benar, dan merupakan versi final. Apabila ditemukan fakta atau dokumen baru yang bersifat material, maka Legal Opinion ini wajib dilakukan peninjauan kembali.</p>
          <h2>IV. BAHAN HUKUM</h2>
          <p>Acuan utama: <strong>${e(d.tpl.basis)}</strong> beserta doktrin dan yurisprudensi relevan.${evTbl ? evTbl : ''}</p>
          <h2>V. KESIMPULAN, SARAN &amp; REKOMENDASI</h2>
          ${renderLinesAsOl(d.petitum, 'Cantumkan kesimpulan yuridis dan rekomendasi langkah strategis...')}
          ${d.extra ? `<p><strong>Catatan:</strong> ${e(d.extra)}</p>` : ''}
          <p style="margin-top:20px;text-align:right;">${e(d.city)}, ${e(d.dateText)}<br><strong>LEGAL COUNSEL / LEGAL CONSULTANT</strong><br><br><br><strong><u>${e(d.useCounsel ? d.counsel.name : d.p1.name)}</u></strong></p>`;
      }

      return null;
    }

    function generateLegalDoc(silent = false) {
      const d = gatherLegalData();
      const masterHtml = renderMasterDocumentHtml(d);
      if (masterHtml) {
        document.getElementById('legalPrintArea').innerHTML = renderKopSuratHtml() + masterHtml;
        applyLegalTypography();
        document.getElementById('legStatWords').textContent = document.getElementById('legalPrintArea').innerText.trim().split(/\s+/).length;
        document.getElementById('legModeBadge').textContent = '★ Master Drive Asli';
        if (!silent) showToast(`Disusun dari Master Drive: ${d.tpl.ref}`);
        return;
      }
      const valLine = d.value > 0 ? `<p><strong>Nilai Sengketa / Perjanjian:</strong> ${formatRp(d.value)}</p>` : '';
      const counselBlock = d.useCounsel
        ? `<p>Dalam hal ini diwakili oleh Kuasa Hukumnya <strong>${escapeHtml(d.counsel.name)}</strong>${d.counsel.kta ? ` (KTA/NIA: ${escapeHtml(d.counsel.kta)})` : ''}, Advokat pada <strong>${escapeHtml(d.counsel.firm || 'Kantor Hukum')}</strong>, berkantor di ${escapeHtml(d.counsel.address || d.city)}, berdasarkan Surat Kuasa Khusus tertanggal ${escapeHtml(d.counsel.poaDate)}.</p>`
        : '';

      const p1Table = `<table class="no-border">${idRow('Nama Lengkap', d.p1.name)}${idRow('NIK / Identitas', d.p1.id)}${idRow('Tempat / Tgl Lahir', d.p1.birth)}${idRow('Agama', d.p1.religion)}${idRow('Pekerjaan / Jabatan', d.p1.job)}${idRow('Pendidikan', d.p1.edu)}${idRow('Alamat Domisili', d.p1.address)}${idRow('Kontak / Email', d.p1.contact)}</table>`;
      const p2Table = `<table class="no-border">${idRow('Nama / Badan Hukum', d.p2.name)}${idRow('NIK / Identitas', d.p2.id)}${idRow('Pekerjaan / Kedudukan', d.p2.job)}${idRow('Alamat Domisili', d.p2.address)}</table>`;

      const factsHtml = d.facts.length
        ? `<ol>${d.facts.map(f => `<li>${escapeHtml(f)}</li>`).join('')}</ol>`
        : `<p><em>(Silakan isi kronologi perkara / pokok kesepakatan pada panel kiri.)</em></p>`;

      const petitumHtml = d.petitum.length
        ? `<ol>${d.petitum.map(p => `<li>${escapeHtml(p)}</li>`).join('')}</ol>`
        : `<p><em>(Silakan isi butir tuntutan / petitum / klausul tambahan pada panel kiri.)</em></p>`;

      const evHtml = d.evidence.length
        ? `<table><thead><tr><th style="width:12%;text-align:center;">Kode</th><th style="width:36%;">Nama / Jenis Bukti</th><th style="width:38%;">Keterangan / Pembuktian</th><th style="width:14%;text-align:center;">Meterai</th></tr></thead><tbody>${d.evidence.map(e => `<tr><td style="text-align:center;"><strong>${escapeHtml(e.code)}</strong></td><td>${escapeHtml(e.title)}</td><td>${escapeHtml(e.desc || '-')}</td><td style="text-align:center;">${escapeHtml(e.stamp)}</td></tr>`).join('')}</tbody></table>`
        : '';

      let html = '';
      if (d.tpl.mode === 'contract') {
        html = `
          <div style="text-align:center;border-bottom:3px double #182214;padding-bottom:10px;margin-bottom:14px;">
            <h1>${escapeHtml(d.subject.toUpperCase())}</h1>
            <p style="text-align:center;">Nomor: <strong>${escapeHtml(d.number || '.../PKS/2026')}</strong></p>
            <p style="text-align:center;font-size:0.86em;color:#475569;">Dasar Hukum: ${escapeHtml(d.tpl.basis)}</p>
          </div>
          <p>Pada hari ini, bertempat di <strong>${escapeHtml(d.city)}</strong>, tanggal <strong>${escapeHtml(d.dateText)}</strong>, kami yang bertanda tangan di bawah ini:</p>
          <h3>1. ${escapeHtml(d.cat.p1Role.toUpperCase())}</h3>
          ${p1Table}
          <p>Selanjutnya disebut sebagai <strong>PIHAK PERTAMA</strong>.</p>
          <h3>2. ${escapeHtml(d.cat.p2Role.toUpperCase())}</h3>
          ${p2Table}
          <p>Selanjutnya disebut sebagai <strong>PIHAK KEDUA</strong>.</p>
          ${valLine}
          <h2>${escapeHtml(d.tpl.sec1)}</h2>
          ${factsHtml}
          <h2>${escapeHtml(d.tpl.sec2)}</h2>
          ${petitumHtml}
          ${d.extra ? `<p><strong>Ketentuan Khusus:</strong> ${escapeHtml(d.extra)}</p>` : ''}
          ${evHtml ? `<h2>LAMPIRAN PERJANJIAN</h2>${evHtml}` : ''}
          <p style="margin-top:16px;">Demikian Perjanjian ini dibuat dengan itikad baik tanpa paksaan dari pihak mana pun dan ditandatangani oleh Para Pihak bermeterai cukup.</p>
          <table class="sig-table" style="margin-top:18px;">
            <tr>
              <td style="width:50%;"><strong>PIHAK PERTAMA</strong><br><br><span style="font-size:0.8em;color:#64748b;">[Meterai Rp 10.000]</span><br><br><strong><u>${escapeHtml(d.p1.name)}</u></strong></td>
              <td style="width:50%;"><strong>PIHAK KEDUA</strong><br><br><span style="font-size:0.8em;color:#64748b;">[Meterai Rp 10.000]</span><br><br><strong><u>${escapeHtml(d.p2.name)}</u></strong></td>
            </tr>
          </table>`;
      } else if (d.tpl.mode === 'poa') {
        html = `
          <div style="text-align:center;border-bottom:3px double #182214;padding-bottom:10px;margin-bottom:14px;">
            <h1>${escapeHtml(d.subject.toUpperCase())}</h1>
            <p style="text-align:center;">Dasar Hukum: ${escapeHtml(d.tpl.basis)}</p>
          </div>
          <p>Yang bertanda tangan di bawah ini:</p>
          ${p1Table}
          <p>Selanjutnya disebut sebagai <strong>PEMBERI KUASA</strong>.</p>
          <p>Dengan ini memilih domisili hukum di kantor kuasanya dan memberikan kuasa penuh kepada:</p>
          ${p2Table}
          ${counselBlock}
          <p>Selanjutnya disebut sebagai <strong>PENERIMA KUASA</strong>.</p>
          <h2>${escapeHtml(d.tpl.sec1)}</h2>
          <p style="text-align:center;font-weight:700;letter-spacing:0.12em;">KHUSUS</p>
          ${factsHtml}
          <h2>${escapeHtml(d.tpl.sec2)}</h2>
          ${petitumHtml}
          ${d.extra ? `<p>${escapeHtml(d.extra)}</p>` : ''}
          <p style="text-align:right;margin-top:16px;">${escapeHtml(d.city)}, ${escapeHtml(d.dateText)}</p>
          <table class="sig-table">
            <tr>
              <td style="width:50%;"><strong>PENERIMA KUASA</strong><br><br><br><br><strong><u>${escapeHtml(d.useCounsel ? d.counsel.name : d.p2.name)}</u></strong></td>
              <td style="width:50%;"><strong>PEMBERI KUASA</strong><br><br><span style="font-size:0.8em;color:#64748b;">[Meterai Rp 10.000]</span><br><br><strong><u>${escapeHtml(d.p1.name)}</u></strong></td>
            </tr>
          </table>`;
      } else if (d.tpl.mode === 'opinion') {
        html = `
          <div style="text-align:center;border-bottom:3px double #182214;padding-bottom:10px;margin-bottom:14px;">
            <p style="text-align:center;font-size:0.8em;letter-spacing:0.15em;color:#435733;">PENDAPAT HUKUM (LEGAL OPINION)</p>
            <h1>${escapeHtml(d.subject.toUpperCase())}</h1>
            <p style="text-align:center;">Nomor: <strong>${escapeHtml(d.number || '.../LO/2026')}</strong> · Tanggal: ${escapeHtml(d.dateText)}</p>
          </div>
          <p><strong>Kepada Yth.:</strong> ${escapeHtml(d.p1.name)} (${escapeHtml(d.p1.address)})</p>
          <p><strong>Pihak Terkait:</strong> ${escapeHtml(d.p2.name)} (${escapeHtml(d.p2.address)})</p>
          <p><strong>Dasar Hukum Acuan:</strong> ${escapeHtml(d.tpl.basis)}</p>
          ${valLine}
          <h2>${escapeHtml(d.tpl.sec1)}</h2>
          ${factsHtml}
          <h2>${escapeHtml(d.tpl.sec2)}</h2>
          ${petitumHtml}
          ${d.extra ? `<p><strong>Catatan Tambahan:</strong> ${escapeHtml(d.extra)}</p>` : ''}
          ${evHtml ? `<h2>III. DOKUMEN YANG DIKAJI</h2>${evHtml}` : ''}
          <p style="margin-top:18px;text-align:right;">${escapeHtml(d.city)}, ${escapeHtml(d.dateText)}<br>Hormat kami,<br><br><br><strong><u>${escapeHtml(d.useCounsel ? d.counsel.name : d.p1.name)}</u></strong></p>`;
      } else if (d.tpl.mode === 'evidence_only') {
        html = `
          <div style="text-align:center;border-bottom:3px double #182214;padding-bottom:10px;margin-bottom:14px;">
            <h1>${escapeHtml(d.subject.toUpperCase())}</h1>
            <p style="text-align:center;">Perkara Nomor: <strong>${escapeHtml(d.number || '....................')}</strong></p>
            <p style="text-align:center;font-size:0.9em;">Pada ${escapeHtml(d.court)}</p>
          </div>
          <p>Antara <strong>${escapeHtml(d.p1.name)}</strong> (${escapeHtml(d.cat.p1Role)}) melawan <strong>${escapeHtml(d.p2.name)}</strong> (${escapeHtml(d.cat.p2Role)}).</p>
          <h2>${escapeHtml(d.tpl.sec1)}</h2>
          ${factsHtml}
          <h2>DAFTAR INVENTARIS ALAT BUKTI</h2>
          ${evHtml || '<p><em>Belum ada alat bukti ditambahkan.</em></p>'}
          <p><em>Seluruh fotokopi bukti surat telah bermeterai cukup dan akan dicocokkan dengan aslinya di persidangan.</em></p>
          <p style="text-align:right;margin-top:18px;">${escapeHtml(d.city)}, ${escapeHtml(d.dateText)}<br>${escapeHtml(d.useCounsel ? 'Kuasa Hukum' : d.cat.p1Role)},<br><br><br><strong><u>${escapeHtml(d.useCounsel ? d.counsel.name : d.p1.name)}</u></strong></p>`;
      } else {
        // Default: Court Gugatan / Jawaban / Notice
        const isNotice = d.tpl.mode === 'notice';
        html = `
          <p style="text-align:right;">${escapeHtml(d.city)}, ${escapeHtml(d.dateText)}</p>
          <table class="no-border" style="margin-bottom:10px;">
            ${d.number ? idRow('Nomor', d.number) : ''}
            ${idRow('Perihal', d.subject)}
            ${idRow('Lampiran', d.evidence.length ? `${d.evidence.length} berkas` : '-')}
          </table>
          <p><strong>Kepada Yth.<br>${isNotice ? '' : 'Ketua '}${escapeHtml(d.court)}</strong><br>di ${escapeHtml(d.city)}</p>
          <p>Dengan hormat,</p>
          <p>Yang bertanda tangan di bawah ini:</p>
          ${p1Table}
          ${counselBlock}
          <p>Untuk selanjutnya disebut sebagai <strong>${escapeHtml(d.cat.p1Role.toUpperCase())}</strong>.</p>
          <p>Dengan ini mengajukan <strong>${escapeHtml(d.subject)}</strong> terhadap:</p>
          ${p2Table}
          <p>Untuk selanjutnya disebut sebagai <strong>${escapeHtml(d.cat.p2Role.toUpperCase())}</strong>.</p>
          ${valLine}
          <h2>${escapeHtml(d.tpl.sec1)}</h2>
          <p><em>(Dasar hukum acuan: ${escapeHtml(d.tpl.basis)})</em></p>
          ${factsHtml}
          ${evHtml ? `<h2>BUKTI / LAMPIRAN PENDUKUNG</h2>${evHtml}` : ''}
          <h2>${escapeHtml(d.tpl.sec2)}</h2>
          <p><strong>PRIMAIR:</strong></p>
          ${petitumHtml}
          ${isNotice ? '' : `<p><strong>SUBSIDAIR:</strong> Apabila Yang Mulia Majelis Hakim berpendapat lain, mohon putusan yang seadil-adilnya (<em>ex aequo et bono</em>).</p>`}
          ${d.extra ? `<p><strong>Catatan Tambahan:</strong> ${escapeHtml(d.extra)}</p>` : ''}
          <p style="margin-top:16px;">Demikian surat/dokumen ini disampaikan. Atas perhatian dan kebijaksanaannya, kami ucapkan terima kasih.</p>
          <p style="text-align:right;margin-top:18px;">Hormat kami,<br>${escapeHtml(d.useCounsel ? `Kuasa Hukum ${d.cat.p1Role}` : d.cat.p1Role)},<br><br><br><strong><u>${escapeHtml(d.useCounsel ? d.counsel.name : d.p1.name)}</u></strong>${d.useCounsel && d.counsel.firm ? `<br><span style="font-size:0.88em;">${escapeHtml(d.counsel.firm)}</span>` : ''}</p>`;
      }

      document.getElementById('legalPrintArea').innerHTML = renderKopSuratHtml() + html;
      applyLegalTypography();
      document.getElementById('legStatWords').textContent = document.getElementById('legalPrintArea').innerText.trim().split(/\s+/).length;
      document.getElementById('legModeBadge').textContent = 'Template Drive ✓';
      if (!silent) showToast(`Dokumen "${d.tpl.name}" berhasil disusun instan!`);
    }

    const DOELPRO_FAST_MODEL_KEY = 'doelpro_fast_ai_model_v2';

    async function callGeminiWithDiscovery(prompt, noteEl) {
      const apiKey = getAiKey();
      if (!apiKey) return { ok: false, error: 'Masukkan API Key di tombol AI Engine terlebih dahulu.' };

      const cached = (() => { try { return localStorage.getItem(DOELPRO_FAST_MODEL_KEY) || ''; } catch (_) { return ''; } })();
      let models = [];
      let lastErr = '';

      if (cached) {
        models = [cached];
      }

      async function discoverModels() {
        try {
          const lmRes = await fetch(`https://generativelanguage.googleapis.com/v1beta/models?key=${encodeURIComponent(apiKey)}`, {
            headers: { 'x-goog-api-key': apiKey }
          });
          if (lmRes.ok) {
            const lmData = await lmRes.json();
            const avail = (lmData.models || [])
              .filter(m => (m.supportedGenerationMethods || []).includes('generateContent') && /gemini/i.test(m.name || ''))
              .map(m => m.name.replace(/^models\//, ''))
              .filter(n => !/embedding|tts|imagen|veo|audio|gemini-1\.|gemini-2\.0/i.test(n));
            // Prioritas model tercepat: flash-lite -> flash (3.x / 2.5)
            const lite = avail.filter(n => /flash-lite/i.test(n)).reverse();
            const flash = avail.filter(n => /flash/i.test(n) && !/flash-lite|thinking/i.test(n)).reverse();
            const rest = avail.filter(n => !/flash/i.test(n)).reverse();
            return [...new Set([...lite, ...flash, ...rest])].slice(0, 4);
          } else {
            const eb = await lmRes.json().catch(() => ({}));
            lastErr = `ListModels HTTP ${lmRes.status}: ${eb?.error?.message || lmRes.statusText}`;
          }
        } catch (lmErr) {
          lastErr = `ListModels gagal: ${lmErr.message || lmErr}`;
        }
        return ['gemini-2.5-flash-lite', 'gemini-2.5-flash', 'gemini-flash-latest'];
      }

      async function tryModel(model, useNoThinking) {
        let elapsed = 0;
        const tick = setInterval(() => {
          elapsed++;
          if (noteEl) noteEl.textContent = `⚡ Memproses AI (${model})... ${elapsed} dtk`;
        }, 1000);
        const ctrl = new AbortController();
        const timeoutId = setTimeout(() => ctrl.abort(), 20000);
        const genCfg = { temperature: 0.2, maxOutputTokens: 6144 };
        if (useNoThinking) genCfg.thinkingConfig = { thinkingBudget: 0 };
        try {
          if (noteEl) noteEl.textContent = `⚡ Memproses AI (${model})...`;
          const res = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent?key=${encodeURIComponent(apiKey)}`, {
            method: 'POST',
            signal: ctrl.signal,
            headers: { 'Content-Type': 'application/json', 'x-goog-api-key': apiKey },
            body: JSON.stringify({
              contents: [{ parts: [{ text: prompt }] }],
              generationConfig: genCfg
            })
          });
          clearInterval(tick); clearTimeout(timeoutId);
          if (!res.ok) {
            const eb = await res.json().catch(() => ({}));
            const msg = eb?.error?.message || res.statusText;
            // Jika model tidak mendukung thinkingConfig, ulangi langsung tanpa thinkingConfig
            if (useNoThinking && res.status === 400 && /thinking/i.test(msg)) {
              return await tryModel(model, false);
            }
            lastErr = `HTTP ${res.status} (${model}): ${msg}`;
            return null;
          }
          const data = await res.json();
          let out = data?.candidates?.[0]?.content?.parts?.[0]?.text || '';
          out = out.replace(/^```html\s*/i, '').replace(/^```\s*/i, '').replace(/```$/i, '').trim();
          if (out) {
            try { localStorage.setItem(DOELPRO_FAST_MODEL_KEY, model); } catch (_) {}
            return { ok: true, html: out, model };
          }
          return null;
        } catch (err) {
          clearInterval(tick); clearTimeout(timeoutId);
          lastErr = err.name === 'AbortError' ? `Waktu habis >20 dtk (${model})` : `Koneksi gagal (${model}): ${err.message || err}`;
          return null;
        }
      }

      // 1) Coba model cache tercepat lebih dulu
      if (models.length) {
        const hit = await tryModel(models[0], true);
        if (hit) return hit;
        try { localStorage.removeItem(DOELPRO_FAST_MODEL_KEY); } catch (_) {}
      }

      // 2) Jika cache kosong/gagal, cari model aktif tercepat
      const discovered = await discoverModels();
      for (const model of discovered) {
        if (model === cached) continue;
        const hit = await tryModel(model, true);
        if (hit) return hit;
      }
      return { ok: false, error: lastErr || 'Semua model AI gagal merespons.' };
    }

    async function enhanceLegalWithAI() {
      if (!getAiKey()) {
        openAiModal();
        showToast('Masukkan Gemini API Key gratis untuk penyempurnaan AI.', 'warn');
        return;
      }
      generateLegalDoc(true);
      const d = gatherLegalData();
      const kopHtmlSaved = renderKopSuratHtml();
      const printElForAi = document.getElementById('legalPrintArea');
      const bodyClone = printElForAi.cloneNode(true);
      if (kopHtmlSaved && bodyClone.firstElementChild) {
        const tmpKop = document.createElement('div');
        tmpKop.innerHTML = kopHtmlSaved;
        if (tmpKop.firstElementChild && bodyClone.firstElementChild.tagName === tmpKop.firstElementChild.tagName) {
          bodyClone.removeChild(bodyClone.firstElementChild);
        }
      }
      const baseHtml = bodyClone.innerText;
      const refParts = legalRefDocs.filter(x => x.text).map((x, idx) => `--- DOKUMEN SUMBER #${idx+1}: ${x.name} ---\n${x.text.slice(0, 4500)}`);
      const refContextText = refParts.length ? `DOKUMEN SUMBER PENDUKUNG (PERJANJIAN/AKTA/SOMASI):\n${refParts.join('\n\n').slice(0, 10000)}` : '';
      const evParts = d.evidence.filter(x => x.fileText).map(x => `--- BUKTI ${x.code}: ${x.title} (${x.fileName}) ---\n${x.fileText.slice(0, 2500)}`);
      const evContextText = evParts.length ? `ISI LAMPIRAN ALAT BUKTI:\n${evParts.join('\n\n').slice(0, 6000)}` : '';
      const note = document.getElementById('legalStatusNote');
      note.classList.remove('hidden');

      const prompt = `Anda adalah advokat senior dan ahli legal drafting Indonesia. Perbaiki, lengkapi, dan tajamkan dokumen hukum berikut agar SETARA DRAF FIRMA HUKUM PROFESIONAL Indonesia.
ATURAN WAJIB:
- Jenis Dokumen: ${d.tpl.name} (${d.cat.name})
- Dasar Hukum Acuan: ${d.tpl.basis}
- Output HANYA HTML bersih (tag <h1>, <h2>, <h3>, <p>, <ol>, <ul>, <li>, <table>, <thead>, <tbody>, <tr>, <th>, <td>, <strong>, <em>, <u> tanpa markdown backtick).
- Gunakan bahasa hukum Indonesia baku (KBBI VI) dan miringkan istilah Latin/asing dengan <em>.
- Pertahankan SELURUH identitas, tanggal, nomor, nilai Rupiah, dan daftar bukti persis seperti input — JANGAN mengarang fakta baru.
- Perdalam argumentasi yuridis pada bagian Posita/Dasar Hukum sesuai UU/KUHPerdata/KUHAP/HIR/Perma terkait.
- Pertahankan struktur blok tanda tangan rapi di bagian akhir (gunakan <table class="sig-table"> jika dua kolom).
- JANGAN membuat ulang, menulis, atau mengubah Kop Surat / header kantor hukum (logo, nama firma, alamat, kontak). Mulai output langsung dari judul dokumen.

DRAF DASAR:
${baseHtml.slice(0, 8000)}

${refContextText}

${evContextText}
Instruksi tambahan: Integrasikan klausul, tanggal, nominal, nomor akta/perjanjian, dan fakta hukum penting dari DOKUMEN SUMBER & LAMPIRAN BUKTI di atas secara akurat dan konsisten ke dalam Posita/Pasal/Petitum tanpa mengarang fakta di luar sumber.`;

      const r = await callGeminiWithDiscovery(prompt, note);
      if (r.ok) {
        const latestKopHtml = renderKopSuratHtml();
        document.getElementById('legalPrintArea').innerHTML = latestKopHtml + r.html;
        applyLegalTypography();
        document.getElementById('legStatWords').textContent = document.getElementById('legalPrintArea').innerText.trim().split(/\s+/).length;
        document.getElementById('legModeBadge').textContent = `AI ✓ (${r.model})`;
        note.textContent = `✓ Dokumen hukum berhasil disempurnakan oleh ${r.model}.`;
        showToast(`Disempurnakan AI (${r.model})!`);
      } else {
        note.textContent = `⚠ ${r.error}`;
        showToast('Gagal memanggil AI — cek status di bawah tombol.', 'error');
      }
    }

    function exportLegalWord() {
      const d = gatherLegalData();
      const safeName = d.tpl.name.replace(/^\d+\.\s*/, '').replace(/[^a-zA-Z0-9]+/g, '_').replace(/^_|_$/g, '').slice(0, 40) || 'Dokumen_Hukum';
      buildRealDocxFromElement(document.getElementById('legalPrintArea'), `doelPro_${safeName}`, 'legFont', 'legSize', 'legSpacing');
    }

    function exportLegalPDF() {
      const d = gatherLegalData();
      const safeName = d.tpl.name.replace(/^\d+\.\s*/, '').replace(/[^a-zA-Z0-9]+/g, '_').replace(/^_|_$/g, '').slice(0, 40) || 'Dokumen_Hukum';
      exportElementAsPdf(document.getElementById('legalPrintArea'), `doelPro_${safeName}`);
    }

    function copyLegalDoc() {
      copyTextSafe(document.getElementById('legalPrintArea').innerText, 'Dokumen hukum disalin!');
    }

    function copyTextSafe(text, msg) {
      if (navigator.clipboard && navigator.clipboard.writeText) {
        navigator.clipboard.writeText(text).then(() => showToast(msg)).catch(() => fallbackCopy(text, msg));
      } else {
        fallbackCopy(text, msg);
      }
    }
    function fallbackCopy(text, msg) {
      const ta = document.createElement('textarea');
      ta.value = text; document.body.appendChild(ta); ta.select();
      try { document.execCommand('copy'); showToast(msg); } catch (e) {}
      document.body.removeChild(ta);
    }

    /* ==================== DOKUMEN UMUM (v4.3 ENGINE) ==================== */
    function setTone(t) {
      currentTone = t;
      document.querySelectorAll('.tone-btn').forEach(b => {
        const on = b.dataset.tone === t;
        b.className = on ? 'tone-btn py-2 rounded-xl text-xs font-bold bg-[#27351e] text-[#f6e27a] border border-[#27351e]' : 'tone-btn py-2 rounded-xl text-xs font-semibold bg-[#f4f3ec] text-slate-700 border border-[#d6d3c4]';
      });
    }
    function onStandardChange() {
      if (document.getElementById('writingStandard').value === 'SLI-2023 (Badan Bahasa)') {
        document.getElementById('fontFamily').value = "'Times New Roman', Times, serif";
        document.getElementById('fontSize').value = '12';
        document.getElementById('lineSpacing').value = '1.5';
        applyTypography();
      }
    }
    function applyTypography() {
      const s = document.getElementById('printArea');
      s.style.fontFamily = document.getElementById('fontFamily').value;
      s.style.fontSize = document.getElementById('fontSize').value + 'pt';
      s.style.lineHeight = document.getElementById('lineSpacing').value;
    }
    function setupDrop() {
      const dz = document.getElementById('dropZone'), inp = document.getElementById('fileInput');
      if (dz && inp) {
        dz.onclick = () => inp.click();
        inp.onchange = e => { if (e.target.files[0]) handleFile(e.target.files[0]); };
        dz.ondragover = e => e.preventDefault();
        dz.ondrop = e => { e.preventDefault(); if (e.dataTransfer.files[0]) handleFile(e.dataTransfer.files[0]); };
      }
      const bdz = document.getElementById('bundleDropZone');
      if (bdz) {
        bdz.ondragover = e => e.preventDefault();
        bdz.ondrop = e => { e.preventDefault(); if (e.dataTransfer.files && e.dataTransfer.files.length) handleBundleFiles(e.dataTransfer.files); };
      }
    }
    async function handleFile(file) {
      const ext = (file.name.split('.').pop() || '').toLowerCase();
      document.getElementById('fileName').textContent = file.name;
      document.getElementById('fileMeta').textContent = 'Membaca isi dokumen...';
      document.getElementById('fileInfo').classList.remove('hidden');
      const box = document.getElementById('sourceText');
      try {
        if (['txt','md','csv'].includes(ext)) {
          box.value = (await file.text()).trim();
        } else if (ext === 'pdf' && typeof pdfjsLib !== 'undefined') {
          pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
          const pdf = await pdfjsLib.getDocument({ data: await file.arrayBuffer() }).promise;
          const pages = [];
          for (let p = 1; p <= pdf.numPages; p++) {
            const pg = await pdf.getPage(p);
            const tc = await pg.getTextContent();
            let lines = [], cur = '', lastY = null;
            for (const it of tc.items) {
              const y = it.transform ? it.transform[5] : null;
              if (lastY !== null && y !== null && Math.abs(y - lastY) > 6) {
                if (cur.trim()) lines.push(cur.trim());
                cur = it.str;
              } else {
                cur += (cur && !cur.endsWith(' ') && !it.str.startsWith(' ') ? ' ' : '') + it.str;
              }
              if (y !== null) lastY = y;
            }
            if (cur.trim()) lines.push(cur.trim());
            pages.push(lines.join('\n'));
          }
          box.value = pages.join('\n\n').trim();
          document.getElementById('fileMeta').textContent = `PDF · ${pdf.numPages} halaman terbaca`;
        } else if (ext === 'docx' && typeof mammoth !== 'undefined') {
          const r = await mammoth.extractRawText({ arrayBuffer: await file.arrayBuffer() });
          box.value = (r.value || '').trim();
          document.getElementById('fileMeta').textContent = 'Word (.docx) berhasil dibaca';
        } else if (['jpg','jpeg','png','webp'].includes(ext) && typeof Tesseract !== 'undefined') {
          document.getElementById('fileMeta').textContent = 'Menjalankan OCR gambar...';
          const r = await Tesseract.recognize(file, 'ind+eng');
          box.value = (r.data.text || '').trim();
          document.getElementById('fileMeta').textContent = 'Gambar OCR selesai';
        }
        updateSourceWords();
        showToast('Isi dokumen berhasil diekstrak!');
      } catch (err) {
        showToast('Gagal membaca file. Pastikan format didukung.', 'error');
      }
    }
    function clearFile() {
      document.getElementById('fileInput').value = '';
      document.getElementById('fileInfo').classList.add('hidden');
    }
    function loadSample() {
      document.getElementById('sourceText').value = 'LAPORAN ANALISA AKTIFITAS DIGITAL\n1. Pendahuluan\nUntuk meningkatkan kwalitas layanan dan mengurangi resiko kesalahan input, tim melakukan analisa sistim kerja serta feedback dari stakeholder.\n2. Rencana\nH - 14 Persiapan & rapat awal\nH - 7 Sosialisasi ke seluruh unit';
      updateSourceWords();
    }
    function updateSourceWords() {
      const t = document.getElementById('sourceText').value.trim();
      document.getElementById('sourceWords').textContent = (t ? t.split(/\s+/).length : 0) + ' kata';
    }

    const GENERAL_LIBRARY = {
      berita_acara: {
        name: 'Berita Acara',
        code: 'BA',
        templates: [
          { id: 'ba_rapat', code: 'BA-01', name: '1. Berita Acara Rapat / Musyawarah', structure: 'Kop Surat → Judul & Nomor → Hari/Tanggal/Tempat/Pimpinan → Daftar Hadir → Pokok Pembahasan → Kesimpulan/Keputusan → Tanda Tangan' },
          { id: 'ba_serah_terima', code: 'BA-02', name: '2. Berita Acara Serah Terima (BAST)', structure: 'Kop Surat → Judul & Nomor → Identitas Pihak I & II → Rincian Barang/Pekerjaan & Kondisi → Pernyataan Serah Terima → Tanda Tangan & Saksi' },
          { id: 'ba_pemeriksaan', code: 'BA-03', name: '3. Berita Acara Pemeriksaan / Verifikasi', structure: 'Kop Surat → Judul & Nomor → Dasar Pemeriksaan → Tim Pemeriksa → Temuan & Catatan → Rekomendasi → Tanda Tangan' },
          { id: 'ba_kejadian', code: 'BA-04', name: '4. Berita Acara Kejadian / Klarifikasi', structure: 'Kop Surat → Judul & Nomor → Waktu & Lokasi → Kronologi Kejadian → Pihak Terlibat & Saksi → Tindak Lanjut → Tanda Tangan' },
          { id: 'ba_kehilangan', code: 'BA-05', name: '5. Berita Acara Kehilangan / Kerusakan', structure: 'Kop Surat → Judul & Nomor → Identitas Pelapor → Rincian Barang/Dokumen → Kronologi → Pernyataan → Tanda Tangan' }
        ]
      },
      surat_resmi: {
        name: 'Surat Resmi & Korespondensi',
        code: 'SR',
        templates: [
          { id: 'sr_undangan', code: 'SR-01', name: '1. Surat Undangan Resmi', structure: 'Kop Surat → Nomor/Lampiran/Perihal → Tujuan → Pembuka → Hari/Tanggal/Waktu/Tempat/Agenda → Penutup → Tanda Tangan' },
          { id: 'sr_pemberitahuan', code: 'SR-02', name: '2. Surat Pemberitahuan / Edaran', structure: 'Kop Surat → Nomor/Hal → Tujuan → Latar Belakang → Isi Pemberitahuan & Ketentuan → Penutup → Tanda Tangan' },
          { id: 'sr_permohonan', code: 'SR-03', name: '3. Surat Permohonan / Pengajuan', structure: 'Kop Surat → Nomor/Lampiran/Hal → Tujuan → Alasan & Rincian Permohonan → Lampiran → Penutup → Tanda Tangan' },
          { id: 'sr_pengantar', code: 'SR-04', name: '4. Surat Pengantar Dokumen', structure: 'Kop Surat → Nomor → Tujuan → Tabel Rincian Berkas/Jumlah/Keterangan → Penutup → Tanda Tangan' },
          { id: 'sr_tugas', code: 'SR-05', name: '5. Surat Tugas / Perjalanan Dinas', structure: 'Kop Surat → Judul & Nomor → Dasar → Identitas Penerima Tugas → Tugas/Lokasi/Periode → Penutup → Tanda Tangan' }
        ]
      },
      pernyataan_kuasa: {
        name: 'Surat Pernyataan & Kuasa Umum',
        code: 'SP',
        templates: [
          { id: 'sp_umum', code: 'SP-01', name: '1. Surat Pernyataan Umum', structure: 'Kop Surat (opsional) → Judul → Identitas Yang Menyatakan → Butir Pernyataan → Sanksi/Pertanggungjawaban → Kota/Tanggal & Materai' },
          { id: 'sp_kesanggupan', code: 'SP-02', name: '2. Surat Pernyataan Kesanggupan', structure: 'Judul → Identitas → Uraian Kewajiban & Tenggat → Pernyataan Sanksi → Kota/Tanggal & Materai' },
          { id: 'sp_bebas_sengketa', code: 'SP-03', name: '3. Pernyataan Bebas Sengketa / Tanggungan', structure: 'Judul → Identitas → Objek → Pernyataan Bebas Sengketa/Beban → Kota/Tanggal, Materai & Saksi' },
          { id: 'sp_kuasa_umum', code: 'SP-04', name: '4. Surat Kuasa Umum', structure: 'Judul → Identitas Pemberi Kuasa → Identitas Penerima Kuasa → Batas Kewenangan → Hak Substitusi → Tanda Tangan & Materai' },
          { id: 'sp_izin', code: 'SP-05', name: '5. Surat Izin / Persetujuan', structure: 'Judul → Identitas Pemberi Izin → Identitas Penerima Izin → Tujuan/Waktu/Lokasi → Penutup → Tanda Tangan' }
        ]
      },
      keterangan: {
        name: 'Surat Keterangan & Rekomendasi',
        code: 'SK',
        templates: [
          { id: 'sk_kerja', code: 'SK-01', name: '1. Surat Keterangan Kerja / Aktif', structure: 'Kop Surat → Judul & Nomor → Identitas Pimpinan → Identitas Pegawai (Jabatan/Masa Kerja) → Tujuan Surat → Tanda Tangan' },
          { id: 'sk_domisili', code: 'SK-02', name: '2. Surat Keterangan Domisili / Usaha', structure: 'Kop Surat → Judul & Nomor → Identitas Pejabat → Data Pemohon & Alamat/Usaha → Keterangan → Tanda Tangan' },
          { id: 'sk_rekomendasi', code: 'SK-03', name: '3. Surat Rekomendasi / Referensi', structure: 'Kop Surat → Judul & Nomor → Identitas Pemberi Rekomendasi → Penilaian Kompetensi/Integritas → Penutup → Tanda Tangan' },
          { id: 'sk_paklaring', code: 'SK-04', name: '4. Surat Pengalaman Kerja (Paklaring)', structure: 'Kop Surat → Judul & Nomor → Identitas Eks-Karyawan → Masa Kerja & Posisi → Apresiasi & Penutup → Tanda Tangan' }
        ]
      },
      sdm_org: {
        name: 'Administrasi SDM & Organisasi',
        code: 'SDM',
        templates: [
          { id: 'sdm_sk', code: 'SDM-01', name: '1. SK Pengangkatan / Penetapan', structure: 'Kop Surat → Judul & Nomor → Menimbang → Mengingat → Memutuskan/Menetapkan (Diktum KESATU s.d. KETIGA) → Tanda Tangan' },
          { id: 'sdm_sp', code: 'SDM-02', name: '2. Surat Peringatan (SP) Kerja', structure: 'Kop Surat → Judul & Nomor → Identitas Karyawan → Rincian Pelanggaran → Peringatan & Masa Berlaku → Tanda Tangan' },
          { id: 'sdm_mou', code: 'SDM-03', name: '3. Perjanjian Kerja Sama (MoU Sederhana)', structure: 'Kop Surat → Judul & Nomor → Para Pihak → Maksud & Tujuan → Ruang Lingkup, Hak & Kewajiban → Jangka Waktu → Tanda Tangan' },
          { id: 'sdm_notula', code: 'SDM-04', name: '4. Notula Rapat Resmi', structure: 'Kop Surat → Judul → Tanggal/Tempat/Pimpinan/Peserta → Agenda → Ringkasan Diskusi → Action Items & PIC → Tanda Tangan' },
          { id: 'sdm_resign', code: 'SDM-05', name: '5. Surat Pengunduran Diri (Resign)', structure: 'Kota/Tanggal → Tujuan → Identitas → Pernyataan & Tanggal Efektif → Ucapan Terima Kasih → Tanda Tangan' }
        ]
      },
      publikasi: {
        name: 'Makalah, Laporan & Publikasi',
        code: 'ML',
        templates: [
          { id: 'ml_makalah', code: 'ML-01', name: '1. Makalah / Karya Tulis (SLI-2023)', structure: 'Judul & Penulis → Abstrak → Pendahuluan → Pembahasan → Simpulan & Saran → Daftar Pustaka' },
          { id: 'ml_laporan', code: 'ML-02', name: '2. Laporan Kegiatan / Pelaksanaan', structure: 'Kop Surat → Judul → Latar Belakang → Tujuan → Pelaksanaan & Hasil → Evaluasi/Kendala → Penutup & Tanda Tangan' },
          { id: 'ml_artikel', code: 'ML-03', name: '3. Artikel / Opini / Press Release', structure: 'Headline → Dateline → Lead → Isi & Kutipan Narasumber → Latar Belakang → Kontak Media' },
          { id: 'ml_ringkasan', code: 'ML-04', name: '4. Ringkasan Eksekutif / Terjemahan Umum', structure: 'Judul → Ringkasan Utama → Poin-poin Kunci → Rekomendasi / Tindak Lanjut' }
        ]
      }
    };

    function getSelectedGenMeta() {
      const catEl = document.getElementById('genCat');
      const tplEl = document.getElementById('genTpl');
      const catKey = (catEl && catEl.value) || 'berita_acara';
      const cat = GENERAL_LIBRARY[catKey] || GENERAL_LIBRARY.berita_acara;
      const tpl = cat.templates.find(t => tplEl && t.id === tplEl.value) || cat.templates[0];
      return { catKey, cat, tpl };
    }

    function initGeneralStudio() {
      const catSel = document.getElementById('genCat');
      if (!catSel) return;
      const prevCat = catSel.value;
      const prevTpl = (document.getElementById('genTpl') && document.getElementById('genTpl').value) || '';
      if (catSel.options.length !== Object.keys(GENERAL_LIBRARY).length || !catSel.value) {
        catSel.innerHTML = Object.entries(GENERAL_LIBRARY).map(([k, v]) => `<option value="${k}">${escapeHtml(v.name)} (${v.code})</option>`).join('');
        if (prevCat && GENERAL_LIBRARY[prevCat]) catSel.value = prevCat;
      }
      const dateEl = document.getElementById('genDate');
      if (dateEl && !dateEl.value) dateEl.value = new Date().toISOString().slice(0, 10);
      const tplSel = document.getElementById('genTpl');
      if (!tplSel || tplSel.options.length === 0 || !prevTpl) {
        onGenCatChange();
      } else {
        onGenTplChange();
      }
      syncKopToGeneral();
    }

    function onGenCatChange() {
      const { cat } = getSelectedGenMeta();
      const tplSel = document.getElementById('genTpl');
      if (tplSel) tplSel.innerHTML = cat.templates.map(t => `<option value="${t.id}">${escapeHtml(t.name)}</option>`).join('');
      onGenTplChange();
    }

    const GENERAL_FIELD_SCHEMAS = {
      ba_rapat: [
        { k: 'waktu', label: 'Hari / Tanggal / Waktu', ph: 'mis. Senin, 1 Jan 2027 · 09.00 WIB' },
        { k: 'tempat', label: 'Tempat / Lokasi Rapat', ph: 'mis. Balai Warga RT 009' },
        { k: 'pimpinan', label: 'Pimpinan Rapat & Notulis', ph: 'mis. Ketua RT / Sekretaris' },
        { k: 'hadir', label: 'Daftar Hadir / Peserta', ph: 'mis. 25 orang warga & pengurus' },
        { k: 'pembahasan', label: 'Pokok Pembahasan / Agenda', type: 'textarea', full: true, ph: 'Tuliskan poin-poin pembahasan rapat...' },
        { k: 'keputusan', label: 'Kesimpulan / Keputusan Rapat', type: 'textarea', full: true, ph: 'Tuliskan hasil keputusan atau tindak lanjut...' },
        { k: 'ttd', label: 'Penandatangan (Pimpinan / Notulis / Saksi)', full: true, ph: 'mis. Nama Ketua Rapat & Nama Notulis' }
      ],
      ba_serah_terima: [
        { k: 'pihak1', label: 'Identitas Pihak I (Yang Menyerahkan)', type: 'textarea', full: true, ph: 'Nama, Jabatan/NIK, Instansi/Alamat' },
        { k: 'pihak2', label: 'Identitas Pihak II (Yang Menerima)', type: 'textarea', full: true, ph: 'Nama, Jabatan/NIK, Instansi/Alamat' },
        { k: 'barang', label: 'Rincian Barang / Pekerjaan & Kondisi', type: 'textarea', full: true, ph: 'mis. 1 unit laptop Lenovo (kondisi baik & lengkap)...' },
        { k: 'pernyataan', label: 'Pernyataan Serah Terima', type: 'textarea', full: true, ph: 'mis. Barang/pekerjaan telah diperiksa dan diterima dalam keadaan baik.' },
        { k: 'saksi', label: 'Saksi-Saksi (Opsional)', full: true, ph: 'mis. Saksi 1: ..., Saksi 2: ...' }
      ],
      ba_pemeriksaan: [
        { k: 'dasar', label: 'Dasar Pemeriksaan / Verifikasi', full: true, ph: 'mis. Surat Tugas No. ...' },
        { k: 'tim', label: 'Tim Pemeriksa / Verifikator', full: true, ph: 'Nama & jabatan pemeriksa' },
        { k: 'objek', label: 'Objek / Dokumen Yang Diperiksa', ph: 'mis. Berkas LPJ / Fisik Barang' },
        { k: 'waktu_lokasi', label: 'Waktu & Lokasi Pemeriksaan', ph: 'mis. 1 Jan 2027 · Kantor' },
        { k: 'temuan', label: 'Temuan & Catatan', type: 'textarea', full: true, ph: 'Uraikan hasil pemeriksaan...' },
        { k: 'rekomendasi', label: 'Rekomendasi / Tindak Lanjut', type: 'textarea', full: true, ph: 'Langkah perbaikan yang disarankan...' }
      ],
      ba_kejadian: [
        { k: 'waktu_lokasi', label: 'Waktu & Lokasi Kejadian', full: true, ph: 'mis. Jumat, 1 Jan 2027 pukul 14.00 WIB di ...' },
        { k: 'pihak', label: 'Pihak Terlibat & Saksi', full: true, ph: 'Nama pihak terkait dan saksi mata' },
        { k: 'kronologi', label: 'Kronologi Kejadian', type: 'textarea', full: true, ph: 'Jelaskan urutan kejadian secara objektif...' },
        { k: 'tindak_lanjut', label: 'Tindak Lanjut / Penyelesaian', type: 'textarea', full: true, ph: 'Kesepakatan atau tindakan yang diambil...' }
      ],
      ba_kehilangan: [
        { k: 'pelapor', label: 'Identitas Pelapor (Nama / NIK / Alamat)', type: 'textarea', full: true, ph: 'Nama lengkap, NIK, alamat, kontak' },
        { k: 'barang', label: 'Rincian Barang / Dokumen Hilang atau Rusak', type: 'textarea', full: true, ph: 'Jenis, merek/nomor seri, perkiraan nilai' },
        { k: 'kronologi', label: 'Waktu, Lokasi & Kronologi', type: 'textarea', full: true, ph: 'Jelaskan kronologi kehilangan/kerusakan...' },
        { k: 'pernyataan', label: 'Pernyataan Pelapor', full: true, ph: 'Menyatakan laporan dibuat sebenar-benarnya' }
      ],
      sr_undangan: [
        { k: 'tujuan', label: 'Kepada / Tujuan Undangan', full: true, ph: 'mis. Yth. Bapak/Ibu Pengurus & Warga' },
        { k: 'lampiran', label: 'Lampiran / Perihal', ph: 'mis. 1 berkas / Undangan Rapat' },
        { k: 'waktu', label: 'Hari / Tanggal / Waktu Acara', ph: 'mis. Minggu, 3 Jan 2027 · 19.30 WIB' },
        { k: 'tempat', label: 'Tempat / Link Acara', ph: 'mis. Aula Serbaguna / Zoom' },
        { k: 'agenda', label: 'Agenda / Isi Undangan', type: 'textarea', full: true, ph: 'Rincian agenda acara...' },
        { k: 'ttd', label: 'Penandatangan (Nama & Jabatan)', full: true, ph: 'mis. Ketua Panitia / Direktur' }
      ],
      sr_pemberitahuan: [
        { k: 'tujuan', label: 'Ditujukan Kepada', ph: 'mis. Seluruh Karyawan / Warga' },
        { k: 'perihal', label: 'Perihal Pemberitahuan', ph: 'mis. Jadwal Libur / Perubahan Aturan' },
        { k: 'isi', label: 'Latar Belakang & Isi Pemberitahuan', type: 'textarea', full: true, ph: 'Tuliskan informasi utama dan ketentuan...' },
        { k: 'berlaku', label: 'Tanggal Mulai Berlaku / Batas Waktu', ph: 'mis. Mulai 5 Jan 2027' },
        { k: 'ttd', label: 'Penandatangan (Nama & Jabatan)', ph: 'mis. Kepala Unit / Ketua' }
      ],
      sr_permohonan: [
        { k: 'tujuan', label: 'Tujuan Permohonan', ph: 'mis. Kepala Dinas / Pimpinan PT ...' },
        { k: 'perihal', label: 'Perihal / Jenis Permohonan', ph: 'mis. Permohonan Izin Kegiatan' },
        { k: 'alasan', label: 'Alasan & Rincian Permohonan', type: 'textarea', full: true, ph: 'Uraikan maksud, tujuan, dan rincian permohonan...' },
        { k: 'lampiran', label: 'Daftar Lampiran', full: true, ph: 'mis. Fotokopi KTP, Proposal, Surat Pengantar' },
        { k: 'ttd', label: 'Pemohon (Nama & Kontak)', full: true, ph: 'Nama pemohon & nomor HP' }
      ],
      sr_pengantar: [
        { k: 'tujuan', label: 'Tujuan Pengiriman', full: true, ph: 'Yth. Nama / Instansi penerima' },
        { k: 'rincian', label: 'Daftar Berkas / Jumlah / Keterangan', type: 'textarea', full: true, ph: '1. Laporan Bulanan — 1 rangkap — Disampaikan dengan hormat' },
        { k: 'ttd', label: 'Pengirim (Nama & Jabatan)', full: true, ph: 'Nama pengirim' }
      ],
      sr_tugas: [
        { k: 'dasar', label: 'Dasar Penugasan', full: true, ph: 'mis. Undangan / Disposisi Pimpinan' },
        { k: 'penerima', label: 'Identitas Penerima Tugas (Nama/NIP/Jabatan)', type: 'textarea', full: true, ph: 'Daftar pegawai yang ditugaskan...' },
        { k: 'tugas', label: 'Uraian Tugas / Tujuan Perjalanan', type: 'textarea', full: true, ph: 'Tugas yang harus dilaksanakan...' },
        { k: 'periode', label: 'Lokasi & Periode Tugas', full: true, ph: 'mis. Bandung, 5–7 Jan 2027' },
        { k: 'ttd', label: 'Pemberi Tugas (Nama & Jabatan)', full: true, ph: 'Nama pejabat' }
      ],
      sp_umum: [
        { k: 'identitas', label: 'Identitas Yang Menyatakan (Nama/NIK/Alamat)', type: 'textarea', full: true, ph: 'Nama lengkap, TTL, NIK, pekerjaan, alamat' },
        { k: 'isi', label: 'Isi / Butir Pernyataan', type: 'textarea', full: true, ph: '1. ... \n2. ...' },
        { k: 'sanksi', label: 'Klausul Pertanggungjawaban / Materai', full: true, ph: 'Siap bertanggung jawab apabila pernyataan tidak benar.' }
      ],
      sp_kesanggupan: [
        { k: 'identitas', label: 'Identitas Yang Menyatakan', type: 'textarea', full: true, ph: 'Nama, NIK, jabatan/alamat' },
        { k: 'kewajiban', label: 'Uraian Kewajiban & Tenggat Waktu', type: 'textarea', full: true, ph: 'Kewajiban yang disanggupi beserta batas waktu...' },
        { k: 'sanksi', label: 'Konsekuensi / Sanksi Jika Wanprestasi', full: true, ph: 'Sanksi yang disepakati...' }
      ],
      sp_bebas_sengketa: [
        { k: 'identitas', label: 'Identitas Pemilik / Yang Menyatakan', type: 'textarea', full: true, ph: 'Nama, NIK, alamat' },
        { k: 'objek', label: 'Rincian Objek (Tanah / Kendaraan / Aset)', type: 'textarea', full: true, ph: 'SHM/BPKB, luas/spesifikasi, lokasi' },
        { k: 'saksi', label: 'Saksi-Saksi (Opsional)', full: true, ph: 'Nama saksi 1 & saksi 2' }
      ],
      sp_kuasa_umum: [
        { k: 'pemberi', label: 'Identitas Pemberi Kuasa (Nama/NIK/Alamat)', type: 'textarea', full: true, ph: 'Nama lengkap, NIK, alamat' },
        { k: 'penerima', label: 'Identitas Penerima Kuasa (Nama/NIK/Alamat)', type: 'textarea', full: true, ph: 'Nama lengkap, NIK, alamat' },
        { k: 'kewenangan', label: 'Batas Kewenangan / Keperluan Kuasa', type: 'textarea', full: true, ph: 'mis. Mengurus pengambilan dokumen STNK/BPKB...' },
        { k: 'substitusi', label: 'Hak Substitusi', ph: 'Dengan / Tanpa hak substitusi' }
      ],
      sp_izin: [
        { k: 'pemberi', label: 'Identitas Pemberi Izin', ph: 'Nama, jabatan/hubungan, kontak' },
        { k: 'penerima', label: 'Identitas Penerima Izin', ph: 'Nama, NIK/jabatan' },
        { k: 'detail', label: 'Tujuan, Waktu & Lokasi Izin', type: 'textarea', full: true, ph: 'Kegiatan/izin yang diberikan beserta jadwal & tempat...' }
      ],
      sk_kerja: [
        { k: 'pimpinan', label: 'Identitas Pimpinan / HRD', ph: 'Nama & jabatan penandatangan' },
        { k: 'pegawai', label: 'Identitas Pegawai (Nama/NIP/Jabatan)', type: 'textarea', full: true, ph: 'Nama lengkap, jabatan, divisi, sejak tanggal...' },
        { k: 'tujuan', label: 'Tujuan Penggunaan Surat', full: true, ph: 'mis. Persyaratan administrasi bank / visa' }
      ],
      sk_domisili: [
        { k: 'pejabat', label: 'Pejabat / Pengurus Yang Menerangkan', ph: 'Nama & jabatan' },
        { k: 'pemohon', label: 'Identitas Pemohon / Nama Usaha', type: 'textarea', full: true, ph: 'Nama/NIK atau Nama Usaha & bidang usaha' },
        { k: 'alamat', label: 'Alamat Domisili / Lokasi Usaha', type: 'textarea', full: true, ph: 'Alamat lengkap RT/RW Kel/Desa Kec Kota/Kab' }
      ],
      sk_rekomendasi: [
        { k: 'pemberi', label: 'Pemberi Rekomendasi (Nama/Jabatan)', ph: 'Nama & hubungan profesional' },
        { k: 'kandidat', label: 'Nama Yang Direkomendasikan', ph: 'Nama lengkap' },
        { k: 'penilaian', label: 'Kompetensi, Prestasi & Integritas', type: 'textarea', full: true, ph: 'Uraikan kelebihan dan alasan rekomendasi...' }
      ],
      sk_paklaring: [
        { k: 'pimpinan', label: 'Pejabat Penandatangan (HRD/Direktur)', ph: 'Nama & jabatan' },
        { k: 'karyawan', label: 'Identitas Eks-Karyawan', ph: 'Nama lengkap & NIK/NIP' },
        { k: 'masa_kerja', label: 'Posisi & Masa Kerja', ph: 'mis. Staff Admin · 2023 s.d. 2026' },
        { k: 'catatan', label: 'Catatan Performa / Alasan Berhenti', full: true, ph: 'mis. Berkinerja baik & mengundurkan diri baik-baik' }
      ],
      sdm_sk: [
        { k: 'menimbang', label: 'Menimbang (Alasan Penetapan)', type: 'textarea', full: true, ph: 'a. bahwa...\nb. bahwa...' },
        { k: 'mengingat', label: 'Mengingat (Dasar Hukum / AD-ART)', type: 'textarea', full: true, ph: '1. ...\n2. ...' },
        { k: 'diktum', label: 'Memutuskan / Menetapkan (KESATU s.d. KETIGA)', type: 'textarea', full: true, ph: 'KESATU: Mengangkat Saudara/i...' },
        { k: 'ttd', label: 'Pejabat Penetap', full: true, ph: 'Nama & jabatan' }
      ],
      sdm_sp: [
        { k: 'karyawan', label: 'Identitas Karyawan (Nama/NIK/Jabatan)', ph: 'Nama, jabatan, divisi' },
        { k: 'level', label: 'Tingkat Peringatan', ph: 'SP I / SP II / SP III' },
        { k: 'pelanggaran', label: 'Rincian Pelanggaran & Tanggal', type: 'textarea', full: true, ph: 'Jelaskan pelanggaran yang dilakukan...' },
        { k: 'masa_berlaku', label: 'Masa Berlaku & Sanksi Lanjutan', full: true, ph: 'mis. Berlaku 6 bulan sejak tanggal diterbitkan' }
      ],
      sdm_mou: [
        { k: 'pihak1', label: 'Identitas Pihak Pertama', type: 'textarea', full: true, ph: 'Nama, jabatan, nama perusahaan/organisasi, alamat' },
        { k: 'pihak2', label: 'Identitas Pihak Kedua', type: 'textarea', full: true, ph: 'Nama, jabatan, nama perusahaan/organisasi, alamat' },
        { k: 'tujuan', label: 'Maksud & Tujuan Kerja Sama', type: 'textarea', full: true, ph: 'Tujuan kerja sama para pihak...' },
        { k: 'ruang_lingkup', label: 'Ruang Lingkup, Hak & Kewajiban', type: 'textarea', full: true, ph: 'Hak dan kewajiban masing-masing pihak...' },
        { k: 'jangka_waktu', label: 'Jangka Waktu Berlaku', full: true, ph: 'mis. 1 (satu) tahun sejak ditandatangani' }
      ],
      sdm_notula: [
        { k: 'waktu_tempat', label: 'Hari / Tanggal / Tempat', ph: 'mis. Senin, 1 Jan 2027 · Ruang Rapat' },
        { k: 'pimpinan', label: 'Pimpinan Rapat & Notulis', ph: 'Nama pimpinan & notulis' },
        { k: 'peserta', label: 'Peserta Hadir', full: true, ph: 'Daftar nama / jumlah peserta' },
        { k: 'agenda', label: 'Agenda & Ringkasan Diskusi', type: 'textarea', full: true, ph: 'Poin pembahasan utama...' },
        { k: 'action_items', label: 'Action Items, PIC & Tenggat', type: 'textarea', full: true, ph: '1. Tugas — PIC — Deadline' }
      ],
      sdm_resign: [
        { k: 'tujuan', label: 'Ditujukan Kepada (Atasan / HRD)', ph: 'Yth. Manager HRD PT ...' },
        { k: 'identitas', label: 'Nama, Jabatan & Divisi', ph: 'Nama lengkap / posisi' },
        { k: 'efektif', label: 'Tanggal Efektif Pengunduran Diri', ph: 'mis. 31 Januari 2027' },
        { k: 'alasan', label: 'Alasan & Pesan Penutup', type: 'textarea', full: true, ph: 'Alasan singkat & ucapan terima kasih...' }
      ],
      ml_makalah: [
        { k: 'judul', label: 'Judul Makalah / Karya Tulis', full: true, ph: 'Judul lengkap makalah' },
        { k: 'penulis', label: 'Nama Penulis & Afiliasi', full: true, ph: 'Nama, institusi, email' },
        { k: 'abstrak', label: 'Abstrak / Ringkasan Singkat', type: 'textarea', full: true, ph: 'Ringkasan masalah, metode, dan hasil...' },
        { k: 'isi', label: 'Poin Pendahuluan & Pembahasan', type: 'textarea', full: true, ph: 'Latar belakang, rumusan masalah, pembahasan utama...' },
        { k: 'simpulan', label: 'Simpulan, Saran & Daftar Pustaka', type: 'textarea', full: true, ph: 'Simpulan utama dan sumber rujukan...' }
      ],
      ml_laporan: [
        { k: 'judul', label: 'Judul Laporan Kegiatan', full: true, ph: 'mis. Laporan Pelaksanaan Kegiatan ...' },
        { k: 'latar', label: 'Latar Belakang & Tujuan', type: 'textarea', full: true, ph: 'Alasan dan sasaran kegiatan...' },
        { k: 'pelaksanaan', label: 'Pelaksanaan & Hasil Kegiatan', type: 'textarea', full: true, ph: 'Waktu, tempat, peserta, dan capaian...' },
        { k: 'evaluasi', label: 'Evaluasi / Kendala & Saran', type: 'textarea', full: true, ph: 'Kendala di lapangan dan rekomendasi...' }
      ],
      ml_artikel: [
        { k: 'headline', label: 'Judul / Headline', full: true, ph: 'Judul artikel atau siaran pers' },
        { k: 'dateline', label: 'Kota / Tanggal / Penulis', full: true, ph: 'mis. Tangerang, 1 Jan 2027' },
        { k: 'lead', label: 'Teras Berita / Lead', type: 'textarea', full: true, ph: 'Ringkasan 5W+1H di paragraf pembuka...' },
        { k: 'isi', label: 'Isi & Kutipan Narasumber', type: 'textarea', full: true, ph: 'Uraian utama & kutipan...' },
        { k: 'kontak', label: 'Kontak Media (Opsional)', full: true, ph: 'Nama, email, nomor HP' }
      ],
      ml_ringkasan: [
        { k: 'judul', label: 'Judul Dokumen / Ringkasan', full: true, ph: 'Judul ringkasan eksekutif' },
        { k: 'ringkasan', label: 'Ringkasan Utama', type: 'textarea', full: true, ph: 'Intisari utama dokumen...' },
        { k: 'poin', label: 'Poin-Poin Kunci & Rekomendasi', type: 'textarea', full: true, ph: '1. ...\n2. ...' }
      ]
    };

    const genDynamicValues = {};

    function renderGenDynamicFields() {
      const { cat, tpl } = getSelectedGenMeta();
      const wrap = document.getElementById('genDynamicFields');
      const titleEl = document.getElementById('genDynamicTitle');
      if (!wrap) return;
      const schema = GENERAL_FIELD_SCHEMAS[tpl.id] || [
        { k: 'uraian', label: 'Isi / Uraian Utama Dokumen', type: 'textarea', full: true, ph: 'Tuliskan informasi utama dokumen...' }
      ];
      if (titleEl) titleEl.textContent = `Isian Khusus: ${tpl.name.replace(/^\d+\.\s*/, '')} (${tpl.code})`;
      wrap.innerHTML = schema.map(f => {
        const key = `${tpl.id}__${f.k}`;
        const val = genDynamicValues[key] || '';
        const colCls = f.full ? 'sm:col-span-2' : '';
        if (f.type === 'textarea') {
          return `<div class="${colCls}"><label class="block text-[10.5px] font-bold text-slate-600 mb-1">${escapeHtml(f.label)}</label><textarea rows="2" oninput="genDynamicValues['${key}']=this.value" placeholder="${escapeHtml(f.ph || '')}" class="w-full rounded-lg border border-[#d6d3c4] bg-white px-2.5 py-1.5 text-xs leading-relaxed focus:outline-none focus:ring-2 focus:ring-[#435733]/30 custom-scroll">${escapeHtml(val)}</textarea></div>`;
        }
        return `<div class="${colCls}"><label class="block text-[10.5px] font-bold text-slate-600 mb-1">${escapeHtml(f.label)}</label><input type="text" value="${escapeHtml(val)}" oninput="genDynamicValues['${key}']=this.value" placeholder="${escapeHtml(f.ph || '')}" class="w-full rounded-lg border border-[#d6d3c4] bg-white px-2.5 py-1.5 text-xs focus:outline-none focus:ring-2 focus:ring-[#435733]/30"></div>`;
      }).join('');
    }

    function gatherGenDynamicEntries() {
      const { tpl } = getSelectedGenMeta();
      const schema = GENERAL_FIELD_SCHEMAS[tpl.id] || [];
      return schema.map(f => {
        const key = `${tpl.id}__${f.k}`;
        return { label: f.label, value: String(genDynamicValues[key] || '').trim() };
      });
    }

    function onGenTplChange() {
      const { cat, tpl } = getSelectedGenMeta();
      const badge = document.getElementById('genCodeBadge');
      const info = document.getElementById('genTplInfo');
      if (badge) badge.textContent = `Kode: ${tpl.code}`;
      if (info) info.innerHTML = `<strong>${escapeHtml(cat.name)} · ${escapeHtml(tpl.name.replace(/^\d+\.\s*/, ''))}</strong><br><span class="text-slate-600">Struktur: ${escapeHtml(tpl.structure)}</span>`;
      renderGenDynamicFields();
    }

    function syncKopToGeneral() {
      const map = [
        ['useKopSurat', 'genUseKopSurat', 'checked'],
        ['useBlangkoMode', 'genUseBlangkoMode', 'checked'],
        ['kopStandby', 'genKopStandby', 'checked'],
        ['kopName', 'genKopName', 'value'],
        ['kopTagline', 'genKopTagline', 'value'],
        ['kopAddr', 'genKopAddr', 'value'],
        ['kopContact', 'genKopContact', 'value']
      ];
      map.forEach(([srcId, dstId, prop]) => {
        const s = document.getElementById(srcId), d = document.getElementById(dstId);
        if (s && d) d[prop] = s[prop];
      });
      const on = document.getElementById('genUseKopSurat')?.checked;
      document.getElementById('genKopSuratFields')?.classList.toggle('hidden', !on);
      const st = document.getElementById('genKopStandby')?.checked;
      document.getElementById('genKopStandbyBadge')?.classList.toggle('hidden', !st);
      updateKopLogoUi();
      renderKopStyleControls();
    }

    function toggleGenKopSurat() {
      const on = document.getElementById('genUseKopSurat').checked;
      document.getElementById('genKopSuratFields').classList.toggle('hidden', !on);
      const legChk = document.getElementById('useKopSurat');
      if (legChk) { legChk.checked = on; document.getElementById('kopSuratFields')?.classList.toggle('hidden', !on); }
      saveKopStandbyIfOn();
    }

    function syncBlangkoFromGeneral() {
      const on = document.getElementById('genUseBlangkoMode').checked;
      const legChk = document.getElementById('useBlangkoMode');
      if (legChk) legChk.checked = on;
    }

    function syncKopFromGeneral() {
      [['genKopName','kopName'],['genKopTagline','kopTagline'],['genKopAddr','kopAddr'],['genKopContact','kopContact']].forEach(([s, d]) => {
        const se = document.getElementById(s), de = document.getElementById(d);
        if (se && de) de.value = se.value;
      });
      saveKopStandbyIfOn();
    }

    function toggleGenKopStandby() {
      const on = document.getElementById('genKopStandby').checked;
      const leg = document.getElementById('kopStandby');
      if (leg) leg.checked = on;
      document.getElementById('genKopStandbyBadge')?.classList.toggle('hidden', !on);
      toggleKopStandby();
    }

    function renderGenKopSuratHtml() {
      if (!document.getElementById('genUseKopSurat')?.checked) return '';
      const isBlank = document.getElementById('genUseBlangkoMode')?.checked;
      const name = (document.getElementById('genKopName')?.value || '').trim() || (isBlank ? '............................................................' : 'NAMA INSTANSI / PERUSAHAAN / ORGANISASI');
      const tag = (document.getElementById('genKopTagline')?.value || '').trim() || (isBlank ? 'Sub-judul / Unit Kerja / Bidang' : '');
      const addr = (document.getElementById('genKopAddr')?.value || '').trim() || (isBlank ? 'Alamat: ................................................................' : '');
      const contact = (document.getElementById('genKopContact')?.value || '').trim() || (isBlank ? 'Telp: ....................  |  Email: ....................' : '');
      return buildKopTableHtml({ name, tag, addr, contact });
    }

    async function processDocument() {
      const srcEl = document.getElementById('sourceText');
      const { cat: _cat0, tpl: _tpl0 } = getSelectedGenMeta();
      const _dynEntries = gatherGenDynamicEntries();
      const _isBlank0 = !!document.getElementById('genUseBlangkoMode')?.checked;
      const _dynText = _dynEntries.map(e => `${e.label}: ${e.value || (_isBlank0 ? '....................' : '(belum diisi)')}`).join('\n');
      const raw = (srcEl ? srcEl.value.trim() : '') || `Buat draf lengkap ${_tpl0.name.replace(/^\d+\.\s*/, '')} dalam kategori ${_cat0.name} (Kode: ${_tpl0.code}) sesuai struktur: ${_tpl0.structure}.\n\nData yang telah diisi:\n${_dynText}`;
      const note = document.getElementById('processNote');
      let aiErrorMsg = '';
      if (getAiKey()) {
        note.classList.remove('hidden');
        const std = document.getElementById('writingStandard').value;
        const lang = document.getElementById('targetLang').selectedOptions[0].text;
        const langVal = document.getElementById('targetLang').value;
        const { cat, tpl } = getSelectedGenMeta();
        const genNum = (document.getElementById('genDocNumber')?.value || '').trim();
        const genCity = (document.getElementById('genCity')?.value || '').trim();
        const genDateText = formatDateId(document.getElementById('genDate')?.value || '');
        const isGenBlank = !!document.getElementById('genUseBlangkoMode')?.checked;
        const prompt = `Anda adalah editor profesional dan penerjemah resmi. Susun ulang dokumen berikut agar SANGAT RAPI dengan HTML bersih (tag <h1>, <h2>, <h3>, <p>, <ul>, <ol>, <li>, <table>, <thead>, <tbody>, <tr>, <th>, <td>, <strong>, <em> tanpa backtick markdown). JANGAN membuat ulang Kop Surat karena Kop Surat ditempelkan terpisah oleh sistem.
- Kategori Dokumen: ${cat.name} (Kode: ${tpl.code})
- Jenis Dokumen: ${tpl.name.replace(/^\d+\.\s*/, '')}
- Struktur acuan: ${tpl.structure}
- Nomor Dokumen: ${genNum || (isGenBlank ? '....................' : '(tidak diisi)')}
- PENGEMBANGAN ISI OTOMATIS (WAJIB): Meskipun input pengguna sangat singkat atau ada kolom yang kosong, Kembangkan & OLah menjadi DOKUMEN RESMI LENGKAP siap pakai dengan kalimat pembuka, isi, rincian, harapan/tindak lanjut, dan penutup yang sopan & profesional (JANGAN pernah menulis "(belum diisi)" atau hanya mengulang daftar "Label: nilai" mentah!).
- KHUSUS SURAT UNDANGAN / SURAT RESMI (SR-01 s.d. SR-05):
  1. Baris Kota & Tanggal di kanan atas: <p style="text-align:right;margin:0 0 10px 0;">[Kota], [Tanggal]</p>
  2. Tabel <table class="no-border" style="width:100%;margin:0 0 12px 0;"> berisi 3 kolom (Label | : | Nilai) untuk Nomor, Lampiran, dan Perihal.
  3. Blok Kepada Yth. / Nama / Di Tempat.
  4. Salam pembuka (<em>Assalamu'alaikum Warahmatullahi Wabarakatuh.</em> lalu Dengan hormat,), paragraf pengantar resmi.
  5. Tabel <table class="no-border" style="width:100%;margin:8px 0;"> berisi 3 kolom (Label | : | Nilai) untuk Hari/Tanggal, Waktu, Tempat, Agenda.
  6. Daftar bernomor (<ol>) susunan/poin agenda acara (mis. Pembukaan, Penyampaian materi/laporan, Diskusi/tanya jawab, Penutup).
  7. Paragraf harapan kehadiran, penutup resmi, salam penutup.
- TATA LETAK JUDUL & NOMOR (UNTUK NON-SURAT seperti Berita Acara/SK/Pernyataan): Letakkan judul (<h1>) rata tengah dengan margin bawah rapat (style="text-align:center;margin:0 0 2px 0;"), lalu tepat di bawahnya baris Nomor WAJIB rata tengah dan rapat (style="text-align:center;margin:0 0 12px 0;font-size:0.95em;"). JANGAN pernah menaruh Nomor rata kiri!
- TABEL TANDA TANGAN WAJIB: Untuk bagian tanda tangan (Pimpinan Rapat, Notulis, Saksi, dll.), gunakan <table class="sig-table" style="width:100%;border:none;margin-top:20px;"> tanpa background abu-abu dan tanpa garis kotak.
- Kota & Tanggal: ${genCity || (isGenBlank ? '................' : '[Kota]')}, ${genDateText}
- Mode Blangko Kosong: ${isGenBlank ? 'AKTIF (isi garis titik-titik .................... untuk data yang belum tersedia)' : 'Tidak aktif'}
- Gaya bahasa: ${currentTone}
- Standar penulisan: ${std}
- Bahasa OUTPUT WAJIB: ${lang} (${langVal === 'id' ? 'Bahasa Indonesia baku sesuai KBBI VI & miringkan istilah asing dengan <em>' : 'TERJEMAHKAN SELURUH ISI DOKUMEN SECARA LENGKAP ke ' + lang})
- Hapus footer halaman yang berulang & angka halaman nyasar.

Teks dokumen:
${raw.slice(0, 14000)}`;
        const r = await callGeminiWithDiscovery(prompt, note);
        if (r.ok) {
          const _cleanGenHtml = r.html.replace(/<p[^>]*>(\s*(?:<strong>)?\s*Nomor\s*:)/gi, '<p style="text-align:center;margin:0 0 12px 0;font-size:0.95em;">$1').replace(/<h1([^>]*)>/gi, '<h1 style="text-align:center;margin:0 0 2px 0;">');
          document.getElementById('printArea').innerHTML = renderGenKopSuratHtml() + _cleanGenHtml;
          applyTypography();
          document.getElementById('statWords').textContent = document.getElementById('printArea').innerText.trim().split(/\s+/).length;
          document.getElementById('auditBadge').textContent = `AI ✓ (${r.model})`;
          document.getElementById('auditList').innerHTML = `<p class="text-emerald-800 font-semibold">✓ Berhasil disusun ulang ke <strong>${escapeHtml(lang)}</strong> oleh <strong>${r.model}</strong>.</p>`;
          note.classList.add('hidden');
          showToast(`Berhasil diproses AI (${r.model})!`);
          return;
        }
        aiErrorMsg = r.error;
        note.textContent = `⚠ AI gagal — ${aiErrorMsg}`;
      }

      let txt = raw, typoCount = 0;
      const italicSet = new Set();
      Object.keys(KBBI_TYPOS).forEach(bad => {
        const re = new RegExp(`\\b${bad}\\b`, 'gi');
        if (re.test(txt)) { typoCount++; txt = txt.replace(re, KBBI_TYPOS[bad]); }
      });
      const lines = txt.split(/\r?\n/).map(l => l.trim());
      const freq = {};
      lines.forEach(l => {
        if (!l) return;
        const norm = l.replace(/[\s\-–]*\b\d{1,3}$/, '').trim().toLowerCase();
        if (norm.length >= 12) freq[norm] = (freq[norm] || 0) + 1;
      });
      const cleaned = lines.filter(l => {
        if (!l) return true;
        if (/^\d{1,3}$/.test(l)) return false;
        const norm = l.replace(/[\s\-–]*\b\d{1,3}$/, '').trim().toLowerCase();
        return !(freq[norm] >= 2);
      });
      const italicize = (s) => {
        let out = s;
        FOREIGN_TERMS.forEach(term => {
          const re = new RegExp(`(?<!<em>)\\b(${term})\\b(?!</em>)`, 'gi');
          if (re.test(out)) { italicSet.add(term); out = out.replace(re, '<em>$1</em>'); }
        });
        return out;
      };
      const { cat, tpl } = getSelectedGenMeta();
      const genNum = (document.getElementById('genDocNumber')?.value || '').trim();
      const genCity = (document.getElementById('genCity')?.value || '').trim();
      const genDateText = formatDateId(document.getElementById('genDate')?.value || '');
      const isGenBlank = !!document.getElementById('genUseBlangkoMode')?.checked;
      const title = cleaned.find(Boolean) || tpl.name.replace(/^\d+\.\s*/, '').toUpperCase();
      const genKop = renderGenKopSuratHtml();
      let parts = [];
      if (genKop) parts.push(genKop);
      parts.push(`<div style="text-align:center;border-bottom:${genKop ? '1px solid #cbd5e1' : '2.5px double #182214'};padding-bottom:8px;margin-bottom:14px;"><h1>${escapeHtml(title.toUpperCase())}</h1><p style="text-align:center;font-size:0.85em;color:#475569;">Kategori: <strong>${escapeHtml(cat.name)}</strong> · Kode: <strong>${escapeHtml(tpl.code)}</strong>${genNum ? ` · Nomor: <strong>${escapeHtml(genNum)}</strong>` : (isGenBlank ? ' · Nomor: <strong>....................</strong>' : '')}<br>Standar: <strong>${escapeHtml(document.getElementById('writingStandard').value)}</strong> · Gaya: <strong>${currentTone}</strong>${(genCity || isGenBlank) ? ` · ${escapeHtml(genCity || '................')}, ${escapeHtml(genDateText)}` : ''}</p></div>`);
      let para = '', list = [];
      const flushP = () => { if (para) { parts.push(`<p>${italicize(escapeHtml(para))}</p>`); para = ''; } };
      const flushL = () => { if (list.length) { parts.push('<ul>' + list.map(x => `<li>${x}</li>`).join('') + '</ul>'); list = []; } };
      let started = false;
      for (const l of cleaned) {
        if (!started && l === title) { started = true; continue; }
        if (!l) { flushP(); continue; }
        if (/^(BAGIAN|BAB|PASAL|TUJUAN|SASARAN|DASAR HUKUM|AGENDA|PENUTUP|PENDAHULUAN|SIMPULAN)/i.test(l) && l.length < 95) {
          flushP(); flushL(); parts.push(`<h2>${escapeHtml(l.toUpperCase())}</h2>`);
        } else if (l.length < 75 && !/[.!?]$/.test(l) && !para) {
          list.push(italicize(escapeHtml(l)));
        } else {
          flushL(); para += (para ? ' ' : '') + l;
          if (/[.!?]$/.test(l) && para.length > 140) flushP();
        }
      }
      flushP(); flushL();
      if (_dynEntries && _dynEntries.length) {
        const _dynMap = {};
        _dynEntries.forEach(e => { _dynMap[e.label] = e.value; });
        if (tpl.id === 'sr_undangan') {
          const vTujuan = _dynMap['Kepada / Tujuan Undangan'] || (isGenBlank ? '........................................' : 'Bapak/Ibu/Saudara/i');
          const vLamp = _dynMap['Lampiran / Perihal'] || '';
          const partsLP = vLamp.split('/').map(s => s.trim());
          const lampTxt = partsLP.length > 1 ? partsLP[0] : (isGenBlank ? '-' : '-');
          const perihalTxt = partsLP.length > 1 ? partsLP.slice(1).join(' / ') : (vLamp || 'Undangan Rapat');
          const vWaktuRaw = _dynMap['Hari / Tanggal / Waktu Acara'] || '';
          const vWaktuSplit = vWaktuRaw.split(/[·,](?=\s*\d{1,2}[:.]\d{2})/).map(s => s.trim());
          const vHariTgl = vWaktuSplit[0] || vWaktuRaw || (isGenBlank ? '........................................' : '................');
          const vJam = vWaktuSplit[1] || '09.00 WIB s.d. Selesai';
          const vTempat = _dynMap['Tempat / Link Acara'] || (isGenBlank ? '........................................' : '................');
          const vAgendaRaw = _dynMap['Agenda / Isi Undangan'] || '';
          const agendaLines = vAgendaRaw
            ? vAgendaRaw.split(/\r?\n/).map(s => s.replace(/^\d+[.)]\s*/, '').trim()).filter(Boolean)
            : ['Pembukaan', 'Penyampaian maksud dan tujuan rapat', 'Pembahasan agenda utama dan diskusi', 'Kesimpulan dan kesepakatan bersama', 'Penutup'];
          const vTtd = _dynMap['Penandatangan (Nama & Jabatan)'] || (isGenBlank ? '........................................' : 'Panitia / Pimpinan');
          const kopOut = genKop ? genKop : '';
          parts = [
            kopOut,
            `<p style="text-align:right;margin:0 0 10px 0;">${escapeHtml(genCity || (isGenBlank ? '................' : 'Tangerang'))}, ${escapeHtml(genDateText)}</p>`,
            `<table class="no-border" style="width:100%;margin:0 0 12px 0;border-collapse:collapse;">
              <tr><td style="width:92px;">Nomor</td><td style="width:12px;">:</td><td>${escapeHtml(genNum || (isGenBlank ? '....../UND/....../2027' : '....../UND/....../2027'))}</td></tr>
              <tr><td>Lampiran</td><td>:</td><td>${escapeHtml(lampTxt)}</td></tr>
              <tr><td>Perihal</td><td>:</td><td><strong>${escapeHtml(perihalTxt)}</strong></td></tr>
            </table>`,
            `<p style="margin:0 0 10px 0;">Kepada Yth.<br><strong>${escapeHtml(vTujuan)}</strong><br>Di Tempat</p>`,
            `<p style="margin:0 0 6px 0;"><em>Assalamu'alaikum Warahmatullahi Wabarakatuh.</em></p>`,
            `<p style="margin:0 0 8px 0;">Dengan hormat,</p>`,
            `<p style="margin:0 0 8px 0;text-align:justify;">Sehubungan dengan agenda kegiatan yang telah direncanakan, bersama ini kami bermaksud menyelenggarakan pertemuan dalam rangka membahas <strong>${escapeHtml(perihalTxt)}</strong>. Oleh karena itu, kami mengundang Bapak/Ibu/Saudara/i untuk berkenan hadir pada:</p>`,
            `<table class="no-border" style="width:100%;margin:8px 0 10px 0;border-collapse:collapse;">
              <tr><td style="width:110px;">Hari/Tanggal</td><td style="width:12px;">:</td><td>${escapeHtml(vHariTgl)}</td></tr>
              <tr><td>Waktu</td><td>:</td><td>${escapeHtml(vJam)}</td></tr>
              <tr><td>Tempat</td><td>:</td><td>${escapeHtml(vTempat)}</td></tr>
              <tr><td>Agenda</td><td>:</td><td><strong>${escapeHtml(perihalTxt)}</strong></td></tr>
            </table>`,
            `<p style="margin:0 0 4px 0;">Adapun susunan agenda kegiatan meliputi:</p>`,
            `<ol style="margin:0 0 10px 22px;padding:0;">${agendaLines.map(ln => `<li>${escapeHtml(ln)}</li>`).join('')}</ol>`,
            `<p style="margin:0 0 8px 0;text-align:justify;">Kami sangat mengharapkan kehadiran dan partisipasi Bapak/Ibu/Saudara/i tepat pada waktunya demi kelancaran acara tersebut.</p>`,
            `<p style="margin:0 0 8px 0;text-align:justify;">Demikian surat undangan ini kami sampaikan. Atas perhatian dan kehadirannya, kami ucapkan terima kasih.</p>`,
            `<p style="margin:0 0 14px 0;"><em>Wassalamu'alaikum Warahmatullahi Wabarakatuh.</em></p>`,
            `<table class="sig-table" style="width:100%;border:none;margin-top:16px;border-collapse:collapse;">
              <tr><td style="width:55%;"></td><td style="text-align:center;">Hormat Kami,<br><br><br><br><strong>${escapeHtml(vTtd)}</strong></td></tr>
            </table>`
          ];
        } else {
          const dynHtml = _dynEntries.map(e => `<div style="margin-bottom:8px;"><p style="margin:0;"><strong>${escapeHtml(e.label)}:</strong> ${escapeHtml(e.value || (isGenBlank ? '............................................................' : '-')).replace(/\n/g, '<br>')}</p></div>`).join('');
          parts = [parts[0], dynHtml];
          if (genCity || isGenBlank) {
            parts.push(`<div style="margin-top:26px;text-align:right;"><p style="margin:0;">${escapeHtml(genCity || '................')}, ${escapeHtml(genDateText)}</p><p style="margin:48px 0 0;">( ........................................ )</p></div>`);
          }
        }
      }
      document.getElementById('printArea').innerHTML = parts.join('\n');
      applyTypography();
      document.getElementById('statWords').textContent = document.getElementById('printArea').innerText.trim().split(/\s+/).length;
      document.getElementById('statTypos').textContent = typoCount;
      document.getElementById('statItalics').textContent = italicSet.size;
      document.getElementById('auditBadge').textContent = 'Lokal Rapi';
      document.getElementById('auditList').innerHTML = (aiErrorMsg ? `<p class="text-rose-700 font-bold mb-1">⚠ Error AI: ${escapeHtml(aiErrorMsg)}</p>` : '') + `<p>✓ ${typoCount} typo KBBI diperbaiki · ${italicSet.size} istilah asing dicetak miring.</p>`;
      if (!aiErrorMsg) note.classList.add('hidden');
      showToast(aiErrorMsg ? 'Fallback ke mode lokal.' : 'Dokumen selesai dirapikan!', aiErrorMsg ? 'warn' : 'success');
    }

    function exportWord() { buildRealDocxFromElement(document.getElementById('printArea'), 'doelPro_Dokumen'); }
    function exportPDF() { exportElementAsPdf(document.getElementById('printArea'), 'doelPro_Dokumen'); }
    function copyDoc() { copyTextSafe(document.getElementById('printArea').innerText, 'Dokumen disalin!'); }

    /* ==================== REAL BINARY .DOCX EXPORT (docx@8.5.0) ==================== */
    async function buildRealDocxFromElement(containerEl, fileBaseName, fontId = 'fontFamily', sizeId = 'fontSize', spacingId = 'lineSpacing') {
      if (typeof docx === 'undefined') {
        showToast('Library pembuat Word (.docx) belum termuat. Cek koneksi internet.', 'error');
        return;
      }
      const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, AlignmentType, HeadingLevel, BorderStyle, convertMillimetersToTwip } = docx;
      const fontSelect = (document.getElementById(fontId) || {}).value || 'Times New Roman';
      const cleanFont = fontSelect.split(',')[0].replace(/['"]/g, '').trim() || 'Times New Roman';
      const fontPt = Number((document.getElementById(sizeId) || {}).value) || 12;
      const bodySize = fontPt * 2;
      const lineVal = Number((document.getElementById(spacingId) || {}).value) || 1.5;
      const lineTwips = Math.round(lineVal * 240);

      const parseRuns = (node, inheritBold = false, inheritItalic = false, inheritUnderline = false, sizeOverride = null) => {
        const runs = [];
        node.childNodes.forEach(child => {
          if (child.nodeType === Node.TEXT_NODE) {
            const text = child.textContent;
            if (text) {
              runs.push(new TextRun({
                text,
                font: cleanFont,
                size: sizeOverride || bodySize,
                bold: inheritBold,
                italics: inheritItalic,
                underline: inheritUnderline ? {} : undefined
              }));
            }
          } else if (child.nodeType === Node.ELEMENT_NODE) {
            const tag = child.tagName.toLowerCase();
            if (tag === 'br') {
              runs.push(new TextRun({ text: '', break: 1 }));
            } else {
              const b = inheritBold || tag === 'strong' || tag === 'b' || tag === 'th';
              const it = inheritItalic || tag === 'em' || tag === 'i';
              const ul = inheritUnderline || tag === 'u';
              runs.push(...parseRuns(child, b, it, ul, sizeOverride));
            }
          }
        });
        return runs;
      };

      const thinBorder = { style: BorderStyle.SINGLE, size: 4, color: '8B9482' };
      const noBorder = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
      const cellBorders = { top: thinBorder, bottom: thinBorder, left: thinBorder, right: thinBorder };
      const noneBorders = { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder };
      const docChildren = [];

      const walkBlock = (el) => {
        if (!el || el.nodeType !== Node.ELEMENT_NODE) return;
        const tag = el.tagName.toLowerCase();
        if (tag === 'div') { Array.from(el.children).forEach(walkBlock); return; }
        if (tag === 'h1') {
          docChildren.push(new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { before: 100, after: 120, line: lineTwips },
            children: parseRuns(el, true, false, false, Math.max(bodySize + 4, 28))
          }));
          return;
        }
        if (tag === 'h2') {
          docChildren.push(new Paragraph({
            heading: HeadingLevel.HEADING_2,
            spacing: { before: 200, after: 90, line: lineTwips },
            border: { bottom: { color: '94A3B8', size: 6, space: 2, style: BorderStyle.SINGLE } },
            children: parseRuns(el, true, false, false, bodySize + 1)
          }));
          return;
        }
        if (tag === 'h3') {
          docChildren.push(new Paragraph({
            heading: HeadingLevel.HEADING_3,
            spacing: { before: 140, after: 70, line: lineTwips },
            children: parseRuns(el, true, false, false, bodySize)
          }));
          return;
        }
        if (tag === 'p') {
          const al = (el.style && el.style.textAlign) || '';
          const align = al === 'center' ? AlignmentType.CENTER : al === 'right' ? AlignmentType.RIGHT : AlignmentType.JUSTIFIED;
          const runs = parseRuns(el, false, false, false, bodySize);
          if (runs.length) docChildren.push(new Paragraph({ alignment: align, spacing: { after: 100, line: lineTwips }, children: runs }));
          return;
        }
        if (tag === 'ul' || tag === 'ol') {
          Array.from(el.children).forEach((li, idx) => {
            if (li.tagName.toLowerCase() === 'li') {
              const prefix = tag === 'ol' ? `${idx + 1}. ` : '• ';
              docChildren.push(new Paragraph({
                alignment: AlignmentType.JUSTIFIED,
                indent: { left: 420, hanging: 220 },
                spacing: { after: 70, line: lineTwips },
                children: [new TextRun({ text: prefix, font: cleanFont, size: bodySize, bold: tag === 'ol' }), ...parseRuns(li, false, false, false, bodySize)]
              }));
            }
          });
          return;
        }
        if (tag === 'table') {
          const borderless = el.classList.contains('no-border') || el.classList.contains('sig-table');
          const isSig = el.classList.contains('sig-table');
          const trList = Array.from(el.querySelectorAll('tr'));
          if (trList.length) {
            const rows = trList.map(tr => {
              const cells = Array.from(tr.querySelectorAll('th, td'));
              return new TableRow({
                children: cells.map(cell => {
                  const isHeader = cell.tagName.toLowerCase() === 'th';
                  const alignStyle = (cell.style && cell.style.textAlign) || '';
                  const cellAlign = isSig || alignStyle === 'center' ? AlignmentType.CENTER : alignStyle === 'right' ? AlignmentType.RIGHT : AlignmentType.LEFT;
                  return new TableCell({
                    borders: borderless ? noneBorders : cellBorders,
                    shading: !borderless && isHeader ? { fill: 'ECEBE2' } : undefined,
                    margins: borderless ? { top: 40, bottom: 40, left: 60, right: 60 } : { top: 80, bottom: 80, left: 110, right: 110 },
                    children: [new Paragraph({
                      alignment: cellAlign,
                      spacing: { after: 0, line: 260 },
                      children: parseRuns(cell, isHeader, false, false, borderless ? bodySize : Math.max(18, bodySize - 2))
                    })]
                  });
                })
              });
            });
            docChildren.push(new Table({ width: { size: 100, type: WidthType.PERCENTAGE }, rows }));
            docChildren.push(new Paragraph({ text: '', spacing: { after: 100 } }));
          }
        }
      };

      Array.from(containerEl.children).forEach(walkBlock);
      if (!docChildren.length) docChildren.push(new Paragraph({ children: [new TextRun({ text: containerEl.innerText || 'Dokumen', font: cleanFont, size: bodySize })] }));

      const doc = new Document({
        sections: [{
          properties: {
            page: {
              size: { width: convertMillimetersToTwip(210), height: convertMillimetersToTwip(297) },
              margin: { top: convertMillimetersToTwip(25), right: convertMillimetersToTwip(25), bottom: convertMillimetersToTwip(25), left: convertMillimetersToTwip(30) }
            }
          },
          children: docChildren
        }]
      });
      const blob = await Packer.toBlob(doc);
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url; a.download = `${fileBaseName}.docx`;
      document.body.appendChild(a); a.click(); document.body.removeChild(a);
      setTimeout(() => URL.revokeObjectURL(url), 1500);
      showToast(`File Word asli (${fileBaseName}.docx) berhasil diunduh!`);
    }

    /* ==================== PROPOSAL & RAB ==================== */
    function initDefaultRab() {
      rabItems = [
        { name:'Perencanaan & Desain Sistem', vol:1, unit:'Paket', price:22000000 },
        { name:'Pengembangan & Integrasi Utama', vol:1, unit:'Paket', price:58000000 },
        { name:'Infrastruktur & Keamanan (1 Thn)', vol:12, unit:'Bulan', price:2500000 },
        { name:'Uji Mutu & Pelatihan Tim', vol:1, unit:'Paket', price:18000000 },
        { name:'Dukungan & Maintenance', vol:4, unit:'Bulan', price:5500000 }
      ];
    }
    function addRabRow() { rabItems.push({ name:'Item Baru', vol:1, unit:'Paket', price:5000000 }); renderRabTable(); renderProposalSheet(); }
    function removeRabRow(i) { if (rabItems.length > 1) { rabItems.splice(i,1); renderRabTable(); renderProposalSheet(); } }
    function updateRab(i, k, v) { rabItems[i][k] = (k==='vol'||k==='price') ? Math.max(0, Number(v)||0) : v; renderRabTable(); renderProposalSheet(); }
    function calcTotals() {
      const sub = rabItems.reduce((a,b) => a + b.vol*b.price, 0);
      const ppnOn = document.getElementById('propPpn').checked;
      const ppn = ppnOn ? sub*0.11 : 0;
      return { sub, ppn, total: sub+ppn, ppnOn };
    }
    function renderRabTable() {
      document.getElementById('rabTableBody').innerHTML = rabItems.map((it,i) => `<tr><td class="p-1.5 border text-center">${i+1}</td><td class="p-1.5 border"><input class="w-full bg-transparent" value="${escapeHtml(it.name)}" onchange="updateRab(${i},'name',this.value)"></td><td class="p-1.5 border text-center"><input type="number" class="w-12 text-center bg-transparent" value="${it.vol}" onchange="updateRab(${i},'vol',this.value)"></td><td class="p-1.5 border text-center"><input class="w-14 text-center bg-transparent" value="${escapeHtml(it.unit)}" onchange="updateRab(${i},'unit',this.value)"></td><td class="p-1.5 border text-right"><input type="number" class="w-24 text-right bg-transparent" value="${it.price}" onchange="updateRab(${i},'price',this.value)"></td><td class="p-1.5 border text-right font-bold">${formatRp(it.vol*it.price)}</td><td class="p-1.5 border text-center"><button type="button" onclick="removeRabRow(${i})" class="text-rose-600 font-bold">×</button></td></tr>`).join('');
      const { sub, ppn, total, ppnOn } = calcTotals();
      document.getElementById('rabTableFoot').innerHTML = `<tr class="bg-slate-50 font-semibold"><td colspan="5" class="p-2 border text-right">Subtotal</td><td class="p-2 border text-right">${formatRp(sub)}</td><td class="border"></td></tr>${ppnOn?`<tr><td colspan="5" class="p-2 border text-right">PPN 11%</td><td class="p-2 border text-right">${formatRp(ppn)}</td><td class="border"></td></tr>`:''}<tr class="bg-[#ecebe2] font-extrabold"><td colspan="5" class="p-2 border text-right">GRAND TOTAL</td><td class="p-2 border text-right">${formatRp(total)}</td><td class="border"></td></tr>`;
      document.getElementById('propGrandTotalBadge').textContent = formatRp(total);
      renderRabChart();
    }
    function renderRabChart() {
      const cv = document.getElementById('rabChart'); if (!cv || typeof Chart === 'undefined') return;
      if (rabChart) rabChart.destroy();
      rabChart = new Chart(cv.getContext('2d'), {
        type: 'doughnut',
        data: { labels: rabItems.map(x => x.name.slice(0,20)), datasets: [{ data: rabItems.map(x => x.vol*x.price), backgroundColor: ['#27351e','#435733','#d4af37','#6b7f52','#182214','#8c9a68'] }] },
        options: { responsive:true, maintainAspectRatio:false, plugins:{ legend:{ position:'bottom', labels:{ boxWidth:10, font:{ size:10 } } } } }
      });
    }
    function generateProposal(silent = false) {
      if (!silent) {
        const b = Number(document.getElementById('propBudget').value) || 150000000;
        const base = document.getElementById('propPpn').checked ? b/1.11 : b;
        const pcts = [0.16, 0.42, 0.16, 0.14, 0.12];
        rabItems = rabItems.slice(0,5).map((it,i) => ({ ...it, price: Math.round((base*(pcts[i]||0.1))/it.vol/1000)*1000 }));
      }
      renderRabTable(); renderProposalSheet();
      if (!silent) showToast('Proposal & RAB diperbarui!');
    }
    function renderProposalSheet() {
      const title = document.getElementById('propTitle').value, org = document.getElementById('propOrg').value, client = document.getElementById('propClient').value, dur = document.getElementById('propDuration').value, loc = document.getElementById('propLocation').value, goal = document.getElementById('propGoal').value;
      const { sub, ppn, total, ppnOn } = calcTotals();
      const rows = rabItems.map((it,i) => `<tr><td style="text-align:center">${i+1}</td><td>${escapeHtml(it.name)}</td><td style="text-align:center">${it.vol} ${escapeHtml(it.unit)}</td><td style="text-align:right">${formatRp(it.price)}</td><td style="text-align:right">${formatRp(it.vol*it.price)}</td></tr>`).join('');
      document.getElementById('proposalPreviewSheet').innerHTML = `<div style="text-align:center;border-bottom:3px double #182214;padding-bottom:12px;margin-bottom:16px;"><p style="text-align:center;font-size:0.8em;letter-spacing:0.15em;color:#435733;">PROPOSAL RESMI &amp; RAB</p><h1>${escapeHtml(title.toUpperCase())}</h1><p style="text-align:center;">Oleh: <strong>${escapeHtml(org)}</strong> · Kepada: <strong>${escapeHtml(client)}</strong><br>${escapeHtml(loc)} · ${escapeHtml(dur)}</p></div><h2>BAB I. PENDAHULUAN</h2><p>${escapeHtml(goal)}</p><h2>BAB II. RENCANA ANGGARAN BIAYA (RAB)</h2><table><thead><tr><th>No</th><th>Uraian</th><th>Volume</th><th>Harga</th><th>Jumlah</th></tr></thead><tbody>${rows}<tr><td colspan="4" style="text-align:right"><strong>Subtotal</strong></td><td style="text-align:right"><strong>${formatRp(sub)}</strong></td></tr>${ppnOn?`<tr><td colspan="4" style="text-align:right">PPN 11%</td><td style="text-align:right">${formatRp(ppn)}</td></tr>`:''}<tr style="background:#ecebe2"><td colspan="4" style="text-align:right"><strong>GRAND TOTAL</strong></td><td style="text-align:right"><strong>${formatRp(total)}</strong></td></tr></tbody></table><h2>BAB III. PENUTUP</h2><p>Demikian proposal ini disampaikan untuk menjadi bahan pertimbangan. Atas kerja sama <strong>${escapeHtml(client)}</strong>, kami ucapkan terima kasih.</p>`;
    }
    function exportProposalWord() { buildRealDocxFromElement(document.getElementById('proposalPreviewSheet'), 'Proposal_RAB_doelPro'); }
    function exportProposalPDF() { exportElementAsPdf(document.getElementById('proposalPreviewSheet'), 'Proposal_RAB_doelPro'); }


    /* ==================== GABUNG & ARSIP DOKUMEN ==================== */
    const BUNDLE_ARCHIVE_KEY = 'doelpro_bundle_archives_v1';
    let bundleDocs = [];
    let bundleTone = 'formal';

    function setBundleTone(t) {
      bundleTone = t;
      document.querySelectorAll('.btone-btn').forEach(b => {
        const on = b.dataset.btone === t;
        b.className = on ? 'btone-btn py-2 rounded-xl text-xs font-bold bg-[#27351e] text-[#f6e27a] border border-[#27351e]' : 'btone-btn py-2 rounded-xl text-xs font-semibold bg-[#f4f3ec] text-slate-700 border border-[#d6d3c4]';
      });
    }
    function onBundleStandardChange() {
      if (document.getElementById('bundleWritingStandard')?.value === 'SLI-2023 (Badan Bahasa)') {
        const f = document.getElementById('bundleFontFamily'); if (f) f.value = "'Times New Roman', Times, serif";
        const s = document.getElementById('bundleFontSize'); if (s) s.value = '12';
        const l = document.getElementById('bundleLineSpacing'); if (l) l.value = '1.5';
        applyBundleTypography();
      }
    }
    function applyBundleTypography() {
      const sheet = document.getElementById('bundlePrintArea');
      if (!sheet) return;
      const f = document.getElementById('bundleFontFamily')?.value;
      const s = document.getElementById('bundleFontSize')?.value;
      const l = document.getElementById('bundleLineSpacing')?.value;
      if (f) sheet.style.fontFamily = f;
      if (s) sheet.style.fontSize = s + 'pt';
      if (l) sheet.style.lineHeight = l;
    }

    function extractTextFromUploadedFile(file) {
      return (async () => {
        const ext = (file.name.split('.').pop() || '').toLowerCase();
        if (['txt','md','csv'].includes(ext)) {
          return (await file.text()).trim();
        }
        if (ext === 'pdf' && typeof pdfjsLib !== 'undefined') {
          pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
          const pdf = await pdfjsLib.getDocument({ data: await file.arrayBuffer() }).promise;
          const pages = [];
          for (let p = 1; p <= pdf.numPages; p++) {
            const pg = await pdf.getPage(p);
            const tc = await pg.getTextContent();
            let lines = [], cur = '', lastY = null;
            for (const it of tc.items) {
              const y = it.transform ? it.transform[5] : null;
              if (lastY !== null && y !== null && Math.abs(y - lastY) > 6) {
                if (cur.trim()) lines.push(cur.trim());
                cur = it.str;
              } else {
                cur += (cur && !cur.endsWith(' ') && !it.str.startsWith(' ') ? ' ' : '') + it.str;
              }
              if (y !== null) lastY = y;
            }
            if (cur.trim()) lines.push(cur.trim());
            pages.push(lines.join('\n'));
          }
          return pages.join('\n\n').trim();
        }
        if (ext === 'docx' && typeof mammoth !== 'undefined') {
          const r = await mammoth.extractRawText({ arrayBuffer: await file.arrayBuffer() });
          return (r.value || '').trim();
        }
        if (['jpg','jpeg','png','webp'].includes(ext) && typeof Tesseract !== 'undefined') {
          const r = await Tesseract.recognize(file, 'ind+eng');
          return (r.data.text || '').trim();
        }
        throw new Error('Format file belum didukung: ' + ext);
      })();
    }

    async function handleBundleFiles(fileList) {
      const files = [...(fileList || [])];
      if (!files.length) return;
      const st = document.getElementById('bundleUploadStatus');
      if (st) { st.classList.remove('hidden'); st.textContent = `⏳ Membaca ${files.length} dokumen...`; }
      let added = 0;
      for (const f of files) {
        try {
          if (st) st.textContent = `⏳ Membaca: ${f.name}...`;
          const text = await extractTextFromUploadedFile(f);
          bundleDocs.push({
            id: 'bd_' + Date.now() + '_' + Math.random().toString(36).slice(2, 6),
            title: f.name.replace(/\.[^.]+$/, ''),
            fileName: f.name,
            mode: 'keep', // 'keep' = Pertahankan Asli, 'clean' = Rapihkan Dokumen
            text: text || '(File kosong atau tidak terbaca)'
          });
          added++;
        } catch (err) {
          showToast(`Gagal baca ${f.name}: ${err.message}`, 'error');
        }
      }
      if (st) {
        st.textContent = `✓ ${added} dokumen ditambahkan.`;
        setTimeout(() => st.classList.add('hidden'), 2500);
      }
      renderBundleItems();
    }

    function addManualBundleItem() {
      bundleDocs.push({
        id: 'bd_' + Date.now() + '_' + Math.random().toString(36).slice(2, 6),
        title: `Dokumen Bagian ${bundleDocs.length + 1}`,
        fileName: 'Input Manual',
        mode: 'clean',
        text: ''
      });
      renderBundleItems();
    }

    function setBundleItemMode(id, mode) {
      const it = bundleDocs.find(x => x.id === id);
      if (it) { it.mode = mode; renderBundleItems(); }
    }
    function updateBundleItemTitle(id, val) {
      const it = bundleDocs.find(x => x.id === id);
      if (it) it.title = val;
    }
    function updateBundleItemText(id, val) {
      const it = bundleDocs.find(x => x.id === id);
      if (it) it.text = val;
    }
    function moveBundleItem(idx, dir) {
      const n = idx + dir;
      if (n < 0 || n >= bundleDocs.length) return;
      [bundleDocs[idx], bundleDocs[n]] = [bundleDocs[n], bundleDocs[idx]];
      renderBundleItems();
    }
    function removeBundleItem(id) {
      bundleDocs = bundleDocs.filter(x => x.id !== id);
      renderBundleItems();
    }

    function renderBundleItems() {
      const wrap = document.getElementById('bundleItemsList');
      const badge = document.getElementById('bundleCountBadge');
      if (badge) badge.textContent = `${bundleDocs.length} dok`;
      if (!wrap) return;
      if (!bundleDocs.length) {
        wrap.innerHTML = '<p class="text-xs italic text-slate-400 text-center py-4">Belum ada dokumen. Unggah file di atas untuk memulai.</p>';
        return;
      }
      wrap.innerHTML = bundleDocs.map((it, idx) => {
        const wc = (it.text || '').trim() ? it.text.trim().split(/\s+/).length : 0;
        const isKeep = it.mode === 'keep';
        return `
          <div class="rounded-xl border border-[#d6d3c4] bg-[#f8f7f2] p-3 space-y-2">
            <div class="flex items-start justify-between gap-2">
              <div class="flex-1 min-w-0 space-y-1">
                <input type="text" value="${escapeHtml(it.title)}" oninput="updateBundleItemTitle('${it.id}', this.value)" class="w-full rounded-lg border border-[#d6d3c4] bg-white px-2 py-1 text-xs font-bold text-[#1c2419]">
                <p class="text-[10px] text-slate-500 truncate">${escapeHtml(it.fileName)} · ${wc} kata</p>
              </div>
              <div class="flex items-center gap-1 shrink-0">
                <button type="button" onclick="moveBundleItem(${idx}, -1)" class="px-1.5 py-1 rounded bg-white border border-[#d6d3c4] text-[10px] font-bold hover:bg-[#ecebe2]" title="Naik">▲</button>
                <button type="button" onclick="moveBundleItem(${idx}, 1)" class="px-1.5 py-1 rounded bg-white border border-[#d6d3c4] text-[10px] font-bold hover:bg-[#ecebe2]" title="Turun">▼</button>
                <button type="button" onclick="removeBundleItem('${it.id}')" class="px-1.5 py-1 rounded bg-rose-50 border border-rose-200 text-rose-700 text-[10px] font-bold hover:bg-rose-100" title="Hapus">✕</button>
              </div>
            </div>
            <div class="grid grid-cols-2 gap-1.5">
              <button type="button" onclick="setBundleItemMode('${it.id}', 'keep')" class="py-1.5 rounded-lg text-[10.5px] font-bold border transition ${isKeep ? 'bg-[#27351e] text-[#f6e27a] border-[#27351e]' : 'bg-white text-slate-600 border-[#d6d3c4]'}">Pertahankan Asli</button>
              <button type="button" onclick="setBundleItemMode('${it.id}', 'clean')" class="py-1.5 rounded-lg text-[10.5px] font-bold border transition ${!isKeep ? 'bg-[#27351e] text-[#f6e27a] border-[#27351e]' : 'bg-white text-slate-600 border-[#d6d3c4]'}">Rapihkan Dokumen</button>
            </div>
            <textarea rows="2" oninput="updateBundleItemText('${it.id}', this.value)" placeholder="Isi teks dokumen..." class="w-full rounded-lg border border-[#d6d3c4] bg-white px-2 py-1.5 text-[11px] leading-relaxed text-slate-700 custom-scroll">${escapeHtml(it.text || '')}</textarea>
          </div>`;
      }).join('');
    }

    function cleanBundleTextOffline(raw) {
      let txt = String(raw || '').trim();
      if (!txt) return '<p><em>(Kosong)</em></p>';
      Object.keys(KBBI_TYPOS).forEach(bad => {
        const re = new RegExp(`\\b${bad}\\b`, 'gi');
        txt = txt.replace(re, KBBI_TYPOS[bad]);
      });
      const lines = txt.split(/\r?\n/).map(l => l.trim()).filter(l => l && !/^\d{1,3}$/.test(l));
      return lines.map(l => {
        if (/^(BAGIAN|BAB|PASAL|TUJUAN|SASARAN|DASAR HUKUM|AGENDA|PENUTUP|PENDAHULUAN|SIMPULAN)/i.test(l) && l.length < 95) {
          return `<h3>${escapeHtml(l)}</h3>`;
        }
        let s = escapeHtml(l);
        FOREIGN_TERMS.forEach(term => {
          const re = new RegExp(`(?<!<em>)\\b(${term})\\b(?!</em>)`, 'gi');
          s = s.replace(re, '<em>$1</em>');
        });
        return `<p>${s}</p>`;
      }).join('\n');
    }

    function rawBundleTextHtml(raw) {
      return escapeHtml(String(raw || '').trim()).split(/\r?\n/).map(l => l.trim() ? `<p style="margin:0 0 4px;">${l}</p>` : '<p style="margin:0 0 6px;">&nbsp;</p>').join('\n');
    }

    async function mergeBundleToPreview() {
      if (!bundleDocs.length) { showToast('Tambahkan minimal 1 dokumen terlebih dahulu.', 'warn'); return; }
      const note = document.getElementById('bundleActionNote');
      if (note) { note.classList.remove('hidden'); note.textContent = '⏳ Menyusun gabungan dokumen...'; }
      const bundleName = (document.getElementById('bundleNameInput')?.value || '').trim() || 'DOKUMEN GABUNGAN';
      const useKop = !!document.getElementById('bundleUseKop')?.checked;
      const useToc = !!document.getElementById('bundleIncludeToc')?.checked;
      const sections = [];
      for (let i = 0; i < bundleDocs.length; i++) {
        const it = bundleDocs[i];
        let bodyHtml = '';
        if (it.mode === 'keep') {
          bodyHtml = rawBundleTextHtml(it.text);
        } else if (getAiKey() && (it.text || '').trim().length > 10) {
          if (note) note.textContent = `⚡ Merapikan (${i + 1}/${bundleDocs.length}): ${it.title}...`;
          const bStd = document.getElementById('bundleWritingStandard')?.value || 'SLI-2023 (Badan Bahasa)';
          const bLangSel = document.getElementById('bundleTargetLang');
          const bLang = bLangSel ? bLangSel.selectedOptions[0].text : 'Bahasa Indonesia (KBBI)';
          const bLangVal = bLangSel ? bLangSel.value : 'id';
          const prompt = `Rapikan dokumen berikut dalam HTML bersih (<p>, <h3>, <ul>, <li>, <table>, <strong>, <em> tanpa backtick markdown). Gaya bahasa: ${bundleTone}. Standar: ${bStd}. Bahasa output: ${bLang}${bLangVal === 'id' ? ' (baku KBBI VI, miringkan istilah asing)' : ' (terjemahkan seluruh isi)'}. Jangan hilangkan fakta/angka asli:\n\n${it.text.slice(0, 12000)}`;
          const r = await callGeminiWithDiscovery(prompt, note);
          bodyHtml = r.ok ? r.html : cleanBundleTextOffline(it.text);
        } else {
          bodyHtml = cleanBundleTextOffline(it.text);
        }
        sections.push(`<section style="${i > 0 ? 'page-break-before:always;border-top:1.5px dashed #cbd5e1;padding-top:16px;margin-top:20px;' : ''}"><h2>${i + 1}. ${escapeHtml(it.title)}</h2><p style="font-size:0.8em;color:#64748b;margin-top:-4px;">Mode: <strong>${it.mode === 'keep' ? 'Pertahankan Asli' : 'Dirapikan'}</strong></p>${bodyHtml}</section>`);
      }
      const kopHtml = useKop ? (renderGenKopSuratHtml() || renderKopSuratHtml()) : '';
      const tocHtml = useToc ? `<div style="background:#f8f7f2;border:1px solid #d6d3c4;border-radius:8px;padding:10px 14px;margin-bottom:16px;"><p style="margin:0 0 6px;"><strong>DAFTAR ISI</strong></p><ol style="margin:0;padding-left:20px;font-size:0.95em;">${bundleDocs.map((it, i) => `<li>${escapeHtml(it.title)} <span style="color:#64748b;">(${it.mode === 'keep' ? 'Asli' : 'Dirapikan'})</span></li>`).join('')}</ol></div>` : '';
      const out = document.getElementById('bundlePrintArea');
      if (out) {
        out.innerHTML = `${kopHtml}<div style="text-align:center;border-bottom:2.5px double #182214;padding-bottom:10px;margin-bottom:14px;"><h1>${escapeHtml(bundleName.toUpperCase())}</h1><p style="text-align:center;font-size:0.85em;color:#475569;">Gabungan ${bundleDocs.length} Dokumen · ${new Date().toLocaleDateString('id-ID', { day:'numeric', month:'long', year:'numeric' })}</p></div>${tocHtml}${sections.join('\n')}`;
      }
      applyBundleTypography();
      if (note) { note.textContent = `✓ Berhasil menggabungkan ${bundleDocs.length} dokumen!`; setTimeout(() => note.classList.add('hidden'), 3000); }
      showToast(`${bundleDocs.length} dokumen berhasil digabungkan!`);
    }

    function getBundleArchives() {
      try { return JSON.parse(localStorage.getItem(BUNDLE_ARCHIVE_KEY) || '[]'); } catch (_) { return []; }
    }
    function saveBundleToArchive() {
      if (!bundleDocs.length) { showToast('Tambahkan minimal 1 dokumen untuk diarsipkan.', 'warn'); return; }
      const name = (document.getElementById('bundleNameInput')?.value || '').trim() || `Arsip ${new Date().toLocaleDateString('id-ID')}`;
      const list = getBundleArchives();
      list.unshift({
        id: 'arc_' + Date.now(),
        name,
        savedAt: new Date().toLocaleString('id-ID'),
        items: JSON.parse(JSON.stringify(bundleDocs))
      });
      try {
        localStorage.setItem(BUNDLE_ARCHIVE_KEY, JSON.stringify(list.slice(0, 20)));
        renderBundleArchives();
        showToast(`Arsip "${name}" tersimpan (${bundleDocs.length} dok)!`);
      } catch (e) {
        showToast('Penyimpanan penuh — hapus beberapa arsip lama.', 'error');
      }
    }
    function loadBundleArchive(id) {
      const arc = getBundleArchives().find(x => x.id === id);
      if (!arc) return;
      bundleDocs = JSON.parse(JSON.stringify(arc.items || []));
      const inp = document.getElementById('bundleNameInput');
      if (inp) inp.value = arc.name || '';
      renderBundleItems();
      showToast(`Arsip "${arc.name}" dimuat.`);
    }
    function deleteBundleArchive(id) {
      const list = getBundleArchives().filter(x => x.id !== id);
      try { localStorage.setItem(BUNDLE_ARCHIVE_KEY, JSON.stringify(list)); } catch (_) {}
      renderBundleArchives();
    }
    function renderBundleArchives() {
      const wrap = document.getElementById('bundleArchiveList');
      const badge = document.getElementById('archiveCountBadge');
      const list = getBundleArchives();
      if (badge) badge.textContent = `${list.length} arsip`;
      if (!wrap) return;
      if (!list.length) {
        wrap.innerHTML = '<p class="text-[11px] italic text-slate-400">Belum ada arsip tersimpan.</p>';
        return;
      }
      wrap.innerHTML = list.map(a => `
        <div class="rounded-xl border border-[#d6d3c4] bg-[#f8f7f2] px-3 py-2 flex items-center justify-between gap-2">
          <div class="min-w-0">
            <p class="text-xs font-bold text-[#1c2419] truncate">${escapeHtml(a.name)}</p>
            <p class="text-[10px] text-slate-500">${(a.items || []).length} dok · ${escapeHtml(a.savedAt)}</p>
          </div>
          <div class="flex items-center gap-1 shrink-0">
            <button type="button" onclick="loadBundleArchive('${a.id}')" class="px-2 py-1 rounded-lg bg-[#27351e] text-[#f6e27a] text-[10px] font-bold">Muat</button>
            <button type="button" onclick="deleteBundleArchive('${a.id}')" class="px-1.5 py-1 rounded-lg bg-rose-50 border border-rose-200 text-rose-700 text-[10px] font-bold">✕</button>
          </div>
        </div>`).join('');
    }
    function exportBundleWord() { buildRealDocxFromElement(document.getElementById('bundlePrintArea'), 'Gabungan_Dokumen_doelPro'); }
    function exportBundlePdf() { exportElementAsPdf(document.getElementById('bundlePrintArea'), 'Gabungan_Dokumen_doelPro'); }

    /* ==================== PPT DECK MODAL ==================== */
    function openPptModal(source = 'legal') {
      if (source === 'proposal') {
        const { total } = calcTotals();
        pptSlides = [
          { d:true, k:'PROPOSAL RESMI', t:document.getElementById('propTitle').value, sub:`Grand Total RAB: ${formatRp(total)}` },
          { d:false, k:'TUJUAN', t:'Sasaran Strategis', b:[document.getElementById('propGoal').value] },
          { d:false, k:'ANGGARAN', t:'Ringkasan RAB', b:rabItems.slice(0,5).map(x=>`${x.name}: ${formatRp(x.vol*x.price)}`) },
          { d:true, k:'PENUTUP', t:'Siap Dilaksanakan', sub:document.getElementById('propOrg').value }
        ];
      } else if (source === 'legal') {
        const d = gatherLegalData();
        pptSlides = [
          { d:true, k:d.cat.name.toUpperCase(), t:d.subject, sub:`${d.city}, ${d.dateText} · ${d.court}` },
          { d:false, k:'PARA PIHAK & DASAR HUKUM', t:'Identitas Pokok', b:[`${d.cat.p1Role}: ${d.p1.name}`, `${d.cat.p2Role}: ${d.p2.name}`, `Dasar Hukum: ${d.tpl.basis}`, d.value ? `Nilai Sengketa/Kontrak: ${formatRp(d.value)}` : 'Non-materiil / Penetapan'] },
          { d:false, k:'POKOK PERKARA', t:'Ringkasan Posita / Fakta', b:d.facts.slice(0,4).length ? d.facts.slice(0,4) : ['Belum ada uraian fakta.'] },
          { d:false, k:'PETITUM / TUNTUTAN', t:'Pokok Permohonan', b:d.petitum.slice(0,4).length ? d.petitum.slice(0,4) : ['Belum ada butir petitum.'] },
          { d:true, k:'DOKUMEN SIAP EKSPOR', t:'@doelPro Studio v5.0', sub:`Total Alat Bukti: ${d.evidence.length} item · Ekspor .docx & PDF` }
        ];
      } else {
        const h1 = document.getElementById('printArea').querySelector('h1')?.innerText || 'Ringkasan Dokumen';
        const hs = [...document.getElementById('printArea').querySelectorAll('h2')].map(x=>x.innerText).slice(0,5);
        pptSlides = [
          { d:true, k:'RINGKASAN PPT', t:h1, sub:'@doelPro Studio v5.3 — Master Drive, Auto-Rangkai & PDF' },
          { d:false, k:'STRUKTUR', t:'Pokok Bahasan', b:hs.length?hs:['Pendahuluan','Isi Utama','Penutup'] },
          { d:true, k:'SELESAI', t:'Siap Didistribusikan', sub:'Ekspor Word (.docx), PDF & Presentasi' }
        ];
      }
      slideIdx = 0; renderSlide(); document.getElementById('pptModal').classList.remove('hidden');
    }
    function closePptModal() { document.getElementById('pptModal').classList.add('hidden'); }
    function renderSlide() {
      const s = pptSlides[slideIdx], el = document.getElementById('slideStage');
      el.className = `slide-canvas max-w-3xl mx-auto p-8 flex flex-col justify-between ${s.d?'':'light'}`;
      el.innerHTML = `<div class="text-xs font-bold tracking-widest ${s.d?'text-[#f6e27a]':'text-[#435733]'}">${escapeHtml(s.k)}</div><div class="my-auto"><h2 class="text-2xl font-extrabold">${escapeHtml(s.t)}</h2>${s.sub?`<p class="mt-3 opacity-85 text-sm">${escapeHtml(s.sub)}</p>`:''}${s.b?`<ul class="list-disc ml-5 mt-3 space-y-1.5 text-xs sm:text-sm">${s.b.map(x=>`<li>${escapeHtml(x)}</li>`).join('')}</ul>`:''}</div><div class="text-[11px] opacity-60 flex justify-between"><span>@doelPro Studio v5.0</span><span>${slideIdx+1}/${pptSlides.length}</span></div>`;
      document.getElementById('slideCounter').textContent = `${slideIdx+1} / ${pptSlides.length}`;
    }
    function prevSlide() { slideIdx = (slideIdx - 1 + pptSlides.length) % pptSlides.length; renderSlide(); }
    function nextSlide() { slideIdx = (slideIdx + 1) % pptSlides.length; renderSlide(); }
    function downloadPptDeck() {
      const html = pptSlides.map(s => `<section style="width:960px;height:540px;margin:16px auto;padding:40px;font-family:Arial;${s.d?'background:#1f2a1a;color:#fff;':'background:#fff;color:#111;border:1px solid #ccc;'}"><h3>${escapeHtml(s.k)}</h3><h1>${escapeHtml(s.t)}</h1>${s.sub?`<p>${escapeHtml(s.sub)}</p>`:''}${s.b?`<ul>${s.b.map(x=>`<li>${escapeHtml(x)}</li>`).join('')}</ul>`:''}</section>`).join('');
      const a = document.createElement('a');
      a.href = URL.createObjectURL(new Blob([`<!DOCTYPE html><html lang="id"><head><meta charset="utf-8"><title>PPT @doelPro v5.0</title></head><body>${html}</body></html>`], { type:'text/html' }));
      a.download = 'PPT_doelPro_v5.html'; a.click();
    }
  </script>
  <script src="firebase-config.js?v=31"></script>
  <script src="doelpro-auth-gate.js?v=31"></script>
</body>
</html>
