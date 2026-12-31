
    (function () {
      'use strict';

      // =========================================================================
      // 1. DEFAULT CONSTANTS & CONFIGURATIONS (NO HARDCODED EMPLOYEE DB)
      // =========================================================================
      const STORAGE_KEY_CONFIG = 'lisa-public-v1';

      const DEFAULT_DASAR_HUKUM = [
        {
          id: 'dh-1',
          active: true,
          text: 'Peraturan Gubernur Jawa Tengah Nomor 58 Tahun 2023 tentang Perubahan Atas Peraturan Gubernur Nomor 45 Tahun 2022 Tentang Pedoman Perjalanan Dinas Dalam Negeri Di Lingkungan Pemerintah Provinsi Jawa Tengah (Berita Daerah Provinsi Jawa Tengah Tahun 2023 Nomor 58);'
        },
        {
          id: 'dh-2',
          active: true,
          text: 'Peraturan Gubernur Jawa Tengah Nomor 20 Tahun 2025 tentang Standar Harga Satuan Pemerintah Daerah (Berita Daerah Provinsi Jawa Tengah Tahun 2025 Nomor 20);'
        },
        {
          id: 'dh-3',
          active: true,
          text: 'Peraturan Daerah Provinsi Jawa Tengah Nomor 11 Tahun 2025 tentang Anggaran Pendapatan Dan Belanja Daerah Tahun Anggaran 2026 (Lembaran Daerah Provinsi Jawa Tengah Tahun 2025 Nomor 11, Tambahan Lembaran Provinsi Jawa Tengah Nomor 173) (tanggal 30 Desember 2025);'
        },
        {
          id: 'dh-4',
          active: true,
          text: 'Peraturan Gubernur Provinsi Jawa Tengah Nomor 36 Tahun 2025 tentang Penjabaran Anggaran Pendapatan Dan Belanja Daerah Tahun Anggaran 2026 (Berita Daerah Provinsi Jawa Tengah Tahun 2025 Nomor 36) (tanggal 30 Desember 2025).'
        }
      ];

      const DEFAULT_FIXED_TASKS = [
        'Tidak menerima gratifikasi dalam bentuk apapun sesuai ketentuan.',
        'Melaporkan hasil pelaksanaan tugas kepada pejabat pemberi tugas.',
        'Perintah ini dilaksanakan dengan penuh tanggung jawab.',
        'Apabila terdapat kekeliruan dalam surat perintah tugas ini akan diadakan perbaikan kembali sebagaimana mestinya.'
      ];

      const DEFAULT_CONFIG = {
        defaultPaper: 'F4',
        dasarHukum: JSON.parse(JSON.stringify(DEFAULT_DASAR_HUKUM)),
        fixedTasks: [...DEFAULT_FIXED_TASKS],
        kabiroProfile: {
          nama: '',
          pangkat: 'Pembina Utama Muda (IV/c)',
          nip: '',
          jabatan: 'KEPALA BIRO PEREKONOMIAN'
        },
        signerStaf: {
          headerLines: [
            'a.n. Sekretaris Daerah',
            'Provinsi Jawa Tengah',
            'Asisten Ekonomi Dan Pembangunan',
            'u.b.',
            'Kepala Biro Perekonomian'
          ],
          nama: '',
          pangkat: 'Pembina Utama Muda',
          nip: ''
        },
        signerKabiro: {
          headerLines: [
            'a.n. Sekretaris Daerah',
            'Provinsi Jawa Tengah',
            'Asisten Ekonomi Dan Pembangunan'
          ],
          nama: '',
          pangkat: 'Pembina Utama Madya',
          nip: ''
        }
      };

      // 2. APPLICATION STATE
      // =========================================================================
      const state = {
        config: loadSavedConfig(),
        sptType: 'STAF', // 'STAF' | 'KABIRO'
        paperSize: 'F4', // 'F4' | 'A4'
        masters: {
          STAF: null,   // ArrayBuffer of Draft Contoh SPT.docx
          KABIRO: null, // ArrayBuffer of Draft Contoh SPT Kabiro.docx
          FALLBACK: null // Generated minimal OOXML fallback if user clicks emergency fallback
        },
        masterNames: {
          STAF: '',
          KABIRO: ''
        },
        employeeDb: [], // Session-only array of { id, no, nama, nip, golongan, jabatan, peran, nipWarning }
        hasNipPrecisionWarning: false,
        selectedAssignees: [], // Array of { uid, source: 'internal'|'external', dbId?, nama, pangkat, nip, jabatan }
        undangan: {
          enabled: false,
          mode: 'auto', // 'auto' | 'manual'
          instansi: '',
          nomor: '',
          tanggal: '',
          perihal: '',
          finalText: ''
        },
        task: {
          mode: 'auto', // 'auto' | 'manual'
          type: 'Perjalanan Dinas Dalam Daerah',
          typeCustom: '',
          purpose: 'menghadiri',
          purposeCustom: '',
          name: '',
          venue: '',
          city: '',
          dateStart: '',
          dateEnd: '',
          finalText: ''
        },
        sign: {
          place: 'Semarang',
          dateText: getJakartaTodayParts().formatted
        },
        customFilename: '',
        filenameManuallyEdited: false,
        preview: {
          zoom: 0.85,
          isFullscreen: false,
          lastGeneratedBlob: null,
          srikandiValid: {
            nomorNaskah: false,
            ttdPengirim: false
          }
        }
      };

      state.paperSize = state.config.defaultPaper || 'F4';

      // =========================================================================
      // 3. UTILITY FUNCTIONS (DATE, STRING, TOAST, STORAGE)
      // =========================================================================
      function loadSavedConfig() {
        try {
          const raw = localStorage.getItem(STORAGE_KEY_CONFIG);
          if (!raw) return JSON.parse(JSON.stringify(DEFAULT_CONFIG));
          const parsed = JSON.parse(raw);
          return {
            ...JSON.parse(JSON.stringify(DEFAULT_CONFIG)),
            ...parsed,
            kabiroProfile: { ...DEFAULT_CONFIG.kabiroProfile, ...(parsed.kabiroProfile || {}) },
            signerStaf: { ...DEFAULT_CONFIG.signerStaf, ...(parsed.signerStaf || {}) },
            signerKabiro: { ...DEFAULT_CONFIG.signerKabiro, ...(parsed.signerKabiro || {}) }
          };
        } catch (e) {
          console.warn('Gagal memuat konfigurasi lokal:', e);
          return JSON.parse(JSON.stringify(DEFAULT_CONFIG));
        }
      }

      function getJakartaTodayParts() {
        const now = new Date();
        const formatter = new Intl.DateTimeFormat('en-CA', {
          timeZone: 'Asia/Jakarta',
          year: 'numeric',
          month: '2-digit',
          day: '2-digit'
        });
        const ymd = formatter.format(now); // YYYY-MM-DD in Asia/Jakarta
        const [y, m, d] = ymd.split('-').map(Number);
        const months = [
          'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
          'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'
        ];
        return {
          ymd,
          formatted: `${d} ${months[m - 1]} ${y}`
        };
      }

      function formatIndonesianDate(dateObj) {
        if (!(dateObj instanceof Date) || isNaN(dateObj.getTime())) return '';
        const months = [
          'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
          'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'
        ];
        return `${dateObj.getDate()} ${months[dateObj.getMonth()]} ${dateObj.getFullYear()}`;
      }

      function formatIndonesianDateRange(startStr, endStr) {
        if (!startStr) return '';
        const months = [
          'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
          'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'
        ];
        const parseYMD = (s) => {
          const parts = s.split('-').map(Number);
          if (parts.length !== 3) return null;
          return { y: parts[0], m: parts[1] - 1, d: parts[2] };
        };
        const s = parseYMD(startStr);
        if (!s) return '';
        if (!endStr || endStr === startStr) {
          return `${s.d} ${months[s.m]} ${s.y}`;
        }
        const e = parseYMD(endStr);
        if (!e) return `${s.d} ${months[s.m]} ${s.y}`;

        if (s.y === e.y && s.m === e.m) {
          return `${s.d}–${e.d} ${months[s.m]} ${s.y}`;
        }
        if (s.y === e.y) {
          return `${s.d} ${months[s.m]} – ${e.d} ${months[e.m]} ${s.y}`;
        }
        return `${s.d} ${months[s.m]} ${s.y} – ${e.d} ${months[e.m]} ${e.y}`;
      }

      function sanitizeFilenamePart(str) {
        return (str || '')
          .trim()
          .replace(/[\\/:*?"<>|]/g, '')
          .replace(/\s+/g, '_')
          .slice(0, 60);
      }

      function showToast(message, type = 'info') {
        if(busy && ['success','info'].includes(type))return;
        const container = document.getElementById('toast-container');
        const toast = document.createElement('div');
        const bgMap = {
          info: 'bg-white',
          success: 'bg-[#BDD9CF]',
          warning: 'bg-[#F9BF45]',
          error: 'bg-[#EF97B0]'
        };
        toast.className = `nb-card-sm ${bgMap[type] || 'bg-white'} p-3 text-xs font-semibold pointer-events-auto flex items-start gap-2 shadow-[4px_4px_0px_#171717]`;
        toast.innerHTML = `
          <span class="flex-1 leading-snug">${escapeHtml(message)}</span>
          <button type="button" class="font-mono font-bold px-1 hover:bg-black/10 rounded">✕</button>
        `;
        toast.querySelector('button').addEventListener('click', () => toast.remove());
        container.appendChild(toast);
        setTimeout(() => {
          if (toast.parentNode) toast.remove();
        }, 5500);
      }

      function escapeHtml(str) {
        return String(str ?? '')
          .replace(/&/g, '&amp;')
          .replace(/</g, '&lt;')
          .replace(/>/g, '&gt;')
          .replace(/"/g, '&quot;')
          .replace(/'/g, '&#39;');
      }

      function generateUid() {
        return 'id-' + Math.random().toString(36).slice(2, 10) + Date.now().toString(36);
      }

      // =========================================================================
      // 4. MASTER DOCX HANDLING & EMERGENCY FALLBACK GENERATOR
      // =========================================================================
      async function handleMasterDocxUpload(file, targetType) {
        if (!file) return;
        try {
          const arrayBuffer = await file.arrayBuffer();
          const zip = await JSZip.loadAsync(arrayBuffer);
          const docXmlFile = zip.file('word/document.xml');
          if (!docXmlFile) {
            throw new Error('File bukan dokumen Word (.docx) yang valid (word/document.xml tidak ditemukan).');
          }
          const xmlText = await docXmlFile.async('string');

          // Check SRIKANDI tokens inside the master XML (strip XML tags to check split runs)
          const plainText = xmlText.replace(/<[^>]+>/g, '');
          const hasNomor = plainText.includes('${nomor_naskah}');
          const hasTtd = plainText.includes('${ttd_pengirim}');

          if (!hasNomor || !hasTtd) {
            showToast(
              `Peringatan: Master "${file.name}" tidak memiliki parameter lengkap (${!hasNomor ? '${nomor_naskah} ' : ''}${!hasTtd ? '${ttd_pengirim}' : ''}). Pastikan menggunakan master resmi SRIKANDI.`,
              'warning'
            );
          } else {
            if(!busy)showToast(`Master SPT ${targetType} ("${file.name}") berhasil dimuat dan tervalidasi SRIKANDI.`, 'success');
          }

          checks[targetType]={nomorNaskah:hasNomor,ttdPengirim:hasTtd}; state.masters[targetType] = arrayBuffer;
          state.masterNames[targetType] = file.name;
          if(!busy)await remember({[targetType]:masterRecord(targetType)});
          updateAllUI();
          schedulePreviewRender(true);
        } catch (err) {
          if(busy)throw err; console.error(err);
          showToast(`Gagal membaca master DOCX: ${err.message}`, 'error');
        }
      }

      /**
       * Creates a clean, valid OOXML package matching the exact table layout of
       * Draft Contoh SPT.docx / Draft Contoh SPT Kabiro.docx so the user can test
       * and preview immediately even before uploading the official .docx files.
       */
      async function createFallbackMasterDocx(type) {
        const zip = new JSZip();

        const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`;

        const rels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

        const wordRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`;

        const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Bookman Old Style" w:hAnsi="Bookman Old Style" w:cs="Bookman Old Style"/>
        <w:sz w:val="22"/>
        <w:szCs w:val="22"/>
      </w:rPr>
    </w:rPrDefault>
  </w:docDefaults>
</w:styles>`;

        const isKabiro = type === 'KABIRO';
        const signerBlockXml = isKabiro
          ? `
            <w:p><w:r><w:t xml:space="preserve">Semarang, 7 Juli 2026</w:t></w:r></w:p>
            <w:p><w:r><w:t xml:space="preserve">a.n. Sekretaris Daerah</w:t></w:r></w:p>
            <w:p><w:r><w:t xml:space="preserve">Provinsi Jawa Tengah</w:t></w:r></w:p>
            <w:p><w:r><w:t xml:space="preserve">Asisten Ekonomi Dan Pembangunan</w:t></w:r></w:p>
            <w:p><w:r><w:t xml:space="preserve"></w:t></w:r></w:p>
            <w:p><w:r><w:t xml:space="preserve">\${ttd_pengirim}</w:t></w:r></w:p>
            <w:p><w:r><w:t xml:space="preserve"></w:t></w:r></w:p>
            <w:p><w:r><w:rPr><w:b/><w:u w:val="single"/></w:rPr><w:t xml:space="preserve"></w:t></w:r></w:p>
            <w:p><w:r><w:t xml:space="preserve">Pembina Utama Madya</w:t></w:r></w:p>
            <w:p><w:r><w:t xml:space="preserve"></w:t></w:r></w:p>
          `
          : `
            <w:p><w:r><w:t xml:space="preserve">Semarang, 7 Juli 2026</w:t></w:r></w:p>
            <w:p><w:r><w:t xml:space="preserve">a.n. Sekretaris Daerah</w:t></w:r></w:p>
            <w:p><w:r><w:t xml:space="preserve">Provinsi Jawa Tengah</w:t></w:r></w:p>
            <w:p><w:r><w:t xml:space="preserve">Asisten Ekonomi Dan Pembangunan</w:t></w:r></w:p>
            <w:p><w:r><w:t xml:space="preserve">u.b.</w:t></w:r></w:p>
            <w:p><w:r><w:t xml:space="preserve">Kepala Biro Perekonomian</w:t></w:r></w:p>
            <w:p><w:r><w:t xml:space="preserve"></w:t></w:r></w:p>
            <w:p><w:r><w:t xml:space="preserve">\${ttd_pengirim}</w:t></w:r></w:p>
            <w:p><w:r><w:t xml:space="preserve"></w:t></w:r></w:p>
            <w:p><w:r><w:rPr><w:b/><w:u w:val="single"/></w:rPr><w:t xml:space="preserve"></w:t></w:r></w:p>
            <w:p><w:r><w:t xml:space="preserve">Pembina Utama Muda</w:t></w:r></w:p>
            <w:p><w:r><w:t xml:space="preserve"></w:t></w:r></w:p>
          `;

        const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <!-- KOP SURAT PLACEHOLDER (Gunakan Master DOCX Asli untuk Logo Resmi Pemprov Jateng) -->
    <w:p>
      <w:pPr><w:jc w:val="center"/><w:spacing w:after="20"/></w:pPr>
      <w:r><w:rPr><w:b/><w:sz w:val="28"/></w:rPr><w:t>PEMERINTAH PROVINSI JAWA TENGAH</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:jc w:val="center"/><w:spacing w:after="20"/></w:pPr>
      <w:r><w:rPr><w:b/><w:sz w:val="32"/></w:rPr><w:t>SEKRETARIAT DAERAH</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr>
        <w:jc w:val="center"/>
        <w:pBdr><w:bottom w:val="double" w:sz="12" w:space="4" w:color="000000"/></w:pBdr>
        <w:spacing w:after="160"/>
      </w:pPr>
      <w:r><w:rPr><w:sz w:val="18"/></w:rPr><w:t>Jalan Pahlawan Nomor 9, Semarang, Jawa Tengah, Kode Pos 50243 Telepon 024-8311173</w:t></w:r>
    </w:p>

    <!-- JUDUL -->
    <w:p>
      <w:pPr><w:jc w:val="center"/><w:spacing w:after="20"/></w:pPr>
      <w:r><w:rPr><w:b/><w:u w:val="single"/><w:sz w:val="24"/></w:rPr><w:t>SURAT PERINTAH TUGAS</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:jc w:val="center"/><w:spacing w:after="160"/></w:pPr>
      <w:r><w:t xml:space="preserve">NOMOR: \${nomor_naskah}</w:t></w:r>
    </w:p>

    <!-- TABEL DASAR -->
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="9600" w:type="dxa"/>
        <w:tblBorders>
          <w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>
        </w:tblBorders>
      </w:tblPr>
      <w:tr>
        <w:tc><w:tcPr><w:tcW w:w="1400" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Dasar</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="300" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>:</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="400" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>1.</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="7500" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r><w:t>Dasar hukum placeholder</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>

    <!-- MEMERINTAHKAN -->
    <w:p>
      <w:pPr><w:jc w:val="center"/><w:spacing w:before="140" w:after="140"/></w:pPr>
      <w:r><w:rPr><w:b/></w:rPr><w:t>MEMERINTAHKAN:</w:t></w:r>
    </w:p>

    <!-- TABEL KEPADA -->
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="9600" w:type="dxa"/>
        <w:tblBorders>
          <w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>
        </w:tblBorders>
      </w:tblPr>
      <w:tr>
        <w:tc><w:tcPr><w:tcW w:w="1400" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Kepada</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="300" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>:</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="400" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>1.</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="1700" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Nama</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="300" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>:</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="5500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>-</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:tcPr><w:tcW w:w="1400" w:type="dxa"/></w:tcPr><w:p/></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="300" w:type="dxa"/></w:tcPr><w:p/></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="400" w:type="dxa"/></w:tcPr><w:p/></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="1700" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Pangkat/Gol</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="300" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>:</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="5500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>-</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:tcPr><w:tcW w:w="1400" w:type="dxa"/></w:tcPr><w:p/></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="300" w:type="dxa"/></w:tcPr><w:p/></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="400" w:type="dxa"/></w:tcPr><w:p/></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="1700" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>NIP</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="300" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>:</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="5500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>-</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:tcPr><w:tcW w:w="1400" w:type="dxa"/></w:tcPr><w:p/></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="300" w:type="dxa"/></w:tcPr><w:p/></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="400" w:type="dxa"/></w:tcPr><w:p/></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="1700" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Jabatan</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="300" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>:</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="5500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>-</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>

    <w:p><w:pPr><w:spacing w:after="80"/></w:pPr></w:p>

    <!-- TABEL UNTUK -->
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="9600" w:type="dxa"/>
        <w:tblBorders>
          <w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>
        </w:tblBorders>
      </w:tblPr>
      <w:tr>
        <w:tc><w:tcPr><w:tcW w:w="1400" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Untuk</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="300" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>:</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="400" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>1.</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="7500" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r><w:t>Uraian tugas placeholder</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>

    <w:p><w:pPr><w:spacing w:after="160"/></w:pPr></w:p>

    <!-- TABEL PENANDATANGANAN -->
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="9600" w:type="dxa"/>
        <w:tblBorders>
          <w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>
        </w:tblBorders>
      </w:tblPr>
      <w:tr>
        <w:tc><w:tcPr><w:tcW w:w="4600" w:type="dxa"/></w:tcPr><w:p/></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>${signerBlockXml}</w:tc>
      </w:tr>
    </w:tbl>

    <w:sectPr>
      <w:pgSz w:w="11906" w:h="18709"/>
      <w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>`;

        zip.file('[Content_Types].xml', contentTypes);
        zip.file('_rels/.rels', rels);
        zip.file('word/_rels/document.xml.rels', wordRels);
        zip.file('word/styles.xml', stylesXml);
        zip.file('word/document.xml', documentXml);

        return await zip.generateAsync({ type: 'arraybuffer' });
      }

      // =========================================================================
      // 5. OOXML CORE ENGINE — MODIFIES MASTER DOCX WITHOUT BREAKING STRUCTURE
      // =========================================================================
      const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

      function getWElements(parent, localName) {
        return Array.from(parent.getElementsByTagNameNS(W_NS, localName));
      }

      function getDirectWChildren(parent, localName) {
        return Array.from(parent.childNodes).filter(
          (n) => n.nodeType === 1 && n.namespaceURI === W_NS && n.localName === localName
        );
      }

      function getNodePlainText(node) {
        const tNodes = getWElements(node, 't');
        return tNodes.map((t) => t.textContent || '').join('');
      }

      /**
       * Safely sets text inside a <w:tc> or <w:p> while preserving the first run's
       * formatting (<w:rPr>) and enforcing black text color (#000000) so any red
       * template sample text becomes pure black in the output DOCX.
       */
      function setCellOrParagraphText(containerNode, newText, options = {}) {
        const { forceBlack = true, bold = null, underline = null } = options;
        const doc = containerNode.ownerDocument;
        let p = containerNode.localName === 'p' ? containerNode : getDirectWChildren(containerNode, 'p')[0];

        if (!p) {
          p = doc.createElementNS(W_NS, 'w:p');
          containerNode.appendChild(p);
        }

        // Remove extra paragraphs inside single-value cells so no stray lines remain
        if (containerNode.localName === 'tc') {
          const allPs = getDirectWChildren(containerNode, 'p');
          for (let i = 1; i < allPs.length; i++) {
            containerNode.removeChild(allPs[i]);
          }
        }

        // Extract template <w:rPr> from the first existing <w:r> if available
        const existingRuns = getDirectWChildren(p, 'r');
        let templateRPr = null;
        if (existingRuns.length > 0) {
          const rPr = getDirectWChildren(existingRuns[0], 'rPr')[0];
          if (rPr) {
            templateRPr = rPr.cloneNode(true);
          }
        }

        // Clear existing runs/hyperlinks/bookmarks inside <w:p> while preserving <w:pPr>
        Array.from(p.childNodes).forEach((child) => {
          if (!(child.nodeType === 1 && child.namespaceURI === W_NS && child.localName === 'pPr')) {
            p.removeChild(child);
          }
        });

        const newRun = doc.createElementNS(W_NS, 'w:r');
        const rPr = templateRPr || doc.createElementNS(W_NS, 'w:rPr');

        if (forceBlack) {
          // Remove any red/colored <w:color> and set w:val="000000"
          const colors = getDirectWChildren(rPr, 'color');
          colors.forEach((c) => rPr.removeChild(c));
          const colorEl = doc.createElementNS(W_NS, 'w:color');
          colorEl.setAttributeNS(W_NS, 'w:val', '000000');
          rPr.appendChild(colorEl);
        }

        if (bold === true && getDirectWChildren(rPr, 'b').length === 0) {
          rPr.appendChild(doc.createElementNS(W_NS, 'w:b'));
        }
        if (underline === true && getDirectWChildren(rPr, 'u').length === 0) {
          const uEl = doc.createElementNS(W_NS, 'w:u');
          uEl.setAttributeNS(W_NS, 'w:val', 'single');
          rPr.appendChild(uEl);
        }

        if (rPr.childNodes.length > 0) {
          newRun.appendChild(rPr);
        }

        const tEl = doc.createElementNS(W_NS, 'w:t');
        tEl.setAttribute('xml:space', 'preserve');
        tEl.textContent = newText;
        newRun.appendChild(tEl);
        p.appendChild(newRun);
      }

      /**
       * Enforces black text color on all runs in a subtree EXCEPT runs containing
       * SRIKANDI tokens (${nomor_naskah} or ${ttd_pengirim}) which are kept untouched.
       */
      function normalizeRunsToBlack(rootNode) {
        const runs = getWElements(rootNode, 'r');
        runs.forEach((r) => {
          const txt = getNodePlainText(r);
          if (txt.includes('${nomor_naskah}') || txt.includes('${ttd_pengirim}')) {
            return;
          }
          const rPr = getDirectWChildren(r, 'rPr')[0];
          if (rPr) {
            const colors = getDirectWChildren(rPr, 'color');
            colors.forEach((c) => {
              const val = (c.getAttributeNS(W_NS, 'val') || c.getAttribute('w:val') || '').toUpperCase();
              if (val && val !== '000000' && val !== 'AUTO') {
                c.setAttributeNS(W_NS, 'w:val', '000000');
              }
            });
          }
        });
      }

      /**
       * Identifies tables in word/document.xml by semantic content:
       * - Dasar table (contains "Dasar")
       * - Kepada table (contains "Kepada")
       * - Untuk table (contains "Untuk")
       * - Signer table or body container (contains "${ttd_pengirim}", "Semarang,", "a.n.", or "Sekretaris Daerah")
       */
      function identifyMasterTables(xmlDoc) {
        const tables = getWElements(xmlDoc, 'tbl');
        let dasarTbl = null;
        let kepadaTbl = null;
        let untukTbl = null;
        let signerTbl = null;

        tables.forEach((tbl) => {
          const txt = getNodePlainText(tbl);
          if (!dasarTbl && /\bDasar\b/i.test(txt)) {
            dasarTbl = tbl;
          } else if (!kepadaTbl && /\bKepada\b/i.test(txt)) {
            kepadaTbl = tbl;
          } else if (!untukTbl && /\bUntuk\b/i.test(txt)) {
            untukTbl = tbl;
          } else if (
            !signerTbl &&
            (txt.includes('${ttd_pengirim}') ||
              /Sekretaris\s+Daerah/i.test(txt) ||
              /Asisten\s+Ekonomi/i.test(txt) ||
              /Kepala\s+Biro/i.test(txt) ||
              (/\bSemarang\s*,/i.test(txt) && /\bNIP\b/i.test(txt)))
          ) {
            signerTbl = tbl;
          }
        });

        // Fallback: if signature block is in a table after "Untuk" or directly in <w:body> paragraphs
        if (!signerTbl && untukTbl) {
          const untukIdx = tables.indexOf(untukTbl);
          if (untukIdx !== -1 && untukIdx + 1 < tables.length) {
            signerTbl = tables[untukIdx + 1];
          }
        }

        if (!signerTbl) {
          const body = getWElements(xmlDoc, 'body')[0];
          if (body) {
            const bodyText = getNodePlainText(body);
            if (bodyText.includes('${ttd_pengirim}') || /\bSemarang\s*,/i.test(bodyText)) {
              signerTbl = body;
            }
          }
        }

        return { dasarTbl, kepadaTbl, untukTbl, signerTbl };
      }

      /**
       * Builds the complete DOCX ArrayBuffer from active master + current form state.
       */
      async function buildSptDocx() {
        let masterBuffer = state.masters[state.sptType];
        if (!masterBuffer) {
          if (!state.masters.FALLBACK) {
            state.masters.FALLBACK = await createFallbackMasterDocx(state.sptType);
          } else {
            // Regenerate fallback matching current sptType
            state.masters.FALLBACK = await createFallbackMasterDocx(state.sptType);
          }
          masterBuffer = state.masters.FALLBACK;
        }

        const zip = await JSZip.loadAsync(masterBuffer);
        const docFile = zip.file('word/document.xml');
        if (!docFile) {
          throw new Error('Struktur DOCX tidak valid: word/document.xml tidak ditemukan.');
        }

        const xmlString = await docFile.async('string');
        const parser = new DOMParser();
        const xmlDoc = parser.parseFromString(xmlString, 'application/xml');

        const parseError = xmlDoc.getElementsByTagName('parsererror')[0];
        if (parseError) {
          throw new Error('Gagal mem-parsing XML internal dokumen Word.');
        }

        const { dasarTbl, kepadaTbl, untukTbl, signerTbl } = identifyMasterTables(xmlDoc);

        // ---------------------------------------------------------------------
        // A. UPDATE DASAR TABLE (DASAR HUKUM + OPTIONAL DASAR SURAT UNDANGAN)
        // ---------------------------------------------------------------------
        if (dasarTbl) {
          const rows = getDirectWChildren(dasarTbl, 'tr');
          if (rows.length > 0) {
            // Find template row with 4 cells (Label | : | No. | Text) or 3 cells
            const templateRow = rows.find((r) => getDirectWChildren(r, 'tc').length >= 4) || rows[0];
            const activeDasarList = state.config.dasarHukum
              .filter((d) => d.active && d.text.trim().length > 0)
              .map((d) => d.text.trim());

            if (state.undangan.enabled && state.undangan.finalText.trim().length > 0) {
              activeDasarList.push(state.undangan.finalText.trim());
            }

            if (activeDasarList.length === 0) {
              activeDasarList.push('-');
            }

            // Clear existing rows in dasarTbl
            rows.forEach((r) => dasarTbl.removeChild(r));

            activeDasarList.forEach((itemText, idx) => {
              const newRow = templateRow.cloneNode(true);
              const cells = getDirectWChildren(newRow, 'tc');

              if (cells.length >= 4) {
                setCellOrParagraphText(cells[0], idx === 0 ? 'Dasar' : '');
                setCellOrParagraphText(cells[1], idx === 0 ? ':' : '');
                setCellOrParagraphText(cells[2], `${idx + 1}.`);
                setCellOrParagraphText(cells[3], itemText);
              } else if (cells.length === 3) {
                setCellOrParagraphText(cells[0], idx === 0 ? 'Dasar' : '');
                setCellOrParagraphText(cells[1], idx === 0 ? ':' : '');
                setCellOrParagraphText(cells[2], `${idx + 1}. ${itemText}`);
              }
              dasarTbl.appendChild(newRow);
            });
          }
        }

        // ---------------------------------------------------------------------
        // B. UPDATE KEPADA TABLE (4-ROW IDENTITY BLOCK PER ASSIGNEE)
        // ---------------------------------------------------------------------
        if (kepadaTbl) {
          const rows = getDirectWChildren(kepadaTbl, 'tr');
          // Identify the 4 prototype rows: Nama, Pangkat/Gol, NIP, Jabatan
          let idxNama = rows.findIndex((r) => /\bNama\b/i.test(getNodePlainText(r)));
          if (idxNama === -1) idxNama = 0;

          const protoRows = [
            rows[idxNama] || rows[0],
            rows[idxNama + 1] || rows[0],
            rows[idxNama + 2] || rows[0],
            rows[idxNama + 3] || rows[0]
          ].map((r) => r.cloneNode(true));

          // Remove all existing rows in kepadaTbl
          rows.forEach((r) => kepadaTbl.removeChild(r));

          const assignees = state.selectedAssignees.length > 0
            ? state.selectedAssignees
            : [{ nama: '-', pangkat: '-', nip: '-', jabatan: '-' }];

          assignees.forEach((person, pIdx) => {
            const fields = [
              { label: 'Nama', value: person.nama || '-' },
              { label: 'Pangkat/Gol', value: person.pangkat || '-' },
              { label: 'NIP', value: person.nip || '-' },
              { label: 'Jabatan', value: person.jabatan || '-' }
            ];

            fields.forEach((field, fIdx) => {
              const rowClone = protoRows[fIdx].cloneNode(true);
              const cells = getDirectWChildren(rowClone, 'tc');

              // Add keepNext on rows 0, 1, 2 so a 4-row person block doesn't split across pages
              if (fIdx < 3) {
                cells.forEach((tc) => {
                  const p = getDirectWChildren(tc, 'p')[0];
                  if (p) {
                    let pPr = getDirectWChildren(p, 'pPr')[0];
                    if (!pPr) {
                      pPr = xmlDoc.createElementNS(W_NS, 'w:pPr');
                      p.insertBefore(pPr, p.firstChild);
                    }
                    if (getDirectWChildren(pPr, 'keepNext').length === 0) {
                      pPr.appendChild(xmlDoc.createElementNS(W_NS, 'w:keepNext'));
                    }
                  }
                });
              }

              if (cells.length >= 6) {
                // Standard 6-column master layout: [Kepada] [:] [1.] [Nama] [:] [Value]
                setCellOrParagraphText(cells[0], pIdx === 0 && fIdx === 0 ? 'Kepada' : '');
                setCellOrParagraphText(cells[1], pIdx === 0 && fIdx === 0 ? ':' : '');
                setCellOrParagraphText(cells[2], fIdx === 0 ? `${pIdx + 1}.` : '');
                setCellOrParagraphText(cells[3], field.label);
                setCellOrParagraphText(cells[4], ':');
                setCellOrParagraphText(cells[5], field.value);
              } else if (cells.length === 5) {
                setCellOrParagraphText(cells[0], pIdx === 0 && fIdx === 0 ? 'Kepada' : '');
                setCellOrParagraphText(cells[1], pIdx === 0 && fIdx === 0 ? ':' : '');
                setCellOrParagraphText(cells[2], fIdx === 0 ? `${pIdx + 1}.` : '');
                setCellOrParagraphText(cells[3], `${field.label} :`);
                setCellOrParagraphText(cells[4], field.value);
              }

              kepadaTbl.appendChild(rowClone);
            });

            // Add spacer row between assignees if there are more assignees
            if (pIdx < assignees.length - 1) {
              const spacerRow = protoRows[3].cloneNode(true);
              const spacerCells = getDirectWChildren(spacerRow, 'tc');
              spacerCells.forEach((c) => setCellOrParagraphText(c, ''));
              kepadaTbl.appendChild(spacerRow);
            }
          });
        }

        // ---------------------------------------------------------------------
        // C. UPDATE UNTUK TABLE (NO. 1 DYNAMIC + NO. 2..N FIXED TASKS)
        // ---------------------------------------------------------------------
        if (untukTbl) {
          const rows = getDirectWChildren(untukTbl, 'tr');
          if (rows.length > 0) {
            const templateRow = rows.find((r) => getDirectWChildren(r, 'tc').length >= 4) || rows[0];
            const dynamicTask1 = state.task.finalText.trim() || '-';
            const allTasks = [dynamicTask1, ...state.config.fixedTasks.filter((t) => t.trim().length > 0)];

            rows.forEach((r) => untukTbl.removeChild(r));

            allTasks.forEach((taskTxt, idx) => {
              const newRow = templateRow.cloneNode(true);
              const cells = getDirectWChildren(newRow, 'tc');
              if (cells.length >= 4) {
                setCellOrParagraphText(cells[0], idx === 0 ? 'Untuk' : '');
                setCellOrParagraphText(cells[1], idx === 0 ? ':' : '');
                setCellOrParagraphText(cells[2], `${idx + 1}.`);
                setCellOrParagraphText(cells[3], taskTxt);
              } else if (cells.length === 3) {
                setCellOrParagraphText(cells[0], idx === 0 ? 'Untuk' : '');
                setCellOrParagraphText(cells[1], idx === 0 ? ':' : '');
                setCellOrParagraphText(cells[2], `${idx + 1}. ${taskTxt}`);
              }
              untukTbl.appendChild(newRow);
            });
          }
        }

        // ---------------------------------------------------------------------
        // D. UPDATE SIGNER BLOCK (PRESERVING ${ttd_pengirim} EXACTLY)
        // ---------------------------------------------------------------------
        if (signerTbl) {
          updateSignerTableSafely(xmlDoc, signerTbl);
          const profile=state.sptType==='KABIRO'?state.config.signerKabiro:state.config.signerStaf;
          for(const node of getWElements(xmlDoc,'t')){
            const m=node.textContent.match(/^(\s*)\[\[lisa_(nama|nip|pangkat)\]\]$/);
            if(!m)continue;
            const val=String(profile[m[2]]||'').trim();
            node.textContent=m[1]+(m[2]==='nip'&&!/^NIP/i.test(val)?'NIP ':'')+val;
          }
        } else {
          throw new Error('Blok penandatanganan pada master DOCX tidak ditemukan.');
        }

        // ---------------------------------------------------------------------
        // E. UPDATE PAPER SIZE (A4 vs F4) WITHOUT TOUCHING MARGINS/ORIENTATION
        // ---------------------------------------------------------------------
        const sectPrs = getWElements(xmlDoc, 'sectPr');
        sectPrs.forEach((sectPr) => {
          let pgSz = getDirectWChildren(sectPr, 'pgSz')[0];
          if (!pgSz) {
            pgSz = xmlDoc.createElementNS(W_NS, 'w:pgSz');
            sectPr.insertBefore(pgSz, sectPr.firstChild);
          }
          // OOXML Twips: 1 mm = 56.6929 twips
          // Width: 210 mm = 11906 twips
          // F4 Height: 330 mm = 18709 twips
          // A4 Height: 297 mm = 16838 twips
          pgSz.setAttributeNS(W_NS, 'w:w', '11906');
          pgSz.setAttributeNS(W_NS, 'w:h', state.paperSize === 'A4' ? '16838' : '18709');
          if (pgSz.getAttributeNS(W_NS, 'orient') === 'landscape') {
            pgSz.removeAttributeNS(W_NS, 'orient');
          }
        });

        // ---------------------------------------------------------------------
        // F. NORMALIZE SAMPLE RED TEXT TO BLACK (EXCEPT SRIKANDI TOKENS)
        // ---------------------------------------------------------------------
        normalizeRunsToBlack(xmlDoc.documentElement);

        // Serialize XML back to word/document.xml
        const serializer = new XMLSerializer();
        const updatedXml = serializer.serializeToString(xmlDoc);

        // Final SRIKANDI integrity check on serialized XML
        const plainCheck = updatedXml.replace(/<[^>]+>/g, '');
        state.preview.srikandiValid = {
          nomorNaskah: plainCheck.includes('${nomor_naskah}'),
          ttdPengirim: plainCheck.includes('${ttd_pengirim}')
        };

        zip.file('word/document.xml', updatedXml);

        const outBlob = await zip.generateAsync({
          type: 'blob',
          mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        });

        state.preview.lastGeneratedBlob = outBlob;
        return outBlob;
      }

      /**
       * Updates ONLY the penetapan paragraph (e.g. "Semarang," or "Semarang, <old date>")
       * inside the signature block while preserving exact original paragraph properties,
       * tabs, indentation, alignment, font, black color, table layout, and ${ttd_pengirim}.
       */
      function updateSignerTableSafely(xmlDoc, signerContainer) {
        const placeText = (state.sign.place || 'Semarang').trim() || 'Semarang';
        const dateText = (state.sign.dateText || '').trim();
        const placeAndDate = dateText ? `${placeText}, ${dateText}` : `${placeText},`;

        // Ensure table rows inside signature table cannot split awkwardly across pages
        if (signerContainer.localName === 'tbl') {
          const rows = getDirectWChildren(signerContainer, 'tr');
          rows.forEach((tr) => {
            let trPr = getDirectWChildren(tr, 'trPr')[0];
            if (!trPr) {
              trPr = xmlDoc.createElementNS(W_NS, 'w:trPr');
              tr.insertBefore(trPr, tr.firstChild);
            }
            if (getDirectWChildren(trPr, 'cantSplit').length === 0) {
              trPr.appendChild(xmlDoc.createElementNS(W_NS, 'w:cantSplit'));
            }
          });
        }

        // Gather candidate paragraphs in the signature section (exclude kop surat paragraphs if signerContainer is <w:body>)
        let allPsInSigner = getWElements(signerContainer, 'p');
        if (signerContainer.localName === 'body') {
          const memerintahkanIdx = allPsInSigner.findIndex((p) => /MEMERINTAHKAN/i.test(getNodePlainText(p)));
          if (memerintahkanIdx !== -1) {
            allPsInSigner = allPsInSigner.slice(memerintahkanIdx + 1);
          }
        }

        // Identify the penetapan paragraph containing "Semarang," (or "<place>,")
        // Exclude kop surat address lines ("Jalan Pahlawan Nomor 9, Semarang, Jawa Tengah...")
        let penetapanP = allPsInSigner.find((p) => {
          const txt = getNodePlainText(p);
          if (txt.includes('${ttd_pengirim}')) return false;
          if (/Jalan\s+Pahlawan|Kode\s+Pos|Faksimile/i.test(txt)) return false;
          return /\bSemarang\s*,/i.test(txt);
        });

        // Fallback match if master used another city name followed by comma before signature
        if (!penetapanP) {
          penetapanP = allPsInSigner.find((p) => {
            const txt = getNodePlainText(p).trim();
            if (!txt || txt.includes('${ttd_pengirim}')) return false;
            if (/Jalan\s+Pahlawan|Kode\s+Pos|Faksimile/i.test(txt)) return false;
            if (/^(a\.n\.|u\.b\.|Sekretaris|Provinsi|Asisten|Kepala|NIP\b)/i.test(txt)) return false;
            return /^[A-Za-zÀ-ÿ\s.-]+,\s*.*$/.test(txt);
          });
        }

        if (!penetapanP) {
          throw new Error(
            'Paragraf penetapan ("Semarang,") pada bagian penandatanganan master DOCX tidak ditemukan.'
          );
        }

        // Preserve any leading tab/spaces before "Semarang," inside the paragraph
        const originalFullText = getNodePlainText(penetapanP);
        const leadingWhitespaceMatch = originalFullText.match(/^(\s*)/);
        const leadingPrefix = leadingWhitespaceMatch ? leadingWhitespaceMatch[1] : '';

        // Update ONLY penetapanP while keeping its <w:pPr> (tabs, indent, alignment, spacing)
        // and its original <w:rPr> (font family, font size) with black text color (#000000).
        setCellOrParagraphText(penetapanP, `${leadingPrefix}${placeAndDate}`, {
          forceBlack: true
        });
      }

      // =========================================================================
      // 6. SENTENCE COMPOSERS, FILENAME & STATE SWITCHERS
      // =========================================================================
      function updateAutoFilename() {
        if (state.filenameManuallyEdited) return;
        const prefix = state.sptType === 'KABIRO' ? 'SPT_KABIRO' : 'SPT_STAF';
        const activityPart = sanitizeFilenamePart(state.task.name) || 'Penugasan';
        const datePart = sanitizeFilenamePart(state.sign.dateText) || sanitizeFilenamePart(getJakartaTodayParts().formatted);
        const generated = `${prefix}_${activityPart}_${datePart}`;
        state.customFilename = generated;
        const inputEl = document.getElementById('inp-output-filename');
        if (inputEl) inputEl.value = generated;
      }

      function composeUndanganSentence() {
        if (state.undangan.mode !== 'auto') return;
        const instansi = (state.undangan.instansi || '').trim();
        const nomor = (state.undangan.nomor || '').trim();
        const tanggal = (state.undangan.tanggal || '').trim();
        const perihal = (state.undangan.perihal || '').trim();

        const parts = ['Surat'];
        if (instansi) parts.push(instansi);
        if (nomor) parts.push(`Nomor ${nomor}`);
        if (tanggal) parts.push(`tanggal ${tanggal}`);
        if (perihal) parts.push(`perihal ${perihal}`);

        const sentence = parts.length > 1 ? `${parts.join(' ')};` : '';
        state.undangan.finalText = sentence;
        const ta = document.getElementById('txt-undangan-result');
        if (ta) ta.value = sentence;
      }

      function composeTaskSentence() {
        if (state.task.mode !== 'auto') return;
        const taskType = state.task.type === 'CUSTOM'
          ? (state.task.typeCustom || '').trim()
          : (state.task.type || '').trim();
        const purpose = state.task.purpose === 'CUSTOM'
          ? (state.task.purposeCustom || '').trim()
          : (state.task.purpose || '').trim();
        const name = (state.task.name || '').trim();
        const venue = (state.task.venue || '').trim();
        const city = (state.task.city || '').trim();
        const dateRange = formatIndonesianDateRange(state.task.dateStart, state.task.dateEnd);

        let sentence = '';
        if (taskType) {
          sentence += `Melaksanakan ${taskType}`;
        }
        if (purpose || name) {
          sentence += `${sentence ? ' ' : ''}dalam rangka ${[purpose, name].filter(Boolean).join(' ')}`;
        }
        if (venue) {
          sentence += ` bertempat di ${venue}`;
        }
        if (city) {
          sentence += ` di ${city}`;
        }
        if (dateRange) {
          sentence += ` pada tanggal ${dateRange}`;
        }
        if (sentence && !sentence.endsWith('.')) {
          sentence += '.';
        }

        state.task.finalText = sentence;
        const ta = document.getElementById('txt-task-final');
        if (ta) ta.value = sentence;
        updateAutoFilename();
      }

      function applyKabiroAssignee() {
        const kabiro = state.config.kabiroProfile;
        state.selectedAssignees = [
          {
            uid: generateUid(),
            source: 'internal',
            dbId: 'kabiro-default',
            nama: kabiro.nama || '-',
            pangkat: kabiro.pangkat || '-',
            nip: kabiro.nip || '-',
            jabatan: kabiro.jabatan || 'KEPALA BIRO PEREKONOMIAN'
          }
        ];
      }

      function setSptType(newType) {
        state.sptType = newType;
        const btnStaf = document.getElementById('btn-type-staf');
        const btnKabiro = document.getElementById('btn-type-kabiro');

        if (newType === 'STAF') {
          btnStaf.className = 'nb-btn py-2 px-2 text-xs bg-[#F9BF45] nb-btn-active';
          btnKabiro.className = 'nb-btn py-2 px-2 text-xs bg-[#F3F1EA]';
          state.selectedAssignees = state.selectedAssignees.filter((a) => a.dbId !== 'kabiro-default');
        } else {
          btnKabiro.className = 'nb-btn py-2 px-2 text-xs bg-[#F9BF45] nb-btn-active';
          btnStaf.className = 'nb-btn py-2 px-2 text-xs bg-[#F3F1EA]';
          applyKabiroAssignee();
        }

        updateAutoFilename();
        renderEmployeeDbList();
        renderSelectedAssigneesList();
        updateAllUI();
        schedulePreviewRender(true);
      }

      function setPaperSize(newPaper) {
        state.paperSize = newPaper;
        const btnF4 = document.getElementById('btn-paper-f4');
        const btnA4 = document.getElementById('btn-paper-a4');

        if (newPaper === 'F4') {
          btnF4.className = 'nb-btn py-2 px-2 text-xs bg-[#BDD9CF] nb-btn-active';
          btnA4.className = 'nb-btn py-2 px-2 text-xs bg-[#F3F1EA]';
        } else {
          btnA4.className = 'nb-btn py-2 px-2 text-xs bg-[#BDD9CF] nb-btn-active';
          btnF4.className = 'nb-btn py-2 px-2 text-xs bg-[#F3F1EA]';
        }

        updateAllUI();
        schedulePreviewRender(true);
      }

      // =========================================================================
      // 7. EXCEL DATABASE IMPORT (SHEETJS) & EMPLOYEE LIST RENDERER
      // =========================================================================
      async function handleExcelUpload(file) {
        if (!file) return;
        try {
          if (typeof XLSX === 'undefined') {
            throw new Error('Library SheetJS (XLSX) gagal dimuat.');
          }
          const buffer = await file.arrayBuffer();
          const workbook = XLSX.read(buffer, { type: 'array', raw: false, cellText: true });
          const firstSheetName = workbook.SheetNames[0];
          const sheet = workbook.Sheets[firstSheetName];
          const rows = XLSX.utils.sheet_to_json(sheet, { defval: '', raw: false });

          if (!rows || rows.length === 0) {
            throw new Error('Sheet Excel kosong atau tidak memiliki baris data.');
          }

          let precisionWarningFound = false;
          const parsedEmployees = [];

          rows.forEach((row, index) => {
            // Flexible column key matching (case-insensitive)
            const getCol = (candidates) => {
              const keys = Object.keys(row);
              for (const cand of candidates) {
                const foundKey = keys.find((k) => k.trim().toLowerCase() === cand.toLowerCase());
                if (foundKey !== undefined && String(row[foundKey]).trim() !== '') {
                  return String(row[foundKey]).trim();
                }
              }
              return '';
            };

            const nama = getCol(['Nama', 'Nama Lengkap', 'Nama Pegawai']);
            if (!nama) return;

            let nip = getCol(['NIP', 'Nomor Induk Pegawai']);
            const golongan = getCol(['Golongan', 'Pangkat/Gol', 'Pangkat / Golongan', 'Pangkat']) || '-';
            const jabatan = getCol(['Jabatan']) || '-';
            const peran = getCol(['Peran']) || '';
            const no = getCol(['No.', 'No', 'Nomor']) || String(index + 1);

            let rowNipWarn = false;
            if (nip) {
              // Detect scientific notation or lost precision from numeric Excel cells
              if (/e\+/i.test(nip) || (/^\d+$/.test(nip.replace(/\s+/g, '')) && nip.replace(/\s+/g, '').length === 18 && nip.replace(/\s+/g, '').endsWith('000'))) {
                precisionWarningFound = true;
                rowNipWarn = true;
              }
            } else {
              nip = '-';
            }

            parsedEmployees.push({
              jk: getCol(['JK','Jenis Kelamin','Jenis_Kelamin','Gender']),
              id: `emp-${index}-${generateUid()}`,
              no,
              nama,
              nip,
              golongan,
              jabatan,
              peran,
              nipWarning: rowNipWarn
            });
          });

          if (parsedEmployees.length === 0) {
            throw new Error('Tidak ditemukan kolom "Nama" pada file Excel.');
          }

          state.employeeDb = parsedEmployees;completeSelections();renderSelectedAssigneesList();
          state.hasNipPrecisionWarning = precisionWarningFound;
          if(!busy)await remember({employees:employeeRecord()});

          renderEmployeeDbList();
          updateAllUI();
          if(!busy)showToast(`Berhasil memuat ${parsedEmployees.length} pegawai dari "${file.name}".`, 'success');
        } catch (err) {
          if(busy)throw err; console.error(err);
          showToast(`Gagal membaca file Excel: ${err.message}`, 'error');
        }
      }

      function renderEmployeeDbList() {
        const container = document.getElementById('employee-db-list');
        const warningBanner = document.getElementById('nip-warning-banner');
        if (warningBanner) {
          warningBanner.classList.toggle('hidden', !state.hasNipPrecisionWarning);
        }

        const list=participants();
        document.getElementById('inp-search-pegawai').placeholder=state.employeeDb.length?'Cari nama, NIP, jabatan':'Cari nama atau bagian';
        if(!list.length){
          container.textContent=loadingNames?'Memuat nama dari MOVA…':namesError||'Menyiapkan daftar pelaksana…';
          if(!loadingNames&&namesError){
           const retry=document.createElement('button');retry.type='button';retry.textContent='Coba lagi';retry.onclick=getNames;retry.style.marginLeft='10px';container.append(retry)
          }
          return;
        }
        const keyword = (document.getElementById('inp-search-pegawai').value || '').trim().toLowerCase();
        const filtered = list.filter(
          (emp) =>
            emp.nama.toLowerCase().includes(keyword) || (emp.bagian||'').toLowerCase().includes(keyword) ||
            emp.jabatan.toLowerCase().includes(keyword) ||
            emp.nip.toLowerCase().includes(keyword)
        );

        if (filtered.length === 0) {
          container.innerHTML = `
            <div class="text-center py-3 text-xs text-neutral-600">
              Tidak ada pegawai yang cocok dengan pencarian "<strong>${escapeHtml(keyword)}</strong>".
            </div>
          `;
          return;
        }

        container.innerHTML = filtered
          .map((emp) => {
            const isChecked = state.selectedAssignees.some((a) => a.dbId === emp.id);
            return `
              <label class="flex items-start gap-2 p-2 bg-white border border-[#171717] rounded-md cursor-pointer hover:bg-[#FFFDF5] transition-colors">
                <input type="checkbox" data-emp-id="${escapeHtml(emp.id)}" ${isChecked ? 'checked' : ''}
                  class="mt-0.5 w-4 h-4 accent-[#171717] cursor-pointer shrink-0" />
                <div class="min-w-0 flex-1 text-xs">
                  <div class="font-bold truncate">
                    ${escapeHtml(emp.nama)}
                    ${emp.nipWarning ? '<span class="text-[10px] font-mono bg-[#F9BF45] px-1 rounded border border-[#171717] ml-1">Cek NIP</span>' : ''}
                  </div>
                  <div class="text-[11px] text-neutral-700 truncate">${escapeHtml(emp.bagian||emp.jabatan)}</div>
                  <div class="font-mono text-[10px] text-neutral-500">
                    ${emp.fromMova?'':escapeHtml(emp.golongan)+' • NIP: '+escapeHtml(emp.nip)}
                  </div>
                </div>
              </label>
            `;
          })
          .join('');

        container.querySelectorAll('input[type="checkbox"][data-emp-id]').forEach((chk) => {
          chk.addEventListener('change', (e) => {
            toggleInternalEmployee(e.target.getAttribute('data-emp-id'), e.target.checked);
          });
        });
      }

      // =========================================================================
      // 8. LIVE PREVIEW RENDERER (DOCX-PREVIEW) & UI SYNCHRONIZATION
      // =========================================================================
      let previewDebounceTimer = null;

      let lastSelection=-1,lastRows=[],pendingFocus=false;
const checks={};
function applyPreviewZoom(){
 el('docx-render-target').style.fontSize=state.preview.zoom+'em';
 el('lbl-zoom-level').textContent=Math.round(state.preview.zoom*100)+'%'
}
function fitPreviewToWidth(){state.preview.zoom=1;applyPreviewZoom()}
function schedulePreviewRender(){
 syncUI()
}
function renderOverview(){
 const root=el('docx-render-target');
 if(!root.dataset.ready){
 root.dataset.ready='yes';root.innerHTML='<div class="overviewTitle"><strong>Ringkasan SPT</strong><span id="kind"></span></div><p class="office">Biro Perekonomian · Setda Provinsi Jawa Tengah</p>'+['Dasar','Pegawai','Penugasan','Penetapan'].map((x,i)=>'<section class="part" id="part'+i+'"><button class="partTitle" type="button"><b>0'+(i+1)+'</b>'+x+'<small></small></button><div class="info"></div></section>').join('')+'<div class="note">Tata letak akhir mengikuti dokumen Word.</div>';
 root.querySelectorAll('.partTitle').forEach((btn,i)=>btn.onclick=()=>{if(state.preview.isFullscreen)el('btn-fullscreen').click();go(i)});
 fitPreviewToWidth()
 }
 const {config,selectedAssignees:people,undangan:u,task,sign,sptType:type}=state;
 const laws=config.dasarHukum.filter(x=>x.active&&x.text.trim()).map(x=>x.text);
 const signer=type==='KABIRO'?config.signerKabiro:config.signerStaf;
 el('kind').textContent=type==='KABIRO'?'Kabiro':'Staf';
 const esc=x=>escapeHtml(String(x||''));
 const list=xs=>'<ol>'+xs.map(x=>'<li>'+esc(x)+'</li>').join('')+'</ol>';
 const details=(xs,label)=>xs.length?'<details><summary>'+label+'</summary>'+list(xs)+'</details>':'';
 const line=(v,empty)=>v?'<p>'+esc(v)+'</p>':'<em>'+empty+'</em>';
 const rows=[
 details(laws,'Lihat rincian')+(u.enabled?line(u.finalText,'Isi dasar undangan'):(!laws.length?'<em>Belum ada dasar surat</em>':'')),
 people.length?list(people.map(p=>p.nama)):'<em>Belum ada pegawai dipilih</em>',
 line(task.finalText,'Isi uraian tugas')+details(config.fixedTasks.filter(x=>x.trim()),'Ketentuan tetap'),
 line([sign.place,sign.dateText].filter(Boolean).join(', '),'Isi tanggal surat')+line(type==='KABIRO'?'Asisten Ekonomi dan Pembangunan':'Kepala Biro Perekonomian')+line(signer.nama,'Profil pejabat belum dimuat')
 ];
 rows.forEach((html,i)=>{
 const part=el('part'+i),info=part.querySelector('.info');
 part.classList.toggle('active',i===current);
 part.querySelector('small').textContent=[laws.length+' dasar hukum',people.length+' orang','',''][i];
 if(lastRows[i]!==html){
 const opened=!!info.querySelector('details[open]');
 const oldCount=info.querySelectorAll('li').length;
 info.innerHTML=html;
 if(opened&&info.querySelector('details'))info.querySelector('details').open=true;
 if(i===1&&people.length>oldCount)info.querySelector('li:last-child')?.classList.add('incoming');
 }
 });
 lastRows=rows;
 if(lastSelection!==current||pendingFocus){
 lastSelection=current;pendingFocus=false;
 requestAnimationFrame(()=>{
 const stage=el('docx-preview-stage'),part=el('part'+current);
 if(!stage.clientHeight)return;
 const offset=part.getBoundingClientRect().top-stage.getBoundingClientRect().top;
 if(offset<0||offset+part.offsetHeight>stage.clientHeight)stage.scrollTo({top:Math.max(0,stage.scrollTop+offset-12),behavior:matchMedia('(prefers-reduced-motion: reduce)').matches?'instant':'smooth'})
 })
 }
 const flags=checks[type];
 if(flags){state.preview.srikandiValid=flags;updateSrikandiIndicators()}
 else{el('badge-srikandi-status').textContent='Master belum dimuat';el('ind-nomor-naskah').textContent='';el('ind-ttd-pengirim').textContent=''}
}
function updateSrikandiIndicators() {
        const { nomorNaskah, ttdPengirim } = state.preview.srikandiValid;
        const badgeMain = document.getElementById('badge-srikandi-status');
        const indNomor = document.getElementById('ind-nomor-naskah');
        const indTtd = document.getElementById('ind-ttd-pengirim');

        if (indNomor) {
          indNomor.textContent = `${nomorNaskah ? '✓' : '✕'} \${nomor_naskah}`;
          indNomor.className = `px-1.5 py-0.5 rounded border border-[#171717] ${nomorNaskah ? 'bg-[#BDD9CF]' : 'bg-[#EF97B0]'}`;
        }
        if (indTtd) {
          indTtd.textContent = `${ttdPengirim ? '✓' : '✕'} \${ttd_pengirim}`;
          indTtd.className = `px-1.5 py-0.5 rounded border border-[#171717] ${ttdPengirim ? 'bg-[#BDD9CF]' : 'bg-[#EF97B0]'}`;
        }
        if (badgeMain) {
          const allOk = nomorNaskah && ttdPengirim;
          badgeMain.className = `nb-badge ${allOk ? 'bg-[#BDD9CF]' : 'bg-[#EF97B0]'}`;
          badgeMain.innerHTML = allOk
            ? '<i data-lucide="shield-check" class="w-3 h-3"></i> SRIKANDI READY'
            : '<i data-lucide="shield-alert" class="w-3 h-3"></i> MAPPING TIDAK VALID';
          if (window.lucide) lucide.createIcons();
        }
      }

      function updateAllUI() { syncUI();
        // Master alert box visibility
        const hasAnyMaster = Boolean(state.masters.STAF || state.masters.KABIRO);
        const alertBox = document.getElementById('master-alert-box');
        if (alertBox && hasAnyMaster) {
          alertBox.classList.add('hidden');
        }

        // Settings modal master & DB badges
        const setStaf = document.getElementById('set-status-staf');
        const setKabiro = document.getElementById('set-status-kabiro');
        const setExcel = document.getElementById('set-status-excel');
        if (setStaf) {
          setStaf.textContent = state.masters.STAF ? state.masterNames.STAF || 'Dimuat' : 'Belum Dimuat';
          setStaf.className = `nb-badge ${state.masters.STAF ? 'bg-[#BDD9CF]' : 'bg-[#EF97B0]'}`;
        }
        if (setKabiro) {
          setKabiro.textContent = state.masters.KABIRO ? state.masterNames.KABIRO || 'Dimuat' : 'Belum Dimuat';
          setKabiro.className = `nb-badge ${state.masters.KABIRO ? 'bg-[#BDD9CF]' : 'bg-[#EF97B0]'}`;
        }
        if (setExcel) {
          setExcel.textContent = state.employeeDb.length?`${state.employeeDb.length} Pegawai`:`MOVA · ${directory.length} nama`;
          setExcel.className = `nb-badge ${state.employeeDb.length > 0 ? 'bg-[#BDD9CF]' : 'bg-[#F3F1EA]'}`;
        }

        // Signer short label
        const signerShort = document.getElementById('lbl-signer-short');
        if (signerShort) {
          signerShort.textContent =
            state.sptType === 'KABIRO' ? 'Asisten Ekonomi dan Pembangunan' : 'Kepala Biro Perekonomian';
        }

        // Dasar Hukum summary count & list
        const activeDasar = state.config.dasarHukum.filter((d) => d.active && d.text.trim());
        const lblDasarCount = document.getElementById('lbl-dasar-count');
        const listDasarPrev = document.getElementById('list-dasar-hukum-preview');
        if (lblDasarCount) {
          lblDasarCount.textContent = `${activeDasar.length} Aktif`;
        }
        if (listDasarPrev) {
          listDasarPrev.innerHTML = activeDasar.map((d) => `<li>${escapeHtml(d.text)}</li>`).join('');
        }

        // Selected assignees badge
        const badgeSel = document.getElementById('badge-selected-count');
        if (badgeSel) {
          badgeSel.textContent = `${state.selectedAssignees.length} Terpilih`;
        }

        // Preview toolbar indicators
        const prevType = document.getElementById('prev-ind-type');
        const prevPaper = document.getElementById('prev-ind-paper');
        const prevCount = document.getElementById('prev-ind-count');
        const prevMaster = document.getElementById('prev-ind-master');
        const prevDb = document.getElementById('prev-ind-db');

        if (prevType) {
          prevType.textContent = state.sptType === 'KABIRO' ? 'SPT KABIRO' : 'SPT STAF';
        }
        if (prevPaper) {
          prevPaper.textContent = state.paperSize === 'A4' ? 'A4 (210×297mm)' : 'F4 (210×330mm)';
        }
        if (prevCount) {
          prevCount.textContent = `${state.selectedAssignees.length} Pelaksana`;
        }
        if (prevMaster) {
          const activeMasterLoaded = Boolean(state.masters[state.sptType]);
          prevMaster.textContent = activeMasterLoaded
            ? `Master: ${state.masterNames[state.sptType] || 'Asli'}`
            : 'Master: Bawaan Darurat';
          prevMaster.className = `nb-badge ${activeMasterLoaded ? 'bg-[#BDD9CF]' : 'bg-[#F9BF45]'}`;
        }
        if (prevDb) {
          prevDb.textContent = state.employeeDb.length?`DB: ${state.employeeDb.length} Pegawai`:`MOVA · ${directory.length} nama`;
        }
      }

      // =========================================================================
      // 9. ASSIGNEE SELECTION & REORDERING
      // =========================================================================
      function toggleInternalEmployee(empId, shouldSelect) {
        if (shouldSelect) {
          // Prevent duplicate selection
          if (state.selectedAssignees.some((a) => a.dbId === empId)) return;
          const emp = participants().find((e) => e.id === empId);
          if (!emp) return;

          state.selectedAssignees.push({
            uid: generateUid(),
            source: 'internal',
            dbId: emp.id,fromMova:!!emp.fromMova,face:emp.face,bagian:emp.bagian,
            nama: emp.nama,
            pangkat: emp.golongan,
            nip: emp.nip,
            jabatan: emp.jabatan
          });
        } else {
          state.selectedAssignees = state.selectedAssignees.filter((a) => a.dbId !== empId);
        }

        renderEmployeeDbList();
        renderSelectedAssigneesList();
        updateAllUI();
        schedulePreviewRender();
      }

      function renderSelectedAssigneesList() {
        const container = document.getElementById('selected-assignees-list');
        if (state.selectedAssignees.length === 0) {
          container.innerHTML = `
            <div class="border-2 border-dashed border-[#171717] rounded-lg p-3 text-center text-xs text-neutral-600">
              Belum ada pelaksana dipilih. Pilih dari database pegawai atau tambahkan pegawai eksternal.
            </div>
          `;
          return;
        }

        container.innerHTML = state.selectedAssignees
          .map((person, idx) => {
            const isInternal = person.source === 'internal';
            return `
              <div class="assignee-card nb-card-sm p-2.5 bg-white flex items-start justify-between gap-2"
                   draggable="true" data-idx="${idx}">
                <div class="flex items-start gap-2 min-w-0 flex-1">
                  <div class="flex flex-col items-center gap-1 shrink-0">
                    <span class="font-mono text-xs font-bold bg-[#171717] text-white w-6 h-6 rounded flex items-center justify-center">
                      ${idx + 1}
                    </span>
                    <i data-lucide="grip-vertical" class="w-3.5 h-3.5 text-neutral-400 cursor-grab"></i>
                  </div>
                  <div class="min-w-0 flex-1 text-xs">
                    <div class="flex flex-wrap items-center gap-1.5">
                      <span class="font-extrabold truncate">${escapeHtml(person.nama)}</span>
                      <span class="nb-badge text-[9px] py-0 px-1.5 ${isInternal ? 'bg-[#BDD9CF]' : 'bg-[#EF97B0]'}">
                        ${isInternal ? 'INTERNAL' : 'EKSTERNAL'}
                      </span>
                    </div>
                    <div class="text-[11px] text-neutral-700 mt-0.5">${escapeHtml(person.bagian||person.jabatan)}</div>
                    <div class="font-mono text-[10px] text-neutral-600 mt-0.5">
                      ${person.fromMova?'MOVA · Nama terpilih':('Pangkat/Gol: '+escapeHtml(person.pangkat)+' | NIP: '+escapeHtml(person.nip))}
                    </div>
                  </div>
                </div>

                <!-- Card Controls: Move Up, Move Down, Edit, Delete -->
                <div class="flex flex-col sm:flex-row items-center gap-1 shrink-0">
                  <button type="button" data-action="up" data-idx="${idx}" ${idx === 0 ? 'disabled' : ''}
                    class="nb-btn bg-[#F3F1EA] p-1" title="Geser Atas">
                    <i data-lucide="arrow-up" class="w-3 h-3"></i>
                  </button>
                  <button type="button" data-action="down" data-idx="${idx}" ${
              idx === state.selectedAssignees.length - 1 ? 'disabled' : ''
            } class="nb-btn bg-[#F3F1EA] p-1" title="Geser Bawah">
                    <i data-lucide="arrow-down" class="w-3 h-3"></i>
                  </button>
                  <button type="button" data-action="edit" data-idx="${idx}" ${person.fromMova?'disabled title="Aktifkan data internal untuk koreksi"':''}
                    class="nb-btn bg-[#8FA9CC] p-1" title="Koreksi Identitas">
                    <i data-lucide="pencil" class="w-3 h-3"></i>
                  </button>
                  <button type="button" data-action="delete" data-idx="${idx}"
                    class="nb-btn bg-[#EF97B0] p-1" title="Hapus Pelaksana">
                    <i data-lucide="trash-2" class="w-3 h-3"></i>
                  </button>
                </div>
              </div>
            `;
          })
          .join('');

        if (window.lucide) lucide.createIcons();

        // Bind card action buttons
        container.querySelectorAll('button[data-action]').forEach((btn) => {
          btn.addEventListener('click', () => {
            const action = btn.getAttribute('data-action');
            const idx = Number(btn.getAttribute('data-idx'));
            if (action === 'up' && idx > 0) {
              const temp = state.selectedAssignees[idx - 1];
              state.selectedAssignees[idx - 1] = state.selectedAssignees[idx];
              state.selectedAssignees[idx] = temp;
              renderSelectedAssigneesList();
              schedulePreviewRender();
            } else if (action === 'down' && idx < state.selectedAssignees.length - 1) {
              const temp = state.selectedAssignees[idx + 1];
              state.selectedAssignees[idx + 1] = state.selectedAssignees[idx];
              state.selectedAssignees[idx] = temp;
              renderSelectedAssigneesList();
              schedulePreviewRender();
            } else if (action === 'edit') {
              openPersonModalForEdit(idx);
            } else if (action === 'delete') {
              state.selectedAssignees.splice(idx, 1);
              renderEmployeeDbList();
              renderSelectedAssigneesList();
              updateAllUI();
              schedulePreviewRender();
            }
          });
        });

        // Bind Drag & Drop reordering
        let dragSrcIdx = null;
        container.querySelectorAll('.assignee-card').forEach((card) => {
          card.addEventListener('dragstart', (e) => {
            dragSrcIdx = Number(card.getAttribute('data-idx'));
            e.dataTransfer.effectAllowed = 'move';
          });
          card.addEventListener('dragover', (e) => {
            e.preventDefault();
            card.classList.add('drag-over-item');
          });
          card.addEventListener('dragleave', () => {
            card.classList.remove('drag-over-item');
          });
          card.addEventListener('drop', (e) => {
            e.preventDefault();
            card.classList.remove('drag-over-item');
            const targetIdx = Number(card.getAttribute('data-idx'));
            if (dragSrcIdx !== null && dragSrcIdx !== targetIdx) {
              const [moved] = state.selectedAssignees.splice(dragSrcIdx, 1);
              state.selectedAssignees.splice(targetIdx, 0, moved);
              renderSelectedAssigneesList();
              schedulePreviewRender();
            }
          });
        });
      }

      // =========================================================================
      // 10. MODAL HANDLERS (PERSON MODAL & SETTINGS MODAL)
      // =========================================================================
      function openPersonModalForExternal() {
        document.getElementById('modal-person-title').textContent = 'Tambah Pegawai Eksternal';
        document.getElementById('person-edit-id').value = '';
        document.getElementById('person-edit-source').value = 'external';
        document.getElementById('person-nama').value = '';
        document.getElementById('person-pangkat').value = '-';
        document.getElementById('person-nip').value = '-';
        document.getElementById('person-jabatan').value = '';
        document.getElementById('modal-person').classList.remove('hidden');
      }

      function openPersonModalForEdit(idx) {
        const person = state.selectedAssignees[idx];
        if (!person) return;
        document.getElementById('modal-person-title').textContent =
          person.source === 'internal'
            ? 'Koreksi Identitas Pegawai (Khusus Dokumen Ini)'
            : 'Edit Pegawai Eksternal';
        document.getElementById('person-edit-id').value = person.uid;
        document.getElementById('person-edit-source').value = person.source;
        document.getElementById('person-nama').value = person.nama;
        document.getElementById('person-pangkat').value = person.pangkat;
        document.getElementById('person-nip').value = person.nip;
        document.getElementById('person-jabatan').value = person.jabatan;
        document.getElementById('modal-person').classList.remove('hidden');
      }

      function openSettingsModal() {
        // Populate Dasar Hukum list
        renderSettingsDasarList();

        // Populate Kabiro & Signers
        document.getElementById('cfg-kabiro-nama').value = state.config.kabiroProfile.nama;
        document.getElementById('cfg-kabiro-pangkat').value = state.config.kabiroProfile.pangkat;
        document.getElementById('cfg-kabiro-nip').value = state.config.kabiroProfile.nip;
        document.getElementById('cfg-kabiro-jabatan').value = state.config.kabiroProfile.jabatan;

        document.getElementById('cfg-signer-staf-header').value = state.config.signerStaf.headerLines.join('\n');
        document.getElementById('cfg-signer-staf-nama').value = state.config.signerStaf.nama;
        document.getElementById('cfg-signer-staf-pangkat').value = state.config.signerStaf.pangkat;
        document.getElementById('cfg-signer-staf-nip').value = state.config.signerStaf.nip;

        document.getElementById('cfg-signer-kabiro-header').value = state.config.signerKabiro.headerLines.join('\n');
        document.getElementById('cfg-signer-kabiro-nama').value = state.config.signerKabiro.nama;
        document.getElementById('cfg-signer-kabiro-pangkat').value = state.config.signerKabiro.pangkat;
        document.getElementById('cfg-signer-kabiro-nip').value = state.config.signerKabiro.nip;

        // Populate Fixed Tasks & Default Paper
        document.getElementById('cfg-fixed-tasks').value = state.config.fixedTasks.join('\n');
        document.getElementById('cfg-default-paper').value = state.config.defaultPaper;

        updateAllUI();
        document.getElementById('modal-settings').classList.remove('hidden');
      }

      function renderSettingsDasarList() {
        const container = document.getElementById('settings-dasar-list');
        container.innerHTML = state.config.dasarHukum
          .map(
            (item, idx) => `
            <div class="nb-card-sm p-2.5 bg-white space-y-2">
              <div class="flex items-center justify-between gap-2">
                <label class="flex items-center gap-2 cursor-pointer text-xs font-bold">
                  <input type="checkbox" data-dh-toggle="${idx}" ${item.active ? 'checked' : ''} class="w-4 h-4 accent-[#171717]" />
                  <span>Dasar Hukum #${idx + 1} (${item.active ? 'Aktif' : 'Nonaktif'})</span>
                </label>
                <div class="flex items-center gap-1">
                  <button type="button" data-dh-move="up" data-idx="${idx}" ${idx === 0 ? 'disabled' : ''} class="nb-btn bg-[#F3F1EA] p-1">
                    <i data-lucide="arrow-up" class="w-3 h-3"></i>
                  </button>
                  <button type="button" data-dh-move="down" data-idx="${idx}" ${
              idx === state.config.dasarHukum.length - 1 ? 'disabled' : ''
            } class="nb-btn bg-[#F3F1EA] p-1">
                    <i data-lucide="arrow-down" class="w-3 h-3"></i>
                  </button>
                  <button type="button" data-dh-del="${idx}" class="nb-btn bg-[#EF97B0] p-1">
                    <i data-lucide="trash-2" class="w-3 h-3"></i>
                  </button>
                </div>
              </div>
              <textarea data-dh-text="${idx}" rows="2" class="nb-input text-xs">${escapeHtml(item.text)}</textarea>
            </div>
          `
          )
          .join('');

        if (window.lucide) lucide.createIcons();

        container.querySelectorAll('input[data-dh-toggle]').forEach((chk) => {
          chk.addEventListener('change', (e) => {
            const idx = Number(e.target.getAttribute('data-dh-toggle'));
            state.config.dasarHukum[idx].active = e.target.checked;
            renderSettingsDasarList();
          });
        });

        container.querySelectorAll('textarea[data-dh-text]').forEach((ta) => {
          ta.addEventListener('input', (e) => {
            const idx = Number(e.target.getAttribute('data-dh-text'));
            state.config.dasarHukum[idx].text = e.target.value;
          });
        });

        container.querySelectorAll('button[data-dh-move]').forEach((btn) => {
          btn.addEventListener('click', () => {
            const dir = btn.getAttribute('data-dh-move');
            const idx = Number(btn.getAttribute('data-idx'));
            if (dir === 'up' && idx > 0) {
              const t = state.config.dasarHukum[idx - 1];
              state.config.dasarHukum[idx - 1] = state.config.dasarHukum[idx];
              state.config.dasarHukum[idx] = t;
              renderSettingsDasarList();
            } else if (dir === 'down' && idx < state.config.dasarHukum.length - 1) {
              const t = state.config.dasarHukum[idx + 1];
              state.config.dasarHukum[idx + 1] = state.config.dasarHukum[idx];
              state.config.dasarHukum[idx] = t;
              renderSettingsDasarList();
            }
          });
        });

        container.querySelectorAll('button[data-dh-del]').forEach((btn) => {
          btn.addEventListener('click', () => {
            const idx = Number(btn.getAttribute('data-dh-del'));
            state.config.dasarHukum.splice(idx, 1);
            renderSettingsDasarList();
          });
        });
      }

      // =========================================================================
      // 11. VALIDATION & DOWNLOAD DOCX WORKFLOW
      // =========================================================================
      async function validateAndDownloadDocx() {
        if(busy)return;
        if(state.selectedAssignees.some(a=>a.fromMova)){
          await checkOffice();
          if(state.selectedAssignees.some(a=>a.fromMova))return showToast(state.employeeDb.length?'Nama pilihan tidak cocok dengan master. Pilih ulang peserta tersebut.':'Untuk NIP dan jabatan, buka tautan internal LISA di tab baru pada browser yang sama. Kembali ke sini dan klik Unduh Word lagi.','warning');
        }
        const signer=state.sptType==='STAF'?state.config.signerStaf:state.config.signerKabiro;
        if(!signer.nama || !signer.nip || (state.sptType==='KABIRO'&&!state.config.kabiroProfile.nama))return showToast('Buka tautan internal LISA dari Biro agar profil pejabat dan data pegawai aktif otomatis.','warning');
        if(!state.masters[state.sptType]&&!confirm('Master asli belum dimuat. Unduh draf dengan template darurat FIX 04?'))return;
        const errors = [];

        if (state.selectedAssignees.length === 0) {
          errors.push('Minimal satu pelaksana tugas harus dipilih atau ditambahkan.');
        }
        if (state.selectedAssignees.some((a) => !a.nama || a.nama.trim() === '' || a.nama.trim() === '-')) {
          errors.push('Setiap pelaksana wajib memiliki Nama lengkap.');
        }
        if (!state.task.finalText || state.task.finalText.trim().length < 5) {
          errors.push('Uraian penugasan (Untuk nomor 1) wajib diisi.');
        }
        if (!state.sign.dateText || state.sign.dateText.trim() === '') {
          errors.push('Tanggal penetapan wajib diisi.');
        }

        if (errors.length > 0) {
          showToast(`Validasi Gagal: ${errors.join(' ')}`, 'error');
          return;
        }

        try {
          const blob = await buildSptDocx();

          // Re-verify SRIKANDI mapping tokens in generated DOCX
          if (!state.preview.srikandiValid.nomorNaskah || !state.preview.srikandiValid.ttdPengirim) {
            showToast(
              'Download dibatalkan: Parameter mapping SRIKANDI (${nomor_naskah} atau ${ttd_pengirim}) hilang atau berubah pada dokumen hasil!',
              'error'
            );
            return;
          }

          if (!state.masters[state.sptType]) {
            showToast(
              'Catatan: Anda mengunduh menggunakan Template Bawaan Darurat. Untuk kop resmi Pemprov Jateng, impor Draft Contoh SPT.docx di Pengaturan.',
              'warning'
            );
          }

          let rawName = (document.getElementById('inp-output-filename').value || '').trim();
          if (!rawName) {
            rawName = `${state.sptType === 'KABIRO' ? 'SPT_KABIRO' : 'SPT_STAF'}_Dokumen`;
          }
          if (!rawName.toLowerCase().endsWith('.docx')) {
            rawName += '.docx';
          }

          if(!await checkTrip())return;
          const url = URL.createObjectURL(blob);
          const a = document.createElement('a');
          a.href = url;
          a.download = rawName;
          document.body.appendChild(a);
          a.click();
          document.body.removeChild(a);
          setTimeout(() => URL.revokeObjectURL(url), 2000);

          showToast(`Dokumen "${rawName}" berhasil diunduh dan siap diunggah ke SRIKANDI.`, 'success');
        } catch (err) {
          console.error(err);
          showToast(`Gagal menghasilkan dokumen Word: ${err.message}`, 'error');
        }
      }

      // =========================================================================
      // 12. EVENT LISTENERS & INITIALIZATION
      // =========================================================================
      function bindAllEvents() {
        // Header Buttons
        document.getElementById('btn-reset-form').addEventListener('click', () => {
          state.selectedAssignees = state.sptType === 'KABIRO' ? [] : [];
          if (state.sptType === 'KABIRO') applyKabiroAssignee();
          state.undangan.enabled = false;
          state.undangan.instansi = '';
          state.undangan.nomor = '';
          state.undangan.tanggal = '';
          state.undangan.perihal = '';
          state.undangan.finalText = '';
          document.getElementById('chk-use-undangan').checked = false;
          document.getElementById('box-undangan-fields').classList.add('hidden');
          document.getElementById('inp-und-instansi').value = '';
          document.getElementById('inp-und-nomor').value = '';
          document.getElementById('inp-und-tanggal').value = '';
          document.getElementById('inp-und-perihal').value = '';
          document.getElementById('txt-undangan-result').value = '';

          state.task.name = '';
          state.task.venue = '';
          state.task.city = '';
          state.task.dateStart = '';
          state.task.dateEnd = '';
          state.task.finalText = '';
          document.getElementById('inp-task-name').value = '';
          document.getElementById('inp-task-venue').value = '';
          document.getElementById('inp-task-city').value = '';
          document.getElementById('inp-task-date-start').value = '';
          document.getElementById('inp-task-date-end').value = '';
          document.getElementById('txt-task-final').value = '';

          state.filenameManuallyEdited = false;
          const jakartaToday = getJakartaTodayParts();
          state.sign.place = 'Semarang';
          state.sign.dateText = jakartaToday.formatted;
          document.getElementById('inp-sign-place').value = 'Semarang';
          document.getElementById('inp-sign-date-picker').value = jakartaToday.ymd;
          document.getElementById('inp-sign-date-text').value = jakartaToday.formatted;
          updateAutoFilename();
          renderEmployeeDbList();
          renderSelectedAssigneesList();
          updateAllUI();
          schedulePreviewRender(true);
          showToast('Isian form SPT telah direset.', 'info');
        });

        document.getElementById('btn-open-settings').addEventListener('click', openSettingsModal);
        document.getElementById('btn-edit-dasar-shortcut').addEventListener('click', () => {
          openSettingsModal();
          document.querySelector('[data-stab="tab-dasar"]').click();
        });
        document.getElementById('btn-refresh-preview').addEventListener('click', () => schedulePreviewRender(true));
        document.getElementById('btn-download-word').addEventListener('click', validateAndDownloadDocx);

        // Quick Master Uploads & Emergency Fallback
        document.getElementById('quick-upload-staf').addEventListener('change', (e) => {
          handleMasterDocxUpload(e.target.files[0], 'STAF');
          e.target.value = '';
        });
        document.getElementById('quick-upload-kabiro').addEventListener('change', (e) => {
          handleMasterDocxUpload(e.target.files[0], 'KABIRO');
          e.target.value = '';
        });
        document.getElementById('btn-load-builtin-fallback').addEventListener('click', () => {
          document.getElementById('master-alert-box').classList.add('hidden');
          schedulePreviewRender(true);
          showToast('Menggunakan struktur template bawaan. Impor master DOCX asli kapan saja di Pengaturan.', 'info');
        });

        // Step 1: SPT Type & Paper Size
        document.getElementById('btn-type-staf').addEventListener('click', () => setSptType('STAF'));
        document.getElementById('btn-type-kabiro').addEventListener('click', () => setSptType('KABIRO'));
        document.getElementById('btn-paper-f4').addEventListener('click', () => setPaperSize('F4'));
        document.getElementById('btn-paper-a4').addEventListener('click', () => setPaperSize('A4'));

        // Step 2: Dasar Hukum Collapse & Dasar Surat Undangan
        document.getElementById('btn-toggle-dasar-hukum').addEventListener('click', () => {
          document.getElementById('panel-dasar-hukum-summary').classList.toggle('hidden');
        });

        document.getElementById('chk-use-undangan').addEventListener('change', (e) => {
          state.undangan.enabled = e.target.checked;
          const box = document.getElementById('box-undangan-fields');
          if (e.target.checked) {
            box.classList.remove('hidden');
            if (state.undangan.mode === 'auto') composeUndanganSentence();
          } else {
            box.classList.add('hidden');
          }
          schedulePreviewRender();
        });

        document.getElementById('btn-undangan-auto').addEventListener('click', () => {
          state.undangan.mode = 'auto';
          document.getElementById('btn-undangan-auto').className = 'nb-btn bg-[#F9BF45] px-2 py-0.5 text-[11px] nb-btn-active';
          document.getElementById('btn-undangan-manual').className = 'nb-btn bg-[#F3F1EA] px-2 py-0.5 text-[11px]';
          document.getElementById('undangan-auto-inputs').classList.remove('hidden');
          composeUndanganSentence();
          schedulePreviewRender();
        });

        document.getElementById('btn-undangan-manual').addEventListener('click', () => {
          state.undangan.mode = 'manual';
          document.getElementById('btn-undangan-manual').className = 'nb-btn bg-[#F9BF45] px-2 py-0.5 text-[11px] nb-btn-active';
          document.getElementById('btn-undangan-auto').className = 'nb-btn bg-[#F3F1EA] px-2 py-0.5 text-[11px]';
          document.getElementById('undangan-auto-inputs').classList.add('hidden');
        });

        ['inp-und-instansi', 'inp-und-nomor', 'inp-und-tanggal', 'inp-und-perihal'].forEach((id) => {
          document.getElementById(id).addEventListener('input', () => {
            state.undangan.instansi = document.getElementById('inp-und-instansi').value;
            state.undangan.nomor = document.getElementById('inp-und-nomor').value;
            state.undangan.tanggal = document.getElementById('inp-und-tanggal').value;
            state.undangan.perihal = document.getElementById('inp-und-perihal').value;
            composeUndanganSentence();
            schedulePreviewRender();
          });
        });

        document.getElementById('txt-undangan-result').addEventListener('input', (e) => {
          state.undangan.finalText = e.target.value;
          schedulePreviewRender();
        });

        // Step 3: Employee DB & External Assignee
        document.getElementById('inp-upload-excel').addEventListener('change', (e) => {
          handleExcelUpload(e.target.files[0]);
          e.target.value = '';
        });

        document.getElementById('inp-search-pegawai').addEventListener('input', renderEmployeeDbList);
        document.getElementById('btn-open-external-modal').addEventListener('click', openPersonModalForExternal);

        // Step 4: Uraian Penugasan
        document.getElementById('btn-task-auto').addEventListener('click', () => {
          state.task.mode = 'auto';
          document.getElementById('btn-task-auto').className = 'nb-btn bg-[#F9BF45] px-2.5 py-0.5 text-[11px] nb-btn-active';
          document.getElementById('btn-task-manual').className = 'nb-btn bg-[#F3F1EA] px-2.5 py-0.5 text-[11px]';
          document.getElementById('task-auto-fields').classList.remove('hidden');
          composeTaskSentence();
          schedulePreviewRender();
        });

        document.getElementById('btn-task-manual').addEventListener('click', () => {
          state.task.mode = 'manual';
          document.getElementById('btn-task-manual').className = 'nb-btn bg-[#F9BF45] px-2.5 py-0.5 text-[11px] nb-btn-active';
          document.getElementById('btn-task-auto').className = 'nb-btn bg-[#F3F1EA] px-2.5 py-0.5 text-[11px]';
          document.getElementById('task-auto-fields').classList.add('hidden');
        });

        document.getElementById('sel-task-type').addEventListener('change', (e) => {
          state.task.type = e.target.value;
          document.getElementById('inp-task-type-custom').classList.toggle('hidden', e.target.value !== 'CUSTOM');
          composeTaskSentence();
          schedulePreviewRender();
        });

        document.getElementById('sel-task-purpose').addEventListener('change', (e) => {
          state.task.purpose = e.target.value;
          document.getElementById('inp-task-purpose-custom').classList.toggle('hidden', e.target.value !== 'CUSTOM');
          composeTaskSentence();
          schedulePreviewRender();
        });

        [
          ['inp-task-type-custom', 'typeCustom'],
          ['inp-task-purpose-custom', 'purposeCustom'],
          ['inp-task-name', 'name'],
          ['inp-task-venue', 'venue'],
          ['inp-task-city', 'city'],
          ['inp-task-date-start', 'dateStart'],
          ['inp-task-date-end', 'dateEnd']
        ].forEach(([elId, key]) => {
          document.getElementById(elId).addEventListener('input', (e) => {
            state.task[key] = e.target.value;
            composeTaskSentence();
            schedulePreviewRender();
          });
        });

        document.getElementById('txt-task-final').addEventListener('input', (e) => {
          state.task.finalText = e.target.value;
          schedulePreviewRender();
        });

        // Step 5: Sign Place, Sign Date, Output Filename
        const signPlaceInput = document.getElementById('inp-sign-place');
        signPlaceInput.addEventListener('input', (e) => {
          const val = e.target.value;
          state.sign.place = val.trim() === '' ? 'Semarang' : val;
          schedulePreviewRender();
        });
        signPlaceInput.addEventListener('blur', (e) => {
          if (e.target.value.trim() === '') {
            e.target.value = 'Semarang';
            state.sign.place = 'Semarang';
            schedulePreviewRender();
          }
        });

        document.getElementById('inp-sign-date-picker').addEventListener('change', (e) => {
          if (e.target.value) {
            const parts = e.target.value.split('-').map(Number);
            const dt = new Date(parts[0], parts[1] - 1, parts[2]);
            const formatted = formatIndonesianDate(dt);
            state.sign.dateText = formatted;
            document.getElementById('inp-sign-date-text').value = formatted;
            updateAutoFilename();
            schedulePreviewRender(true);
          }
        });

        document.getElementById('inp-sign-date-text').addEventListener('input', (e) => {
          state.sign.dateText = e.target.value;
          updateAutoFilename();
          schedulePreviewRender();
        });

        document.getElementById('inp-output-filename').addEventListener('input', (e) => {
          state.customFilename = e.target.value;
          state.filenameManuallyEdited = true;
        });

        // Preview Zoom & Fullscreen
        document.getElementById('btn-zoom-in').addEventListener('click', () => {
          state.preview.zoom = Math.min(1.5, Number((state.preview.zoom + 0.1).toFixed(2)));
          applyPreviewZoom();
        });
        document.getElementById('btn-zoom-out').addEventListener('click', () => {
          state.preview.zoom = Math.max(0.7, Number((state.preview.zoom - 0.1).toFixed(2)));
          applyPreviewZoom();
        });
        document.getElementById('btn-fit-width').addEventListener('click', fitPreviewToWidth);
        document.getElementById('btn-fullscreen').addEventListener('click', () => {
          const wrapper = document.getElementById('preview-wrapper');
          state.preview.isFullscreen = !state.preview.isFullscreen;
          wrapper.classList.toggle('preview-fullscreen', state.preview.isFullscreen);
        });

        // Person Modal Events
        document.getElementById('btn-close-person-modal').addEventListener('click', () => {
          document.getElementById('modal-person').classList.add('hidden');
        });
        document.getElementById('btn-cancel-person-modal').addEventListener('click', () => {
          document.getElementById('modal-person').classList.add('hidden');
        });
        document.querySelectorAll('[data-strip]').forEach((btn) => {
          btn.addEventListener('click', () => {
            const targetId = btn.getAttribute('data-strip');
            document.getElementById(targetId).value = '-';
          });
        });

        document.getElementById('form-person').addEventListener('submit', (e) => {
          e.preventDefault();
          const editUid = document.getElementById('person-edit-id').value;
          const nama = document.getElementById('person-nama').value.trim();
          const pangkat = document.getElementById('person-pangkat').value.trim() || '-';
          const nip = document.getElementById('person-nip').value.trim() || '-';
          const jabatan = document.getElementById('person-jabatan').value.trim();

          if (!nama || !jabatan) {
            showToast('Nama lengkap dan Jabatan wajib diisi.', 'error');
            return;
          }

          if (editUid) {
            const target = state.selectedAssignees.find((a) => a.uid === editUid);
            if (target) {
              target.nama = nama;
              target.pangkat = pangkat;
              target.nip = nip;
              target.jabatan = jabatan;
            }
          } else {
            state.selectedAssignees.push({
              uid: generateUid(),
              source: 'external',
              nama,
              pangkat,
              nip,
              jabatan
            });
          }

          document.getElementById('modal-person').classList.add('hidden');
          renderSelectedAssigneesList();
          updateAllUI();
          schedulePreviewRender(true);
        });

        // Settings Modal Events
        document.getElementById('btn-close-settings').addEventListener('click', () => {
          document.getElementById('modal-settings').classList.add('hidden');
        });
        document.getElementById('btn-cancel-settings').addEventListener('click', () => {
          document.getElementById('modal-settings').classList.add('hidden');
        });

        document.querySelectorAll('.stab-btn').forEach((tabBtn) => {
          tabBtn.addEventListener('click', () => {
            const targetTab = tabBtn.getAttribute('data-stab');
            document.querySelectorAll('.stab-btn').forEach((b) => {
              b.className = 'stab-btn nb-btn bg-white px-2.5 py-1 text-xs';
            });
            tabBtn.className = 'stab-btn nb-btn bg-[#F9BF45] px-2.5 py-1 text-xs nb-btn-active';

            document.querySelectorAll('.stab-content').forEach((c) => c.classList.add('hidden'));
            document.getElementById(targetTab).classList.remove('hidden');
          });
        });

        document.getElementById('set-upload-staf').addEventListener('change', (e) => {
          handleMasterDocxUpload(e.target.files[0], 'STAF');
          e.target.value = '';
        });
        document.getElementById('set-upload-kabiro').addEventListener('change', (e) => {
          handleMasterDocxUpload(e.target.files[0], 'KABIRO');
          e.target.value = '';
        });
        document.getElementById('set-upload-excel').addEventListener('change', (e) => {
          handleExcelUpload(e.target.files[0]);
          e.target.value = '';
        });
        document.getElementById('btn-clear-excel-db').addEventListener('click', async () => {
          if(!confirm('Hapus database pegawai dari browser ini? Master Word tetap disimpan.'))return;
          state.employeeDb = [];getNames();
          state.hasNipPrecisionWarning = false;
          renderEmployeeDbList();
          updateAllUI();
          if(await remember({employees:null}))showToast('Database pegawai telah dikosongkan.', 'info');
        });

        document.getElementById('btn-add-dasar-item').addEventListener('click', () => {
          state.config.dasarHukum.push({
            id: generateUid(),
            active: true,
            text: ''
          });
          renderSettingsDasarList();
        });

        document.getElementById('btn-reset-dasar-default').addEventListener('click', () => {
          state.config.dasarHukum = JSON.parse(JSON.stringify(DEFAULT_DASAR_HUKUM));
          renderSettingsDasarList();
          showToast('Dasar hukum dikembalikan ke konfigurasi default master.', 'info');
        });

        document.getElementById('btn-save-settings').addEventListener('click', async () => {
          state.config.kabiroProfile = {
            nama: document.getElementById('cfg-kabiro-nama').value.trim(),
            pangkat: document.getElementById('cfg-kabiro-pangkat').value.trim(),
            nip: document.getElementById('cfg-kabiro-nip').value.trim(),
            jabatan: document.getElementById('cfg-kabiro-jabatan').value.trim()
          };

          state.config.signerStaf = {
            headerLines: document
              .getElementById('cfg-signer-staf-header')
              .value.split('\n')
              .map((l) => l.trim())
              .filter(Boolean),
            nama: document.getElementById('cfg-signer-staf-nama').value.trim(),
            pangkat: document.getElementById('cfg-signer-staf-pangkat').value.trim(),
            nip: document.getElementById('cfg-signer-staf-nip').value.trim()
          };

          state.config.signerKabiro = {
            headerLines: document
              .getElementById('cfg-signer-kabiro-header')
              .value.split('\n')
              .map((l) => l.trim())
              .filter(Boolean),
            nama: document.getElementById('cfg-signer-kabiro-nama').value.trim(),
            pangkat: document.getElementById('cfg-signer-kabiro-pangkat').value.trim(),
            nip: document.getElementById('cfg-signer-kabiro-nip').value.trim()
          };

          state.config.fixedTasks = document
            .getElementById('cfg-fixed-tasks')
            .value.split('\n')
            .map((l) => l.trim())
            .filter(Boolean);

          state.config.defaultPaper = document.getElementById('cfg-default-paper').value;

          if (state.sptType === 'KABIRO') {
            applyKabiroAssignee();
            renderSelectedAssigneesList();
          }

          state.paperSize=state.config.defaultPaper;
          const saved=await remember({config:state.config});
          updateAllUI();
          schedulePreviewRender(true);
          document.getElementById('modal-settings').classList.add('hidden');
          if(saved)showToast('Konfigurasi dan profil pejabat tersimpan di browser ini.', 'success');
        });

        document.getElementById('btn-reset-all-config').addEventListener('click', async () => {
          if(!confirm('Kembalikan pengaturan ke bawaan? Master dan database tetap ada.'))return;
          try{localStorage.removeItem(STORAGE_KEY_CONFIG)}catch{}
          state.config = JSON.parse(JSON.stringify(DEFAULT_CONFIG));
          state.paperSize = state.config.defaultPaper;
          if (state.sptType === 'KABIRO') {
            applyKabiroAssignee();
            renderSelectedAssigneesList();
          }
          openSettingsModal();
          updateAllUI();
          schedulePreviewRender(true);
          if(await remember({config:state.config}))showToast('Konfigurasi kembali ke pengaturan awal.', 'info');
        });
      }

      const el=id=>document.getElementById(id),pages=[...document.querySelectorAll('.page')],names=['Dasar','Pegawai','Tugas','Tanggal'],colors=['#ff9f92','#ffdf79','#aaaaff','#7ce0cf'];
let current=0,busy=false,revision=0,autoFit=true;
const eyes='<g class="blink" fill="white"><ellipse cx="135" cy="75" rx="6" ry="9"/><ellipse cx="155" cy="75" rx="6" ry="9"/></g>';
const avatarKey=p=>[...String(p.nama||'').split(',')[0].trim().toLowerCase().replace(/\s+/g,' ')].reduce((h,c)=>(Math.imul(h,31)+c.charCodeAt(0))>>>0,0);
const avatarChoices=new Map(),labels={L:'Mas',P:'Mbak',LS:'Bapak',PS:'Ibu',I:'Anonim'};
function classify(p,today=getJakartaTodayParts().ymd){
 const n=String(p.nip||'').replace(/^\s*NIP\.?/i,'').replace(/[ .-]/g,'');
 if(/^\d{14}[12]\d{3}$/.test(n)){
 const dob=n.slice(0,4)+'-'+n.slice(4,6)+'-'+n.slice(6,8);
 const d=new Date(dob+'T00:00:00Z');
 if(!isNaN(d)&&d.toISOString().startsWith(dob)&&dob<=today&&+n.slice(0,4)>1900){
 const age=+today.slice(0,4)-Number(n.slice(0,4))-(today.slice(5)<dob.slice(5)?1:0);
 return (n[14]==='1'?'L':'P')+(age>=40?'S':'')
 }}
 if(p.source!=='internal')return 'I';
 const db=state.employeeDb.find(e=>e.id===p.dbId)||p;
 const k=({4132188049:'L',3624372067:'L',565150665:'P',3385502564:'L'})[avatarKey(db)];
 if(k)return k;
 const jk=String(db.jk||'').trim().toLowerCase();
 return ['p','perempuan','wanita','2'].includes(jk)?'P':['l','laki-laki','laki laki','pria','1'].includes(jk)?'L':'I'
}
function iconKey(p){return 'lisa12.'+p.source+'.'+avatarKey(p)+'.'+classify(p)}
function avatarFor(p){
 if(p.fromMova)return p.face;
 const id=iconKey(p);let v=avatarChoices.get(id);
 if(!v)try{v=localStorage.getItem(id)}catch{}
 return Object.hasOwn(labels,v)?v:classify(p)
}
function artFace(p){
 const k=avatarFor(p);
 if(k==='I')return '<rect x="-26" y="-26" width="52" height="52" rx="10" fill="#d9dfe8" stroke="none"/><path d="M-21 26Q-21 10-6 8V5C-16-2-14-20 0-20S16-2 6 5V8Q21 10 21 26Z" stroke="none" fill="#68738a"/>';
 const old=k.endsWith('S'),woman=k[0]==='P',v=avatarKey(p)%3;
 const bg=({L:['#ffca27','#ff9d4d','#ffcf44'],LS:['#67bcef','#329df3','#7fafff'],P:['#ff88a4','#ffac9c','#f794bf'],PS:['#92b280','#ffbf97','#86c9af']})[k][v];
 const fabric=(old?['#753454','#694881','#8b444c']:['#056a73','#117773','#244481'])[v];
 const tilt=([-6,5,-3])[v],flip=v===1?-1:1;
 const hair=old?'#fffdf4':'#262127';
 return `<svg x="-26" y="-26" width="52" height="52" viewBox="0 0 100 100">
 <rect width="100" height="100" rx="18" fill="${bg}" stroke="none"/>
 <g transform="translate(${flip===-1?100:0} 0) scale(${flip} 1)" stroke="#231c26" stroke-width="2.8" stroke-linejoin="round" stroke-linecap="round">
 ${woman?`<path fill="${fabric}" d="M4 100Q12 72 14 47C15 12 42 0 61 7Q83 12 86 50L96 100Z"/>`:''}
 <path fill="#c09549" d="M14 105Q17 86 39 82L62 80Q83 81 94 104Z"/>
 <path fill="#ffccad" d="M41 62L40 82 58 95 64 81 62 60Z"/>
 <path fill="#d5ae68" d="M29 85L41 79 58 94 43 99ZM58 94L64 79 73 84 70 99Z"/>
 <path d="M58 95v9M24 91l8-4m46 1 6 4" fill="none"/>
 <g transform="rotate(${tilt} 52 44)">
 ${woman?`<path fill="${fabric}" d="M23 55C18 32 31 7 55 7Q84 8 86 49Q85 79 61 88L27 76Z" stroke="none"/><path d="M24 62Q32 81 66 83L60 91 29 80" fill="${fabric}"/>`:''}
 <path fill="#ffd4bd" d="${woman?'M33 45Q38 19 64 18Q81 23 85 48C91 82 33 89 33 45Z':'M24 42C24 7 75 5 81 37Q83 47 86 51C91 72 51 87 31 65C17 68 13 49 24 49Z'}"/>
 ${woman?'':`<path fill="${hair}" d="M24 49C10 45 10 21 29 20Q42 -1 65 9Q82 13 80 32Q68 31 63 20Q60 30 39 34Q41 46 32 54Q30 49 24 49Z"/><path d="M26 55q4 0 4 4" fill="none" stroke-width="1.6"/>`}
 <g fill="#ff9e9e" opacity=".82" stroke="none"><circle cx="45" cy="55" r="9"/><ellipse cx="79" cy="49" rx="5.6" ry="7"/></g>
 <g fill="#241c25" stroke="none"><ellipse cx="51" cy="44" rx="3.2" ry="4.6"/><ellipse cx="74" cy="40" rx="3" ry="4.4"/></g>
 <path fill="none" stroke-width="2.4" d="M64 46q-6 6 2 6M56 59q7 5 14-2"/>
 ${old?'<path fill="none" stroke-width="2" d="M45 36q3-4 8-3m16-2 6-1"/>':'<g fill="none"><circle cx="50" cy="44" r="11"/><circle cx="75" cy="40" r="10"/><path d="M61 42l4-1M39 44l-7-1"/></g>'}
 </g></g></svg>`
}
function paintAvatars(){
 document.querySelectorAll('.assignee-card').forEach((item,i)=>{
 const p=state.selectedAssignees[i];if(!p)return;
 let btn=item.querySelector('.pickFace');
 if(!btn){
 btn=document.createElement('button');btn.type='button';btn.className='pickFace';
 item.firstElementChild.children[0].after(btn);
 btn.onclick=()=>{
 const dialog=document.createElement('dialog');dialog.className='pickDialog';
 dialog.innerHTML='<strong>Pilih avatar</strong><p>Hanya untuk tampilan di perangkat ini.</p>';
 for(const k of ['',...Object.keys(labels)]){
 const b=document.createElement('button');b.textContent=k?labels[k]:'Otomatis ('+labels[classify(p)]+')';
 b.onclick=()=>{const key=iconKey(p);avatarChoices.set(key,k);try{k?localStorage.setItem(key,k):localStorage.removeItem(key)}catch{}dialog.close();paintAvatars()};
 dialog.append(b)
 }
 const cancel=document.createElement('button');cancel.textContent='Batal';cancel.onclick=()=>dialog.close();dialog.append(cancel);
 dialog.onclose=()=>dialog.remove();document.body.append(dialog);dialog.showModal()
 }
 }
 btn.dataset.icon=avatarFor(p);btn.title=labels[avatarFor(p)]+' • Ganti avatar';btn.setAttribute('aria-label',btn.title);
 btn.innerHTML='<svg class="face" viewBox="-26 -26 52 52">'+artFace(p)+'</svg>'
 });
 if(current===1)el('art').innerHTML=illustration(1)
}
const card=n=>`<g transform="translate(${n?151:22} 93) rotate(${n?3:-6} 60 30)"><rect width="117" height="65" rx="8" fill="#fffefa"/><g transform="translate(32 33) scale(.88)">${state.selectedAssignees[n]?artFace(state.selectedAssignees[n]):state.selectedAssignees.length?'<circle r="26" fill="#e2e7f1" stroke="none"/><path d="M-9 0H9M0-9V9"/>':artFace({nama:"",source:"external"})}</g><path d="M64 24h39m-39 10h30m-30 10h34" stroke="#3456b7" stroke-width="4"/></g>`;
const art=[
`<rect x="59" y="63" width="172" height="94" rx="10" fill="#223f99"/><path d="M60 65l73-49q11-7 22 0l75 49" fill="#172a62"/><g class="rise"><rect x="84" y="30" width="122" height="104" rx="8" fill="#fffaf0"/><path d="M104 47h40m-40 11h77" stroke-width="5" stroke="#799ce9"/><rect x="112" y="62" width="66" height="26" rx="12" fill="#142555"/>${eyes}</g><path d="M60 65l85 53 85-53v80q0 12-12 12H72q-12 0-12-12Z" fill="#668bf5"/><path d="M62 152l83-54 83 54" fill="#96c2ff"/><circle cx="145" cy="113" r="15" fill="#ffe27e"/>`,
`<path d="M77 112L95 52H193L215 112Z" fill="#233da1"/><path d="M190 52l-11 58h40l-17-49z" fill="#081945"/><path d="M110 104l18-49q3-10-4-18a22 17 0 1 1 43 0q-9 11-5 18l18 49" stroke-width="10" fill="none"/><path d="M110 104l18-49q3-10-4-18a22 17 0 1 1 43 0q-9 11-5 18l18 49" stroke-width="4" stroke="#fffdf6" fill="none"/>${eyes}__CARDS__`,
`<path d="M35 144l22-96 58-15 61 20 58-19 19 96-69 28-70-28Z" fill="#fff9e7"/><path d="M114 39v86l66 25-5-92Z" fill="#b2dfc7" stroke="none"/><path d="M53 116l60-43 66 41 57-50" stroke="#efa044" stroke-width="9" fill="none"/><path d="M146 123C62 42 127 14 145 14c44 0 65 42 1 109" fill="#254dab"/><g transform="translate(0 -20)">${eyes}</g>`,
`<rect x="75" y="31" width="147" height="125" rx="13" fill="#1f469c"/><rect x="67" y="26" width="148" height="122" rx="12" fill="#fff9ed"/><path d="M68 61V38q0-12 12-12h123q12 0 12 12v23z" fill="#ff9679"/><path d="M99 14v25m84-25v25" stroke-width="9"/><text x="141" y="127" text-anchor="middle" fill="#111e48" font-size="70" stroke="none" font-weight="800">${new Date().getDate()}</text>`];
function illustration(i){return `<svg viewBox="0 0 290 174" fill="#11224b" stroke="#0c1d49" stroke-width="3.4" stroke-linecap="round" stroke-linejoin="round"><path class="star" d="M230 12q1 18 16 20-15 1-16 20-3-18-18-20 15-3 18-20" fill="#ffb017" stroke="none"/><path d="M33 39l14 12m5-28 6 14M252 80l13-8m-6 21 15-3" stroke-width="6"/>${i===1?art[i].replace("__CARDS__",()=>card(1)+card(0)):art[i]}</svg>`}
function syncUI(){
 renderOverview();
 el('summary').textContent=[state.config.dasarHukum.filter(x=>x.active).length+' dasar hukum'+(state.undangan.enabled?' + undangan':''),state.selectedAssignees.length+' orang dipilih',state.task.city||'Uraian dan waktu',state.sign.dateText||'Penetapan'][current];
 el('pack').classList.toggle('loaded',!!state.masters[state.sptType]);el('status').textContent=busy?'Memuat…':state.masters[state.sptType]?(state.employeeDb.length?'Master • '+state.employeeDb.length+' pegawai':directory.length?'MOVA • '+directory.length+' nama':'Master Word siap'):'Master belum siap';
 for(const size of ['A4','F4'])el('btn-paper-'+size.toLowerCase()).classList.toggle('nb-btn-active',size===state.paperSize);
 el('stack').classList.toggle('staff',current===1);
}
function go(i){
 el("section-internal-db").classList.remove("show-db");current=i;el('stack').style.setProperty('--paper',colors[i]);
 pages.forEach((page,j)=>{page.hidden=i!==j;el('tabs').children[j].setAttribute('aria-pressed',i===j)});
 el('title').textContent=names[i];el('art').innerHTML=illustration(i);
 el('forms').scrollTop=0;el('prev').innerHTML=i?'← &nbsp;'+names[i-1]:'⚙ &nbsp;Pengaturan';
 el('next').innerHTML=i<3?'Lanjut ke '+names[i+1].toLowerCase()+' &nbsp; →':'Tinjau surat &nbsp; →';
 if(!matchMedia('(prefers-reduced-motion: reduce)').matches){
 el('cover').animate([{transform:'translateY(11px) scale(.991)'},{transform:'translateY(-2px)'},{transform:'none'}],{duration:340,easing:'ease-out'});
 el('art').animate([{opacity:.2,translate:'18px 8px'},{opacity:1,translate:'0 0'}],{duration:360});
 }
 syncUI()
}
function fitSheet(){pendingFocus=true;renderOverview()}
const storageName='LISA-settings-'+(location.protocol==='file:'?location.pathname:new URL('.',location.href).pathname);
function storageStatus(message,fail=false){
 const n=el('saveState'); n.textContent=message;n.style.color=fail?'#a42a32':'#164b40';
}
function storageOp(mode,values){
 return new Promise((resolve,reject)=>{
  const req=indexedDB.open(storageName,1);
  req.onupgradeneeded=()=>req.result.createObjectStore('settings');
  req.onerror=()=>reject(req.error);
  req.onsuccess=()=>{
   const db=req.result;
   try{
    const tx=db.transaction('settings',mode==='get'?'readonly':'readwrite');
    const s=tx.objectStore('settings'),out={};
    tx.oncomplete=()=>resolve(out);
    tx.onabort=()=>reject(tx.error);
    if(mode==='get'){
     for(const key of ['config','STAF','KABIRO','employees','profiles','saved','officeKey']){
      const r=s.get(key);r.onsuccess=()=>out[key]=r.result
     }
    }else if(mode==='clear')s.clear();
    else for(const [key,v] of Object.entries(values))v==null?s.delete(key):s.put(v,key);
   }catch(err){reject(err)}finally{db.close()}
  }
 })
}
function masterRecord(t){return {data:state.masters[t],name:state.masterNames[t],tokens:checks[t]}}
function employeeRecord(){return {rows:state.employeeDb,warning:state.hasNipPrecisionWarning}}
function stamp(ts){storageStatus('Tersimpan di browser ini · '+new Date(ts).toLocaleString('id-ID'))}
let saving=Promise.resolve(),officeKey=null;
function remember(values){
 const record=structuredClone({...values,saved:Date.now()});
 storageStatus('Menyimpan…');
 saving=saving.then(async()=>{
  try{await storageOp('put',record);stamp(record.saved);return true}
  catch(e){storageStatus('Belum tersimpan. Periksa izin dan ruang penyimpanan browser.',true);showToast('Penyimpanan lokal gagal. Data hanya tersedia selama halaman ini terbuka.','error');return false}
 });
 return saving
}
async function hydrate(){
 document.body.inert=true;
 try{
  const v=await storageOp('get');officeKey=v.officeKey||null;
  if(v.profiles)Object.assign(DEFAULT_CONFIG,v.profiles);
  if(v.config)state.config=v.config;
  else if(v.profiles)Object.assign(state.config,structuredClone(v.profiles));
  state.paperSize=state.config.defaultPaper||'F4';
  for(const t of ['STAF','KABIRO'])if(v[t]?.data){
   state.masters[t]=v[t].data;state.masterNames[t]=v[t].name;checks[t]=v[t].tokens
  }
  if(v.employees){state.employeeDb=v.employees.rows;state.hasNipPrecisionWarning=v.employees.warning}
  if(v.saved)stamp(v.saved);else storageStatus('Belum ada data tersimpan.');
  renderEmployeeDbList();updateAllUI()
 }catch(err){storageStatus('Penyimpanan lokal tidak tersedia.',true);showToast('Pengaturan lokal tidak dapat dibaca. Periksa izin browser.','warning')}
 finally{document.body.inert=false;document.body.dataset.ready='yes'}
}
async function forgetLocal(){
 if(!confirm('Hapus akses internal, master lokal, data pegawai, profil, pilihan avatar dan pengaturan LISA dari browser ini? Halaman akan dimuat ulang dan isian surat saat ini akan hilang. File asli tetap ada.'))return;
 document.body.inert=true;
 try{
  await saving;await storageOp('clear');
  try{localStorage.removeItem(STORAGE_KEY_CONFIG);for(const key of Object.keys(localStorage))if(key.startsWith('lisa12.')||key.startsWith('lisa.icon.'))localStorage.removeItem(key)}catch{}
  location.reload()
 }catch{document.body.inert=false;showToast('Gagal menghapus data browser.','error')}
}

let autoNotice='';
let directory=[],loadingNames=false,namesError='';
function participants(){return state.employeeDb.length?state.employeeDb:directory}
function completeSelections(){
 if(!state.employeeDb.length)return;
 const norm=s=>s.trim().replace(/\s+/g,' ').toLowerCase();
 for(const p of state.selectedAssignees){
  if(p.dbId==='kabiro-default'&&p.nama==='-'&&state.config.kabiroProfile.nama){
   const q=state.config.kabiroProfile;
   Object.assign(p,{nama:q.nama,pangkat:q.pangkat,nip:q.nip,jabatan:q.jabatan});continue;
  }
  if(!p.fromMova)continue;
  const found=state.employeeDb.filter(e=>norm(e.nama)===norm(p.nama));
  if(found.length!==1)continue;
  const e=found[0];
  Object.assign(p,{dbId:e.id,nama:e.nama,nip:e.nip,jabatan:e.jabatan,pangkat:e.golongan,bagian:'',fromMova:false});
 }
}
async function getNames(){
 if(loadingNames||state.employeeDb.length)return;
 loadingNames=true;namesError='';renderEmployeeDbList();
 try{
  const res=await publicRPC('mova_calendar_v1',{period:getJakartaTodayParts().ymd.slice(0,7)});
  const rows=res.people.filter(p=>typeof p.id==='string'&&typeof p.nama==='string'&&p.nama.trim());
  if(!rows.length)throw Error();
  directory=rows.map((p,i)=>({id:'mova-'+p.id,nama:p.nama,fromMova:true,
    face:['L','P','LS','PS'].includes(p.face)?p.face:'I',golongan:'',nip:'',jabatan:'',
    bagian:['KPKP2','Perekonomian','LHK & ESDM','TU','Pimpinan'][p.group]||'Biro Perekonomian'}));
 }catch{namesError='Daftar pelaksana dari MOVA belum tersedia.'}
 finally{loadingNames=false;renderEmployeeDbList();updateAllUI()}
}
async function checkOffice(){
 if(busy||state.employeeDb.length)return;
 try{
  const v=await storageOp('get');
  if(v.officeKey&&!busy&&!state.employeeDb.length){officeKey=v.officeKey;await initBuiltin()}
 }catch{}
}
let updateChannel;
try{
 updateChannel=new BroadcastChannel('lisa-office-ready');
 updateChannel.onmessage=()=>checkOffice();
}catch{}
window.addEventListener('focus',checkOffice);
document.addEventListener('visibilitychange',()=>{if(!document.hidden)checkOffice()});
window.addEventListener('hashchange',async()=>{
 const code=new URLSearchParams(location.hash.slice(1)).get('biro');
 if(!code)return;
 history.replaceState(null,'',location.pathname+location.search);
 if(!busy)await initBuiltin(code);
});
const linkCode=new URLSearchParams(location.hash.slice(1)).get('biro');
if(linkCode!==null)history.replaceState(null,'',location.pathname+location.search);
async function initBuiltin(linkCode=null){
 autoNotice="";
 busy=true;document.body.inert=true;syncUI();
 try{
  for(const t of ['STAF','KABIRO']){
   if(state.masters[t])continue;
   const file=t.toLowerCase()+'.docx';
   const response=await fetch('master/'+file+'?v=18',{referrerPolicy:'no-referrer',signal:AbortSignal.timeout(18000)});
   if(!response.ok)throw Error('master');
   await handleMasterDocxUpload(new File([await response.arrayBuffer()],file),t);
   if(!checks[t]?.nomorNaskah||!checks[t]?.ttdPengirim)throw Error('master');
  }
  if(!linkCode&&!officeKey)return;
  let key=officeKey;
  if(linkCode){
   if(!/^[A-Za-z0-9_-]{43}$/.test(linkCode))throw Error('link');
   const raw=Uint8Array.from(atob(linkCode.replace(/-/g,'+').replace(/_/g,'/')+'='),c=>c.charCodeAt(0));
   key=await crypto.subtle.importKey('raw',raw,'AES-GCM',false,['decrypt']);
  }
  const res=await fetch('master/biro-v18.bin',{referrerPolicy:'no-referrer',signal:AbortSignal.timeout(18000)});
  if(!res.ok)throw Error('link');
  const sealed=new Uint8Array(await res.arrayBuffer());
  const clear=await crypto.subtle.decrypt({name:'AES-GCM',iv:sealed.slice(0,12),additionalData:new TextEncoder().encode('lisa-v18')},key,sealed.slice(12));
  const pkg=await JSZip.loadAsync(clear);
  const profiles=JSON.parse(await pkg.file('profil.json').async('string'));
  for(const k of ['signerStaf','signerKabiro','kabiroProfile']){
   if(!profiles[k]?.nama||!profiles[k]?.nip)throw Error('link');
   DEFAULT_CONFIG[k]=structuredClone(profiles[k]);
   if(!state.config[k]?.nama&&!state.config[k]?.nip)state.config[k]=profiles[k];
  }
  if(!state.employeeDb.length){
   const data=await pkg.file('db.xlsx').async('arraybuffer');
   await handleExcelUpload(new File([data],'Pegawai Biro.xlsx'));
  }
  if(linkCode){
   officeKey=key;
   try{await storageOp('put',{officeKey:key});updateChannel?.postMessage('ready')}
   catch{autoNotice='Akses aktif untuk sesi ini. Gunakan tautan internal lagi saat membuka LISA.'}
  }
 }catch(e){
  autoNotice=(!state.masters.STAF||!state.masters.KABIRO)?'Master Word belum tersedia. Periksa folder master di GitHub lalu muat ulang.':'Data internal gagal dibuka. Gunakan tautan internal LISA yang lengkap.';
 }finally{
  busy=false;document.body.inert=false;completeSelections();renderSelectedAssigneesList();renderEmployeeDbList();updateAllUI();schedulePreviewRender(true);
 }
}

async function restore(){
 el('eraseLocal').onclick=forgetLocal;
 await hydrate();
 await initBuiltin(linkCode);
 if(!state.employeeDb.length)getNames();
 if(location.hash==='#contoh'){
 state.selectedAssignees=['Ratri Kusuma, S.E.','Arya Nugraha, S.E.'].map((nama,i)=>({nama,jabatan:i?'Penelaah Teknis Kebijakan':'Analis Perekonomian',nip:'—',pangkat:'—',uid:generateUid(),source:'external'}));
 renderSelectedAssigneesList();updateAllUI();go(1)
 }
 schedulePreviewRender(true)
}
async function loadBundle(file){
 if(!file||busy)return;
 const prev=structuredClone({masters:state.masters,masterNames:state.masterNames,employeeDb:state.employeeDb,hasNipPrecisionWarning:state.hasNipPrecisionWarning,config:state.config,selectedAssignees:state.selectedAssignees});
 const previousDefaults=structuredClone(DEFAULT_CONFIG), previousChecks=structuredClone(checks);
 if(state.employeeDb.length&&state.selectedAssignees.some(x=>x.dbId&&x.dbId!=='kabiro-default')){
 if(!confirm('Ganti database dan kosongkan daftar pelaksana internal yang sudah dipilih?'))return;
 state.selectedAssignees=state.selectedAssignees.filter(x=>!x.dbId||x.dbId==='kabiro-default')
 }
 busy=true;document.body.inert=true;syncUI();
 try{
 const zip=await JSZip.loadAsync(file);
 const [staf,kabiro,excel,profile]=await Promise.all(['staf.docx','kabiro.docx','db.xlsx','profil.json'].map(n=>zip.file(n).async('uint8array')));
 const cfg=JSON.parse(new TextDecoder().decode(profile));
 for(const key of ['kabiroProfile','signerStaf','signerKabiro']){
 if(!cfg[key]?.nip||!cfg[key]?.nama)throw Error();
 DEFAULT_CONFIG[key]=structuredClone(cfg[key]);
 if(!state.config[key].nama)state.config[key]=cfg[key]
 }
 await handleMasterDocxUpload(new File([staf],'Draft Contoh SPT.docx'),'STAF');
 await handleMasterDocxUpload(new File([kabiro],'Draft Contoh SPT Kabiro.docx'),'KABIRO');
 await handleExcelUpload(new File([excel],'Nama Biro Perekonomian (2).xlsx'));
 if(!state.masters.STAF||!state.masters.KABIRO||!state.employeeDb.length)throw Error();
 if(state.sptType==='KABIRO')applyKabiroAssignee();
 if(location.hash==='#contoh'){state.selectedAssignees=state.selectedAssignees.filter(x=>x.nip!=='—');location.hash=''}
 const ok=await remember({STAF:masterRecord('STAF'),KABIRO:masterRecord('KABIRO'),employees:employeeRecord(),config:state.config,profiles:{kabiroProfile:cfg.kabiroProfile,signerStaf:cfg.signerStaf,signerKabiro:cfg.signerKabiro}});
 busy=false;if(ok)showToast('Tersimpan di browser ini • '+state.employeeDb.length+' pegawai.','success')
 }catch(e){Object.assign(state,prev);Object.assign(DEFAULT_CONFIG,previousDefaults);for(const t of ['STAF','KABIRO'])checks[t]=previousChecks[t];showToast('Paket tidak lengkap. Pilih LISA-Internal.zip yang asli.','error')}
 finally{document.body.inert=false;busy=false;renderSelectedAssigneesList();renderEmployeeDbList();updateAllUI();schedulePreviewRender(true)}
}
function setup(){
 let lastDay=getJakartaTodayParts().ymd;
 const refreshDay=()=>{const day=getJakartaTodayParts().ymd;if(day!==lastDay){lastDay=day;paintAvatars()}};
 window.addEventListener('focus',refreshDay);setInterval(refreshDay,60000);
 
 const db=el('section-internal-db'),search=el('inp-search-pegawai');
 search.placeholder='Cari nama, NIP, jabatan';
 for(const event of ['input','focus','click'])search.addEventListener(event,()=>db.classList.add('show-db'));
 document.addEventListener('pointerdown',e=>{if(!db.contains(e.target))db.classList.remove('show-db')});
 db.addEventListener('keydown',e=>{if(e.key==='Escape'){db.classList.remove('show-db');search.blur()}});
 el('panel-dasar-hukum-summary').classList.remove('hidden');
 el('pack').setAttribute('aria-label','Ganti paket master secara manual');
 
 el('tabs').innerHTML=names.map((n,i)=>`<button style="--tab:${colors[i]}"><svg viewBox="0 0 180 60" preserveAspectRatio="none"><path fill="currentColor" d="M0 60C15 60 16 2 39 2H141C164 2 165 60 180 60Z"/></svg><span>0${i+1} &nbsp;</span>${n}</button>`).join('');
 [...el('tabs').children].forEach((b,i)=>b.onclick=()=>go(i));
 el('pack').onclick=()=>el('packfile').click();el('packfile').onchange=e=>{loadBundle(e.target.files[0]);e.target.value=''};
 el('prev').onclick=()=>current?go(current-1):el('btn-open-settings').click();
 el('next').onclick=()=>current<3?go(current+1):el('btn-fullscreen').click();
 el('peek').onclick=()=>el('btn-fullscreen').click();
 el('lbl-zoom-level').onclick=fitPreviewToWidth;
 for(let n of ['zoom-in','zoom-out','fit-width'])el('btn-'+n).addEventListener('click',()=>autoFit=false);
 el('btn-fullscreen').addEventListener('click',()=>{autoFit=true;requestAnimationFrame(fitSheet)});
 el('btn-reset-form').addEventListener('click',e=>{if(!confirm('Kosongkan isian surat ini?'))e.stopImmediatePropagation();else go(0)});
 new ResizeObserver(fitSheet).observe(el('docx-preview-stage'));
 document.addEventListener('keydown',e=>{if(e.key==='Escape'){
 if(!el('modal-person').classList.contains('hidden'))el('btn-close-person-modal').click();
 else if(!el('modal-settings').classList.contains('hidden'))el('btn-close-settings').click();
 else if(state.preview.isFullscreen)el('btn-fullscreen').click()
 }});
 el('stack').onpointermove=e=>{if(e.pointerType==='mouse')el('art').style.transform='translate('+((e.clientX/innerWidth-.29)*24)+'px,'+((e.clientY/innerHeight-.5)*12)+'px)'};
 el('stack').onpointerleave=()=>el('art').style.transform='';
 new MutationObserver(paintAvatars).observe(el('selected-assignees-list'),{childList:true});
 go(0)
}

// Bootstrap on DOM Ready
      function bootSpt() { setup();
        if (window.lucide) lucide.createIcons();

        const jakartaToday = getJakartaTodayParts();
        state.sign.dateText = jakartaToday.formatted;

        document.getElementById('inp-sign-date-picker').value = jakartaToday.ymd;
        document.getElementById('inp-sign-date-text').value = state.sign.dateText;
        document.getElementById('inp-sign-place').value = state.sign.place || 'Semarang';

        updateAutoFilename();
        bindAllEvents();
        renderEmployeeDbList();
        renderSelectedAssigneesList();
        updateAllUI();

        restore().then(pickMaker);
      }
const config={url:'https://yvrxyllphywehjxivfbx.supabase.co',key:'sb_publishable_uM5TE1dU8MQHaHU_KoiOAQ_ZYMsu79y',lisa:'https://v-lab23.github.io/lisa/'}
const units=['Kelautan dan Perikanan','Pertanian dan Peternakan','Ketahanan Pangan','Ekonomi Makro','Perindustrian dan Perdagangan, Koperasi dan UKM','Penanaman Modal, Pariwisata dan Ekonomi Kreatif','Lingkungan Hidup dan Kehutanan','Energi dan Sumber Daya Mineral','Tata Usaha'];
const box=el('bridge'), author=el('author'), safe=escapeHtml;
const movaLink='<a class="movaLink" href="https://v-lab23.github.io/mova/" target="_blank" rel="noopener noreferrer" aria-label="Buka MOVA" title="Buka MOVA"><img src="mova.svg" alt=""><span>MOVA</span></a>';
author.insertAdjacentHTML('afterend',movaLink);
let maker=null;
const anonymous={id:'anonymous',nama:'Anonymous',unit:9,source:'external'};
const portrait=p=>'<svg viewBox="-26 -26 52 52" aria-hidden="true">'+artFace(p)+'</svg>';
let pickerSeq=0;
const requestsByForm=new Map();
async function publicRPC(name,body){
 const res=await fetch(config.url+'/rest/v1/rpc/'+name,{
  method:'POST',cache:'no-store',credentials:'omit',referrerPolicy:'no-referrer',
  headers:{apikey:config.key,'Content-Type':'application/json'},body:JSON.stringify(body),signal:AbortSignal.timeout(18000)
 });
 if(res.status===404)throw Error('Pengelola perlu menjalankan MOVA-LISA-V1.7.sql di Supabase.');
 const data=await res.json();
 if(!res.ok)throw Error(data.message||'MOVA tidak dapat dihubungi.');
 return data;
}
function pickMaker(){
 const seq=++pickerSeq;
 let all=[],attempt=0;
 box.oncancel=e=>{if(!maker)e.preventDefault()};
 box.onclose=()=>{if(seq===pickerSeq&&!box.open){++pickerSeq;box.replaceChildren()}};
 box.innerHTML=`<div class="line"><span class="cap">LISA &nbsp; / &nbsp; GENERATOR SPT</span>${movaLink}</div>
 <h2>Siapa yang membuat SPT?</h2>
 <p id="movaNote" role="status"></p>
 ${autoNotice||!state.employeeDb.length?'<small style="background:#fff1ce;padding:9px;border-radius:10px;margin-bottom:10px">'+safe(autoNotice||'Pilih pelaksana dari MOVA. Untuk Word lengkap dengan NIP, buka tautan internal LISA di browser ini.')+'</small>':''}
 <input type="search" autocomplete="off" id="findMaker" placeholder="Cari nama atau subbag" aria-label="Cari pembuat" hidden>
 <div id="roster"></div>
 <button id="anon" class="personRow ghost">${portrait(anonymous)}<span>Anonymous<small>Tanpa subbag</small></span></button>
 <div class="line" style="margin-top:14px"><button id="refreshMova">Muat ulang dari MOVA</button>${maker?'<button id="backMaker">Kembali</button>':''}</div>`;
 const list=el('roster'),note=el('movaNote'),find=el('findMaker'),refresh=el('refreshMova');
 function choose(p){
  maker=p;author.innerHTML=portrait(p)+'<span>'+safe(p.nama.split(' ')[0])+'</span>';
  author.title=p.nama+' · '+(units[p.unit]||'Tanpa subbag')+' · Ganti pembuat';
  author.setAttribute('aria-label',author.title);box.close();
 }
 function search(){
  list.replaceChildren();
  const q=find.value.trim().toLowerCase();
  for(const p of all){
   if(!(p.nama+' '+units[p.unit]).toLowerCase().includes(q))continue;
   const row=document.createElement('button');row.className='personRow';
   row.innerHTML=portrait(p)+'<span>'+safe(p.nama)+'<small>'+safe(units[p.unit])+'</small></span>';
   row.onclick=()=>choose(p);list.append(row);
  }
  if(!list.childElementCount)list.textContent='Nama tidak ditemukan.';
  list.scrollTop=0;
 }
 async function load(){
  const n=++attempt,active=()=>seq===pickerSeq&&n===attempt&&box.open;
  all=[];list.replaceChildren();find.hidden=true;
  refresh.disabled=true;note.textContent='Mengambil daftar pembuat dari MOVA…';
  try{
   const res=await fetch(config.url+'/rest/v1/rpc/lisa_makers_v1',{
    method:'POST',headers:{apikey:config.key,'Content-Type':'application/json'},body:'{}',
    cache:'no-store',credentials:'omit',referrerPolicy:'no-referrer',signal:AbortSignal.timeout(18000)
   });
   if(!res.ok)throw Error([401,403,404].includes(res.status)?'setup':'network');
   const data=await res.json();
   if(!active())return;
   if(!Array.isArray(data?.people))throw Error('invalid');
   all=data.people.filter(p=>p&&typeof p.id==='string'&&p.id&&typeof p.nama==='string'&&p.nama.trim()&&Number.isInteger(p.unit)&&p.unit>=0&&p.unit<units.length)
    .map(({id,nama,unit,face})=>({id,nama:nama.trim(),unit,face:['L','P','LS','PS'].includes(face)?face:'I',source:'internal',fromMova:true}));

   if(!all.length){note.textContent='Belum ada pegawai dengan subbag di MOVA. Periksa master MOVA.';return}
   note.textContent=all.length+' pembuat dari MOVA · Subbag terisi otomatis.';
   find.hidden=false;search();if(matchMedia('(pointer:fine)').matches)find.focus();
  }catch(err){
   if(!active())return;
   note.textContent=err.message==='setup'?'Daftar pembuat belum aktif. Minta pengelola menjalankan MOVA-LISA-V1.7.sql di Supabase MOVA.':'Gagal memuat daftar MOVA. Periksa jaringan, lalu muat ulang.';
  }finally{if(active())refresh.disabled=false}
 }
 find.oninput=search;refresh.onclick=()=>{getNames();load()};el('anon').onclick=()=>choose(anonymous);
 if(maker)el('backMaker').onclick=()=>box.close();
 if(!box.open)box.showModal();
 load();
}
author.onclick=pickMaker;
function checkTrip(){
 if(!maker){maker=null;pickMaker();return Promise.resolve(false)}
 return new Promise(resolve=>{
 const task=state.task,internal=state.selectedAssignees.filter(p=>p.source==='internal'),n=state.selectedAssignees.length-internal.length;
 const manual=task.mode==='manual';

 box.innerHTML='<div class="line"><span class="cap">LISA &nbsp; → &nbsp; MOVA</span>'+movaLink+'</div><h2>Daftarkan perjalanan</h2><p>'+safe(maker.nama)+' · '+safe(units[maker.unit]||'Tanpa subbag')+'</p><form id="tripCheck"><label for="trTitle">Nama kegiatan</label><input id="trTitle" maxlength="500" required><label for="trCity">Tujuan</label><input id="trCity" maxlength="120" required><div class="pair"><div><label for="trStart">Mulai</label><input id="trStart" required type="date"></div><div><label for="trEnd">Selesai</label><input id="trEnd" required type="date"></div></div><p style="margin-top:12px">'+internal.length+' peserta internal · '+internal.map(p=>safe(p.nama.split(',')[0])).join(', ')+(n?'<br>'+n+' peserta eksternal hanya tercantum di Word.':'')+'</p><small>Data di sini hanya untuk MOVA. Jadwal yang tersedia akan dicatat sebagai Menunggu paraf sebelum Word diunduh.</small><div class="error" role="alert" id="trErr"></div><div class="line"><button type="button" id="trCancel">Kembali</button><button class="go" id="trSave">'+(internal.length?'Cek, simpan & unduh':'Unduh khusus eksternal')+'</button></div></form>';
 el('trTitle').value=manual?'':task.name;el('trCity').value=manual?'':task.city;
 el('trStart').value=manual?'':task.dateStart;el('trEnd').value=manual?'':task.dateEnd||task.dateStart;
 if(!internal.length)box.querySelectorAll('input,label').forEach(x=>x.hidden=x.disabled=true);
 let pending=false;
 const done=ok=>{box.close();resolve(ok)};
 box.oncancel=e=>{e.preventDefault();if(!pending)done(false)};
 el('trCancel').onclick=()=>done(false);
 el('tripCheck').onsubmit=async e=>{
 e.preventDefault();if(pending)return;
 if(!internal.length)return done(true);
 pending=true;
 const btn=el('trSave'),cancel=el('trCancel'),err=el('trErr');
 btn.disabled=cancel.disabled=true;btn.textContent='Memeriksa…';err.textContent='';
 try{
 const title=el('trTitle').value.trim(),city=el('trCity').value.trim(),start=el('trStart').value,end=el('trEnd').value;
 if(!title||!city||!start||!end||end<start)throw Error('Periksa kegiatan, tujuan dan rentang tanggal.');
 const db=await publicRPC('mova_calendar_v1',{period:start.slice(0,7)});
 const normalize=s=>s.trim().toLowerCase().replace(/\s+/g,' ');
 const ids=internal.map(p=>{
 const a=db.people.filter(x=>normalize(x.nama)===normalize(p.nama));
 if(a.length!==1)throw Error('Periksa nama di master MOVA dan LISA untuk '+p.nama);
 return a[0].id;
 });
 if(new Set(ids).size!==ids.length)throw Error('Ada peserta yang dipilih dua kali.');
 const t={title,city,start,end,ids,maker:maker.id,unit:maker.unit};
 const key=JSON.stringify(t);
 if(!requestsByForm.has(key))requestsByForm.set(key,crypto.randomUUID());
 const result=await publicRPC('lisa_submit_v1',{payload:{...t,id:requestsByForm.get(key)}});
 if(result?.saved!==true)throw Error('Belum ada konfirmasi MOVA. Coba lagi tanpa mengubah isian.');
 done(true);
 }catch(ex){err.textContent=ex.name==='TimeoutError'||ex.name==='TypeError'?'Koneksi terputus. Coba lagi di tab ini dengan isian yang sama.':ex.message}
 finally{pending=false;btn.disabled=cancel.disabled=false;btn.textContent='Cek, simpan & unduh'}
 };
 box.showModal();
 });
}

bootSpt();
    })();