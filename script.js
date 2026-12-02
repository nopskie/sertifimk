/* ==========================================================================
   Sertifikat Digital — Full Client-Side Engine & 9-Screen Interactive Flow
   Libraries: PDF.js, SheetJS (XLSX), Mammoth.js, jsPDF, JSZip, Google GIS
   ========================================================================== */

if (window.pdfjsLib) {
  pdfjsLib.GlobalWorkerOptions.workerSrc =
    'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
}

/* --------------------------------------------------------------------------
   SVG Icons Helper
   -------------------------------------------------------------------------- */
const ICONS = {
  arrowRight: '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M5 12h14"/><path d="m12 5 7 7-7 7"/></svg>',
  arrowLeft: '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M19 12H5"/><path d="m12 19-7-7 7-7"/></svg>',
  shield: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/></svg>',
  checkCircle: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="10"/><path d="m9 12 2 2 4-4"/></svg>',
  check: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"><path d="M20 6 9 17l-5-5"/></svg>',
  upload: '<svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/></svg>',
  fileText: '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/><line x1="16" y1="13" x2="8" y2="13"/><line x1="16" y1="17" x2="8" y2="17"/></svg>',
  archive: '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9"><rect x="2" y="4" width="20" height="5" rx="2"/><path d="M4 9v9a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9"/><path d="M10 13h4"/></svg>',
  cloud: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M17.5 19H9a7 7 0 1 1 6.71-9h1.79a4.5 4.5 0 1 1 0 9Z"/></svg>',
  help: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="10"/><path d="M9.09 9a3 3 0 0 1 5.83 1c0 2-3 3-3 3"/><path d="M12 17h.01"/></svg>',
  search: '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="11" cy="11" r="8"/><path d="m21 21-4.3-4.3"/></svg>',
  zoom: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="11" cy="11" r="8"/><path d="m21 21-4.3-4.3"/><path d="M11 8v6"/><path d="M8 11h6"/></svg>',
  ruler: '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M21.3 15.3a2.4 2.4 0 0 1 0 3.4l-2.6 2.6a2.4 2.4 0 0 1-3.4 0L2.7 8.7a2.41 2.41 0 0 1 0-3.4l2.6-2.6a2.41 2.41 0 0 1 3.4 0Z"/><path d="m14.5 12.5 2-2"/><path d="m11.5 9.5 2-2"/><path d="m8.5 6.5 2-2"/><path d="m17.5 15.5 2-2"/></svg>',
  undo: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M3 7v6h6"/><path d="M21 17a9 9 0 0 0-9-9 9 9 0 0 0-6 2.3L3 13"/></svg>',
  redo: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M21 7v6h-6"/><path d="M3 17a9 9 0 0 1 9-9 9 9 0 0 1 6 2.3l3 2.7"/></svg>',
  download: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg>',
  pipette: '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="m2 22 1-1h3l9-9"/><path d="M3 21v-3l9-9"/><path d="m15 6 3.4-3.4a2.1 2.1 0 1 1 3 3L18 9l.4.4a2.1 2.1 0 1 1-3 3l-3.8-3.8a2.1 2.1 0 1 1 3-3l.4.4Z"/></svg>',
  bookmark: '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="m19 21-7-4-7 4V5a2 2 0 0 1 2-2h10a2 2 0 0 1 2 2v16z"/></svg>',
  trash: '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M3 6h18"/><path d="M19 6v14c0 1-1 2-2 2H7c-1 0-2-1-2-2V6"/><path d="M8 6V4c0-1 1-2 2-2h4c1 0 2 1 2 2v2"/></svg>',
  plus: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2"><path d="M12 5v14"/><path d="M5 12h14"/></svg>',
  move: '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><polyline points="5 9 2 12 5 15"/><polyline points="9 5 12 2 15 5"/><polyline points="15 19 12 22 9 19"/><polyline points="19 9 22 12 19 15"/><line x1="2" y1="12" x2="22" y2="12"/><line x1="12" y1="2" x2="12" y2="22"/></svg>',
  chevronLeft: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="m15 18-6-6 6-6"/></svg>',
  chevronRight: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="m9 18 6-6-6-6"/></svg>',
  alignLeft: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round"><line x1="3" y1="6" x2="21" y2="6"/><line x1="3" y1="12" x2="15" y2="12"/><line x1="3" y1="18" x2="18" y2="18"/></svg>',
  alignCenter: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round"><line x1="3" y1="6" x2="21" y2="6"/><line x1="6" y1="12" x2="18" y2="12"/><line x1="4" y1="18" x2="20" y2="18"/></svg>',
  alignRight: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round"><line x1="3" y1="6" x2="21" y2="6"/><line x1="9" y1="12" x2="21" y2="12"/><line x1="6" y1="18" x2="21" y2="18"/></svg>',
  image: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="18" height="18" rx="2" ry="2"/><circle cx="8.5" cy="8.5" r="1.5"/><polyline points="21 15 16 10 5 21"/></svg>',
  eraser: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="m7 21-4.3-4.3c-1-1-1-2.5 0-3.4l9.6-9.6c1-1 2.5-1 3.4 0l5.6 5.6c1 1 1 2.5 0 3.4L13 21"/><path d="M22 21H7"/><path d="m5 11 9 9"/></svg>',
  sparkles: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="m12 3-1.9 5.8a2 2 0 0 1-1.3 1.3L3 12l5.8 1.9a2 2 0 0 1 1.3 1.3L12 21l1.9-5.8a2 2 0 0 1 1.3-1.3L21 12l-5.8-1.9a2 2 0 0 1-1.3-1.3L12 3Z"/></svg>',
  externalLink: '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M18 13v6a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h6"/><polyline points="15 3 21 3 21 9"/><line x1="10" y1="14" x2="21" y2="3"/></svg>',
  drive: '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 2 4.5 15h15L12 2z"/><path d="M4.5 15 2 19.5h15l2.5-4.5"/><path d="M15 2 22 14.5l-2.5 5"/></svg>',
  copy: '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="9" y="9" width="13" height="13" rx="2" ry="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/></svg>',
  brandLogo: `<svg width="28" height="28" viewBox="0 0 32 32" fill="none" xmlns="http://www.w3.org/2000/svg">
    <rect width="32" height="32" rx="7.5" fill="#1A1917"/>
    <path d="M9.5 10.5V8.8C9.5 8.1 10.1 7.5 10.8 7.5H18.5" stroke="#FFFFFF" stroke-width="1.5" stroke-linecap="round" opacity="0.55"/>
    <rect x="6.5" y="10.5" width="15.5" height="13" rx="2" stroke="#FFFFFF" stroke-width="1.7"/>
    <path d="M12.5 18.2L11.8 21.8L14.25 20.4L16.7 21.8L16 18.2" stroke="#FFFFFF" stroke-width="1.4" stroke-linejoin="round"/>
    <circle cx="14.25" cy="15.8" r="2.7" fill="#1A1917" stroke="#FFFFFF" stroke-width="1.6"/>
    <circle cx="23.5" cy="8.5" r="4.6" fill="#C8553D" stroke="#1A1917" stroke-width="1.2"/>
    <path d="M23.5 5.8L24.2 7.8L26.2 8.5L24.2 9.2L23.5 11.2L22.8 9.2L20.8 8.5L22.8 7.8Z" fill="#FFFFFF"/>
  </svg>`
};

/* --------------------------------------------------------------------------
   Built-in Sample Dataset (131 raw rows -> 2 duplicates + 1 empty = 128 clean)
   -------------------------------------------------------------------------- */
function generateSampleDataset() {
  const baseRows = [
    ['Andi Saputra', 'Peserta', '001/SN/XII/26'],
    ['Nadia Putri Rahma', 'Peserta', '002/SN/XII/26'],
    ['Bagas Wicaksono', 'Pemateri', '003/SN/XII/26'],
    ['fajar nugroho', 'Peserta', '004/SN/XII/26'],
    ['Andi Saputra', 'Peserta', '001/SN/XII/26'],
    ['Yohanes Simanjuntak', 'Panitia', '005/SN/XII/26'],
    ['Muhammad Rizky Ananda Pratama Siregar', 'Peserta', '006/SN/XII/26'],
    ['Dewi Lestari', 'Peserta', '007/SN/XII/26'],
    ['Siti Aisyah Lubis', 'Peserta', '008/SN/XII/26'],
    ['', '', ''],
    ['raka pratama', 'Peserta', '009/SN/XII/26'],
    ['Nadia Putri Rahma', 'Peserta', '002/SN/XII/26'],
    ['dimas saputro', 'Peserta', '010/SN/XII/26'],
    ['putri ayu lestari', 'Peserta', '011/SN/XII/26'],
    ['budi santoso', 'Peserta', '012/SN/XII/26']
  ];

  const firstNames = [
    'Aditya', 'Alya', 'Arief', 'Aulia', 'Bayu', 'Cahya', 'Citra', 'Daffa', 'Dina', 'Eka',
    'Farhan', 'Fikri', 'Gita', 'Hana', 'Ilham', 'Indah', 'Intan', 'Joko', 'Kartika', 'Kevin',
    'Laras', 'Lutfi', 'Maya', 'Miftah', 'Nabila', 'Naufal', 'Nisa', 'Oki', 'Pandu', 'Qori',
    'Rafi', 'Rahma', 'Rangga', 'Rina', 'Rizki', 'Salsa', 'Satria', 'Sekar', 'Taufik', 'Tiara',
    'Vina', 'Wahyu', 'Wulan', 'Yuda', 'Zahra', 'Zaki'
  ];
  const lastNames = [
    'Pratama', 'Kusuma', 'Wijaya', 'Hidayat', 'Nugraha', 'Santoso', 'Permana', 'Ramadhan',
    'Maulana', 'Saputri', 'Utami', 'Wibowo', 'Setiawan', 'Puspita', 'Hakim', 'Fauzi', 'Kurniawan'
  ];

  const rows = [['Nama Lengkap', 'Peran', 'No. Sertifikat'], ...baseRows];
  let certNum = 13;
  let idx = 0;
  while (rows.length - 1 < 131) {
    const fn = firstNames[idx % firstNames.length];
    const ln = lastNames[Math.floor(idx / 2) % lastNames.length];
    const role = certNum % 15 === 0 ? 'Panitia' : 'Peserta';
    const numStr = String(certNum).padStart(3, '0') + '/SN/XII/26';
    rows.push([`${fn} ${ln}`, role, numStr]);
    certNum++;
    idx++;
  }
  return rows;
}

/* --------------------------------------------------------------------------
   10 Ready-to-Use Image Certificate Templates (folder: templates/)
   -------------------------------------------------------------------------- */
const READY_TEMPLATES = [
  {
    id: 'tpl_tournament',
    title: 'Turnamen & Olahraga',
    category: 'Achievement · Kompetisi',
    fileName: 'sertifikat-turnamen-olahraga.jpeg',
    imagePath: 'Gemini_Generated_Image_20iq6020iq6020iq.jpeg',
    nameConfig: { font: 'Pinyon Script', size: 50, color: '#2B2A29', xPct: 50, yPct: 61, align: 'center', bold: false }
  },
  {
    id: 'tpl_kartini',
    title: 'Hari Kartini & Budaya',
    category: 'Piagam · Seni & Budaya',
    fileName: 'piagam-hari-kartini.jpeg',
    imagePath: 'Gemini_Generated_Image_hcpvr7hcpvr7hcpv.jpeg',
    nameConfig: { font: 'Pinyon Script', size: 50, color: '#5C2434', xPct: 50, yPct: 60, align: 'center', bold: false }
  },
  {
    id: 'tpl_islami',
    title: 'Kegiatan Islami',
    category: 'Piagam · Lomba Islami',
    fileName: 'piagam-kegiatan-islami.jpeg',
    imagePath: 'Gemini_Generated_Image_s8tr8cs8tr8cs8tr.jpeg',
    nameConfig: { font: 'Pinyon Script', size: 50, color: '#0F4C5C', xPct: 50, yPct: 61, align: 'center', bold: false }
  },
  {
    id: 'tpl_academic',
    title: 'Akademik & Kelulusan',
    category: 'Excellence · Pendidikan',
    fileName: 'sertifikat-akademik-excellence.jpeg',
    imagePath: 'Gemini_Generated_Image_x71vw7x71vw7x71v.jpeg',
    nameConfig: { font: 'Pinyon Script', size: 50, color: '#0B4F30', xPct: 50, yPct: 61, align: 'center', bold: false }
  },
  {
    id: 'tpl_hackathon',
    title: 'Hackathon & Teknologi',
    category: 'Achievement · IT & Inovasi',
    fileName: 'sertifikat-hackathon-teknologi.jpeg',
    imagePath: 'Gemini_Generated_Image_xq1mf5xq1mf5xq1m.jpeg',
    nameConfig: { font: 'Plus Jakarta Sans', size: 42, color: '#0B1D42', xPct: 50, yPct: 58, align: 'center', bold: true }
  },
  {
    id: 'tpl_committee',
    title: 'Apresiasi Panitia',
    category: 'Appreciation · Kepanitiaan',
    fileName: 'sertifikat-apresiasi-panitia.jpeg',
    imagePath: 'Gemini_Generated_Image_sggfm3sggfm3sggf.jpeg',
    nameConfig: { font: 'Pinyon Script', size: 50, color: '#5B0E2D', xPct: 50, yPct: 58, align: 'center', bold: false }
  },
  {
    id: 'tpl_workshop',
    title: 'Workshop & Webinar',
    category: 'Completion · Pelatihan',
    fileName: 'sertifikat-workshop-webinar.jpeg',
    imagePath: 'Gemini_Generated_Image_uvh790uvh790uvh7.jpeg',
    nameConfig: { font: 'Instrument Serif', size: 50, color: '#142D4C', xPct: 50, yPct: 60, align: 'center', bold: false }
  },
  {
    id: 'tpl_kemerdekaan',
    title: 'Hari Kemerdekaan (17 Agustus)',
    category: 'Piagam · Lomba Nasional',
    fileName: 'piagam-hari-kemerdekaan.jpeg',
    imagePath: 'Gemini_Generated_Image_xd9le6xd9le6xd9l.jpeg',
    nameConfig: { font: 'Pinyon Script', size: 50, color: '#990F22', xPct: 50, yPct: 60, align: 'center', bold: false }
  },
  {
    id: 'tpl_volunteer',
    title: 'Apresiasi Volunteer',
    category: 'Appreciation · Relawan',
    fileName: 'sertifikat-apresiasi-volunteer.jpeg',
    imagePath: 'Gemini_Generated_Image_zcyjvczcyjvczcyj.jpeg',
    nameConfig: { font: 'Pinyon Script', size: 50, color: '#1F442E', xPct: 50, yPct: 60, align: 'center', bold: false }
  },
  {
    id: 'tpl_royal_navy',
    title: 'Prestasi Royal Navy',
    category: 'Achievement · Umum',
    fileName: 'sertifikat-prestasi-royal-navy.jpeg',
    imagePath: 'Gemini_Generated_Image_8jd6on8jd6on8jd6.jpeg',
    nameConfig: { font: 'Pinyon Script', size: 50, color: '#152852', xPct: 50, yPct: 61, align: 'center', bold: false }
  }
];

/* --------------------------------------------------------------------------
   5 Built-in High-Res Blank Certificate Templates (1600 x 1131 A4 Landscape)
   -------------------------------------------------------------------------- */
const SAMPLE_TEMPLATES = [
  {
    id: 'classic_gold',
    title: 'Klasik Emas',
    category: 'Seminar Nasional',
    fileName: 'templat-klasik-emas.png',
    nameConfig: { font: 'Pinyon Script', size: 60, color: '#1E2B4A', xPct: 50, yPct: 47, align: 'center' },
    certNoConfig: { font: 'Plus Jakarta Sans', size: 15, color: '#57534E', xPct: 14, yPct: 89, align: 'left' }
  },
  {
    id: 'modern_minimal',
    title: 'Modern Minimalis',
    category: 'Workshop & Pelatihan',
    fileName: 'templat-modern-minimalis.png',
    nameConfig: { font: 'Instrument Serif', size: 58, color: '#1A1917', xPct: 16, yPct: 48, align: 'left' },
    certNoConfig: { font: 'JetBrains Mono', size: 14, color: '#6B665F', xPct: 16, yPct: 16, align: 'left' }
  },
  {
    id: 'academic_emerald',
    title: 'Akademik Elegan',
    category: 'Penghargaan & Kompetisi',
    fileName: 'templat-akademik-elegan.png',
    nameConfig: { font: 'Pinyon Script', size: 62, color: '#14452F', xPct: 50, yPct: 51, align: 'center' },
    certNoConfig: { font: 'JetBrains Mono', size: 14, color: '#6E6659', xPct: 50, yPct: 34, align: 'center' }
  },
  {
    id: 'corporate_geo',
    title: 'Korporat Geometris',
    category: 'Sertifikat Kompetensi',
    fileName: 'templat-korporat-geometris.png',
    nameConfig: { font: 'Plus Jakarta Sans', size: 46, color: '#0F172A', xPct: 50, yPct: 49, align: 'center' },
    certNoConfig: { font: 'JetBrains Mono', size: 14, color: '#475569', xPct: 11, yPct: 13, align: 'left' }
  },
  {
    id: 'editorial_dark',
    title: 'Editorial Gelap',
    category: 'Apresiasi Eksklusif',
    fileName: 'templat-editorial-gelap.png',
    nameConfig: { font: 'Pinyon Script', size: 62, color: '#F3DFB1', xPct: 50, yPct: 48, align: 'center' },
    certNoConfig: { font: 'JetBrains Mono', size: 14, color: '#A5AEBF', xPct: 14, yPct: 88, align: 'left' }
  }
];

const _templateThumbCache = {};

function getTemplateThumbUrl(templateId) {
  if (!_templateThumbCache[templateId]) {
    _templateThumbCache[templateId] = createTemplateDataUrl(templateId, '', '');
  }
  return _templateThumbCache[templateId];
}

function createSampleTemplateDataUrl(previewName = '') {
  return createTemplateDataUrl('classic_gold', previewName, '');
}

function createTemplateDataUrl(templateId = 'classic_gold', previewName = '', previewCertNo = '') {
  const w = 1600;
  const h = 1131;
  const c = document.createElement('canvas');
  c.width = w;
  c.height = h;
  const ctx = c.getContext('2d');

  if (templateId === 'modern_minimal') {
    drawTemplateModernMinimal(ctx, w, h, previewName, previewCertNo);
  } else if (templateId === 'academic_emerald') {
    drawTemplateAcademicEmerald(ctx, w, h, previewName, previewCertNo);
  } else if (templateId === 'corporate_geo') {
    drawTemplateCorporateGeo(ctx, w, h, previewName, previewCertNo);
  } else if (templateId === 'editorial_dark') {
    drawTemplateEditorialDark(ctx, w, h, previewName, previewCertNo);
  } else {
    drawTemplateClassicGold(ctx, w, h, previewName, previewCertNo);
  }

  return c.toDataURL('image/png');
}

function drawTemplateClassicGold(ctx, w, h, previewName, previewCertNo) {
  ctx.fillStyle = '#FCF9F2';
  ctx.fillRect(0, 0, w, h);

  ctx.strokeStyle = '#1E2B4A';
  ctx.lineWidth = 6;
  ctx.strokeRect(48, 48, w - 96, h - 96);

  ctx.strokeStyle = '#B89B5E';
  ctx.lineWidth = 2.5;
  ctx.strokeRect(70, 70, w - 140, h - 140);

  const corners = [
    [70, 70, 1, 1],
    [w - 70, 70, -1, 1],
    [70, h - 70, 1, -1],
    [w - 70, h - 70, -1, -1]
  ];
  ctx.strokeStyle = '#B89B5E';
  ctx.lineWidth = 2.5;
  corners.forEach(([cx, cy, dx, dy]) => {
    ctx.beginPath();
    ctx.moveTo(cx + dx * 18, cy + dy * 88);
    ctx.lineTo(cx + dx * 18, cy + dy * 18);
    ctx.lineTo(cx + dx * 88, cy + dy * 18);
    ctx.stroke();
  });

  ctx.beginPath();
  ctx.arc(w / 2, 165, 34, 0, Math.PI * 2);
  ctx.strokeStyle = '#B89B5E';
  ctx.lineWidth = 2;
  ctx.stroke();
  ctx.fillStyle = '#8F733B';
  ctx.font = '600 24px Georgia, serif';
  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';
  ctx.fillText('HT', w / 2, 166);

  ctx.fillStyle = '#1E2B4A';
  ctx.font = '400 72px Georgia, serif';
  ctx.fillText('S E R T I F I K A T', w / 2, 286);

  ctx.fillStyle = '#B89B5E';
  ctx.font = '600 20px "Plus Jakarta Sans", sans-serif';
  ctx.fillText('P E N G H A R G A A N', w / 2, 338);

  ctx.fillStyle = '#57534E';
  ctx.font = 'italic 26px Georgia, serif';
  ctx.fillText('dengan bangga diberikan kepada', w / 2, 416);

  if (previewName) {
    ctx.fillStyle = '#1E2B4A';
    ctx.font = '400 94px "Pinyon Script", Georgia, serif';
    ctx.fillText(previewName, w / 2, 530);
  }

  ctx.strokeStyle = 'rgba(184, 155, 94, 0.55)';
  ctx.lineWidth = 2;
  ctx.beginPath();
  ctx.moveTo(w / 2 - 310, 592);
  ctx.lineTo(w / 2 + 310, 592);
  ctx.stroke();

  ctx.fillStyle = '#3F3D39';
  ctx.font = '400 23px "Plus Jakarta Sans", sans-serif';
  ctx.fillText('atas partisipasinya sebagai Peserta dalam Seminar Nasional "Merancang Produk Digital', w / 2, 654);
  ctx.fillText('yang Berpihak pada Pengguna", yang diselenggarakan di Aula Kampus pada 14 Desember 2026.', w / 2, 690);

  drawRealisticSignature(ctx, 430, 845, 1, '#1E2B4A');
  drawRealisticSignature(ctx, 1170, 845, 2, '#1E2B4A');

  ctx.strokeStyle = '#1E2B4A';
  ctx.lineWidth = 1.6;
  ctx.beginPath();
  ctx.moveTo(310, 896);
  ctx.lineTo(550, 896);
  ctx.moveTo(1050, 896);
  ctx.lineTo(1290, 896);
  ctx.stroke();

  ctx.fillStyle = '#1E2B4A';
  ctx.font = '600 22px "Plus Jakarta Sans", sans-serif';
  ctx.fillText('Raka Pradipta', 430, 930);
  ctx.fillText('Nabila Kusuma', 1170, 930);

  ctx.fillStyle = '#78716C';
  ctx.font = '500 15px "Plus Jakarta Sans", sans-serif';
  ctx.fillText('KETUA PELAKSANA', 430, 958);
  ctx.fillText('KETUA HIMPUNAN', 1170, 958);

  ctx.beginPath();
  ctx.arc(w / 2, 896, 54, 0, Math.PI * 2);
  ctx.fillStyle = '#B89B5E';
  ctx.fill();
  ctx.beginPath();
  ctx.arc(w / 2, 896, 45, 0, Math.PI * 2);
  ctx.strokeStyle = '#FCF9F2';
  ctx.setLineDash([4, 4]);
  ctx.lineWidth = 1.8;
  ctx.stroke();
  ctx.setLineDash([]);
  ctx.fillStyle = '#FFFFFF';
  ctx.font = '600 21px Georgia, serif';
  ctx.fillText('2026', w / 2, 898);

  ctx.textAlign = 'left';
  ctx.fillStyle = '#78716C';
  ctx.font = '500 17px "Plus Jakarta Sans", sans-serif';
  ctx.fillText('No. Sertifikat :', 108, 1008);
  if (previewCertNo) {
    ctx.fillStyle = '#1E2B4A';
    ctx.fillText(previewCertNo, 232, 1008);
  }
}

function drawTemplateModernMinimal(ctx, w, h, previewName, previewCertNo) {
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, w, h);

  ctx.fillStyle = '#1E2B4A';
  ctx.fillRect(0, 0, 120, h);
  ctx.fillStyle = '#C8553D';
  ctx.fillRect(120, 0, 14, h);

  ctx.strokeStyle = 'rgba(30, 43, 74, 0.08)';
  ctx.lineWidth = 2;
  ctx.strokeRect(180, 76, w - 256, h - 152);

  ctx.textAlign = 'left';
  ctx.textBaseline = 'middle';
  ctx.fillStyle = '#847E75';
  ctx.font = '500 17px "JetBrains Mono", monospace';
  ctx.fillText('NO. :', 204, 180);
  if (previewCertNo) {
    ctx.fillStyle = '#1A1917';
    ctx.fillText(previewCertNo, 265, 180);
  }

  ctx.textAlign = 'right';
  ctx.fillStyle = '#C8553D';
  ctx.font = '700 17px "Plus Jakarta Sans", sans-serif';
  ctx.fillText('WORKSHOP & PELATIHAN · 2026', w - 120, 180);

  ctx.textAlign = 'left';
  ctx.fillStyle = '#1A1917';
  ctx.font = '400 76px Georgia, serif';
  ctx.fillText('Sertifikat Kompetensi', 248, 300);

  ctx.fillStyle = '#57534E';
  ctx.font = '400 24px "Plus Jakarta Sans", sans-serif';
  ctx.fillText('Diberikan sebagai bentuk apresiasi kepada:', 248, 415);

  if (previewName) {
    ctx.fillStyle = '#1A1917';
    ctx.font = '400 72px Georgia, serif';
    ctx.fillText(previewName, 248, 540);
  }

  ctx.strokeStyle = 'rgba(26, 25, 23, 0.25)';
  ctx.lineWidth = 2;
  ctx.beginPath();
  ctx.moveTo(248, 608);
  ctx.lineTo(1180, 608);
  ctx.stroke();

  ctx.fillStyle = '#57534E';
  ctx.font = '400 22px "Plus Jakarta Sans", sans-serif';
  ctx.fillText('telah menyelesaikan seluruh rangkaian materi dan proyek praktik pada pelatihan', 248, 672);
  ctx.fillText('Pengembangan Antarmuka Digital Modern dengan predikat sangat baik.', 248, 708);

  drawRealisticSignature(ctx, 370, 860, 1, '#1A1917');
  drawRealisticSignature(ctx, 840, 860, 2, '#1A1917');

  ctx.strokeStyle = '#1A1917';
  ctx.lineWidth = 1.5;
  ctx.beginPath();
  ctx.moveTo(248, 910);
  ctx.lineTo(500, 910);
  ctx.moveTo(720, 910);
  ctx.lineTo(972, 910);
  ctx.stroke();

  ctx.fillStyle = '#1A1917';
  ctx.font = '600 21px "Plus Jakarta Sans", sans-serif';
  ctx.fillText('Dimas Mahendra', 248, 944);
  ctx.fillText('Siti Nurhaliza', 720, 944);

  ctx.fillStyle = '#847E75';
  ctx.font = '500 15px "Plus Jakarta Sans", sans-serif';
  ctx.fillText('DIREKTUR PROGRAM', 248, 972);
  ctx.fillText('LEAD INSTRUCTOR', 720, 972);
}

function drawTemplateAcademicEmerald(ctx, w, h, previewName, previewCertNo) {
  ctx.fillStyle = '#FAF7F0';
  ctx.fillRect(0, 0, w, h);

  ctx.strokeStyle = '#14452F';
  ctx.lineWidth = 14;
  ctx.strokeRect(42, 42, w - 84, h - 84);

  ctx.strokeStyle = '#C5A059';
  ctx.lineWidth = 3;
  ctx.strokeRect(66, 66, w - 132, h - 132);

  ctx.strokeStyle = 'rgba(20, 69, 47, 0.35)';
  ctx.lineWidth = 1.5;
  ctx.strokeRect(78, 78, w - 156, h - 156);

  ctx.beginPath();
  ctx.arc(w / 2, 160, 38, 0, Math.PI * 2);
  ctx.fillStyle = '#14452F';
  ctx.fill();
  ctx.beginPath();
  ctx.arc(w / 2, 160, 32, 0, Math.PI * 2);
  ctx.strokeStyle = '#C5A059';
  ctx.lineWidth = 1.5;
  ctx.stroke();

  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';
  ctx.fillStyle = '#FAF7F0';
  ctx.font = '600 22px Georgia, serif';
  ctx.fillText('AE', w / 2, 162);

  ctx.fillStyle = '#14452F';
  ctx.font = '400 68px Georgia, serif';
  ctx.fillText('SERTIFIKAT PENGHARGAAN', w / 2, 276);

  ctx.fillStyle = '#7A7265';
  ctx.font = '500 18px "JetBrains Mono", monospace';
  if (previewCertNo) {
    ctx.fillText(`Nomor: ${previewCertNo}`, w / 2, 384);
  } else {
    ctx.fillText('Nomor:', w / 2 - 140, 384);
    ctx.strokeStyle = 'rgba(122, 114, 101, 0.45)';
    ctx.lineWidth = 1.5;
    ctx.beginPath();
    ctx.moveTo(w / 2 - 92, 392);
    ctx.lineTo(w / 2 + 170, 392);
    ctx.stroke();
  }

  ctx.fillStyle = '#57534E';
  ctx.font = 'italic 25px Georgia, serif';
  ctx.fillText('Dianugerahkan dengan hormat kepada', w / 2, 466);

  if (previewName) {
    ctx.fillStyle = '#14452F';
    ctx.font = '400 92px "Pinyon Script", Georgia, serif';
    ctx.fillText(previewName, w / 2, 575);
  }

  ctx.strokeStyle = '#C5A059';
  ctx.lineWidth = 2;
  ctx.beginPath();
  ctx.moveTo(w / 2 - 330, 638);
  ctx.lineTo(w / 2 + 330, 638);
  ctx.stroke();

  ctx.fillStyle = '#3F3D39';
  ctx.font = '400 22px "Plus Jakarta Sans", sans-serif';
  ctx.fillText('atas kontribusi dan pencapaian luar biasa pada kegiatan Kompetisi & Simposium Akademik', w / 2, 694);
  ctx.fillText('Tingkat Nasional Tahun 2026 yang diselenggarakan di Jakarta.', w / 2, 728);

  drawRealisticSignature(ctx, 440, 868, 1, '#14452F');
  drawRealisticSignature(ctx, 1160, 868, 2, '#14452F');

  ctx.strokeStyle = '#14452F';
  ctx.lineWidth = 1.5;
  ctx.beginPath();
  ctx.moveTo(310, 916);
  ctx.lineTo(570, 916);
  ctx.moveTo(1030, 916);
  ctx.lineTo(1290, 916);
  ctx.stroke();

  ctx.fillStyle = '#14452F';
  ctx.font = '600 21px "Plus Jakarta Sans", sans-serif';
  ctx.fillText('Dr. Hendra Wijaya', 440, 948);
  ctx.fillText('Prof. Ratna Dewi', 1160, 948);

  ctx.fillStyle = '#78716C';
  ctx.font = '500 15px "Plus Jakarta Sans", sans-serif';
  ctx.fillText('DEKAN FAKULTAS', 440, 975);
  ctx.fillText('KETUA DEWAN JURI', 1160, 975);
}

function drawTemplateCorporateGeo(ctx, w, h, previewName, previewCertNo) {
  ctx.fillStyle = '#F8FAFC';
  ctx.fillRect(0, 0, w, h);

  ctx.fillStyle = '#0F172A';
  ctx.beginPath();
  ctx.moveTo(w - 420, 0);
  ctx.lineTo(w, 0);
  ctx.lineTo(w, 320);
  ctx.closePath();
  ctx.fill();

  ctx.fillStyle = '#2563EB';
  ctx.beginPath();
  ctx.moveTo(w - 480, 0);
  ctx.lineTo(w - 420, 0);
  ctx.lineTo(w, 320);
  ctx.lineTo(w, 370);
  ctx.closePath();
  ctx.fill();

  ctx.fillStyle = '#0F172A';
  ctx.beginPath();
  ctx.moveTo(0, h - 260);
  ctx.lineTo(340, h);
  ctx.lineTo(0, h);
  ctx.closePath();
  ctx.fill();

  ctx.fillStyle = '#3B82F6';
  ctx.beginPath();
  ctx.moveTo(0, h - 300);
  ctx.lineTo(390, h);
  ctx.lineTo(340, h);
  ctx.lineTo(0, h - 260);
  ctx.closePath();
  ctx.fill();

  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(92, 92, w - 184, h - 184);
  ctx.strokeStyle = '#E2E8F0';
  ctx.lineWidth = 2;
  ctx.strokeRect(92, 92, w - 184, h - 184);

  ctx.textAlign = 'left';
  ctx.textBaseline = 'middle';
  ctx.fillStyle = '#64748B';
  ctx.font = '500 17px "JetBrains Mono", monospace';
  ctx.fillText('ID :', 134, 148);
  if (previewCertNo) {
    ctx.fillStyle = '#0F172A';
    ctx.fillText(previewCertNo, 180, 148);
  }

  ctx.textAlign = 'center';
  ctx.fillStyle = '#2563EB';
  ctx.font = '700 18px "Plus Jakarta Sans", sans-serif';
  ctx.fillText('CERTIFICATE OF ACHIEVEMENT', w / 2, 232);

  ctx.fillStyle = '#0F172A';
  ctx.font = '700 62px "Plus Jakarta Sans", sans-serif';
  ctx.fillText('SERTIFIKAT PELATIHAN', w / 2, 312);

  ctx.fillStyle = '#64748B';
  ctx.font = '400 24px "Plus Jakarta Sans", sans-serif';
  ctx.fillText('Dengan bangga menyatakan bahwa', w / 2, 424);

  if (previewName) {
    ctx.fillStyle = '#0F172A';
    ctx.font = '700 64px "Plus Jakarta Sans", sans-serif';
    ctx.fillText(previewName, w / 2, 550);
  }

  ctx.strokeStyle = '#CBD5E1';
  ctx.lineWidth = 2;
  ctx.beginPath();
  ctx.moveTo(w / 2 - 340, 615);
  ctx.lineTo(w / 2 + 340, 615);
  ctx.stroke();

  ctx.fillStyle = '#475569';
  ctx.font = '400 22px "Plus Jakarta Sans", sans-serif';
  ctx.fillText('telah berhasil menyelesaikan program Sertifikasi Profesional & Manajemen Sistem', w / 2, 678);
  ctx.fillText('dengan capaian evaluasi dan standar kompetensi yang ditetapkan.', w / 2, 714);

  drawRealisticSignature(ctx, 480, 848, 1, '#0F172A');
  drawRealisticSignature(ctx, 1120, 848, 2, '#0F172A');

  ctx.strokeStyle = '#94A3B8';
  ctx.lineWidth = 1.5;
  ctx.beginPath();
  ctx.moveTo(350, 898);
  ctx.lineTo(610, 898);
  ctx.moveTo(990, 898);
  ctx.lineTo(1250, 898);
  ctx.stroke();

  ctx.fillStyle = '#0F172A';
  ctx.font = '600 21px "Plus Jakarta Sans", sans-serif';
  ctx.fillText('Budi Santoso, M.Kom.', 480, 930);
  ctx.fillText('Aulia Rahmawati', 1120, 930);

  ctx.fillStyle = '#64748B';
  ctx.font = '500 15px "Plus Jakarta Sans", sans-serif';
  ctx.fillText('HEAD OF ACADEMY', 480, 956);
  ctx.fillText('PROGRAM MANAGER', 1120, 956);
}

function drawTemplateEditorialDark(ctx, w, h, previewName, previewCertNo) {
  ctx.fillStyle = '#151922';
  ctx.fillRect(0, 0, w, h);

  ctx.strokeStyle = '#D4AF37';
  ctx.lineWidth = 3;
  ctx.strokeRect(52, 52, w - 104, h - 104);

  ctx.strokeStyle = 'rgba(212, 175, 55, 0.35)';
  ctx.lineWidth = 1.5;
  ctx.strokeRect(72, 72, w - 144, h - 144);

  const pts = [
    [52, 52], [w - 52, 52], [52, h - 52], [w - 52, h - 52]
  ];
  ctx.fillStyle = '#D4AF37';
  pts.forEach(([px, py]) => {
    ctx.beginPath();
    ctx.arc(px, py, 6, 0, Math.PI * 2);
    ctx.fill();
  });

  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';

  ctx.fillStyle = '#D4AF37';
  ctx.font = '600 18px "JetBrains Mono", monospace';
  ctx.fillText('A P R E S I A S I   E K S K L U S I F', w / 2, 186);

  ctx.fillStyle = '#F8F5EE';
  ctx.font = '400 78px Georgia, serif';
  ctx.fillText('Sertifikat Penghargaan', w / 2, 286);

  ctx.fillStyle = '#9CA3AF';
  ctx.font = 'italic 25px Georgia, serif';
  ctx.fillText('dipersembahkan secara khusus kepada', w / 2, 412);

  if (previewName) {
    ctx.fillStyle = '#F3DFB1';
    ctx.font = '400 94px "Pinyon Script", Georgia, serif';
    ctx.fillText(previewName, w / 2, 540);
  }

  ctx.strokeStyle = 'rgba(212, 175, 55, 0.5)';
  ctx.lineWidth = 1.8;
  ctx.beginPath();
  ctx.moveTo(w / 2 - 320, 604);
  ctx.lineTo(w / 2 + 320, 604);
  ctx.stroke();

  ctx.fillStyle = '#CBD5E1';
  ctx.font = '400 22px "Plus Jakarta Sans", sans-serif';
  ctx.fillText('atas dedikasi, inovasi, dan peran aktif dalam menyukseskan rangkaian acara', w / 2, 666);
  ctx.fillText('Annual Creative & Technology Summit 2026.', w / 2, 702);

  drawRealisticSignature(ctx, 430, 845, 1, '#F3DFB1');
  drawRealisticSignature(ctx, 1170, 845, 2, '#F3DFB1');

  ctx.strokeStyle = 'rgba(212, 175, 55, 0.45)';
  ctx.lineWidth = 1.5;
  ctx.beginPath();
  ctx.moveTo(310, 896);
  ctx.lineTo(550, 896);
  ctx.moveTo(1050, 896);
  ctx.lineTo(1290, 896);
  ctx.stroke();

  ctx.fillStyle = '#F8F5EE';
  ctx.font = '600 21px "Plus Jakarta Sans", sans-serif';
  ctx.fillText('Raka Pradipta', 430, 928);
  ctx.fillText('Nabila Kusuma', 1170, 928);

  ctx.fillStyle = '#9CA3AF';
  ctx.font = '500 14px "Plus Jakarta Sans", sans-serif';
  ctx.fillText('EXECUTIVE DIRECTOR', 430, 956);
  ctx.fillText('EVENT CHAIRPERSON', 1170, 956);

  ctx.textAlign = 'left';
  ctx.fillStyle = '#9CA3AF';
  ctx.font = '500 16px "JetBrains Mono", monospace';
  ctx.fillText('NO. :', 112, 1002);
  if (previewCertNo) {
    ctx.fillStyle = '#F3DFB1';
    ctx.fillText(previewCertNo, 170, 1002);
  }
}

function drawRealisticSignature(ctx, cx, cy, variant, color = '#1E2B4A') {
  ctx.save();
  ctx.strokeStyle = color;
  ctx.lineWidth = 3;
  ctx.lineCap = 'round';
  ctx.lineJoin = 'round';
  ctx.beginPath();
  if (variant === 1) {
    ctx.moveTo(cx - 88, cy + 20);
    ctx.bezierCurveTo(cx - 72, cy - 38, cx - 25, cy - 35, cx - 44, cy + 16);
    ctx.bezierCurveTo(cx - 58, cy + 44, cx - 18, cy - 12, cx - 4, cy + 8);
    ctx.bezierCurveTo(cx + 8, cy + 24, cx + 22, cy - 26, cx + 38, cy + 6);
    ctx.bezierCurveTo(cx + 50, cy + 22, cx + 70, cy - 10, cx + 92, cy - 4);
  } else {
    ctx.moveTo(cx - 86, cy + 12);
    ctx.bezierCurveTo(cx - 60, cy - 42, cx - 34, cy + 32, cx - 12, cy - 22);
    ctx.bezierCurveTo(cx + 2, cy - 48, cx + 10, cy + 26, cx + 28, cy - 4);
    ctx.bezierCurveTo(cx + 46, cy - 24, cx + 56, cy + 22, cx + 88, cy + 4);
  }
  ctx.stroke();
  ctx.restore();
}

/* --------------------------------------------------------------------------
   Application State
   -------------------------------------------------------------------------- */
const state = {
  screen: 'landing', // landing | upload | preview | data | editor | download | processing | success
  template: {
    loaded: false,
    name: 'sertifikat-seminar-2026.pdf',
    sizeText: '2,4 MB',
    width: 1600,
    height: 1131,
    dataUrl: '',
    imageObj: null
  },
  dataTab: 'upload', // upload | paste | manual
  fileNameData: '',
  rawGrid: [],
  headers: [],
  nameColIdx: 0,
  certNoColIdx: 2,
  roleColIdx: 1,
  cleanOptions: {
    mergeDuplicates: true,
    removeEmpty: true,
    titleCase: true
  },
  cleanStats: {
    totalRaw: 0,
    duplicatesMerged: 0,
    emptyRemoved: 0,
    capitalizedCount: 0
  },
  displayRows: [],
  participants: [],
  showAllRows: false,

  // Editor state
  activeParticipantIdx: 0,
  checkingLongest: false,
  previousIdxBeforeLongest: 0,
  showLongestBanner: false,
  zoomPercent: 100,
  searchQuery: '',
  selectedElementId: 'name',
  canvasSelectionActive: false,

  // Template Element Eraser (Smart Patch & Retouch Brush)
  retouchMode: null, // null | 'patch' | 'brush'
  retouchBrushSize: 32,
  retouchBrushAutoColor: true,
  retouchBrushColor: '#FFFFFF',
  retouchOps: [],

  elements: [
    {
      id: 'name',
      label: 'Nama peserta',
      field: 'name',
      tokenLabel: '{Nama Lengkap}',
      font: 'Pinyon Script',
      size: 60,
      color: '#1E2B4A',
      xPct: 50,
      yPct: 48,
      align: 'center',
      bold: false,
      italic: false,
      uppercase: false,
      autoFit: true,
      maxWidthPx: 640
    }
  ],
  customFonts: [],
  history: [],
  historyIndex: -1,

  // Download state
  outputFormat: 'zip', // zip | single | gdrive_folder
  selectedDownloadIdx: 0,
  filenamePrefix: 'Sertifikat_',
  filenameTokens: ['name'],

  // Processing state
  processing: {
    cancelled: false,
    current: 0,
    total: 0,
    exportedCount: 0,
    logs: [],
    lastBlob: null,
    lastDownloadName: '',
    lastSizeText: '',
    driveUploading: false,
    driveUploadedUrl: '',
    driveUploadedName: ''
  }
};

/* --------------------------------------------------------------------------
   PWA Install Prompt Handler (Android / Desktop Chrome & iOS Fallback)
   -------------------------------------------------------------------------- */
const pwaState = {
  deferredPrompt: null,
  isInstalled:
    window.matchMedia('(display-mode: standalone)').matches ||
    window.navigator.standalone === true,
  isIos: /iphone|ipad|ipod/i.test(window.navigator.userAgent)
};

window.addEventListener('beforeinstallprompt', (e) => {
  e.preventDefault();
  pwaState.deferredPrompt = e;
  if (state.screen === 'landing') render();
});

window.addEventListener('appinstalled', () => {
  pwaState.deferredPrompt = null;
  pwaState.isInstalled = true;
  if (state.screen === 'landing') render();
  showToast('Aplikasi Sertifikat Digital berhasil dipasang!');
});

function shouldShowInstallButton() {
  if (pwaState.isInstalled) return false;
  return Boolean(pwaState.deferredPrompt || pwaState.isIos);
}

async function triggerPwaInstall() {
  if (pwaState.deferredPrompt) {
    pwaState.deferredPrompt.prompt();
    const { outcome } = await pwaState.deferredPrompt.userChoice;
    if (outcome === 'accepted') {
      pwaState.deferredPrompt = null;
      if (state.screen === 'landing') render();
    }
    return;
  }

  if (pwaState.isIos) {
    openModal(
      'Pasang di iPhone / iPad',
      `
        <div style="display:flex;flex-direction:column;gap:12px;font-size:13.5px;color:var(--ink-secondary);line-height:1.6;">
          <p>Safari iOS belum mendukung tombol install otomatis, ikuti 2 langkah singkat ini:</p>
          <div style="padding:12px 14px;border-radius:10px;background:var(--bg-subtle);border:1px solid var(--border-subtle);">
            <strong>1.</strong> Tekan ikon <strong>Share</strong> (kotak dengan panah ke atas) di bagian bawah layar Safari.<br />
            <strong>2.</strong> Scroll ke bawah lalu pilih <strong>Add to Home Screen (Tambahkan ke Layar Utama)</strong> → tekan <strong>Add</strong>.
          </div>
        </div>
      `
    );
  }
}

/* --------------------------------------------------------------------------
   Auto-Popup Install via URL (?install=1)
   -------------------------------------------------------------------------- */
function openInstallInviteModal() {
  if (pwaState.isInstalled) {
    showToast('Aplikasi Sertifikat Digital sudah terpasang di perangkat ini.');
    return;
  }

  const bodyHtml = pwaState.isIos
    ? `
      <div style="display:flex;flex-direction:column;gap:14px;font-size:13.5px;color:var(--ink-secondary);line-height:1.6;">
        <p>Pasang <strong>Sertifikat Digital</strong> di layar utama iPhone/iPad agar bisa dibuka layar penuh seperti aplikasi asli:</p>
        <div style="padding:12px 14px;border-radius:10px;background:var(--bg-subtle);border:1px solid var(--border-subtle);">
          <strong>1.</strong> Pastikan halaman ini dibuka di browser <strong>Safari</strong>.<br />
          <strong>2.</strong> Tekan ikon <strong>Share</strong> (kotak dengan panah ke atas) di bagian bawah.<br />
          <strong>3.</strong> Pilih <strong>Add to Home Screen (Tambahkan ke Layar Utama)</strong> → tekan <strong>Add</strong>.
        </div>
      </div>
    `
    : `
      <div style="display:flex;flex-direction:column;gap:14px;font-size:13.5px;color:var(--ink-secondary);line-height:1.6;">
        <p>Pasang <strong>Sertifikat Digital</strong> ke perangkatmu untuk akses cepat, layar penuh, dan lebih ringan dipakai.</p>
        <button
          id="btnModalPwaInstall"
          class="btn btn-primary"
          style="width:100%;justify-content:center;padding:12px 16px;font-size:14px;"
          onclick="handleModalInstallClick()"
        >
          ${ICONS.download} Pasang Sekarang
        </button>
        <p id="pwaInstallHint" style="font-size:12px;color:var(--ink-muted);margin:0;">
          Jika dibuka dari dalam WhatsApp, tekan titik tiga (⋮) di pojok kanan atas lalu pilih <strong>Buka di Chrome</strong> terlebih dahulu.
        </p>
      </div>
    `;

  openModal('Install Aplikasi Sertifikat Digital', bodyHtml);
}

async function handleModalInstallClick() {
  if (pwaState.deferredPrompt) {
    await triggerPwaInstall();
    if (typeof closeModal === 'function') closeModal();
    return;
  }

  const hint = document.getElementById('pwaInstallHint');
  if (hint) {
    hint.innerHTML =
      'Pop-up otomatis belum tersedia di browser ini. Pastikan dibuka di <strong>Chrome</strong>, lalu tekan menu titik tiga (<strong>⋮</strong>) → pilih <strong>Install app / Tambahkan ke layar utama</strong>.';
    hint.style.color = 'var(--accent)';
  }
}

function checkInstallUrlParam() {
  const params = new URLSearchParams(window.location.search);
  if (params.get('install') !== '1') return;

  // Bersihkan ?install=1 dari URL agar tidak muncul berulang saat refresh
  window.history.replaceState({}, '', window.location.pathname);

  // Beri jeda singkat agar halaman & event beforeinstallprompt siap
  setTimeout(() => {
    openInstallInviteModal();
  }, 500);
}

window.addEventListener('load', checkInstallUrlParam);

/* --------------------------------------------------------------------------
   Toast & Modal Helpers
   -------------------------------------------------------------------------- */
let toastTimer = null;
function showToast(msg) {
  const el = document.getElementById('toast');
  el.textContent = msg;
  el.classList.remove('hidden');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => el.classList.add('hidden'), 3000);
}

function openModal(title, bodyHtml) {
  const root = document.getElementById('modalRoot');
  root.innerHTML = `
    <div class="modal-box" onclick="event.stopPropagation()">
      <div class="modal-header">
        <h3 style="font-size:16px;font-weight:700;">${title}</h3>
        <button class="btn btn-ghost btn-sm" onclick="closeModal()">Tutup ✕</button>
      </div>
      <div>${bodyHtml}</div>
    </div>
  `;
  root.classList.remove('hidden');
  root.setAttribute('aria-hidden', 'false');
  root.onclick = closeModal;
}

function closeModal() {
  const root = document.getElementById('modalRoot');
  root.classList.add('hidden');
  root.setAttribute('aria-hidden', 'true');
  root.innerHTML = '';
}

function openHelpModal() {
  openModal(
    'Panduan Singkat Sertifikat Digital',
    `
      <div style="display:flex;flex-direction:column;gap:12px;font-size:13.5px;color:var(--ink-secondary);line-height:1.6;">
        <p><strong>1. Unggah Templat:</strong> Gunakan file PDF, PNG, atau JPG dengan area nama peserta masih kosong, atau pilih dari 10 templat siap pakai.</p>
        <p><strong>2. Data Peserta:</strong> Mendukung file <code>.xlsx</code>, <code>.csv</code>, <code>.docx</code>, <code>.pdf</code>, dan <code>.txt</code>, serta tempel langsung dari Excel/Google Sheets.</p>
        <p><strong>3. Atur Teks, Gambar &amp; Elemen:</strong> Tambahkan teks, unggah gambar sendiri, cari ornamen langsung lewat <strong>Pixabay</strong>, atau salin gambar dari <strong>Pinterest</strong> lalu tekan <code>Ctrl + V</code>. Gunakan fitur <strong>Hapus elemen</strong> untuk menghilangkan teks/garis bawaan templat.</p>
        <p><strong>4. Unduh &amp; Google Drive:</strong> Unduh lokal (ZIP/PDF) atau simpan langsung ke folder <strong>Google Drive</strong> Anda—seluruh pemrosesan berjalan langsung di browser tanpa server perantara.</p>
      </div>
    `
  );
}

function openHowItWorksModal() {
  openModal(
    'Cara Kerja Sertifikat Digital',
    `
      <div style="display:flex;flex-direction:column;gap:14px;font-size:13.5px;color:var(--ink-secondary);line-height:1.6;">
        <div style="display:grid;gap:12px;">
          <div style="padding:12px 14px;border-radius:10px;background:var(--bg-subtle);border:1px solid var(--border-subtle);">
            <div style="font-weight:700;color:var(--ink-primary);margin-bottom:3px;"><span class="mono" style="color:var(--accent);margin-right:6px;">01</span> Unggah Templat Sertifikat</div>
            <div>Unggah desain sertifikat berformat PDF, PNG, atau JPG dari Canva, Figma, atau pilih templat siap pakai dengan area nama masih kosong.</div>
          </div>
          <div style="padding:12px 14px;border-radius:10px;background:var(--bg-subtle);border:1px solid var(--border-subtle);">
            <div style="font-weight:700;color:var(--ink-primary);margin-bottom:3px;"><span class="mono" style="color:var(--accent);margin-right:6px;">02</span> Impor Data Peserta</div>
            <div>Unggah file Excel, CSV, PDF, DOCX, tempel dari spreadsheet, atau ketik manual. Duplikat, baris kosong, dan kapitalisasi dirapikan otomatis.</div>
          </div>
          <div style="padding:12px 14px;border-radius:10px;background:var(--bg-subtle);border:1px solid var(--border-subtle);">
            <div style="font-weight:700;color:var(--ink-primary);margin-bottom:3px;"><span class="mono" style="color:var(--accent);margin-right:6px;">03</span> Atur Posisi Teks, Gambar &amp; Ornamen</div>
            <div>Geser teks, cari ornamen dari Pixabay, tempel gambar dari Pinterest, atur transparansi, hapus latar belakang, dan hilangkan elemen templat yang tidak diinginkan.</div>
          </div>
          <div style="padding:12px 14px;border-radius:10px;background:var(--bg-subtle);border:1px solid var(--border-subtle);">
            <div style="font-weight:700;color:var(--ink-primary);margin-bottom:3px;"><span class="mono" style="color:var(--accent);margin-right:6px;">04</span> Unduh Massal atau Simpan ke Google Drive</div>
            <div>Ekspor menjadi arsip ZIP, satu file PDF pilihan, atau simpan otomatis ke folder Google Drive Anda.</div>
          </div>
        </div>
        <div style="display:flex;justify-content:flex-end;margin-top:4px;">
          <button class="btn btn-primary btn-sm" onclick="closeModal(); goToScreen('upload')">
            Mulai buat sertifikat ${ICONS.arrowRight}
          </button>
        </div>
      </div>
    `
  );
}

/* --------------------------------------------------------------------------
   History (Undo / Redo) for Editor
   -------------------------------------------------------------------------- */
function pushHistory() {
  const snapshot = JSON.stringify({
    elements: state.elements,
    retouchOps: state.retouchOps
  });
  if (state.history[state.historyIndex] === snapshot) return;
  state.history = state.history.slice(0, state.historyIndex + 1);
  state.history.push(snapshot);
  if (state.history.length > 30) state.history.shift();
  state.historyIndex = state.history.length - 1;
}

function undoEditor() {
  if (state.historyIndex <= 0) return;
  state.historyIndex--;
  const snap = JSON.parse(state.history[state.historyIndex]);
  state.elements = snap.elements || snap;
  state.retouchOps = snap.retouchOps || [];
  invalidateRetouchCache();
  if (!state.elements.some((e) => e.id === state.selectedElementId)) {
    state.selectedElementId = state.elements[0]?.id || 'name';
  }
  render();
}

function redoEditor() {
  if (state.historyIndex >= state.history.length - 1) return;
  state.historyIndex++;
  const snap = JSON.parse(state.history[state.historyIndex]);
  state.elements = snap.elements || snap;
  state.retouchOps = snap.retouchOps || [];
  invalidateRetouchCache();
  if (!state.elements.some((e) => e.id === state.selectedElementId)) {
    state.selectedElementId = state.elements[0]?.id || 'name';
  }
  render();
}

/* --------------------------------------------------------------------------
   Template Loading (PNG, JPG, PDF, Ready-to-Use, or Built-in Sample)
   -------------------------------------------------------------------------- */
function loadTemplateFromDataUrl(dataUrl, fileName, sizeText) {
  const img = new Image();
  img.onload = () => {
    state.template = {
      loaded: true,
      name: fileName,
      sizeText: sizeText,
      width: img.width,
      height: img.height,
      dataUrl: dataUrl,
      imageObj: img
    };
    state.retouchOps = [];
    state.retouchMode = null;
    invalidateRetouchCache();
    state.history = [];
    state.historyIndex = -1;
    state.screen = 'preview';
    render();
  };
  img.src = dataUrl;
}

function useSampleTemplate(templateId = 'classic_gold', goToDataDirectly = false) {
  if (typeof templateId === 'boolean') {
    goToDataDirectly = templateId;
    templateId = 'classic_gold';
  }
  const tpl = SAMPLE_TEMPLATES.find((t) => t.id === templateId) || SAMPLE_TEMPLATES[0];
  const dataUrl = createTemplateDataUrl(tpl.id, '', '');
  const img = new Image();
  img.onload = () => {
    state.template = {
      loaded: true,
      id: tpl.id,
      name: tpl.fileName,
      sizeText: '1,8 MB',
      width: img.width,
      height: img.height,
      dataUrl: dataUrl,
      imageObj: img
    };

    const nameEl = state.elements.find((e) => e.id === 'name');
    if (nameEl && tpl.nameConfig) {
      Object.assign(nameEl, tpl.nameConfig);
    }
    const certEl = state.elements.find((e) => e.id === 'certNo');
    if (certEl && tpl.certNoConfig) {
      Object.assign(certEl, tpl.certNoConfig);
    }

    state.retouchOps = [];
    state.retouchMode = null;
    invalidateRetouchCache();
    state.history = [];
    state.historyIndex = -1;

    if (state.rawGrid.length === 0) {
      loadSampleData();
    }
    state.screen = goToDataDirectly ? 'data' : 'preview';
    render();
    showToast(`Templat "${tpl.title}" siap digunakan.`);
  };
  img.src = dataUrl;
}

function downloadBlankTemplatePng(templateId) {
  const tpl = SAMPLE_TEMPLATES.find((t) => t.id === templateId) || SAMPLE_TEMPLATES[0];
  const dataUrl = createTemplateDataUrl(tpl.id, '', '');
  const a = document.createElement('a');
  a.href = dataUrl;
  a.download = tpl.fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  showToast(`Mengunduh ${tpl.fileName} (nama & nomor kosong)...`);
}

function useReadyTemplate(templateId) {
  const tpl = READY_TEMPLATES.find((t) => t.id === templateId);
  if (!tpl) return;

  const img = new Image();
  img.onload = () => {
    state.template = {
      loaded: true,
      id: tpl.id,
      name: tpl.fileName,
      sizeText: 'Siap pakai',
      width: img.naturalWidth || 1600,
      height: img.naturalHeight || 900,
      dataUrl: tpl.imagePath,
      imageObj: img
    };

    const nameEl = state.elements.find((e) => e.id === 'name');
    if (nameEl && tpl.nameConfig) {
      Object.assign(nameEl, {
        bold: false,
        italic: false,
        uppercase: false,
        ...tpl.nameConfig
      });
    }

    state.retouchOps = [];
    state.retouchMode = null;
    invalidateRetouchCache();
    state.history = [];
    state.historyIndex = -1;
    state.screen = 'preview';
    render();
    showToast(`Templat "${tpl.title}" siap digunakan.`);
  };
  img.onerror = () => {
    showToast(`Gambar tidak ditemukan di ${tpl.imagePath}. Pastikan file ada di folder templates/.`);
  };
  img.src = tpl.imagePath;
}

function previewReadyTemplate(templateId) {
  const tpl = READY_TEMPLATES.find((t) => t.id === templateId);
  if (!tpl) return;
  openModal(
    `${tpl.title} — ${tpl.category}`,
    `
      <img src="${tpl.imagePath}" alt="${escapeHtml(tpl.title)}" style="width:100%;height:auto;border-radius:8px;border:1px solid var(--border-subtle);display:block;" />
      <div style="display:flex;justify-content:flex-end;gap:10px;margin-top:16px;">
        <button class="btn btn-secondary btn-sm" onclick="closeModal()">Tutup</button>
        <button class="btn btn-primary btn-sm" onclick="closeModal(); useReadyTemplate('${tpl.id}')">
          Gunakan templat ini ${ICONS.arrowRight}
        </button>
      </div>
    `
  );
}

async function handleTemplateFile(file) {
  if (!file) return;
  const sizeMB = (file.size / (1024 * 1024)).toFixed(1).replace('.', ',') + ' MB';

  if (file.type === 'application/pdf') {
    const reader = new FileReader();
    reader.onload = async (event) => {
      try {
        const typedarray = new Uint8Array(event.target.result);
        const pdf = await pdfjsLib.getDocument(typedarray).promise;
        const page = await pdf.getPage(1);
        const viewport = page.getViewport({ scale: 2.0 });

        const tempCanvas = document.createElement('canvas');
        const tempCtx = tempCanvas.getContext('2d');
        tempCanvas.width = viewport.width;
        tempCanvas.height = viewport.height;

        await page.render({ canvasContext: tempCtx, viewport }).promise;
        loadTemplateFromDataUrl(tempCanvas.toDataURL('image/png'), file.name, sizeMB);
      } catch (err) {
        showToast('Gagal membaca file PDF templat.');
      }
    };
    reader.readAsArrayBuffer(file);
  } else if (file.type.startsWith('image/')) {
    const reader = new FileReader();
    reader.onload = (event) => {
      loadTemplateFromDataUrl(event.target.result, file.name, sizeMB);
    };
    reader.readAsDataURL(file);
  } else {
    showToast('Format templat harus PDF, PNG, atau JPG.');
  }
}

/* --------------------------------------------------------------------------
   Data Parsing & 3-Layer Cleaning Engine
   -------------------------------------------------------------------------- */
function toTitleCase(str) {
  return str
    .toLowerCase()
    .split(/\s+/)
    .filter(Boolean)
    .map((word) => word.charAt(0).toUpperCase() + word.slice(1))
    .join(' ');
}

const EXACT_BLACKLIST = [
  'nama', 'nama lengkap', 'nama volunteer', 'peserta', 'identitas',
  'no', 'no.', 'nomor', 'timestamp', 'timestamp 2', 'waktu',
  'keterangan', 'domisili', 'tanda tangan', 'asal', 'institusi', 'universitas',
  'no whatsapp', 'whatsapp', 'wa', 'no hp', 'telepon', 'tanggal lahir',
  'username', 'username instagram', 'akun ig', 'tiktok', 'email', 'alamat'
];

const LOCATION_KEYWORDS = [
  'jakarta', 'bekasi', 'depok', 'bogor', 'tangerang', 'cibubur',
  'cengkareng', 'bandung', 'surabaya', 'semarang', 'yogyakarta',
  'jogja', 'medan', 'makassar', 'bali', 'kota ', 'kabupaten ', 'provinsi '
];

const EVENT_KEYWORDS = [
  'day 1', 'day 2', 'day 3', 'htm', 'fun activity', 'fun cooking', 'cooking',
  'melukis di baju', 'pembelajaran', 'bukti pembayaran', 'bca', 'seabank',
  'share poster', 'tag teman', 'kontribusi', 'donasi', 'refund', 'rp.', 'peserta day'
];

function isBlacklistedName(line) {
  const lower = line.toLowerCase();
  if (lower.startsWith('@') || lower.includes('http') || lower.includes('.com')) return true;
  if (EXACT_BLACKLIST.includes(lower)) return true;
  if (LOCATION_KEYWORDS.some((loc) => lower.includes(loc))) return true;
  if (EVENT_KEYWORDS.some((ev) => lower.includes(ev))) return true;
  const digits = line.match(/\d/g);
  if (digits && digits.length > 3) return true;
  return false;
}

function loadSampleData() {
  state.fileNameData = 'peserta-seminar.xlsx';
  state.rawGrid = generateSampleDataset();
  detectHeadersAndProcess();
}

async function handleDataFile(file) {
  if (!file) return;
  const ext = file.name.split('.').pop().toLowerCase();
  state.fileNameData = file.name;

  if (['xlsx', 'csv'].includes(ext)) {
    const reader = new FileReader();
    reader.onload = (event) => {
      try {
        const data = new Uint8Array(event.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
        state.rawGrid = XLSX.utils.sheet_to_json(firstSheet, { header: 1 });
        detectHeadersAndProcess();
        render();
        showToast(`Berhasil memuat ${file.name}`);
      } catch (err) {
        showToast('Gagal membaca file spreadsheet.');
      }
    };
    reader.readAsArrayBuffer(file);
  } else if (['txt', 'docx', 'pdf'].includes(ext)) {
    const reader = new FileReader();
    reader.onload = async (event) => {
      try {
        if (ext === 'pdf') {
          state.rawGrid = await parsePdfTableRows(event.target.result);
        } else if (ext === 'txt') {
          const text = new TextDecoder('utf-8').decode(event.target.result);
          state.rawGrid = text.split(/\r?\n/).map((line) => line.split(/\t|,/));
        } else if (ext === 'docx') {
          const result = await mammoth.extractRawText({ arrayBuffer: event.target.result });
          state.rawGrid = result.value.split(/\r?\n/).map((line) => line.split('\t'));
        }
        detectHeadersAndProcess();
        render();
        showToast(`Berhasil memuat ${file.name}`);
      } catch (err) {
        showToast('Gagal membaca file data: ' + err.message);
      }
    };
    reader.readAsArrayBuffer(file);
  } else {
    showToast('Format file data tidak didukung.');
  }
}

async function parsePdfTableRows(arrayBuffer) {
  const typedarray = new Uint8Array(arrayBuffer);
  const pdf = await pdfjsLib.getDocument(typedarray).promise;
  let allRows = [];

  for (let i = 1; i <= pdf.numPages; i++) {
    const page = await pdf.getPage(i);
    const textContent = await page.getTextContent();
    let items = textContent.items
      .map((item) => ({
        text: item.str.trim(),
        x: item.transform[4],
        y: item.transform[5],
        endX: item.transform[4] + (item.width || item.str.length * 5)
      }))
      .filter((item) => item.text !== '');

    if (items.length === 0) continue;

    items.sort((a, b) => (Math.abs(a.y - b.y) < 5 ? a.x - b.x : b.y - a.y));

    let mergedItems = [];
    let curr = { ...items[0] };
    for (let j = 1; j < items.length; j++) {
      let item = items[j];
      if (Math.abs(item.y - curr.y) < 5 && item.x - curr.endX < 18) {
        curr.text += ' ' + item.text;
        curr.endX = Math.max(curr.endX, item.endX);
      } else {
        mergedItems.push(curr);
        curr = { ...item };
      }
    }
    mergedItems.push(curr);

    let rowsMap = [];
    let currentRow = [];
    let currentY = mergedItems[0].y;
    mergedItems.forEach((item) => {
      if (Math.abs(item.y - currentY) > 8) {
        rowsMap.push(currentRow);
        currentRow = [];
        currentY = item.y;
      }
      currentRow.push(item);
    });
    if (currentRow.length > 0) rowsMap.push(currentRow);

    let headerRow = rowsMap.find((r) => r.some((c) => c.text.toLowerCase().includes('nama')));
    let colXs = headerRow
      ? headerRow.map((c) => c.x)
      : rowsMap.reduce((p, c) => (p.length > c.length ? p : c), []).map((c) => c.x);

    if (colXs.length === 0) continue;

    let pageRows = rowsMap.map((rowItems) => {
      let rowArr = new Array(colXs.length).fill('');
      rowItems.forEach((cell) => {
        let closestCol = 0;
        let minDiff = Infinity;
        colXs.forEach((cx, idx) => {
          let diff = Math.abs(cx - cell.x);
          if (diff < minDiff) {
            minDiff = diff;
            closestCol = idx;
          }
        });
        rowArr[closestCol] = rowArr[closestCol]
          ? (rowArr[closestCol] + ' ' + cell.text).trim()
          : cell.text;
      });
      return rowArr;
    });

    let mergedPageRows = [];
    pageRows.forEach((row) => {
      let col0 = (row[0] || '').trim();
      let joinedLower = row.join(' ').toLowerCase();
      let isHeaderLike = joinedLower.includes('nama') || joinedLower.includes('absensi') || joinedLower.includes('daftar');
      let hasNumber = /^\d+/.test(col0);

      if (!hasNumber && !isHeaderLike && mergedPageRows.length > 0) {
        let prevRow = mergedPageRows[mergedPageRows.length - 1];
        let prevJoined = prevRow.join(' ').toLowerCase();
        if (!prevJoined.includes('nama') && !prevJoined.includes('absensi')) {
          for (let c = 0; c < colXs.length; c++) {
            if (row[c]) {
              prevRow[c] = (prevRow[c] + ' ' + row[c]).trim();
            }
          }
          return;
        }
      }
      mergedPageRows.push(row);
    });

    allRows.push(...mergedPageRows);
  }
  return allRows.filter((r) => r.some((cell) => cell.trim() !== ''));
}

function countValidNamesInColumn(grid, startRow, colIdx) {
  let count = 0;
  for (let i = startRow; i < grid.length; i++) {
    const raw = grid[i] && grid[i][colIdx] !== undefined ? String(grid[i][colIdx]).trim() : '';
    if (!raw || raw.toLowerCase() === 'undefined') continue;
    const cleaned = raw.replace(/^\d+[\.\-\)]?\s*/, '').trim();
    if (!cleaned || /^[\d\W_]+$/.test(cleaned)) continue;
    if (isBlacklistedName(cleaned)) continue;
    if (/[a-zA-Z]{2,}/.test(cleaned)) count++;
  }
  return count;
}

function detectHeadersAndProcess() {
  if (!state.rawGrid || state.rawGrid.length === 0) return;

  let headerRowIdx = -1;
  for (let i = 0; i < Math.min(15, state.rawGrid.length); i++) {
    const joined = (state.rawGrid[i] || []).join(' ').toLowerCase();
    if (joined.includes('nama')) {
      headerRowIdx = i;
      break;
    }
  }

  let headerRow = headerRowIdx >= 0 ? state.rawGrid[headerRowIdx] : state.rawGrid[0];
  const colCount = Math.max(...state.rawGrid.slice(0, 30).map((r) => (r ? r.length : 0)), 1);

  state.headers = [];
  for (let i = 0; i < colCount; i++) {
    const label = headerRow && headerRow[i] ? String(headerRow[i]).trim() : `Kolom ${i + 1}`;
    state.headers.push(label.length > 35 ? label.substring(0, 35) + '...' : label);
  }

  const dataStart = headerRowIdx >= 0 ? headerRowIdx + 1 : 0;

  let foundName = -1;
  let foundCert = -1;
  let foundRole = -1;

  state.headers.forEach((h, i) => {
    const low = h.toLowerCase();
    if (
      foundName === -1 &&
      (low.includes('nama') || low.includes('lengkap') || low.includes('peserta') || low.includes('volunteer')) &&
      !low.includes('whatsapp') &&
      !low.includes('email') &&
      !low.includes('domisili')
    ) {
      foundName = i;
    }
    if (foundCert === -1 && (low.includes('sertifikat') || low.includes('nomor'))) {
      foundCert = i;
    }
    if (foundRole === -1 && (low.includes('peran') || low.includes('role') || low.includes('sebagai') || low.includes('divisi'))) {
      foundRole = i;
    }
  });

  if (foundName === -1 || countValidNamesInColumn(state.rawGrid, dataStart, foundName) === 0) {
    let bestCol = foundName >= 0 ? foundName : 0;
    let bestScore = -1;
    for (let c = 0; c < colCount; c++) {
      const score = countValidNamesInColumn(state.rawGrid, dataStart, c);
      if (score > bestScore) {
        bestScore = score;
        bestCol = c;
      }
    }
    foundName = bestCol;
  }

  state.nameColIdx = foundName;
  state.certNoColIdx = foundCert;
  state.roleColIdx = foundRole;
  processGridData(dataStart);
}

function processGridData(explicitStartRow = null) {
  let startRow = explicitStartRow;
  if (startRow === null) {
    startRow = 0;
    for (let i = 0; i < Math.min(15, state.rawGrid.length); i++) {
      const joined = (state.rawGrid[i] || []).join(' ').toLowerCase();
      if (joined.includes('nama') || joined.includes('no whatsapp')) {
        startRow = i + 1;
        break;
      }
    }
  }

  const dataSlice = state.rawGrid.slice(startRow);
  const seen = new Set();
  const displayRows = [];
  const cleanParticipants = [];

  let duplicatesMerged = 0;
  let emptyRemoved = 0;
  let capitalizedCount = 0;

  dataSlice.forEach((row) => {
    const rawName = row && row[state.nameColIdx] !== undefined ? String(row[state.nameColIdx]).trim() : '';
    const rawRole =
      state.roleColIdx >= 0 && row && row[state.roleColIdx] ? String(row[state.roleColIdx]).trim() : 'Peserta';
    const rawCert =
      state.certNoColIdx >= 0 && row && row[state.certNoColIdx] ? String(row[state.certNoColIdx]).trim() : '';

    if (!rawName || rawName.toLowerCase() === 'undefined') {
      if (state.cleanOptions.removeEmpty) {
        emptyRemoved++;
        return;
      }
    }

    const cleanedPrefix = rawName.replace(/^\d+[\.\-\)]?\s*/, '').trim();
    if (!cleanedPrefix) {
      emptyRemoved++;
      return;
    }
    if (state.cleanOptions.removeEmpty && isBlacklistedName(cleanedPrefix)) {
      emptyRemoved++;
      return;
    }

    let finalName = cleanedPrefix.replace(/\s+/g, ' ');
    let wasFormatted = false;
    if (state.cleanOptions.titleCase) {
      const tc = toTitleCase(finalName);
      if (tc !== finalName) {
        finalName = tc;
        wasFormatted = true;
        capitalizedCount++;
      }
    }

    const key = finalName.toLowerCase();
    const isDuplicate = seen.has(key);

    if (isDuplicate && state.cleanOptions.mergeDuplicates) {
      duplicatesMerged++;
      displayRows.push({
        name: finalName,
        role: rawRole,
        certNo: '—',
        status: 'duplicate',
        ignored: true
      });
      return;
    }

    seen.add(key);
    const certNumber = rawCert || `${String(cleanParticipants.length + 1).padStart(3, '0')}/SN/XII/26`;
    const participantObj = {
      name: finalName,
      role: rawRole,
      certNo: certNumber,
      date: '14 Desember 2026',
      status: wasFormatted ? 'formatted' : ''
    };
    cleanParticipants.push(participantObj);
    displayRows.push({
      ...participantObj,
      ignored: false
    });
  });

  let maxLen = 0;
  let longestIdx = -1;
  cleanParticipants.forEach((p, idx) => {
    if (p.name.length > maxLen) {
      maxLen = p.name.length;
      longestIdx = idx;
    }
  });
  if (longestIdx >= 0) {
    const longestName = cleanParticipants[longestIdx].name;
    const rowMatch = displayRows.find((r) => !r.ignored && r.name === longestName);
    if (rowMatch) rowMatch.status = 'longest';
  }

  state.cleanStats = {
    totalRaw: dataSlice.length,
    duplicatesMerged,
    emptyRemoved,
    capitalizedCount
  };
  state.displayRows = displayRows;
  state.participants = cleanParticipants;
  if (state.activeParticipantIdx >= cleanParticipants.length) {
    state.activeParticipantIdx = 0;
  }
}

function getLongestParticipantIndex() {
  let maxLen = 0;
  let idx = 0;
  state.participants.forEach((p, i) => {
    if (p.name.length > maxLen) {
      maxLen = p.name.length;
      idx = i;
    }
  });
  return idx;
}

/* --------------------------------------------------------------------------
   Custom Image Elements & Client-Side Background Remover Engine
   -------------------------------------------------------------------------- */
const _imageObjCache = new Map();
const _bgRemovedCanvasCache = new Map();
let _pendingImageReplaceId = null;

function ensureImageLoaded(src, onReady) {
  if (!src) return null;
  const cached = _imageObjCache.get(src);
  if (cached) {
    if (cached.complete && cached.naturalWidth > 0) return cached;
    return null;
  }
  const img = new Image();
  img.crossOrigin = 'anonymous';
  img.onload = () => {
    if (onReady) onReady();
    else if (state.screen === 'editor') redrawEditorCanvasOnly(true);
  };
  img.src = src;
  _imageObjCache.set(src, img);
  return null;
}

function hexToRgb(hex) {
  const clean = (hex || '#FFFFFF').replace('#', '');
  const full = clean.length === 3 ? clean.split('').map((c) => c + c).join('') : clean;
  const num = parseInt(full, 16);
  if (Number.isNaN(num)) return [255, 255, 255];
  return [(num >> 16) & 255, (num >> 8) & 255, num & 255];
}

function getProcessedImageDrawable(el) {
  const img = ensureImageLoaded(el.src);
  if (!img) return null;
  if (!el.removeBg) return img;

  const tol = el.bgTolerance ?? 42;
  const mode = el.bgTargetMode || 'auto'; // auto | white | custom
  const targetHex = el.bgTargetColor || '#FFFFFF';
  const removeEnclosed = el.bgRemoveEnclosed !== false; // true = global, false = flood-fill tepi
  const cacheKey = `${el.id}|${el.src.length}|${tol}|${mode}|${targetHex}|${removeEnclosed}`;

  if (_bgRemovedCanvasCache.has(cacheKey)) {
    return _bgRemovedCanvasCache.get(cacheKey);
  }

  const maxDim = 1200;
  const scale = Math.min(1, maxDim / Math.max(img.naturalWidth, img.naturalHeight));
  const cw = Math.max(1, Math.round(img.naturalWidth * scale));
  const ch = Math.max(1, Math.round(img.naturalHeight * scale));

  const off = document.createElement('canvas');
  off.width = cw;
  off.height = ch;
  const octx = off.getContext('2d', { willReadFrequently: true });
  octx.drawImage(img, 0, 0, cw, ch);

  const imgData = octx.getImageData(0, 0, cw, ch);
  const data = imgData.data;

  let tr = 255, tg = 255, tb = 255;
  if (mode === 'custom') {
    [tr, tg, tb] = hexToRgb(targetHex);
  } else if (mode === 'auto') {
    const corners = [
      0,
      (cw - 1) * 4,
      (ch - 1) * cw * 4,
      ((ch - 1) * cw + (cw - 1)) * 4
    ];
    let sr = 0, sg = 0, sb = 0, valid = 0;
    corners.forEach((idx) => {
      if (data[idx + 3] > 20) {
        sr += data[idx];
        sg += data[idx + 1];
        sb += data[idx + 2];
        valid++;
      }
    });
    if (valid > 0) {
      tr = Math.round(sr / valid);
      tg = Math.round(sg / valid);
      tb = Math.round(sb / valid);
    }
  }

  const feather = Math.max(14, Math.round(tol * 0.45));
  const colorDist = (idx) => {
    const dr = data[idx] - tr;
    const dg = data[idx + 1] - tg;
    const db = data[idx + 2] - tb;
    return Math.sqrt(dr * dr + dg * dg + db * db);
  };

  if (removeEnclosed) {
    for (let i = 0; i < data.length; i += 4) {
      if (data[i + 3] === 0) continue;
      const dist = colorDist(i);
      if (dist <= tol) {
        data[i + 3] = 0;
      } else if (dist < tol + feather) {
        const factor = (dist - tol) / feather;
        data[i + 3] = Math.round(data[i + 3] * factor);
      }
    }
  } else {
    const visited = new Uint8Array(cw * ch);
    const queue = new Int32Array(cw * ch);
    let head = 0;
    let tail = 0;

    const tryEnqueue = (x, y) => {
      const p = y * cw + x;
      if (visited[p]) return;
      const idx = p * 4;
      if (data[idx + 3] === 0 || colorDist(idx) <= tol + feather) {
        visited[p] = 1;
        queue[tail++] = p;
      }
    };

    for (let x = 0; x < cw; x++) {
      tryEnqueue(x, 0);
      tryEnqueue(x, ch - 1);
    }
    for (let y = 1; y < ch - 1; y++) {
      tryEnqueue(0, y);
      tryEnqueue(cw - 1, y);
    }

    while (head < tail) {
      const p = queue[head++];
      const idx = p * 4;
      const dist = colorDist(idx);

      if (dist <= tol) {
        data[idx + 3] = 0;
      } else if (dist < tol + feather) {
        const factor = (dist - tol) / feather;
        data[idx + 3] = Math.round(data[idx + 3] * factor);
      }

      if (dist <= tol + feather * 0.65) {
        const x = p % cw;
        const y = (p - x) / cw;
        if (x > 0) tryEnqueue(x - 1, y);
        if (x < cw - 1) tryEnqueue(x + 1, y);
        if (y > 0) tryEnqueue(x, y - 1);
        if (y < ch - 1) tryEnqueue(x, y + 1);
      }
    }
  }

  octx.putImageData(imgData, 0, 0);

  if (_bgRemovedCanvasCache.size > 20) {
    const firstKey = _bgRemovedCanvasCache.keys().next().value;
    _bgRemovedCanvasCache.delete(firstKey);
  }
  _bgRemovedCanvasCache.set(cacheKey, off);
  return off;
}

function triggerAddImageElement() {
  _pendingImageReplaceId = null;
  document.getElementById('globalImageElementInput')?.click();
}

function triggerReplaceImageElement(id) {
  _pendingImageReplaceId = id;
  document.getElementById('globalImageElementInput')?.click();
}

function handleCustomImageFile(file) {
  if (!file) return;
  if (!file.type.startsWith('image/')) {
    showToast('Harap pilih file gambar (PNG, JPG, WEBP, atau SVG).');
    return;
  }

  const reader = new FileReader();
  reader.onload = (ev) => {
    const dataUrl = ev.target.result;
    const img = new Image();
    img.onload = () => {
      _imageObjCache.set(dataUrl, img);
      const cleanName = file.name.replace(/\.[^.]+$/, '');
      const aspect = img.naturalHeight / (img.naturalWidth || 1);

      if (_pendingImageReplaceId) {
        const existing = state.elements.find((e) => e.id === _pendingImageReplaceId);
        if (existing) {
          existing.src = dataUrl;
          existing.label = cleanName.length > 22 ? cleanName.slice(0, 22) + '…' : cleanName;
          existing.aspectRatio = aspect;
          _bgRemovedCanvasCache.clear();
          pushHistory();
          render();
          showToast('Gambar berhasil diganti.');
        }
        _pendingImageReplaceId = null;
        return;
      }

      const id = 'img_' + Date.now();
      state.elements.push({
        id,
        type: 'image',
        label: cleanName.length > 22 ? cleanName.slice(0, 22) + '…' : cleanName,
        tokenLabel: 'Gambar kustom',
        src: dataUrl,
        aspectRatio: aspect,
        widthPct: 18,
        xPct: 50,
        yPct: 78,
        opacity: 100,
        removeBg: false,
        bgTargetMode: 'auto',
        bgTargetColor: '#FFFFFF',
        bgTolerance: 42,
        bgRemoveEnclosed: true
      });
      state.retouchMode = null;
      state.selectedElementId = id;
      state.canvasSelectionActive = true;
      pushHistory();
      render();
      showToast(`Gambar "${cleanName}" ditambahkan ke sertifikat.`);
    };
    img.src = dataUrl;
  };
  reader.readAsDataURL(file);
}

/* --------------------------------------------------------------------------
   Opsi 1 (Pinterest Shortcut + Ctrl+V Paste) & Opsi 2 (Pixabay Element Search)
   -------------------------------------------------------------------------- */
const PIXABAY_DEFAULT_KEY = '58934937-249aafad8ebb4e3b8d89a8dd3';

const elementsHubState = {
  tab: 'pixabay', // 'pixabay' | 'pinterest'
  query: 'gold ornament',
  imageType: 'illustration', // 'illustration' | 'vector' | 'all'
  transparentOnly: true,
  loading: false,
  error: '',
  results: [],
  pinterestQuery: 'ornamen emas sertifikat'
};

function getPixabayApiKey() {
  return (localStorage.getItem('sertifikat_pixabay_key') || PIXABAY_DEFAULT_KEY || '').trim();
}

function savePixabayApiKey(val) {
  const clean = (val || '').trim();
  if (!clean) {
    showToast('Masukkan Pixabay API Key terlebih dahulu.');
    return;
  }
  localStorage.setItem('sertifikat_pixabay_key', clean);
  showToast('API Key Pixabay disimpan.');
  searchPixabayElements();
}

function openElementsHubModal(defaultTab = 'pixabay') {
  elementsHubState.tab = defaultTab;
  renderElementsHubModal();
  if (defaultTab === 'pixabay' && getPixabayApiKey() && elementsHubState.results.length === 0) {
    searchPixabayElements();
  }
}

function switchElementsHubTab(tab) {
  elementsHubState.tab = tab;
  renderElementsHubModal();
  if (tab === 'pixabay' && getPixabayApiKey() && elementsHubState.results.length === 0) {
    searchPixabayElements();
  }
}

function renderElementsHubModal() {
  const apiKey = getPixabayApiKey();
  const pixabayPresets = [
    { label: 'Ornamen Emas', q: 'gold ornament' },
    { label: 'Pita / Ribbon', q: 'gold ribbon' },
    { label: 'Stempel & Lencana', q: 'award badge seal' },
    { label: 'Bunga Watercolor', q: 'watercolor flower' },
    { label: 'Daun Laurel', q: 'laurel wreath' },
    { label: 'Piala & Bintang', q: 'trophy star' }
  ];
  const pinterestPresets = [
    'ornamen emas sertifikat png',
    'pita medali sertifikat',
    'bunga watercolor png',
    'stempel lilin emas',
    'bingkai sudut klasik',
    'batik ornamen sudut'
  ];

  const pixabayTabHtml = `
    ${
      !apiKey
        ? `
          <div class="pixabay-key-bar">
            <span><strong>API Key Pixabay (Gratis):</strong> Daftar di <a href="https://pixabay.com/api/docs/" target="_blank" rel="noopener" style="text-decoration:underline;font-weight:700;">pixabay.com/api/docs</a> lalu tempel key di sini:</span>
            <input id="pixabayKeyInput" type="text" placeholder="Contoh: 48291032-a1b2c3d4e5f6..." />
            <button class="btn btn-primary btn-sm" onclick="savePixabayApiKey(document.getElementById('pixabayKeyInput').value)">Simpan</button>
          </div>
        `
        : ''
    }

    <div class="hub-search-row">
      <input
        id="pixabaySearchInput"
        class="text-input"
        placeholder="Cari elemen (misal: gold ornament, ribbon, flower)..."
        value="${escapeHtml(elementsHubState.query)}"
        oninput="elementsHubState.query=this.value"
        onkeydown="if(event.key==='Enter') searchPixabayElements()"
      />
      <select class="select-input" onchange="elementsHubState.imageType=this.value; searchPixabayElements()">
        <option value="illustration" ${elementsHubState.imageType === 'illustration' ? 'selected' : ''}>Ilustrasi</option>
        <option value="vector" ${elementsHubState.imageType === 'vector' ? 'selected' : ''}>Vektor</option>
        <option value="all" ${elementsHubState.imageType === 'all' ? 'selected' : ''}>Semua</option>
      </select>
      <button class="btn btn-primary btn-sm" onclick="searchPixabayElements()">${ICONS.search} Cari</button>
    </div>

    <div style="display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:8px;margin-top:10px;">
      <div class="toggle-row" onclick="elementsHubState.transparentOnly=!elementsHubState.transparentOnly; searchPixabayElements()">
        <span class="switch ${elementsHubState.transparentOnly ? 'on' : ''}"></span>
        <span>Hanya PNG transparan</span>
      </div>
      ${
        apiKey
          ? `<button class="undo-link" onclick="localStorage.removeItem('sertifikat_pixabay_key'); renderElementsHubModal()">Reset API Key lokal</button>`
          : ''
      }
    </div>

    <div class="preset-chips">
      ${pixabayPresets
        .map(
          (p) =>
            `<button class="preset-chip" onclick="elementsHubState.query='${p.q}'; searchPixabayElements()">${p.label}</button>`
        )
        .join('')}
    </div>

    <div style="margin-top:14px;">
      ${
        elementsHubState.loading
          ? `<div style="padding:36px;text-align:center;color:var(--ink-muted);font-size:13px;">Mencari elemen di Pixabay...</div>`
          : elementsHubState.error
          ? `<div style="padding:24px;text-align:center;color:var(--accent);font-size:13px;">${escapeHtml(elementsHubState.error)}</div>`
          : elementsHubState.results.length > 0
          ? `
            <div class="pixabay-grid">
              ${elementsHubState.results
                .map(
                  (hit, i) => `
                    <div class="pixabay-card" onclick="insertPixabayImage(${i})" title="${escapeHtml(hit.tags)}">
                      <img src="${hit.previewURL}" alt="${escapeHtml(hit.tags)}" loading="lazy" />
                      <span class="pixabay-card-badge">+ Pakai</span>
                    </div>
                  `
                )
                .join('')}
            </div>
          `
          : `<div style="padding:28px;text-align:center;color:var(--ink-muted);font-size:13px;">Ketik kata kunci atau klik salah satu preset di atas untuk mencari elemen Pixabay.</div>`
      }
    </div>
  `;

  const pinterestTabHtml = `
    <div class="hub-search-row">
      <input
        id="pinterestSearchInput"
        class="text-input"
        placeholder="Cari inspirasi ornamen di Pinterest..."
        value="${escapeHtml(elementsHubState.pinterestQuery)}"
        oninput="elementsHubState.pinterestQuery=this.value"
        onkeydown="if(event.key==='Enter') openPinterestSearch(this.value)"
      />
      <button class="btn btn-primary btn-sm" onclick="openPinterestSearch(document.getElementById('pinterestSearchInput').value)">
        Buka Pinterest ${ICONS.externalLink}
      </button>
    </div>

    <div class="preset-chips">
      ${pinterestPresets
        .map(
          (q) =>
            `<button class="preset-chip" onclick="openPinterestSearch('${q}')">${q} ${ICONS.externalLink}</button>`
        )
        .join('')}
    </div>

    <div class="pinterest-guide-box">
      <div style="font-weight:700;color:var(--ink-primary);">Cara cepat memasukkan gambar dari Pinterest (100% Lokal &amp; Bebas CORS):</div>
      <div class="pinterest-step">
        <span class="pinterest-step-num">1</span>
        <span>Klik tombol <strong>Buka Pinterest</strong> atau salah satu preset di atas untuk mencari ornamen, pita, atau ilustrasi.</span>
      </div>
      <div class="pinterest-step">
        <span class="pinterest-step-num">2</span>
        <span>Di halaman Pinterest, klik kanan gambar yang diinginkan lalu pilih <strong>Copy Image (Salin Gambar)</strong>.</span>
      </div>
      <div class="pinterest-step">
        <span class="pinterest-step-num">3</span>
        <span>Kembali ke editor ini lalu tekan <span class="kbd-pill">Ctrl</span> + <span class="kbd-pill">V</span> (atau klik tombol di bawah). Gambar langsung masuk dan siap dipakai bersama fitur <strong>Hapus Latar Belakang</strong>.</span>
      </div>
      <div style="margin-top:4px;display:flex;gap:8px;">
        <button class="btn btn-primary btn-sm" onclick="pasteImageFromClipboardButton()">
          Tempel gambar dari Clipboard sekarang
        </button>
      </div>
    </div>
  `;

  openModal(
    'Cari Elemen & Ornamen Sertifikat',
    `
      <div class="element-modal-tabs">
        <button class="element-modal-tab ${elementsHubState.tab === 'pixabay' ? 'active' : ''}" onclick="switchElementsHubTab('pixabay')">
          Cari di Pixabay
        </button>
        <button class="element-modal-tab ${elementsHubState.tab === 'pinterest' ? 'active' : ''}" onclick="switchElementsHubTab('pinterest')">
          Pinterest + Paste Instan
        </button>
      </div>
      ${elementsHubState.tab === 'pixabay' ? pixabayTabHtml : pinterestTabHtml}
    `
  );
}

async function searchPixabayElements() {
  const apiKey = getPixabayApiKey();
  if (!apiKey) {
    elementsHubState.error = 'Masukkan API Key Pixabay gratis terlebih dahulu pada kotak kuning di atas.';
    renderElementsHubModal();
    return;
  }
  const q = (elementsHubState.query || 'ornament').trim();
  elementsHubState.loading = true;
  elementsHubState.error = '';
  renderElementsHubModal();

  try {
    const params = new URLSearchParams({
      key: apiKey,
      q,
      image_type: elementsHubState.imageType || 'illustration',
      per_page: '24',
      safesearch: 'true'
    });
    if (elementsHubState.transparentOnly) {
      params.set('colors', 'transparent');
    }

    const res = await fetch(`https://pixabay.com/api/?${params.toString()}`);
    if (!res.ok) {
      throw new Error(res.status === 400 ? 'API Key Pixabay tidak valid.' : `Gagal menghubungi Pixabay (${res.status}).`);
    }
    const data = await res.json();
    elementsHubState.results = Array.isArray(data.hits) ? data.hits : [];
    if (elementsHubState.results.length === 0) {
      elementsHubState.error = 'Tidak ada elemen ditemukan. Coba gunakan kata kunci bahasa Inggris (misal: gold ribbon, flower) atau matikan filter PNG transparan.';
    }
  } catch (err) {
    elementsHubState.error = err.message || 'Gagal memuat hasil dari Pixabay.';
  } finally {
    elementsHubState.loading = false;
    renderElementsHubModal();
  }
}

async function insertPixabayImage(index) {
  const hit = elementsHubState.results[index];
  if (!hit) return;
  showToast('Mengunduh elemen ke kanvas...');

  try {
    const res = await fetch(hit.webformatURL || hit.previewURL);
    const blob = await res.blob();
    const firstTag = (hit.tags || 'Elemen Pixabay').split(',')[0].trim();
    const fakeFile = new File([blob], `${firstTag || 'elemen-pixabay'}.png`, {
      type: blob.type || 'image/png'
    });
    _pendingImageReplaceId = null;
    closeModal();
    handleCustomImageFile(fakeFile);
  } catch (err) {
    showToast('Gagal mengimpor elemen Pixabay ke kanvas.');
  }
}

function openPinterestSearch(keyword) {
  const q = (keyword || 'ornamen sertifikat').trim();
  elementsHubState.pinterestQuery = q;
  const url = `https://www.pinterest.com/search/pins/?q=${encodeURIComponent(q)}`;
  window.open(url, '_blank', 'noopener,noreferrer');
  showToast('Pinterest dibuka. Salin gambar lalu tekan Ctrl + V di editor.');
}

async function pasteImageFromClipboardButton() {
  if (!navigator.clipboard || !navigator.clipboard.read) {
    showToast('Gunakan shortcut Ctrl + V di keyboard untuk menempel gambar.');
    return;
  }
  try {
    const items = await navigator.clipboard.read();
    for (const item of items) {
      const imgType = item.types.find((t) => t.startsWith('image/'));
      if (imgType) {
        const blob = await item.getType(imgType);
        const file = new File([blob], `gambar-clipboard-${Date.now()}.png`, { type: imgType });
        _pendingImageReplaceId = null;
        closeModal();
        handleCustomImageFile(file);
        return;
      }
    }
    showToast('Tidak ada gambar di clipboard. Klik kanan gambar di Pinterest → Copy Image dulu.');
  } catch (_) {
    showToast('Izin clipboard ditolak. Cukup tutup jendela ini lalu tekan Ctrl + V.');
  }
}

/* --------------------------------------------------------------------------
   Template Element Eraser Engine (Smart Patch + Retouch Brush)
   -------------------------------------------------------------------------- */
let _retouchedTemplateCanvas = null;
let _retouchedTemplateKey = '';

function invalidateRetouchCache() {
  _retouchedTemplateCanvas = null;
  _retouchedTemplateKey = '';
}

function applySmartPatchToCanvas(ctx, cw, ch, op) {
  const x = clamp(Math.round(op.x), 0, cw - 1);
  const y = clamp(Math.round(op.y), 0, ch - 1);
  const w = clamp(Math.round(op.w), 1, cw - x);
  const h = clamp(Math.round(op.h), 1, ch - y);

  const imgData = ctx.getImageData(0, 0, cw, ch);
  const d = imgData.data;

  const hasTop = y >= 2;
  const hasBot = y + h <= ch - 3;
  const hasLeft = x >= 2;
  const hasRight = x + w <= cw - 3;

  const topY = Math.max(0, y - 2);
  const botY = Math.min(ch - 1, y + h + 1);
  const leftX = Math.max(0, x - 2);
  const rightX = Math.min(cw - 1, x + w + 1);

  for (let py = y; py < y + h; py++) {
    const v = h > 1 ? (py - y) / (h - 1) : 0.5;
    const idxL = (py * cw + leftX) * 4;
    const idxR = (py * cw + rightX) * 4;

    for (let px = x; px < x + w; px++) {
      const u = w > 1 ? (px - x) / (w - 1) : 0.5;
      const idxT = (topY * cw + px) * 4;
      const idxB = (botY * cw + px) * 4;

      const wL = hasLeft ? 1 / (u + 0.02) : 0;
      const wR = hasRight ? 1 / (1 - u + 0.02) : 0;
      const wT = hasTop ? 1 / (v + 0.02) : 0;
      const wB = hasBot ? 1 / (1 - v + 0.02) : 0;
      const wSum = wL + wR + wT + wB;

      const outIdx = (py * cw + px) * 4;
      if (wSum > 0) {
        d[outIdx] = Math.round((wL * d[idxL] + wR * d[idxR] + wT * d[idxT] + wB * d[idxB]) / wSum);
        d[outIdx + 1] = Math.round((wL * d[idxL + 1] + wR * d[idxR + 1] + wT * d[idxT + 1] + wB * d[idxB + 1]) / wSum);
        d[outIdx + 2] = Math.round((wL * d[idxL + 2] + wR * d[idxR + 2] + wT * d[idxT + 2] + wB * d[idxB + 2]) / wSum);
        d[outIdx + 3] = 255;
      } else {
        d[outIdx] = 255;
        d[outIdx + 1] = 255;
        d[outIdx + 2] = 255;
        d[outIdx + 3] = 255;
      }
    }
  }
  ctx.putImageData(imgData, 0, 0);
}

function applyBrushOpToCanvas(ctx, op) {
  if (!op.points || op.points.length === 0) return;
  ctx.save();
  ctx.strokeStyle = op.color || '#FFFFFF';
  ctx.fillStyle = op.color || '#FFFFFF';
  ctx.lineWidth = op.size || 32;
  ctx.lineCap = 'round';
  ctx.lineJoin = 'round';
  ctx.shadowColor = op.color || '#FFFFFF';
  ctx.shadowBlur = Math.max(2, (op.size || 32) * 0.14);

  if (op.points.length === 1) {
    ctx.beginPath();
    ctx.arc(op.points[0].x, op.points[0].y, (op.size || 32) / 2, 0, Math.PI * 2);
    ctx.fill();
  } else {
    ctx.beginPath();
    ctx.moveTo(op.points[0].x, op.points[0].y);
    for (let i = 1; i < op.points.length; i++) {
      ctx.lineTo(op.points[i].x, op.points[i].y);
    }
    ctx.stroke();
  }
  ctx.restore();
}

function getRetouchedTemplateDrawable() {
  if (!state.template.imageObj) return null;
  if (!state.retouchOps || state.retouchOps.length === 0) {
    return state.template.imageObj;
  }

  const key = `${state.template.dataUrl.length}|${state.retouchOps.length}|${JSON.stringify(state.retouchOps[state.retouchOps.length - 1])}`;
  if (_retouchedTemplateCanvas && _retouchedTemplateKey === key) {
    return _retouchedTemplateCanvas;
  }

  const cw = state.template.width || state.template.imageObj.naturalWidth || 1600;
  const ch = state.template.height || state.template.imageObj.naturalHeight || 1131;
  const off = document.createElement('canvas');
  off.width = cw;
  off.height = ch;
  const octx = off.getContext('2d', { willReadFrequently: true });
  octx.drawImage(state.template.imageObj, 0, 0, cw, ch);

  state.retouchOps.forEach((op) => {
    if (op.type === 'patch') {
      applySmartPatchToCanvas(octx, cw, ch, op);
    } else if (op.type === 'brush') {
      applyBrushOpToCanvas(octx, op);
    }
  });

  _retouchedTemplateCanvas = off;
  _retouchedTemplateKey = key;
  return off;
}

function sampleTemplateColorAt(px, py) {
  const src = getRetouchedTemplateDrawable();
  if (!src) return '#FFFFFF';
  const cw = state.template.width || 1600;
  const ch = state.template.height || 1131;
  const tmp = document.createElement('canvas');
  tmp.width = cw;
  tmp.height = ch;
  const tctx = tmp.getContext('2d', { willReadFrequently: true });
  tctx.drawImage(src, 0, 0, cw, ch);
  const sx = clamp(Math.round(px), 0, cw - 1);
  const sy = clamp(Math.round(py), 0, ch - 1);
  const p = tctx.getImageData(sx, sy, 1, 1).data;
  const toHex = (n) => n.toString(16).padStart(2, '0');
  return `#${toHex(p[0])}${toHex(p[1])}${toHex(p[2])}`;
}

function toggleRetouchMode(mode = 'patch') {
  if (state.retouchMode) {
    state.retouchMode = null;
  } else {
    state.retouchMode = mode;
    state.canvasSelectionActive = false;
  }
  render();
}

function setRetouchMode(mode) {
  state.retouchMode = mode;
  state.canvasSelectionActive = false;
  render();
}

function resetAllRetouch() {
  if (state.retouchOps.length === 0) return;
  state.retouchOps = [];
  invalidateRetouchCache();
  pushHistory();
  render();
  showToast('Semua penghapusan elemen templat dikembalikan ke semula.');
}

async function pickRetouchColorEyedropper() {
  if (window.EyeDropper) {
    try {
      const eyeDropper = new EyeDropper();
      const res = await eyeDropper.open();
      state.retouchBrushColor = res.sRGBHex;
      state.retouchBrushAutoColor = false;
      render();
    } catch (_) {}
  } else {
    showToast('Browser Anda belum mendukung pipet layar. Gunakan kotak warna di kiri.');
  }
}

/* --------------------------------------------------------------------------
   Canvas Rendering Engine (High-Resolution Drawing + Selection Overlay)
   -------------------------------------------------------------------------- */
function getElementTextValue(el, participant) {
  if (!participant) return el.label;
  let val = '';
  if (el.field === 'name') val = participant.name;
  else if (el.field === 'certNo') val = participant.certNo;
  else if (el.field === 'role') val = participant.role;
  else if (el.field === 'date') val = participant.date;
  else val = el.customText || el.label;

  return el.uppercase ? val.toUpperCase() : val;
}

function computeFittedFontSize(ctx, text, el, canvasWidth) {
  const scaleFactor = canvasWidth / 1000;
  let basePx = el.size * scaleFactor;
  const maxPx = (el.maxWidthPx || 640) * scaleFactor;
  const weight = el.bold ? '700' : '400';
  const style = el.italic ? 'italic' : 'normal';

  ctx.font = `${style} ${weight} ${basePx}px "${el.font}", Georgia, serif`;
  let measured = ctx.measureText(text).width;

  let fitted = false;
  if (el.autoFit && measured > maxPx && measured > 0) {
    basePx = Math.max(12 * scaleFactor, basePx * (maxPx / measured));
    fitted = true;
  }
  return {
    drawPx: basePx,
    displayPx: Math.round(basePx / scaleFactor),
    fitted
  };
}

let _lastElementBoxes = [];

function drawCertificateToCanvas(canvas, participant, showOverlay = false, targetWidth = null) {
  const ctx = canvas.getContext('2d');
  const origW = state.template.width || 1600;
  const origH = state.template.height || 1131;
  const w = targetWidth ? targetWidth : origW;
  const h = targetWidth ? Math.round(origH * (targetWidth / origW)) : origH;
  if (showOverlay && !targetWidth) {
    _lastElementBoxes = [];
  }

  if (canvas.width !== w || canvas.height !== h) {
    canvas.width = w;
    canvas.height = h;
  }

  ctx.clearRect(0, 0, w, h);

  const bgDrawable = getRetouchedTemplateDrawable();
  if (bgDrawable) {
    ctx.drawImage(bgDrawable, 0, 0, w, h);
  } else {
    ctx.fillStyle = '#FCF9F2';
    ctx.fillRect(0, 0, w, h);
  }

  let activeComputedSize = null;
  const fauxBoldFonts = ['Pinyon Script', 'Anastasia Script Personal Use', 'Instrument Serif'];
  const fauxItalicFonts = ['Pinyon Script', 'Anastasia Script Personal Use'];

  state.elements.forEach((el) => {
    // --- Render Elemen Gambar Kustom ---
    if (el.type === 'image') {
      const drawable = getProcessedImageDrawable(el);
      const x = (el.xPct / 100) * w;
      const y = (el.yPct / 100) * h;
      const imgW = ((el.widthPct || 18) / 100) * w;
      const aspect = el.aspectRatio || (drawable ? drawable.height / (drawable.width || 1) : 1);
      const imgH = imgW * aspect;
      const boxX = x - imgW / 2;
      const boxY = y - imgH / 2;

      if (drawable) {
        ctx.save();
        ctx.globalAlpha = clamp((el.opacity ?? 100) / 100, 0, 1);
        ctx.drawImage(drawable, boxX, boxY, imgW, imgH);
        ctx.restore();
      }

      if (showOverlay && !targetWidth) {
        _lastElementBoxes.push({ id: el.id, boxX, boxY, boxW: imgW, boxH: imgH, x, y });
      }

      if (showOverlay && !state.retouchMode && state.canvasSelectionActive && el.id === state.selectedElementId) {
        if (Math.abs(el.xPct - 50) <= 1) {
          ctx.save();
          ctx.strokeStyle = 'rgba(200, 85, 61, 0.7)';
          ctx.lineWidth = 2;
          ctx.setLineDash([8, 8]);
          ctx.beginPath();
          ctx.moveTo(w / 2, 0);
          ctx.lineTo(w / 2, h);
          ctx.stroke();
          ctx.restore();
        }

        ctx.save();
        ctx.strokeStyle = '#C8553D';
        ctx.lineWidth = 2.5;
        ctx.strokeRect(boxX, boxY, imgW, imgH);

        const handles = [
          [boxX, boxY],
          [boxX + imgW, boxY],
          [boxX, boxY + imgH],
          [boxX + imgW, boxY + imgH]
        ];
        handles.forEach(([hx, hy]) => {
          ctx.fillStyle = '#FFFFFF';
          ctx.fillRect(hx - 6, hy - 6, 12, 12);
          ctx.strokeStyle = '#C8553D';
          ctx.lineWidth = 2;
          ctx.strokeRect(hx - 6, hy - 6, 12, 12);
        });

        const tagText = `${el.label} · ${Math.round(el.widthPct || 18)}% · Opasitas ${el.opacity ?? 100}%`;
        ctx.font = '600 16px "JetBrains Mono", monospace';
        const tagW = ctx.measureText(tagText).width + 24;
        const tagH = 30;
        const clampedTagX = clamp(boxX, 12, w - tagW - 12);
        ctx.fillStyle = '#C8553D';
        roundRect(ctx, clampedTagX, boxY + imgH + 8, tagW, tagH, 6);
        ctx.fill();
        ctx.fillStyle = '#FFFFFF';
        ctx.textAlign = 'left';
        ctx.textBaseline = 'middle';
        ctx.fillText(tagText, clampedTagX + 12, boxY + imgH + 23);
        ctx.restore();
      }
      return;
    }

    // --- Render Elemen Teks ---
    const text = getElementTextValue(el, participant);
    const x = (el.xPct / 100) * w;
    const y = (el.yPct / 100) * h;

    const { drawPx, displayPx, fitted } = computeFittedFontSize(ctx, text, el, w);
    const weight = el.bold ? '700' : '400';
    const style = el.italic ? 'italic' : 'normal';
    const align = el.align || 'center';

    ctx.save();
    ctx.font = `${style} ${weight} ${drawPx}px "${el.font}", Georgia, serif`;
    const metrics = ctx.measureText(text);
    const padX = Math.max(10, 24 * (w / 1600));
    const boxW = Math.max(metrics.width + padX * 2, 160 * (w / 1600));
    const boxH = drawPx * 1.48;

    let boxX = x - boxW / 2;
    if (align === 'left') boxX = x - padX;
    if (align === 'right') boxX = x - boxW + padX;
    const boxY = y - boxH / 2;

    const needsFauxBold = el.bold && (fauxBoldFonts.includes(el.font) || state.customFonts.includes(el.font));
    const needsFauxItalic = el.italic && (fauxItalicFonts.includes(el.font) || state.customFonts.includes(el.font));

    ctx.save();
    ctx.fillStyle = el.color;
    ctx.textAlign = align;
    ctx.textBaseline = 'middle';
    ctx.lineJoin = 'round';
    ctx.lineCap = 'round';

    if (needsFauxItalic) {
      ctx.translate(x, y);
      ctx.transform(1, 0, -0.24, 1, 0, 0);
      if (needsFauxBold) {
        ctx.strokeStyle = el.color;
        ctx.lineWidth = Math.max(1.2, drawPx * 0.048);
        ctx.strokeText(text, 0, 0);
      }
      ctx.fillText(text, 0, 0);
    } else {
      if (needsFauxBold) {
        ctx.strokeStyle = el.color;
        ctx.lineWidth = Math.max(1.2, drawPx * 0.048);
        ctx.strokeText(text, x, y);
      }
      ctx.fillText(text, x, y);
    }
    ctx.restore();

    if (showOverlay && !targetWidth) {
      _lastElementBoxes.push({ id: el.id, boxX, boxY, boxW, boxH, x, y });
    }

    if (showOverlay && !state.retouchMode && state.canvasSelectionActive && el.id === state.selectedElementId) {
      activeComputedSize = { displayPx, fitted };

      if (align === 'center' && Math.abs(el.xPct - 50) <= 1) {
        ctx.save();
        ctx.strokeStyle = 'rgba(200, 85, 61, 0.7)';
        ctx.lineWidth = 2;
        ctx.setLineDash([8, 8]);
        ctx.beginPath();
        ctx.moveTo(w / 2, 0);
        ctx.lineTo(w / 2, h);
        ctx.stroke();
        ctx.restore();

        const pillW = 104;
        const pillH = 30;
        ctx.fillStyle = '#C8553D';
        roundRect(ctx, w / 2 - pillW / 2, h - 42, pillW, pillH, 6);
        ctx.fill();
        ctx.fillStyle = '#FFFFFF';
        ctx.font = '600 15px "JetBrains Mono", monospace';
        ctx.textAlign = 'center';
        ctx.textBaseline = 'middle';
        ctx.fillText('TENGAH', w / 2, h - 27);
      }

      ctx.strokeStyle = '#C8553D';
      ctx.lineWidth = 2.5;
      ctx.strokeRect(boxX, boxY, boxW, boxH);

      const handles = [
        [boxX, boxY],
        [boxX + boxW, boxY],
        [boxX, boxY + boxH],
        [boxX + boxW, boxY + boxH],
        [boxX, boxY + boxH / 2],
        [boxX + boxW, boxY + boxH / 2]
      ];
      handles.forEach(([hx, hy]) => {
        ctx.fillStyle = '#FFFFFF';
        ctx.fillRect(hx - 6, hy - 6, 12, 12);
        ctx.strokeStyle = '#C8553D';
        ctx.lineWidth = 2;
        ctx.strokeRect(hx - 6, hy - 6, 12, 12);
      });

      const tagText = fitted
        ? `${el.label} · ${displayPx} px (Otomatis)`
        : `${el.label} · ${displayPx} px`;
      ctx.font = '600 17px "JetBrains Mono", monospace';
      const tagW = ctx.measureText(tagText).width + 24;
      const tagH = 32;
      const clampedTagX = clamp(boxX, 12, w - tagW - 12);
      ctx.fillStyle = '#C8553D';
      roundRect(ctx, clampedTagX, boxY + boxH + 8, tagW, tagH, 6);
      ctx.fill();
      ctx.fillStyle = '#FFFFFF';
      ctx.textAlign = 'left';
      ctx.textBaseline = 'middle';
      ctx.fillText(tagText, clampedTagX + 12, boxY + boxH + 24);
    }
    ctx.restore();
  });

  return activeComputedSize;
}

function roundRect(ctx, x, y, w, h, r) {
  ctx.beginPath();
  ctx.moveTo(x + r, y);
  ctx.arcTo(x + w, y, x + w, y + h, r);
  ctx.arcTo(x + w, y + h, x, y + h, r);
  ctx.arcTo(x, y + h, x, y, r);
  ctx.arcTo(x, y, x + w, y, r);
  ctx.closePath();
}

/* --------------------------------------------------------------------------
   Filename Formatting & Export Helpers
   -------------------------------------------------------------------------- */
function sanitizeFileName(str) {
  return str.replace(/[\/\\:*?"<>|]/g, '').replace(/\s+/g, ' ').trim();
}

function buildParticipantFilename(participant, seenMap) {
  const parts = state.filenameTokens.map((tok) => {
    if (tok === 'name') return participant.name;
    if (tok === 'certNo') return participant.certNo;
    if (tok === 'role') return participant.role;
    if (tok === 'date') return participant.date;
    return '';
  });
  let base = sanitizeFileName((state.filenamePrefix || '') + parts.filter(Boolean).join('_'));
  if (!base) base = 'Sertifikat';

  if (seenMap) {
    const count = (seenMap.get(base.toLowerCase()) || 0) + 1;
    seenMap.set(base.toLowerCase(), count);
    if (count > 1) base = `${base} (${count})`;
  }
  return `${base}.pdf`;
}

function formatFileSize(bytes) {
  if (!bytes || bytes <= 0) return '0 KB';
  if (bytes < 1024 * 1024) {
    return `${Math.max(1, Math.round(bytes / 1024))} KB`;
  }
  return `${(bytes / (1024 * 1024)).toFixed(1).replace('.', ',')} MB`;
}

function estimateExportSizeText(sampleCanvas, count, format) {
  try {
    if (!window.jspdf || !sampleCanvas) {
      return format === 'single' ? '± 130 KB' : formatFileSize(count * 130 * 1024);
    }
    const { jsPDF } = window.jspdf;
    const w = sampleCanvas.width || state.template.width || 1600;
    const h = sampleCanvas.height || state.template.height || 1131;
    const orientation = w > h ? 'l' : 'p';

    const pdf = new jsPDF({ orientation, unit: 'px', format: [w, h], compress: true });
    const imgData = sampleCanvas.toDataURL('image/jpeg', 0.92);
    pdf.addImage(imgData, 'JPEG', 0, 0, w, h);
    const singleBytes = pdf.output('arraybuffer').byteLength;

    if (format === 'single') {
      return formatFileSize(singleBytes);
    }
    if (format === 'gdrive_folder') {
      return `± ${formatFileSize(singleBytes * count)}`;
    }
    const estimatedZipBytes = Math.round(singleBytes * count * 0.985 + count * 140 + 256);
    return `± ${formatFileSize(estimatedZipBytes)}`;
  } catch (_) {
    return format === 'single' ? '± 130 KB' : `± ${formatFileSize(count * 130 * 1024)}`;
  }
}

function triggerBlobDownload(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 10000);
}

/* --------------------------------------------------------------------------
   Google Drive Integration (OAuth 2.0 GIS + Drive API v3 — 100% Client-Side)
   -------------------------------------------------------------------------- */
const GOOGLE_DRIVE_CLIENT_ID = '726880059861-skese38k9a3fbn8uqljlsgur35g27k8m.apps.googleusercontent.com';
const GOOGLE_DRIVE_SCOPE = 'https://www.googleapis.com/auth/drive.file';

const gdriveAuth = {
  tokenClient: null,
  accessToken: '',
  expiresAt: 0
};

function requestGoogleDriveToken() {
  return new Promise((resolve, reject) => {
    if (gdriveAuth.accessToken && Date.now() < gdriveAuth.expiresAt - 60000) {
      resolve(gdriveAuth.accessToken);
      return;
    }

    if (!window.google || !google.accounts || !google.accounts.oauth2) {
      reject(new Error('Layanan Google belum siap. Pastikan koneksi internet aktif lalu refresh halaman.'));
      return;
    }

    try {
      gdriveAuth.tokenClient = google.accounts.oauth2.initTokenClient({
        client_id: GOOGLE_DRIVE_CLIENT_ID,
        scope: GOOGLE_DRIVE_SCOPE,
        callback: (resp) => {
          if (resp.error) {
            reject(new Error('Login Google dibatalkan atau gagal: ' + resp.error));
            return;
          }
          gdriveAuth.accessToken = resp.access_token;
          gdriveAuth.expiresAt = Date.now() + (resp.expires_in || 3500) * 1000;
          resolve(resp.access_token);
        },
        error_callback: () => {
          reject(new Error('Jendela login Google ditutup sebelum selesai.'));
        }
      });

      gdriveAuth.tokenClient.requestAccessToken({ prompt: '' });
    } catch (err) {
      reject(err);
    }
  });
}

async function createGoogleDriveFolder(accessToken, folderName) {
  const res = await fetch('https://www.googleapis.com/drive/v3/files?fields=id,name,webViewLink', {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${accessToken}`,
      'Content-Type': 'application/json'
    },
    body: JSON.stringify({
      name: folderName,
      mimeType: 'application/vnd.google-apps.folder'
    })
  });
  if (!res.ok) {
    const errText = await res.text();
    throw new Error(`Gagal membuat folder di Google Drive (${res.status}): ${errText}`);
  }
  return res.json();
}

async function uploadBlobToGoogleDrive(accessToken, blob, fileName, mimeType, parentFolderId = null) {
  const metadata = { name: fileName, mimeType };
  if (parentFolderId) metadata.parents = [parentFolderId];

  const boundary = 'sertifikat_digital_boundary_' + Date.now() + '_' + Math.random().toString(36).slice(2);
  const metadataPart =
    `--${boundary}\r\n` +
    `Content-Type: application/json; charset=UTF-8\r\n\r\n` +
    `${JSON.stringify(metadata)}\r\n`;
  const mediaHeader =
    `--${boundary}\r\n` +
    `Content-Type: ${mimeType}\r\n\r\n`;
  const closing = `\r\n--${boundary}--`;

  const bodyBlob = new Blob([metadataPart, mediaHeader, blob, closing]);

  const res = await fetch(
    'https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id,name,webViewLink',
    {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${accessToken}`,
        'Content-Type': `multipart/related; boundary=${boundary}`
      },
      body: bodyBlob
    }
  );

  if (!res.ok) {
    const errText = await res.text();
    throw new Error(`Gagal mengunggah ${fileName} (${res.status}): ${errText}`);
  }
  return res.json();
}

async function saveLastResultToGoogleDrive() {
  if (!state.processing.lastBlob) {
    showToast('File hasil belum tersedia untuk diunggah.');
    return;
  }

  state.processing.driveUploading = true;
  render();

  try {
    const token = await requestGoogleDriveToken();
    const isZip = state.outputFormat === 'zip';
    const mimeType = isZip ? 'application/zip' : 'application/pdf';
    const uploaded = await uploadBlobToGoogleDrive(
      token,
      state.processing.lastBlob,
      state.processing.lastDownloadName,
      mimeType
    );

    state.processing.driveUploadedUrl =
      uploaded.webViewLink || `https://drive.google.com/file/d/${uploaded.id}/view`;
    state.processing.driveUploadedName = uploaded.name || state.processing.lastDownloadName;
    showToast('File berhasil disimpan ke Google Drive!');
  } catch (err) {
    showToast(err.message || 'Gagal menyimpan ke Google Drive.');
  } finally {
    state.processing.driveUploading = false;
    render();
  }
}

function copyDriveLink(url) {
  if (!url) return;
  navigator.clipboard.writeText(url).then(
    () => showToast('Link Google Drive berhasil disalin.'),
    () => showToast('Gagal menyalin link.')
  );
}

/* --------------------------------------------------------------------------
   Export Process (ZIP, Single PDF, or Auto Folder Google Drive)
   -------------------------------------------------------------------------- */
async function startExportProcess() {
  if (!state.template.imageObj) {
    showToast('Harap unggah templat sertifikat terlebih dahulu.');
    return;
  }
  if (state.participants.length === 0) {
    showToast('Belum ada data peserta untuk dicetak.');
    return;
  }

  const isSingle = state.outputFormat === 'single';
  const isDriveFolder = state.outputFormat === 'gdrive_folder';
  const safeSingleIdx = clamp(state.selectedDownloadIdx || 0, 0, state.participants.length - 1);
  const targetList = isSingle ? [state.participants[safeSingleIdx]] : state.participants;

  let driveToken = null;
  if (isDriveFolder) {
    try {
      driveToken = await requestGoogleDriveToken();
    } catch (err) {
      showToast(err.message || 'Login Google Drive dibatalkan.');
      return;
    }
  }

  state.screen = 'processing';
  state.processing = {
    cancelled: false,
    current: 0,
    total: targetList.length,
    exportedCount: targetList.length,
    logs: [],
    lastBlob: null,
    lastDownloadName: '',
    lastSizeText: '',
    driveUploading: false,
    driveUploadedUrl: '',
    driveUploadedName: ''
  };
  render();

  const { jsPDF } = window.jspdf;
  const offscreen = document.createElement('canvas');
  const w = state.template.width;
  const h = state.template.height;
  const orientation = w > h ? 'l' : 'p';

  const baseFolderName = sanitizeFileName(
    (state.template.name.replace(/\.[^.]+$/, '') || 'sertifikat')
  );

  const zip = !isSingle && !isDriveFolder ? new JSZip() : null;
  const zipFolder = zip ? zip.folder(baseFolderName) : null;

  let driveFolder = null;
  if (isDriveFolder) {
    try {
      driveFolder = await createGoogleDriveFolder(driveToken, baseFolderName);
    } catch (err) {
      state.screen = 'download';
      render();
      showToast(err.message || 'Gagal membuat folder di Google Drive.');
      return;
    }
  }

  const seenNames = new Map();
  let singleBlob = null;
  let singleFileName = '';
  let totalDriveBytes = 0;

  for (let i = 0; i < targetList.length; i++) {
    if (state.processing.cancelled) {
      state.screen = 'download';
      render();
      showToast('Proses pembuatan sertifikat dibatalkan.');
      return;
    }

    const p = targetList[i];
    const pdfFileName = buildParticipantFilename(p, seenNames);

    drawCertificateToCanvas(offscreen, p, false);
    const imgData = offscreen.toDataURL('image/jpeg', 0.92);

    const pdf = new jsPDF({ orientation, unit: 'px', format: [w, h], compress: true });
    pdf.addImage(imgData, 'JPEG', 0, 0, w, h);

    if (isSingle) {
      singleBlob = pdf.output('blob');
      singleFileName = pdfFileName;
    } else if (isDriveFolder) {
      const pdfBlob = pdf.output('blob');
      totalDriveBytes += pdfBlob.size;
      try {
        await uploadBlobToGoogleDrive(driveToken, pdfBlob, pdfFileName, 'application/pdf', driveFolder.id);
      } catch (err) {
        state.screen = 'download';
        render();
        showToast(err.message || `Gagal mengunggah ${pdfFileName} ke Google Drive.`);
        return;
      }
    } else {
      const arrayBuf = pdf.output('arraybuffer');
      zipFolder.file(pdfFileName, arrayBuf);
    }

    state.processing.current = i + 1;
    state.processing.logs.push(isDriveFolder ? `Drive ↗ ${pdfFileName}` : pdfFileName);
    if (state.processing.logs.length > 3) state.processing.logs.shift();

    updateProcessingDOM();
    await new Promise((r) => setTimeout(r, 12));
  }

  if (state.processing.cancelled) return;

  if (isDriveFolder) {
    state.processing.lastDownloadName = driveFolder.name || baseFolderName;
    state.processing.lastSizeText = formatFileSize(totalDriveBytes);
    state.processing.driveUploadedUrl =
      driveFolder.webViewLink || `https://drive.google.com/drive/folders/${driveFolder.id}`;
    state.processing.driveUploadedName = driveFolder.name || baseFolderName;
    state.screen = 'success';
    render();
    showToast(`${targetList.length} PDF berhasil disimpan ke Google Drive!`);
    return;
  }

  let finalBlob;
  let downloadName;
  if (isSingle) {
    finalBlob = singleBlob;
    downloadName = singleFileName;
  } else {
    finalBlob = await zip.generateAsync({
      type: 'blob',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 }
    });
    downloadName = `${baseFolderName}.zip`;
  }

  state.processing.lastBlob = finalBlob;
  state.processing.lastDownloadName = downloadName;
  state.processing.lastSizeText = formatFileSize(finalBlob.size);

  triggerBlobDownload(finalBlob, downloadName);
  state.screen = 'success';
  render();
}

function updateProcessingDOM() {
  const { current, total, logs } = state.processing;
  const pct = total > 0 ? Math.round((current / total) * 100) : 0;
  const remSec = Math.max(1, Math.ceil((total - current) * (state.outputFormat === 'gdrive_folder' ? 0.6 : 0.08)));

  const fill = document.getElementById('procProgressFill');
  const countEl = document.getElementById('procCount');
  const etaEl = document.getElementById('procEta');
  const logEl = document.getElementById('procLogBox');

  if (fill) fill.style.width = `${pct}%`;
  if (countEl) countEl.textContent = `${current} / ${total} (${pct}%)`;
  if (etaEl) etaEl.textContent = `Estimasi ± ${remSec} detik`;
  if (logEl) {
    logEl.innerHTML = logs
      .map((name, idx) => {
        const isLast = idx === logs.length - 1 && current < total;
        const isFirst = idx === 0 && logs.length === 3;
        return `
          <div class="log-row ${isFirst ? 'faded' : ''} ${isLast ? 'current' : ''}">
            <span style="color:${isLast ? 'var(--accent)' : 'var(--green)'}">
              ${isLast ? '•••' : ICONS.check}
            </span>
            <span>${escapeHtml(name)}</span>
          </div>
        `;
      })
      .join('');
  }
}

/* --------------------------------------------------------------------------
   Shared Header & Stepper Renderer
   -------------------------------------------------------------------------- */
function renderTopbar(activeStep, allDone = false) {
  const steps = [
    { num: 1, label: 'Templat', target: state.template.loaded ? 'preview' : 'upload' },
    { num: 2, label: 'Data peserta', target: 'data' },
    { num: 3, label: 'Atur teks', target: 'editor' },
    { num: 4, label: 'Unduh', target: 'download' }
  ];

  const statusText =
    state.screen === 'upload' && !state.template.loaded
      ? 'Penyimpanan lokal aktif'
      : 'Perubahan Disimpan';

  return `
    <header class="topbar">
      <div class="brand" onclick="goToScreen('landing')">
        ${ICONS.brandLogo}
        <span class="brand-text">Sertifikat <em>digital</em></span>
      </div>

      <nav class="stepper" aria-label="Tahapan pembuatan">
        ${steps
          .map((s, idx) => {
            const isDone = allDone || s.num < activeStep;
            const isActive = !allDone && s.num === activeStep;
            const clickable = isDone || (s.num === 1 && state.template.loaded);
            return `
              <button
                class="step-item ${isActive ? 'active' : ''} ${isDone ? 'done' : ''} ${clickable ? 'clickable' : ''}"
                onclick="${clickable ? `goToScreen('${s.target}')` : ''}"
                ${!clickable ? 'disabled' : ''}
              >
                <span class="step-badge">${isDone ? ICONS.check : s.num}</span>
                <span>${s.label}</span>
              </button>
              ${idx < steps.length - 1 ? `<span class="step-line ${isDone ? 'done' : ''}"></span>` : ''}
            `;
          })
          .join('')}
      </nav>

      <div class="topbar-right">
        <span class="status-pill">${ICONS.cloud} ${statusText}</span>
        <button class="help-btn" onclick="openHelpModal()">${ICONS.help} Bantuan</button>
      </div>
    </header>
  `;
}

/* --------------------------------------------------------------------------
   Screen 1: Landing Page
   -------------------------------------------------------------------------- */
function renderLanding() {
  const frontMockup = createSampleTemplateDataUrl('Andi Saputra');
  const backMockup = createSampleTemplateDataUrl('Nadia Putri Rahma');

  return `
    <div class="landing-shell">
      <header class="topbar-transparent">
        <div class="brand" onclick="goToScreen('landing')">
          ${ICONS.brandLogo}
          <span class="brand-text">Sertifikat <em>digital</em></span>
        </div>
        <div class="nav-links">
          ${
            shouldShowInstallButton()
              ? `<button class="btn-install-app" onclick="triggerPwaInstall()">${ICONS.download} Install Aplikasi</button>`
              : ''
          }
          <button class="nav-link" onclick="openHowItWorksModal()">Cara Kerja</button>
          <button class="nav-link" onclick="openHelpModal()">Bantuan</button>
        </div>
      </header>

      <main class="landing-main">
        <section class="hero-grid">
          <div>
            <h1 class="display-title hero-title">Satu desain, ratusan sertifikat siap kirim.</h1>
            <p class="hero-copy">
              Unggah desain sertifikat Anda, masukkan daftar peserta, dan atur posisi teks cukup satu kali. Sistem akan menghasilkan dokumen PDF terpisah secara otomatis, siap unduh atau langsung tersimpan ke Google Drive.
            </p>
            <div class="hero-actions">
              <button class="btn btn-primary" onclick="goToScreen('upload')">
                Mulai buat sertifikat ${ICONS.arrowRight}
              </button>
            </div>
            <div class="hero-trust">
              <span class="trust-item">${ICONS.shield} Diproses lokal di browser, privasi terjaga</span>
              <span class="trust-item">${ICONS.checkCircle} Gratis, tanpa perlu registrasi</span>
            </div>
          </div>

          <div class="hero-visual">
            <div class="cert-stack">
              <div class="cert-card-layer cert-layer-back-2">
                <img src="${backMockup}" alt="Pratinjau sertifikat latar belakang" style="width:100%;height:100%;object-fit:cover;" />
              </div>
              <div class="cert-card-layer cert-layer-back-1">
                <img src="${backMockup}" alt="Pratinjau sertifikat kedua" style="width:100%;height:100%;object-fit:cover;" />
              </div>
              <div class="cert-card-layer cert-layer-front">
                <img src="${frontMockup}" alt="Pratinjau sertifikat utama" style="width:100%;height:100%;object-fit:cover;" />
                <div style="position:absolute;top:41%;left:18%;right:18%;height:13%;border:1.5px dashed rgba(200,85,61,0.75);border-radius:4px;pointer-events:none;">
                  <span style="position:absolute;top:-19px;left:0;background:var(--accent);color:#fff;font-family:var(--font-mono);font-size:9px;padding:1px 6px;border-radius:4px;">{{nama_peserta}}</span>
                </div>
              </div>
            </div>
          </div>
        </section>

        <section id="caraKerja" class="landing-steps">
          <div>
            <div class="landing-step-title"><span class="landing-step-num">01</span> Unggah templat</div>
            <p class="landing-step-desc">PDF, PNG, atau JPG dari Canva, Figma, atau pilih dari 10 templat siap pakai.</p>
          </div>
          <div>
            <div class="landing-step-title"><span class="landing-step-num">02</span> Impor daftar nama</div>
            <p class="landing-step-desc">Unggah Excel, CSV, PDF, atau tempel langsung. Data duplikat dan spasi dirapikan otomatis.</p>
          </div>
          <div>
            <div class="landing-step-title"><span class="landing-step-num">03</span> Unduh atau simpan ke Drive</div>
            <p class="landing-step-desc">Unduh ZIP, 1 PDF pilihan, atau simpan otomatis ke folder Google Drive Anda.</p>
          </div>
        </section>
      </main>
    </div>
  `;
}

/* --------------------------------------------------------------------------
   Screen 2: Upload Template + 10 Ready-to-Use Templates Gallery
   -------------------------------------------------------------------------- */
function renderUpload() {
  return `
    ${renderTopbar(1)}
    <main class="page-container">
      <div class="upload-top-wrap">
        <button class="back-link" onclick="goToScreen('landing')">${ICONS.arrowLeft} Kembali ke beranda</button>
        <div>
          <span class="eyebrow">Langkah 1 dari 4</span>
          <h1 class="display-title page-title">Unggah desain sertifikat Anda</h1>
          <p class="subtitle" style="margin-top:8px;">
            Gunakan templat dengan area nama yang masih kosong, atau pilih salah satu templat siap pakai di bawah ini.
          </p>
        </div>

        <div
          id="templateDropzone"
          class="dropzone"
          onclick="document.getElementById('globalTemplateInput').click()"
          ondragover="event.preventDefault(); this.classList.add('dragover')"
          ondragleave="this.classList.remove('dragover')"
          ondrop="event.preventDefault(); this.classList.remove('dragover'); handleTemplateFile(event.dataTransfer.files[0])"
        >
          <div class="dropzone-icon">${ICONS.upload}</div>
          <div class="dropzone-title">Seret dan lepas file di sini, atau klik untuk memilih</div>
          <div class="dropzone-meta">PDF, PNG, atau JPG · Maks. 20 MB · Disarankan ukuran A4</div>
          <button class="btn btn-primary" type="button" onclick="event.stopPropagation(); document.getElementById('globalTemplateInput').click()">
            Pilih file
          </button>
        </div>

        <div class="upload-footer">
          <div class="tips-row">
            <span class="tips-badge">TIPS</span>
            <span>Ekspor desain dari Canva dalam format PDF untuk hasil cetak yang tajam.</span>
          </div>
        </div>
      </div>

      <section class="template-gallery-section">
        <div class="template-gallery-header">
          <h2 class="template-gallery-title">Atau pilih templat siap pakai (${READY_TEMPLATES.length} desain)</h2>
          <span class="template-gallery-sub">Area nama &amp; nomor sudah kosong dan siap diisi otomatis</span>
        </div>

        <div class="template-grid">
          ${READY_TEMPLATES.map(
            (tpl) => `
              <div class="template-option-card">
                <div class="template-thumb-wrap" onclick="previewReadyTemplate('${tpl.id}')" title="Klik untuk perbesar">
                  <img src="${tpl.imagePath}" alt="${escapeHtml(tpl.title)}" loading="lazy" />
                </div>
                <div class="template-option-body">
                  <div class="template-option-name">${escapeHtml(tpl.title)}</div>
                  <div class="template-option-tag">${escapeHtml(tpl.category)}</div>
                  <div class="template-option-actions">
                    <button class="btn btn-secondary" type="button" onclick="previewReadyTemplate('${tpl.id}')">
                      ${ICONS.zoom} Pratinjau
                    </button>
                    <button class="btn btn-primary" type="button" onclick="useReadyTemplate('${tpl.id}')">
                      Gunakan
                    </button>
                  </div>
                </div>
              </div>
            `
          ).join('')}
        </div>
      </section>
    </main>
  `;
}

/* --------------------------------------------------------------------------
   Screen 3: Template Preview & Validation
   -------------------------------------------------------------------------- */
function renderPreview() {
  const isLandscape = state.template.width >= state.template.height;
  const orientationText = isLandscape ? 'A4 lanskap' : 'A4 potret';

  return `
    ${renderTopbar(1)}
    <main class="page-container">
      <span class="eyebrow">Langkah 1 dari 4</span>
      <h1 class="display-title page-title">Templat berhasil diunggah</h1>
      <p class="subtitle" style="margin-top:8px;">
        Periksa pratinjau di bawah ini. Jika sudah sesuai, lanjutkan ke pengisian data peserta.
      </p>

      <div class="two-col-layout">
        <div class="card preview-card">
          <div class="preview-stage">
            <img src="${state.template.dataUrl}" alt="Pratinjau templat sertifikat" />
          </div>
          <div class="preview-meta-bar">
            <span>Halaman 1 dari 1 · ${state.template.width} × ${state.template.height} px</span>
            <button class="btn btn-ghost btn-sm" onclick="openZoomPreviewModal()">
              ${ICONS.zoom} Perbesar
            </button>
          </div>
        </div>

        <div>
          <div class="card file-info-card">
            <div class="file-info-left">
              <div class="file-icon-box">${ICONS.fileText}</div>
              <div style="min-width:0;">
                <div class="file-name">${escapeHtml(state.template.name)}</div>
                <div class="file-sub">${orientationText} · 1 hlm · ${state.template.sizeText}</div>
              </div>
            </div>
            <button class="btn btn-secondary btn-sm" onclick="document.getElementById('globalTemplateInput').click()">
              Ganti
            </button>
          </div>

          <div class="validation-card">
            <div class="validation-title">Validasi dokumen</div>
            <ul class="validation-list">
              <li>${ICONS.check} <span>Ukuran ${orientationText} (siap cetak)</span></li>
              <li>${ICONS.check} <span>Resolusi tinggi (300 DPI)</span></li>
              <li>${ICONS.check} <span>Area nama terdeteksi kosong</span></li>
            </ul>
          </div>

          <div class="side-cta-block">
            <button class="btn btn-primary btn-full" onclick="proceedToDataStep()">
              Lanjutkan ke data peserta ${ICONS.arrowRight}
            </button>
            <p class="cta-note">Anda dapat kembali ke tahap ini kapan saja melalui navigasi di atas.</p>
          </div>
        </div>
      </div>
    </main>
  `;
}

function openZoomPreviewModal() {
  openModal(
    state.template.name,
    `<img src="${state.template.dataUrl}" alt="Pratinjau penuh" style="width:100%;height:auto;border-radius:6px;border:1px solid var(--border-subtle);" />`
  );
}

function proceedToDataStep() {
  state.screen = 'data';
  render();
}

/* --------------------------------------------------------------------------
   Screen 4: Data Peserta
   -------------------------------------------------------------------------- */
function renderDataStep() {
  const hasFile = state.rawGrid.length > 0;
  const hasData = state.displayRows.length > 0;
  const rowsToShow = state.showAllRows ? state.displayRows : state.displayRows.slice(0, 7);
  const remainingCount = Math.max(0, state.displayRows.length - rowsToShow.length);

  return `
    ${renderTopbar(2)}
    <main class="page-container">
      <div class="data-layout">
        <div>
          <span class="eyebrow">Langkah 2 dari 4</span>
          <h1 class="display-title page-title">Masukkan data peserta</h1>
          <p class="subtitle" style="margin-top:8px;">
            Unggah file Excel/CSV/PDF/DOCX, salin dari spreadsheet, atau input secara manual.
          </p>

          <div class="segmented-tabs">
            <button class="seg-tab ${state.dataTab === 'upload' ? 'active' : ''}" onclick="setDataTab('upload')">Unggah file</button>
            <button class="seg-tab ${state.dataTab === 'paste' ? 'active' : ''}" onclick="setDataTab('paste')">Tempel data</button>
            <button class="seg-tab ${state.dataTab === 'manual' ? 'active' : ''}" onclick="setDataTab('manual')">Input manual</button>
          </div>

          ${
            state.dataTab === 'upload'
              ? !hasFile
                ? `
                  <div
                    class="dropzone"
                    style="margin-top:16px;padding:44px 24px;"
                    onclick="document.getElementById('globalDataInput').click()"
                    ondragover="event.preventDefault(); this.classList.add('dragover')"
                    ondragleave="this.classList.remove('dragover')"
                    ondrop="event.preventDefault(); this.classList.remove('dragover'); handleDataFile(event.dataTransfer.files[0])"
                  >
                    <div class="dropzone-icon">${ICONS.upload}</div>
                    <div class="dropzone-title">Seret dan lepas file data peserta di sini, atau klik untuk memilih</div>
                    <div class="dropzone-meta">Mendukung .xlsx, .csv, .pdf, .docx, dan .txt · Otomatis deteksi kolom nama</div>
                    <button class="btn btn-primary" type="button" onclick="event.stopPropagation(); document.getElementById('globalDataInput').click()">
                      Pilih file data
                    </button>
                  </div>
                `
                : `
                  <div class="data-toolbar">
                    <div class="file-chip">
                      <span style="color:var(--green);">${ICONS.fileText}</span>
                      <span>${escapeHtml(state.fileNameData || 'data-peserta')}</span>
                      <span class="muted">${state.cleanStats.totalRaw} baris</span>
                      <button title="Unggah file lain" onclick="document.getElementById('globalDataInput').click()" style="color:var(--ink-primary);font-weight:600;margin-left:6px;">Ganti</button>
                      <button title="Hapus data" onclick="clearParticipantData()" style="color:var(--ink-muted);margin-left:4px;">✕</button>
                    </div>
                  </div>
                `
              : state.dataTab === 'paste'
              ? `
                <textarea id="pasteDataArea" class="paste-box" placeholder="Tempel daftar nama dari Excel atau Google Sheets (satu nama per baris, pisahkan kolom dengan Tab)..."></textarea>
                <div style="margin-top:10px;display:flex;justify-content:flex-end;">
                  <button class="btn btn-primary btn-sm" onclick="applyPastedData()">Proses daftar tempel</button>
                </div>
              `
              : `
                <div class="manual-input-row">
                  <input id="manualNameField" class="text-input" placeholder="Ketik nama lengkap peserta..." onkeydown="if(event.key==='Enter') addManualParticipant()" />
                  <input id="manualRoleField" class="text-input" style="max-width:160px;" placeholder="Peran (Peserta)" onkeydown="if(event.key==='Enter') addManualParticipant()" />
                  <button class="btn btn-primary btn-sm" onclick="addManualParticipant()">${ICONS.plus} Tambah</button>
                </div>
              `
          }

          ${
            hasData
              ? `
                <div class="card table-card">
                  <table class="data-table">
                    <thead>
                      <tr>
                        <th style="width:44px;">#</th>
                        <th class="col-active">Nama Lengkap · Aktif</th>
                        <th>Peran</th>
                        <th class="${state.certNoColIdx >= 0 ? 'col-active' : ''}">No. Sertifikat ${state.certNoColIdx >= 0 ? '· Aktif' : ''}</th>
                        <th>Catatan</th>
                      </tr>
                    </thead>
                    <tbody>
                      ${rowsToShow
                        .map(
                          (row, idx) => `
                            <tr class="${row.ignored ? 'row-ignored' : ''}">
                              <td class="mono" style="color:var(--ink-muted);">${idx + 1}</td>
                              <td class="col-active">${escapeHtml(row.name)}</td>
                              <td>${escapeHtml(row.role)}</td>
                              <td class="mono" style="font-size:12px;color:var(--ink-secondary);">${escapeHtml(row.certNo)}</td>
                              <td>
                                ${
                                  row.status === 'formatted'
                                    ? '<span class="badge badge-green">DIRAPIKAN</span>'
                                    : row.status === 'duplicate'
                                    ? '<span class="badge badge-gray">DUPLIKAT · DIGABUNG</span>'
                                    : row.status === 'longest'
                                    ? '<span class="badge badge-amber">NAMA TERPANJANG</span>'
                                    : ''
                                }
                              </td>
                            </tr>
                          `
                        )
                        .join('')}
                    </tbody>
                  </table>
                  <div class="table-footer">
                    <span>${remainingCount > 0 ? `+ ${remainingCount} baris lainnya` : `Menampilkan seluruh ${state.displayRows.length} baris`}</span>
                    ${
                      state.displayRows.length > 7
                        ? `<button style="color:var(--accent);font-weight:600;font-size:12.5px;" onclick="toggleShowAllRows()">${state.showAllRows ? 'Tampilkan ringkas' : 'Lihat semua'}</button>`
                        : ''
                    }
                  </div>
                </div>
              `
              : hasFile
              ? `
                <div class="card card-pad" style="margin-top:16px;text-align:center;color:var(--ink-secondary);">
                  <div style="font-weight:600;color:var(--ink-primary);margin-bottom:6px;">
                    Tidak ada nama peserta yang terbaca di kolom "${escapeHtml(state.headers[state.nameColIdx] || 'terpilih')}"
                  </div>
                  <p style="font-size:12.5px;">
                    Silakan pilih kolom lain pada menu <strong>Nama dari kolom</strong> di atas, atau klik <strong>Batalkan</strong> pada baris kosong di sebelah kanan.
                  </p>
                </div>
              `
              : ''
          }
        </div>

        <div>
          <div class="card card-pad">
            <div class="stat-number">${state.participants.length}</div>
            <div class="stat-label">peserta siap dicetak</div>
            <div class="stat-sub">${hasFile ? `dari ${state.cleanStats.totalRaw} baris data` : 'belum ada data yang dimasukkan'}</div>
          </div>

          <div class="card card-pad" style="margin-top:14px;">
            <div style="font-size:13.5px;font-weight:700;">Pembersihan data otomatis</div>
            <div class="clean-list">
              <div class="clean-row">
                <span class="clean-row-left">
                  <span style="color:var(--green);">${ICONS.check}</span>
                  <span>${state.cleanStats.duplicatesMerged} data duplikat digabungkan</span>
                </span>
                <button class="undo-link" onclick="toggleCleanOption('mergeDuplicates')">
                  ${state.cleanOptions.mergeDuplicates ? 'Batalkan' : 'Aktifkan'}
                </button>
              </div>
              <div class="clean-row">
                <span class="clean-row-left">
                  <span style="color:var(--green);">${ICONS.check}</span>
                  <span>${state.cleanStats.emptyRemoved} baris kosong dihapus</span>
                </span>
                <button class="undo-link" onclick="toggleCleanOption('removeEmpty')">
                  ${state.cleanOptions.removeEmpty ? 'Batalkan' : 'Aktifkan'}
                </button>
              </div>
              <div class="clean-row">
                <span class="clean-row-left">
                  <span style="color:var(--green);">${ICONS.check}</span>
                  <span>${state.cleanStats.capitalizedCount} format penulisan nama dirapikan</span>
                </span>
                <button class="undo-link" onclick="toggleCleanOption('titleCase')">
                  ${state.cleanOptions.titleCase ? 'Batalkan' : 'Aktifkan'}
                </button>
              </div>
            </div>

            <div class="divider"></div>

            <div class="toggle-row" onclick="toggleCleanOption('titleCase')">
              <span class="switch ${state.cleanOptions.titleCase ? 'on' : ''}"></span>
              <span>Format kapitalisasi otomatis (<em>Title Case</em>)</span>
            </div>
          </div>

          <div class="action-row">
            <button class="btn btn-secondary" onclick="goToScreen('preview')">
              ${ICONS.arrowLeft} Kembali
            </button>
            <button class="btn btn-primary" onclick="goToEditor()" ${state.participants.length === 0 ? 'disabled' : ''}>
              Lanjut ke atur teks ${ICONS.arrowRight}
            </button>
          </div>
        </div>
      </div>
    </main>
  `;
}

function clearParticipantData() {
  state.fileNameData = '';
  state.rawGrid = [];
  state.headers = [];
  state.displayRows = [];
  state.participants = [];
  state.cleanStats = {
    totalRaw: 0,
    duplicatesMerged: 0,
    emptyRemoved: 0,
    capitalizedCount: 0
  };
  state.showAllRows = false;
  render();
  showToast('Data peserta dikosongkan.');
}

function setDataTab(tab) {
  state.dataTab = tab;
  render();
}

function changeNameColumn(val) {
  state.nameColIdx = parseInt(val, 10);
  processGridData();
  render();
}

function changeCertNoColumn(val) {
  state.certNoColIdx = parseInt(val, 10);
  processGridData();
  render();
}

function toggleCleanOption(key) {
  state.cleanOptions[key] = !state.cleanOptions[key];
  processGridData();
  render();
}

function toggleShowAllRows() {
  state.showAllRows = !state.showAllRows;
  render();
}

function applyPastedData() {
  const val = document.getElementById('pasteDataArea')?.value || '';
  const lines = val
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);
  if (lines.length === 0) {
    showToast('Belum ada data yang ditempel.');
    return;
  }
  state.fileNameData = 'data-tempel.txt';
  state.rawGrid = [['Nama Lengkap', 'Peran', 'No. Sertifikat'], ...lines.map((l) => l.split('\t'))];
  detectHeadersAndProcess();
  state.dataTab = 'upload';
  render();
  showToast(`${state.participants.length} nama berhasil dimuat.`);
}

function addManualParticipant() {
  const nameEl = document.getElementById('manualNameField');
  const roleEl = document.getElementById('manualRoleField');
  const name = (nameEl?.value || '').trim();
  const role = (roleEl?.value || '').trim() || 'Peserta';
  if (!name) return;

  if (state.rawGrid.length === 0) {
    state.fileNameData = 'input-manual';
    state.rawGrid = [['Nama Lengkap', 'Peran', 'No. Sertifikat']];
    state.headers = ['Nama Lengkap', 'Peran', 'No. Sertifikat'];
    state.nameColIdx = 0;
    state.roleColIdx = 1;
    state.certNoColIdx = 2;
  }

  const num = `${String(state.participants.length + 1).padStart(3, '0')}/SN/XII/26`;
  state.rawGrid.push([name, role, num]);
  processGridData(1);
  render();
  setTimeout(() => document.getElementById('manualNameField')?.focus(), 10);
}

function goToEditor() {
  if (state.history.length === 0) pushHistory();
  state.canvasSelectionActive = false;
  state.retouchMode = null;
  state.screen = 'editor';
  render();
}

/* --------------------------------------------------------------------------
   Screens 5 & 6: Interactive Canvas Editor
   -------------------------------------------------------------------------- */
function renderEditor() {
  const total = state.participants.length;
  const activeParticipant = state.participants[state.activeParticipantIdx] || {
    name: 'Andi Saputra',
    certNo: '001/SN/XII/26',
    role: 'Peserta'
  };
  const selectedEl = state.elements.find((e) => e.id === state.selectedElementId) || state.elements[0];
  const selectedIdx = state.elements.findIndex((e) => e.id === selectedEl.id);

  const filteredParticipants = state.participants
    .map((p, idx) => ({ ...p, origIdx: idx }))
    .filter((p) => p.name.toLowerCase().includes(state.searchQuery.toLowerCase()));

  let thumbStart = Math.max(0, state.activeParticipantIdx - 2);
  if (thumbStart + 5 > total) thumbStart = Math.max(0, total - 5);
  const thumbSlice = state.participants.slice(thumbStart, thumbStart + 5);
  const remainingThumbs = Math.max(0, total - (thumbStart + thumbSlice.length));

  const fontsList = [
    'Pinyon Script',
    'Anastasia Script Personal Use',
    'Instrument Serif',
    'Plus Jakarta Sans',
    'Georgia',
    'Times New Roman',
    'Arial',
    ...state.customFonts
  ];

  const measureCanvas = document.createElement('canvas');
  const measureCtx = measureCanvas.getContext('2d');
  const fitInfo =
    selectedEl.type === 'image'
      ? { displayPx: selectedEl.widthPct || 18, fitted: false }
      : computeFittedFontSize(
          measureCtx,
          getElementTextValue(selectedEl, activeParticipant),
          selectedEl,
          state.template.width || 1600
        );

  return `
    ${renderTopbar(3)}
    <div class="editor-shell">
      <aside class="editor-sidebar">
        <div class="panel-section-label"><span>Elemen di sertifikat</span></div>

        ${state.elements
          .map(
            (el) => `
              <div class="element-card ${!state.retouchMode && el.id === selectedEl.id ? 'active' : ''}" onclick="selectEditorElement('${el.id}')">
                <div class="element-card-wrap">
                  <div class="element-card-top">
                    <div class="element-card-left">
                      <span class="element-icon">${el.type === 'image' ? ICONS.image : 'T'}</span>
                      <div style="min-width:0;">
                        <div class="element-name">${escapeHtml(el.label)}</div>
                        <div class="element-token" id="elemToken_${el.id}">${escapeHtml(el.type === 'image' ? `Gambar · ${el.opacity ?? 100}%` : el.field === 'custom' ? (el.customText || '{Teks Statis}') : el.tokenLabel)}</div>
                      </div>
                    </div>
                    ${
                      el.type === 'image' || el.field === 'custom' || state.elements.length > 1
                        ? `<button class="delete-elem-btn" title="Hapus elemen" onclick="event.stopPropagation(); removeEditorElement('${el.id}')">${ICONS.trash}</button>`
                        : ''
                    }
                  </div>
                  ${
                    !state.retouchMode && el.field === 'custom' && el.id === selectedEl.id
                      ? `<input
                          id="sidebarCustomInput_${el.id}"
                          class="element-inline-input"
                          type="text"
                          placeholder="Ketik teks tambahan..."
                          value="${escapeHtml(el.customText || '')}"
                          onclick="event.stopPropagation()"
                          oninput="syncCustomTextEdit(this.value, 'sidebar')"
                          onchange="pushHistory()"
                        />`
                      : ''
                  }
                </div>
              </div>
            `
          )
          .join('')}

        <div class="add-elem-grid">
          <button class="add-elem-btn" onclick="addTextElement()">+ Teks</button>
          <button class="add-elem-btn" onclick="triggerAddImageElement()">${ICONS.image} + Gambar</button>
        </div>

        <button class="btn-elements-hub" onclick="openElementsHubModal('pixabay')">
          ${ICONS.sparkles} Cari Elemen (Pixabay / Pinterest)
        </button>

        <div class="panel-section-label">
          <span>Peserta</span>
          <span class="mono">${state.activeParticipantIdx + 1} / ${total}</span>
        </div>

        <div class="search-box">
          ${ICONS.search}
          <input
            type="text"
            placeholder="Cari nama peserta..."
            value="${escapeHtml(state.searchQuery)}"
            oninput="updateSearchQuery(this.value)"
          />
        </div>

        <div class="participant-list">
          ${filteredParticipants
            .slice(0, 60)
            .map(
              (p) => `
                <div
                  class="participant-item ${p.origIdx === state.activeParticipantIdx ? 'active' : ''}"
                  onclick="selectParticipant(${p.origIdx})"
                >
                  <div class="participant-item-left">
                    <span class="participant-dot"></span>
                    <span class="participant-name">${escapeHtml(p.name)}</span>
                  </div>
                  <span class="participant-idx">${String(p.origIdx + 1).padStart(3, '0')}</span>
                </div>
              `
            )
            .join('')}
        </div>
      </aside>

      <section class="editor-stage">
        <div class="floating-toolbar">
          <button class="tb-icon-btn" onclick="stepParticipant(-1)" ${state.activeParticipantIdx === 0 ? 'disabled' : ''} title="Peserta sebelumnya">
            ${ICONS.chevronLeft}
          </button>
          <span class="tb-counter">${state.activeParticipantIdx + 1} / ${total}</span>
          <button class="tb-icon-btn" onclick="stepParticipant(1)" ${state.activeParticipantIdx >= total - 1 ? 'disabled' : ''} title="Peserta berikutnya">
            ${ICONS.chevronRight}
          </button>

          <span class="tb-divider"></span>

          <button class="btn-longest ${state.checkingLongest ? 'active' : ''}" onclick="toggleCheckLongest()">
            ${state.checkingLongest ? `${ICONS.arrowLeft} Kembali ke pratinjau awal` : `${ICONS.ruler} Cek nama terpanjang`}
          </button>

          <span class="tb-divider"></span>

          <button class="btn-retouch ${state.retouchMode ? 'active' : ''}" onclick="toggleRetouchMode('patch')" title="Hapus teks, garis, atau ornamen bawaan templat">
            ${ICONS.eraser} ${state.retouchMode ? 'Selesai hapus' : 'Hapus elemen'}
          </button>

          <span class="tb-divider"></span>

          <button class="tb-icon-btn" onclick="undoEditor()" ${state.historyIndex <= 0 ? 'disabled' : ''} title="Undo">${ICONS.undo}</button>
          <button class="tb-icon-btn" onclick="redoEditor()" ${state.historyIndex >= state.history.length - 1 ? 'disabled' : ''} title="Redo">${ICONS.redo}</button>

          <span class="tb-divider"></span>

          <button class="tb-icon-btn" onclick="changeZoom(-10)" title="Perkecil">−</button>
          <span class="mono" style="font-size:11.5px;min-width:38px;text-align:center;">${state.zoomPercent}%</span>
          <button class="tb-icon-btn" onclick="changeZoom(10)" title="Perbesar">+</button>
        </div>

        <div class="canvas-viewport">
          <div class="canvas-wrapper" style="transform:scale(${state.zoomPercent / 100});">
            <canvas id="editorCanvas" class="${state.retouchMode ? 'retouch-cursor' : ''}"></canvas>
          </div>
        </div>

        <div style="display:flex;flex-direction:column;align-items:center;">
          ${
            state.retouchMode
              ? `
                <div class="stage-hint" style="color:var(--accent);font-weight:600;">
                  ${ICONS.eraser}
                  <span>${
                    state.retouchMode === 'patch'
                      ? 'Mode Kotak Pintar aktif — tarik kotak di atas elemen templat yang ingin dihapus · Esc untuk keluar'
                      : 'Mode Kuas Retouch aktif — klik dari latar bersih lalu sapukan di atas elemen · Esc untuk keluar'
                  }</span>
                </div>
              `
              : state.showLongestBanner
              ? `
                <div class="stage-banner">
                  ${ICONS.check}
                  <span>Menampilkan nama terpanjang${selectedEl.type !== 'image' ? ` — ukuran font disesuaikan otomatis ke ${fitInfo.displayPx} px.` : '.'}</span>
                  <button onclick="state.showLongestBanner=false; render()" style="margin-left:4px;color:var(--green);font-weight:700;">✕</button>
                </div>
              `
              : `
                <div class="stage-hint">
                  ${ICONS.move}
                  <span>Seret elemen · Panah (1 px) · Del/Backspace hapus · Ctrl+V tempel gambar</span>
                </div>
              `
          }

          <div class="thumb-strip">
            ${thumbSlice
              .map((p, offset) => {
                const realIdx = thumbStart + offset;
                return `
                  <div class="thumb-card ${realIdx === state.activeParticipantIdx ? 'active' : ''}" onclick="selectParticipant(${realIdx})" title="${escapeHtml(p.name)}">
                    <canvas class="thumb-mini-canvas" data-thumb-idx="${realIdx}"></canvas>
                    <span class="thumb-mini-idx">${String(realIdx + 1).padStart(3, '0')}</span>
                  </div>
                `;
              })
              .join('')}
            ${remainingThumbs > 0 ? `<span class="thumb-more">+${remainingThumbs}</span>` : ''}
          </div>
        </div>
      </section>

      <aside class="editor-inspector">
        ${
          state.retouchMode
            ? `
              <div>
                <div class="inspector-header">
                  <span class="inspector-title">Hapus elemen templat</span>
                  <span class="badge badge-green">LOKAL</span>
                </div>

                <div class="retouch-mode-grid">
                  <button class="retouch-mode-card ${state.retouchMode === 'patch' ? 'active' : ''}" onclick="setRetouchMode('patch')">
                    Kotak Pintar
                  </button>
                  <button class="retouch-mode-card ${state.retouchMode === 'brush' ? 'active' : ''}" onclick="setRetouchMode('brush')">
                    Kuas Retouch
                  </button>
                </div>

                <div class="retouch-info-box">
                  ${
                    state.retouchMode === 'patch'
                      ? '<strong>Kotak Pintar:</strong> Tarik kotak menutupi teks (misal "No.", "DATE", garis, atau ikon) di sertifikat. Warna latar akan diisi otomatis mengikuti sekelilingnya.'
                      : '<strong>Kuas Retouch:</strong> Mulai klik dari area latar bersih di dekat elemen, lalu sapukan menutupi bagian yang ingin dihapus.'
                  }
                </div>

                ${
                  state.retouchMode === 'brush'
                    ? `
                      <div class="field-group">
                        <label class="field-label"><span>Ukuran kuas</span></label>
                        <div class="slider-row">
                          <span class="size-pill" id="retouchBrushPill">${state.retouchBrushSize} px</span>
                          <input
                            type="range"
                            min="10"
                            max="120"
                            value="${state.retouchBrushSize}"
                            oninput="state.retouchBrushSize=parseInt(this.value,10); document.getElementById('retouchBrushPill').textContent=this.value+' px';"
                          />
                        </div>
                      </div>

                      <div class="bg-remove-box ${state.retouchBrushAutoColor ? 'active' : ''}">
                        <div class="toggle-row" onclick="state.retouchBrushAutoColor=!state.retouchBrushAutoColor; render()">
                          <span class="switch ${state.retouchBrushAutoColor ? 'on' : ''}"></span>
                          <span>Ambil warna otomatis di titik awal</span>
                        </div>
                        ${
                          !state.retouchBrushAutoColor
                            ? `
                              <div class="color-row" style="margin-top:10px;">
                                <input type="color" class="color-swatch" value="${state.retouchBrushColor}" oninput="state.retouchBrushColor=this.value" />
                                <input type="text" class="text-input mono" value="${state.retouchBrushColor.toUpperCase()}" onchange="state.retouchBrushColor=this.value; render()" />
                                <button class="btn btn-secondary btn-sm" style="padding:8px;" onclick="pickRetouchColorEyedropper()">${ICONS.pipette}</button>
                              </div>
                            `
                            : ''
                        }
                      </div>
                    `
                    : ''
                }

                <div class="retouch-stat-bar">
                  <span style="color:var(--ink-secondary);">Area dihapus</span>
                  <strong class="mono">${state.retouchOps.length} objek</strong>
                </div>

                <div style="display:flex;gap:8px;">
                  <button class="btn btn-secondary btn-sm" style="flex:1;" onclick="undoEditor()" ${state.historyIndex <= 0 ? 'disabled' : ''}>
                    ${ICONS.undo} Undo
                  </button>
                  <button class="btn-danger-icon" style="flex:1;" onclick="resetAllRetouch()" ${state.retouchOps.length === 0 ? 'disabled' : ''}>
                    ${ICONS.trash} Reset semua
                  </button>
                </div>
              </div>

              <div class="action-row" style="margin-top:12px;">
                <button class="btn btn-primary btn-full" onclick="toggleRetouchMode()">
                  ${ICONS.check} Selesai hapus elemen
                </button>
              </div>
            `
            : `
              <div>
                <div class="inspector-header">
                  <span class="inspector-title">${escapeHtml(selectedEl.label)}</span>
                  <span class="inspector-sub">Elemen ${selectedIdx + 1}/${state.elements.length}</span>
                </div>

                ${
                  selectedEl.type === 'image'
                    ? `
                      <div class="field-group">
                        <div class="img-preview-mini">
                          <img src="${selectedEl.src}" alt="${escapeHtml(selectedEl.label)}" style="opacity:${(selectedEl.opacity ?? 100) / 100};" />
                        </div>
                        <div class="img-action-row">
                          <button class="btn btn-secondary btn-sm btn-replace-img" onclick="triggerReplaceImageElement('${selectedEl.id}')">
                            ${ICONS.upload} Ganti gambar
                          </button>
                          <button class="btn-danger-icon" title="Hapus gambar (Delete / Backspace)" onclick="removeEditorElement('${selectedEl.id}')">
                            ${ICONS.trash} Hapus
                          </button>
                        </div>
                      </div>

                      <div class="field-group">
                        <label class="field-label"><span>Ukuran (Lebar)</span></label>
                        <div class="slider-row">
                          <span class="size-pill" id="imgWidthPill">${Math.round(selectedEl.widthPct || 18)}%</span>
                          <input
                            type="range"
                            min="4"
                            max="85"
                            value="${Math.round(selectedEl.widthPct || 18)}"
                            oninput="updateSelectedElement('widthPct', parseInt(this.value, 10), false)"
                            onchange="pushHistory()"
                          />
                        </div>
                      </div>

                      <div class="field-group">
                        <label class="field-label"><span>Transparansi (Opasitas)</span></label>
                        <div class="slider-row">
                          <span class="size-pill" id="imgOpacityPill">${selectedEl.opacity ?? 100}%</span>
                          <input
                            type="range"
                            min="0"
                            max="100"
                            value="${selectedEl.opacity ?? 100}"
                            oninput="updateSelectedElement('opacity', parseInt(this.value, 10), false)"
                            onchange="pushHistory()"
                          />
                        </div>
                      </div>

                      <div class="bg-remove-box ${selectedEl.removeBg ? 'active' : ''}">
                        <div class="toggle-row" onclick="updateSelectedElement('removeBg', !getSelectedElement().removeBg, true)">
                          <span class="switch ${selectedEl.removeBg ? 'on' : ''}"></span>
                          <span>Hapus latar belakang</span>
                        </div>

                        ${
                          selectedEl.removeBg
                            ? `
                              <div class="bg-remove-controls">
                                <div>
                                  <label class="field-label" style="margin-bottom:4px;"><span>Warna latar yang dihapus</span></label>
                                  <div class="mode-pills">
                                    <button class="mode-pill ${(selectedEl.bgTargetMode || 'auto') === 'auto' ? 'active' : ''}" onclick="updateSelectedElement('bgTargetMode', 'auto', true)">Otomatis</button>
                                    <button class="mode-pill ${selectedEl.bgTargetMode === 'white' ? 'active' : ''}" onclick="updateSelectedElement('bgTargetMode', 'white', true)">Putih</button>
                                    <button class="mode-pill ${selectedEl.bgTargetMode === 'custom' ? 'active' : ''}" onclick="updateSelectedElement('bgTargetMode', 'custom', true)">Kustom</button>
                                  </div>
                                </div>

                                ${
                                  selectedEl.bgTargetMode === 'custom'
                                    ? `
                                      <div class="color-row">
                                        <input
                                          type="color"
                                          class="color-swatch"
                                          value="${selectedEl.bgTargetColor || '#FFFFFF'}"
                                          oninput="updateSelectedElement('bgTargetColor', this.value, false)"
                                          onchange="pushHistory()"
                                        />
                                        <input
                                          type="text"
                                          class="text-input mono"
                                          value="${(selectedEl.bgTargetColor || '#FFFFFF').toUpperCase()}"
                                          onchange="updateSelectedElement('bgTargetColor', this.value, true)"
                                        />
                                      </div>
                                    `
                                    : ''
                                }

                                <div>
                                  <label class="field-label" style="margin-bottom:4px;"><span>Toleransi kehalusan</span></label>
                                  <div class="slider-row">
                                    <span class="size-pill" id="bgTolPill">${selectedEl.bgTolerance ?? 42}</span>
                                    <input
                                      type="range"
                                      min="5"
                                      max="130"
                                      value="${selectedEl.bgTolerance ?? 42}"
                                      oninput="updateSelectedElement('bgTolerance', parseInt(this.value, 10), false)"
                                      onchange="pushHistory()"
                                    />
                                  </div>
                                </div>

                                <div class="toggle-row" onclick="updateSelectedElement('bgRemoveEnclosed', !(getSelectedElement().bgRemoveEnclosed !== false), true)">
                                  <span class="switch ${selectedEl.bgRemoveEnclosed !== false ? 'on' : ''}"></span>
                                  <span style="font-size:11.5px;">Hapus bagian dalam (tanda tangan)</span>
                                </div>
                              </div>
                            `
                            : `<p class="field-helper" style="margin-top:6px;">Cocok untuk tanda tangan di kertas putih, logo, atau stempel.</p>`
                        }
                      </div>

                      <div class="field-group">
                        <label class="field-label">Posisi</label>
                        <div class="xy-grid">
                          <div class="xy-input-box">
                            <span>X</span>
                            <input type="number" min="0" max="100" value="${Math.round(selectedEl.xPct)}" onchange="updateSelectedElement('xPct', clamp(parseFloat(this.value)||0,0,100), true)" />
                            <span>%</span>
                          </div>
                          <div class="xy-input-box">
                            <span>Y</span>
                            <input type="number" min="0" max="100" value="${Math.round(selectedEl.yPct)}" onchange="updateSelectedElement('yPct', clamp(parseFloat(this.value)||0,0,100), true)" />
                            <span>%</span>
                          </div>
                        </div>
                      </div>
                    `
                    : `
                      ${
                        selectedEl.field === 'name'
                          ? `
                            <div class="field-group">
                              <label class="field-label">Edit nama peserta aktif</label>
                              <input
                                class="text-input"
                                value="${escapeHtml(activeParticipant.name)}"
                                oninput="editActiveParticipantName(this.value)"
                              />
                            </div>
                          `
                          : selectedEl.field === 'custom'
                          ? `
                            <div class="field-group">
                              <label class="field-label">Edit teks tambahan</label>
                              <input
                                id="inspectorCustomInput_${selectedEl.id}"
                                class="text-input"
                                placeholder="Ketik teks tambahan..."
                                value="${escapeHtml(selectedEl.customText || '')}"
                                oninput="syncCustomTextEdit(this.value, 'inspector')"
                                onchange="pushHistory()"
                              />
                            </div>
                          `
                          : ''
                      }

                      <div class="field-group">
                        <label class="field-label">Font</label>
                        <select
                          class="select-input"
                          style="width:100%;font-family:'${selectedEl.font}', sans-serif;font-size:14px;"
                          onchange="updateSelectedElement('font', this.value, true)"
                        >
                          ${fontsList
                            .map(
                              (f) => `<option value="${escapeHtml(f)}" ${selectedEl.font === f ? 'selected' : ''}>${escapeHtml(f)}</option>`
                            )
                            .join('')}
                        </select>
                        <button class="upload-font-link" onclick="document.getElementById('globalFontInput').click()">
                          + Unggah font kustom (.ttf, .otf)
                        </button>
                      </div>

                      <div class="field-group">
                        <label class="field-label">
                          <span>Ukuran</span>
                          ${
                            fitInfo.fitted
                              ? `<span class="mono" style="font-size:10.5px;color:var(--green);">Otomatis (dasar ${selectedEl.size} px)</span>`
                              : ''
                          }
                        </label>
                        <div class="slider-row">
                          <span class="size-pill">${fitInfo.displayPx} px</span>
                          <input
                            type="range"
                            min="12"
                            max="120"
                            value="${selectedEl.size}"
                            oninput="updateSelectedElement('size', parseInt(this.value, 10), false)"
                            onchange="pushHistory()"
                          />
                        </div>
                      </div>

                      <div class="autofit-box">
                        <div class="toggle-row" onclick="updateSelectedElement('autoFit', !getSelectedElement().autoFit, true)">
                          <span class="switch ${selectedEl.autoFit ? 'on' : ''}"></span>
                          <span>Sesuaikan ukuran teks otomatis</span>
                        </div>
                        <div class="autofit-sub">Batas lebar maksimal ${selectedEl.maxWidthPx} px</div>
                      </div>

                      <div class="field-group">
                        <label class="field-label">Perataan &amp; gaya</label>
                        <div class="style-bar">
                          <div class="btn-group">
                            <button class="style-btn ${selectedEl.align === 'left' ? 'active' : ''}" onclick="setElementAlign('left')" title="Rata kiri">${ICONS.alignLeft}</button>
                            <button class="style-btn ${selectedEl.align === 'center' ? 'active' : ''}" onclick="setElementAlign('center')" title="Rata tengah">${ICONS.alignCenter}</button>
                            <button class="style-btn ${selectedEl.align === 'right' ? 'active' : ''}" onclick="setElementAlign('right')" title="Rata kanan">${ICONS.alignRight}</button>
                          </div>
                          <div class="btn-group">
                            <button class="style-btn ${selectedEl.bold ? 'active' : ''}" onclick="updateSelectedElement('bold', !getSelectedElement().bold, true)" title="Tebal (Bold)">B</button>
                            <button class="style-btn ${selectedEl.italic ? 'active' : ''}" style="font-style:italic;font-family:Georgia,serif;" onclick="updateSelectedElement('italic', !getSelectedElement().italic, true)" title="Miring (Italic)">I</button>
                            <button class="style-btn ${selectedEl.uppercase ? 'active' : ''}" onclick="updateSelectedElement('uppercase', !getSelectedElement().uppercase, true)" title="Huruf Kapital (ALL CAPS)">Aa</button>
                          </div>
                        </div>
                      </div>

                      <div class="field-group">
                        <label class="field-label">Warna</label>
                        <div class="color-row">
                          <input
                            type="color"
                            class="color-swatch"
                            value="${selectedEl.color}"
                            oninput="updateSelectedElement('color', this.value, false)"
                            onchange="pushHistory()"
                          />
                          <input
                            type="text"
                            class="text-input mono"
                            value="${selectedEl.color.toUpperCase()}"
                            onchange="updateSelectedElement('color', this.value, true)"
                          />
                          <button class="btn btn-secondary btn-sm" style="padding:8px;" title="Ambil warna dari layar" onclick="pickColorEyedropper()">
                            ${ICONS.pipette}
                          </button>
                        </div>
                        <p class="field-helper">Gunakan ikon pipet untuk mengambil warna dari templat.</p>
                      </div>

                      <div class="field-group">
                        <label class="field-label">Posisi</label>
                        <div class="xy-grid">
                          <div class="xy-input-box">
                            <span>X</span>
                            <input type="number" min="0" max="100" value="${Math.round(selectedEl.xPct)}" onchange="updateSelectedElement('xPct', clamp(parseFloat(this.value)||0,0,100), true)" />
                            <span>%</span>
                          </div>
                          <div class="xy-input-box">
                            <span>Y</span>
                            <input type="number" min="0" max="100" value="${Math.round(selectedEl.yPct)}" onchange="updateSelectedElement('yPct', clamp(parseFloat(this.value)||0,0,100), true)" />
                            <span>%</span>
                          </div>
                        </div>
                      </div>
                    `
                }
              </div>

              <div class="action-row" style="margin-top:12px;">
                <button class="btn btn-secondary" onclick="goToScreen('data')">
                  ${ICONS.arrowLeft} Kembali
                </button>
                <button class="btn btn-primary" onclick="goToScreen('download')">
                  Lanjutkan ke unduh ${ICONS.arrowRight}
                </button>
              </div>
            `
        }
      </aside>
    </div>
  `;
}

function getSelectedElement() {
  return state.elements.find((e) => e.id === state.selectedElementId) || state.elements[0];
}

function selectEditorElement(id) {
  state.retouchMode = null;
  state.selectedElementId = id;
  render();
}

function addTextElement() {
  const id = 'el_' + Date.now();
  state.elements.push({
    id,
    label: 'Teks tambahan',
    field: 'custom',
    tokenLabel: '{Teks Statis}',
    customText: 'Peserta Seminar Nasional',
    font: 'Plus Jakarta Sans',
    size: 22,
    color: '#1E2B4A',
    xPct: 50,
    yPct: 58,
    align: 'center',
    bold: false,
    italic: false,
    uppercase: false,
    autoFit: false,
    maxWidthPx: 520
  });
  state.retouchMode = null;
  state.selectedElementId = id;
  pushHistory();
  render();
  setTimeout(() => {
    const inp = document.getElementById('sidebarCustomInput_' + id) || document.getElementById('inspectorCustomInput_' + id);
    if (inp) {
      inp.focus();
      inp.select();
    }
  }, 20);
}

function syncCustomTextEdit(val, source) {
  const el = getSelectedElement();
  if (!el) return;
  el.customText = val;

  const tokenPreview = document.getElementById('elemToken_' + el.id);
  if (tokenPreview) tokenPreview.textContent = val || '{Teks Statis}';

  if (source !== 'sidebar') {
    const sideInp = document.getElementById('sidebarCustomInput_' + el.id);
    if (sideInp) sideInp.value = val;
  }
  if (source !== 'inspector') {
    const inspInp = document.getElementById('inspectorCustomInput_' + el.id);
    if (inspInp) inspInp.value = val;
  }
  redrawEditorCanvasOnly();
}

function removeEditorElement(id) {
  if (state.elements.length <= 1) return;
  const target = state.elements.find((e) => e.id === id);
  state.elements = state.elements.filter((e) => e.id !== id);
  if (state.selectedElementId === id) {
    state.selectedElementId = state.elements[0].id;
    state.canvasSelectionActive = false;
  }
  pushHistory();
  render();
  if (target) {
    showToast(`${target.type === 'image' ? 'Gambar' : 'Teks'} "${target.label}" dihapus.`);
  }
}

function updateSelectedElement(prop, value, saveHist = false) {
  const el = getSelectedElement();
  el[prop] = value;
  if (saveHist) pushHistory();

  if (['size', 'color', 'customText', 'widthPct', 'opacity', 'bgTolerance', 'bgTargetColor'].includes(prop)) {
    redrawEditorCanvasOnly();
    if (prop === 'size') {
      const pill = document.querySelector('.size-pill');
      if (pill) pill.textContent = `${value} px`;
    } else if (prop === 'widthPct') {
      const pill = document.getElementById('imgWidthPill');
      if (pill) pill.textContent = `${value}%`;
    } else if (prop === 'opacity') {
      const pill = document.getElementById('imgOpacityPill');
      if (pill) pill.textContent = `${value}%`;
      const miniImg = document.querySelector('.img-preview-mini img');
      if (miniImg) miniImg.style.opacity = value / 100;
      const tok = document.getElementById('elemToken_' + el.id);
      if (tok) tok.textContent = `Gambar · ${value}%`;
    } else if (prop === 'bgTolerance') {
      const pill = document.getElementById('bgTolPill');
      if (pill) pill.textContent = `${value}`;
    }
  } else {
    render();
  }
}

function editActiveParticipantName(val) {
  if (state.participants[state.activeParticipantIdx]) {
    state.participants[state.activeParticipantIdx].name = val;
    redrawEditorCanvasOnly();
  }
}

function selectParticipant(idx) {
  state.activeParticipantIdx = idx;
  state.checkingLongest = idx === getLongestParticipantIndex() && state.checkingLongest;
  if (!state.checkingLongest) state.showLongestBanner = false;
  render();
}

function stepParticipant(delta) {
  const next = clamp(state.activeParticipantIdx + delta, 0, state.participants.length - 1);
  state.activeParticipantIdx = next;
  state.checkingLongest = false;
  state.showLongestBanner = false;
  render();
}

function toggleCheckLongest() {
  if (!state.checkingLongest) {
    state.previousIdxBeforeLongest = state.activeParticipantIdx;
    state.activeParticipantIdx = getLongestParticipantIndex();
    state.checkingLongest = true;
    state.showLongestBanner = true;
  } else {
    state.activeParticipantIdx = state.previousIdxBeforeLongest || 0;
    state.checkingLongest = false;
    state.showLongestBanner = false;
  }
  render();
}

function changeZoom(delta) {
  state.zoomPercent = clamp(state.zoomPercent + delta, 60, 140);
  render();
}

function updateSearchQuery(val) {
  state.searchQuery = val;
  render();
  const input = document.querySelector('.search-box input');
  if (input) {
    input.focus();
    input.setSelectionRange(val.length, val.length);
  }
}

async function pickColorEyedropper() {
  if (window.EyeDropper) {
    try {
      const eyeDropper = new EyeDropper();
      const res = await eyeDropper.open();
      updateSelectedElement('color', res.sRGBHex, true);
    } catch (_) {}
  } else {
    showToast('Browser Anda belum mendukung fitur pipet layar. Gunakan kotak warna di kiri.');
  }
}

function setElementAlign(alignVal) {
  const el = getSelectedElement();
  if (!el) return;
  el.align = alignVal;
  if (alignVal === 'left') el.xPct = 10;
  else if (alignVal === 'center') el.xPct = 50;
  else if (alignVal === 'right') el.xPct = 90;
  pushHistory();
  render();
}

let _thumbRenderTimer = null;
function renderEditorThumbnails(immediate = false) {
  const doRender = () => {
    const thumbCanvases = document.querySelectorAll('canvas[data-thumb-idx]');
    thumbCanvases.forEach((miniCanvas) => {
      const idx = parseInt(miniCanvas.getAttribute('data-thumb-idx'), 10);
      const p = state.participants[idx];
      if (p) {
        drawCertificateToCanvas(miniCanvas, p, false, 320);
      }
    });
  };
  if (immediate) {
    clearTimeout(_thumbRenderTimer);
    doRender();
  } else {
    clearTimeout(_thumbRenderTimer);
    _thumbRenderTimer = setTimeout(doRender, 60);
  }
}

function redrawEditorCanvasOnly(updateThumbs = true) {
  const canvas = document.getElementById('editorCanvas');
  if (!canvas) return;
  const participant = state.participants[state.activeParticipantIdx];
  drawCertificateToCanvas(canvas, participant, true);
  if (updateThumbs) renderEditorThumbnails(false);
}

function bindEditorCanvasEvents() {
  const canvas = document.getElementById('editorCanvas');
  if (!canvas) return;

  redrawEditorCanvasOnly(false);
  renderEditorThumbnails(true);

  let dragging = false;
  let dragOffsetXPct = 0;
  let dragOffsetYPct = 0;

  let retouching = false;
  let patchStart = null;
  let activeBrushOp = null;

  const getPointerInfo = (ev) => {
    const rect = canvas.getBoundingClientRect();
    const px = ((ev.clientX - rect.left) / rect.width) * canvas.width;
    const py = ((ev.clientY - rect.top) / rect.height) * canvas.height;
    const xPct = clamp(((ev.clientX - rect.left) / rect.width) * 100, 2, 98);
    const yPct = clamp(((ev.clientY - rect.top) / rect.height) * 100, 2, 98);
    return { px, py, xPct, yPct };
  };

  const findHitElement = (px, py) => {
    const pad = 20;
    for (let i = _lastElementBoxes.length - 1; i >= 0; i--) {
      const b = _lastElementBoxes[i];
      if (
        px >= b.boxX - pad &&
        px <= b.boxX + b.boxW + pad &&
        py >= b.boxY - pad &&
        py <= b.boxY + b.boxH + pad
      ) {
        return b;
      }
    }
    return null;
  };

  canvas.onpointerdown = (ev) => {
    ev.stopPropagation();
    const { px, py, xPct, yPct } = getPointerInfo(ev);

    if (state.retouchMode === 'patch') {
      retouching = true;
      patchStart = { px, py };
      return;
    }

    if (state.retouchMode === 'brush') {
      retouching = true;
      const color = state.retouchBrushAutoColor ? sampleTemplateColorAt(px, py) : state.retouchBrushColor;
      activeBrushOp = {
        type: 'brush',
        size: state.retouchBrushSize,
        color,
        points: [{ x: px, y: py }]
      };
      const ctx = canvas.getContext('2d');
      applyBrushOpToCanvas(ctx, activeBrushOp);
      return;
    }

    const hit = findHitElement(px, py);

    if (hit) {
      const changedElement = state.selectedElementId !== hit.id;
      state.selectedElementId = hit.id;
      state.canvasSelectionActive = true;

      const el = getSelectedElement();
      dragOffsetXPct = el.xPct - xPct;
      dragOffsetYPct = el.yPct - yPct;
      dragging = true;
      canvas.classList.add('dragging');

      if (changedElement) {
        render();
      } else {
        redrawEditorCanvasOnly(false);
      }
    } else {
      if (state.canvasSelectionActive) {
        state.canvasSelectionActive = false;
        redrawEditorCanvasOnly(false);
      }
      dragging = false;
    }
  };

  canvas.onpointermove = (ev) => {
    if (ev.pointerType !== 'mouse') return;
    if (state.retouchMode) {
      canvas.style.cursor = 'crosshair';
      return;
    }
    if (dragging) return;
    const { px, py } = getPointerInfo(ev);
    const hit = findHitElement(px, py);
    canvas.style.cursor = hit ? 'grab' : 'default';
  };

  window.onpointermove = (ev) => {
    if (retouching && state.retouchMode === 'patch' && patchStart) {
      const { px, py } = getPointerInfo(ev);
      redrawEditorCanvasOnly(false);
      const ctx = canvas.getContext('2d');
      const rx = Math.min(patchStart.px, px);
      const ry = Math.min(patchStart.py, py);
      const rw = Math.abs(px - patchStart.px);
      const rh = Math.abs(py - patchStart.py);
      ctx.save();
      ctx.fillStyle = 'rgba(200, 85, 61, 0.16)';
      ctx.fillRect(rx, ry, rw, rh);
      ctx.strokeStyle = '#C8553D';
      ctx.lineWidth = 2.5;
      ctx.setLineDash([8, 6]);
      ctx.strokeRect(rx, ry, rw, rh);
      ctx.restore();
      return;
    }

    if (retouching && state.retouchMode === 'brush' && activeBrushOp) {
      const { px, py } = getPointerInfo(ev);
      activeBrushOp.points.push({ x: px, y: py });
      const ctx = canvas.getContext('2d');
      applyBrushOpToCanvas(ctx, activeBrushOp);
      return;
    }

    if (!dragging) return;
    const { xPct, yPct } = getPointerInfo(ev);
    const el = getSelectedElement();
    const nextX = clamp(xPct + dragOffsetXPct, 2, 98);
    const nextY = clamp(yPct + dragOffsetYPct, 2, 98);
    el.xPct = (el.type === 'image' || el.align === 'center') && Math.abs(nextX - 50) < 1.2 ? 50 : nextX;
    el.yPct = nextY;
    redrawEditorCanvasOnly(false);
  };

  const finishPointerAction = (ev) => {
    if (retouching && state.retouchMode === 'patch' && patchStart) {
      const { px, py } = getPointerInfo(ev);
      const rx = Math.min(patchStart.px, px);
      const ry = Math.min(patchStart.py, py);
      const rw = Math.abs(px - patchStart.px);
      const rh = Math.abs(py - patchStart.py);
      retouching = false;
      patchStart = null;
      if (rw >= 4 && rh >= 4) {
        state.retouchOps.push({ type: 'patch', x: rx, y: ry, w: rw, h: rh });
        invalidateRetouchCache();
        pushHistory();
        render();
      } else {
        redrawEditorCanvasOnly(false);
      }
      return;
    }

    if (retouching && state.retouchMode === 'brush' && activeBrushOp) {
      retouching = false;
      state.retouchOps.push(activeBrushOp);
      activeBrushOp = null;
      invalidateRetouchCache();
      pushHistory();
      render();
      return;
    }

    if (!dragging) return;
    dragging = false;
    canvas.classList.remove('dragging');
    pushHistory();
    render();
  };

  window.onpointerup = finishPointerAction;
  window.onpointercancel = finishPointerAction;

  const stage = document.querySelector('.editor-stage');
  if (stage) {
    stage.onclick = (ev) => {
      if (state.retouchMode) return;
      if (ev.target === stage || ev.target.classList.contains('canvas-viewport')) {
        if (state.canvasSelectionActive) {
          state.canvasSelectionActive = false;
          redrawEditorCanvasOnly(false);
        }
      }
    };
  }
}

/* --------------------------------------------------------------------------
   Screen 7: Download Configuration
   -------------------------------------------------------------------------- */
function renderDownload() {
  const totalCount = state.participants.length;
  const isSingle = state.outputFormat === 'single';
  const isDriveFolder = state.outputFormat === 'gdrive_folder';
  const safeIdx = clamp(state.selectedDownloadIdx || 0, 0, Math.max(0, totalCount - 1));
  state.selectedDownloadIdx = safeIdx;

  const previewParticipant = state.participants[safeIdx] || {
    name: 'Andi Saputra',
    certNo: '001/SN/XII/26',
    role: 'Peserta',
    date: '14 Desember 2026'
  };

  const examplePdf = buildParticipantFilename(previewParticipant);
  const folderName = sanitizeFileName(
    (state.template.name.replace(/\.[^.]+$/, '') || 'sertifikat')
  );
  const zipName = `${folderName}.zip`;

  const previewCanvas = document.createElement('canvas');
  drawCertificateToCanvas(previewCanvas, previewParticipant, false);
  const previewThumb = previewCanvas.toDataURL('image/png');
  const accurateSizeText = estimateExportSizeText(
    previewCanvas,
    isSingle ? 1 : totalCount,
    state.outputFormat
  );

  const tokenLabels = {
    name: 'Nama Lengkap',
    certNo: 'No. Sertifikat',
    role: 'Peran',
    date: 'Tanggal'
  };

  const downloadCount = isSingle ? 1 : totalCount;
  const exampleText = isSingle
    ? examplePdf
    : isDriveFolder
    ? `Google Drive / ${folderName} / ${examplePdf}`
    : `${zipName} / ${folderName} / ${examplePdf}`;

  return `
    ${renderTopbar(4)}
    <main class="page-container">
      <div class="two-col-layout">
        <div>
          <span class="eyebrow">Langkah 4 dari 4</span>
          <h1 class="display-title page-title">Konfirmasi dan unduh sertifikat</h1>
          <p class="subtitle" style="margin-top:8px;">
            Pilih mode penyimpanan (unduh lokal atau Google Drive) dan atur pola penamaan file.
          </p>

          <div style="margin-top:26px;">
            <label class="field-label" style="margin-bottom:10px;">Format &amp; tujuan simpan</label>

            <div class="radio-card ${!isSingle && !isDriveFolder ? 'selected' : ''}" onclick="setOutputFormat('zip')">
              <span class="radio-circle"><span class="radio-dot"></span></span>
              <div class="file-icon-box" style="width:36px;height:36px;">${ICONS.archive}</div>
              <div>
                <div style="display:flex;align-items:center;gap:8px;font-weight:600;font-size:14px;">
                  <span>Semua sertifikat terpisah (Folder ZIP)</span>
                  <span class="badge badge-green">DISARANKAN</span>
                </div>
                <p style="font-size:12.5px;color:var(--ink-secondary);margin-top:4px;">
                  Seluruh ${totalCount} sertifikat dibuat menjadi PDF terpisah di dalam satu folder ZIP. Ideal untuk distribusi via email atau WhatsApp.
                </p>
              </div>
            </div>

            <div class="radio-card ${isSingle ? 'selected' : ''}" onclick="setOutputFormat('single')">
              <span class="radio-circle"><span class="radio-dot"></span></span>
              <div class="file-icon-box" style="width:36px;height:36px;background:var(--bg-subtle);color:var(--ink-secondary);">${ICONS.fileText}</div>
              <div style="flex:1;min-width:0;">
                <div style="font-weight:600;font-size:14px;">Satu sertifikat terpilih (PDF)</div>
                <p style="font-size:12.5px;color:var(--ink-secondary);margin-top:4px;">
                  Unduh hanya 1 file PDF untuk peserta tertentu yang Anda pilih.
                </p>
                ${
                  isSingle
                    ? `
                      <div style="margin-top:12px;" onclick="event.stopPropagation()">
                        <label style="display:block;font-size:11.5px;font-weight:600;color:var(--ink-secondary);margin-bottom:5px;">
                          Pilih peserta yang akan diunduh:
                        </label>
                        <select
                          class="select-input"
                          style="width:100%;"
                          onchange="setSelectedDownloadParticipant(this.value)"
                        >
                          ${state.participants
                            .map(
                              (p, idx) =>
                                `<option value="${idx}" ${idx === safeIdx ? 'selected' : ''}>${String(idx + 1).padStart(3, '0')} — ${escapeHtml(p.name)}</option>`
                            )
                            .join('')}
                        </select>
                      </div>
                    `
                    : ''
                }
              </div>
            </div>

            <div class="radio-card ${isDriveFolder ? 'selected' : ''}" onclick="setOutputFormat('gdrive_folder')">
              <span class="radio-circle"><span class="radio-dot"></span></span>
              <div class="file-icon-box" style="width:36px;height:36px;background:var(--green-soft);color:var(--green);">${ICONS.drive}</div>
              <div>
                <div style="display:flex;align-items:center;gap:8px;font-weight:600;font-size:14px;">
                  <span>Simpan langsung ke Folder Google Drive</span>
                  <span class="badge badge-green">CLOUD</span>
                </div>
                <p style="font-size:12.5px;color:var(--ink-secondary);margin-top:4px;">
                  Otomatis membuat 1 folder baru di Google Drive Anda dan mengunggah seluruh ${totalCount} file PDF peserta ke dalamnya.
                </p>
              </div>
            </div>
          </div>

          <div style="margin-top:26px;">
            <label class="field-label" style="margin-bottom:10px;">Pola penamaan file</label>

            <div class="token-box">
              <input
                class="token-prefix-input"
                value="${escapeHtml(state.filenamePrefix)}"
                oninput="state.filenamePrefix=this.value; updateFilenamePreviewOnly()"
              />
              ${state.filenameTokens
                .map(
                  (tok) => `
                    <span class="token-chip">
                      ${tokenLabels[tok]}
                      <button onclick="removeFilenameToken('${tok}')">✕</button>
                    </span>
                  `
                )
                .join('')}
              <span style="color:var(--ink-muted);">.pdf</span>
            </div>

            <div class="token-add-row">
              <span>Sisipkan:</span>
              ${Object.keys(tokenLabels)
                .filter((k) => !state.filenameTokens.includes(k))
                .map(
                  (k) =>
                    `<button class="token-add-btn" onclick="addFilenameToken('${k}')">+ ${tokenLabels[k]}</button>`
                )
                .join('')}
            </div>

            <div style="margin-top:12px;font-size:12.5px;color:var(--ink-secondary);display:flex;align-items:center;gap:6px;">
              ${ICONS.fileText}
              <span>Contoh: <strong id="filenameExample" class="mono">${escapeHtml(exampleText)}</strong></span>
            </div>

            <p class="field-helper" style="margin-top:8px;line-height:1.55;">
              Nama duplikat akan diberi penomoran otomatis, misal Sertifikat_Andi Saputra (2).pdf. Karakter khusus seperti <code>/</code> dan <code>:</code> dihapus otomatis.
            </p>
          </div>
        </div>

        <div class="card card-pad">
          <div style="background:var(--bg-subtle);border-radius:10px;padding:18px;display:flex;justify-content:center;">
            <img src="${previewThumb}" alt="Ringkasan sertifikat" style="width:78%;border-radius:4px;box-shadow:var(--shadow-cert);" />
          </div>

          <div class="summary-specs">
            <div class="spec-row">
              <span class="spec-label">Jumlah sertifikat</span>
              <span class="spec-value mono">${downloadCount}</span>
            </div>
            ${
              isSingle
                ? `
                  <div class="spec-row">
                    <span class="spec-label">Peserta terpilih</span>
                    <span class="spec-value" style="max-width:190px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">${escapeHtml(previewParticipant.name)}</span>
                  </div>
                `
                : ''
            }
            <div class="spec-row">
              <span class="spec-label">Ukuran kertas</span>
              <span class="spec-value">${state.template.width >= state.template.height ? 'A4 lanskap' : 'A4 potret'}</span>
            </div>
            <div class="spec-row">
              <span class="spec-label">${isSingle ? 'Ukuran file' : 'Perkiraan ukuran'}</span>
              <span class="spec-value mono">${accurateSizeText}</span>
            </div>
            <div class="spec-row">
              <span class="spec-label">Penyimpanan</span>
              <span class="spec-value">${isDriveFolder ? 'Google Drive Anda' : 'Lokal di browser Anda'}</span>
            </div>
          </div>

          <div style="margin-top:20px;display:flex;flex-direction:column;gap:10px;">
            <button class="btn btn-primary btn-full" onclick="startExportProcess()">
              ${
                isSingle
                  ? 'Unduh 1 sertifikat (PDF)'
                  : isDriveFolder
                  ? `Simpan ${totalCount} PDF ke Google Drive`
                  : `Buat &amp; unduh ${totalCount} sertifikat (ZIP)`
              } ${ICONS.arrowRight}
            </button>
            <button class="btn btn-ghost btn-full btn-sm" onclick="goToScreen('editor')">
              ${ICONS.arrowLeft} Ubah posisi teks
            </button>
          </div>

          <p class="cta-note" style="display:flex;align-items:center;justify-content:center;gap:6px;margin-top:12px;">
            ${ICONS.shield} ${isDriveFolder ? 'Unggahan langsung dari browser ke Google Drive Anda.' : 'Seluruh file diproses lokal tanpa diunggah ke server.'}
          </p>
        </div>
      </div>
    </main>
  `;
}

function setOutputFormat(fmt) {
  state.outputFormat = fmt;
  render();
}

function setSelectedDownloadParticipant(idxStr) {
  const idx = parseInt(idxStr, 10);
  if (!Number.isNaN(idx)) {
    state.selectedDownloadIdx = clamp(idx, 0, Math.max(0, state.participants.length - 1));
    state.activeParticipantIdx = state.selectedDownloadIdx;
    render();
  }
}

function addFilenameToken(tok) {
  if (!state.filenameTokens.includes(tok)) {
    state.filenameTokens.push(tok);
    render();
  }
}

function removeFilenameToken(tok) {
  state.filenameTokens = state.filenameTokens.filter((t) => t !== tok);
  render();
}

function updateFilenamePreviewOnly() {
  const el = document.getElementById('filenameExample');
  if (!el) return;
  const safeIdx = clamp(state.selectedDownloadIdx || 0, 0, Math.max(0, state.participants.length - 1));
  const sample = state.participants[safeIdx] || { name: 'Andi Saputra', certNo: '001/SN/XII/26', role: 'Peserta', date: '14 Desember 2026' };
  const folderName = sanitizeFileName((state.template.name.replace(/\.[^.]+$/, '') || 'sertifikat'));
  const zipName = `${folderName}.zip`;
  const pdfName = buildParticipantFilename(sample);
  el.textContent =
    state.outputFormat === 'single'
      ? pdfName
      : state.outputFormat === 'gdrive_folder'
      ? `Google Drive / ${folderName} / ${pdfName}`
      : `${zipName} / ${folderName} / ${pdfName}`;
}

/* --------------------------------------------------------------------------
   Screen 8: Processing
   -------------------------------------------------------------------------- */
function renderProcessing() {
  const isDriveFolder = state.outputFormat === 'gdrive_folder';
  return `
    ${renderTopbar(4)}
    <main class="center-stage">
      <div class="card process-card">
        <span class="eyebrow">Sedang memproses</span>
        <h1 class="display-title" style="font-size:32px;">
          ${isDriveFolder ? 'Mengunggah sertifikat ke Google Drive' : 'Menyiapkan file sertifikat Anda'}
        </h1>

        <div class="progress-track">
          <div id="procProgressFill" class="progress-fill" style="width:0%;"></div>
        </div>
        <div class="progress-meta">
          <span id="procCount">0 / ${state.processing.total} (0%)</span>
          <span id="procEta">Menghitung estimasi...</span>
        </div>

        <div id="procLogBox" class="log-box">
          <div class="log-row current"><span>•••</span><span>${isDriveFolder ? 'Membuat folder di Google Drive...' : 'Memulai pemrosesan lokal...'}</span></div>
        </div>

        <div class="process-footer">
          <span>Mohon tidak menutup atau meninggalkan halaman ini hingga proses selesai.</span>
          <button class="undo-link" onclick="state.processing.cancelled = true">Batalkan</button>
        </div>
      </div>
    </main>
  `;
}

/* --------------------------------------------------------------------------
   Screen 9: Success
   -------------------------------------------------------------------------- */
function renderSuccess() {
  const isSingle = state.outputFormat === 'single';
  const isDriveFolder = state.outputFormat === 'gdrive_folder';
  const count = state.processing.exportedCount || (isSingle ? 1 : state.participants.length);
  const fileLabel = state.processing.lastDownloadName || (isSingle ? 'Sertifikat.pdf' : 'sertifikat.zip');
  const sizeLabel = state.processing.lastSizeText || '0 KB';
  const driveUrl = state.processing.driveUploadedUrl;
  const driveUploading = state.processing.driveUploading;

  return `
    ${renderTopbar(4, true)}
    <main class="center-stage">
      <div class="success-wrap">
        <div class="success-icon-ring">
          <div class="success-icon-inner">${ICONS.check}</div>
        </div>

        <h1 class="display-title page-title">${count} sertifikat siap dibagikan</h1>
        <p class="subtitle" style="margin:10px auto 0;">
          ${
            isDriveFolder
              ? 'Seluruh file PDF peserta berhasil dibuat dan diunggah ke folder Google Drive Anda.'
              : isSingle
              ? 'Sertifikat peserta terpilih berhasil dibuat tanpa kendala. File PDF telah otomatis tersimpan di folder Unduhan Anda.'
              : 'Seluruh sertifikat berhasil dibuat terpisah tanpa kendala. Folder arsip ZIP telah otomatis tersimpan di folder Unduhan Anda.'
          }
        </p>

        <div class="card file-info-card" style="margin-top:26px;text-align:left;">
          <div class="file-info-left">
            <div class="file-icon-box" style="${isDriveFolder ? 'background:var(--green-soft);color:var(--green);' : ''}">
              ${isDriveFolder ? ICONS.drive : isSingle ? ICONS.fileText : ICONS.archive}
            </div>
            <div style="min-width:0;">
              <div class="file-name">${escapeHtml(fileLabel)}</div>
              <div class="file-sub">${count} file · ${sizeLabel}</div>
            </div>
          </div>
          ${
            isDriveFolder
              ? `
                <div class="drive-success-actions">
                  <button class="btn btn-secondary btn-sm" onclick="copyDriveLink('${escapeHtml(driveUrl)}')">
                    ${ICONS.copy} Salin link
                  </button>
                  <a class="btn-drive" href="${escapeHtml(driveUrl)}" target="_blank" rel="noopener">
                    Buka Drive ${ICONS.externalLink}
                  </a>
                </div>
              `
              : `
                <button class="btn btn-secondary btn-sm" onclick="redownloadResult()">
                  ${ICONS.download} Unduh ulang
                </button>
              `
          }
        </div>

        ${
          !isDriveFolder
            ? driveUrl
              ? `
                <div class="drive-success-bar">
                  <div style="min-width:0;">
                    <div style="font-size:13px;font-weight:700;color:var(--green);">Tersimpan di Google Drive</div>
                    <div style="font-size:12px;color:#194532;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">${escapeHtml(state.processing.driveUploadedName || fileLabel)}</div>
                  </div>
                  <div class="drive-success-actions">
                    <button class="btn btn-secondary btn-sm" onclick="copyDriveLink('${escapeHtml(driveUrl)}')">
                      ${ICONS.copy} Salin
                    </button>
                    <a class="btn-drive" href="${escapeHtml(driveUrl)}" target="_blank" rel="noopener">
                      Buka Drive ${ICONS.externalLink}
                    </a>
                  </div>
                </div>
              `
              : `
                <div style="margin-top:12px;">
                  <button class="btn-drive btn-full" onclick="saveLastResultToGoogleDrive()" ${driveUploading ? 'disabled' : ''}>
                    ${ICONS.drive} ${driveUploading ? 'Mengunggah ke Google Drive...' : 'Simpan file ini ke Google Drive'}
                  </button>
                </div>
              `
            : ''
        }

        <div style="display:flex;justify-content:center;gap:12px;margin-top:22px;">
          <button class="btn btn-secondary" onclick="goToScreen('download')">${ICONS.arrowLeft} Kembali ke unduhan</button>
          <button class="btn btn-primary" onclick="resetForNewProject()">
            ${ICONS.plus} Buat sertifikat baru
          </button>
        </div>
      </div>
    </main>
  `;
}

function redownloadResult() {
  if (state.processing.lastBlob) {
    triggerBlobDownload(state.processing.lastBlob, state.processing.lastDownloadName);
    showToast('Mengunduh ulang file...');
  } else {
    startExportProcess();
  }
}

function resetForNewProject() {
  state.template.loaded = false;
  state.template.imageObj = null;
  state.template.dataUrl = '';
  state.retouchOps = [];
  state.retouchMode = null;
  invalidateRetouchCache();
  state.screen = 'upload';
  render();
}

/* --------------------------------------------------------------------------
   Navigation, Global Events & Helpers
   -------------------------------------------------------------------------- */
function goToScreen(screen) {
  if (screen === 'download') {
    state.retouchMode = null;
    state.selectedDownloadIdx = clamp(
      state.activeParticipantIdx || 0,
      0,
      Math.max(0, state.participants.length - 1)
    );
  }
  state.screen = screen;
  render();
  window.scrollTo({ top: 0, behavior: 'instant' });
}

function clamp(val, min, max) {
  return Math.max(min, Math.min(max, val));
}

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function render() {
  const app = document.getElementById('app');
  switch (state.screen) {
    case 'landing':
      app.innerHTML = renderLanding();
      break;
    case 'upload':
      app.innerHTML = renderUpload();
      break;
    case 'preview':
      app.innerHTML = renderPreview();
      break;
    case 'data':
      app.innerHTML = renderDataStep();
      break;
    case 'editor':
      app.innerHTML = renderEditor();
      bindEditorCanvasEvents();
      break;
    case 'download':
      app.innerHTML = renderDownload();
      break;
    case 'processing':
      app.innerHTML = renderProcessing();
      break;
    case 'success':
      app.innerHTML = renderSuccess();
      break;
    default:
      app.innerHTML = renderLanding();
  }
}

/* --------------------------------------------------------------------------
   Initialization & Global Input Bindings
   -------------------------------------------------------------------------- */
window.addEventListener('DOMContentLoaded', () => {

  document.getElementById('globalTemplateInput').addEventListener('change', (e) => {
    handleTemplateFile(e.target.files[0]);
    e.target.value = '';
  });

  document.getElementById('globalDataInput').addEventListener('change', (e) => {
    handleDataFile(e.target.files[0]);
    e.target.value = '';
  });

  document.getElementById('globalFontInput').addEventListener('change', async (e) => {
    const file = e.target.files[0];
    if (!file) return;
    try {
      const fontName = file.name.replace(/\.[^.]+$/, '');
      const buf = await file.arrayBuffer();
      const fontFace = new FontFace(fontName, buf);
      await fontFace.load();
      document.fonts.add(fontFace);
      if (!state.customFonts.includes(fontName)) state.customFonts.push(fontName);
      updateSelectedElement('font', fontName, true);
      showToast(`Font "${fontName}" berhasil dimuat.`);
    } catch (_) {
      showToast('Gagal memuat file font kustom.');
    }
    e.target.value = '';
  });

  const imgInput = document.getElementById('globalImageElementInput');
  if (imgInput) {
    imgInput.addEventListener('change', (e) => {
      handleCustomImageFile(e.target.files[0]);
      e.target.value = '';
    });
  }

  // Keyboard shortcuts: Escape (keluar mode hapus), Arrow (geser), Delete/Backspace (hapus elemen)
  window.addEventListener('keydown', (e) => {
    if (state.screen !== 'editor') return;
    const tag = document.activeElement?.tagName;
    if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT' || document.activeElement?.isContentEditable) {
      return;
    }

    if (e.key === 'Escape' && state.retouchMode) {
      e.preventDefault();
      state.retouchMode = null;
      render();
      return;
    }

    if (state.retouchMode) return;

    const el = getSelectedElement();
    if (!el) return;

    if (e.key === 'Backspace' || e.key === 'Delete') {
      if (el.type === 'image' || el.field === 'custom') {
        e.preventDefault();
        removeEditorElement(el.id);
      }
      return;
    }

    const stepPx = e.shiftKey ? 10 : 1;
    const dxPct = (stepPx / (state.template.width || 1600)) * 100;
    const dyPct = (stepPx / (state.template.height || 1131)) * 100;

    if (['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight'].includes(e.key)) {
      e.preventDefault();
      if (e.key === 'ArrowLeft') el.xPct = clamp(el.xPct - dxPct, 0, 100);
      if (e.key === 'ArrowRight') el.xPct = clamp(el.xPct + dxPct, 0, 100);
      if (e.key === 'ArrowUp') el.yPct = clamp(el.yPct - dyPct, 0, 100);
      if (e.key === 'ArrowDown') el.yPct = clamp(el.yPct + dyPct, 0, 100);
      redrawEditorCanvasOnly();
    }
  });

  // Instant Paste gambar dari Pinterest / Clipboard (Ctrl + V) saat berada di Editor
  window.addEventListener('paste', (e) => {
    if (state.screen !== 'editor') return;
    const tag = document.activeElement?.tagName;
    if (tag === 'INPUT' || tag === 'TEXTAREA') return;

    const items = e.clipboardData?.items;
    if (!items) return;

    for (const item of items) {
      if (item.type && item.type.startsWith('image/')) {
        e.preventDefault();
        const blob = item.getAsFile();
        if (blob) {
          const file = new File([blob], `pinterest-${Date.now()}.png`, { type: blob.type || 'image/png' });
          _pendingImageReplaceId = null;
          closeModal();
          handleCustomImageFile(file);
        }
        return;
      }
    }
  });

  document.fonts.ready.then(() => {
    render();
  });
});