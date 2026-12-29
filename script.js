// =================================================================
// Konverter Faktur Pajak & PPh 21 (Excel DJP) -> XML Jurnal Accurate 5
// Satu halaman untuk 5 jenis data: faktur Keluaran, Masukan B1, B2, B3,
// dan lampiran SPT Masa PPh 21 (biaya & hutang gaji).
// =================================================================
"use strict";

const BRANCH_CODE = "1472498169";
const STORAGE_PREFIX = "fpconv.";

const MONTHS = [
  "Januari", "Februari", "Maret", "April", "Mei", "Juni",
  "Juli", "Agustus", "September", "Oktober", "November", "Desember",
];

// Nama bulan yang dikenali saat membaca Masa Pajak (Indonesia & Inggris)
const MONTH_ALIASES = [
  ["januari", "january"],
  ["februari", "pebruari", "february"],
  ["maret", "march"],
  ["april"],
  ["mei", "may"],
  ["juni", "june"],
  ["juli", "july"],
  ["agustus", "agt", "ags", "august"],
  ["september"],
  ["oktober", "october"],
  ["november", "nopember"],
  ["desember", "december"],
];

// Kolom Masa Pajak (mis. "Januari 2026") menentukan YY.MM pada nomor jurnal.
// File rekap faktur menamainya "Masa"; Masa Pajak diutamakan jika keduanya ada.
const PERIOD_COLUMNS = ["Masa Pajak", "Masa"];
const TAX_YEAR_COLUMNS = ["Tahun Pajak"];

// Faktur Masukan (B1/B2/B3): hanya status ini yang dijurnal. Faktur AMENDED
// (sudah diganti), CANCELED (batal), dan status lain dilewati. Hanya berlaku
// untuk file yang punya kolom Status; lampiran SPT Coretax tidak memilikinya.
const STATUS_COLUMN = "Status";
// Yang dicentang bisa diubah per jenis data; `defaultStatuses` = bawaannya.
const PURCHASE_STATUSES = ["APPROVED", "CREDITED", "UNCREDITED"];

// -----------------------------------------------------------------
// KONFIGURASI JENIS FAKTUR
// `columns` berisi nama-nama kolom Excel yang dicoba berurutan
// (kolom pertama yang ada isinya yang dipakai). Nama pertama adalah
// format lampiran SPT Masa PPN Coretax; sisanya format lama dan format
// daftar faktur (Nomor Faktur, Tanggal Faktur, Harga Jual / Penggantian, …).
// DPP jurnal = Harga Jual / Penggantian, bukan kolom DPP Nilai Lain.
// -----------------------------------------------------------------
const MODES = [
  {
    id: "keluaran",
    category: "sales",
    icon: "i-sales",
    title: "Faktur Pajak Keluaran A2",
    tag: "Penjualan",
    desc: "Faktur yang Anda terbitkan saat menjual barang/jasa ke pembeli.",
    prefix: "PENJ",
    party: "Pembeli",
    parseNum: parseFloat,
    descSep: " - ",
    // Kode transaksi 07 (FP 070…, PPN tidak dipungut): PPN tidak diakui,
    // piutang = penjualan = harga jual saja, tanpa baris PPN Keluaran.
    ppnIgnoredCodes: ["07"],
    codeColumns: ["Kode Transaksi", "Kode Jenis Transaksi"],
    schemaNote:
      "Kode transaksi 07 (PPN tidak dipungut): PPN tidak diakui, piutang & penjualan = Harga Jual saja, tanpa baris PPN Keluaran.",
    schemaStar: (a) => a.amount.includes("PPN"),
    columns: {
      invoiceNo: [
        "Nomor Faktur/Dokumen",
        "Nomor Faktur Pajak",
        "Faktur Pajak/Dokumen Tertentu/Nota Retur/Nota Pembatalan - Nomor",
        "Nomor Faktur",
      ],
      date: [
        "Tanggal Faktur/Dokumen",
        "Tanggal Faktur Pajak",
        "Faktur Pajak/Dokumen Tertentu/Nota Retur/Nota Pembatalan - Tanggal",
        "Tanggal Faktur",
      ],
      name: ["Nama Pembeli", "Nama Pembeli BKP/Penerima Manfaat BKP Tidak Berwujud/Penerima JKP"],
      npwp: ["NPWP/NIK Pembeli", "NPWP Pembeli / Identitas lainnya", "NPWP/NIK/Nomor Paspor", "NPWP Pembeli"],
      dpp: ["Harga Jual / Penggantian / DPP", "Harga Jual/Penggantian/DPP (Rupiah)", "Harga Jual / Penggantian"],
      ppn: ["PPN", "PPN (Rupiah)"],
    },
    accounts: [
      {
        key: "receivable", label: "Akun Piutang Usaha", side: "debit", amount: "DPP + PPN",
        hint: "Tagihan kepada pembeli (nilai faktur termasuk PPN).",
        suggestions: [["110302", "Piutang Usaha"]],
      },
      {
        key: "sales", label: "Akun Penjualan", side: "credit", amount: "DPP",
        hint: "Pendapatan dari penjualan barang/jasa (sebelum PPN).",
        suggestions: [["4000.03", "Penjualan"]],
      },
      {
        key: "tax", label: "Akun PPN Keluaran", side: "credit", amount: "PPN",
        hint: "PPN yang Anda pungut dari pembeli.",
        suggestions: [["2100.01", "PPN Penjualan"]],
      },
    ],
    // Faktur bernilai minus (retur) memakai akun ini sebagai pengganti akun `replaces`
    returAccount: {
      key: "salesReturn", replaces: "sales", label: "Akun Retur Penjualan", side: "debit", amount: "DPP",
      hint: "Menggantikan Akun Penjualan untuk faktur bernilai minus (retur).",
      suggestions: [],
    },
    lines(r, a, total) {
      return `
            <ACCOUNTLINE operation="Add">
                <KeyID>0</KeyID>
                <GLACCOUNT>${a.receivable}</GLACCOUNT>
                <GLAMOUNT>${total}</GLAMOUNT>
                <CUSTOMERNO>1000</CUSTOMERNO>
                <DESCRIPTION>${r.name} - ${r.invoiceNo}</DESCRIPTION>
                <RATE>1</RATE>
                <PRIMEAMOUNT>${total}</PRIMEAMOUNT>
                <TXDATE/>
                <POSTED/>
                <CURRENCYNAME>IDR</CURRENCYNAME>
            </ACCOUNTLINE>
            <ACCOUNTLINE operation="Add">
                <KeyID>1</KeyID>
                <GLACCOUNT>${a.sales}</GLACCOUNT>
                <GLAMOUNT>${-r.dpp}</GLAMOUNT>
                <DESCRIPTION>${r.name} - ${r.invoiceNo}</DESCRIPTION>
                <RATE>1</RATE>
                <PRIMEAMOUNT>${-r.dpp}</PRIMEAMOUNT>
                <TXDATE/>
                <POSTED/>
                <CURRENCYNAME>IDR</CURRENCYNAME>
            </ACCOUNTLINE>${
              r.ppnIgnored !== undefined
                ? ""
                : `
            <ACCOUNTLINE operation="Add">
                <KeyID>2</KeyID>
                <GLACCOUNT>${a.tax}</GLACCOUNT>
                <GLAMOUNT>${-r.ppn}</GLAMOUNT>
                <DESCRIPTION>PPN 12% - ${r.name}</DESCRIPTION>
                <RATE>1</RATE>
                <PRIMEAMOUNT>${-r.ppn}</PRIMEAMOUNT>
                <TXDATE/>
                <POSTED/>
                <CURRENCYNAME>IDR</CURRENCYNAME>
            </ACCOUNTLINE>`
            }`;
    },
  },
  {
    id: "b1",
    category: "purchase_b1",
    icon: "i-ship",
    title: "Faktur Pajak Masukan B1",
    tag: "Impor / PIB",
    desc: "Pembelian dari luar negeri (impor) dengan dokumen PIB.",
    prefix: "PIB",
    party: "Penjual",
    parseNum: parseFloat,
    descSep: "\n ",
    columns: {
      invoiceNo: ["Nomor Faktur/Dokumen", "Nomor Dokumen", "Nomor Faktur"],
      date: ["Tanggal Faktur/Dokumen", "Tanggal Dokumen", "Tanggal Faktur"],
      name: ["Nama Penjual"],
      npwp: ["NPWP/NIK Penjual", "NPWP Penjual"],
      dpp: ["Harga Jual / Penggantian / DPP", "DPP / Penghasilan Kotor", "Harga Jual / Penggantian"],
      ppn: ["PPN"],
    },
    accounts: purchaseAccounts(true),
    returAccount: purchaseReturnAccount(true),
    supplierAccounts: true,
    allowedStatuses: PURCHASE_STATUSES,
    defaultStatuses: PURCHASE_STATUSES,
    lines: purchaseLines,
  },
  {
    id: "b2",
    category: "purchase_b2",
    icon: "i-buy",
    title: "Faktur Pajak Masukan B2",
    tag: "Dalam negeri",
    desc: "Pembelian dalam negeri yang PPN-nya dapat dikreditkan.",
    prefix: "PEMB",
    party: "Penjual",
    parseNum: parseFloat,
    descSep: " - ",
    columns: purchaseColumns(false),
    accounts: purchaseAccounts(true),
    returAccount: purchaseReturnAccount(true),
    supplierAccounts: true,
    allowedStatuses: PURCHASE_STATUSES,
    defaultStatuses: ["APPROVED", "CREDITED"],
    lines: purchaseLines,
  },
  {
    id: "b3",
    category: "purchase_b3",
    icon: "i-lock",
    title: "Faktur Pajak Masukan B3",
    tag: "PPN tidak dikreditkan",
    desc: "Pembelian yang PPN-nya tidak dapat dikreditkan (ikut jadi biaya).",
    prefix: "PEMB.NON",
    party: "Penjual",
    parseNum: parseInt,
    descSep: "\n ",
    columns: purchaseColumns(true),
    // Kode transaksi yang PPN-nya tidak benar-benar dibayar ke penjual:
    // 07 = PPN tidak dipungut, 08 = PPN dibebaskan. Hutang/pembelian = harga jual saja.
    ppnIgnoredCodes: ["07", "08"],
    codeColumns: ["Kode Transaksi", "Kode Jenis Transaksi"],
    schemaNote:
      "Kode transaksi 07/08 (PPN tidak dipungut/dibebaskan): PPN diabaikan, pembelian & hutang = Harga Jual saja.",
    schemaStar: (a) => a.amount.includes("PPN"),
    accounts: purchaseAccounts(false),
    returAccount: purchaseReturnAccount(false),
    supplierAccounts: true,
    allowedStatuses: PURCHASE_STATUSES,
    defaultStatuses: ["UNCREDITED"],
    lines(r, a, total) {
      return `
            <ACCOUNTLINE operation="Add">
                <KeyID>0</KeyID>
                <GLACCOUNT>${a.purchase}</GLACCOUNT>
                <GLAMOUNT>${total}</GLAMOUNT>
                <DESCRIPTION>${r.name} - ${r.invoiceNo}</DESCRIPTION>
                <RATE>1</RATE>
                <PRIMEAMOUNT>${total}</PRIMEAMOUNT>
                <TXDATE/>
                <POSTED/>
                <CURRENCYNAME>IDR</CURRENCYNAME>
            </ACCOUNTLINE>
            <ACCOUNTLINE operation="Add">
                <KeyID>2</KeyID>
                <GLACCOUNT>${a.payable}</GLACCOUNT>
                <GLAMOUNT>${-total}</GLAMOUNT>
                <vendorNO>1000</vendorNO>
                <DESCRIPTION>${r.name} - ${r.invoiceNo}</DESCRIPTION>
                <RATE>1</RATE>
                <PRIMEAMOUNT>${-total}</PRIMEAMOUNT>
                <TXDATE/>
                <POSTED/>
                <CURRENCYNAME>IDR</CURRENCYNAME>
            </ACCOUNTLINE>`;
    },
  },
  {
    // Lampiran SPT Masa PPh 21 Coretax: satu bukti potong = satu jurnal gaji.
    // Record memakai nama field faktur agar tabel pratinjau & XML bisa dipakai
    // bersama: invoiceNo = nomor bukti potong, dpp = penghasilan bruto,
    // ppn = PPh 21, total = bruto − PPh (gaji neto).
    id: "pph21",
    category: "pph21",
    icon: "i-users",
    title: "PPh 21 Gaji Karyawan",
    tag: "Biaya & Hutang Gaji",
    desc: "Lampiran SPT Masa PPh 21 dari Coretax menjadi jurnal biaya gaji, hutang gaji, dan hutang PPh 21.",
    prefix: "GAJI",
    party: "Penerima",
    noun: "bukti potong",
    parseNum: parseFloat,
    // Data tersebar di beberapa sheet (Tabel 1A, Lampiran 3 - BP21, …):
    // semua sheet yang memuat kolom wajib dibaca sekaligus.
    allSheets: true,
    labels: { doc: "Bukti Potong", base: "Bruto", tax: "PPh 21", total: "Neto" },
    fieldLabels: {
      invoiceNo: "No. Bukti Potong",
      date: "Tanggal Bukti Potong",
      name: "Nama Penerima",
      npwp: "NPWP/NIK",
      dpp: "Penghasilan Bruto",
      ppn: "PPh 21",
      code: "Kode Objek Pajak",
    },
    optionalColumns: ["npwp", "code"],
    columns: {
      invoiceNo: ["Nomor Bukti Potong", "WithholdingNumber", "Nomor Bukti Pemotongan"],
      date: ["Tanggal Bukti Potong", "WithholdingDate", "Tanggal Bukti Pemotongan"],
      name: ["Nama Penerima Penghasilan", "Nama Penerima"],
      npwp: ["NPWP/NIK Penerima Penghasilan", "NPWP/NIK Penerima"],
      dpp: ["Penghasilan Bruto"],
      ppn: ["PPh", "PPh 21", "PPh Pasal 21"],
      code: ["Kode Objek Pajak"],
    },
    columnsNote:
      "Semua sheet yang memuat kolom wajib dibaca sekaligus (mis. <b>Tabel 1A</b> dan <b>Lampiran 3 - BP21</b>); " +
      "baris TOTAL di akhir tabel diabaikan.",
    extract: extractWithholding,
    accounts: [
      {
        key: "expense", label: "Akun Biaya Gaji", side: "debit", amount: "Bruto",
        hint: "Penghasilan bruto: gaji & tunjangan, termasuk tunjangan PPh bila ditanggung perusahaan.",
        suggestions: [],
      },
      {
        key: "tax", label: "Akun Hutang PPh 21", side: "credit", amount: "PPh 21",
        hint: "PPh 21 yang dipotong dan wajib disetor ke kas negara.",
        suggestions: [],
      },
      {
        key: "payable", label: "Akun Hutang Gaji", side: "credit", amount: "Bruto − PPh 21",
        hint: "Gaji bersih yang masih harus dibayarkan ke penerima.",
        suggestions: [],
      },
    ],
    schemaNote: "Baris Hutang PPh 21 hanya dibuat jika PPh-nya lebih dari 0.",
    schemaStar: (a) => a.key === "tax",
    jvAmount: (r) => Math.abs(r.dpp),
    describe: (r) => `${incomeLabel(r)} ${r.name} - ${masaLabel(r)} - ${r.invoiceNo}`,
    lines: payrollLines,
  },
];

// Sebutan penghasilan di keterangan jurnal PPh 21 menurut Kode Objek Pajak;
// kode lain disebut "Imbalan", tanpa kode dianggap gaji.
const PPH21_INCOME_LABELS = {
  "21-100-01": "Gaji", // pegawai tetap
  "21-100-02": "Pensiun", // pensiunan berkala
  "21-100-03": "Upah", // pegawai tidak tetap / tenaga kerja lepas
  "21-100-07": "Gaji", // tenaga ahli (tetap ditulis Gaji, bukan Honorarium)
};

function incomeLabel(r) {
  return r.objectCode ? PPH21_INCOME_LABELS[r.objectCode] ?? "Imbalan" : "Gaji";
}

// "Januari 2026" dari Masa Pajak; tanpa Masa Pajak, dari bulan tanggal dokumen
function masaLabel(r) {
  return periodLabel(r.period || r.date.slice(2, 4) + r.date.slice(5, 7));
}

function purchaseColumns(withImportDpp) {
  const dpp = [
    "Harga Jual / Penggantian / DPP",
    "Harga Jual/Penggantian/DPP (Rupiah)",
    "DPP (Rupiah)",
    "Harga Jual / Penggantian",
  ];
  if (withImportDpp) dpp.push("Harga Jual/Penggantian/Nilai Impor/DPP (Rupiah)");
  return {
    invoiceNo: [
      "Nomor Faktur/Dokumen",
      "Nomor Faktur Pajak",
      "Faktur Pajak/Dokumen Tertentu/Nota Retur/Nota Pembatalan - Nomor",
      "Dokumen Tertentu - Nomor",
      "Nomor Faktur",
    ],
    date: [
      "Tanggal Faktur/Dokumen",
      "Tanggal Faktur Pajak",
      "Faktur Pajak/Dokumen Tertentu/Nota Retur/Nota Pembatalan - Tanggal",
      "Dokumen Tertentu - Tanggal",
      "Tanggal Faktur",
    ],
    name: [
      "Nama Penjual",
      "Nama Penjual Barang Kena Pajak/Barang Kena Pajak Tidak Berwujud/Jasa Kena Pajak",
      "Nama Penjual BKP/BKP Tidak Berwujud/Pemberi JKP",
    ],
    npwp: ["NPWP/NIK Penjual", "Nomor Identitas WP", "NPWP Penjual", "NPWP"],
    dpp,
    ppn: ["PPN", "PPN (Rupiah)"],
  };
}

function purchaseAccounts(creditable) {
  return [
    {
      key: "purchase", label: "Akun Pembelian", side: "debit",
      amount: creditable ? "DPP" : "DPP + PPN",
      hint:
        (creditable
          ? "Biaya/persediaan dari pembelian (sebelum PPN)."
          : "Biaya/persediaan dari pembelian. PPN ikut digabung ke akun ini.") +
        " Dipakai untuk supplier yang tidak ada di daftar akun per supplier.",
      suggestions: [
        ["5000.01", "Material"],
        ["5000.02", "Bahan Pembantu"],
        ["5000.03", "Jasa/Subcont"],
        ["5000.04", "Consumable"],
      ],
    },
    {
      key: "tax", label: "Akun PPN Masukan", side: "debit", amount: "PPN",
      hint: creditable
        ? "PPN yang Anda bayar ke penjual dan dapat dikreditkan."
        : "Tidak dipakai — PPN jenis B3 tidak dapat dikreditkan.",
      suggestions: [["1600.01", "PPN Pembelian"]],
      disabled: !creditable,
    },
    {
      key: "payable", label: "Akun Hutang Usaha", side: "credit", amount: "DPP + PPN",
      hint: "Kewajiban bayar ke penjual (nilai faktur termasuk PPN).",
      suggestions: [["210102", "Hutang Usaha"]],
    },
  ];
}

function purchaseReturnAccount(creditable) {
  return {
    key: "purchaseReturn", replaces: "purchase", label: "Akun Retur Pembelian", side: "credit",
    amount: creditable ? "DPP" : "DPP + PPN",
    hint: "Menggantikan Akun Pembelian untuk faktur bernilai minus (retur).",
    suggestions: [],
  };
}

// Jurnal pembelian B1 & B2: Pembelian (D), PPN Masukan (D), Hutang (K)
function purchaseLines(r, a, total) {
  return `
            <ACCOUNTLINE operation="Add">
                <KeyID>0</KeyID>
                <GLACCOUNT>${a.purchase}</GLACCOUNT>
                <GLAMOUNT>${r.dpp}</GLAMOUNT>
                <DESCRIPTION>${r.name} - ${r.invoiceNo}</DESCRIPTION>
                <RATE>1</RATE>
                <PRIMEAMOUNT>${r.dpp}</PRIMEAMOUNT>
                <TXDATE/>
                <POSTED/>
                <CURRENCYNAME>IDR</CURRENCYNAME>
            </ACCOUNTLINE>
            <ACCOUNTLINE operation="Add">
                <KeyID>1</KeyID>
                <GLACCOUNT>${a.tax}</GLACCOUNT>
                <GLAMOUNT>${r.ppn}</GLAMOUNT>
                <DESCRIPTION>PPN 12% - ${r.name}</DESCRIPTION>
                <RATE>1</RATE>
                <PRIMEAMOUNT>${r.ppn}</PRIMEAMOUNT>
                <TXDATE/>
                <POSTED/>
                <CURRENCYNAME>IDR</CURRENCYNAME>
            </ACCOUNTLINE>
            <ACCOUNTLINE operation="Add">
                <KeyID>2</KeyID>
                <GLACCOUNT>${a.payable}</GLACCOUNT>
                <GLAMOUNT>${-total}</GLAMOUNT>
                <vendorNO>1000</vendorNO>
                <DESCRIPTION>${r.name} - ${r.invoiceNo}</DESCRIPTION>
                <RATE>1</RATE>
                <PRIMEAMOUNT>${-total}</PRIMEAMOUNT>
                <TXDATE/>
                <POSTED/>
                <CURRENCYNAME>IDR</CURRENCYNAME>
            </ACCOUNTLINE>`;
}

// Jurnal PPh 21: Biaya Gaji (D) = bruto, Hutang PPh 21 (K) = PPh,
// Hutang Gaji (K) = bruto − PPh. Baris PPh dilewati jika PPh-nya 0.
function payrollLines(r, a, net) {
  const what = `${incomeLabel(r)} ${r.name} - ${masaLabel(r)}`;
  const lines = [[a.expense, r.dpp, what]];
  if (r.ppn) lines.push([a.tax, -r.ppn, `PPh 21 - ${r.name} - ${r.invoiceNo}`]);
  lines.push([a.payable, -net, what]);
  return lines.map(([account, amount, description], i) => accountLine(i, account, amount, description)).join("");
}

function accountLine(keyId, account, amount, description) {
  return `
            <ACCOUNTLINE operation="Add">
                <KeyID>${keyId}</KeyID>
                <GLACCOUNT>${account}</GLACCOUNT>
                <GLAMOUNT>${amount}</GLAMOUNT>
                <DESCRIPTION>${description}</DESCRIPTION>
                <RATE>1</RATE>
                <PRIMEAMOUNT>${amount}</PRIMEAMOUNT>
                <TXDATE/>
                <POSTED/>
                <CURRENCYNAME>IDR</CURRENCYNAME>
            </ACCOUNTLINE>`;
}

// =================================================================
// LOGIKA KONVERSI
// =================================================================
// Judul kolom dibandingkan tanpa spasi/tanda baca & huruf besar-kecil,
// jadi "Harga Jual / Penggantian / DPP" = "Harga Jual/Penggantian/DPP".
const normKey = (s) => String(s).toLowerCase().replace(/[^a-z0-9]/g, "");

function normalizeRow(row, sheetName, hasStatus) {
  const out = {};
  for (const [k, v] of Object.entries(row)) {
    const nk = normKey(k);
    if (!(nk in out)) out[nk] = v;
  }
  Object.defineProperty(out, "__rowNum__", { value: row.__rowNum__ });
  Object.defineProperty(out, "__sheet__", { value: sheetName });
  // Sel kosong tidak muncul di `row`, jadi keberadaan kolom Status dicatat terpisah
  Object.defineProperty(out, "__hasStatus__", { value: hasStatus });
  return out;
}

// Baris judul kolom = baris pertama (dari 20 teratas) yang memuat minimal
// dua nama kolom yang dikenal, untuk berjaga-jaga jika ada judul laporan
// di atas tabel. File Coretax biasanya langsung di baris 1.
function readRows(worksheet, sheetName) {
  if (!worksheet || !worksheet["!ref"]) return [];
  const known = new Set(
    [...MODES.flatMap((m) => Object.values(m.columns).flat()), ...PERIOD_COLUMNS].map(normKey)
  );
  const top = XLSX.utils.sheet_to_json(worksheet, { header: 1, blankrows: true }).slice(0, 20);
  const headerAt = top.findIndex((cells) => (cells || []).filter((c) => known.has(normKey(c))).length >= 2);
  const hasStatus = (top[Math.max(headerAt, 0)] || []).some((c) => normKey(c) === normKey(STATUS_COLUMN));
  const firstRow = XLSX.utils.decode_range(worksheet["!ref"]).s.r;
  return XLSX.utils
    .sheet_to_json(worksheet, { range: firstRow + Math.max(headerAt, 0) })
    .map((row) => normalizeRow(row, sheetName, hasStatus));
}

const headersOf = (rows) => new Set(rows.flatMap((r) => Object.keys(r)));

// Kolom wajib `mode` yang tidak ada di `headers` (nama kolom ter-normKey)
function missingColumns(mode, headers) {
  return Object.entries(mode.columns)
    .filter(([k, names]) => !mode.optionalColumns?.includes(k) && !names.some((n) => headers.has(normKey(n))))
    .map(([k]) => k);
}

// Baris jumlah di akhir tabel ("TOTAL"), bukan data
function isTotalRow(mode, row) {
  return (
    !pick(row, mode.columns.name) &&
    Object.values(row).some((v) => /^(sub\s*|grand\s*)?total$|^jumlah$/i.test(String(v).trim()))
  );
}

// Sheet yang cocok untuk `mode` = sheet berisi data dengan kolom wajib lengkap
const matchingSheets = (mode) =>
  state.sheets.filter((s) => s.rows.length && missingColumns(mode, headersOf(s.rows)).length === 0);

// Sheet sumber data untuk `mode`. Jika user memilih sheet sendiri (dropdown
// "Sheet yang dikonversi"), sheet itu yang dipakai jenis data aktif.
// Otomatis — faktur: sheet pertama yang kolom wajibnya lengkap. PPh 21: semua
// sheet yang memuat kolom wajibnya (Tabel 1A, Lampiran 3 - BP21, …). Baris
// TOTAL dibuang. Jika tidak ada yang cocok, sheet pertama agar peringatan
// format tetap bisa menjelaskan kolom yang kurang dan menyarankan jenis data lain.
function sourceSheets(mode, useChoice = true) {
  if (!state.sheets.length) return [];
  const clean = (s) => ({ name: s.name, rows: s.rows.filter((row) => !isTotalRow(mode, row)) });
  const chosen = useChoice && mode === state.mode && state.sheets.find((s) => s.name === state.sheetChoice);
  if (chosen) return [clean(chosen)];
  const found = matchingSheets(mode);
  if (found.length) return (mode.allSheets ? found : found.slice(0, 1)).map(clean);
  return [state.sheets[0]];
}

function pick(row, names) {
  for (const n of names) {
    const v = row[normKey(n)];
    if (v !== undefined && v !== null && v !== "") return v;
  }
  return undefined;
}

// Masa Pajak -> kunci periode "YYMM", mis. "Januari 2026" -> "2601".
// Juga dikenali: "01/2026", "2026-01", "012026", tanggal Excel, atau
// angka bulan 1–12 dengan tahun dari kolom Tahun Pajak.
function parseMasaPajak(value, taxYear) {
  if (value === undefined) return null;
  let month = null;
  let year = null;
  let m;
  if (typeof value === "number" && Number.isInteger(value) && value >= 1 && value <= 12) {
    month = value;
  } else {
    const s = String(value).trim().toLowerCase();
    const words = s.match(/[a-z]+/g) || [];
    const named = MONTH_ALIASES.findIndex((names) =>
      words.some((w) => w.length >= 3 && names.some((n) => n.startsWith(w)))
    );
    if (named >= 0) {
      month = named + 1;
      m = /(?:^|\D)(20\d{2})(?!\d)/.exec(s);
      year = m && Number(m[1]);
    } else if ((m = /^(\d{1,2})\s*[-/.\s]\s*(20\d{2})$/.exec(s))) {
      [month, year] = [Number(m[1]), Number(m[2])];
    } else if ((m = /^(20\d{2})\s*[-/.\s]\s*(\d{1,2})$/.exec(s))) {
      [year, month] = [Number(m[1]), Number(m[2])];
    } else if ((m = /^(\d{1,2})(20\d{2})$/.exec(s))) {
      [month, year] = [Number(m[1]), Number(m[2])];
    } else if (/^\d{1,2}$/.test(s)) {
      month = Number(s);
    } else if ((m = /^(\d{4})-(\d{2})-\d{2}$/.exec(formatDate(value)))) {
      [year, month] = [Number(m[1]), Number(m[2])];
    }
  }
  if (!year && taxYear !== undefined) {
    m = /(20\d{2})/.exec(String(taxYear));
    year = m && Number(m[1]);
  }
  if (!(month >= 1 && month <= 12 && year >= 2000 && year <= 2099)) return null;
  return String(year).slice(2) + String(month).padStart(2, "0");
}

function readPeriod(row) {
  return parseMasaPajak(pick(row, PERIOD_COLUMNS), pick(row, TAX_YEAR_COLUMNS));
}

// Kode transaksi faktur = 2 digit pertama nomor faktur
// (mis. 08002500012345678 atau 080.000-25.12345678 -> "08").
function transactionCode(mode, row, invoiceNo) {
  const explicit = pick(row, mode.codeColumns || []);
  const m = /\d{1,2}/.exec(String(explicit ?? ""));
  if (m) return m[0].padStart(2, "0");
  if (invoiceNo === undefined) return null;
  let digits = String(invoiceNo).replace(/\D/g, "");
  // Excel menyimpan nomor sebagai angka -> nol di depan hilang
  if (typeof invoiceNo === "number" && digits.length === 16) digits = "0" + digits;
  return digits.length >= 16 ? digits.slice(0, 2) : null;
}

// Status yang dicentang untuk `mode` (diingat browser per jenis data)
function checkedStatuses(mode) {
  const saved = load(`statuses.${mode.category}`, null);
  return mode.allowedStatuses.filter((s) => (Array.isArray(saved) ? saved : mode.defaultStatuses).includes(s));
}

const rowStatus = (row) => String(pick(row, [STATUS_COLUMN]) ?? "").trim().toUpperCase();

// Alasan faktur dilewati karena statusnya, atau null jika boleh dijurnal
function statusReason(mode, row) {
  if (!mode.allowedStatuses || !row.__hasStatus__) return null;
  const status = rowStatus(row);
  if (!status) return "Status faktur kosong";
  if (!mode.allowedStatuses.includes(status)) return `Status ${status}`;
  return checkedStatuses(mode).includes(status) ? null : `Status ${status} tidak dicentang`;
}

// `autoPeriod` = file punya kolom Masa Pajak (Masa Pajak wajib terisi per baris)
function extractRecord(mode, row, autoPeriod = state.autoPeriod) {
  if (mode.extract) return mode.extract(mode, row, autoPeriod);
  const c = mode.columns;
  const r = {
    rowNum: row.__rowNum__ + 1,
    invoiceNo: pick(row, c.invoiceNo),
    rawDate: pick(row, c.date),
    name: pick(row, c.name),
    npwp: pick(row, c.npwp),
    dpp: mode.parseNum(pick(row, c.dpp)),
    ppn: mode.parseNum(pick(row, c.ppn)),
    period: readPeriod(row),
  };
  if (mode.ppnIgnoredCodes) {
    r.code = transactionCode(mode, row, r.invoiceNo);
    if (mode.ppnIgnoredCodes.includes(r.code)) {
      r.ppnIgnored = isNaN(r.ppn) ? 0 : r.ppn;
      r.ppn = 0;
    }
  }
  r.date = formatDate(r.rawDate);
  const reasons = [];
  const badStatus = statusReason(mode, row);
  if (badStatus) reasons.push(badStatus);
  if (!r.invoiceNo) reasons.push("Nomor faktur kosong");
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(r.date ?? ""))) reasons.push("Tanggal kosong/tidak dikenali");
  if (autoPeriod && !r.period) reasons.push("Masa Pajak kosong/tidak dikenali");
  if (!r.name) reasons.push(`Nama ${mode.party.toLowerCase()} kosong`);
  if (r.npwp === undefined) reasons.push("NPWP kosong");
  if (isNaN(r.dpp)) reasons.push("DPP kosong/bukan angka");
  if (isNaN(r.ppn)) reasons.push("PPN kosong/bukan angka");
  r.valid = reasons.length === 0;
  r.reasons = reasons;
  r.total = r.valid ? r.dpp + r.ppn : NaN;
  // DPP/PPN minus = nota retur: debit/kredit terbalik dengan sendirinya,
  // akun penjualan/pembelian diganti akun retur saat membuat XML
  r.retur = r.valid && (r.dpp < 0 || r.ppn < 0);
  return r;
}

// Satu bukti potong PPh 21 (lihat catatan field di MODES). NPWP/NIK boleh
// kosong karena lampiran Coretax sering tidak menyertakannya.
function extractWithholding(mode, row, autoPeriod) {
  const c = mode.columns;
  const name = pick(row, c.name);
  const code = pick(row, c.code);
  const r = {
    rowNum: row.__rowNum__ + 1,
    sheet: row.__sheet__,
    invoiceNo: pick(row, c.invoiceNo),
    rawDate: pick(row, c.date),
    name: name === undefined ? undefined : String(name).trim(),
    npwp: pick(row, c.npwp),
    objectCode: code === undefined ? undefined : String(code).trim(),
    dpp: mode.parseNum(pick(row, c.dpp)),
    ppn: mode.parseNum(pick(row, c.ppn)),
    period: readPeriod(row),
  };
  r.date = formatDate(r.rawDate);
  const reasons = [];
  if (!r.invoiceNo) reasons.push("Nomor bukti potong kosong");
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(r.date ?? ""))) reasons.push("Tanggal kosong/tidak dikenali");
  if (autoPeriod && !r.period) reasons.push("Masa Pajak kosong/tidak dikenali");
  if (!r.name) reasons.push("Nama penerima kosong");
  if (isNaN(r.dpp)) reasons.push("Penghasilan bruto kosong/bukan angka");
  if (isNaN(r.ppn)) reasons.push("PPh kosong/bukan angka");
  r.valid = reasons.length === 0;
  r.reasons = reasons;
  // Dibulatkan 2 desimal agar tidak ada sisa pecahan floating point di XML
  r.total = r.valid ? Math.round((r.dpp - r.ppn) * 100) / 100 : NaN;
  r.retur = false;
  // Baris kedua di kolom Penerima pratinjau, mis. "Gaji · 21-100-01"
  const kind = [incomeLabel(r), r.objectCode].filter(Boolean).join(" · ");
  r.nameNote = [r.npwp, kind].filter(Boolean).join(" · ");
  return r;
}

// `key` = periode "YYMM"; tahun ditulis 4 atau 2 digit sesuai pilihan di
// langkah 2, mis. jvNumber(mode, "2601", 1) -> "PENJ.2026.01.001" / "PENJ.26.01.001"
function jvNumber(mode, key, index) {
  const year = state.yearDigits === 2 ? key.slice(0, 2) : "20" + key.slice(0, 2);
  return `${mode.prefix}.${year}.${key.slice(2)}.${String(index).padStart(3, "0")}`;
}

// `jvs` = nomor jurnal per baris, sejajar dengan `records`
function buildXml(mode, records, accounts, jvs) {
  let transactions = "";
  let requestId = 1;
  const ret = mode.returAccount;
  const returAccounts = ret ? { ...accounts, [ret.replaces]: accounts[ret.key] } : accounts;

  records.forEach((rec, i) => {
    if (!rec.valid) return;
    // Teks dari Excel di-escape agar nama seperti "CV. MAJU & JAYA" tidak merusak XML
    const r = { ...rec, name: esc(rec.name), npwp: esc(rec.npwp), invoiceNo: esc(rec.invoiceNo) };
    // Faktur: DPP + PPN. PPh 21: bruto − PPh.
    const total = rec.total;
    // JVAMOUNT = jumlah sisi debit, jadi untuk retur (total minus) tetap positif
    transactions += `
        <JV operation="Add" REQUESTID="${requestId}">
            <TRANSACTIONID>148</TRANSACTIONID>
            ${mode.lines(r, recordAccounts(mode, rec, accounts, returAccounts), total)}
            <JVNUMBER>${jvs[i]}</JVNUMBER>
            <TRANSDATE>${r.date}</TRANSDATE>
            <SOURCE>GL</SOURCE>
            <TRANSTYPE>journal voucher</TRANSTYPE>
            <TRANSDESCRIPTION>${
              mode.describe ? mode.describe(r) : `${r.name}${mode.descSep}${r.npwp}${mode.descSep}${r.invoiceNo}`
            }</TRANSDESCRIPTION>
            <JVAMOUNT>${mode.jvAmount ? mode.jvAmount(r) : Math.abs(total)}</JVAMOUNT>
        </JV>`;
    requestId++;
  });

  return `<?xml version="1.0"?>\n<NMEXML EximID="1" BranchCode="${BRANCH_CODE}" ACCOUNTANTCOPYID="">\n<TRANSACTIONS OnError="CONTINUE">\n${transactions}\n</TRANSACTIONS>\n</NMEXML>`;
}

// Akun untuk satu baris: akun retur untuk faktur retur; selain itu Akun
// Pembelian diganti akun supplier jika supplier-nya ada di daftar.
function recordAccounts(mode, rec, accounts, returAccounts) {
  if (rec.retur) return returAccounts;
  const sup = mode.supplierAccounts ? supplierFor(rec) : null;
  return sup ? { ...accounts, purchase: esc(sup.account.trim()) } : accounts;
}

function formatDate(serial) {
  if (typeof serial === "string") {
    const s = serial.trim();
    const pad = (n) => n.padStart(2, "0");
    // Tanggal berupa teks: dd/mm/yyyy (format Indonesia) atau yyyy-mm-dd
    let m = /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})$/.exec(s);
    if (m) return `${m[3]}-${pad(m[2])}-${pad(m[1])}`;
    m = /^(\d{4})[/.-](\d{1,2})[/.-](\d{1,2})/.exec(s);
    if (m) return `${m[1]}-${pad(m[2])}-${pad(m[3])}`;
  }
  if (typeof serial === "number") {
    const utc_days = Math.floor(serial - 25569);
    const utc_value = utc_days * 86400;
    const date_info = new Date(utc_value * 1000);
    const year = date_info.getFullYear();
    const month = String(date_info.getMonth() + 1).padStart(2, "0");
    const day = String(date_info.getDate()).padStart(2, "0");
    return `${year}-${month}-${day}`;
  }
  return serial;
}

// =================================================================
// STATE & ELEMEN
// =================================================================
const $ = (id) => document.getElementById(id);
const el = {
  modeGrid: $("modeGrid"),
  month: $("journalMonth"),
  year: $("journalYear"),
  yearDigits: $("yearDigits"),
  startIndex: $("startIndex"),
  jvPreview: $("jvPreview"),
  continueIndex: $("continueIndex"),
  periodManual: $("periodManual"),
  periodNote: $("periodNote"),
  periodAuto: $("periodAuto"),
  periodSource: $("periodSource"),
  periodList: $("periodList"),
  accountFields: $("accountFields"),
  journalSchema: $("journalSchema"),
  supplierBlock: $("supplierBlock"),
  supplierRows: $("supplierRows"),
  supplierSummary: $("supplierSummary"),
  supplierFile: $("supplierFile"),
  dropzone: $("dropzone"),
  fileInput: $("fileInput"),
  fileCard: $("fileCard"),
  fileName: $("fileName"),
  fileInfo: $("fileInfo"),
  sheetPicker: $("sheetPicker"),
  sheetSelect: $("sheetSelect"),
  sheetHint: $("sheetHint"),
  changeFile: $("changeFile"),
  columnsHelpBody: $("columnsHelpBody"),
  previewArea: $("previewArea"),
  stats: $("stats"),
  formatWarning: $("formatWarning"),
  statusFilter: $("statusFilter"),
  dupOption: $("dupOption"),
  dupLabel: $("dupLabel"),
  skipDup: $("skipDup"),
  rowFilter: $("rowFilter"),
  rowSearch: $("rowSearch"),
  rowCount: $("rowCount"),
  showAll: $("showAll"),
  pickAll: $("pickAll"),
  recap: $("recap"),
  recapBody: $("recapBody"),
  docHeader: $("docHeader"),
  partyHeader: $("partyHeader"),
  baseHeader: $("baseHeader"),
  taxHeader: $("taxHeader"),
  totalHeader: $("totalHeader"),
  previewBody: $("previewBody"),
  sideMode: $("sideMode"),
  checklist: $("checklist"),
  convertButton: $("convertButton"),
  convertHint: $("convertHint"),
  resultCard: $("resultCard"),
  resultText: $("resultText"),
  downloadLink: $("downloadLink"),
  xmlOutput: $("xmlOutput"),
  historyList: $("historyList"),
  historyModeLabel: $("historyModeLabel"),
  clearHistory: $("clearHistory"),
  serverStatus: $("serverStatus"),
  toasts: $("toasts"),
};

const state = {
  // id perusahaan aktif; ditetapkan sekali saat halaman dimuat
  profile: "",
  mode: MODES[0],
  file: null,
  // semua sheet di file: [{ name, rows }]; rawRows = baris jenis data aktif
  sheets: [],
  // nama sheet yang dipilih user di dropdown; "" = otomatis (sheet yang kolomnya cocok)
  sheetChoice: "",
  // nama sheet yang dibaca jenis data aktif (jika file punya >1 sheet), mis. "Tabel 1A (85)"
  sourceLabels: [],
  rawRows: [],
  records: [],
  filter: "all",
  periodTouched: false,
  // true jika file punya kolom Masa Pajak: periode jurnal diambil per baris
  autoPeriod: false,
  // nomor urut awal per periode "YYMM" yang diisi user (mode Masa Pajak)
  starts: {},
  // masa pajak "YYMM" yang TIDAK dicentang (tidak dikonversi); dikosongkan
  // setiap kali file baru dimuat, jadi bawaannya semua masa pajak ikut
  periodOff: new Set(),
  // faktur yang sudah ada di riwayat (lihat refreshJournaled), dan apakah
  // faktur tersebut serta faktur kembar dilewati; aktif lagi setiap file/jenis data baru
  journaled: new Map(),
  skipDup: true,
  // baris (rowId) yang centangnya dihapus user di tabel pratinjau
  unchecked: new Set(),
  // pencarian di tabel, dan apakah semua baris ditampilkan (bawaan: ROW_LIMIT)
  search: "",
  showAll: false,
  // digit tahun di nomor jurnal: 4 (PENJ.2026.01.001) atau 2 (PENJ.26.01.001);
  // berlaku untuk semua jenis data dan diingat di browser
  yearDigits: 4,
  // daftar akun pembelian per supplier, dipakai bersama B1/B2/B3:
  // [{ name, npwp, account, note }]
  suppliers: [],
  storageOk: null,
  downloadUrl: null,
};

// =================================================================
// UTILITAS
// =================================================================
const rupiah = new Intl.NumberFormat("id-ID", { maximumFractionDigits: 2 });
const fmtNum = (n) => (isNaN(n) ? "–" : rupiah.format(n));

function esc(v) {
  return String(v ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

const unesc = (s) =>
  s.replace(/&quot;/g, '"').replace(/&gt;/g, ">").replace(/&lt;/g, "<").replace(/&amp;/g, "&");

// Pengaturan disimpan per perusahaan: perusahaan pertama (id "") memakai nama
// kunci lama, perusahaan lain diberi awalan "p.<id>.". Kunci berikut dipakai bersama.
const SHARED_KEYS = ["lastMode", "seenHelp", "profiles", "profile", "lastBackup"];
const profilePrefix = (id) => STORAGE_PREFIX + (id ? `p.${id}.` : "");
const storageKey = (key) => (SHARED_KEYS.includes(key) ? STORAGE_PREFIX : profilePrefix(state.profile)) + key;

function store(key, value) {
  try {
    localStorage.setItem(storageKey(key), JSON.stringify(value));
  } catch (_) {}
}
function load(key, fallback) {
  try {
    const v = localStorage.getItem(storageKey(key));
    return v === null ? fallback : JSON.parse(v);
  } catch (_) {
    return fallback;
  }
}

// Sebutan dokumen & judul kolom per jenis data (bawaan: faktur)
const nounOf = (mode) => mode.noun ?? "faktur";
const labelsOf = (mode) => ({ doc: "Faktur", base: "DPP", tax: "PPN", total: "Total", ...mode.labels });
const fieldLabels = (mode) => ({
  invoiceNo: "No. Faktur",
  date: "Tanggal",
  name: `Nama ${mode.party}`,
  npwp: "NPWP",
  dpp: "DPP",
  ppn: "PPN",
  ...mode.fieldLabels,
});

function icon(name, cls = "icon") {
  return `<svg class="${cls}"><use href="#${name}" /></svg>`;
}

function toast(message, type = "info") {
  const t = document.createElement("div");
  t.className = `toast ${type}`;
  const ic = type === "success" ? "i-check" : type === "error" ? "i-alert" : "i-info";
  t.innerHTML = `${icon(ic)}<div>${esc(message)}</div>`;
  el.toasts.appendChild(t);
  setTimeout(() => t.remove(), type === "error" ? 6000 : 3500);
}

// `option` = teks kotak centang tambahan (opsional); statusnya dibaca
// pemanggil dari #confirmCheck setelah dialog ditutup.
function confirmDialog(title, text, okLabel = "Hapus", option = null) {
  const dlg = $("confirmDialog");
  $("confirmTitle").textContent = title;
  $("confirmText").textContent = text;
  $("confirmOk").textContent = okLabel;
  $("confirmOption").classList.toggle("hidden", !option);
  $("confirmCheckLabel").textContent = option ?? "";
  $("confirmCheck").checked = false;
  dlg.showModal();
  return new Promise((resolve) => {
    const done = (v) => {
      dlg.close();
      $("confirmOk").removeEventListener("click", ok);
      dlg.removeEventListener("close", cancel);
      resolve(v);
    };
    const ok = () => done(true);
    const cancel = () => done(false);
    $("confirmOk").addEventListener("click", ok);
    dlg.addEventListener("close", cancel, { once: true });
  });
}

function displayDate(d) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(d ?? ""));
  return m ? `${m[3]}/${m[2]}/${m[1]}` : esc(d ?? "–");
}

// Periode "YYMM" dari pilihan bulan & tahun (dipakai jika tidak ada Masa Pajak)
function manualPeriodKey() {
  return el.year.value + el.month.value;
}

function periodLabel(key) {
  const mm = key.slice(2);
  return `${MONTHS[Number(mm) - 1] ?? mm} 20${key.slice(0, 2)}`;
}

function startIndex() {
  const n = parseInt(el.startIndex.value, 10);
  return Number.isFinite(n) && n > 0 ? n : 1;
}

// Nomor urut awal untuk satu periode Masa Pajak; jika belum diisi,
// ikut nomor urut di isian manual (bawaan 1).
function periodStart(key) {
  const n = parseInt(state.starts[key], 10);
  return Number.isFinite(n) && n > 0 ? n : startIndex();
}

// Semua masa pajak di file (dari baris yang lengkap datanya), termasuk yang
// tidak dicentang: [{ key: "2610", count, on }]. Dipakai daftar centang di langkah 2.
function periodChoices() {
  if (!state.autoPeriod) return [];
  const counts = {};
  for (const r of state.records) if (r.baseValid) counts[r.period] = (counts[r.period] || 0) + 1;
  return Object.keys(counts)
    .sort()
    .map((key) => ({ key, count: counts[key], on: !state.periodOff.has(key) }));
}

// Baris yang lengkap datanya tetap bisa "Dilewati" karena pilihan user: masa
// pajaknya tidak dicentang, atau faktur sudah pernah dijurnal/kembar. Status asli
// baris disimpan (baseValid dkk.) supaya pilihan bisa diubah lagi.
const OUTSIDE_REASON = "Di luar masa pajak yang dipilih";
function applyRowFilters() {
  const seen = new Map();
  for (const r of state.records) {
    if (r.baseValid === undefined) {
      r.baseValid = r.valid;
      r.baseRetur = r.retur;
      r.baseReasons = r.reasons;
    }
    r.outside = state.autoPeriod && r.baseValid && state.periodOff.has(r.period);
    r.dupReason = null;
    r.sameNo = null;
    if (r.baseValid) {
      const key = docKey(state.mode, r);
      const done = state.journaled.get(key);
      const first = seen.get(key);
      if (!first) seen.set(key, r);
      if (done) r.dupReason = `Sudah dijurnal: ${done.jv} (${done.where})`;
      else if (first && first.dpp === r.dpp && first.ppn === r.ppn) r.dupReason = `Kembar dengan ${rowLabel(first, r)}`;
      // Nomor sama tetapi nilainya beda: tetap diproses, hanya ditandai
      else if (first) r.sameNo = `Nomor sama dgn ${rowLabel(first, r)}`;
    }
    const skipDup = !r.outside && !!r.dupReason && state.skipDup;
    r.selectable = r.baseValid && !r.outside && !skipDup;
    r.off = r.selectable && state.unchecked.has(rowId(r));
    r.valid = r.selectable && !r.off;
    r.retur = r.baseRetur && r.valid;
    r.reasons = r.outside ? [OUTSIDE_REASON] : skipDup ? [r.dupReason] : r.off ? ["Tidak dicentang"] : r.baseReasons;
  }
}

const rowId = (r) => `${r.sheet ?? ""}|${r.rowNum}`;

const rowLabel = (r, from) => `baris ${r.rowNum}${r.sheet !== from.sheet ? ` sheet ${r.sheet}` : ""}`;

// -----------------------------------------------------------------
// FAKTUR YANG SUDAH PERNAH DIJURNAL
// Dikenali dari riwayat di browser ini: state.journaled = Map kunci dokumen ->
// { jv, where }. Menghapus file dari riwayat juga menghapus tandanya.
// -----------------------------------------------------------------
// B1/B2/B3 satu kelompok, jadi faktur yang sudah dijurnal di B2 dikenali di B3.
// Nomor faktur pajak (≥ 15 digit) unik; nomor lain (dokumen impor, invoice)
// bisa sama antar supplier, jadi nama ikut dibandingkan. Retur boleh berkali-kali
// atas faktur yang sama, jadi dibedakan lewat nilainya.
function docKey(mode, r) {
  const no = String(r.invoiceNo).toUpperCase().replace(/[^A-Z0-9]/g, "").replace(/^0+/, "");
  return [
    mode.supplierAccounts ? "purchase" : mode.category,
    no,
    /^\d{15,}$/.test(no) ? "" : normKey(r.name),
    r.total < 0 ? Math.abs(r.total) : "",
  ].join("|");
}

// Daftar [kunci, nomor jurnal] satu file riwayat. Riwayat versi lama belum
// menyimpan `docs`, jadi dibaca dari keterangan jurnal di XML-nya.
function docsOf(item) {
  if (item.docs) return item.docs;
  const mode = MODES.find((m) => m.category === item.category);
  if (!mode) return [];
  const tag = (jv, name) => {
    const m = new RegExp(`<${name}>([\\s\\S]*?)</${name}>`).exec(jv);
    return m ? unesc(m[1]) : "";
  };
  return item.xml_content
    .split("<JV ")
    .slice(1)
    .map((jv) => {
      const parts = tag(jv, "TRANSDESCRIPTION").split(mode.descSep ?? " - ");
      const invoiceNo = parts.pop();
      parts.pop(); // NPWP, atau masa pajak untuk PPh 21
      let name = parts.join(mode.descSep ?? " - ");
      if (mode.describe) name = name.replace(/^\S+ /, ""); // "Gaji BUDI" -> "BUDI"
      const amount = Number(tag(jv, "JVAMOUNT"));
      // Baris pertama jurnal bernilai minus = retur
      const total = Number(tag(jv, "GLAMOUNT")) < 0 ? -amount : amount;
      return [docKey(mode, { invoiceNo, name, total }), tag(jv, "JVNUMBER")];
    });
}

async function refreshJournaled() {
  try {
    const items = (await historyDb.all()).sort((a, b) => a.id - b.id);
    const map = new Map();
    for (const item of items) {
      const mode = MODES.find((m) => m.category === item.category);
      const where = mode ? mode.title.replace("Faktur Pajak ", "") : item.category;
      for (const [key, jv] of docsOf(item)) map.set(key, { jv, where });
    }
    state.journaled = map;
  } catch (err) {
    console.error("Gagal membaca faktur yang sudah dijurnal:", err);
  }
}

// Pilihan baris berubah (masa pajak, status, faktur kembar, riwayat)
function refilterRows() {
  applyRowFilters();
  updateAll();
}

// Faktur valid dikelompokkan per periode jurnal: [{ key: "2601", count, start }].
// Dengan kolom Masa Pajak, periode diambil dari tiap baris; tanpa itu
// semua faktur memakai bulan & tahun yang dipilih manual.
function periodGroups() {
  const valid = state.records.filter((r) => r.valid);
  if (!state.autoPeriod) {
    return [{ key: manualPeriodKey(), count: valid.length, start: startIndex() }];
  }
  const counts = {};
  for (const r of valid) counts[r.period] = (counts[r.period] || 0) + 1;
  return Object.keys(counts)
    .sort()
    .map((key) => ({ key, count: counts[key], start: periodStart(key) }));
}

// Nomor jurnal tiap baris (null untuk yang dilewati), berurutan per periode
function jvNumbers(groups) {
  const next = {};
  for (const g of groups) next[g.key] = g.start;
  return state.records.map((r) => {
    if (!r.valid) return null;
    const key = state.autoPeriod ? r.period : groups[0].key;
    return jvNumber(state.mode, key, next[key]++);
  });
}

function jvRange(g) {
  const first = jvNumber(state.mode, g.key, g.start);
  return g.count > 1 ? `${first} s/d ${jvNumber(state.mode, g.key, g.start + g.count - 1)}` : first;
}

function accountValues() {
  const values = {};
  for (const a of [...state.mode.accounts, state.mode.returAccount].filter(Boolean)) {
    if (a.disabled) continue;
    const input = $(`acc-${a.key}`);
    values[a.key] = input ? input.value.trim() : "";
  }
  return values;
}

function returCount() {
  return state.records.filter((r) => r.retur).length;
}

// Akun yang wajib diisi; akun retur hanya jika file berisi faktur retur
function requiredAccounts() {
  const list = state.mode.accounts.filter((a) => !a.disabled);
  return returCount() ? [...list, state.mode.returAccount] : list;
}

// =================================================================
// RENDER: JENIS FAKTUR
// =================================================================
function renderModes() {
  el.modeGrid.innerHTML = MODES.map(
    (m) => `
      <button type="button" class="mode-card" role="radio" data-mode="${m.id}">
        <span class="mode-icon">${icon(m.icon)}</span>
        <span>
          <span class="mode-title">${esc(m.title.replace("Faktur Pajak ", ""))}<span class="tag">${esc(m.tag)}</span></span>
          <span class="mode-desc">${esc(m.desc)}</span>
        </span>
      </button>`
  ).join("");
  el.modeGrid.addEventListener("click", (e) => {
    const card = e.target.closest("[data-mode]");
    if (card) location.hash = card.dataset.mode;
  });
}

function setMode(id) {
  const mode = MODES.find((m) => m.id === id) || MODES[0];
  const changed = mode !== state.mode;
  state.mode = mode;
  // Jenis data lain biasanya ada di sheet lain: kembali ke pilihan otomatis
  if (changed) state.sheetChoice = "";
  if (changed) {
    state.skipDup = true;
    resetTable();
  }
  store("lastMode", mode.id);

  el.modeGrid.querySelectorAll("[data-mode]").forEach((c) => {
    const active = c.dataset.mode === mode.id;
    c.classList.toggle("active", active);
    c.setAttribute("aria-checked", String(active));
  });
  document.title = `${mode.title} — Konverter ke Accurate 5`;
  const labels = labelsOf(mode);
  el.docHeader.textContent = labels.doc;
  el.partyHeader.textContent = mode.party;
  el.baseHeader.textContent = labels.base;
  el.taxHeader.textContent = labels.tax;
  el.totalHeader.textContent = labels.total;
  el.sideMode.innerHTML = `${esc(mode.title)}<span class="muted">${esc(mode.tag)} · nomor jurnal ${esc(mode.prefix)}.…</span>`;
  el.historyModeLabel.textContent = mode.title.replace("Faktur Pajak ", "");

  renderAccounts();
  renderSuppliers();
  renderColumnsHelp();
  // Setiap jenis data membaca sheet-nya sendiri, jadi baris diproses ulang
  if (state.file) processRows();
  if (changed) hideResult();
  updateAll();
  loadHistory();
}

// =================================================================
// RENDER: PERIODE
// =================================================================
function renderPeriod() {
  const now = new Date();
  el.month.innerHTML = MONTHS.map(
    (name, i) => `<option value="${String(i + 1).padStart(2, "0")}">${name}</option>`
  ).join("");
  const thisYear = now.getFullYear();
  const years = [];
  for (let y = 2020; y <= thisYear + 1; y++) years.push(y);
  el.year.innerHTML = years
    .reverse()
    .map((y) => `<option value="${String(y).slice(2)}">${y}</option>`)
    .join("");
  el.month.value = String(now.getMonth() + 1).padStart(2, "0");
  el.year.value = String(thisYear).slice(2);

  const onChange = () => {
    state.periodTouched = true;
    hideResult();
    updateAll();
  };
  el.month.addEventListener("change", onChange);
  el.year.addEventListener("change", onChange);
  el.startIndex.addEventListener("input", () => {
    hideResult();
    updateAll();
  });
  el.continueIndex.addEventListener("click", () => {
    el.startIndex.value = el.continueIndex.dataset.next;
    hideResult();
    updateAll();
  });

  // Digit tahun di nomor jurnal (2 atau 4), diingat untuk kunjungan berikutnya
  state.yearDigits = load("yearDigits", 4) === 2 ? 2 : 4;
  el.yearDigits.addEventListener("click", (e) => {
    const b = e.target.closest("[data-digits]");
    if (!b || Number(b.dataset.digits) === state.yearDigits) return;
    state.yearDigits = Number(b.dataset.digits);
    store("yearDigits", state.yearDigits);
    hideResult();
    updateAll();
  });

  el.periodList.addEventListener("input", (e) => {
    const input = e.target.closest("[data-start]");
    if (!input) return;
    state.starts[input.dataset.start] = input.value;
    hideResult();
    updateAll();
  });
  el.periodList.addEventListener("change", (e) => {
    const box = e.target.closest("[data-period-on]");
    if (!box) return;
    if (box.checked) state.periodOff.delete(box.dataset.periodOn);
    else state.periodOff.add(box.dataset.periodOn);
    hideResult();
    refilterRows();
  });
  el.periodList.addEventListener("click", (e) => {
    const chip = e.target.closest("[data-continue]");
    if (!chip) return;
    const key = chip.dataset.continue;
    state.starts[key] = chip.dataset.next;
    $(`start-${key}`).value = chip.dataset.next;
    hideResult();
    updateAll();
  });
}

function lastIndexKey(key) {
  return `lastIndex.${state.mode.category}.${key}`;
}

// Tampilkan tombol "Lanjutkan dari …" jika nomor awal bentrok dengan
// jurnal periode yang sama yang sudah pernah dibuat.
function updateContinueChip(chip, key, start) {
  const last = load(lastIndexKey(key), null);
  const show = !!last && start <= last;
  chip.classList.toggle("hidden", !show);
  if (!show) return;
  const pad = (n) => String(n).padStart(3, "0");
  chip.dataset.next = last + 1;
  chip.textContent = `Lanjutkan dari ${pad(last + 1)} (terakhir dipakai ${pad(last)})`;
}

function renderPeriods(groups) {
  const auto = state.autoPeriod;
  el.periodManual.classList.toggle("hidden", auto);
  el.periodAuto.classList.toggle("hidden", !auto);
  el.yearDigits.querySelectorAll("[data-digits]").forEach((b) => {
    const on = Number(b.dataset.digits) === state.yearDigits;
    b.classList.toggle("active", on);
    b.setAttribute("aria-checked", String(on));
  });

  if (!auto) {
    const key = manualPeriodKey();
    el.jvPreview.textContent = jvNumber(state.mode, key, startIndex());
    updateContinueChip(el.continueIndex, key, startIndex());
    const noColumn = !!state.file;
    el.periodNote.className = `notice ${noColumn ? "warn" : "info"}`;
    el.periodNote.innerHTML = `${icon(noColumn ? "i-alert" : "i-info")}<div class="notice-body">${
      noColumn
        ? "File ini tidak memiliki kolom <b>Masa Pajak</b>. Pastikan bulan &amp; tahun di atas sudah benar."
        : "Bulan &amp; tahun akan terisi otomatis dari kolom <b>Masa Pajak</b> setelah file Excel diunggah di langkah 4."
    }</div>`;
    return;
  }

  const choices = periodChoices();
  el.periodSource.innerHTML =
    choices.length > 1
      ? `Bulan &amp; tahun dibaca dari kolom <b>Masa Pajak</b>. File ini berisi ${choices.length} masa pajak: centang yang ingin dikonversi. Nomor urut dihitung terpisah untuk masing-masing.`
      : "Bulan &amp; tahun dibaca dari kolom <b>Masa Pajak</b> di file Excel.";

  // Susun ulang baris hanya jika daftar periode (atau jenis data) berubah,
  // supaya kursor tidak hilang saat mengetik nomor urut.
  const sig = `${state.mode.id}:${choices.map((g) => g.key).join(",")}`;
  if (el.periodList.dataset.sig !== sig) {
    el.periodList.dataset.sig = sig;
    el.periodList.innerHTML =
      choices
        .map(
          (g) => `
        <div class="period-row" data-period="${g.key}">
          <label class="period-name">
            <input type="checkbox" data-period-on="${g.key}" ${g.on ? "checked" : ""} />
            <span>
              <strong>${esc(periodLabel(g.key))}</strong>
              <span class="muted small period-count"></span>
            </span>
          </label>
          <div class="period-start">
            <label for="start-${g.key}">Mulai dari nomor urut</label>
            <input type="number" id="start-${g.key}" data-start="${g.key}" min="1" step="1"
              inputmode="numeric" value="${periodStart(g.key)}" />
          </div>
          <div class="period-jv">
            <span class="period-range"></span>
            <button type="button" class="chip hidden" data-continue="${g.key}"></button>
          </div>
        </div>`
        )
        .join("") || `<p class="muted small">Belum ada ${nounOf(state.mode)} yang bisa diproses.</p>`;
  }
  const noun = nounOf(state.mode);
  for (const c of choices) {
    const row = el.periodList.querySelector(`[data-period="${c.key}"]`);
    row.classList.toggle("off", !c.on);
    row.querySelector("[data-period-on]").checked = c.on;
    row.querySelector("[data-start]").disabled = !c.on;
    row.querySelector(".period-count").textContent = c.on ? `${c.count} ${noun}` : `${c.count} ${noun} · tidak dikonversi`;
    // Dicentang tetapi tanpa jurnal: semua fakturnya sudah pernah dijurnal
    if (!c.on || !groups.some((g) => g.key === c.key)) {
      row.querySelector(".period-range").innerHTML = `<span class="muted small">Dilewati</span>`;
      row.querySelector("[data-continue]").classList.add("hidden");
    }
  }
  for (const g of groups) {
    const row = el.periodList.querySelector(`[data-period="${g.key}"]`);
    row.querySelector(".period-range").innerHTML = jvRange(g)
      .split(" s/d ")
      .map((jv) => `<code>${esc(jv)}</code>`)
      .join(`<span class="muted small">s/d</span>`);
    updateContinueChip(row.querySelector("[data-continue]"), g.key, g.start);
  }
}

// Dipanggil saat file baru dimuat agar daftar periode disusun ulang
function resetPeriods() {
  state.starts = {};
  state.periodOff = new Set();
  delete el.periodList.dataset.sig;
}

// =================================================================
// RENDER: AKUN
// =================================================================
function renderAccounts() {
  const saved = load(`accounts.${state.mode.category}`, {});
  const field = (a, extraClass = "") => {
    const sideLabel = a.side === "debit" ? "Debit" : "Kredit";
    const value = a.disabled ? "" : saved[a.key] ?? "";
    const chips =
      a.disabled || !a.suggestions.length
        ? ""
        : `<div class="chips">${a.suggestions
            .map(
              ([code, name]) =>
                `<button type="button" class="chip" data-fill="${a.key}" data-value="${esc(code)}"><code>${esc(code)}</code> · ${esc(name)}</button>`
            )
            .join("")}</div>`;
    const placeholder = a.disabled
      ? "Tidak diperlukan"
      : a.suggestions.length
      ? "Contoh: " + esc(a.suggestions[0][0])
      : "Nomor akun di Accurate";
    return `
        <div class="account ${a.disabled ? "disabled" : ""} ${extraClass}">
          <div>
            <label class="account-label" for="acc-${a.key}">
              ${esc(a.label)}
              <span class="side-badge ${a.side}">${sideLabel}</span>
            </label>
            <div class="account-hint">${esc(a.hint)}</div>
          </div>
          <div>
            <input type="text" id="acc-${a.key}" value="${esc(value)}"
              placeholder="${placeholder}"
              ${a.disabled ? "disabled" : ""} autocomplete="off" spellcheck="false" />
            ${chips}
          </div>
        </div>`;
  };
  // Akun retur baru ditampilkan (dan wajib diisi) jika file berisi faktur bernilai minus
  el.accountFields.innerHTML =
    state.mode.accounts.map((a) => field(a)).join("") +
    (state.mode.returAccount
      ? `<div class="retur-block hidden" id="returBlock">
      <div class="notice warn">${icon("i-alert")}<div class="notice-body" id="returNote"></div></div>
      ${field(state.mode.returAccount, "retur")}
    </div>`
      : "");
}

function renderReturBlock() {
  const ret = state.mode.returAccount;
  if (!ret) return;
  const n = returCount();
  $("returBlock").classList.toggle("hidden", !n);
  if (!n) return;
  const replaced = state.mode.accounts.find((a) => a.key === ret.replaces);
  $("returNote").innerHTML = `<strong>${n} faktur retur terdeteksi.</strong> DPP/PPN-nya bernilai minus,
    jadi jurnalnya dibalik dan memakai ${esc(ret.label)} sebagai pengganti ${esc(replaced.label)}.`;
  el.accountFields.querySelector(".account.retur").classList.toggle("missing", !accountValues()[ret.key]);
}

function onAccountChange() {
  const values = accountValues();
  store(`accounts.${state.mode.category}`, values);
  hideResult();
  updateAll();
}

function updateChipsAndSchema() {
  const values = accountValues();
  el.accountFields.querySelectorAll(".chip").forEach((chip) => {
    chip.classList.toggle("selected", values[chip.dataset.fill] === chip.dataset.value);
  });

  const table = (accounts) => {
    const rows = accounts
      .map((a) => {
        const acc = values[a.key];
        const d = a.side === "debit";
        const star = state.mode.schemaStar?.(a) ? "*" : "";
        const label = a.label.replace("Akun ", "") +
          (a.key === "purchase" && state.mode.supplierAccounts && state.suppliers.length ? " / akun supplier" : "");
        return `<tr>
        <td>${d ? "" : "&emsp;&emsp;"}${acc ? `<strong>${esc(acc)}</strong>` : `<span class="muted">[belum diisi]</span>`} <span class="muted">${esc(label)}</span></td>
        <td class="amt d">${d ? esc(a.amount) + star : ""}</td>
        <td class="amt c">${d ? "" : esc(a.amount) + star}</td>
      </tr>`;
      })
      .join("");
    return `<table>
      <tr><td class="muted small">Akun</td><td class="amt muted small">Debit</td><td class="amt muted small">Kredit</td></tr>
      ${rows}
    </table>`;
  };
  const normal = state.mode.accounts.filter((a) => !a.disabled);
  // Jurnal retur = jurnal biasa dengan debit/kredit dibalik dan akun retur
  // menggantikan akun penjualan/pembelian; baris debit tetap di atas.
  const ret = state.mode.returAccount;
  const flip = (a) => ({ ...a, side: a.side === "debit" ? "credit" : "debit" });
  const retur = () =>
    normal
      .map((a) => (a.key === ret.replaces ? ret : flip(a)))
      .sort((x, y) => (y.side === "debit") - (x.side === "debit"));
  el.journalSchema.innerHTML = `
    <div class="schema-title">Bentuk jurnal yang akan dibuat untuk setiap ${nounOf(state.mode)}</div>
    ${table(normal)}
    ${ret && returCount() ? `<div class="schema-title">Bentuk jurnal untuk faktur retur (nilai minus)</div>${table(retur())}` : ""}
    ${state.mode.schemaNote ? `<div class="schema-note">* ${esc(state.mode.schemaNote)}</div>` : ""}`;
}

// =================================================================
// AKUN PEMBELIAN PER SUPPLIER (Masukan B1, B2, B3)
// Satu daftar dipakai bersama semua jenis faktur masukan, disimpan di
// browser ini dan bisa diekspor/diimpor sebagai file Excel. Supplier
// dicocokkan lewat NPWP; baris daftar tanpa NPWP dicocokkan lewat nama.
// Supplier yang tidak ada di daftar memakai Akun Pembelian di atas.
// =================================================================
const SUPPLIER_STORE = "supplierAccounts";
const SUPPLIER_HEADERS = ["Nama Supplier", "NPWP", "Kode Akun", "Keterangan"];

// NPWP lama 15 digit = NPWP 16 digit tanpa "0" di depan; NPWP nol semua dianggap kosong
function npwpKey(v) {
  let d = String(v ?? "").replace(/\D/g, "");
  if (d.length === 15) d = "0" + d;
  return /^0*$/.test(d) ? "" : d;
}
const supplierNameKey = (v) => normKey(v ?? "");

function loadSuppliers() {
  const list = load(SUPPLIER_STORE, []);
  state.suppliers = Array.isArray(list)
    ? list.map((s) => ({
        name: String(s?.name ?? ""),
        npwp: String(s?.npwp ?? ""),
        account: String(s?.account ?? ""),
        note: String(s?.note ?? ""),
      }))
    : [];
}

function saveSuppliers() {
  store(SUPPLIER_STORE, state.suppliers);
}

// Baris daftar untuk satu faktur (hanya yang kode akunnya terisi), atau null
function supplierFor(r) {
  const list = state.suppliers.filter((s) => s.account.trim());
  const npwp = npwpKey(r.npwp);
  if (npwp) {
    const byNpwp = list.find((s) => npwpKey(s.npwp) === npwp);
    if (byNpwp) return byNpwp;
  }
  const name = supplierNameKey(r.name);
  return (name && list.find((s) => !npwpKey(s.npwp) && supplierNameKey(s.name) === name)) || null;
}

// Apakah supplier faktur ini sudah tercantum di daftar (kode akun boleh kosong)
function supplierListed(r) {
  const npwp = npwpKey(r.npwp);
  const name = supplierNameKey(r.name);
  return state.suppliers.some((s) =>
    npwpKey(s.npwp) ? npwpKey(s.npwp) === npwp : !!name && supplierNameKey(s.name) === name
  );
}

// Supplier di file yang belum ada di daftar, satu per NPWP (atau nama jika tanpa NPWP)
function unlistedSuppliers() {
  const seen = new Map();
  for (const r of state.records) {
    if (!r.valid || supplierListed(r)) continue;
    const key = npwpKey(r.npwp) || "n:" + supplierNameKey(r.name);
    if (!seen.has(key)) seen.set(key, { name: String(r.name).trim(), npwp: npwpKey(r.npwp), account: "", note: "" });
  }
  return [...seen.values()];
}

function renderSuppliers() {
  const on = !!state.mode.supplierAccounts;
  el.supplierBlock.classList.toggle("hidden", !on);
  if (!on) return;
  const input = (i, f, value, placeholder, extra = "") =>
    `<input type="text" data-i="${i}" data-f="${f}" value="${esc(value)}" placeholder="${placeholder}"
      autocomplete="off" spellcheck="false" ${extra} />`;
  el.supplierRows.innerHTML = state.suppliers.length
    ? state.suppliers
        .map(
          (s, i) => `
      <tr data-row="${i}">
        <td>${input(i, "name", s.name, "Mis. PT A")}</td>
        <td>${input(i, "npwp", s.npwp, "16 digit", 'inputmode="numeric"')}</td>
        <td class="acct">${input(i, "account", s.account, "Mis. 001")}</td>
        <td>${input(i, "note", s.note, "Mis. Pembelian material")}</td>
        <td class="num used"></td>
        <td><button type="button" class="icon-btn danger" data-del="${i}" title="Hapus supplier" aria-label="Hapus supplier">${icon("i-trash")}</button></td>
      </tr>`
        )
        .join("")
    : `<tr class="empty-row"><td colspan="6">Belum ada supplier. Semua faktur memakai Akun Pembelian di atas.</td></tr>`;
  updateSupplierStatus();
}

// Jumlah faktur per baris daftar & ringkasan; tidak menyusun ulang isian
// supaya kursor tidak hilang saat mengetik.
function updateSupplierStatus() {
  if (!state.mode.supplierAccounts) return;
  // Faktur retur selalu memakai Akun Retur Pembelian, jadi tidak dihitung
  const valid = state.records.filter((r) => r.valid && !r.retur);
  const used = new Map();
  for (const r of valid) {
    const s = supplierFor(r);
    if (s) used.set(s, (used.get(s) || 0) + 1);
  }
  el.supplierRows.querySelectorAll("[data-row]").forEach((tr) => {
    const s = state.suppliers[tr.dataset.row];
    tr.querySelector(".used").textContent = state.file ? `${used.get(s) || 0} faktur` : "";
    tr.querySelector(".acct").classList.toggle("missing", !s.account.trim());
  });

  if (!state.file || !state.records.some((r) => r.valid)) {
    el.supplierSummary.innerHTML = `${icon("i-info")}<div class="notice-body">Setelah file Excel diunggah, jumlah faktur
      per supplier tampil di sini dan supplier yang belum terdaftar bisa ditambahkan sekaligus.</div>`;
    el.supplierSummary.className = "notice info";
    return;
  }
  const mapped = [...used.values()].reduce((a, b) => a + b, 0);
  const missing = unlistedSuppliers();
  el.supplierSummary.className = `notice ${missing.length ? "warn" : "ok"}`;
  el.supplierSummary.innerHTML = `${icon(missing.length ? "i-alert" : "i-check")}<div class="notice-body">
    <strong>${mapped} dari ${valid.length} faktur</strong> memakai akun supplier; sisanya memakai Akun Pembelian di atas.${
      returCount() ? " Faktur retur tetap memakai Akun Retur Pembelian." : ""
    }
    ${
      missing.length
        ? `<br>${missing.length} supplier di file ini belum ada di daftar.
           <button type="button" class="chip" id="supplierFromFile">Tambahkan ${missing.length} supplier dari file</button>`
        : ""
    }</div>`;
}

function onSupplierInput(e) {
  const input = e.target.closest("[data-f]");
  if (!input) return;
  state.suppliers[input.dataset.i][input.dataset.f] = input.value;
  saveSuppliers();
  hideResult();
  updateAll();
}

function onSupplierClick(e) {
  const del = e.target.closest("[data-del]");
  if (del) {
    state.suppliers.splice(Number(del.dataset.del), 1);
    saveSuppliers();
    renderSuppliers();
    hideResult();
    updateAll();
    return;
  }
  if (e.target.closest("#supplierAdd")) {
    state.suppliers.push({ name: "", npwp: "", account: "", note: "" });
    saveSuppliers();
    renderSuppliers();
    el.supplierRows.querySelector(`[data-i="${state.suppliers.length - 1}"][data-f="name"]`).focus();
    updateAll();
  } else if (e.target.closest("#supplierFromFile")) {
    const missing = unlistedSuppliers();
    state.suppliers.push(...missing);
    saveSuppliers();
    renderSuppliers();
    updateAll();
    toast(`${missing.length} supplier ditambahkan. Isi kode akunnya di daftar.`, "info");
    el.supplierRows.querySelector(`[data-i="${state.suppliers.length - missing.length}"][data-f="account"]`)?.focus();
  } else if (e.target.closest("#supplierExport")) {
    exportSuppliers();
  } else if (e.target.closest("#supplierImport")) {
    el.supplierFile.value = "";
    el.supplierFile.click();
  }
}

function exportSuppliers() {
  if (typeof XLSX === "undefined") {
    toast("Pembuat Excel gagal dimuat. Periksa koneksi internet lalu muat ulang halaman.", "error");
    return;
  }
  // Semua kolom ditulis sebagai teks agar NPWP & kode akun tidak kehilangan nol di depan
  const rows = state.suppliers.map((s) => [s.name, s.npwp, s.account, s.note]);
  const sheet = XLSX.utils.aoa_to_sheet([SUPPLIER_HEADERS, ...rows]);
  for (const cell of Object.keys(sheet)) {
    if (cell[0] !== "!") sheet[cell].z = "@";
  }
  sheet["!cols"] = [{ wch: 36 }, { wch: 20 }, { wch: 12 }, { wch: 30 }];
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, sheet, "Akun Supplier");
  XLSX.writeFile(book, "akun-pembelian-supplier.xlsx");
}

// Impor dari Excel/CSV berkolom Nama Supplier, NPWP, Kode Akun, Keterangan.
// Supplier yang sudah ada (NPWP atau nama sama) diperbarui, sisanya ditambahkan.
function importSuppliers(file) {
  if (!file) return;
  if (typeof XLSX === "undefined") {
    toast("Pembaca Excel gagal dimuat. Periksa koneksi internet lalu muat ulang halaman.", "error");
    return;
  }
  const reader = new FileReader();
  reader.onload = (event) => {
    try {
      const book = XLSX.read(event.target.result, { type: "array" });
      const rows = XLSX.utils.sheet_to_json(book.Sheets[book.SheetNames[0]], { defval: "" });
      const get = (row, names) => {
        const norm = {};
        for (const [k, v] of Object.entries(row)) norm[normKey(k)] = v;
        for (const n of names) if (norm[n] !== undefined && norm[n] !== "") return String(norm[n]).trim();
        return "";
      };
      let added = 0;
      let updated = 0;
      for (const row of rows) {
        const s = {
          name: get(row, ["namasupplier", "supplier", "namapenjual", "nama"]),
          npwp: get(row, ["npwp", "npwpnik", "npwpsupplier", "npwppenjual"]),
          account: get(row, ["kodeakun", "akun", "noakun", "nomorakun", "akunpembelian"]),
          note: get(row, ["keterangan", "deskripsi", "namaakun"]),
        };
        if (!s.name && !s.npwp) continue;
        if (npwpKey(s.npwp)) s.npwp = npwpKey(s.npwp);
        const existing = state.suppliers.find((x) =>
          npwpKey(s.npwp)
            ? npwpKey(x.npwp) === npwpKey(s.npwp)
            : !npwpKey(x.npwp) && supplierNameKey(x.name) === supplierNameKey(s.name)
        );
        if (existing) {
          Object.assign(existing, s);
          updated++;
        } else {
          state.suppliers.push(s);
          added++;
        }
      }
      if (!added && !updated) {
        toast("Tidak ada supplier yang terbaca. Pastikan ada kolom Nama Supplier/NPWP dan Kode Akun.", "error");
        return;
      }
      saveSuppliers();
      renderSuppliers();
      hideResult();
      updateAll();
      toast(`${added} supplier ditambahkan, ${updated} diperbarui.`, "success");
    } catch (error) {
      console.error("Error importing suppliers:", error);
      toast("File daftar supplier tidak dapat dibaca: " + error.message, "error");
    }
  };
  reader.onerror = () => toast("Gagal membaca file.", "error");
  reader.readAsArrayBuffer(file);
}

// Label akun di pratinjau (kolom Penjual) untuk jenis faktur masukan
function purchaseTag(r) {
  if (!state.mode.supplierAccounts || !r.valid) return "";
  const values = accountValues();
  if (r.retur) {
    return `<div class="acct-tag"><span class="code-tag">Akun retur ${esc(values.purchaseReturn || "belum diisi")}</span></div>`;
  }
  const s = supplierFor(r);
  if (s) {
    const note = s.note.trim() ? ` · ${esc(s.note.trim())}` : "";
    return `<div class="acct-tag"><span class="code-tag supplier">Akun ${esc(s.account.trim())}${note}</span></div>`;
  }
  return `<div class="acct-tag"><span class="code-tag">Akun default ${esc(values.purchase || "belum diisi")}</span></div>`;
}

// =================================================================
// FILE EXCEL
// =================================================================
function renderColumnsHelp() {
  const mode = state.mode;
  const labels = fieldLabels(mode);
  const codes = (names) => names.map((n) => `<code>${esc(n)}</code>`).join("");
  const rows = Object.entries(mode.columns)
    .map(([k, names]) => {
      const optional = mode.optionalColumns?.includes(k) ? ` <span class="muted">(opsional)</span>` : "";
      return `<tr><td>${esc(labels[k])}${optional}</td><td>${codes(names)}</td></tr>`;
    })
    .join("");
  el.columnsHelpBody.innerHTML = `
    <p class="muted">Judul kolom di Excel harus memuat salah satu nama berikut
      (huruf besar/kecil dan spasi tidak berpengaruh):</p>
    <table>${rows}
      <tr><td>Masa Pajak</td><td>${codes(PERIOD_COLUMNS)}
        <div class="muted">Opsional — menentukan bulan &amp; tahun pada nomor jurnal, mis. Januari 2026 → .2026.01. atau .26.01.</div></td></tr>
      ${
        mode.allowedStatuses
          ? `<tr><td>Status</td><td>${codes([STATUS_COLUMN])}
        <div class="muted">Opsional — jika ada, hanya faktur ${mode.allowedStatuses.join("/")} yang bisa diproses, sesuai status yang dicentang di atas tabel pratinjau; status lain (mis. AMENDED, CANCELED) selalu dilewati.</div></td></tr>`
          : ""
      }
    </table>
    ${mode.columnsNote ? `<p class="muted">${mode.columnsNote}</p>` : ""}`;
}

function handleFile(file) {
  if (!file) return;
  if (!/\.xlsx?$/i.test(file.name)) {
    toast("File harus berformat Excel (.xlsx atau .xls).", "error");
    return;
  }
  if (typeof XLSX === "undefined") {
    toast("Pembaca Excel gagal dimuat. Periksa koneksi internet lalu muat ulang halaman.", "error");
    return;
  }

  const reader = new FileReader();
  reader.onload = async (event) => {
    try {
      const workbook = XLSX.read(event.target.result, { type: "array" });
      await refreshJournaled();
      // Semua sheet dibaca; jenis data yang menentukan sheet mana yang dipakai
      state.sheets = workbook.SheetNames.map((name) => ({ name, rows: readRows(workbook.Sheets[name], name) }));
      state.sheetChoice = "";
      state.file = file;
      loadSheets();
    } catch (error) {
      console.error("Error processing file:", error);
      toast("File tidak dapat dibaca: " + error.message, "error");
    }
  };
  reader.onerror = () => toast("Gagal membaca file.", "error");
  reader.readAsArrayBuffer(file);
}

// Proses ulang data setelah file diunggah atau sheet yang dikonversi diganti
function loadSheets() {
  resetPeriods();
  state.filter = "all";
  state.skipDup = true;
  resetTable();
  hideResult();
  processRows();
  if (state.autoPeriod) announcePeriods();
  else autoDetectPeriod();
  updateAll();
  promptRetur();
}

// Kembalikan centang baris & pencarian ke awal (file, sheet, atau jenis data baru)
function resetTable() {
  state.unchecked.clear();
  state.search = "";
  state.showAll = false;
  el.rowSearch.value = "";
}

function processRows() {
  const sheets = sourceSheets(state.mode);
  state.rawRows = sheets.flatMap((s) => s.rows);
  state.autoPeriod = state.rawRows.some((row) => readPeriod(row));
  state.records = state.rawRows.map((row) => extractRecord(state.mode, row));
  state.sourceLabels = state.sheets.length > 1 ? sheets.map((s) => `${s.name} (${s.rows.length})`) : [];
  // Data dari beberapa sheet: tandai asal sheet tiap baris di pratinjau,
  // dengan nama pendek jika tidak bentrok ("Lampiran 3 - BP21" → "BP21")
  if (sheets.length > 1) {
    const short = (name) => name.split(" - ").pop();
    const unique = new Set(sheets.map((s) => short(s.name))).size === sheets.length;
    for (const r of state.records) r.tag = unique ? short(r.sheet) : r.sheet;
  }
  applyRowFilters();
}

function announcePeriods() {
  const labels = periodGroups().map((g) => periodLabel(g.key));
  if (labels.length) toast(`Periode jurnal diambil dari Masa Pajak: ${labels.join(", ")}.`, "info");
}

// Faktur bernilai minus (retur) terdeteksi: minta akun retur jika belum
// pernah diisi; jika sudah, cukup beri tahu akun mana yang dipakai.
function promptRetur() {
  const n = returCount();
  if (!n) return;
  const ret = state.mode.returAccount;
  const saved = accountValues()[ret.key];
  if (saved) {
    toast(`${n} faktur retur (nilai minus) terdeteksi, memakai ${ret.label} ${saved}.`, "info");
    return;
  }
  const replaced = state.mode.accounts.find((a) => a.key === ret.replaces);
  $("returTitle").textContent = `${n} faktur retur terdeteksi`;
  $("returText").textContent =
    `File ini berisi ${n} faktur dengan DPP/PPN bernilai minus. Faktur tersebut dicatat sebagai retur: ` +
    `jurnalnya dibalik dan memakai akun retur sebagai pengganti ${replaced.label}.`;
  $("returLabel").textContent = `Nomor ${ret.label}`;
  $("returInput").value = "";
  $("returDialog").showModal();
}

// File tanpa kolom Masa Pajak: jika user belum memilih periode sendiri,
// isi periode otomatis sesuai bulan terbanyak pada tanggal faktur.
function autoDetectPeriod() {
  if (state.periodTouched) return;
  const counts = {};
  for (const r of state.records) {
    const m = /^(\d{4})-(\d{2})-\d{2}$/.exec(String(r.date ?? ""));
    if (r.valid && m) counts[m[1] + m[2]] = (counts[m[1] + m[2]] || 0) + 1;
  }
  const top = Object.entries(counts).sort((a, b) => b[1] - a[1])[0];
  if (!top) return;
  const yy = top[0].slice(2, 4);
  const mm = top[0].slice(4, 6);
  if (![...el.year.options].some((o) => o.value === yy)) return;
  if (el.year.value === yy && el.month.value === mm) return;
  el.year.value = yy;
  el.month.value = mm;
  toast(`Periode disesuaikan ke ${periodLabel(yy + mm)} sesuai tanggal faktur.`, "info");
}

function renderFile(jvs = jvNumbers(periodGroups())) {
  const hasFile = !!state.file;
  el.dropzone.classList.toggle("hidden", hasFile);
  el.fileCard.classList.toggle("hidden", !hasFile);
  el.previewArea.classList.toggle("hidden", !hasFile);
  if (!hasFile) return;

  el.fileName.textContent = state.file.name;
  renderSheetPicker();
  const sources = state.sourceLabels.length ? ` · sheet ${state.sourceLabels.join(", ")}` : "";
  el.fileInfo.textContent = `${(state.file.size / 1024).toFixed(1)} KB · ${state.rawRows.length} baris data${sources}`;

  const valid = state.records.filter((r) => r.valid);
  const skipped = state.records.length - valid.length;
  const sum = (k) => valid.reduce((s, r) => s + r[k], 0);
  const labels = labelsOf(state.mode);

  el.stats.innerHTML = `
    <div class="stat good"><div class="stat-label">Akan diproses</div><div class="stat-value">${valid.length}</div></div>
    <div class="stat ${skipped ? "bad" : ""}"><div class="stat-label">Dilewati</div><div class="stat-value">${skipped}</div></div>
    <div class="stat"><div class="stat-label">Total ${esc(labels.base)}</div><div class="stat-value" title="${fmtNum(sum("dpp"))}">${fmtNum(sum("dpp"))}</div></div>
    <div class="stat"><div class="stat-label">Total ${esc(labels.tax)}</div><div class="stat-value" title="${fmtNum(sum("ppn"))}">${fmtNum(sum("ppn"))}</div></div>`;

  renderRowOptions();
  renderFormatWarning(valid.length);

  // Filter (tombol "Retur" hanya muncul jika ada faktur retur)
  const returs = returCount();
  if (state.filter === "retur" && !returs) state.filter = "all";
  const counts = { all: state.records.length, valid: valid.length, skip: skipped, retur: returs };
  el.rowFilter.querySelectorAll("button").forEach((b) => {
    b.classList.toggle("active", b.dataset.filter === state.filter);
    if (b.dataset.filter === "retur") b.classList.toggle("hidden", !returs);
    b.innerHTML = `${b.textContent.replace(/\s*\d+$/, "")}<span class="count">${counts[b.dataset.filter]}</span>`;
  });

  // Tabel
  const shown = visibleRows(jvs);
  const selectable = shown.filter(({ r }) => r.selectable);
  const picked = selectable.filter(({ r }) => !r.off).length;
  el.pickAll.disabled = !selectable.length;
  el.pickAll.checked = !!picked && picked === selectable.length;
  el.pickAll.indeterminate = !!picked && picked < selectable.length;
  const limited = state.showAll ? shown : shown.slice(0, ROW_LIMIT);
  el.rowCount.textContent = state.search
    ? `${shown.length} baris cocok`
    : limited.length < shown.length ? `Menampilkan ${limited.length} dari ${shown.length} baris` : "";
  el.showAll.classList.toggle("hidden", limited.length === shown.length);
  el.showAll.textContent = `Tampilkan semua (${shown.length} baris)`;
  const rows = limited.map(({ r, jv }) => `
      <tr class="${r.valid ? "" : "skip"}">
        <td class="muted pick"><input type="checkbox" data-row="${esc(rowId(r))}" aria-label="Proses baris ${r.rowNum}"
          ${r.valid ? "checked" : ""} ${r.selectable ? "" : "disabled"} /><span>${r.rowNum}</span></td>
        <td class="inv">${esc(r.invoiceNo ?? "–")}<div class="npwp">${
          r.tag ? `<span class="code-tag" title="Sheet ${esc(r.sheet)}">${esc(r.tag)}</span> ` : ""
        }${r.retur ? `<span class="code-tag retur">Retur</span> ` : ""}${
          r.dupReason && r.valid
            ? `<span class="code-tag dup" title="${esc(r.dupReason)}">Jurnal ganda</span> `
            : r.sameNo
            ? `<span class="code-tag dup" title="Nilainya berbeda, jadi tetap diproses">${esc(r.sameNo)}</span> `
            : ""
        }${
          r.code ? `<span class="code-tag">Kode ${esc(r.code)}</span> ` : ""
        }${displayDate(r.date)}</div></td>
        <td class="name">${esc(r.name ?? "–")}<div class="npwp">${esc(r.nameNote ?? r.npwp ?? "")}</div>${purchaseTag(r)}</td>
        <td class="num hide-sm">${fmtNum(r.dpp)}</td>
        <td class="num hide-sm">${
          r.ppnIgnored !== undefined
            ? `0<div class="ignored" title="PPN tidak dihitung karena kode ${esc(r.code)}">${fmtNum(r.ppnIgnored)}</div>`
            : fmtNum(r.ppn)
        }</td>
        <td class="num"><strong>${fmtNum(r.total)}</strong></td>
        <td>${
          r.valid
            ? `<span class="badge ok">${icon("i-check")}${esc(jv)}</span>`
            : `<span class="badge skip">${icon("i-alert")}Dilewati</span><div class="reason">${esc(r.reasons.join(", "))}</div>`
        }</td>
      </tr>`);
  el.previewBody.innerHTML =
    rows.join("") ||
    `<tr class="empty-row"><td colspan="7">${
      state.records.length ? state.search ? "Tidak ada baris yang cocok dengan pencarian." : "Tidak ada baris untuk filter ini." : "File tidak berisi data."
    }</td></tr>`;
  renderRecap();
}

// Baris tabel sesuai filter & pencarian (nomor, nama, NPWP, nomor jurnal):
// [{ r, jv }]. Spasi & tanda baca diabaikan, jadi 040.026-00… = 04002600….
const ROW_LIMIT = 300;
function visibleRows(jvs) {
  const q = normKey(state.search);
  const out = [];
  state.records.forEach((r, i) => {
    if (state.filter === "valid" && !r.valid) return;
    if (state.filter === "skip" && r.valid) return;
    if (state.filter === "retur" && !r.retur) return;
    if (q && ![r.invoiceNo, r.name, r.npwp, jvs[i]].some((v) => normKey(v ?? "").includes(q))) return;
    out.push({ r, jv: jvs[i] });
  });
  return out;
}

// Centang/hapus centang beberapa baris sekaligus
function pickRows(ids, on) {
  for (const id of ids) {
    if (on) state.unchecked.delete(id);
    else state.unchecked.add(id);
  }
  hideResult();
  refilterRows();
}

// =================================================================
// REKAP PER MASA & PER AKUN
// =================================================================
const round2 = (n) => Math.round(n * 100) / 100;

// Total per akun dihitung dari jurnal yang sama dengan isi file XML, jadi akun
// retur, akun supplier, dan PPN yang tidak diakui sudah ikut diperhitungkan.
function recapData() {
  const groups = periodGroups();
  const jvs = jvNumbers(groups);
  const mode = state.mode;
  const periods = groups.map((g) => ({ key: g.key, count: 0, returs: 0, dpp: 0, ppn: 0, ignored: 0, total: 0 }));
  const byKey = new Map(periods.map((x) => [x.key, x]));
  for (const r of state.records) {
    if (!r.valid) continue;
    const x = byKey.get(state.autoPeriod ? r.period : groups[0].key);
    x.count++;
    if (r.retur) x.returs++;
    x.dpp = round2(x.dpp + r.dpp);
    x.ppn = round2(x.ppn + r.ppn);
    x.ignored = round2(x.ignored + (r.ppnIgnored || 0));
    x.total = round2(x.total + r.total);
  }

  // Akun yang belum diisi memakai namanya sebagai pengganti nomor
  const values = accountValues();
  const names = new Map();
  const addName = (no, name) => names.set(no, (names.get(no) || new Set()).add(name));
  for (const a of [...mode.accounts, mode.returAccount].filter(Boolean)) {
    if (a.disabled) continue;
    values[a.key] = values[a.key] || `(${a.label} belum diisi)`;
    addName(values[a.key], a.label.replace(/^Akun /, ""));
  }
  if (mode.supplierAccounts) {
    for (const sup of state.suppliers) if (sup.account.trim()) addName(sup.account.trim(), sup.note.trim() || "Akun supplier");
  }
  const accounts = new Map();
  const line = /<GLACCOUNT>([\s\S]*?)<\/GLACCOUNT>\s*<GLAMOUNT>([\s\S]*?)<\/GLAMOUNT>/g;
  for (const m of buildXml(mode, state.records, values, jvs).matchAll(line)) {
    const no = unesc(m[1]);
    const amount = Number(m[2]);
    if (!accounts.has(no)) accounts.set(no, { no, name: [...(names.get(no) || [])].join(", "), debit: 0, credit: 0 });
    const a = accounts.get(no);
    if (amount > 0) a.debit = round2(a.debit + amount);
    else a.credit = round2(a.credit - amount);
  }
  const list = [...accounts.values()].sort((a, b) => a.no.localeCompare(b.no, "id", { numeric: true }));
  const sum = (rows, k) => round2(rows.reduce((t, x) => t + x[k], 0));
  return { periods, accounts: list, debit: sum(list, "debit"), credit: sum(list, "credit"), sum, jvs };
}

function renderRecap() {
  const any = state.records.some((r) => r.valid);
  el.recap.classList.toggle("hidden", !any);
  if (!any || !el.recap.open) return;
  const d = recapData();
  const labels = labelsOf(state.mode);
  const num = (n) => `<td class="num">${fmtNum(n)}</td>`;
  const ignored = d.sum(d.periods, "ignored");
  el.recapBody.innerHTML = `
    <div class="table-wrap"><table class="data-table">
      <thead><tr><th>Masa</th><th class="num">Jumlah</th><th class="num">${esc(labels.base)}</th>
        <th class="num">${esc(labels.tax)}</th><th class="num">${esc(labels.total)}</th></tr></thead>
      <tbody>${d.periods
        .map((x) => `<tr><td>${esc(periodLabel(x.key))}</td><td class="num">${x.count}${
          x.returs ? ` <span class="muted">(${x.returs} retur)</span>` : ""
        }</td>${num(x.dpp)}${num(x.ppn)}${num(x.total)}</tr>`)
        .join("")}</tbody>
      <tfoot><tr><td>Total</td><td class="num">${d.sum(d.periods, "count")}</td>${num(d.sum(d.periods, "dpp"))}${num(
        d.sum(d.periods, "ppn")
      )}${num(d.sum(d.periods, "total"))}</tr></tfoot>
    </table></div>
    ${ignored ? `<p class="muted small">PPN yang tidak dihitung (kode ${esc(state.mode.ppnIgnoredCodes.join("/"))}): ${fmtNum(ignored)}</p>` : ""}
    <div class="table-wrap"><table class="data-table">
      <thead><tr><th>Akun</th><th>Nama</th><th class="num">Debit</th><th class="num">Kredit</th></tr></thead>
      <tbody>${d.accounts
        .map((a) => `<tr><td>${esc(a.no)}</td><td>${esc(a.name)}</td>${num(a.debit)}${num(a.credit)}</tr>`)
        .join("")}</tbody>
      <tfoot><tr><td>Total</td><td>${d.debit === d.credit ? "Seimbang" : "TIDAK seimbang"}</td>${num(d.debit)}${num(d.credit)}</tr></tfoot>
    </table></div>`;
}

function exportRecap() {
  if (typeof XLSX === "undefined") {
    toast("Pembuat Excel gagal dimuat. Periksa koneksi internet lalu muat ulang halaman.", "error");
    return;
  }
  const d = recapData();
  const labels = labelsOf(state.mode);
  const text = (v) => (v === undefined || v === null ? "" : String(v));
  const date = (r) => (/^\d{4}-\d{2}-\d{2}$/.test(r.date) ? displayDate(r.date) : text(r.date));
  const amount = (n) => (isNaN(n) ? "" : n);
  const book = XLSX.utils.book_new();
  const add = (name, rows, widths) => {
    const sheet = XLSX.utils.aoa_to_sheet(rows);
    for (const cell of Object.values(sheet)) if (cell && cell.t === "n") cell.z = "#,##0.##";
    sheet["!cols"] = widths.map((wch) => ({ wch }));
    XLSX.utils.book_append_sheet(book, sheet, name);
  };
  add("Info", [
    ["Perusahaan", activeProfile().name],
    ["Jenis data", state.mode.title],
    ["File sumber", state.file.name],
    ["Dibuat", new Date().toLocaleString("id-ID")],
  ], [16, 60]);
  add("Per Masa", [
    ["Masa", "Jumlah", "Retur", labels.base, labels.tax, `${labels.tax} tidak dihitung`, labels.total],
    ...d.periods.map((x) => [periodLabel(x.key), x.count, x.returs, x.dpp, x.ppn, x.ignored, x.total]),
    ["TOTAL", ...["count", "returs", "dpp", "ppn", "ignored", "total"].map((k) => d.sum(d.periods, k))],
  ], [18, 10, 8, 18, 18, 20, 18]);
  add("Per Akun", [
    ["Akun", "Nama", "Debit", "Kredit"],
    ...d.accounts.map((a) => [a.no, a.name, a.debit, a.credit]),
    ["TOTAL", "", d.debit, d.credit],
  ], [16, 36, 18, 18]);
  const docLabel = `No. ${labels.doc}`;
  add("Faktur", [
    ["No. Jurnal", docLabel, "Tanggal", state.mode.party, "NPWP/NIK", labels.base, labels.tax, labels.total, "Baris Excel"],
    ...state.records.flatMap((r, i) =>
      r.valid ? [[d.jvs[i], text(r.invoiceNo), date(r), text(r.name), text(r.npwp), r.dpp, r.ppn, r.total, r.rowNum]] : []
    ),
  ], [20, 22, 12, 36, 20, 16, 16, 16, 11]);
  add("Dilewati", [
    ["Baris Excel", docLabel, "Tanggal", state.mode.party, labels.base, labels.tax, "Alasan"],
    ...state.records.flatMap((r) =>
      r.valid ? [] : [[r.rowNum, text(r.invoiceNo), date(r), text(r.name), amount(r.dpp), amount(r.ppn), r.reasons.join(", ")]]
    ),
  ], [11, 22, 12, 36, 16, 16, 50]);
  const keys = d.periods.map((x) => x.key);
  XLSX.writeFile(book, `rekap_${state.mode.category}_${[...new Set([keys[0], keys[keys.length - 1]])].join("-")}.xlsx`);
}

// Centang status faktur & "Lewati faktur yang sudah dijurnal" di atas tabel.
// Baris yang masa pajaknya tidak dicentang tidak ikut dihitung.
function renderRowOptions() {
  const mode = state.mode;
  const hasStatus = !!mode.allowedStatuses && state.rawRows.some((row) => row.__hasStatus__);
  el.statusFilter.classList.toggle("hidden", !hasStatus);
  if (hasStatus) {
    const counts = {};
    state.rawRows.forEach((row, i) => {
      if (state.autoPeriod && state.periodOff.has(state.records[i].period)) return;
      counts[rowStatus(row)] = (counts[rowStatus(row)] || 0) + 1;
    });
    const checked = checkedStatuses(mode);
    el.statusFilter.querySelectorAll("[data-status]").forEach((box) => {
      box.checked = checked.includes(box.dataset.status);
      box.parentElement.querySelector(".count").textContent = counts[box.dataset.status] || 0;
    });
  }
  const dups = state.records.filter((r) => r.dupReason && !r.outside);
  const done = dups.filter((r) => state.journaled.has(docKey(mode, r))).length;
  const parts = [];
  if (done) parts.push(`${done} sudah pernah dijurnal`);
  if (dups.length > done) parts.push(`${dups.length - done} kembar di file ini`);
  el.dupOption.classList.toggle("hidden", !dups.length);
  el.skipDup.checked = state.skipDup;
  el.dupLabel.textContent = `Lewati ${nounOf(mode)} yang sudah dijurnal atau kembar (${parts.join(", ")})`;
}

// Dropdown "Sheet yang dikonversi", hanya untuk file dengan lebih dari 1 sheet.
// Pilihan pertama = otomatis (sheet yang kolomnya cocok dengan jenis data).
function renderSheetPicker() {
  const many = state.sheets.length > 1;
  el.sheetPicker.classList.toggle("hidden", !many);
  if (!many) return;
  const mode = state.mode;
  const matching = new Set(matchingSheets(mode));
  const autoNames = sourceSheets(mode, false).map((s) => s.name);
  const option = (s) => {
    const info = !s.rows.length ? "kosong" : `${s.rows.length} baris${matching.has(s) ? "" : ", kolom tidak cocok"}`;
    return `<option value="${esc(s.name)}">${esc(s.name)} (${info})</option>`;
  };
  el.sheetSelect.innerHTML =
    `<option value="">Otomatis: ${esc(autoNames.join(", "))}</option>` +
    state.sheets.map(option).join("");
  el.sheetSelect.value = state.sheetChoice;
  const chosen = state.sheets.find((s) => s.name === state.sheetChoice);
  el.sheetHint.textContent = !matching.size
    ? `Tidak ada sheet yang kolomnya cocok untuk ${mode.title}.`
    : chosen && !matching.has(chosen)
      ? `Kolom sheet ini tidak cocok untuk ${mode.title}; pilih "Otomatis" atau sheet lain.`
      : "";
}

function renderFormatWarning(validCount) {
  if (!state.records.length || validCount > 0) {
    el.formatWarning.classList.add("hidden");
    return;
  }
  // Semua faktur yang cocok sudah pernah dijurnal: bukan salah format/jenis data
  if (state.records.some((r) => r.dupReason && !r.outside)) {
    el.formatWarning.innerHTML = `${icon("i-alert")}<div class="notice-body">
      <strong>Tidak ada ${nounOf(state.mode)} baru.</strong>
      Semua ${nounOf(state.mode)} pada pilihan ini sudah pernah dijurnal. Untuk membuat jurnalnya lagi, hapus centang
      "Lewati" di atas atau hapus file lamanya dari Riwayat.</div>`;
    el.formatWarning.classList.remove("hidden");
    return;
  }
  if (state.records.some((r) => r.off || r.outside)) {
    el.formatWarning.innerHTML = `${icon("i-alert")}<div class="notice-body">
      <strong>Tidak ada ${nounOf(state.mode)} yang dicentang.</strong>
      Centang minimal satu ${nounOf(state.mode)} di tabel, atau satu masa pajak di langkah 2.</div>`;
    el.formatWarning.classList.remove("hidden");
    return;
  }
  const headers = headersOf(state.rawRows);
  const labels = fieldLabels(state.mode);
  const missing = missingColumns(state.mode, headers).map((k) => labels[k]);

  // Cari jenis data lain yang cocok dengan file ini (masing-masing dengan
  // sheet-nya sendiri). Lampiran B1/B2/B3 Coretax memakai kolom yang hampir
  // sama, jadi jika jumlahnya seri dipakai tebakan dari kolom pembedanya.
  const guess = guessModeId(headers);
  const better = MODES.filter((m) => m !== state.mode)
    .map((m) => {
      const rows = sourceSheets(m).flatMap((s) => s.rows);
      const auto = rows.some((row) => readPeriod(row));
      return { m, n: rows.filter((row) => extractRecord(m, row, auto).valid).length };
    })
    .sort((a, b) => b.n - a.n || (b.m.id === guess) - (a.m.id === guess))[0];

  el.formatWarning.innerHTML = `
    ${icon("i-alert")}
    <div class="notice-body">
      <strong>Tidak ada ${nounOf(state.mode)} yang bisa diproses.</strong>
      ${
        missing.length
          ? `Kolom berikut tidak ditemukan di file: <strong>${esc(missing.join(", "))}</strong>.`
          : state.rawRows.some((row) => statusReason(state.mode, row))
          ? checkedStatuses(state.mode).length
            ? `Hanya faktur berstatus ${checkedStatuses(state.mode).join(", ")} yang diproses; lihat alasan tiap baris di tabel.`
            : "Centang minimal satu status faktur."
          : "Semua baris datanya tidak lengkap."
      }
      ${
        better && better.n > 0
          ? `<div style="margin-top:8px">File ini sepertinya untuk <strong>${esc(better.m.title)}</strong> (${better.n} ${nounOf(better.m)} cocok).
             <button type="button" class="btn btn-ghost btn-sm" data-switch="${better.m.id}" style="margin-left:6px">Ganti ke ${esc(better.m.title.replace("Faktur Pajak ", ""))}</button></div>`
          : `<div style="margin-top:4px">Pastikan Anda memilih jenis data yang benar dan file berasal dari unduhan DJP/Coretax.</div>`
      }
    </div>`;
  el.formatWarning.classList.remove("hidden");
}

// Tebakan lampiran SPT dari judul kolom (PPh 21: ada Penghasilan Bruto,
// A2: pembeli, B1: ada Keterangan, B2: ada Kode Transaksi, B3: tanpa
// keduanya). Hanya untuk saran.
function guessModeId(headers) {
  if (headers.has("penghasilanbruto")) return "pph21";
  if (headers.has("namapembeli")) return "keluaran";
  if (headers.has("keterangan")) return "b1";
  if (headers.has("kodetransaksi")) return "b2";
  if (headers.has("namapenjual")) return "b3";
  return null;
}

function clearFile() {
  state.file = null;
  state.sheets = [];
  state.sheetChoice = "";
  state.sourceLabels = [];
  state.rawRows = [];
  state.records = [];
  state.autoPeriod = false;
  resetPeriods();
  el.fileInput.value = "";
  hideResult();
  updateAll();
}

// =================================================================
// RINGKASAN & TOMBOL KONVERSI
// =================================================================
function readiness(groups) {
  const accounts = accountValues();
  const required = requiredAccounts();
  const accTotal = required.length;
  const accFilled = required.filter((a) => accounts[a.key]).length;
  const returMissing = returCount() > 0 && !accounts[state.mode.returAccount.key];
  const validCount = state.records.filter((r) => r.valid).length;
  const [first] = groups;
  const noun = nounOf(state.mode);
  const choices = periodChoices();
  const noneChecked = choices.length > 0 && choices.every((c) => !c.on);

  return [
    { ok: true, label: "Jenis data", sub: state.mode.title, step: "step1" },
    {
      ok: !noneChecked,
      label: "Periode",
      hint: "Centang minimal satu masa pajak di langkah 2.",
      sub: noneChecked
        ? "Belum ada masa pajak yang dicentang"
        : !first
        ? `Dari Masa Pajak · menunggu ${noun} valid`
        : groups.length > 1 || choices.length > 1
        ? `Dari Masa Pajak · ${groups.map((g) => periodLabel(g.key)).join(", ")}${
            choices.length > groups.length ? ` (${groups.length} dari ${choices.length} masa pajak)` : ""
          }`
        : `${periodLabel(first.key)}${state.autoPeriod ? " (Masa Pajak)" : ""} · mulai ${jvNumber(
            state.mode, first.key, first.start
          )}`,
      step: "step2",
    },
    {
      ok: accFilled === accTotal,
      label: "Akun Accurate",
      sub:
        accFilled === accTotal
          ? "Semua akun terisi"
          : `${accFilled} dari ${accTotal} akun terisi${returMissing ? " (akun retur belum diisi)" : ""}`,
      step: "step3",
      hint: returMissing
        ? `File berisi faktur retur. Isi ${state.mode.returAccount.label} di langkah 3.`
        : "Isi semua nomor akun di langkah 3.",
    },
    {
      ok: validCount > 0,
      label: "File Excel",
      sub: !state.file
        ? "Belum ada file"
        : validCount
        ? `${validCount} ${noun} siap diproses${returCount() ? ` (${returCount()} retur)` : ""}`
        : `Tidak ada ${noun} yang valid`,
      step: "step4",
      hint: "Unggah file Excel di langkah 4.",
    },
  ];
}

function updateAll() {
  const groups = periodGroups();
  renderPeriods(groups);
  renderReturBlock();
  updateChipsAndSchema();
  updateSupplierStatus();
  renderFile(jvNumbers(groups));

  const items = readiness(groups);
  el.checklist.innerHTML = items
    .map(
      (it) => `<li class="${it.ok ? "ok" : ""}"><span class="tick">${icon("i-check")}</span>
        <span>${esc(it.label)}<span class="sub">${esc(it.sub)}</span></span></li>`
    )
    .join("");
  items.forEach((it) => $(it.step).classList.toggle("done", it.ok));

  const ready = items.every((it) => it.ok);
  el.convertButton.disabled = !ready;
  const firstMissing = items.find((it) => !it.ok);
  el.convertHint.textContent = ready ? "Semua siap. Klik untuk membuat file XML." : firstMissing.hint;
  el.convertHint.classList.toggle("hidden", !el.resultCard.classList.contains("hidden"));
}

function convert() {
  const accounts = accountValues();
  const groups = periodGroups();
  const valid = state.records.filter((r) => r.valid);
  if (!valid.length) return;

  const jvs = jvNumbers(groups);
  const xml = buildXml(state.mode, state.records, accounts, jvs);
  const docs = state.records.flatMap((r, i) => (r.valid ? [[docKey(state.mode, r), jvs[i]]] : []));
  const keys = groups.map((g) => g.key);
  const span = keys.length > 1 ? `${keys[0]}-${keys[keys.length - 1]}` : keys[0];
  const filename = `${state.mode.category}_${span}_${Date.now()}.xml`;

  el.xmlOutput.textContent = xml;
  if (state.downloadUrl) URL.revokeObjectURL(state.downloadUrl);
  state.downloadUrl = URL.createObjectURL(new Blob([xml], { type: "application/xml" }));
  el.downloadLink.href = state.downloadUrl;
  el.downloadLink.download = filename;
  const returs = returCount();
  el.resultText.textContent = `${valid.length} jurnal${returs ? ` (${returs} retur)` : ""} · ${groups
    .map(jvRange)
    .join("; ")}`;
  el.resultCard.classList.remove("hidden");
  el.convertHint.classList.add("hidden");

  for (const g of groups) {
    const last = g.start + g.count - 1;
    store(lastIndexKey(g.key), Math.max(last, load(lastIndexKey(g.key), 0)));
  }
  saveToHistory(filename, xml, docs);
  toast(`${valid.length} jurnal berhasil dibuat.`, "success");
  el.resultCard.scrollIntoView({ behavior: "smooth", block: "nearest" });
}

function hideResult() {
  el.resultCard.classList.add("hidden");
  el.convertHint.classList.remove("hidden");
}

// =================================================================
// RIWAYAT (disimpan di browser ini dengan IndexedDB)
// =================================================================
const isMine = (item) => (item.profile || "") === state.profile;
const historyDb = (() => {
  let opening = null;
  function open() {
    if (!opening) {
      opening = new Promise((resolve, reject) => {
        if (!window.indexedDB) return reject(new Error("IndexedDB tidak didukung"));
        const req = indexedDB.open("fpconv", 1);
        req.onupgradeneeded = () => {
          const s = req.result.createObjectStore("history", { keyPath: "id", autoIncrement: true });
          s.createIndex("category", "category");
        };
        req.onsuccess = () => resolve(req.result);
        req.onerror = () => reject(req.error);
      });
    }
    return opening;
  }
  async function run(mode, fn) {
    const db = await open();
    return new Promise((resolve, reject) => {
      const tx = db.transaction("history", mode);
      const req = fn(tx.objectStore("history"));
      tx.oncomplete = () => resolve(req.result);
      tx.onerror = () => reject(tx.error);
      tx.onabort = () => reject(tx.error);
    });
  }
  return {
    add: (item) => run("readwrite", (s) => s.add(item)),
    // `raw` & `replaceAll` untuk semua perusahaan (cadangan); sisanya hanya
    // untuk perusahaan aktif. Riwayat perusahaan pertama tidak punya `profile`.
    raw: () => run("readonly", (s) => s.getAll()),
    all: async () => (await run("readonly", (s) => s.getAll())).filter(isMine),
    list: async (category) =>
      (await run("readonly", (s) => s.index("category").getAll(category))).filter(isMine),
    get: (id) => run("readonly", (s) => s.get(id)),
    remove: (id) => run("readwrite", (s) => s.delete(id)),
    // Tanpa `category`: riwayat semua jenis data
    removeAll: (category, profile = state.profile) =>
      run("readwrite", (s) => {
        const req = s.openCursor();
        req.onsuccess = () => {
          const cursor = req.result;
          if (!cursor) return;
          const item = cursor.value;
          if ((item.profile || "") === profile && (category === undefined || item.category === category)) cursor.delete();
          cursor.continue();
        };
        return req;
      }),
    replaceAll: (items) =>
      run("readwrite", (s) => {
        const req = s.clear();
        items.forEach((item) => s.add(item));
        return req;
      }),
  };
})();

function setStorageStatus(ok) {
  state.storageOk = ok;
  el.serverStatus.classList.toggle("ok", ok);
  el.serverStatus.classList.toggle("off", !ok);
  el.serverStatus.querySelector(".label").textContent = ok ? "Riwayat di browser ini" : "Riwayat nonaktif";
  el.serverStatus.title = ok
    ? "Setiap file XML otomatis disimpan di browser ini saja. Data tidak dikirim ke mana pun."
    : "Browser tidak mengizinkan penyimpanan (mis. mode penyamaran). Konversi tetap bisa, tetapi riwayat tidak tersimpan.";
}

async function saveToHistory(filename, content, docs) {
  if (!state.storageOk) return;
  try {
    await historyDb.add({
      profile: state.profile,
      category: state.mode.category,
      filename,
      xml_content: content,
      docs,
      created_at: new Date().toISOString(),
    });
    loadHistory();
    // Pratinjau sengaja tidak disaring ulang di sini, supaya file bisa langsung
    // dibuat lagi (mis. salah akun); tandanya berlaku saat pilihan/file berubah.
    await refreshJournaled();
  } catch (err) {
    console.error("Gagal menyimpan riwayat:", err);
    toast("File XML dibuat, tetapi gagal disimpan ke riwayat.", "error");
  }
}

async function loadHistory() {
  const category = state.mode.category;
  try {
    const data = await historyDb.list(category);
    setStorageStatus(true);
    if (category !== state.mode.category) return;
    renderHistory(data.sort((a, b) => b.id - a.id));
  } catch (err) {
    console.error("Gagal memuat riwayat:", err);
    setStorageStatus(false);
    el.clearHistory.classList.add("hidden");
    el.historyList.innerHTML = `<li class="empty muted small">
      ${icon("i-info")}<br />
      Riwayat tidak tersedia karena browser tidak mengizinkan penyimpanan
      (misalnya mode penyamaran/incognito).<br />Konversi tetap dapat digunakan.</li>`;
  }
}

function renderHistory(data) {
  el.clearHistory.classList.toggle("hidden", !data.length);
  if (!data.length) {
    el.historyList.innerHTML = `<li class="empty muted small">Belum ada file untuk jenis data ini.</li>`;
    return;
  }
  el.historyList.innerHTML = "";
  for (const item of data) {
    // Nama file: <kategori>_<YYMM>[-<YYMM>]_<waktu>.xml
    const m = /_(\d{4})(?:-(\d{4}))?_\d+\.xml$/.exec(item.filename);
    const title = m
      ? `Periode ${periodLabel(m[1])}${m[2] ? ` – ${periodLabel(m[2])}` : ""}`
      : item.filename;
    const when = new Date(item.created_at).toLocaleString("id-ID", {
      day: "numeric", month: "short", year: "numeric", hour: "2-digit", minute: "2-digit",
    });

    const li = document.createElement("li");
    li.innerHTML = `
      <div class="h-meta">
        <div class="h-name">${esc(title)}</div>
        <div class="h-file" title="${esc(item.filename)}">Dibuat ${esc(when)}</div>
      </div>
      <div class="h-actions">
        <button class="icon-btn" type="button" data-act="download" title="Unduh">${icon("i-download")}</button>
        <button class="icon-btn danger" type="button" data-act="delete" title="Hapus">${icon("i-trash")}</button>
      </div>`;
    li.querySelector('[data-act="download"]').addEventListener("click", () => downloadFromHistory(item.id, item.filename));
    li.querySelector('[data-act="delete"]').addEventListener("click", () => deleteHistory(item.id, title, when));
    el.historyList.appendChild(li);
  }
}

function downloadText(filename, content, type) {
  const url = URL.createObjectURL(new Blob([content], { type }));
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 100);
}

async function downloadFromHistory(id, filename) {
  try {
    const item = await historyDb.get(id);
    if (!item) throw new Error("File tidak ditemukan");
    downloadText(filename, item.xml_content, "application/xml");
  } catch (err) {
    toast("Gagal mengunduh file: " + err.message, "error");
  }
}

async function deleteHistory(id, title, when) {
  const ok = await confirmDialog(
    "Hapus dari riwayat?",
    `${title} (dibuat ${when}) akan dihapus permanen dari riwayat. File yang sudah Anda unduh tidak terpengaruh, ` +
      `tetapi ${nounOf(state.mode)} di dalamnya tidak lagi ditandai sudah dijurnal.`
  );
  if (!ok) return;
  try {
    await historyDb.remove(id);
    toast("File dihapus dari riwayat.", "success");
    loadHistory();
    await refreshJournaled();
    refilterRows();
  } catch (_) {
    toast("Gagal menghapus data.", "error");
  }
}

// Hapus seluruh riwayat jenis data yang sedang dipilih sekaligus;
// riwayat jenis data lain ikut dihapus hanya jika dicentang.
async function deleteAllHistory() {
  const category = state.mode.category;
  try {
    const items = await historyDb.all();
    const all = items.length;
    const own = items.filter((x) => x.category === category).length;
    const others = all - own;
    const ok = await confirmDialog(
      "Hapus semua riwayat?",
      `Semua ${own} file riwayat ${state.mode.title.replace("Faktur Pajak ", "")} akan dihapus permanen. ` +
        `File yang sudah Anda unduh tidak terpengaruh, tetapi ${nounOf(state.mode)} di dalamnya tidak lagi ditandai sudah dijurnal.`,
      "Hapus semua",
      others ? `Hapus juga riwayat jenis data lain (${others} file)` : null
    );
    if (!ok) return;
    const everything = others > 0 && $("confirmCheck").checked;
    await historyDb.removeAll(everything ? undefined : category);
    toast(`${everything ? all : own} file dihapus dari riwayat.`, "success");
    loadHistory();
    await refreshJournaled();
    refilterRows();
  } catch (_) {
    toast("Gagal menghapus riwayat.", "error");
  }
}

// =================================================================
// PERUSAHAAN (PROFIL) & CADANGAN
// Nomor akun, daftar supplier, status, nomor urut terakhir, dan riwayat
// terpisah per perusahaan. Ganti perusahaan = halaman dimuat ulang, supaya
// file dan data perusahaan lama tidak ada yang tertinggal di layar.
// =================================================================
const PROFILE_ID = /^[a-z0-9]{0,20}$/;

function cleanProfiles(list) {
  const out = (Array.isArray(list) ? list : [])
    .filter((x) => x && PROFILE_ID.test(x.id) && typeof x.name === "string" && x.name.trim())
    .map((x) => ({ id: x.id, name: x.name.trim() }));
  if (!out.some((x) => x.id === "")) out.unshift({ id: "", name: "Perusahaan utama" });
  return out;
}
const profiles = () => cleanProfiles(load("profiles", []));
const activeProfile = () => profiles().find((x) => x.id === state.profile) || profiles()[0];

// Muat ulang halaman; `message` ditampilkan setelahnya
function reloadWith(message) {
  try {
    sessionStorage.setItem(STORAGE_PREFIX + "flash", message);
  } catch (_) {}
  location.reload();
}

function useProfile(id) {
  const name = profiles().find((x) => x.id === id).name;
  store("profile", id);
  reloadWith(`Perusahaan aktif: ${name}.`);
}

function profileKeys(id) {
  const keys = Object.keys(localStorage).filter((k) => k.startsWith(STORAGE_PREFIX));
  if (id) return keys.filter((k) => k.startsWith(profilePrefix(id)));
  return keys.filter((k) => !k.startsWith(STORAGE_PREFIX + "p.") && !SHARED_KEYS.includes(k.slice(STORAGE_PREFIX.length)));
}

function addProfile(name, copy) {
  const id = Date.now().toString(36);
  store("profiles", [...profiles(), { id, name }]);
  if (!profiles().some((x) => x.id === id)) {
    toast("Browser tidak mengizinkan penyimpanan, jadi perusahaan baru tidak bisa dibuat.", "error");
    return;
  }
  // Nomor urut terakhir (lastIndex) sengaja tidak ikut disalin
  if (copy) {
    const from = profilePrefix(state.profile);
    for (const k of profileKeys(state.profile)) {
      const key = k.slice(from.length);
      if (!key.startsWith("lastIndex.")) localStorage.setItem(profilePrefix(id) + key, localStorage.getItem(k));
    }
  }
  useProfile(id);
}

async function removeProfile(id) {
  const { name } = profiles().find((x) => x.id === id);
  const ok = await confirmDialog(
    "Hapus perusahaan?",
    `Nomor akun, daftar supplier, dan semua riwayat ${name} akan dihapus permanen dari browser ini. ` +
      "Unduh cadangan dulu jika masih mungkin diperlukan."
  );
  if (!ok) return;
  try {
    await historyDb.removeAll(undefined, id);
    profileKeys(id).forEach((k) => localStorage.removeItem(k));
    store("profiles", profiles().filter((x) => x.id !== id));
    if (id === state.profile) return useProfile("");
    renderDataDialog();
    toast(`${name} dihapus.`, "success");
  } catch (err) {
    console.error("Gagal menghapus perusahaan:", err);
    toast("Gagal menghapus perusahaan.", "error");
  }
}

function renderProfile() {
  const list = profiles();
  $("profileLabel").textContent = activeProfile().name;
  $("profileSide").textContent = activeProfile().name;
  $("profileSide").classList.toggle("hidden", list.length < 2);
}

function renderDataDialog() {
  renderProfile();
  $("profileList").innerHTML = profiles()
    .map((x) => {
      const active = x.id === state.profile;
      return `<li>
        <input type="text" value="${esc(x.name)}" data-rename="${x.id}" aria-label="Nama perusahaan" autocomplete="off" />
        ${active ? `<span class="badge ok">${icon("i-check")}Aktif</span>` : `<button type="button" class="btn btn-ghost btn-sm" data-use="${x.id}">Pakai</button>`}
        ${x.id ? `<button type="button" class="icon-btn danger" data-remove="${x.id}" title="Hapus perusahaan">${icon("i-trash")}</button>` : `<span class="icon-gap"></span>`}
      </li>`;
    })
    .join("");
  const last = load("lastBackup", null);
  $("lastBackup").textContent = last
    ? `Terakhir diunduh ${new Date(last).toLocaleString("id-ID", { dateStyle: "medium", timeStyle: "short" })}.`
    : "Belum pernah diunduh dari browser ini.";
}

async function downloadBackup() {
  try {
    const settings = {};
    for (const k of Object.keys(localStorage)) {
      if (k.startsWith(STORAGE_PREFIX)) settings[k.slice(STORAGE_PREFIX.length)] = JSON.parse(localStorage.getItem(k));
    }
    const now = new Date();
    const data = { app: "konverter-faktur", version: 1, created_at: now.toISOString(), settings, history: await historyDb.raw() };
    const p2 = (n) => String(n).padStart(2, "0");
    const day = `${now.getFullYear()}-${p2(now.getMonth() + 1)}-${p2(now.getDate())}`;
    downloadText(`cadangan-konverter-faktur-${day}.json`, JSON.stringify(data), "application/json");
    store("lastBackup", now.toISOString());
    renderDataDialog();
  } catch (err) {
    console.error("Gagal membuat cadangan:", err);
    toast("Gagal membuat cadangan: " + err.message, "error");
  }
}

// Periksa seluruh isi file sebelum ada data yang diganti; melempar error jika cacat
function parseBackup(text) {
  let data;
  try {
    data = JSON.parse(text);
  } catch (_) {
    throw new Error("isi file rusak atau bukan file cadangan");
  }
  const plain = (x) => !!x && typeof x === "object" && !Array.isArray(x);
  if (!plain(data) || data.app !== "konverter-faktur" || !plain(data.settings) || !Array.isArray(data.history)) {
    throw new Error("bukan file cadangan dari aplikasi ini");
  }
  if (data.version !== 1) throw new Error("cadangan dibuat oleh versi aplikasi yang lebih baru; muat ulang halaman ini");
  const isText = (v) => typeof v === "string";
  const history = data.history.map((x) => {
    const ok =
      plain(x) && MODES.some((m) => m.category === x.category) && isText(x.filename) && isText(x.xml_content) &&
      !isNaN(Date.parse(x.created_at)) && PROFILE_ID.test(x.profile ?? "") &&
      (x.docs === undefined || (Array.isArray(x.docs) && x.docs.every((d) => Array.isArray(d) && d.length === 2 && d.every(isText))));
    if (!ok) throw new Error("ada riwayat yang tidak lengkap");
    const item = {
      profile: x.profile ?? "", category: x.category, filename: x.filename,
      xml_content: x.xml_content, created_at: x.created_at,
    };
    if (x.docs) item.docs = x.docs;
    return item;
  });
  return { settings: data.settings, history, created_at: data.created_at };
}

async function restoreBackup(file) {
  if (!file) return;
  try {
    const backup = parseBackup(await file.text());
    const names = cleanProfiles(backup.settings.profiles).map((x) => x.name).join(", ");
    const made = new Date(backup.created_at);
    const ok = await confirmDialog(
      "Pulihkan cadangan?",
      `Cadangan ${isNaN(made) ? "" : made.toLocaleString("id-ID", { dateStyle: "medium", timeStyle: "short" })} berisi ` +
        `${backup.history.length} file riwayat untuk: ${names}. SEMUA nomor akun, daftar supplier, dan riwayat ` +
        "yang ada di browser ini akan diganti dengan isi cadangan.",
      "Ganti dengan cadangan"
    );
    if (!ok) return;
    await historyDb.replaceAll(backup.history);
    Object.keys(localStorage).filter((k) => k.startsWith(STORAGE_PREFIX)).forEach((k) => localStorage.removeItem(k));
    for (const [k, v] of Object.entries(backup.settings)) localStorage.setItem(STORAGE_PREFIX + k, JSON.stringify(v));
    reloadWith("Cadangan berhasil dipulihkan.");
  } catch (err) {
    console.error("Gagal memulihkan cadangan:", err);
    toast("Cadangan tidak dapat dipulihkan: " + err.message, "error");
  } finally {
    $("restoreFile").value = "";
  }
}

function bindDataDialog() {
  $("dataButton").addEventListener("click", () => {
    renderDataDialog();
    $("dataDialog").showModal();
  });
  $("profileList").addEventListener("click", (e) => {
    const b = e.target.closest("[data-use], [data-remove]");
    if (!b) return;
    if (b.dataset.use !== undefined) useProfile(b.dataset.use);
    else removeProfile(b.dataset.remove);
  });
  $("profileList").addEventListener("change", (e) => {
    const id = e.target.dataset.rename;
    if (id === undefined) return;
    const name = e.target.value.trim();
    if (name) store("profiles", profiles().map((x) => (x.id === id ? { id, name } : x)));
    renderDataDialog();
  });
  $("profileForm").addEventListener("submit", (e) => {
    e.preventDefault();
    const name = $("profileName").value.trim();
    if (name) addProfile(name, $("profileCopy").checked);
  });
  $("backupButton").addEventListener("click", downloadBackup);
  $("restoreFile").addEventListener("change", () => restoreBackup($("restoreFile").files[0]));
}

// =================================================================
// EVENT
// =================================================================
function bindEvents() {
  el.accountFields.addEventListener("input", onAccountChange);
  el.supplierBlock.addEventListener("input", onSupplierInput);
  el.supplierBlock.addEventListener("click", onSupplierClick);
  el.supplierFile.addEventListener("change", () => importSuppliers(el.supplierFile.files[0]));
  el.accountFields.addEventListener("click", (e) => {
    const chip = e.target.closest("[data-fill]");
    if (!chip) return;
    $(`acc-${chip.dataset.fill}`).value = chip.dataset.value;
    onAccountChange();
  });

  el.fileInput.addEventListener("change", () => handleFile(el.fileInput.files[0]));
  el.sheetSelect.addEventListener("change", () => {
    state.sheetChoice = el.sheetSelect.value;
    loadSheets();
  });
  el.changeFile.addEventListener("click", () => {
    clearFile();
    el.fileInput.click();
  });
  ["dragenter", "dragover"].forEach((ev) =>
    el.dropzone.addEventListener(ev, (e) => {
      e.preventDefault();
      el.dropzone.classList.add("drag");
    })
  );
  ["dragleave", "drop"].forEach((ev) =>
    el.dropzone.addEventListener(ev, (e) => {
      e.preventDefault();
      el.dropzone.classList.remove("drag");
    })
  );
  el.dropzone.addEventListener("drop", (e) => handleFile(e.dataTransfer.files[0]));
  // Cegah browser membuka file jika dilepas di luar area
  window.addEventListener("dragover", (e) => e.preventDefault());
  window.addEventListener("drop", (e) => e.preventDefault());

  el.statusFilter.addEventListener("change", () => {
    const on = [...el.statusFilter.querySelectorAll("[data-status]:checked")].map((b) => b.dataset.status);
    store(`statuses.${state.mode.category}`, on);
    hideResult();
    processRows();
    updateAll();
  });
  el.skipDup.addEventListener("change", () => {
    state.skipDup = el.skipDup.checked;
    hideResult();
    refilterRows();
  });
  el.rowFilter.addEventListener("click", (e) => {
    const b = e.target.closest("[data-filter]");
    if (!b) return;
    state.filter = b.dataset.filter;
    renderFile();
  });
  el.rowSearch.addEventListener("input", () => {
    state.search = el.rowSearch.value;
    renderFile();
  });
  el.showAll.addEventListener("click", () => {
    state.showAll = true;
    renderFile();
  });
  el.previewBody.addEventListener("change", (e) => {
    const id = e.target.dataset.row;
    if (id === undefined) return;
    pickRows([id], e.target.checked);
    // Tabel disusun ulang: kembalikan fokus agar bisa lanjut dengan keyboard
    [...el.previewBody.querySelectorAll("[data-row]")].find((b) => b.dataset.row === id)?.focus({ preventScroll: true });
  });
  // Berlaku untuk semua baris hasil filter/pencarian, termasuk yang belum ditampilkan
  el.pickAll.addEventListener("change", () => {
    const rows = visibleRows(jvNumbers(periodGroups())).filter(({ r }) => r.selectable);
    pickRows(rows.map(({ r }) => rowId(r)), el.pickAll.checked);
  });
  el.recap.addEventListener("toggle", renderRecap);
  $("exportRecap").addEventListener("click", exportRecap);
  bindDataDialog();
  el.formatWarning.addEventListener("click", (e) => {
    const b = e.target.closest("[data-switch]");
    if (b) location.hash = b.dataset.switch;
  });

  el.convertButton.addEventListener("click", convert);
  el.clearHistory.addEventListener("click", deleteAllHistory);

  // Dialog akun retur: isian disalin ke kolom akun retur di langkah 3
  $("returForm").addEventListener("submit", (e) => {
    const value = $("returInput").value.trim();
    if (!value) {
      e.preventDefault();
      return;
    }
    $(`acc-${state.mode.returAccount.key}`).value = value;
    onAccountChange();
  });

  $("helpButton").addEventListener("click", () => $("helpDialog").showModal());
  document.querySelectorAll("dialog [data-close]").forEach((b) =>
    b.addEventListener("click", () => b.closest("dialog").close())
  );
  document.querySelectorAll("dialog").forEach((d) =>
    d.addEventListener("click", (e) => {
      if (e.target === d) d.close();
    })
  );

  window.addEventListener("hashchange", () => setMode(location.hash.slice(1)));
}

// =================================================================
// MULAI
// =================================================================
state.profile = profiles().some((x) => x.id === load("profile", "")) ? load("profile", "") : "";
renderProfile();
renderModes();
renderPeriod();
loadSuppliers();
bindEvents();
const initial = location.hash.slice(1) || load("lastMode", "keluaran");
state.mode = null;
if (location.hash.slice(1) !== initial) history.replaceState(null, "", "#" + initial);
setMode(initial);
if (!load("seenHelp", false)) {
  store("seenHelp", true);
  $("helpDialog").showModal();
}
try {
  const flash = sessionStorage.getItem(STORAGE_PREFIX + "flash");
  sessionStorage.removeItem(STORAGE_PREFIX + "flash");
  if (flash) toast(flash, "success");
} catch (_) {}
