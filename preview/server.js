/**
 * Local Preview Server for APV MC Online (Google Apps Script Web App)
 * Serves src/Index.html + src/Styles.html + src/Scripts.html with a lightweight
 * google.script.run polyfill backed by sample data matching APV MC online.xlsm.
 */
const http = require('http');
const fs = require('fs');
const path = require('path');

const PORT = process.env.PORT || 3456;
const SRC_DIR = path.join(__dirname, '..', 'src');

const state = {
  profile: {
    ptName: 'PT ALMARA PUTRA VALASINDO',
    ptAddress: 'SUPERMALL KARAWACI jl.105 Boulevard Diponegoro basment barat eCenter WB #60H samping J&T',
    ptPhone: '081220449696',
    kasir: 'Ajayx',
    counter: 'yayan',
    userLogin: 'yayan',
    thresholdRp: 179900000,
    printPaperSize: 'receipt',
    printMode: 'full',
    printOrientation: 'portrait',
    printCopies: 2,
    offsetX: 0,
    offsetY: 0,
    defaultPrinter: 'lx310',
    lx310Orientation: 'portrait', lx310Copies: 2, lx310OffsetX: 0, lx310OffsetY: 0,
    lx3210PaperSize: 'nota165', lx3210Mode: 'template', lx3210Orientation: 'landscape', lx3210Copies: 1, lx3210OffsetX: 0, lx3210OffsetY: 0
  },
  valasList: [
    { no: 1, code: 'USD', country: 'United States Dollar' },
    { no: 2, code: 'USD st', country: 'United States Dollar' },
    { no: 3, code: 'SGD', country: 'Singapore Dollar' },
    { no: 4, code: 'SGD Big', country: 'Singapore Dollar' },
    { no: 5, code: 'SAR', country: 'Saudi Arabia Riyal' },
    { no: 6, code: 'SAR 500', country: 'Saudi Arabia Riyal' },
    { no: 7, code: 'CNY', country: 'China Yuan Renminbi' },
    { no: 8, code: 'MYR', country: 'Malaysia Ringgit' },
    { no: 9, code: 'THB', country: 'Thailand Baht' },
    { no: 10, code: 'HKD', country: 'Hong Kong Dollar' },
    { no: 11, code: 'KRW', country: 'Korea (South) Won' },
    { no: 12, code: 'JPY', country: 'Japan Yen' },
    { no: 13, code: 'AUD', country: 'Australia Dollar' },
    { no: 14, code: 'PHP', country: 'Philippines Peso' },
    { no: 15, code: 'TWD', country: 'Taiwan New Dollar' },
    { no: 16, code: 'EUR', country: 'Euro Member Countries' },
    { no: 17, code: 'GBP', country: 'United Kingdom Pound' },
    { no: 18, code: 'CHF', country: 'Switzerland Franc' },
    { no: 19, code: 'BND', country: 'Brunei Darussalam Dollar' },
    { no: 20, code: 'AED', country: 'United Arab Emirates Dirham' },
    { no: 21, code: 'VND', country: 'Viet Nam Dong' },
    { no: 22, code: 'EGP', country: 'Egypt Pound Mesir' },
    { no: 23, code: 'TRY', country: 'Turkey Lira' },
    { no: 24, code: 'QAR', country: 'Qatar Riyal' },
    { no: 25, code: 'NZD', country: 'New Zealand Dollar' },
    { no: 26, code: 'INR', country: 'India Rupee' },
    { no: 27, code: 'RUB', country: 'Russia Ruble' },
    { no: 28, code: 'MOP', country: 'Macau Pataca' },
    { no: 29, code: 'AZN', country: 'Azerbaijan Manat' },
    { no: 30, code: 'CAD', country: 'Canada Dollar' },
    { no: 31, code: 'IQD', country: 'Iraq Dinar' }
  ],
  customers: [
    {
      no: 1, kn: '1', jenisNasabah: 'personal', noTlp: '081288901122', nama: 'BUDI SANTOSO',
      alamat: 'Lippo Karawaci Taman Diponegoro No.12 Tangerang', noKtp: '3671011205880001',
      idCif: 'AMR-101', jenisKelamin: 'laki-laki', wargaNegara: 'INDONESIA', pekerjaan: 'WIRASWASTA'
    },
    {
      no: 2, kn: '1', jenisNasabah: 'personal', noTlp: '081399887766', nama: 'SITI RAHMAWATI',
      alamat: 'Gading Serpong Cluster Catalina Blok B3/15', noKtp: '3603285206920004',
      idCif: 'AMR-102', jenisKelamin: 'Wanita', wargaNegara: 'INDONESIA', pekerjaan: 'KARYAWAN SWASTA'
    },
    {
      no: 3, kn: '2', jenisNasabah: 'corporate', noTlp: '02154211211', nama: 'PT NUSANTARA KUPVA JAYA',
      alamat: 'Ruko Paramount Center Blok A-09 Gading Serpong', noKtp: '23/155/KEP.GBI/JKT',
      idCif: 'P-14', jenisKelamin: '', wargaNegara: 'INDONESIA', pekerjaan: 'KUPVA'
    },
    {
      no: 4, kn: '1', jenisNasabah: 'personal', noTlp: '085817686873', nama: 'ANDI WIJAYA',
      alamat: 'Alam Sutera Sutera Narada V No.8 Tangerang', noKtp: '3671051908900003',
      idCif: 'AMR-104', jenisKelamin: 'laki-laki', wargaNegara: 'INDONESIA', pekerjaan: 'PENGUSAHA'
    }
  ],
  invoices: []
};

const todayIso = new Date().toISOString().slice(0, 10);
state.invoices = [
  {
    id: 'INV-75322612181033',
    invoice: '75322612181033',
    tanggal: todayIso,
    idCif: 'AMR-101',
    jenis: 'Jual',
    noTlp: '081288901122',
    nama: 'BUDI SANTOSO',
    wargaNegara: 'INDONESIA',
    alamat: 'Lippo Karawaci Taman Diponegoro No.12 Tangerang',
    jenisNasabah: 'personal',
    metode: 'Cash',
    transfer: 0,
    cash: 10254000,
    idCifPenerima: 'AMR-101',
    noTlpPenerima: '081288901122',
    namaPenerima: 'BUDI SANTOSO',
    kasir: 'Ajayx',
    counter: 'yayan',
    thresholdStatus: 'Aman',
    status: 'Aktif',
    items: [
      { id: 'TRX-01', itemKe: 1, valas: 'MYR', rate: 4510, qty: 1000, total: 4510000 },
      { id: 'TRX-02', itemKe: 2, valas: 'SGD', rate: 14360, qty: 400, total: 5744000 }
    ],
    totalRp: 10254000
  },
  {
    id: 'INV-75312612181002',
    invoice: '75312612181002',
    tanggal: todayIso,
    idCif: 'AMR-102',
    jenis: 'Beli',
    noTlp: '081399887766',
    nama: 'SITI RAHMAWATI',
    wargaNegara: 'INDONESIA',
    alamat: 'Gading Serpong Cluster Catalina Blok B3/15',
    jenisNasabah: 'personal',
    metode: 'Transfer Sebagian + Cash',
    transfer: 3000000,
    cash: 1058000,
    idCifPenerima: 'AMR-102',
    noTlpPenerima: '081399887766',
    namaPenerima: 'SITI RAHMAWATI',
    kasir: 'Ajayx',
    counter: 'yayan',
    thresholdStatus: 'Aman',
    status: 'Aktif',
    items: [
      { id: 'TRX-03', itemKe: 1, valas: 'USD', rate: 18330, qty: 100, total: 1833000 },
      { id: 'TRX-04', itemKe: 2, valas: 'MYR', rate: 4450, qty: 500, total: 2225000 }
    ],
    totalRp: 4058000
  },
  {
    id: 'INV-75302612180955',
    invoice: '75302612180955',
    tanggal: todayIso,
    idCif: 'P-14',
    jenis: 'Jual',
    noTlp: '02154211211',
    nama: 'PT NUSANTARA KUPVA JAYA',
    wargaNegara: 'INDONESIA',
    alamat: 'Ruko Paramount Center Blok A-09 Gading Serpong',
    jenisNasabah: 'corporate',
    metode: 'Transfer Full',
    transfer: 24450000,
    cash: 0,
    idCifPenerima: 'P-14',
    noTlpPenerima: '02154211211',
    namaPenerima: 'PT NUSANTARA KUPVA JAYA',
    kasir: 'Ajayx',
    counter: 'yayan',
    thresholdStatus: 'Aman',
    status: 'Aktif',
    items: [
      { id: 'TRX-05', itemKe: 1, valas: 'AUD', rate: 12225, qty: 2000, total: 24450000 }
    ],
    totalRp: 24450000
  },
  {
    id: 'INV-75292612171620',
    invoice: '75292612171620',
    tanggal: todayIso,
    idCif: 'AMR-104',
    jenis: 'Beli',
    noTlp: '085817686873',
    nama: 'ANDI WIJAYA',
    wargaNegara: 'INDONESIA',
    alamat: 'Alam Sutera Sutera Narada V No.8 Tangerang',
    jenisNasabah: 'personal',
    metode: 'Cash',
    transfer: 0,
    cash: 1994500,
    idCifPenerima: 'AMR-104',
    noTlpPenerima: '085817686873',
    namaPenerima: 'ANDI WIJAYA',
    kasir: 'Ajayx',
    counter: 'yayan',
    thresholdStatus: 'Aman',
    status: 'Aktif',
    items: [
      { id: 'TRX-06', itemKe: 1, valas: 'EUR', rate: 19945, qty: 100, total: 1994500 }
    ],
    totalRp: 1994500
  }
];

function nextInvoiceNumber() {
  const seq = 7533 + state.invoices.length;
  const now = new Date();
  const yy = String(now.getFullYear()).slice(-2);
  const mm = String(now.getMonth() + 1).padStart(2, '0');
  const dd = String(now.getDate()).padStart(2, '0');
  const hh = String(now.getHours()).padStart(2, '0');
  const mi = String(now.getMinutes()).padStart(2, '0');
  return String(seq).padStart(4, '0') + yy + mm + dd + hh + mi;
}

const handlers = {
  getBootstrapData() {
    let todayBeli = 0, todayJual = 0, todayInvoices = 0;
    state.invoices.forEach((inv) => {
      if (inv.status === 'Batal') return;
      if (inv.tanggal === todayIso) {
        todayInvoices++;
        if (inv.jenis === 'Beli') todayBeli += inv.totalRp;
        else if (inv.jenis === 'Jual') todayJual += inv.totalRp;
      }
    });
    return {
      profile: state.profile,
      valasList: state.valasList,
      activeSheetName: 'jual-beli',
      today: todayIso,
      nextInvoice: nextInvoiceNumber(),
      stats: { todayBeli, todayJual, todayInvoices, totalInvoicesLoaded: state.invoices.length },
      invoices: state.invoices
    };
  },
  searchCustomers(query) {
    const q = String(query || '').toLowerCase();
    if (!q) return state.customers;
    return state.customers.filter((c) =>
      c.nama.toLowerCase().includes(q) ||
      c.noTlp.toLowerCase().includes(q) ||
      c.idCif.toLowerCase().includes(q) ||
      (c.noKtp || '').toLowerCase().includes(q)
    );
  },
  getCustomerMonthlyTotal(idCif, refDate) {
    const cif = String(idCif || '').toUpperCase();
    const ym = String(refDate || todayIso).slice(0, 7);
    const total = state.invoices.reduce((acc, inv) => {
      if (inv.status !== 'Batal' && String(inv.idCif).toUpperCase() === cif && String(inv.tanggal).startsWith(ym)) {
        return acc + inv.totalRp;
      }
      return acc;
    }, 0);
    return { monthlyTotalRp: total };
  },
  saveCustomer(cust) {
    const nextNo = state.customers.length + 101;
    const isCorp = cust.jenisNasabah === 'corporate';
    const cif = cust.idCif || ((isCorp ? 'P-' : 'AMR-') + nextNo);
    const obj = {
      no: nextNo,
      kn: isCorp ? '2' : '1',
      jenisNasabah: isCorp ? 'corporate' : 'personal',
      noTlp: cust.noTlp,
      nama: String(cust.nama || '').toUpperCase(),
      alamat: cust.alamat || '',
      noKtp: cust.noKtp || '',
      idCif: cif,
      jenisKelamin: cust.jenisKelamin || 'laki-laki',
      wargaNegara: String(cust.wargaNegara || 'INDONESIA').toUpperCase(),
      pekerjaan: String(cust.pekerjaan || '').toUpperCase()
    };
    state.customers.push(obj);
    return { ok: true, customer: obj };
  },
  getTransactions() {
    return { invoices: state.invoices, totalMatched: state.invoices.length, sheetName: 'jual-beli' };
  },
  saveTransaction(payload) {
    const invNo = payload.invoice || nextInvoiceNumber();
    let totalRp = 0;
    const items = payload.items.map((it, i) => {
      const tot = Math.round(Number(it.rate) * Number(it.qty));
      totalRp += tot;
      return { id: 'TRX-' + Date.now() + '-' + (i + 1), itemKe: i + 1, valas: it.valas, rate: Number(it.rate), qty: Number(it.qty), total: tot };
    });
    const metode = payload.metode || 'Cash';
    let transfer = 0, cash = totalRp;
    if (metode === 'Transfer Full') { transfer = totalRp; cash = 0; }
    else if (metode === 'Transfer Sebagian + Cash') {
      transfer = Math.min(totalRp, Math.max(0, Number(payload.transfer) || 0));
      cash = Math.max(0, totalRp - transfer);
    }
    const prior = payload.idCif ? handlers.getCustomerMonthlyTotal(payload.idCif, payload.tanggal).monthlyTotalRp : 0;
    const thresholdStatus = (prior + totalRp) > state.profile.thresholdRp ? 'Melebihi Threshold' : 'Aman';

    const inv = {
      id: 'INV-' + invNo,
      invoice: invNo,
      tanggal: payload.tanggal || todayIso,
      idCif: payload.idCif || '',
      jenis: payload.jenis || 'Beli',
      noTlp: payload.noTlp || '',
      nama: payload.nama || '',
      wargaNegara: payload.wargaNegara || 'INDONESIA',
      alamat: payload.alamat || '',
      jenisNasabah: payload.jenisNasabah || 'personal',
      metode,
      transfer,
      cash,
      idCifPenerima: payload.idCifPenerima || payload.idCif || '',
      noTlpPenerima: payload.noTlpPenerima || payload.noTlp || '',
      namaPenerima: payload.namaPenerima || payload.nama || '',
      kasir: payload.kasir || state.profile.kasir,
      counter: payload.counter || state.profile.counter,
      thresholdStatus,
      status: 'Aktif',
      items,
      totalRp
    };
    state.invoices.unshift(inv);
    return { ok: true, invoice: inv, nextInvoice: nextInvoiceNumber() };
  },
  voidInvoice(invNo) {
    const inv = state.invoices.find((i) => i.invoice === invNo);
    if (!inv) throw new Error('Invoice tidak ditemukan.');
    inv.status = 'Batal';
    return { ok: true, mode: 'void', invoice: invNo };
  },
  saveSettings(newProfile) {
    state.profile = Object.assign(state.profile, newProfile);
    return { ok: true, profile: state.profile };
  },
  setupSheets() {
    return { ok: true, jualBeliSheet: 'jual-beli', customerSheet: 'data_custumer' };
  }
};

function renderHtml() {
  let html = fs.readFileSync(path.join(SRC_DIR, 'Index.html'), 'utf8');
  const styles = fs.readFileSync(path.join(SRC_DIR, 'Styles.html'), 'utf8');
  const scripts = fs.readFileSync(path.join(SRC_DIR, 'Scripts.html'), 'utf8');

  const gasPolyfill = `<script>
    window.google = {
      script: {
        run: (function () {
          function makeRunner(okFn, errFn) {
            return new Proxy({}, {
              get(_, method) {
                if (method === 'withSuccessHandler') return (fn) => makeRunner(fn, errFn);
                if (method === 'withFailureHandler') return (fn) => makeRunner(okFn, fn);
                return (...args) => {
                  fetch('/api/' + String(method), {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({ args })
                  })
                  .then(async (r) => {
                    const data = await r.json();
                    if (!r.ok) throw new Error(data.error || 'Server error');
                    if (okFn) okFn(data.result);
                  })
                  .catch((e) => { if (errFn) errFn(e); });
                };
              }
            });
          }
          return makeRunner(null, null);
        })()
      }
    };
  </script>`;

  html = html.replace("<?!= include('Styles'); ?>", styles);
  html = html.replace("<?!= include('Scripts'); ?>", gasPolyfill + '\n' + scripts);
  return html;
}

const server = http.createServer((req, res) => {
  if (req.method === 'GET' && (req.url === '/' || req.url === '/index.html')) {
    res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
    res.end(renderHtml());
    return;
  }

  if (req.method === 'POST' && req.url.startsWith('/api/')) {
    const fnName = req.url.slice(5);
    let body = '';
    req.on('data', (chunk) => { body += chunk; });
    req.on('end', () => {
      try {
        const parsed = body ? JSON.parse(body) : { args: [] };
        if (!handlers[fnName]) {
          res.writeHead(404, { 'Content-Type': 'application/json' });
          res.end(JSON.stringify({ error: 'Unknown method: ' + fnName }));
          return;
        }
        const result = handlers[fnName].apply(null, parsed.args || []);
        res.writeHead(200, { 'Content-Type': 'application/json' });
        res.end(JSON.stringify({ result }));
      } catch (err) {
        res.writeHead(500, { 'Content-Type': 'application/json' });
        res.end(JSON.stringify({ error: err.message }));
      }
    });
    return;
  }

  res.writeHead(404);
  res.end('Not Found');
});

server.listen(PORT, '127.0.0.1', () => {
  console.log('APV MC Online Preview listening at http://127.0.0.1:' + PORT);
});
