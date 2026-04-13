require('dotenv').config();
const express = require('express');
const multer = require('multer');
const XLSX = require('xlsx');
const path = require('path');
const Razorpay = require('razorpay');

const app = express();
const upload = multer({ storage: multer.memoryStorage() });
const PORT = process.env.PORT || 3333;

// Razorpay instance
let razorpay;
try {
  razorpay = new Razorpay({
    key_id: process.env.RAZORPAY_KEY_ID,
    key_secret: process.env.RAZORPAY_KEY_SECRET,
  });
} catch (e) {
  console.warn('Razorpay SDK init skipped — credentials not set yet.');
}

app.use(express.static(path.join(__dirname, 'public')));
app.use(express.json());

// ---------- helpers ----------

function parseUploadedFile(buffer, originalname) {
  const ext = path.extname(originalname).toLowerCase();
  if (ext === '.csv') {
    const wb = XLSX.read(buffer, { type: 'buffer' });
    const ws = wb.Sheets[wb.SheetNames[0]];
    return XLSX.utils.sheet_to_json(ws, { defval: '' });
  }
  // xlsx / xls
  const wb = XLSX.read(buffer, { type: 'buffer' });
  const ws = wb.Sheets[wb.SheetNames[0]];
  return XLSX.utils.sheet_to_json(ws, { defval: '' });
}

// Flexible column matcher
function findCol(headers, aliases) {
  const norm = headers.map(h => h.toString().trim().toLowerCase());
  for (const a of aliases) {
    const idx = norm.indexOf(a.toLowerCase());
    if (idx !== -1) return headers[idx];
  }
  return null;
}

function getVal(row, headers, aliases) {
  const col = findCol(headers, aliases);
  return col ? (row[col] ?? '').toString().trim() : '';
}

const INPUT_COLS = {
  utr: ['transaction id / utr number', 'utr number', 'utr', 'transaction id', 'utr no', 'utr no.', 'transaction id/utr number'],
  state: ['state'],
  policeStation: ['policestation', 'police station', 'police station name'],
  ackNo: ['acknowledgement no', 'acknowledgement no.', 'acknowledgement number', 'ack no', 'ack no.'],
};

// ---------- Razorpay payment lookup ----------

async function fetchPaymentByUTR(utr) {
  if (!razorpay) throw new Error('Razorpay not configured');

  // Try fetching payments filtered by bank reference (UTR)
  // The Razorpay payments.all API doesn't directly support UTR filter,
  // so we use the underlying API call
  try {
    const resp = await razorpay.payments.all({
      'count': 10,
    });

    // If direct filter not supported, search manually
    // For internal Razorpay use, direct API call is better
    const found = resp.items?.find(p =>
      p.acquirer_data?.bank_transaction_id === utr ||
      p.acquirer_data?.rrn === utr
    );
    if (found) return found;
  } catch (e) {
    // Fallback to direct API
  }

  // Direct API call to search by UTR
  const https = require('https');
  return new Promise((resolve, reject) => {
    const auth = Buffer.from(`${process.env.RAZORPAY_KEY_ID}:${process.env.RAZORPAY_KEY_SECRET}`).toString('base64');
    const options = {
      hostname: 'api.razorpay.com',
      path: `/v1/payments?count=5`,
      method: 'GET',
      headers: {
        'Authorization': `Basic ${auth}`,
        'Content-Type': 'application/json',
      },
    };

    const req = https.request(options, (res) => {
      let data = '';
      res.on('data', chunk => data += chunk);
      res.on('end', () => {
        try {
          const parsed = JSON.parse(data);
          const match = parsed.items?.find(p =>
            p.acquirer_data?.bank_transaction_id === utr ||
            p.acquirer_data?.rrn === utr
          );
          resolve(match || null);
        } catch (e) {
          resolve(null);
        }
      });
    });
    req.on('error', () => resolve(null));
    req.end();
  });
}

async function fetchPaymentById(paymentId) {
  if (!razorpay) throw new Error('Razorpay not configured');
  try {
    return await razorpay.payments.fetch(paymentId);
  } catch (e) {
    return null;
  }
}

// Batch lookup: for each UTR, search payment
async function lookupPayments(utrs) {
  const results = {};
  const batchSize = 5;

  for (let i = 0; i < utrs.length; i += batchSize) {
    const batch = utrs.slice(i, i + batchSize);
    const promises = batch.map(async (utr) => {
      try {
        const payment = await fetchPaymentByUTR(utr);
        results[utr] = payment;
      } catch (e) {
        results[utr] = null;
      }
    });
    await Promise.all(promises);
  }
  return results;
}

function extractPaymentDetails(payment) {
  if (!payment) {
    return {
      payment_id: '',
      mid: '',
      payment_date: '',
      method: '',
      transaction_status: '',
      amount: '',
      user_email: '',
      ip_address: '',
      user_phone: '',
      merchant_website: '',
      merchant_name: '',
      merchant_email: '',
      merchant_contact: '',
      merchant_contact_name: '',
    };
  }

  return {
    payment_id: payment.id || '',
    mid: payment.merchant_id || '',
    payment_date: payment.created_at
      ? new Date(payment.created_at * 1000).toISOString().replace('T', ' ').slice(0, 19)
      : '',
    method: payment.method || '',
    transaction_status: payment.status || '',
    amount: payment.amount ? (payment.amount / 100).toFixed(2) : '',
    user_email: payment.email || '',
    ip_address: payment.ip || '',
    user_phone: payment.contact || '',
    merchant_website: payment.merchant_website || '',
    merchant_name: payment.merchant_name || payment.notes?.merchant_name || '',
    merchant_email: payment.merchant_email || '',
    merchant_contact: payment.merchant_contact || '',
    merchant_contact_name: payment.merchant_contact_name || '',
  };
}

// ---------- API routes ----------

// Check if Razorpay credentials are configured
app.get('/api/status', (req, res) => {
  res.json({
    configured: !!(process.env.RAZORPAY_KEY_ID && process.env.RAZORPAY_KEY_SECRET &&
      process.env.RAZORPAY_KEY_ID !== 'your_key_id_here'),
  });
});

// Update credentials at runtime
app.post('/api/configure', (req, res) => {
  const { key_id, key_secret } = req.body;
  if (!key_id || !key_secret) {
    return res.status(400).json({ error: 'key_id and key_secret required' });
  }
  process.env.RAZORPAY_KEY_ID = key_id;
  process.env.RAZORPAY_KEY_SECRET = key_secret;
  razorpay = new Razorpay({ key_id, key_secret });
  res.json({ ok: true });
});

// Upload and parse input file
app.post('/api/upload', upload.single('file'), (req, res) => {
  try {
    const data = parseUploadedFile(req.file.buffer, req.file.originalname);
    if (!data.length) return res.status(400).json({ error: 'No data found' });

    const headers = Object.keys(data[0]);
    const utrs = data.map(r => getVal(r, headers, INPUT_COLS.utr)).filter(Boolean);
    const uniqueUtrs = [...new Set(utrs)];

    res.json({
      rows: data.length,
      headers,
      utrs_total: utrs.length,
      utrs_unique: uniqueUtrs.length,
      utrs_empty: data.length - utrs.length,
      preview: data.slice(0, 50),
      data, // full data for processing
    });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// Process: lookup all UTRs and generate report
app.post('/api/process', async (req, res) => {
  try {
    const { data } = req.body;
    if (!data?.length) return res.status(400).json({ error: 'No data' });
    if (!razorpay) return res.status(400).json({ error: 'Razorpay not configured' });

    const headers = Object.keys(data[0]);
    const utrList = [...new Set(
      data.map(r => getVal(r, headers, INPUT_COLS.utr)).filter(Boolean)
    )];

    // Lookup payments
    const paymentMap = await lookupPayments(utrList);

    // Build report
    const report = data.map(row => {
      const utr = getVal(row, headers, INPUT_COLS.utr);
      const payment = utr ? paymentMap[utr] : null;
      const details = extractPaymentDetails(payment);

      return {
        'State': getVal(row, headers, INPUT_COLS.state),
        'Police Station Name': getVal(row, headers, INPUT_COLS.policeStation),
        'UTR': utr,
        'Acknowledgement No': getVal(row, headers, INPUT_COLS.ackNo),
        'MID': details.mid,
        'Payment Date': details.payment_date,
        'Method': details.method,
        'Payment ID': details.payment_id || (utr ? 'NOT FOUND' : 'NO UTR'),
        'Transaction Status': details.transaction_status,
        'Amount': details.amount,
        'User Email Address': details.user_email,
        'IP Address': details.ip_address,
        'User Phone': details.user_phone,
        'Merchant Website': details.merchant_website,
        'Merchant Name': details.merchant_name,
        'Merchant Email': details.merchant_email,
        'Merchant Contact': details.merchant_contact,
        'Merchant Contact Name': details.merchant_contact_name,
      };
    });

    const matched = report.filter(r => r['Payment ID'] && !['NOT FOUND', 'NO UTR'].includes(r['Payment ID'])).length;

    res.json({
      report,
      matched,
      unmatched: report.length - matched,
      total: report.length,
    });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// Download report as XLSX
app.post('/api/download', (req, res) => {
  try {
    const { report, format } = req.body;
    const ws = XLSX.utils.json_to_sheet(report);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Payment Report');

    // Auto-size columns
    if (report.length) {
      ws['!cols'] = Object.keys(report[0]).map(key => ({
        wch: Math.max(key.length, ...report.slice(0, 50).map(r => (r[key] || '').toString().length)) + 2
      }));
    }

    const buf = XLSX.write(wb, { type: 'buffer', bookType: format === 'csv' ? 'csv' : 'xlsx' });
    const ext = format === 'csv' ? 'csv' : 'xlsx';
    const mime = format === 'csv' ? 'text/csv' : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

    res.setHeader('Content-Type', mime);
    res.setHeader('Content-Disposition', `attachment; filename=payment_report.${ext}`);
    res.send(Buffer.from(buf));
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.listen(PORT, () => {
  console.log(`UTR Dashboard running at http://localhost:${PORT}`);
});
