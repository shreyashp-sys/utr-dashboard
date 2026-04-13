# UTR Payment Lookup Dashboard

Upload complaint data (CSV/XLSX), fetch payment details via Razorpay API using UTR numbers, and download an enriched report.

## Setup

```bash
npm install
cp .env.example .env
# Edit .env with your Razorpay API credentials
npm run dev
```

Open `http://localhost:3333` in your browser.

## How it works

1. **Configure** - Enter Razorpay API Key ID and Secret (via UI or `.env`)
2. **Upload** - Upload complaint CSV/XLSX with columns: S No., Acknowledgement No., State, Policestation, Transaction Id / UTR Number, etc.
3. **Fetch** - Dashboard queries Razorpay API for each UTR to get payment details
4. **Download** - Download combined report as CSV or XLSX

## Output Columns

| From Input File | From Razorpay API |
|---|---|
| State | MID |
| Police Station Name | Payment Date |
| UTR | Method |
| Acknowledgement No | Payment ID |
| | Transaction Status |
| | Amount |
| | User Email Address |
| | IP Address |
| | User Phone |
| | Merchant Website |
| | Merchant Name |
| | Merchant Email |
| | Merchant Contact |
| | Merchant Contact Name |
