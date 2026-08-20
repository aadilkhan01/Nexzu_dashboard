import React, { useState, useEffect, useMemo, useRef } from "react";
import * as XLSX from "xlsx";
import {
  LineChart, Line, AreaChart, Area, BarChart, Bar, PieChart, Pie, Cell,
  XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer,
  RadialBarChart, RadialBar, ComposedChart, PolarAngleAxis,
} from "recharts";
import {
  LayoutDashboard, UserPlus, ShieldCheck, Wallet, Bike, RotateCcw, BarChart3,
  Scale, Bell, Search, MapPin, BatteryCharging, AlertTriangle, TrendingUp,
  TrendingDown, CheckCircle2, Clock, Users, Banknote, Filter, Download,
  ChevronDown, Zap, PhoneCall, MessageCircle, Navigation, Gauge, X, Check,
  ArrowUpRight, ArrowDownRight, Radio, FileWarning, Wrench, Command,
  ArrowUpDown, ChevronRight, Sparkles, Activity, FileText, FileSpreadsheet,
  Target, ShieldAlert, CircleDot, BookOpen, Bot, Send, Trash2, Fingerprint,
  PackageSearch,
} from "lucide-react";

/* ============================= THEME ============================= */
const C = {
  bg: "#070C0A",
  bgElev: "#0A1210",
  panelSolid: "#101C18",
  border: "rgba(255,255,255,0.08)",
  borderStrong: "rgba(255,255,255,0.14)",
  text: "#F1F7F3",
  textDim: "#9AACA4",
  textFaint: "#5C716A",
  lime: "#C6FF4D",
  limeDeep: "#8FCB2B",
  limeSoft: "rgba(198,255,77,0.14)",
  teal: "#3FE0C5",
  tealSoft: "rgba(63,224,197,0.14)",
  amber: "#FFB648",
  amberSoft: "rgba(255,182,72,0.14)",
  red: "#FF6B6B",
  redSoft: "rgba(255,107,107,0.14)",
  blue: "#5FB8FF",
  blueSoft: "rgba(95,184,255,0.14)",
  violet: "#B49CFF",
  violetSoft: "rgba(180,156,255,0.14)",
};
const FD = "'Space Grotesk','Inter',sans-serif";
const FB = "'Inter',sans-serif";
const FM = "'JetBrains Mono',monospace";

const glass = {
  background: "linear-gradient(155deg, rgba(255,255,255,0.06), rgba(255,255,255,0.015))",
  backdropFilter: "blur(22px) saturate(160%)",
  WebkitBackdropFilter: "blur(22px) saturate(160%)",
  border: `1px solid ${C.border}`,
  boxShadow: "inset 0 1px 0 rgba(255,255,255,0.05), 0 10px 34px rgba(0,0,0,0.4)",
};
const glassHover = { border: `1px solid ${C.borderStrong}`, boxShadow: "inset 0 1px 0 rgba(255,255,255,0.08), 0 14px 44px rgba(0,0,0,0.5), 0 0 0 1px rgba(198,255,77,0.08)" };

/* ============================= CORE DATA ============================= */
const CITIES = ["Mumbai", "Chennai", "Kolkata"];
const MONTHS = ["Mar", "Apr", "May", "Jun", "Jul", "Aug"];

const RAW = {
  leads: { Mumbai: [120, 128, 135, 142, 150, 158], Chennai: [58, 62, 65, 70, 74, 79], Kolkata: [28, 30, 33, 36, 40, 44] },
  onboarded: { Mumbai: [78, 82, 88, 92, 98, 104], Chennai: [38, 40, 43, 46, 50, 54], Kolkata: [18, 19, 21, 23, 26, 29] },
  revenue: { Mumbai: [32, 34, 35, 37, 39, 41], Chennai: [14, 15, 16, 17, 18, 19], Kolkata: [7, 7.5, 8, 8.5, 9, 9.5] },
  overdue: { Mumbai: [3.2, 3.0, 3.4, 3.1, 3.3, 3.0], Chennai: [1.5, 1.4, 1.6, 1.5, 1.4, 1.3], Kolkata: [0.8, 0.7, 0.9, 0.8, 0.7, 0.6] },
  utilization: { Mumbai: [70, 72, 74, 75, 77, 79], Chennai: [65, 67, 69, 70, 72, 74], Kolkata: [60, 62, 64, 66, 68, 70] },
};

const FLEET_SNAPSHOT = {
  Mumbai: { total: 620, active: 490, idle: 62, maintenance: 48, immobilized: 20 },
  Chennai: { total: 340, active: 252, idle: 40, maintenance: 32, immobilized: 16 },
  Kolkata: { total: 180, active: 126, idle: 24, maintenance: 20, immobilized: 10 },
};

const LEAD_FUNNEL = { Mumbai: [158, 150, 130, 112, 104], Chennai: [79, 75, 64, 58, 54], Kolkata: [44, 41, 35, 31, 29] };
const FUNNEL_STAGES = ["New lead", "Contacted", "KYC submitted", "Qualified", "Deployed"];

const PAYMENT_SPLIT = [{ name: "UPI", value: 62, color: C.lime }, { name: "QR", value: 24, color: C.teal }, { name: "Cash", value: 14, color: C.amber }];
const OVERDUE_AGING = [{ bucket: "0-15d", amount: 2.8 }, { bucket: "16-30d", amount: 1.6 }, { bucket: "31-60d", amount: 1.1 }, { bucket: "60d+", amount: 0.9 }];
const KYC_STATUS = [{ name: "Verified", value: 812, color: C.lime }, { name: "Pending", value: 96, color: C.amber }, { name: "Rejected", value: 34, color: C.red }, { name: "Expired", value: 12, color: C.textFaint }];
const RETURN_REASONS = [{ name: "End of contract", value: 142, color: C.teal }, { name: "Default / recovery", value: 58, color: C.red }, { name: "Rider request", value: 36, color: C.blue }, { name: "Damage / quality", value: 14, color: C.amber }];
const RETURN_TAT = [{ bucket: "< 24h", pct: 38 }, { bucket: "24-48h", pct: 44 }, { bucket: "48-72h", pct: 13 }, { bucket: "> 72h", pct: 5 }];

const ALERTS_SEED = [
  { id: 1, sev: "high", cat: "KYC exception", city: "Mumbai", text: "Aadhaar mismatch flagged for rider #MUM-2291 — manual review needed", time: "8 min ago", detail: "OCR confidence 61% on Aadhaar name field. Rider: Rohit Sharma. Submitted docs: Aadhaar, PAN, bank passbook, photo. AI recommendation: request re-upload of Aadhaar front image." },
  { id: 2, sev: "high", cat: "Overdue", city: "Chennai", text: "Rider #CHN-1187 crossed ₹1,500 due — eligible for immobilization per policy", time: "22 min ago", detail: "Outstanding: ₹1,840 across 3 missed weekly cycles. 2 WhatsApp reminders and 1 call attempted, no response in 6 days. AI recommendation: schedule field recovery visit." },
  { id: 3, sev: "med", cat: "Fleet fault", city: "Mumbai", text: "Predictive maintenance model flags brake-wear anomaly on cycle #MUM-0456", time: "41 min ago", detail: "Vibration signature + brake-lever travel deviates 2.3σ from fleet baseline over last 40km. AI recommendation: route to depot before next assignment." },
  { id: 4, sev: "med", cat: "Geofence", city: "Kolkata", text: "Cycle #KOL-0098 moved outside operational zone for 32 minutes", time: "1 hr ago", detail: "Last GPS ping 6.4km outside Kolkata service polygon. Rider not responding to automated WhatsApp check-in. AI recommendation: voice call + geofence re-confirmation." },
  { id: 5, sev: "low", cat: "No-show", city: "Chennai", text: "Pickup for surrender request #CHN-SR-014 missed — reschedule needed", time: "2 hr ago", detail: "Field agent arrived, rider unreachable. Second attempt auto-scheduled for tomorrow 10 AM based on rider's historical active hours." },
  { id: 6, sev: "high", cat: "High-value lead", city: "Mumbai", text: "Enterprise fleet lead (25 units) qualified — awaiting approval to fast-track", time: "3 hr ago", detail: "Lead: Swiftcart Logistics Pvt Ltd. Rule + ML conversion score: 92/100. Requested 25-unit deployment across 2 hubs. AI recommendation: fast-track onboarding, assign dedicated account rep." },
];

const AGENT_EVENTS = [
  { agent: "Lead Qualification", icon: UserPlus, color: C.teal, text: "Scored 6 new leads from WhatsApp inbound — 4 qualified" },
  { agent: "Onboarding & KYC", icon: ShieldCheck, color: C.lime, text: "Auto-verified Aadhaar + PAN for rider #MUM-2305 via OCR" },
  { agent: "Payment Collection", icon: Wallet, color: C.blue, text: "Sent reminder ladder step 2 to 14 overdue riders" },
  { agent: "Fleet Monitoring", icon: Bike, color: C.violet, text: "Flagged battery degradation on cycle #CHN-0221" },
  { agent: "Surrender Cycle", icon: RotateCcw, color: C.amber, text: "Scheduled pickup for surrender request #KOL-SR-009" },
  { agent: "Business Insight", icon: BarChart3, color: C.text, text: "Generated weekly KPI digest for leadership" },
];

/* ============================= ENTITY DATA ============================= */
const DOC_LIST = ["Aadhaar card", "PAN card", "Bank passbook", "Passport photo", "Address proof"];
const RIDERS = [
  { id: "MUM-2291", name: "Rohit Sharma", city: "Mumbai", status: "KYC pending", joined: "12 Jul 2026", dues: 0, score: 74, kycStatus: "Pending", bikeId: "—",
    kycDocs: [{ d: "Aadhaar card", s: "Unclear" }, { d: "PAN card", s: "Verified" }, { d: "Bank passbook", s: "Verified" }, { d: "Passport photo", s: "Verified" }, { d: "Address proof", s: "Missing" }],
    kycNote: "Aadhaar front image is blurred — OCR name-field confidence only 61%. Address proof hasn't been uploaded yet. Rider was messaged on WhatsApp to re-upload both.",
    payHistory: [], aiNote: "Request re-upload of Aadhaar front image and address proof before qualifying for deployment." },
  { id: "CHN-1187", name: "Karthik Raja", city: "Chennai", status: "Overdue", joined: "03 Apr 2026", dues: 1840, score: 41, kycStatus: "Verified", bikeId: "CHN-BK-1187",
    kycDocs: DOC_LIST.map((d) => ({ d, s: "Verified" })), kycNote: "All documents verified on 03 Apr 2026 — no outstanding KYC issues.",
    payHistory: [{ date: "04 Aug 2026", amt: 0, note: "Payment missed" }, { date: "28 Jul 2026", amt: 0, note: "Payment missed" }, { date: "21 Jul 2026", amt: 620, note: "Paid via UPI" }],
    aiNote: "Outstanding ₹1,840 across 3 missed weekly cycles. 2 WhatsApp reminders + 1 call attempted, no response in 6 days — recommend field recovery visit." },
  { id: "MUM-0456", name: "Vikram Patil", city: "Mumbai", status: "Active", joined: "22 Feb 2026", dues: 0, score: 88, kycStatus: "Verified", bikeId: "MUM-BK-0456",
    kycDocs: DOC_LIST.map((d) => ({ d, s: "Verified" })), kycNote: "All documents verified on 22 Feb 2026 — no outstanding KYC issues.",
    payHistory: [{ date: "11 Aug 2026", amt: 620, note: "Paid via UPI" }, { date: "04 Aug 2026", amt: 620, note: "Paid via UPI" }], aiNote: "No action needed — consistent on-time payer." },
  { id: "KOL-0098", name: "Suman Das", city: "Kolkata", status: "Active", joined: "15 May 2026", dues: 0, score: 81, kycStatus: "Verified", bikeId: "KOL-BK-0098",
    kycDocs: DOC_LIST.map((d) => ({ d, s: "Verified" })), kycNote: "All documents verified on 15 May 2026 — no outstanding KYC issues.",
    payHistory: [{ date: "10 Aug 2026", amt: 580, note: "Paid via QR" }], aiNote: "No action needed." },
  { id: "CHN-SR-014", name: "Arun Kumar", city: "Chennai", status: "Surrendering", joined: "01 Jan 2026", dues: 220, score: 55, kycStatus: "Verified", bikeId: "CHN-BK-0771",
    kycDocs: DOC_LIST.map((d) => ({ d, s: "Verified" })), kycNote: "All documents verified — KYC not related to current surrender request.",
    payHistory: [{ date: "05 Aug 2026", amt: 0, note: "Payment missed" }], aiNote: "Rider requested surrender; pickup scheduled. Final dues of ₹220 to be settled at inspection." },
  { id: "MUM-3312", name: "Sagar Naik", city: "Mumbai", status: "Active", joined: "30 Jun 2026", dues: 0, score: 92, kycStatus: "Verified", bikeId: "MUM-BK-3312",
    kycDocs: DOC_LIST.map((d) => ({ d, s: "Verified" })), kycNote: "All documents verified on 30 Jun 2026 — no outstanding KYC issues.",
    payHistory: [{ date: "12 Aug 2026", amt: 620, note: "Paid via UPI" }], aiNote: "Top-scoring rider this month — no action needed." },
  { id: "CHN-1290", name: "Deepak R", city: "Chennai", status: "Overdue", joined: "10 Mar 2026", dues: 960, score: 48, kycStatus: "Rejected", bikeId: "CHN-BK-1290",
    kycDocs: [{ d: "Aadhaar card", s: "Verified" }, { d: "PAN card", s: "Rejected" }, { d: "Bank passbook", s: "Verified" }, { d: "Passport photo", s: "Verified" }, { d: "Address proof", s: "Verified" }],
    kycNote: "PAN card name spelling doesn't match Aadhaar — resubmission requested twice via WhatsApp with no response.",
    payHistory: [{ date: "06 Aug 2026", amt: 0, note: "Payment missed" }, { date: "30 Jul 2026", amt: 0, note: "Payment missed" }],
    aiNote: "PAN mismatch blocks full verification; overdue dues compound the risk — recommend combined KYC + recovery visit." },
  { id: "KOL-0155", name: "Anwesha Roy", city: "Kolkata", status: "Active", joined: "08 Jun 2026", dues: 0, score: 86, kycStatus: "Verified", bikeId: "KOL-BK-0155",
    kycDocs: DOC_LIST.map((d) => ({ d, s: "Verified" })), kycNote: "All documents verified on 08 Jun 2026 — no outstanding KYC issues.",
    payHistory: [{ date: "09 Aug 2026", amt: 580, note: "Paid via QR" }], aiNote: "No action needed." },
  { id: "MUM-2977", name: "Imran Shaikh", city: "Mumbai", status: "KYC pending", joined: "01 Aug 2026", dues: 0, score: 63, kycStatus: "Pending", bikeId: "—",
    kycDocs: [{ d: "Aadhaar card", s: "Verified" }, { d: "PAN card", s: "Verified" }, { d: "Bank passbook", s: "Missing" }, { d: "Passport photo", s: "Missing" }, { d: "Address proof", s: "Verified" }],
    kycNote: "Bank passbook and passport photo not yet submitted. Reminder sent via WhatsApp 2 days ago, no response yet.",
    payHistory: [], aiNote: "Send second reminder; escalate to field agent if no response within 48h." },
  { id: "CHN-0871", name: "Bala Murugan", city: "Chennai", status: "Active", joined: "19 May 2026", dues: 0, score: 90, kycStatus: "Verified", bikeId: "CHN-BK-0871",
    kycDocs: DOC_LIST.map((d) => ({ d, s: "Verified" })), kycNote: "All documents verified on 19 May 2026 — no outstanding KYC issues.",
    payHistory: [{ date: "11 Aug 2026", amt: 620, note: "Paid via UPI" }], aiNote: "No action needed." },
  { id: "KOL-0203", name: "Priya Sen", city: "Kolkata", status: "Active", joined: "27 Jul 2026", dues: 0, score: 79, kycStatus: "Expired", bikeId: "KOL-BK-0203",
    kycDocs: [{ d: "Aadhaar card", s: "Verified" }, { d: "PAN card", s: "Verified" }, { d: "Bank passbook", s: "Verified" }, { d: "Passport photo", s: "Verified" }, { d: "Address proof", s: "Expired" }],
    kycNote: "Address proof (utility bill) is older than 90 days and has expired per policy — re-verification requested.",
    payHistory: [{ date: "08 Aug 2026", amt: 580, note: "Paid via QR" }], aiNote: "Request a fresh utility bill or bank statement dated within 90 days." },
  { id: "MUM-3105", name: "Farhan Ali", city: "Mumbai", status: "Overdue", joined: "14 Feb 2026", dues: 1420, score: 37, kycStatus: "Verified", bikeId: "MUM-BK-3105",
    kycDocs: DOC_LIST.map((d) => ({ d, s: "Verified" })), kycNote: "All documents verified on 14 Feb 2026 — KYC not the issue on this account.",
    payHistory: [{ date: "05 Aug 2026", amt: 0, note: "Payment missed" }, { date: "29 Jul 2026", amt: 0, note: "Payment missed" }],
    aiNote: "Dues exceed ₹1,500 immobilization threshold — bike MUM-BK-3105 immobilized pending settlement." },
  { id: "CHN-1355", name: "Manoj Iyer", city: "Chennai", status: "Active", joined: "05 Jul 2026", dues: 0, score: 84, kycStatus: "Verified", bikeId: "CHN-BK-1355",
    kycDocs: DOC_LIST.map((d) => ({ d, s: "Verified" })), kycNote: "All documents verified on 05 Jul 2026 — no outstanding KYC issues.",
    payHistory: [{ date: "10 Aug 2026", amt: 620, note: "Paid via UPI" }], aiNote: "No action needed." },
  { id: "KOL-0088", name: "Rina Ghosh", city: "Kolkata", status: "KYC pending", joined: "09 Aug 2026", dues: 0, score: 58, kycStatus: "Pending", bikeId: "—",
    kycDocs: [{ d: "Aadhaar card", s: "Verified" }, { d: "PAN card", s: "Missing" }, { d: "Bank passbook", s: "Missing" }, { d: "Passport photo", s: "Verified" }, { d: "Address proof", s: "Missing" }],
    kycNote: "Onboarded via field agent; only Aadhaar and photo captured so far. PAN, bank details and address proof pending digital follow-up.",
    payHistory: [], aiNote: "Trigger digital KYC follow-up flow — rider has low document completion 2 days after signup." },
];

const BIKES = [
  { id: "MUM-BK-0456", model: "Sparkride E-Cargo X2", city: "Mumbai", status: "Active", rider: "Vikram Patil", battery: 91, lastService: "22 Jul 2026",
    alertNote: null, serviceLog: [{ date: "22 Jul 2026", note: "Routine service — brake pads, chain lube" }, { date: "02 Jun 2026", note: "Battery health check — 91% capacity" }] },
  { id: "MUM-BK-3312", model: "Sparkride E-Cargo X2", city: "Mumbai", status: "Active", rider: "Sagar Naik", battery: 84, lastService: "18 Jul 2026",
    alertNote: null, serviceLog: [{ date: "18 Jul 2026", note: "Routine service — tyre pressure, brake check" }] },
  { id: "MUM-BK-3105", model: "Sparkride E-Cargo X1", city: "Mumbai", status: "Immobilized", rider: "Farhan Ali", battery: 45, lastService: "02 Jun 2026",
    alertNote: "Immobilized 14 Aug 2026 — rider dues of ₹1,420 nearing the ₹1,500 policy threshold. Remote lock engaged pending payment.",
    serviceLog: [{ date: "02 Jun 2026", note: "Brake pad replacement" }] },
  { id: "MUM-BK-2110", model: "Sparkride E-Cargo X2", city: "Mumbai", status: "Maintenance", rider: "Unassigned", battery: 12, lastService: "05 Aug 2026",
    alertNote: "Predictive maintenance model flagged a brake-wear anomaly — vibration signature deviates 2.3σ from fleet baseline over the last 40km.",
    serviceLog: [{ date: "05 Aug 2026", note: "Pulled from service for brake inspection" }] },
  { id: "MUM-BK-0987", model: "Sparkride E-Cargo X1", city: "Mumbai", status: "Idle", rider: "Unassigned", battery: 76, lastService: "29 Jul 2026",
    alertNote: null, serviceLog: [{ date: "29 Jul 2026", note: "Routine service — full inspection passed" }] },
  { id: "CHN-BK-1187", model: "Sparkride E-Cargo X1", city: "Chennai", status: "Active", rider: "Karthik Raja", battery: 68, lastService: "14 Jul 2026",
    alertNote: null, serviceLog: [{ date: "14 Jul 2026", note: "Routine service — chain, brakes" }] },
  { id: "CHN-BK-0871", model: "Sparkride E-Cargo X2", city: "Chennai", status: "Active", rider: "Bala Murugan", battery: 95, lastService: "20 Jul 2026",
    alertNote: null, serviceLog: [{ date: "20 Jul 2026", note: "Routine service — full inspection passed" }] },
  { id: "CHN-BK-1290", model: "Sparkride E-Cargo X1", city: "Chennai", status: "Idle", rider: "Deepak R", battery: 58, lastService: "11 Jul 2026",
    alertNote: "Rider account flagged for KYC rejection and overdue payment — bike kept idle pending resolution.",
    serviceLog: [{ date: "11 Jul 2026", note: "Routine service" }] },
  { id: "CHN-BK-0771", model: "Sparkride E-Cargo X2", city: "Chennai", status: "Maintenance", rider: "Arun Kumar", battery: 33, lastService: "01 Aug 2026",
    alertNote: "Pulled in ahead of scheduled surrender pickup for pre-inspection.", serviceLog: [{ date: "01 Aug 2026", note: "Pre-surrender inspection started" }] },
  { id: "CHN-BK-1355", model: "Sparkride E-Cargo X1", city: "Chennai", status: "Active", rider: "Manoj Iyer", battery: 88, lastService: "23 Jul 2026",
    alertNote: null, serviceLog: [{ date: "23 Jul 2026", note: "Routine service — full inspection passed" }] },
  { id: "KOL-BK-0098", model: "Sparkride E-Cargo X1", city: "Kolkata", status: "Active", rider: "Suman Das", battery: 79, lastService: "16 Jul 2026",
    alertNote: "Geofence breach logged 1 hr ago — cycle moved 6.4km outside the Kolkata service polygon for 32 minutes.",
    serviceLog: [{ date: "16 Jul 2026", note: "Routine service" }] },
  { id: "KOL-BK-0155", model: "Sparkride E-Cargo X2", city: "Kolkata", status: "Active", rider: "Anwesha Roy", battery: 82, lastService: "19 Jul 2026",
    alertNote: null, serviceLog: [{ date: "19 Jul 2026", note: "Routine service — full inspection passed" }] },
  { id: "KOL-BK-0203", model: "Sparkride E-Cargo X1", city: "Kolkata", status: "Immobilized", rider: "Priya Sen", battery: 21, lastService: "30 Jun 2026",
    alertNote: "Surrender request SR-2195 in progress — inspection found frame damage; bike immobilized until inventory update.",
    serviceLog: [{ date: "30 Jun 2026", note: "Damage inspection — frame scratch noted" }] },
  { id: "KOL-BK-0340", model: "Sparkride E-Cargo X2", city: "Kolkata", status: "Idle", rider: "Unassigned", battery: 64, lastService: "27 Jul 2026",
    alertNote: null, serviceLog: [{ date: "27 Jul 2026", note: "Routine service — full inspection passed" }] },
];

const LEADS_LIST = [
  { id: "LD-4471", name: "Swiftcart Logistics Pvt Ltd", city: "Mumbai", stage: "Qualified", source: "Delivery-platform partner", lastContact: "3 hr ago", phone: "+91 98200 xxxxx", email: "ops@swiftcart.example", aiScore: 92,
    engagement: [{ date: "3 hr ago", ch: "Call", note: "Discussed 25-unit deployment across 2 hubs" }, { date: "1 day ago", ch: "Email", note: "Sent partnership proposal and pricing" }],
    nextAction: "Fast-track onboarding, assign dedicated account rep." },
  { id: "LD-4468", name: "Nilesh Kadam", city: "Mumbai", stage: "Deployed", source: "Field recruitment", lastContact: "1 day ago", phone: "+91 98xxxxxx12", email: "—", aiScore: 88,
    engagement: [{ date: "1 day ago", ch: "Field visit", note: "Cycle handed over, orientation complete" }], nextAction: "No action — successfully deployed." },
  { id: "LD-4455", name: "Ravi Teja", city: "Chennai", stage: "KYC submitted", source: "WhatsApp inbound", lastContact: "5 hr ago", phone: "+91 90xxxxxx45", email: "—", aiScore: 71,
    engagement: [{ date: "5 hr ago", ch: "WhatsApp", note: "Submitted Aadhaar and PAN via chat" }, { date: "1 day ago", ch: "WhatsApp", note: "Initial inbound enquiry" }],
    nextAction: "Route to onboarding agent for document verification." },
  { id: "LD-4450", name: "Meena Kumari", city: "Kolkata", stage: "Contacted", source: "AI voice call", lastContact: "2 hr ago", phone: "+91 89xxxxxx09", email: "—", aiScore: 64,
    engagement: [{ date: "2 hr ago", ch: "AI voice call", note: "Explained rental terms, rider considering" }], nextAction: "Follow-up call scheduled in 2 days." },
  { id: "LD-4447", name: "Suresh Yadav", city: "Mumbai", stage: "New lead", source: "WhatsApp inbound", lastContact: "12 min ago", phone: "+91 91xxxxxx77", email: "—", aiScore: 40,
    engagement: [{ date: "12 min ago", ch: "WhatsApp", note: "Inbound enquiry received, not yet triaged" }], nextAction: "Awaiting first AI qualification pass." },
  { id: "LD-4441", name: "Ashok Verma", city: "Chennai", stage: "Deployed", source: "Field recruitment", lastContact: "2 days ago", phone: "+91 90xxxxxx21", email: "—", aiScore: 85,
    engagement: [{ date: "2 days ago", ch: "Field visit", note: "Cycle handed over" }], nextAction: "No action — successfully deployed." },
  { id: "LD-4439", name: "Debjani Mukherjee", city: "Kolkata", stage: "Qualified", source: "AI voice call", lastContact: "6 hr ago", phone: "+91 89xxxxxx33", email: "—", aiScore: 78,
    engagement: [{ date: "6 hr ago", ch: "AI voice call", note: "Confirmed interest, KYC link sent" }], nextAction: "Awaiting document submission." },
  { id: "LD-4433", name: "Pankaj Singh", city: "Mumbai", stage: "Contacted", source: "WhatsApp inbound", lastContact: "1 hr ago", phone: "+91 91xxxxxx02", email: "—", aiScore: 55,
    engagement: [{ date: "1 hr ago", ch: "WhatsApp", note: "Answered pricing questions" }], nextAction: "Send KYC document checklist." },
  { id: "LD-4429", name: "Lakshmi Narayanan", city: "Chennai", stage: "New lead", source: "Delivery-platform partner", lastContact: "38 min ago", phone: "+91 90xxxxxx88", email: "hr@partner.example", aiScore: 60,
    engagement: [{ date: "38 min ago", ch: "Partner referral", note: "Bulk referral from delivery platform partner" }], nextAction: "AI qualification pass pending." },
  { id: "LD-4421", name: "Bishwajit Roy", city: "Kolkata", stage: "KYC submitted", source: "Field recruitment", lastContact: "4 hr ago", phone: "+91 89xxxxxx56", email: "—", aiScore: 69,
    engagement: [{ date: "4 hr ago", ch: "Field visit", note: "Documents collected on paper, being digitized" }], nextAction: "OCR extraction and verification in progress." },
];

const SURRENDER_REQUESTS = [
  { id: "SR-2201", rider: "Arun Kumar", bike: "CHN-BK-0771", city: "Chennai", status: "Pickup scheduled", reason: "Rider request",
    timeline: [{ stage: "Request detected", date: "13 Aug 2026" }, { stage: "Pickup scheduled", date: "14 Aug 2026" }], inspectionNote: "Pending — pickup scheduled for tomorrow 11 AM." },
  { id: "SR-2198", rider: "Farhan Ali", bike: "MUM-BK-3105", city: "Mumbai", status: "Requested", reason: "Default / recovery",
    timeline: [{ stage: "Request detected", date: "14 Aug 2026" }], inspectionNote: "Field recovery visit not yet scheduled — awaiting recovery team allocation." },
  { id: "SR-2195", rider: "Priya Sen", bike: "KOL-BK-0203", city: "Kolkata", status: "Inspected", reason: "Damage / quality",
    timeline: [{ stage: "Request detected", date: "10 Aug 2026" }, { stage: "Pickup scheduled", date: "11 Aug 2026" }, { stage: "Inspected", date: "12 Aug 2026" }],
    inspectionNote: "Frame scratch and minor fork misalignment found. Repair cost assessment in progress before inventory update." },
  { id: "SR-2190", rider: "Deepak R", bike: "CHN-BK-1290", city: "Chennai", status: "Completed", reason: "End of contract",
    timeline: [{ stage: "Request detected", date: "05 Aug 2026" }, { stage: "Pickup scheduled", date: "06 Aug 2026" }, { stage: "Inspected", date: "07 Aug 2026" }, { stage: "Completed", date: "07 Aug 2026" }],
    inspectionNote: "No damage found. Inventory updated same day — within 48h SLA." },
  { id: "SR-2183", rider: "Imtiaz Alam", bike: "MUM-BK-2110", city: "Mumbai", status: "Completed", reason: "End of contract",
    timeline: [{ stage: "Request detected", date: "03 Aug 2026" }, { stage: "Pickup scheduled", date: "04 Aug 2026" }, { stage: "Inspected", date: "05 Aug 2026" }, { stage: "Completed", date: "05 Aug 2026" }],
    inspectionNote: "Minor wear only. Cycle returned to idle pool, later routed to maintenance for brake anomaly." },
  { id: "SR-2179", rider: "Naveen Babu", bike: "KOL-BK-0340", city: "Kolkata", status: "Pickup scheduled", reason: "Rider request",
    timeline: [{ stage: "Request detected", date: "13 Aug 2026" }, { stage: "Pickup scheduled", date: "15 Aug 2026" }], inspectionNote: "Pending pickup — rider relocating out of service area." },
];

const KPI_TARGET_ONBOARD = 450;
const LATEST_TOTAL_ONBOARD = 104 + 54 + 29;

/* ============================= STATUS COLORS ============================= */
const RIDER_STATUS_COLOR = { Active: C.lime, Overdue: C.red, "KYC pending": C.amber, Surrendering: C.blue };
const KYC_COLOR = { Verified: C.lime, Pending: C.amber, Rejected: C.red, Expired: C.textFaint };
const BIKE_STATUS_COLOR = { Active: C.lime, Idle: C.blue, Maintenance: C.amber, Immobilized: C.red };
const LEAD_STAGE_COLOR = { "New lead": C.textFaint, Contacted: C.blue, "KYC submitted": C.amber, Qualified: C.teal, Deployed: C.lime };
const SURRENDER_STATUS_COLOR = { Requested: C.amber, "Pickup scheduled": C.blue, Inspected: C.violet, Completed: C.lime };
function paymentStatusOf(r) { return r.dues >= 1500 ? "Immobilization risk" : r.dues > 0 ? "Overdue" : "Paid up"; }
const PAY_STATUS_COLOR = { "Paid up": C.lime, Overdue: C.amber, "Immobilization risk": C.red };

/* ============================= HELPERS ============================= */
function sumSeries(obj, city, range = 6) {
  const start = MONTHS.length - range;
  if (city === "All") return MONTHS.slice(start).map((m, i) => CITIES.reduce((s, c) => s + obj[c][start + i], 0));
  return obj[city].slice(start);
}
function fmtL(v) { return `₹${v.toFixed(1)}L`; }
function fmtNum(v) { return Math.round(v).toLocaleString("en-IN"); }
function fleetAgg(city) {
  const cities = city === "All" ? CITIES : [city];
  return cities.reduce((a, c) => { const f = FLEET_SNAPSHOT[c]; a.total += f.total; a.active += f.active; a.idle += f.idle; a.maintenance += f.maintenance; a.immobilized += f.immobilized; return a; }, { total: 0, active: 0, idle: 0, maintenance: 0, immobilized: 0 });
}
function funnelAgg(city) {
  const cities = city === "All" ? CITIES : [city];
  return FUNNEL_STAGES.map((s, i) => cities.reduce((s2, c) => s2 + LEAD_FUNNEL[c][i], 0));
}
function useCountUp(target, duration = 900) {
  const [v, setV] = useState(0);
  const ref = useRef(null);
  useEffect(() => {
    let start = null;
    function step(ts) {
      if (!start) start = ts;
      const p = Math.min(1, (ts - start) / duration);
      const eased = 1 - Math.pow(1 - p, 3);
      setV(target * eased);
      if (p < 1) ref.current = requestAnimationFrame(step);
    }
    ref.current = requestAnimationFrame(step);
    return () => cancelAnimationFrame(ref.current);
  }, [target, duration]);
  return v;
}
function sparkFrom(arr) { return arr.map((v, i) => ({ i, v })); }

/* ============================= SPARKY: QUERY ENGINE ============================= */
function buildReport(queryText) {
  const q = queryText.toLowerCase();
  const cityMatch = CITIES.find((c) => q.includes(c.toLowerCase())) || null;
  const cities = cityMatch ? [cityMatch] : CITIES;
  const cityLabel = cityMatch || "all cities";
  const lines = [];

  const wantsCount = /\b(count|number of|how many|no\.? of|total number)\b/.test(q);
  const wantsPeople = /\b(rider|riders|people|person|customer|user)\b/.test(q);
  const ridersIn = (pred) => RIDERS.filter((r) => (cityMatch ? r.city === cityMatch : true) && pred(r));

  if (/(active).*(bike|cycle|fleet)|(bike|cycle|fleet).*(active)/.test(q)) {
    const active = cities.reduce((s, c) => s + FLEET_SNAPSHOT[c].active, 0);
    const total = cities.reduce((s, c) => s + FLEET_SNAPSHOT[c].total, 0);
    lines.push(`Active bikes in ${cityLabel}: ${fmtNum(active)} of ${fmtNum(total)} total fleet (${Math.round((active / total) * 100)}% utilization).`);
  }
  if (/idle/.test(q)) {
    const idle = cities.reduce((s, c) => s + FLEET_SNAPSHOT[c].idle, 0);
    lines.push(`Idle bikes in ${cityLabel}: ${fmtNum(idle)}.`);
  }
  if (/maintenance|repair|servic/.test(q)) {
    const m = cities.reduce((s, c) => s + FLEET_SNAPSHOT[c].maintenance, 0);
    lines.push(`Bikes currently in maintenance in ${cityLabel}: ${fmtNum(m)}.`);
  }
  if (/immobili[sz]/.test(q)) {
    const im = cities.reduce((s, c) => s + FLEET_SNAPSHOT[c].immobilized, 0);
    lines.push(`Immobilized bikes in ${cityLabel}: ${fmtNum(im)}.`);
  }
  if (/utili[sz]ation/.test(q)) {
    const avg = Math.round(cities.reduce((s, c) => s + RAW.utilization[c][5], 0) / cities.length);
    lines.push(`Fleet utilization in ${cityLabel}: ${avg}%.`);
  }
  if (/lead/.test(q)) {
    const v = cities.reduce((s, c) => s + RAW.leads[c][5], 0);
    lines.push(`Leads generated this month in ${cityLabel}: ${fmtNum(v)}.`);
  }
  if (/onboard/.test(q)) {
    const v = cities.reduce((s, c) => s + RAW.onboarded[c][5], 0);
    lines.push(`Riders onboarded this month in ${cityLabel}: ${fmtNum(v)}.`);
  }
  if (/conversion/.test(q)) {
    const leadsV = cities.reduce((s, c) => s + RAW.leads[c][5], 0);
    const onb = cities.reduce((s, c) => s + RAW.onboarded[c][5], 0);
    lines.push(`Lead → deployment conversion in ${cityLabel}: ${((onb / leadsV) * 100).toFixed(1)}%.`);
  }
  if (/revenue|collect|\bsales?\b/.test(q)) {
    const v = cities.reduce((s, c) => s + RAW.revenue[c][5], 0);
    lines.push(`Revenue collected (MTD) in ${cityLabel}: ${fmtL(v)}.`);
  }
  if (/overdue|default/.test(q)) {
    if (wantsCount || (wantsPeople && !/(amount|rupee|₹|worth)/.test(q))) {
      const n = ridersIn((r) => r.status === "Overdue").length;
      lines.push(`${fmtNum(n)} rider${n === 1 ? " is" : "s are"} currently overdue on payment in ${cityLabel}.`);
    } else {
      const v = cities.reduce((s, c) => s + RAW.overdue[c][5], 0);
      lines.push(`Outstanding overdue amount in ${cityLabel}: ${fmtL(v)}.`);
    }
  }
  if (/kyc/.test(q)) {
    if (cityMatch) {
      const n = ridersIn((r) => r.kycStatus === "Pending").length;
      lines.push(`${fmtNum(n)} rider${n === 1 ? "" : "s"} have KYC pending review in ${cityLabel}.`);
    } else {
      const pend = KYC_STATUS.find((k) => k.name === "Pending").value;
      lines.push(`KYC submissions pending review (all cities): ${fmtNum(pend)}.`);
    }
  }
  if (/surrender|return/.test(q)) {
    const total = cityMatch ? SURRENDER_REQUESTS.filter((r) => r.city === cityMatch).length : RETURN_REASONS.reduce((s, d) => s + d.value, 0);
    lines.push(`Surrender requests this month in ${cityLabel}: ${fmtNum(total)}. Average turnaround: 34 hrs.`);
  }
  if (/immobili[sz]/.test(q) && wantsPeople) {
    const n = ridersIn((r) => r.dues >= 1500).length;
    lines.push(`${fmtNum(n)} rider${n === 1 ? "" : "s"} in ${cityLabel} ${n === 1 ? "is" : "are"} eligible for immobilization (dues ≥ ₹1,500).`);
  }
  if (/rider|people|customer/.test(q) && !/lead|overdue|kyc|surrender/.test(q)) {
    if (wantsCount && /active/.test(q)) {
      const n = ridersIn((r) => r.status === "Active").length;
      lines.push(`${fmtNum(n)} active rider${n === 1 ? "" : "s"} in ${cityLabel}.`);
    } else {
      const active = cities.reduce((s, c) => s + FLEET_SNAPSHOT[c].active, 0);
      lines.push(`Active riders deployed in ${cityLabel}: ${fmtNum(active)}.`);
    }
  }

  if (lines.length === 0) {
    return {
      matched: false,
      content: "I can pull live numbers on active bikes, idle/maintenance fleet, leads, onboarding, conversion, revenue, overdue payments (amount or rider count), KYC pending, or surrender requests — optionally naming Mumbai, Chennai or Kolkata. Try \"active bikes in Kolkata\" or \"how many riders are overdue in Chennai\". You can also say \"generate report\" to download your insights, or \"create a widget for sales\" to add a live chart to your dashboard.",
    };
  }
  return { matched: true, content: lines.join(" ") };
}

/* ---- downloadable insight documents (txt / csv / xlsx / html-for-print) ---- */
function nowStamp() {
  return new Date().toISOString().replace(/[:.]/g, "-").slice(0, 19);
}
function slugify(s) {
  return (s.toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/(^-|-$)/g, "").slice(0, 42)) || "report";
}
function detectDocType(q) {
  if (/\b(excel|xlsx|spreadsheet)\b/.test(q)) return "xlsx";
  if (/\bcsv\b/.test(q)) return "csv";
  if (/\b(pdf|word|docx?)\b/.test(q)) return "html";
  return "txt";
}
function downloadTextFile(filename, content, mime = "text/plain;charset=utf-8") {
  try {
    const blob = new Blob([content], { type: mime });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url; a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 2000);
  } catch (e) { /* download unsupported in this environment */ }
}
function downloadReportDoc(doc) {
  if (!doc) return;
  if (doc.type === "xlsx") {
    try {
      const ws = XLSX.utils.aoa_to_sheet(doc.rows);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, "Report");
      const out = XLSX.write(wb, { bookType: "xlsx", type: "array" });
      const blob = new Blob([out], { type: doc.mime });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url; a.download = doc.filename;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setTimeout(() => URL.revokeObjectURL(url), 2000);
    } catch (e) { /* xlsx generation failed */ }
    return;
  }
  downloadTextFile(doc.filename, doc.textContent, doc.mime);
}
function materializeDoc(title, rows, docType, headers = ["Metric", "Value"]) {
  const stamp = nowStamp();
  const base = `sparkride-${slugify(title)}-${stamp}`;
  if (docType === "xlsx") {
    return { filename: `${base}.xlsx`, type: "xlsx", rows: [headers, ...rows], mime: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" };
  }
  if (docType === "csv") {
    const csv = [headers, ...rows].map((r) => r.map((v) => `"${String(v).replace(/"/g, '""')}"`).join(",")).join("\r\n");
    return { filename: `${base}.csv`, type: "csv", textContent: csv, mime: "text/csv;charset=utf-8" };
  }
  if (docType === "html") {
    const html = `<!doctype html><html><head><meta charset="utf-8"><title>${title}</title><style>body{font-family:Arial,Helvetica,sans-serif;padding:36px;color:#141414;max-width:900px;margin:0 auto}h1{font-size:20px;margin-bottom:2px}.meta{color:#888;font-size:12px;margin-bottom:20px}table{border-collapse:collapse;width:100%}td,th{border:1px solid #ddd;padding:9px 12px;text-align:left;font-size:13px;vertical-align:top}th{background:#f4f4f4}.foot{margin-top:26px;color:#999;font-size:11px}</style></head><body><h1>${title}</h1><div class="meta">Generated ${new Date().toLocaleString()} · Sparkride Command Center</div><table><tr>${headers.map((h) => `<th>${h}</th>`).join("")}</tr>${rows.map((r) => `<tr>${r.map((v) => `<td>${v}</td>`).join("")}</tr>`).join("")}</table><div class="foot">Generated by Sparky. Open this file and use your browser's or Word's Print → Save as PDF to export as a PDF.</div></body></html>`;
    return { filename: `${base}.html`, type: "html", textContent: html, mime: "text/html;charset=utf-8" };
  }
  const isKV = headers.length === 2 && headers[0] === "Metric";
  const txtRows = isKV ? rows.map((r) => `${r[0]}: ${r[1]}`).join("\n") : rows.map((r) => headers.map((h, i) => `${h}: ${r[i]}`).join(" | ")).join("\n");
  const txt = `SPARKRIDE COMMAND CENTER — ${title.toUpperCase()}\nGenerated: ${new Date().toLocaleString()}\n${"=".repeat(60)}\n\n${txtRows}\n\nGenerated by Sparky · Sparkride Command Center`;
  return { filename: `${base}.txt`, type: "txt", textContent: txt, mime: "text/plain;charset=utf-8" };
}
function compileSessionQA(messages) {
  const qa = [];
  for (let i = 0; i < messages.length; i++) {
    if (messages[i].role === "user") {
      const next = messages[i + 1];
      if (next && next.role === "assistant") qa.push({ q: messages[i].text, a: next.text });
    }
  }
  return qa;
}
function buildSnapshotDoc(docType = "txt") {
  const rows = [];
  CITIES.forEach((c) => { const f = FLEET_SNAPSHOT[c]; rows.push([`${c} fleet active`, `${f.active}/${f.total} (${Math.round((f.active / f.total) * 100)}%), ${f.idle} idle, ${f.maintenance} maintenance, ${f.immobilized} immobilized`]); });
  CITIES.forEach((c) => rows.push([`${c} leads / onboarded (this month)`, `${RAW.leads[c][5]} leads / ${RAW.onboarded[c][5]} onboarded`]));
  CITIES.forEach((c) => rows.push([`${c} revenue / overdue (this month)`, `₹${RAW.revenue[c][5].toFixed(1)}L / ₹${RAW.overdue[c][5].toFixed(1)}L`]));
  KYC_STATUS.forEach((k) => rows.push([`KYC ${k.name}`, k.value]));
  RETURN_REASONS.forEach((r) => rows.push([`Surrender — ${r.name}`, r.value]));
  const doc = materializeDoc("Dashboard snapshot report", rows, docType);
  return { ...doc, summary: `📄 Generated a full dashboard snapshot report (${doc.type.toUpperCase()}) and downloaded it. It's also saved to your Report library — click it any time to download again.` };
}
function buildSessionDoc(qa, docType = "txt") {
  const rows = qa.map((pair, i) => [`Q${i + 1}: ${pair.q}`, pair.a]);
  const doc = materializeDoc("Insights report", rows, docType);
  return { ...doc, summary: `📄 Generated a report from our conversation (${qa.length} insight${qa.length === 1 ? "" : "s"}) as a ${doc.type.toUpperCase()} file and downloaded it. It's also saved to your Report library.` };
}
function deriveMetricLabel(queryText) {
  const q = queryText.toLowerCase();
  const cityMatch = CITIES.find((c) => q.includes(c.toLowerCase()));
  const cityStr = cityMatch ? ` — ${cityMatch}` : "";
  if (/(active).*(bike|cycle|fleet)|(bike|cycle|fleet).*(active)/.test(q)) return `Active bikes${cityStr}`;
  if (/idle/.test(q)) return `Idle bikes${cityStr}`;
  if (/maintenance|repair|servic/.test(q)) return `Bikes in maintenance${cityStr}`;
  if (/immobili[sz]/.test(q)) return `Immobilized bikes${cityStr}`;
  if (/utili[sz]ation/.test(q)) return `Fleet utilization${cityStr}`;
  if (/lead/.test(q)) return `Leads${cityStr}`;
  if (/onboard/.test(q)) return `Riders onboarded${cityStr}`;
  if (/conversion/.test(q)) return `Lead → deployment conversion${cityStr}`;
  if (/revenue|collect|\bsales?\b/.test(q)) return `Revenue collected${cityStr}`;
  if (/overdue|default/.test(q)) return `Overdue riders / amount${cityStr}`;
  if (/kyc/.test(q)) return `KYC status${cityStr}`;
  if (/surrender|return/.test(q)) return `Surrender requests${cityStr}`;
  if (/rider|people|customer/.test(q)) return `Active riders${cityStr}`;
  return "Dashboard metric";
}
function buildSingleMetricDoc(query, answerLine, docType = "txt") {
  const label = deriveMetricLabel(query);
  const doc = materializeDoc(label, [[label, answerLine]], docType, ["Metric", "Value"]);
  return { ...doc, summary: `📄 ${answerLine} Downloaded as a ${doc.type.toUpperCase()} file and saved to your library.` };
}

/* ---- named entity lists (e.g. "csv of kyc pending riders with names and reasons") ---- */
function detectEntityCategory(q) {
  if (/kyc/.test(q) && /reject/.test(q)) return "kyc-rejected";
  if (/kyc/.test(q) && /pending/.test(q)) return "kyc-pending";
  if (/kyc/.test(q) && /expir/.test(q)) return "kyc-expired";
  if (/overdue|default/.test(q)) return "overdue-riders";
  if (/immobili[sz]/.test(q) && /\b(rider|riders|people|user|users)\b/.test(q)) return "immobilization-eligible";
  if (/\b(maintenance|repair)\b/.test(q) && /\b(bike|bikes|cycle|cycles|vehicle|vehicles)\b/.test(q)) return "bikes-maintenance";
  if (/immobili[sz]/.test(q) && /\b(bike|bikes|cycle|cycles|vehicle|vehicles)\b/.test(q)) return "bikes-immobilized";
  return null;
}
function buildListDoc(kind, cityMatch, docType) {
  const suffix = cityMatch ? ` — ${cityMatch}` : "";
  let title, headers, rows;
  if (kind === "kyc-pending" || kind === "kyc-rejected" || kind === "kyc-expired") {
    const statusWord = { "kyc-pending": "Pending", "kyc-rejected": "Rejected", "kyc-expired": "Expired" }[kind];
    const list = RIDERS.filter((r) => r.kycStatus === statusWord && (!cityMatch || r.city === cityMatch));
    title = `KYC ${statusWord.toLowerCase()} riders${suffix}`;
    headers = ["Name", "Rider ID", "City", `Reason for ${statusWord.toLowerCase()}`];
    rows = list.map((r) => [r.name, r.id, r.city, r.kycNote]);
  } else if (kind === "overdue-riders") {
    const list = RIDERS.filter((r) => r.status === "Overdue" && (!cityMatch || r.city === cityMatch));
    title = `Overdue riders${suffix}`;
    headers = ["Name", "Rider ID", "City", "Dues (₹)", "Notes"];
    rows = list.map((r) => [r.name, r.id, r.city, r.dues, r.aiNote]);
  } else if (kind === "immobilization-eligible") {
    const list = RIDERS.filter((r) => r.dues >= 1500 && (!cityMatch || r.city === cityMatch));
    title = `Riders eligible for immobilization${suffix}`;
    headers = ["Name", "Rider ID", "City", "Dues (₹)"];
    rows = list.map((r) => [r.name, r.id, r.city, r.dues]);
  } else if (kind === "bikes-maintenance") {
    const list = BIKES.filter((b) => b.status === "Maintenance" && (!cityMatch || b.city === cityMatch));
    title = `Bikes in maintenance${suffix}`;
    headers = ["Bike ID", "City", "Assigned rider", "Reason"];
    rows = list.map((b) => [b.id, b.city, b.rider, b.alertNote || "Routine maintenance"]);
  } else if (kind === "bikes-immobilized") {
    const list = BIKES.filter((b) => b.status === "Immobilized" && (!cityMatch || b.city === cityMatch));
    title = `Immobilized bikes${suffix}`;
    headers = ["Bike ID", "City", "Assigned rider", "Reason"];
    rows = list.map((b) => [b.id, b.city, b.rider, b.alertNote || "—"]);
  } else {
    return null;
  }
  const doc = materializeDoc(title, rows, docType, headers);
  const kycNote = kind.startsWith("kyc-") ? " (This demo dataset's rider directory holds a 14-rider sample — the dashboard's 96-pending KPI reflects the full platform, not just this sample.)" : "";
  const summary = rows.length > 0
    ? `📄 Found ${rows.length} record${rows.length === 1 ? "" : "s"} for "${title}", with full details. Downloaded as a ${doc.type.toUpperCase()} file and saved to your library.${kycNote}`
    : `I checked "${title}" and found no matching records in the sample rider directory — nothing to download.`;
  return { ...doc, summary, matchedList: rows.length > 0 };
}

/* ---- natural-language widget builder ---- */
function buildWidgetSpec(queryText) {
  const q = queryText.toLowerCase();
  const cityMatches = CITIES.filter((c) => q.includes(c.toLowerCase()));
  const useCities = cityMatches.length ? cityMatches : CITIES;
  const cityLabelStr = cityMatches.length === 0 ? "All cities" : cityMatches.join(" & ");
  const yearMatch = (q.match(/\b(20\d{2})\b/) || [])[1] || null;
  const note = yearMatch && yearMatch !== "2026" ? `Showing available data (Mar–Aug 2026) — ${yearMatch} isn't in the current dataset yet.` : null;

  const isFleetCount = /\b(vehicle|vehicles|bike|bikes|cycle|cycles|fleet)\b/.test(q);

  // ---- fleet/vehicle snapshot widget (categorical by city, not a monthly trend) ----
  if (isFleetCount) {
    let subKey = "total";
    if (/\bidle\b/.test(q)) subKey = "idle";
    else if (/\b(maintenance|repair|servic)/.test(q)) subKey = "maintenance";
    else if (/\bimmobili[sz]/.test(q)) subKey = "immobilized";
    else if (/\bactive\b/.test(q)) subKey = "active";

    const subLabel = subKey === "total" ? "Total vehicles" : `${subKey[0].toUpperCase()}${subKey.slice(1)} vehicles`;
    const series = useCities.map((c) => ({ month: c, value: FLEET_SNAPSHOT[c][subKey] }));
    if (useCities.length > 1) {
      const combined = useCities.reduce((s, c) => s + FLEET_SNAPSHOT[c][subKey], 0);
      series.push({ month: "Combined", value: combined });
    }
    let chartType = "bar";
    if (/\bline\b/.test(q)) chartType = "line";
    else if (/\barea\b/.test(q)) chartType = "area";

    return {
      title: `${subLabel} — ${cityLabelStr}`,
      metricKey: "fleet-" + subKey,
      metricLabel: subLabel,
      chartType,
      city: cityMatches.length ? cityLabelStr : "All",
      series,
      pieData: useCities.map((c, i) => ({ name: c, value: FLEET_SNAPSHOT[c][subKey], color: [C.lime, C.teal, C.blue][i] })),
      note,
      isSnapshot: true,
    };
  }

  // ---- KYC snapshot widget (categorical, from the sample rider directory) ----
  const isKycMetric = /\bkyc\b/.test(q);
  if (isKycMetric) {
    let subStatus = null;
    if (/pending/.test(q)) subStatus = "Pending";
    else if (/reject/.test(q)) subStatus = "Rejected";
    else if (/expir/.test(q)) subStatus = "Expired";
    else if (/verif/.test(q)) subStatus = "Verified";

    let chartType = "bar";
    if (/\bline\b/.test(q)) chartType = "line";
    else if (/\barea\b/.test(q)) chartType = "area";
    else if (/\b(pie|donut)\b/.test(q)) chartType = "pie";

    const sampleNote = "Based on this demo's 14-rider sample directory — the dashboard's aggregate KPI reflects the full simulated platform.";

    if (subStatus) {
      const series = useCities.map((c) => ({ month: c, value: RIDERS.filter((r) => r.city === c && r.kycStatus === subStatus).length }));
      if (useCities.length > 1) series.push({ month: "Combined", value: series.reduce((s, d) => s + d.value, 0) });
      const subLabel = `KYC ${subStatus.toLowerCase()} riders`;
      return {
        title: `${subLabel} — ${cityLabelStr}`,
        metricKey: "kyc-" + subStatus.toLowerCase(),
        metricLabel: subLabel,
        chartType,
        city: cityMatches.length ? cityLabelStr : "All",
        series,
        pieData: useCities.map((c, i) => ({ name: c, value: RIDERS.filter((r) => r.city === c && r.kycStatus === subStatus).length, color: [C.lime, C.teal, C.blue][i] })),
        note: note ? `${note} ${sampleNote}` : sampleNote,
        isSnapshot: true,
      };
    }

    const series = KYC_STATUS.map((k) => ({ month: k.name, value: k.value }));
    return {
      title: `KYC status breakdown — All cities`,
      metricKey: "kyc-breakdown",
      metricLabel: "KYC status",
      chartType: chartType === "bar" ? "pie" : chartType,
      city: "All",
      series,
      pieData: KYC_STATUS.map((k) => ({ name: k.name, value: k.value, color: k.color })),
      note,
      isSnapshot: true,
    };
  }

  // ---- monthly-trend widgets (revenue/leads/onboarded/overdue/utilization) ----
  let metricKey = "revenue", metricLabel = "Sales / revenue", dataObj = RAW.revenue;
  if (/utili[sz]ation/.test(q)) { metricKey = "utilization"; metricLabel = "Fleet utilization"; dataObj = RAW.utilization; }
  else if (/overdue|default/.test(q)) { metricKey = "overdue"; metricLabel = "Overdue amount"; dataObj = RAW.overdue; }
  else if (/onboard/.test(q)) { metricKey = "onboarded"; metricLabel = "Onboarded riders"; dataObj = RAW.onboarded; }
  else if (/lead/.test(q)) { metricKey = "leads"; metricLabel = "Leads"; dataObj = RAW.leads; }
  else if (/sale|revenue|collect/.test(q)) { metricKey = "revenue"; metricLabel = "Sales / revenue"; dataObj = RAW.revenue; }

  let chartType = metricKey === "utilization" ? "area" : "bar";
  if (/\bline\b/.test(q)) chartType = "line";
  else if (/\barea\b/.test(q)) chartType = "area";
  else if (/\b(pie|donut)\b/.test(q)) chartType = cityMatches.length > 1 ? "bar" : "pie";
  else if (/\bbar\b/.test(q)) chartType = "bar";

  const series = MONTHS.map((m, i) => ({
    month: m,
    value: metricKey === "utilization" ? Math.round(useCities.reduce((s, c) => s + dataObj[c][i], 0) / useCities.length) : useCities.reduce((s, c) => s + dataObj[c][i], 0),
  }));
  const pieColors = [C.lime, C.teal, C.blue];
  const pieData = CITIES.map((c, i) => ({ name: c, value: dataObj[c][5], color: pieColors[i] }));

  return {
    title: `${metricLabel} — ${cityLabelStr}`,
    metricKey, metricLabel, chartType,
    city: cityMatches.length ? cityLabelStr : "All",
    series, pieData, note, isSnapshot: false,
  };
}

/* ============================= ATOMS ============================= */
function Battery({ pct, color = C.lime, w = 46 }) {
  const cells = 5; const filled = Math.round((pct / 100) * cells);
  return (
    <div style={{ display: "flex", alignItems: "center", gap: 4 }}>
      <div style={{ display: "flex", gap: 2, border: `1px solid ${C.border}`, borderRadius: 3, padding: 2, width: w }}>
        {Array.from({ length: cells }).map((_, i) => (<div key={i} style={{ flex: 1, height: 9, borderRadius: 1, background: i < filled ? color : "rgba(255,255,255,0.08)" }} />))}
      </div>
      <div style={{ width: 2, height: 6, background: C.border, borderRadius: 1 }} />
    </div>
  );
}
function Pill({ children, color, bg, active, onClick }) {
  return (
    <button onClick={onClick} style={{ fontFamily: FB, fontSize: 12, fontWeight: 600, padding: "6px 13px", borderRadius: 999, border: `1px solid ${active ? color : C.border}`, background: active ? bg : "rgba(255,255,255,0.03)", color: active ? color : C.textDim, cursor: "pointer", whiteSpace: "nowrap", transition: "all .15s" }}>{children}</button>
  );
}
function Delta({ value, invert }) {
  const good = invert ? value < 0 : value > 0;
  const Icon = value >= 0 ? ArrowUpRight : ArrowDownRight;
  return (<span style={{ display: "inline-flex", alignItems: "center", gap: 2, fontSize: 12, fontWeight: 600, fontFamily: FM, color: good ? C.lime : C.red }}><Icon size={13} strokeWidth={2.5} />{Math.abs(value)}%</span>);
}
function Badge({ label, color }) {
  return <span style={{ fontSize: 11, fontWeight: 600, color, background: `${color}18`, border: `1px solid ${color}33`, borderRadius: 999, padding: "3px 9px", whiteSpace: "nowrap" }}>{label}</span>;
}
function Sparkline({ data, color }) {
  return (
    <div style={{ width: 76, height: 32 }}>
      <ResponsiveContainer width="100%" height="100%">
        <AreaChart data={data} margin={{ top: 2, bottom: 0, left: 0, right: 0 }}>
          <defs>
            <linearGradient id={`sg-${color.replace("#", "")}`} x1="0" y1="0" x2="0" y2="1">
              <stop offset="0%" stopColor={color} stopOpacity={0.5} />
              <stop offset="100%" stopColor={color} stopOpacity={0} />
            </linearGradient>
          </defs>
          <Area type="monotone" dataKey="v" stroke={color} strokeWidth={1.8} fill={`url(#sg-${color.replace("#", "")})`} />
        </AreaChart>
      </ResponsiveContainer>
    </div>
  );
}

function KpiCard({ icon: Icon, label, value, decimals = 0, prefix = "", suffix = "", sub, delta, invert, accent = C.lime, batteryPct, spark }) {
  const numeric = typeof value === "number";
  const animated = useCountUp(numeric ? value : 0);
  const [hover, setHover] = useState(false);
  const display = numeric ? `${prefix}${fmtNum(decimals ? animated.toFixed(decimals) : animated)}${suffix}` : value;
  return (
    <div onMouseEnter={() => setHover(true)} onMouseLeave={() => setHover(false)} style={{ ...glass, ...(hover ? glassHover : {}), borderRadius: 16, padding: "17px 18px", flex: 1, minWidth: 200, transition: "all .2s", transform: hover ? "translateY(-2px)" : "none", position: "relative", overflow: "hidden" }}>
      <div style={{ position: "absolute", top: -30, right: -30, width: 90, height: 90, borderRadius: 99, background: accent, opacity: 0.08, filter: "blur(20px)" }} />
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", position: "relative" }}>
        <div style={{ width: 32, height: 32, borderRadius: 9, background: `${accent}22`, border: `1px solid ${accent}33`, display: "flex", alignItems: "center", justifyContent: "center" }}>
          <Icon size={16} color={accent} strokeWidth={2} />
        </div>
        {spark ? <Sparkline data={spark} color={accent} /> : delta !== undefined ? <Delta value={delta} invert={invert} /> : null}
      </div>
      <div style={{ marginTop: 12, fontFamily: FM, fontSize: 25, fontWeight: 600, color: C.text, letterSpacing: -0.5 }}>{display}</div>
      <div style={{ marginTop: 2, fontSize: 12.5, color: C.textDim }}>{label}</div>
      {sub && <div style={{ marginTop: 6, fontSize: 11, color: C.textFaint }}>{sub}</div>}
      {batteryPct !== undefined && <div style={{ marginTop: 10 }}><Battery pct={batteryPct} color={accent} /></div>}
    </div>
  );
}

function Panel({ title, subtitle, right, children, minH = 260, accent }) {
  const [hover, setHover] = useState(false);
  return (
    <div onMouseEnter={() => setHover(true)} onMouseLeave={() => setHover(false)} style={{ ...glass, ...(hover ? glassHover : {}), borderRadius: 16, padding: "17px 19px 12px", flex: 1, minWidth: 320, transition: "all .2s" }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 6, flexWrap: "wrap", gap: 8 }}>
        <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
          {accent && <div style={{ width: 6, height: 6, borderRadius: 99, background: accent }} />}
          <div>
            <div style={{ fontFamily: FD, fontSize: 14.5, fontWeight: 600, color: C.text }}>{title}</div>
            {subtitle && <div style={{ fontSize: 11.5, color: C.textFaint, marginTop: 2 }}>{subtitle}</div>}
          </div>
        </div>
        {right}
      </div>
      <div style={{ minHeight: minH }}>{children}</div>
    </div>
  );
}
function Segmented({ options, value, onChange }) {
  return (
    <div style={{ display: "flex", background: "rgba(255,255,255,0.04)", borderRadius: 9, padding: 3, gap: 2, border: `1px solid ${C.border}` }}>
      {options.map((o) => (
        <button key={o} onClick={() => onChange(o)} style={{ fontSize: 11, fontWeight: 600, padding: "5px 10px", borderRadius: 7, border: "none", cursor: "pointer", background: value === o ? C.limeSoft : "transparent", color: value === o ? C.lime : C.textFaint }}>{o}</button>
      ))}
    </div>
  );
}
function CustomTooltip({ active, payload, label, fmt }) {
  if (!active || !payload || !payload.length) return null;
  return (
    <div style={{ ...glass, borderRadius: 10, padding: "9px 13px", fontSize: 12 }}>
      <div style={{ color: C.textDim, marginBottom: 4 }}>{label}</div>
      {payload.map((p, i) => (<div key={i} style={{ color: p.color || C.text, display: "flex", gap: 10, justifyContent: "space-between" }}><span>{p.name}</span><span style={{ fontFamily: FM }}>{fmt ? fmt(p.value) : p.value}</span></div>))}
    </div>
  );
}
const SEV_COLOR = { high: C.red, med: C.amber, low: C.blue };

/* ---- Sparky-generated dashboard widget ---- */
const DOC_TYPE_META = {
  csv: { icon: FileSpreadsheet, color: C.lime },
  xlsx: { icon: FileSpreadsheet, color: C.lime },
  html: { icon: FileText, color: C.amber },
  txt: { icon: FileText, color: C.blue },
};
function FileChip({ doc }) {
  const meta = DOC_TYPE_META[doc.type] || DOC_TYPE_META.txt;
  const Icon = meta.icon;
  const [hover, setHover] = useState(false);
  return (
    <div
      onClick={() => downloadReportDoc(doc)}
      onMouseEnter={() => setHover(true)}
      onMouseLeave={() => setHover(false)}
      title="Click to download"
      style={{ display: "flex", alignItems: "center", gap: 10, padding: "9px 11px", background: hover ? "rgba(255,255,255,0.07)" : "rgba(255,255,255,0.04)", border: `1px solid ${hover ? C.borderStrong : C.border}`, borderRadius: 11, cursor: "pointer", maxWidth: 260, transition: "all .15s" }}
    >
      <div style={{ width: 32, height: 32, borderRadius: 8, background: `${meta.color}22`, border: `1px solid ${meta.color}33`, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
        <Icon size={15} color={meta.color} />
      </div>
      <div style={{ minWidth: 0, flex: 1 }}>
        <div style={{ fontSize: 12, fontWeight: 600, color: C.text, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{doc.filename}</div>
        <div style={{ fontSize: 10, color: C.textFaint, marginTop: 1 }}>{doc.type.toUpperCase()} · Click to download</div>
      </div>
      <Download size={14} color={C.textFaint} style={{ flexShrink: 0 }} />
    </div>
  );
}

function CustomWidgetCard({ widget, onRemove }) {
  return (
    <div style={{ ...glass, borderRadius: 16, padding: "16px 18px", flex: "1 1 340px", minWidth: 300 }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 8, gap: 8 }}>
        <div style={{ minWidth: 0 }}>
          <div style={{ fontFamily: FD, fontSize: 13.5, fontWeight: 600, color: C.text, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{widget.title}</div>
          <div style={{ fontSize: 10.5, color: C.textFaint, marginTop: 2 }}>{widget.metricLabel} · {widget.city === "All" ? "All cities" : widget.city} · {widget.isSnapshot ? "Current snapshot" : "Mar–Aug 2026"}</div>
        </div>
        <button onClick={() => onRemove(widget.id)} title="Remove widget" style={{ width: 24, height: 24, borderRadius: 7, border: `1px solid ${C.border}`, background: "transparent", color: C.textDim, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}><X size={12} /></button>
      </div>
      {widget.note && <div style={{ fontSize: 10.5, color: C.amber, marginBottom: 8, lineHeight: 1.4 }}>{widget.note}</div>}
      <ResponsiveContainer width="100%" height={160}>
        {widget.chartType === "line" ? (
          <LineChart data={widget.series} margin={{ left: -18, right: 8, top: 4 }}>
            <CartesianGrid stroke="rgba(255,255,255,0.05)" vertical={false} />
            <XAxis dataKey="month" tick={{ fill: C.textFaint, fontSize: 10 }} axisLine={{ stroke: C.border }} tickLine={false} />
            <YAxis tick={{ fill: C.textFaint, fontSize: 10 }} axisLine={false} tickLine={false} />
            <Tooltip content={<CustomTooltip />} />
            <Line dataKey="value" name={widget.metricLabel} stroke={C.lime} strokeWidth={2.2} dot={{ r: 2.5 }} />
          </LineChart>
        ) : widget.chartType === "area" ? (
          <AreaChart data={widget.series} margin={{ left: -18, right: 8, top: 4 }}>
            <defs><linearGradient id={`cw-${widget.id}`} x1="0" y1="0" x2="0" y2="1"><stop offset="0%" stopColor={C.violet} stopOpacity={0.4} /><stop offset="100%" stopColor={C.violet} stopOpacity={0} /></linearGradient></defs>
            <CartesianGrid stroke="rgba(255,255,255,0.05)" vertical={false} />
            <XAxis dataKey="month" tick={{ fill: C.textFaint, fontSize: 10 }} axisLine={{ stroke: C.border }} tickLine={false} />
            <YAxis tick={{ fill: C.textFaint, fontSize: 10 }} axisLine={false} tickLine={false} />
            <Tooltip content={<CustomTooltip />} />
            <Area dataKey="value" name={widget.metricLabel} stroke={C.violet} fill={`url(#cw-${widget.id})`} strokeWidth={2.2} />
          </AreaChart>
        ) : widget.chartType === "pie" ? (
          <PieChart>
            <Pie data={widget.pieData} dataKey="value" nameKey="name" innerRadius={38} outerRadius={64} paddingAngle={3}>
              {widget.pieData.map((d, i) => (<Cell key={i} fill={d.color} stroke={C.panelSolid} strokeWidth={2} />))}
            </Pie>
            <Tooltip content={<CustomTooltip />} />
            <Legend layout="vertical" align="right" verticalAlign="middle" wrapperStyle={{ fontSize: 10, color: C.textDim }} />
          </PieChart>
        ) : (
          <BarChart data={widget.series} margin={{ left: -18, right: 8, top: 4 }}>
            <CartesianGrid stroke="rgba(255,255,255,0.05)" vertical={false} />
            <XAxis dataKey="month" tick={{ fill: C.textFaint, fontSize: 10 }} axisLine={{ stroke: C.border }} tickLine={false} />
            <YAxis tick={{ fill: C.textFaint, fontSize: 10 }} axisLine={false} tickLine={false} />
            <Tooltip content={<CustomTooltip />} />
            <Bar dataKey="value" name={widget.metricLabel} fill={C.teal} radius={[4, 4, 0, 0]} />
          </BarChart>
        )}
      </ResponsiveContainer>
    </div>
  );
}

function AlertRow({ a, onResolve, onOpen }) {
  return (
    <div onClick={() => onOpen(a)} style={{ display: "flex", gap: 10, padding: "10px 4px", borderBottom: `1px solid rgba(255,255,255,0.05)`, cursor: "pointer", borderRadius: 8 }} className="alertrow">
      <div style={{ width: 6, height: 6, borderRadius: 99, background: SEV_COLOR[a.sev], marginTop: 6, flexShrink: 0, boxShadow: `0 0 8px ${SEV_COLOR[a.sev]}` }} />
      <div style={{ flex: 1, minWidth: 0 }}>
        <div style={{ display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap" }}>
          <span style={{ fontSize: 10.5, fontWeight: 700, color: SEV_COLOR[a.sev], textTransform: "uppercase", letterSpacing: 0.4 }}>{a.cat}</span>
          <span style={{ fontSize: 10.5, color: C.textFaint, display: "flex", alignItems: "center", gap: 3 }}><MapPin size={10} />{a.city}</span>
          <span style={{ fontSize: 10.5, color: C.textFaint }}>· {a.time}</span>
        </div>
        <div style={{ fontSize: 13, color: C.text, marginTop: 3, lineHeight: 1.4 }}>{a.text}</div>
      </div>
      <div style={{ display: "flex", gap: 6, flexShrink: 0 }} onClick={(e) => e.stopPropagation()}>
        <button onClick={() => onResolve(a.id, "approve")} title="Approve" style={{ width: 26, height: 26, borderRadius: 7, border: `1px solid ${C.border}`, background: C.limeSoft, color: C.lime, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center" }}><Check size={13} /></button>
        <button onClick={() => onResolve(a.id, "dismiss")} title="Dismiss" style={{ width: 26, height: 26, borderRadius: 7, border: `1px solid ${C.border}`, background: "transparent", color: C.textDim, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center" }}><X size={13} /></button>
      </div>
    </div>
  );
}

/* ---- generic searchable / highlightable entity table ---- */
function EntityTable({ columns, rows, highlightId, emptyLabel = "No records.", onRowClick }) {
  return (
    <div style={{ overflowX: "auto" }}>
      <table style={{ width: "100%", borderCollapse: "collapse", marginTop: 4 }}>
        <thead>
          <tr style={{ borderBottom: `1px solid ${C.border}` }}>
            {columns.map((c) => (<th key={c.key} style={{ textAlign: "left", padding: "10px 12px", fontSize: 10.5, color: C.textFaint, fontWeight: 700, letterSpacing: 0.4, textTransform: "uppercase", whiteSpace: "nowrap" }}>{c.label}</th>))}
          </tr>
        </thead>
        <tbody>
          {rows.map((r) => {
            const isHi = highlightId && r.id === highlightId;
            return (
              <tr
                key={r.id}
                onClick={() => onRowClick && onRowClick(r)}
                ref={(el) => { if (isHi && el) el.scrollIntoView({ behavior: "smooth", block: "center" }); }}
                className={isHi ? "rowhighlight" : "rowhover"}
                style={{ borderBottom: `1px solid rgba(255,255,255,0.04)`, borderLeft: isHi ? `2px solid ${C.lime}` : "2px solid transparent", cursor: onRowClick ? "pointer" : "default" }}
              >
                {columns.map((c) => (<td key={c.key} style={{ padding: "10px 12px", fontSize: 12.5, color: C.text }}>{c.render ? c.render(r) : r[c.key]}</td>))}
              </tr>
            );
          })}
          {rows.length === 0 && (<tr><td colSpan={columns.length} style={{ textAlign: "center", padding: 26, color: C.textFaint, fontSize: 13 }}>{emptyLabel}</td></tr>)}
        </tbody>
      </table>
    </div>
  );
}

/* ---- detail row helpers ---- */
function KV({ label, value }) {
  return (
    <div>
      <div style={{ fontSize: 10, color: C.textFaint, textTransform: "uppercase", letterSpacing: 0.4, marginBottom: 3 }}>{label}</div>
      <div style={{ fontSize: 13, color: C.text, fontFamily: FM }}>{value}</div>
    </div>
  );
}
function DetailSection({ title, children }) {
  return (
    <div style={{ marginTop: 16 }}>
      <div style={{ fontSize: 11, fontWeight: 700, color: C.textFaint, textTransform: "uppercase", letterSpacing: 0.5, marginBottom: 8 }}>{title}</div>
      {children}
    </div>
  );
}
const DOC_STATUS_COLOR = { Verified: C.lime, Missing: C.red, Unclear: C.amber, Rejected: C.red, Expired: C.textFaint };

/* ---- rich, per-entity detail modal ---- */
function DetailModal({ item, onClose }) {
  if (!item) return null;
  const { kind, data: r } = item;

  const iconMap = { rider: Users, bike: Bike, lead: UserPlus, surrender: RotateCcw };
  const colorMap = { rider: C.blue, bike: C.violet, lead: C.teal, surrender: C.amber };
  const Icon = iconMap[kind];
  const titleMap = { rider: r.name, bike: r.id, lead: r.name, surrender: r.id };
  const statusBadge = {
    rider: <Badge label={r.status} color={RIDER_STATUS_COLOR[r.status]} />,
    bike: <Badge label={r.status} color={BIKE_STATUS_COLOR[r.status]} />,
    lead: <Badge label={r.stage} color={LEAD_STAGE_COLOR[r.stage]} />,
    surrender: <Badge label={r.status} color={SURRENDER_STATUS_COLOR[r.status]} />,
  }[kind];

  return (
    <div style={{ position: "fixed", inset: 0, zIndex: 42, display: "flex", alignItems: "center", justifyContent: "center", background: "rgba(0,0,0,0.55)", padding: 20 }} onClick={onClose}>
      <div onClick={(e) => e.stopPropagation()} style={{ ...glass, background: "rgba(13,22,19,0.95)", borderRadius: 18, padding: 24, width: 560, maxWidth: "94vw", maxHeight: "86vh", overflowY: "auto", animation: "modalIn .2s ease" }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 4 }}>
          <div style={{ display: "flex", gap: 10, alignItems: "center" }}>
            <div style={{ width: 36, height: 36, borderRadius: 10, background: `${colorMap[kind]}22`, border: `1px solid ${colorMap[kind]}33`, display: "flex", alignItems: "center", justifyContent: "center" }}>
              <Icon size={17} color={colorMap[kind]} />
            </div>
            <div>
              <div style={{ fontFamily: FD, fontSize: 16, fontWeight: 600 }}>{titleMap[kind]}</div>
              <div style={{ fontSize: 11, color: C.textFaint, fontFamily: FM }}>{r.id}</div>
            </div>
          </div>
          <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
            {statusBadge}
            <button onClick={onClose} style={{ width: 28, height: 28, borderRadius: 8, border: `1px solid ${C.border}`, background: "transparent", color: C.textDim, cursor: "pointer" }}><X size={14} /></button>
          </div>
        </div>

        {kind === "rider" && <RiderDetailBody r={r} />}
        {kind === "bike" && <BikeDetailBody r={r} />}
        {kind === "lead" && <LeadDetailBody r={r} />}
        {kind === "surrender" && <SurrenderDetailBody r={r} />}
      </div>
    </div>
  );
}

function RiderDetailBody({ r }) {
  const payStatus = paymentStatusOf(r);
  return (
    <>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(4, minmax(0,1fr))", gap: 12, marginTop: 18, padding: 14, background: "rgba(255,255,255,0.03)", border: `1px solid ${C.border}`, borderRadius: 12 }}>
        <KV label="City" value={r.city} />
        <KV label="Joined" value={r.joined} />
        <KV label="Bike assigned" value={r.bikeId} />
        <KV label="Risk score" value={r.score} />
      </div>

      {r.kycStatus !== "Verified" && (
        <DetailSection title={`Why KYC is ${r.kycStatus.toLowerCase()}`}>
          <div style={{ background: C.amberSoft, border: `1px solid rgba(255,182,72,0.3)`, borderRadius: 10, padding: 12, fontSize: 12.5, color: C.text, lineHeight: 1.6 }}>{r.kycNote}</div>
        </DetailSection>
      )}

      <DetailSection title="Documents submitted">
        <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
          {r.kycDocs.map((d, i) => (
            <div key={i} style={{ display: "flex", alignItems: "center", justifyContent: "space-between", padding: "7px 10px", background: "rgba(255,255,255,0.03)", border: `1px solid ${C.border}`, borderRadius: 8 }}>
              <span style={{ fontSize: 12.5, color: C.text }}>{d.d}</span>
              <Badge label={d.s} color={DOC_STATUS_COLOR[d.s]} />
            </div>
          ))}
        </div>
      </DetailSection>

      <DetailSection title="Payment status">
        <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: r.payHistory.length ? 8 : 0 }}>
          <Badge label={payStatus} color={PAY_STATUS_COLOR[payStatus]} />
          {r.dues > 0 && <span style={{ fontFamily: FM, fontSize: 13, color: C.red }}>₹{r.dues} outstanding</span>}
        </div>
        {r.payHistory.length > 0 && (
          <div style={{ display: "flex", flexDirection: "column", gap: 5 }}>
            {r.payHistory.map((p, i) => (
              <div key={i} style={{ display: "flex", justifyContent: "space-between", fontSize: 12, padding: "6px 10px", background: "rgba(255,255,255,0.03)", borderRadius: 8 }}>
                <span style={{ color: C.textFaint }}>{p.date}</span>
                <span style={{ color: C.textDim }}>{p.note}</span>
                <span style={{ fontFamily: FM, color: p.amt > 0 ? C.lime : C.red }}>{p.amt > 0 ? `₹${p.amt}` : "—"}</span>
              </div>
            ))}
          </div>
        )}
      </DetailSection>

      <DetailSection title="AI recommendation">
        <div style={{ fontSize: 12.5, color: C.textDim, lineHeight: 1.6, display: "flex", gap: 8 }}><Sparkles size={14} color={C.violet} style={{ flexShrink: 0, marginTop: 2 }} />{r.aiNote}</div>
      </DetailSection>
    </>
  );
}

function BikeDetailBody({ r }) {
  return (
    <>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(4, minmax(0,1fr))", gap: 12, marginTop: 18, padding: 14, background: "rgba(255,255,255,0.03)", border: `1px solid ${C.border}`, borderRadius: 12 }}>
        <KV label="Model" value={r.model} />
        <KV label="City" value={r.city} />
        <KV label="Assigned rider" value={r.rider} />
        <KV label="Last service" value={r.lastService} />
      </div>

      <DetailSection title="Battery health">
        <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
          <Battery pct={r.battery} color={r.battery > 50 ? C.lime : r.battery > 25 ? C.amber : C.red} w={60} />
          <span style={{ fontFamily: FM, fontSize: 14, color: C.text }}>{r.battery}%</span>
        </div>
      </DetailSection>

      {r.alertNote && (
        <DetailSection title={`Why status is ${r.status.toLowerCase()}`}>
          <div style={{ background: C.redSoft, border: `1px solid rgba(255,107,107,0.3)`, borderRadius: 10, padding: 12, fontSize: 12.5, color: C.text, lineHeight: 1.6 }}>{r.alertNote}</div>
        </DetailSection>
      )}

      <DetailSection title="Service log">
        <div style={{ display: "flex", flexDirection: "column", gap: 5 }}>
          {r.serviceLog.map((s, i) => (
            <div key={i} style={{ display: "flex", gap: 10, fontSize: 12, padding: "7px 10px", background: "rgba(255,255,255,0.03)", borderRadius: 8 }}>
              <span style={{ color: C.textFaint, flexShrink: 0 }}>{s.date}</span>
              <span style={{ color: C.textDim }}>{s.note}</span>
            </div>
          ))}
        </div>
      </DetailSection>
    </>
  );
}

function LeadDetailBody({ r }) {
  return (
    <>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(4, minmax(0,1fr))", gap: 12, marginTop: 18, padding: 14, background: "rgba(255,255,255,0.03)", border: `1px solid ${C.border}`, borderRadius: 12 }}>
        <KV label="City" value={r.city} />
        <KV label="Source" value={r.source} />
        <KV label="AI score" value={`${r.aiScore}/100`} />
        <KV label="Last contact" value={r.lastContact} />
      </div>

      <DetailSection title="Contact">
        <div style={{ display: "flex", gap: 18, fontSize: 12.5, color: C.textDim }}>
          <span>{r.phone}</span>
          {r.email !== "—" && <span>{r.email}</span>}
        </div>
      </DetailSection>

      <DetailSection title="Engagement history">
        <div style={{ display: "flex", flexDirection: "column", gap: 5 }}>
          {r.engagement.map((e, i) => (
            <div key={i} style={{ display: "flex", gap: 10, fontSize: 12, padding: "7px 10px", background: "rgba(255,255,255,0.03)", borderRadius: 8 }}>
              <span style={{ color: C.textFaint, flexShrink: 0 }}>{e.date}</span>
              <span style={{ color: C.teal, flexShrink: 0 }}>{e.ch}</span>
              <span style={{ color: C.textDim }}>{e.note}</span>
            </div>
          ))}
        </div>
      </DetailSection>

      <DetailSection title="AI-recommended next action">
        <div style={{ fontSize: 12.5, color: C.textDim, lineHeight: 1.6, display: "flex", gap: 8 }}><Sparkles size={14} color={C.violet} style={{ flexShrink: 0, marginTop: 2 }} />{r.nextAction}</div>
      </DetailSection>
    </>
  );
}

function SurrenderDetailBody({ r }) {
  return (
    <>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(4, minmax(0,1fr))", gap: 12, marginTop: 18, padding: 14, background: "rgba(255,255,255,0.03)", border: `1px solid ${C.border}`, borderRadius: 12 }}>
        <KV label="Rider" value={r.rider} />
        <KV label="Bike" value={r.bike} />
        <KV label="City" value={r.city} />
        <KV label="Reason" value={r.reason} />
      </div>

      <DetailSection title="Timeline">
        <div style={{ display: "flex", flexDirection: "column", gap: 0 }}>
          {r.timeline.map((t, i) => (
            <div key={i} style={{ display: "flex", gap: 10, alignItems: "center", padding: "7px 0" }}>
              <div style={{ width: 8, height: 8, borderRadius: 99, background: i === r.timeline.length - 1 ? C.lime : C.textFaint, flexShrink: 0 }} />
              <span style={{ fontSize: 12.5, color: C.text, flex: 1 }}>{t.stage}</span>
              <span style={{ fontSize: 11, color: C.textFaint, fontFamily: FM }}>{t.date}</span>
            </div>
          ))}
        </div>
      </DetailSection>

      <DetailSection title="Inspection notes">
        <div style={{ fontSize: 12.5, color: C.textDim, lineHeight: 1.6 }}>{r.inspectionNote}</div>
      </DetailSection>
    </>
  );
}

/* ============================= NAV ============================= */
const NAV = [
  { id: "overview", label: "Overview", icon: LayoutDashboard },
  { id: "leads", label: "Leads & conversion", icon: UserPlus },
  { id: "onboarding", label: "Onboarding & KYC", icon: ShieldCheck },
  { id: "riders", label: "Rider directory", icon: Users },
  { id: "payments", label: "Payments & collections", icon: Wallet },
  { id: "fleet", label: "Fleet & IoT", icon: Bike },
  { id: "surrender", label: "Surrender cycle", icon: RotateCcw },
  { id: "insights", label: "Business insights", icon: BarChart3 },
  { id: "library", label: "Report library", icon: BookOpen },
  { id: "compare", label: "Why switch", icon: Scale },
];

/* ============================= BACKGROUND ============================= */
function AmbientBackground() {
  const orb = (top, left, size, color) => ({ position: "absolute", top, left, width: size, height: size, borderRadius: "50%", background: color, filter: "blur(90px)", opacity: 0.22 });
  return (
    <div style={{ position: "fixed", inset: 0, zIndex: 0, overflow: "hidden", pointerEvents: "none" }}>
      <div style={orb("-8%", "8%", 460, C.lime)} />
      <div style={orb("30%", "70%", 420, C.violet)} />
      <div style={orb("70%", "15%", 460, C.teal)} />
      <div style={orb("5%", "55%", 320, C.blue)} />
      <div style={{ position: "absolute", inset: 0, backgroundImage: "radial-gradient(circle at 1px 1px, rgba(255,255,255,0.035) 1px, transparent 0)", backgroundSize: "26px 26px" }} />
    </div>
  );
}

/* ---- moving cycle strip, sits inside topbar ---- */
function CycleStrip({ cyclesOnline }) {
  return (
    <div style={{ display: "flex", alignItems: "center", gap: 14, marginBottom: 10 }}>
      <span style={{ fontSize: 9.5, color: C.textFaint, letterSpacing: 0.6, textTransform: "uppercase", flexShrink: 0, fontWeight: 700 }}>Live on road</span>
      <div style={{ position: "relative", flex: 1, height: 16, overflow: "hidden" }}>
        <div style={{ position: "absolute", top: "50%", left: 0, right: 0, height: 1, background: "repeating-linear-gradient(90deg, rgba(255,255,255,0.18) 0 7px, transparent 7px 15px)" }} />
        <div style={{ position: "absolute", top: "50%", marginTop: -7, animation: "rideAcross 7s linear infinite" }}>
          <Bike size={14} color={C.lime} strokeWidth={2.2} />
        </div>
        <div style={{ position: "absolute", top: "50%", marginTop: -7, animation: "rideAcross 7s linear infinite 3.5s" }}>
          <Bike size={14} color={C.teal} strokeWidth={2.2} />
        </div>
      </div>
      <span style={{ fontSize: 10.5, color: C.textDim, fontFamily: FM, flexShrink: 0 }}>{fmtNum(cyclesOnline)} cycles reporting</span>
    </div>
  );
}

/* ---- Sparky floating AI agent ---- */
const SPARKY_GREETING = { role: "assistant", text: "Hi, I'm Sparky ⚡ Ask me for any number — e.g. \"active bikes in Kolkata\" — and I'll answer and save it to your library. Say \"generate report\" any time to download your insights (add \"as excel\", \"as csv\", or \"as pdf/word\" to choose the format), or \"create a widget for sales\" to add a live chart to your dashboard." };

function Sparky({ open, onToggle, messages, setMessages, viewingReport, onNewChat, onGenerate, onAddWidget, widgets, onRemoveWidget, onClearWidgets }) {
  const [input, setInput] = useState("");
  const scrollRef = useRef(null);

  useEffect(() => { if (scrollRef.current) scrollRef.current.scrollTop = scrollRef.current.scrollHeight; }, [messages, open]);

  const send = () => {
    const text = input.trim();
    if (!text) return;
    const q = text.toLowerCase();

    const deleteWidgetIntent = /\bwidget/.test(q) && /\b(delete|remove|clear|drop)\b/.test(q);
    if (deleteWidgetIntent) {
      let reply;
      if (widgets.length === 0) {
        reply = "You don't have any custom widgets yet — create one first, like \"create a bar widget for leads in Mumbai\".";
      } else if (/\ball\b/.test(q)) {
        onClearWidgets();
        reply = `🗑️ Removed all ${widgets.length} custom widget${widgets.length === 1 ? "" : "s"} from your dashboard.`;
      } else {
        const last = widgets[widgets.length - 1];
        onRemoveWidget(last.id);
        reply = `🗑️ Removed "${last.title}" from your dashboard.`;
      }
      setMessages((m) => [...m, { role: "user", text }, { role: "assistant", text: reply }]);
      setInput("");
      return;
    }

    const docWordsPresent = /\b(csv|excel|xlsx|spreadsheet|pdf|word|docx?|report|file|document)\b/.test(q);
    const entityCategory = detectEntityCategory(q);
    const cityMatch = CITIES.find((c) => q.includes(c.toLowerCase())) || null;
    const metricReport = buildReport(text);

    // Any question about overdue riders / KYC pending-rejected-expired / immobilization-eligible riders /
    // bikes in maintenance or immobilized ALWAYS pulls the full underlying records automatically —
    // not just the headline count — whether or not a file format was explicitly requested.
    if (entityCategory) {
      let docType = docWordsPresent ? detectDocType(q) : "csv";
      if (docType === "txt") docType = "csv";
      const listDoc = buildListDoc(entityCategory, cityMatch, docType);
      const replyText = docWordsPresent || !metricReport.matched ? listDoc.summary : metricReport.content;
      if (docWordsPresent && listDoc.matchedList) downloadReportDoc(listDoc);
      setMessages((m) => [...m, { role: "user", text }, { role: "assistant", text: replyText, doc: listDoc.matchedList ? listDoc : null, query: text }]);
      setInput("");
      if (listDoc.matchedList) onGenerate(text, replyText, listDoc);
      return;
    }

    const widgetIntent = /\b(widget|chart|graph|tile|visuali[sz]ation)\b/.test(q) && /\b(create|make|generate|add|build|show me a)\b/.test(q);
    if (widgetIntent) {
      const widget = buildWidgetSpec(text);
      onAddWidget(widget);
      const reply = `✅ Added "${widget.title}" to your Overview dashboard as a ${widget.chartType} widget.${widget.note ? " " + widget.note : ""}`;
      setMessages((m) => [...m, { role: "user", text }, { role: "assistant", text: reply }]);
      setInput("");
      return;
    }

    if (docWordsPresent) {
      const docType = detectDocType(q);
      let doc;
      if (metricReport.matched) doc = buildSingleMetricDoc(text, metricReport.content, docType);
      else {
        const qa = compileSessionQA(messages);
        doc = qa.length > 0 ? buildSessionDoc(qa, docType) : buildSnapshotDoc(docType);
      }
      downloadReportDoc(doc);
      setMessages((m) => [...m, { role: "user", text }, { role: "assistant", text: doc.summary, doc, query: metricReport.matched ? text : null }]);
      setInput("");
      onGenerate(text, doc.summary, doc);
      return;
    }

    // default: plain answer — always attach a redownloadable doc + widget-able query, no phrasing required
    const doc = metricReport.matched ? buildSingleMetricDoc(text, metricReport.content, "txt") : null;
    setMessages((m) => [...m, { role: "user", text }, { role: "assistant", text: metricReport.content, doc, query: metricReport.matched ? text : null }]);
    setInput("");
    if (metricReport.matched) onGenerate(text, metricReport.content, doc);
  };

  return (
    <>
      <button
        onClick={onToggle}
        style={{
          position: "fixed", bottom: 26, right: 26, zIndex: 45, width: 56, height: 56, borderRadius: 99,
          background: `linear-gradient(135deg, ${C.lime}, ${C.teal})`, border: "none", cursor: "pointer",
          display: "flex", alignItems: "center", justifyContent: "center",
          boxShadow: `0 8px 30px rgba(198,255,77,0.35), 0 0 0 6px rgba(198,255,77,0.08)`,
        }}
        title="Ask Sparky"
      >
        {open ? <X size={22} color={C.bg} strokeWidth={2.5} /> : <Bot size={24} color={C.bg} strokeWidth={2.2} />}
      </button>

      {open && (
        <div style={{ position: "fixed", bottom: 92, right: 26, zIndex: 45, width: 340, maxWidth: "88vw", ...glass, background: "rgba(12,20,17,0.94)", borderRadius: 18, display: "flex", flexDirection: "column", maxHeight: 460, animation: "modalIn .18s ease" }}>
          <div style={{ display: "flex", alignItems: "center", gap: 9, padding: "14px 16px", borderBottom: `1px solid ${C.border}` }}>
            <div style={{ width: 30, height: 30, borderRadius: 9, background: `linear-gradient(135deg, ${C.lime}, ${C.teal})`, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
              <Bot size={16} color={C.bg} strokeWidth={2.2} />
            </div>
            <div style={{ flex: 1, minWidth: 0 }}>
              <div style={{ fontFamily: FD, fontSize: 13.5, fontWeight: 600 }}>Sparky</div>
              <div style={{ fontSize: 10, color: C.textFaint }}>{viewingReport ? "Viewing a saved report" : "AI insights agent · reads live dashboard data"}</div>
            </div>
            {viewingReport && (
              <button onClick={onNewChat} title="Start a new chat" style={{ fontSize: 10.5, fontWeight: 600, color: C.lime, background: C.limeSoft, border: `1px solid rgba(198,255,77,0.3)`, borderRadius: 999, padding: "5px 9px", cursor: "pointer", flexShrink: 0 }}>New chat</button>
            )}
          </div>
          <div ref={scrollRef} style={{ flex: 1, overflowY: "auto", padding: "12px 14px", display: "flex", flexDirection: "column", gap: 10 }}>
            {messages.map((m, i) => (
              <div key={i} style={{ display: "flex", flexDirection: "column", gap: 5, alignItems: m.role === "user" ? "flex-end" : "flex-start", maxWidth: "92%", alignSelf: m.role === "user" ? "flex-end" : "flex-start" }}>
                <div style={{ background: m.role === "user" ? C.limeSoft : "rgba(255,255,255,0.05)", border: `1px solid ${m.role === "user" ? "rgba(198,255,77,0.3)" : C.border}`, borderRadius: 12, padding: "8px 11px", fontSize: 12.5, color: C.text, lineHeight: 1.5 }}>
                  {m.text}
                </div>
                {m.role === "assistant" && (m.doc || m.query) && (
                  <div style={{ display: "flex", flexDirection: "column", gap: 6, width: "100%" }}>
                    {m.doc && <FileChip doc={m.doc} />}
                    {m.query && (
                      <button onClick={() => onAddWidget(buildWidgetSpec(m.query))} style={{ alignSelf: "flex-start", display: "flex", alignItems: "center", gap: 4, fontSize: 10.5, fontWeight: 600, color: C.violet, background: C.violetSoft, border: `1px solid rgba(180,156,255,0.3)`, borderRadius: 999, padding: "4px 9px", cursor: "pointer" }}>
                        <BarChart3 size={10} /> Add as widget
                      </button>
                    )}
                  </div>
                )}
              </div>
            ))}
          </div>
          <div style={{ display: "flex", gap: 8, padding: 12, borderTop: `1px solid ${C.border}` }}>
            <input
              value={input}
              onChange={(e) => setInput(e.target.value)}
              onKeyDown={(e) => { if (e.key === "Enter") send(); }}
              placeholder="Ask about bikes, leads, revenue…"
              style={{ flex: 1, background: "rgba(255,255,255,0.04)", border: `1px solid ${C.border}`, borderRadius: 9, padding: "8px 11px", color: C.text, fontSize: 12.5, outline: "none" }}
            />
            <button onClick={send} style={{ width: 36, height: 36, borderRadius: 9, border: "none", background: C.lime, color: C.bg, display: "flex", alignItems: "center", justifyContent: "center", cursor: "pointer", flexShrink: 0 }}><Send size={14} /></button>
          </div>
        </div>
      )}
    </>
  );
}

/* ============================= MAIN ============================= */
export default function SparkrideCommandCenter() {
  const [tab, setTab] = useState("overview");
  const [city, setCity] = useState("All");
  const [alerts, setAlerts] = useState(ALERTS_SEED);
  const [pulse, setPulse] = useState({ onTrip: 612, callsLive: 14, msgsToday: 1284, cyclesOnline: 868 });
  const [toast, setToast] = useState(null);
  const [drawerOpen, setDrawerOpen] = useState(false);
  const [paletteOpen, setPaletteOpen] = useState(false);
  const [paletteQuery, setPaletteQuery] = useState("");
  const [modalAlert, setModalAlert] = useState(null);
  const [feed, setFeed] = useState(AGENT_EVENTS.map((e, i) => ({ ...e, id: i, time: "just now" })));
  const [exportOpen, setExportOpen] = useState(false);
  const [monthRange, setMonthRange] = useState(6);
  const [monthMenuOpen, setMonthMenuOpen] = useState(false);
  const [chartMode, setChartMode] = useState("Composed");
  const [highlight, setHighlight] = useState({ tab: null, id: null });
  const [reports, setReports] = useState([]);
  const [detailItem, setDetailItem] = useState(null);
  const [sparkyOpen, setSparkyOpen] = useState(false);
  const [sparkyMessages, setSparkyMessages] = useState([SPARKY_GREETING]);
  const [viewingReportId, setViewingReportId] = useState(null);
  const [customWidgets, setCustomWidgets] = useState([]);
  const feedIdRef = useRef(100);
  const reportIdRef = useRef(1);
  const widgetIdRef = useRef(1);

  useEffect(() => {
    const t = setInterval(() => {
      setPulse((p) => ({
        onTrip: Math.max(560, p.onTrip + Math.round((Math.random() - 0.5) * 6)),
        callsLive: Math.max(3, p.callsLive + Math.round((Math.random() - 0.5) * 2)),
        msgsToday: p.msgsToday + Math.round(Math.random() * 4),
        cyclesOnline: Math.max(800, p.cyclesOnline + Math.round((Math.random() - 0.5) * 4)),
      }));
    }, 2200);
    return () => clearInterval(t);
  }, []);

  useEffect(() => {
    const t = setInterval(() => {
      const src = AGENT_EVENTS[Math.floor(Math.random() * AGENT_EVENTS.length)];
      feedIdRef.current += 1;
      setFeed((f) => [{ ...src, id: feedIdRef.current, time: "just now" }, ...f.slice(0, 7)]);
    }, 5200);
    return () => clearInterval(t);
  }, []);

  useEffect(() => {
    if (!toast) return;
    const t = setTimeout(() => setToast(null), 2400);
    return () => clearTimeout(t);
  }, [toast]);

  useEffect(() => {
    if (!highlight.id) return;
    const t = setTimeout(() => setHighlight({ tab: null, id: null }), 4500);
    return () => clearTimeout(t);
  }, [highlight]);

  useEffect(() => {
    function onKey(e) {
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === "k") { e.preventDefault(); setPaletteOpen(true); }
      if (e.key === "Escape") { setPaletteOpen(false); setModalAlert(null); setDrawerOpen(false); setMonthMenuOpen(false); setExportOpen(false); setDetailItem(null); }
    }
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, []);

  const resolveAlert = (id, action) => {
    setAlerts((a) => a.filter((x) => x.id !== id));
    setModalAlert(null);
    setToast(action === "approve" ? "Alert approved and logged to audit trail" : "Alert dismissed");
  };

  const generateReport = (query, content, doc) => {
    reportIdRef.current += 1;
    const r = { id: reportIdRef.current, query, content, createdAt: "just now", doc };
    setReports((prev) => [r, ...prev]);
    setToast("Report generated and saved to library");
  };
  const deleteReport = (id) => setReports((prev) => prev.filter((r) => r.id !== id));
  const openDetail = (kind, data) => setDetailItem({ kind, data });

  const toggleSparky = () => {
    setSparkyOpen((o) => {
      const next = !o;
      if (!next) { setSparkyMessages([SPARKY_GREETING]); setViewingReportId(null); }
      return next;
    });
  };
  const startNewSparkyChat = () => { setSparkyMessages([SPARKY_GREETING]); setViewingReportId(null); };
  const openReportInSparky = (report) => {
    setSparkyMessages([SPARKY_GREETING, { role: "user", text: report.query }, { role: "assistant", text: report.content }]);
    setViewingReportId(report.id);
    setSparkyOpen(true);
  };
  const addWidget = (spec) => {
    widgetIdRef.current += 1;
    setCustomWidgets((w) => [...w, { ...spec, id: widgetIdRef.current }]);
    setToast("Widget added to your Overview dashboard");
  };
  const removeWidget = (id) => setCustomWidgets((w) => w.filter((x) => x.id !== id));

  const cityLabel = city === "All" ? "All cities" : city;
  const leadsSeries = useMemo(() => sumSeries(RAW.leads, city, monthRange), [city, monthRange]);
  const onboardedSeries = useMemo(() => sumSeries(RAW.onboarded, city, monthRange), [city, monthRange]);
  const revenueSeries = useMemo(() => sumSeries(RAW.revenue, city, monthRange), [city, monthRange]);
  const overdueSeries = useMemo(() => sumSeries(RAW.overdue, city, monthRange), [city, monthRange]);
  const utilSeries = useMemo(() => {
    const cs = city === "All" ? CITIES : [city];
    const start = MONTHS.length - monthRange;
    return MONTHS.slice(start).map((m, i) => Math.round(cs.reduce((s, c) => s + RAW.utilization[c][start + i], 0) / cs.length));
  }, [city, monthRange]);
  const visibleMonths = useMemo(() => MONTHS.slice(MONTHS.length - monthRange), [monthRange]);

  const trendData = visibleMonths.map((m, i) => ({ month: m, leads: leadsSeries[i], onboarded: onboardedSeries[i], revenue: revenueSeries[i], overdue: overdueSeries[i], util: utilSeries[i] }));

  const fleet = fleetAgg(city);
  const funnel = funnelAgg(city);
  const latestLeads = leadsSeries[leadsSeries.length - 1];
  const latestOnboarded = onboardedSeries[onboardedSeries.length - 1];
  const conversionRate = ((latestOnboarded / latestLeads) * 100).toFixed(1);
  const latestRevenue = revenueSeries[revenueSeries.length - 1];
  const latestOverdue = overdueSeries[overdueSeries.length - 1];
  const defaultRate = ((latestOverdue / latestRevenue) * 100).toFixed(1);
  const utilNow = utilSeries[utilSeries.length - 1];
  const filteredAlerts = alerts.filter((a) => city === "All" || a.city === city);

  const cityFilteredRiders = RIDERS.filter((r) => city === "All" || r.city === city);
  const cityFilteredBikes = BIKES.filter((r) => city === "All" || r.city === city);
  const cityFilteredLeads = LEADS_LIST.filter((r) => city === "All" || r.city === city);
  const cityFilteredSurrender = SURRENDER_REQUESTS.filter((r) => city === "All" || r.city === city);

  const paletteResults = useMemo(() => {
    const q = paletteQuery.trim().toLowerCase();
    const navMatches = NAV.filter((n) => n.label.toLowerCase().includes(q)).map((n) => ({ type: "nav", ...n }));
    if (!q) return navMatches;
    const riderMatches = RIDERS.filter((r) => r.name.toLowerCase().includes(q) || r.id.toLowerCase().includes(q)).slice(0, 4).map((r) => ({ type: "rider", ...r }));
    const bikeMatches = BIKES.filter((r) => r.id.toLowerCase().includes(q) || r.rider.toLowerCase().includes(q) || r.city.toLowerCase().includes(q)).slice(0, 4).map((r) => ({ type: "bike", ...r }));
    const leadMatches = LEADS_LIST.filter((r) => r.name.toLowerCase().includes(q) || r.id.toLowerCase().includes(q)).slice(0, 4).map((r) => ({ type: "lead", ...r }));
    const surrMatches = SURRENDER_REQUESTS.filter((r) => r.id.toLowerCase().includes(q) || r.rider.toLowerCase().includes(q)).slice(0, 3).map((r) => ({ type: "surrender", ...r }));
    return [...navMatches, ...riderMatches, ...bikeMatches, ...leadMatches, ...surrMatches];
  }, [paletteQuery]);

  const gotoResult = (r) => {
    if (r.type === "nav") { setTab(r.id); }
    else if (r.type === "rider") { setTab("riders"); setHighlight({ tab: "riders", id: r.id }); }
    else if (r.type === "bike") { setTab("fleet"); setHighlight({ tab: "fleet", id: r.id }); }
    else if (r.type === "lead") { setTab("leads"); setHighlight({ tab: "leads", id: r.id }); }
    else if (r.type === "surrender") { setTab("surrender"); setHighlight({ tab: "surrender", id: r.id }); }
    setPaletteOpen(false); setPaletteQuery("");
  };

  return (
    <div style={{ fontFamily: FB, background: C.bg, color: C.text, minHeight: "100vh", display: "flex", position: "relative" }}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@500;600;700&family=Inter:wght@400;500;600;700&family=JetBrains+Mono:wght@400;500;600&display=swap');
        * { box-sizing: border-box; }
        ::-webkit-scrollbar { width: 8px; height: 8px; }
        ::-webkit-scrollbar-thumb { background: rgba(255,255,255,0.12); border-radius: 4px; }
        ::-webkit-scrollbar-track { background: transparent; }
        .navitem { transition: all .15s; cursor: pointer; }
        .navitem:hover { background: rgba(255,255,255,0.05) !important; }
        .alertrow:hover { background: rgba(255,255,255,0.03); }
        .rowhover:hover { background: rgba(255,255,255,0.03); }
        .rowhighlight { background: rgba(198,255,77,0.1); animation: rowFlash 1.2s ease-in-out 2; }
        @keyframes rowFlash { 0%,100% { background: rgba(198,255,77,0.16); } 50% { background: rgba(198,255,77,0.05); } }
        @keyframes pulseDot { 0%,100%{opacity:1; box-shadow:0 0 0 0 rgba(198,255,77,0.5)} 50%{opacity:.6; box-shadow:0 0 0 4px rgba(198,255,77,0)} }
        @keyframes slideIn { from { transform: translateX(100%); } to { transform: translateX(0); } }
        @keyframes fadeUp { from { opacity: 0; transform: translateY(6px); } to { opacity: 1; transform: translateY(0); } }
        @keyframes modalIn { from { opacity: 0; transform: scale(0.96) translateY(8px); } to { opacity: 1; transform: scale(1) translateY(0); } }
        @keyframes rideAcross { from { left: -6%; } to { left: 104%; } }
        .feeditem { animation: fadeUp .4s ease; }
        input::placeholder { color: ${C.textFaint}; }
      `}</style>

      <AmbientBackground />

      {/* SIDEBAR */}
      <div style={{ width: 236, flexShrink: 0, ...glass, borderRadius: 0, borderTop: "none", borderBottom: "none", borderLeft: "none", padding: "20px 14px", display: "flex", flexDirection: "column", position: "sticky", top: 0, height: "100vh", zIndex: 5 }}>
        <div style={{ display: "flex", alignItems: "center", gap: 8, padding: "0 8px", marginBottom: 22 }}>
          <div style={{ width: 32, height: 32, borderRadius: 9, background: `linear-gradient(135deg, ${C.lime}, ${C.teal})`, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0, boxShadow: `0 0 20px ${C.limeSoft}` }}>
            <Zap size={17} color={C.bg} fill={C.bg} strokeWidth={0} />
          </div>
          <div>
            <div style={{ fontFamily: FD, fontWeight: 700, fontSize: 14.5, letterSpacing: 0.2, lineHeight: 1.1 }}>SPARKRIDE</div>
            <div style={{ fontSize: 9.5, color: C.textFaint, letterSpacing: 1.2, fontWeight: 600 }}>COMMAND CENTER</div>
          </div>
        </div>

        <button onClick={() => setPaletteOpen(true)} style={{ display: "flex", alignItems: "center", gap: 7, background: "rgba(255,255,255,0.04)", border: `1px solid ${C.border}`, borderRadius: 9, padding: "8px 10px", color: C.textFaint, fontSize: 12, cursor: "pointer", marginBottom: 16, width: "100%", overflow: "hidden" }}>
          <Search size={13} style={{ flexShrink: 0 }} />
          <span style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", flex: 1, textAlign: "left" }}>Search…</span>
          <span style={{ flexShrink: 0, fontSize: 10, border: `1px solid ${C.border}`, borderRadius: 4, padding: "1px 5px", fontFamily: FM }}>⌘K</span>
        </button>

        <div style={{ display: "flex", flexDirection: "column", gap: 2, overflowY: "auto" }}>
          {NAV.map((n) => {
            const Icon = n.icon; const active = tab === n.id;
            return (
              <div key={n.id} className="navitem" onClick={() => setTab(n.id)} style={{ display: "flex", alignItems: "center", gap: 10, padding: "9px 10px", borderRadius: 9, background: active ? C.limeSoft : "transparent", color: active ? C.lime : C.textDim, fontSize: 13, fontWeight: active ? 600 : 500, border: active ? `1px solid rgba(198,255,77,0.25)` : "1px solid transparent" }}>
                <Icon size={16} strokeWidth={2} />{n.label}
                {n.id === "library" && reports.length > 0 && <span style={{ marginLeft: "auto", fontSize: 10, fontFamily: FM, color: C.lime, background: C.limeSoft, borderRadius: 999, padding: "1px 6px" }}>{reports.length}</span>}
              </div>
            );
          })}
        </div>

        <div style={{ marginTop: "auto", padding: 12, borderRadius: 12, ...glass }}>
          <div style={{ display: "flex", alignItems: "center", gap: 6, marginBottom: 6 }}>
            <div style={{ width: 7, height: 7, borderRadius: 99, background: C.lime, animation: "pulseDot 1.6s infinite" }} />
            <span style={{ fontSize: 11, fontWeight: 600, color: C.text }}>6 AI agents live</span>
          </div>
          <div style={{ fontSize: 10.5, color: C.textFaint, lineHeight: 1.5 }}>Lead · Onboarding · Payments · Fleet · Surrender · Insights — orchestrated end to end.</div>
        </div>
      </div>

      {/* MAIN */}
      <div style={{ flex: 1, minWidth: 0, position: "relative", zIndex: 2 }}>
        {/* TOPBAR */}
        <div style={{ position: "sticky", top: 0, zIndex: 10, background: "rgba(7,12,10,0.72)", backdropFilter: "blur(16px)", borderBottom: `1px solid ${C.border}`, padding: "12px 26px 14px" }}>
          <CycleStrip cyclesOnline={pulse.cyclesOnline} />
          <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 12 }}>
            <div>
              <div style={{ fontFamily: FD, fontSize: 19, fontWeight: 600 }}>{NAV.find((n) => n.id === tab).label}</div>
              <div style={{ fontSize: 12, color: C.textFaint, marginTop: 1 }}>{cityLabel} · Mar – Aug 2026 · updated live</div>
            </div>
            <div style={{ display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap" }}>
              <div style={{ display: "flex", gap: 6 }}>
                <Pill active={city === "All"} color={C.lime} bg={C.limeSoft} onClick={() => setCity("All")}>All cities</Pill>
                {CITIES.map((c) => (<Pill key={c} active={city === c} color={C.lime} bg={C.limeSoft} onClick={() => setCity(c)}>{c}</Pill>))}
              </div>
              <div style={{ position: "relative" }}>
                <button onClick={() => setMonthMenuOpen((o) => !o)} style={{ display: "flex", alignItems: "center", gap: 6, border: `1px solid ${C.border}`, borderRadius: 999, padding: "6px 12px", color: C.textDim, fontSize: 12, background: "rgba(255,255,255,0.03)", cursor: "pointer" }}>
                  <Filter size={13} /> Last {monthRange} months <ChevronDown size={13} />
                </button>
                {monthMenuOpen && (
                  <div style={{ position: "absolute", top: 38, left: 0, ...glass, borderRadius: 10, padding: 6, width: 150, zIndex: 20 }}>
                    {[3, 6].map((n) => (
                      <div key={n} onClick={() => { setMonthRange(n); setMonthMenuOpen(false); }} style={{ display: "flex", alignItems: "center", justifyContent: "space-between", padding: "8px 9px", borderRadius: 7, fontSize: 12.5, color: n === monthRange ? C.lime : C.text, cursor: "pointer" }} className="rowhover">
                        Last {n} months {n === monthRange && <Check size={13} />}
                      </div>
                    ))}
                  </div>
                )}
              </div>
              <div style={{ position: "relative" }}>
                <button onClick={() => setExportOpen((o) => !o)} style={{ display: "flex", alignItems: "center", gap: 6, border: `1px solid ${C.border}`, borderRadius: 999, padding: "6px 12px", background: "rgba(255,255,255,0.03)", color: C.text, fontSize: 12, fontWeight: 600, cursor: "pointer" }}>
                  <Download size={13} /> Export <ChevronDown size={12} />
                </button>
                {exportOpen && (
                  <div style={{ position: "absolute", top: 38, right: 0, ...glass, borderRadius: 10, padding: 6, width: 168, zIndex: 20 }}>
                    {[{ l: "Export as PDF", i: FileText }, { l: "Export as Excel", i: FileSpreadsheet }, { l: "Export as CSV", i: FileText }].map((o, i) => (
                      <div key={i} onClick={() => { setExportOpen(false); setToast(`${o.l.replace("Export as ", "")} report generated`); }} style={{ display: "flex", alignItems: "center", gap: 8, padding: "8px 9px", borderRadius: 7, fontSize: 12.5, color: C.text, cursor: "pointer" }} className="rowhover"><o.i size={13} color={C.textDim} />{o.l}</div>
                    ))}
                  </div>
                )}
              </div>
              <div onClick={() => setDrawerOpen(true)} style={{ position: "relative", width: 32, height: 32, borderRadius: 9, border: `1px solid ${C.border}`, background: "rgba(255,255,255,0.03)", display: "flex", alignItems: "center", justifyContent: "center", cursor: "pointer" }}>
                <Bell size={14} color={C.textDim} />
                {filteredAlerts.length > 0 && <div style={{ position: "absolute", top: -4, right: -4, width: 16, height: 16, borderRadius: 99, background: C.red, fontSize: 9, fontWeight: 700, display: "flex", alignItems: "center", justifyContent: "center", color: "#fff", boxShadow: "0 0 8px rgba(255,107,107,0.6)" }}>{filteredAlerts.length}</div>}
              </div>
            </div>
          </div>

          <div style={{ display: "flex", gap: 22, marginTop: 12, flexWrap: "wrap" }}>
            {[
              { icon: Navigation, label: "Riders on trip now", v: pulse.onTrip, color: C.lime },
              { icon: PhoneCall, label: "AI calls in progress", v: pulse.callsLive, color: C.blue },
              { icon: MessageCircle, label: "WhatsApp msgs today", v: pulse.msgsToday, color: C.teal },
            ].map((s, i) => (
              <div key={i} style={{ display: "flex", alignItems: "center", gap: 7 }}>
                <s.icon size={14} color={s.color} />
                <span style={{ fontFamily: FM, fontSize: 13, fontWeight: 600, color: C.text }}>{fmtNum(s.v)}</span>
                <span style={{ fontSize: 11, color: C.textFaint }}>{s.label}</span>
              </div>
            ))}
          </div>
        </div>

        <div style={{ padding: "22px 26px 60px" }}>
          {tab === "overview" && <Overview fleet={fleet} conversionRate={conversionRate} latestLeads={latestLeads} latestOnboarded={latestOnboarded} latestRevenue={latestRevenue} latestOverdue={latestOverdue} defaultRate={defaultRate} utilNow={utilNow} trendData={trendData} filteredAlerts={filteredAlerts} resolveAlert={resolveAlert} openAlert={setModalAlert} feed={feed} chartMode={chartMode} setChartMode={setChartMode} leadsSeries={leadsSeries} onboardedSeries={onboardedSeries} revenueSeries={revenueSeries} overdueSeries={overdueSeries} utilSeries={utilSeries} customWidgets={customWidgets} removeWidget={removeWidget} />}
          {tab === "leads" && <LeadsTab trendData={trendData} funnel={funnel} conversionRate={conversionRate} latestLeads={latestLeads} city={city} leadsSeries={leadsSeries} rows={cityFilteredLeads} highlightId={highlight.tab === "leads" ? highlight.id : null} onRowClick={(row) => openDetail("lead", row)} />}
          {tab === "onboarding" && <OnboardingTab city={city} rows={cityFilteredRiders} highlightId={highlight.tab === "onboarding" ? highlight.id : null} onRowClick={(row) => openDetail("rider", row)} />}
          {tab === "riders" && <RidersTab city={city} highlightId={highlight.tab === "riders" ? highlight.id : null} onRowClick={(row) => openDetail("rider", row)} />}
          {tab === "payments" && <PaymentsTab trendData={trendData} defaultRate={defaultRate} latestRevenue={latestRevenue} latestOverdue={latestOverdue} revenueSeries={revenueSeries} overdueSeries={overdueSeries} rows={cityFilteredRiders} highlightId={highlight.tab === "payments" ? highlight.id : null} onRowClick={(row) => openDetail("rider", row)} />}
          {tab === "fleet" && <FleetTab fleet={fleet} trendData={trendData} city={city} utilSeries={utilSeries} rows={cityFilteredBikes} highlightId={highlight.tab === "fleet" ? highlight.id : null} onRowClick={(row) => openDetail("bike", row)} />}
          {tab === "surrender" && <SurrenderTab rows={cityFilteredSurrender} highlightId={highlight.tab === "surrender" ? highlight.id : null} onRowClick={(row) => openDetail("surrender", row)} />}
          {tab === "insights" && <InsightsTab trendData={trendData} />}
          {tab === "library" && <LibraryTab reports={reports} onDelete={deleteReport} onOpenChat={openReportInSparky} />}
          {tab === "compare" && <CompareTab />}
        </div>
      </div>

      {/* NOTIFICATION DRAWER */}
      {drawerOpen && (
        <>
          <div onClick={() => setDrawerOpen(false)} style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,0.4)", zIndex: 30 }} />
          <div style={{ position: "fixed", top: 0, right: 0, height: "100vh", width: 380, ...glass, background: "rgba(10,18,16,0.85)", borderRadius: 0, borderRight: "none", borderTop: "none", borderBottom: "none", zIndex: 31, padding: 20, animation: "slideIn .25s ease", overflowY: "auto" }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 16 }}>
              <div style={{ fontFamily: FD, fontSize: 16, fontWeight: 600 }}>Notifications</div>
              <button onClick={() => setDrawerOpen(false)} style={{ width: 28, height: 28, borderRadius: 8, border: `1px solid ${C.border}`, background: "transparent", color: C.textDim, cursor: "pointer" }}><X size={14} /></button>
            </div>
            {alerts.length === 0 && <div style={{ color: C.textFaint, fontSize: 13, textAlign: "center", padding: "40px 0" }}>All caught up.</div>}
            {alerts.map((a) => (<AlertRow key={a.id} a={a} onResolve={resolveAlert} onOpen={setModalAlert} />))}
          </div>
        </>
      )}

      {/* ALERT DETAIL MODAL */}
      {modalAlert && (
        <div style={{ position: "fixed", inset: 0, zIndex: 40, display: "flex", alignItems: "center", justifyContent: "center", background: "rgba(0,0,0,0.5)" }} onClick={() => setModalAlert(null)}>
          <div onClick={(e) => e.stopPropagation()} style={{ ...glass, background: "rgba(13,22,19,0.92)", borderRadius: 16, padding: 24, width: 460, maxWidth: "90vw", animation: "modalIn .2s ease" }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 12 }}>
              <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
                <ShieldAlert size={16} color={SEV_COLOR[modalAlert.sev]} />
                <span style={{ fontSize: 11, fontWeight: 700, color: SEV_COLOR[modalAlert.sev], textTransform: "uppercase", letterSpacing: 0.5 }}>{modalAlert.cat}</span>
              </div>
              <button onClick={() => setModalAlert(null)} style={{ width: 26, height: 26, borderRadius: 7, border: `1px solid ${C.border}`, background: "transparent", color: C.textDim, cursor: "pointer" }}><X size={13} /></button>
            </div>
            <div style={{ fontFamily: FD, fontSize: 15, fontWeight: 600, marginBottom: 6, lineHeight: 1.4 }}>{modalAlert.text}</div>
            <div style={{ display: "flex", gap: 12, fontSize: 11, color: C.textFaint, marginBottom: 14 }}><span style={{ display: "flex", alignItems: "center", gap: 3 }}><MapPin size={11} />{modalAlert.city}</span><span>{modalAlert.time}</span></div>
            <div style={{ background: "rgba(255,255,255,0.03)", border: `1px solid ${C.border}`, borderRadius: 10, padding: 12, fontSize: 12.5, color: C.textDim, lineHeight: 1.6, marginBottom: 18 }}>{modalAlert.detail}</div>
            <div style={{ display: "flex", gap: 10 }}>
              <button onClick={() => resolveAlert(modalAlert.id, "approve")} style={{ flex: 1, padding: "10px 0", borderRadius: 9, border: "none", background: C.lime, color: "#0A1210", fontWeight: 700, fontSize: 13, cursor: "pointer" }}>Approve action</button>
              <button onClick={() => resolveAlert(modalAlert.id, "dismiss")} style={{ flex: 1, padding: "10px 0", borderRadius: 9, border: `1px solid ${C.border}`, background: "transparent", color: C.text, fontWeight: 600, fontSize: 13, cursor: "pointer" }}>Dismiss</button>
            </div>
          </div>
        </div>
      )}

      {/* COMMAND PALETTE */}
      {paletteOpen && (
        <div style={{ position: "fixed", inset: 0, zIndex: 50, display: "flex", alignItems: "flex-start", justifyContent: "center", background: "rgba(0,0,0,0.55)", paddingTop: "12vh" }} onClick={() => { setPaletteOpen(false); setPaletteQuery(""); }}>
          <div onClick={(e) => e.stopPropagation()} style={{ ...glass, background: "rgba(13,22,19,0.94)", borderRadius: 16, width: 540, maxWidth: "90vw", animation: "modalIn .18s ease", overflow: "hidden" }}>
            <div style={{ display: "flex", alignItems: "center", gap: 10, padding: "14px 16px", borderBottom: `1px solid ${C.border}` }}>
              <Command size={15} color={C.textFaint} />
              <input autoFocus value={paletteQuery} onChange={(e) => setPaletteQuery(e.target.value)} placeholder="Jump to a section, or search a rider, bike, lead, or surrender ID…" style={{ flex: 1, background: "transparent", border: "none", outline: "none", color: C.text, fontSize: 14 }} />
              <span style={{ fontSize: 10, border: `1px solid ${C.border}`, borderRadius: 4, padding: "1px 5px", color: C.textFaint, fontFamily: FM }}>ESC</span>
            </div>
            <div style={{ maxHeight: 340, overflowY: "auto", padding: 8 }}>
              {paletteResults.length === 0 && <div style={{ padding: 20, textAlign: "center", color: C.textFaint, fontSize: 13 }}>No matches.</div>}
              {paletteResults.map((r, i) => {
                const iconMap = { nav: r.icon, rider: Users, bike: Bike, lead: UserPlus, surrender: RotateCcw };
                const Icon = iconMap[r.type];
                const iconColor = { nav: C.lime, rider: C.blue, bike: C.violet, lead: C.teal, surrender: C.amber }[r.type];
                const titleMap = { nav: r.label, rider: r.name, bike: r.id, lead: r.name, surrender: r.id };
                const subMap = {
                  nav: null,
                  rider: `${r.id} · ${r.city} · ${r.status}`,
                  bike: `${r.city} · ${r.status} · ${r.rider}`,
                  lead: `${r.id} · ${r.city} · ${r.stage}`,
                  surrender: `${r.rider} · ${r.city} · ${r.status}`,
                };
                return (
                  <div key={i} className="rowhover" onClick={() => gotoResult(r)} style={{ display: "flex", alignItems: "center", gap: 10, padding: "9px 10px", borderRadius: 9, cursor: "pointer" }}>
                    <Icon size={15} color={iconColor} />
                    <div style={{ flex: 1, minWidth: 0 }}>
                      <div style={{ fontSize: 13, color: C.text }}>{titleMap[r.type]}</div>
                      {subMap[r.type] && <div style={{ fontSize: 10.5, color: C.textFaint }}>{subMap[r.type]}</div>}
                    </div>
                    <span style={{ fontSize: 9.5, color: C.textFaint, textTransform: "uppercase", letterSpacing: 0.4 }}>{r.type}</span>
                    <ChevronRight size={13} color={C.textFaint} />
                  </div>
                );
              })}
            </div>
          </div>
        </div>
      )}

      <Sparky open={sparkyOpen} onToggle={toggleSparky} messages={sparkyMessages} setMessages={setSparkyMessages} viewingReport={viewingReportId !== null} onNewChat={startNewSparkyChat} onGenerate={generateReport} onAddWidget={addWidget} widgets={customWidgets} onRemoveWidget={removeWidget} onClearWidgets={() => setCustomWidgets([])} />
      <DetailModal item={detailItem} onClose={() => setDetailItem(null)} />

      {toast && (
        <div style={{ position: "fixed", bottom: 24, left: "50%", transform: "translateX(-50%)", ...glass, background: "rgba(13,22,19,0.9)", color: C.text, padding: "11px 20px", borderRadius: 12, fontSize: 13, display: "flex", alignItems: "center", gap: 8, zIndex: 60 }}>
          <CheckCircle2 size={15} color={C.lime} /> {toast}
        </div>
      )}
    </div>
  );
}

/* ============================= OVERVIEW ============================= */
function Overview({ fleet, conversionRate, latestLeads, latestOnboarded, latestRevenue, latestOverdue, defaultRate, utilNow, trendData, filteredAlerts, resolveAlert, openAlert, feed, chartMode, setChartMode, leadsSeries, onboardedSeries, revenueSeries, overdueSeries, utilSeries, customWidgets, removeWidget }) {
  const goalPct = Math.min(100, Math.round((LATEST_TOTAL_ONBOARD / KPI_TARGET_ONBOARD) * 100));
  const radialData = [{ name: "Goal", value: goalPct, fill: C.lime }];
  return (
    <>
      <div style={{ display: "flex", gap: 14, flexWrap: "wrap", marginBottom: 16 }}>
        <KpiCard icon={Users} label="Active riders deployed" value={fleet.active} sub={`of ${fmtNum(fleet.total)} total fleet`} delta={6.2} accent={C.lime} spark={sparkFrom(onboardedSeries)} />
        <KpiCard icon={UserPlus} label="New leads this month" value={latestLeads} sub={`${latestOnboarded} onboarded · ${conversionRate}% conversion`} delta={5.4} accent={C.teal} spark={sparkFrom(leadsSeries)} />
        <KpiCard icon={Wallet} label="Revenue collected (MTD)" value={latestRevenue} decimals={1} prefix="₹" suffix="L" sub={`vs target ₹${(latestRevenue * 1.08).toFixed(1)}L`} delta={4.1} accent={C.blue} spark={sparkFrom(revenueSeries)} />
        <KpiCard icon={AlertTriangle} label="Overdue / default rate" value={Number(defaultRate)} decimals={1} suffix="%" sub={`₹${latestOverdue.toFixed(1)}L outstanding`} delta={-1.2} invert accent={C.amber} spark={sparkFrom(overdueSeries)} />
        <KpiCard icon={Gauge} label="Fleet utilization" value={utilNow} suffix="%" sub="active vs total deployed" delta={2.6} accent={C.violet} batteryPct={utilNow} />
      </div>

      <div style={{ display: "flex", gap: 14, flexWrap: "wrap", marginBottom: 14 }}>
        <Panel title="Leads → onboarding trend" subtitle="Monthly volume, last 6 months" minH={250} accent={C.teal} right={<Segmented options={["Composed", "Area"]} value={chartMode} onChange={setChartMode} />}>
          <ResponsiveContainer width="100%" height={235}>
            {chartMode === "Composed" ? (
              <ComposedChart data={trendData} margin={{ left: -18, right: 8, top: 8 }}>
                <CartesianGrid stroke="rgba(255,255,255,0.05)" vertical={false} />
                <XAxis dataKey="month" tick={{ fill: C.textFaint, fontSize: 11 }} axisLine={{ stroke: C.border }} tickLine={false} />
                <YAxis tick={{ fill: C.textFaint, fontSize: 11 }} axisLine={false} tickLine={false} />
                <Tooltip content={<CustomTooltip />} />
                <Legend wrapperStyle={{ fontSize: 11, color: C.textDim }} />
                <Bar dataKey="leads" name="Leads" fill={C.teal} radius={[4, 4, 0, 0]} opacity={0.85} />
                <Line dataKey="onboarded" name="Onboarded" stroke={C.lime} strokeWidth={2.5} dot={{ r: 3, fill: C.lime }} />
              </ComposedChart>
            ) : (
              <AreaChart data={trendData} margin={{ left: -18, right: 8, top: 8 }}>
                <defs>
                  <linearGradient id="ov1" x1="0" y1="0" x2="0" y2="1"><stop offset="0%" stopColor={C.teal} stopOpacity={0.4} /><stop offset="100%" stopColor={C.teal} stopOpacity={0} /></linearGradient>
                  <linearGradient id="ov2" x1="0" y1="0" x2="0" y2="1"><stop offset="0%" stopColor={C.lime} stopOpacity={0.4} /><stop offset="100%" stopColor={C.lime} stopOpacity={0} /></linearGradient>
                </defs>
                <CartesianGrid stroke="rgba(255,255,255,0.05)" vertical={false} />
                <XAxis dataKey="month" tick={{ fill: C.textFaint, fontSize: 11 }} axisLine={{ stroke: C.border }} tickLine={false} />
                <YAxis tick={{ fill: C.textFaint, fontSize: 11 }} axisLine={false} tickLine={false} />
                <Tooltip content={<CustomTooltip />} />
                <Legend wrapperStyle={{ fontSize: 11, color: C.textDim }} />
                <Area dataKey="leads" name="Leads" stroke={C.teal} fill="url(#ov1)" strokeWidth={2} />
                <Area dataKey="onboarded" name="Onboarded" stroke={C.lime} fill="url(#ov2)" strokeWidth={2} />
              </AreaChart>
            )}
          </ResponsiveContainer>
        </Panel>

        <Panel title="Path to 500/month" subtitle="Onboarding target progress" minH={250} accent={C.lime}>
          <div style={{ display: "flex", alignItems: "center", height: 235 }}>
            <ResponsiveContainer width="55%" height={200}>
              <RadialBarChart innerRadius="70%" outerRadius="100%" data={radialData} startAngle={90} endAngle={-270}>
                <PolarAngleAxis type="number" domain={[0, 100]} angleAxisId={0} tick={false} />
                <RadialBar background={{ fill: "rgba(255,255,255,0.06)" }} dataKey="value" cornerRadius={20} fill={C.lime} />
              </RadialBarChart>
            </ResponsiveContainer>
            <div style={{ flex: 1 }}>
              <div style={{ fontFamily: FM, fontSize: 30, fontWeight: 600, color: C.lime }}>{goalPct}%</div>
              <div style={{ fontSize: 11.5, color: C.textDim, marginTop: 2 }}>{fmtNum(LATEST_TOTAL_ONBOARD)} of {KPI_TARGET_ONBOARD} target</div>
              <div style={{ fontSize: 11, color: C.textFaint, marginTop: 10, lineHeight: 1.5 }}>At current 7% MoM growth, target reached in ~8 months.</div>
            </div>
          </div>
        </Panel>
      </div>

      <div style={{ display: "flex", gap: 14, flexWrap: "wrap", marginBottom: 14 }}>
        <Panel title="Fleet status split" subtitle={`${fmtNum(fleet.total)} cycles total`} minH={250}>
          <ResponsiveContainer width="100%" height={230}>
            <PieChart>
              <Pie data={[{ name: "Active", value: fleet.active, color: C.lime }, { name: "Idle", value: fleet.idle, color: C.blue }, { name: "Maintenance", value: fleet.maintenance, color: C.amber }, { name: "Immobilized", value: fleet.immobilized, color: C.red }]} dataKey="value" nameKey="name" innerRadius={58} outerRadius={86} paddingAngle={3}>
                {[C.lime, C.blue, C.amber, C.red].map((c, i) => (<Cell key={i} fill={c} stroke={C.panelSolid} strokeWidth={2} />))}
              </Pie>
              <Tooltip content={<CustomTooltip />} />
              <Legend layout="vertical" align="right" verticalAlign="middle" wrapperStyle={{ fontSize: 11, color: C.textDim }} />
            </PieChart>
          </ResponsiveContainer>
        </Panel>

        <Panel title="Human-in-the-loop approvals" subtitle="Escalated by AI agents — click a row for detail" minH={280}>
          <div style={{ maxHeight: 280, overflowY: "auto", paddingRight: 4 }}>
            {filteredAlerts.length === 0 && <div style={{ color: C.textFaint, fontSize: 13, padding: "24px 0", textAlign: "center" }}>No pending items — all clear.</div>}
            {filteredAlerts.map((a) => (<AlertRow key={a.id} a={a} onResolve={resolveAlert} onOpen={openAlert} />))}
          </div>
        </Panel>

        <Panel title="AI agent activity feed" subtitle="Live actions across all 6 agents" minH={280}>
          <div style={{ maxHeight: 280, overflowY: "auto", display: "flex", flexDirection: "column", gap: 4 }}>
            {feed.map((e) => (
              <div key={e.id} className="feeditem" style={{ display: "flex", gap: 9, padding: "8px 4px", borderBottom: `1px solid rgba(255,255,255,0.05)` }}>
                <div style={{ width: 26, height: 26, borderRadius: 8, background: `${e.color}20`, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}><e.icon size={13} color={e.color} /></div>
                <div style={{ flex: 1, minWidth: 0 }}>
                  <div style={{ fontSize: 10.5, fontWeight: 700, color: e.color }}>{e.agent}</div>
                  <div style={{ fontSize: 12, color: C.textDim, lineHeight: 1.4 }}>{e.text}</div>
                </div>
                <div style={{ fontSize: 10, color: C.textFaint, flexShrink: 0 }}>{e.time}</div>
              </div>
            ))}
          </div>
        </Panel>
      </div>

      {customWidgets.length > 0 && (
        <div style={{ marginTop: 4 }}>
          <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 10 }}>
            <Sparkles size={15} color={C.violet} />
            <span style={{ fontFamily: FD, fontSize: 15, fontWeight: 600, color: C.text }}>Your custom widgets</span>
            <span style={{ fontSize: 11, color: C.textFaint }}>created via Sparky</span>
          </div>
          <div style={{ display: "flex", gap: 14, flexWrap: "wrap" }}>
            {customWidgets.map((w) => (<CustomWidgetCard key={w.id} widget={w} onRemove={removeWidget} />))}
          </div>
        </div>
      )}
    </>
  );
}
/* ============================= LEADS ============================= */
function LeadsTab({ trendData, funnel, conversionRate, latestLeads, city, leadsSeries, rows, highlightId, onRowClick }) {
  const funnelData = FUNNEL_STAGES.map((s, i) => ({ stage: s, count: funnel[i] }));
  const target = 500; const pctToTarget = Math.round((latestLeads / target) * 100);
  return (
    <>
      <div style={{ display: "flex", gap: 14, flexWrap: "wrap", marginBottom: 16 }}>
        <KpiCard icon={UserPlus} label="Leads this month" value={latestLeads} sub={`Target 400–500/mo · ${pctToTarget}% there`} delta={5.4} accent={C.teal} batteryPct={pctToTarget} />
        <KpiCard icon={CheckCircle2} label="Lead → deployment conversion" value={Number(conversionRate)} decimals={1} suffix="%" sub="Current baseline 65–68%" delta={1.1} accent={C.lime} spark={sparkFrom(leadsSeries)} />
        <KpiCard icon={Clock} label="Avg cycle time" value={2.6} decimals={1} suffix=" days" sub="Lead capture to deployment" delta={-3.0} invert accent={C.blue} />
        <KpiCard icon={Sparkles} label="AI-qualified this week" value={94} sub="Auto-scored by rule + ML engine" delta={8.7} accent={C.violet} />
      </div>

      <div style={{ display: "flex", gap: 14, flexWrap: "wrap", marginBottom: 14 }}>
        <Panel title="Conversion funnel" subtitle={city === "All" ? "All cities, current month" : `${city}, current month`} minH={280}>
          <div style={{ display: "flex", flexDirection: "column", gap: 10, marginTop: 8 }}>
            {funnelData.map((f) => {
              const pct = Math.round((f.count / funnelData[0].count) * 100);
              return (
                <div key={f.stage}>
                  <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12, marginBottom: 4 }}>
                    <span style={{ color: C.textDim }}>{f.stage}</span>
                    <span style={{ fontFamily: FM, color: C.text }}>{f.count} <span style={{ color: C.textFaint }}>({pct}%)</span></span>
                  </div>
                  <div style={{ height: 10, background: "rgba(255,255,255,0.06)", borderRadius: 5, overflow: "hidden" }}>
                    <div style={{ width: `${pct}%`, height: "100%", background: `linear-gradient(90deg, ${C.teal}, ${C.lime})`, borderRadius: 5, transition: "width .5s ease" }} />
                  </div>
                </div>
              );
            })}
          </div>
        </Panel>

        <Panel title="Leads by city" subtitle="Monthly trend" minH={280}>
          <ResponsiveContainer width="100%" height={260}>
            <LineChart data={MONTHS.map((m, i) => ({ month: m, Mumbai: RAW.leads.Mumbai[i], Chennai: RAW.leads.Chennai[i], Kolkata: RAW.leads.Kolkata[i] }))} margin={{ left: -18, right: 8, top: 8 }}>
              <CartesianGrid stroke="rgba(255,255,255,0.05)" vertical={false} />
              <XAxis dataKey="month" tick={{ fill: C.textFaint, fontSize: 11 }} axisLine={{ stroke: C.border }} tickLine={false} />
              <YAxis tick={{ fill: C.textFaint, fontSize: 11 }} axisLine={false} tickLine={false} />
              <Tooltip content={<CustomTooltip />} />
              <Legend wrapperStyle={{ fontSize: 11, color: C.textDim }} />
              <Line dataKey="Mumbai" stroke={C.lime} strokeWidth={2} dot={{ r: 2.5 }} />
              <Line dataKey="Chennai" stroke={C.teal} strokeWidth={2} dot={{ r: 2.5 }} />
              <Line dataKey="Kolkata" stroke={C.blue} strokeWidth={2} dot={{ r: 2.5 }} />
            </LineChart>
          </ResponsiveContainer>
        </Panel>
      </div>

      <Panel title="Lead source & follow-up automation" subtitle="What the AI agent is doing right now" minH={110}>
        <div style={{ display: "flex", gap: 12, flexWrap: "wrap", marginTop: 8 }}>
          {[{ label: "WhatsApp inbound", v: "38%", icon: MessageCircle, color: C.teal }, { label: "AI voice calling", v: "31%", icon: PhoneCall, color: C.blue }, { label: "Field recruitment", v: "22%", icon: Navigation, color: C.violet }, { label: "Delivery-platform partners", v: "9%", icon: TrendingUp, color: C.lime }].map((s, i) => (
            <div key={i} style={{ flex: 1, minWidth: 140, background: "rgba(255,255,255,0.03)", border: `1px solid ${C.border}`, borderRadius: 10, padding: 12 }}>
              <s.icon size={15} color={s.color} />
              <div style={{ fontFamily: FM, fontSize: 18, fontWeight: 600, marginTop: 8 }}>{s.v}</div>
              <div style={{ fontSize: 11.5, color: C.textDim, marginTop: 2 }}>{s.label}</div>
            </div>
          ))}
        </div>
      </Panel>

      <div style={{ marginTop: 14 }}>
        <Panel title="Lead pipeline" subtitle="Every lead, current stage — search to jump here" minH={200}>
          <EntityTable
            highlightId={highlightId}
            onRowClick={onRowClick}
            rows={rows}
            columns={[
              { key: "id", label: "Lead ID", render: (r) => <span style={{ fontFamily: FM, color: C.textDim }}>{r.id}</span> },
              { key: "name", label: "Name / company" },
              { key: "city", label: "City" },
              { key: "stage", label: "Stage", render: (r) => <Badge label={r.stage} color={LEAD_STAGE_COLOR[r.stage]} /> },
              { key: "source", label: "Source" },
              { key: "lastContact", label: "Last contact", render: (r) => <span style={{ color: C.textFaint }}>{r.lastContact}</span> },
            ]}
          />
        </Panel>
      </div>
    </>
  );
}

/* ============================= ONBOARDING ============================= */
function OnboardingTab({ city, rows, highlightId, onRowClick }) {
  const totalKyc = KYC_STATUS.reduce((s, d) => s + d.value, 0);
  return (
    <>
      <div style={{ display: "flex", gap: 14, flexWrap: "wrap", marginBottom: 16 }}>
        <KpiCard icon={ShieldCheck} label="KYC verified" value={KYC_STATUS[0].value} sub={`${Math.round((KYC_STATUS[0].value / totalKyc) * 100)}% of ${fmtNum(totalKyc)} submitted`} delta={3.2} accent={C.lime} />
        <KpiCard icon={Clock} label="Avg onboarding turnaround" value={2.6} decimals={1} suffix=" days" sub="Target: same-day digital KYC" delta={-4.5} invert accent={C.blue} />
        <KpiCard icon={FileWarning} label="Pending exceptions" value={KYC_STATUS[1].value + KYC_STATUS[2].value} sub="Routed to human-in-loop console" delta={-6.1} invert accent={C.amber} />
        <KpiCard icon={CheckCircle2} label="Straight-through rate" value={84} suffix="%" sub="No manual touch required" delta={5.8} accent={C.teal} batteryPct={84} />
      </div>

      <div style={{ display: "flex", gap: 14, flexWrap: "wrap", marginBottom: 14 }}>
        <Panel title="KYC document status" subtitle={city === "All" ? "All cities" : city} minH={260}>
          <ResponsiveContainer width="100%" height={240}>
            <PieChart>
              <Pie data={KYC_STATUS} dataKey="value" nameKey="name" innerRadius={58} outerRadius={86} paddingAngle={3}>
                {KYC_STATUS.map((d, i) => (<Cell key={i} fill={d.color} stroke={C.panelSolid} strokeWidth={2} />))}
              </Pie>
              <Tooltip content={<CustomTooltip />} />
              <Legend layout="vertical" align="right" verticalAlign="middle" wrapperStyle={{ fontSize: 11, color: C.textDim }} />
            </PieChart>
          </ResponsiveContainer>
        </Panel>

        <Panel title="Documents collected per rider" subtitle="Standard KYC checklist" minH={260}>
          <div style={{ display: "flex", flexDirection: "column", gap: 9, marginTop: 6 }}>
            {["Aadhaar card", "PAN card", "Driving license (if applicable)", "Bank details", "Passport-size photo", "Address proof", "Mobile verification (OTP)"].map((d, i) => (
              <div key={i} style={{ display: "flex", alignItems: "center", gap: 10, padding: "8px 10px", background: "rgba(255,255,255,0.03)", borderRadius: 8, border: `1px solid ${C.border}` }}>
                <CheckCircle2 size={14} color={C.lime} />
                <span style={{ fontSize: 12.5, color: C.text }}>{d}</span>
                <span style={{ marginLeft: "auto", fontSize: 10.5, color: C.textFaint, fontFamily: FM }}>OCR + AI validated</span>
              </div>
            ))}
          </div>
        </Panel>
      </div>

      <Panel title="Onboarding steps — automated vs manual today" subtitle="Where the new system removes manual work" minH={100}>
        <div style={{ display: "flex", gap: 0, marginTop: 10, borderRadius: 10, overflow: "hidden", border: `1px solid ${C.border}` }}>
          {[{ step: "Lead capture", now: "Manual / Sheets", future: "Auto-scored" }, { step: "Document collection", now: "WhatsApp + portal", future: "AI OCR extraction" }, { step: "Verification", now: "Manual review", future: "Auto + exceptions only" }, { step: "Payment setup", now: "UPI / QR / Cash", future: "Gateway + auto-reconcile" }, { step: "Asset allocation", now: "Manual tagging", future: "Digital twin auto-assign" }].map((s, i) => (
            <div key={i} style={{ flex: 1, padding: "12px 14px", borderRight: i < 4 ? `1px solid ${C.border}` : "none" }}>
              <div style={{ fontSize: 11.5, fontWeight: 600, color: C.text, marginBottom: 6 }}>{s.step}</div>
              <div style={{ fontSize: 10.5, color: C.textFaint, marginBottom: 3 }}>Today: {s.now}</div>
              <div style={{ fontSize: 10.5, color: C.lime }}>Proposed: {s.future}</div>
            </div>
          ))}
        </div>
      </Panel>

      <div style={{ marginTop: 14 }}>
        <Panel title="Rider KYC queue" subtitle="Rider, assigned bike, and verification status" minH={200}>
          <EntityTable
            highlightId={highlightId}
            onRowClick={onRowClick}
            rows={rows}
            columns={[
              { key: "id", label: "Rider ID", render: (r) => <span style={{ fontFamily: FM, color: C.textDim }}>{r.id}</span> },
              { key: "name", label: "Name" },
              { key: "city", label: "City" },
              { key: "bikeId", label: "Bike / numberplate", render: (r) => <span style={{ fontFamily: FM, color: C.textDim }}>{r.bikeId}</span> },
              { key: "kycStatus", label: "KYC status", render: (r) => <Badge label={r.kycStatus} color={KYC_COLOR[r.kycStatus]} /> },
            ]}
          />
        </Panel>
      </div>
    </>
  );
}

/* ============================= RIDER DIRECTORY ============================= */
function RidersTab({ city, highlightId, onRowClick }) {
  const [query, setQuery] = useState("");
  const [sortKey, setSortKey] = useState("score");
  const [sortDir, setSortDir] = useState("desc");
  const [statusFilter, setStatusFilter] = useState("All");

  const rows = useMemo(() => {
    let r = RIDERS.filter((x) => city === "All" || x.city === city);
    if (statusFilter !== "All") r = r.filter((x) => x.status === statusFilter);
    if (query.trim()) { const q = query.toLowerCase(); r = r.filter((x) => x.name.toLowerCase().includes(q) || x.id.toLowerCase().includes(q)); }
    r = [...r].sort((a, b) => { const av = a[sortKey], bv = b[sortKey]; const cmp = typeof av === "string" ? av.localeCompare(bv) : av - bv; return sortDir === "asc" ? cmp : -cmp; });
    return r;
  }, [query, sortKey, sortDir, statusFilter, city]);

  const toggleSort = (k) => { if (sortKey === k) setSortDir((d) => (d === "asc" ? "desc" : "asc")); else { setSortKey(k); setSortDir("desc"); } };
  const Th = ({ label, k, w }) => (
    <th onClick={() => toggleSort(k)} className="th-sort" style={{ textAlign: "left", padding: "10px 12px", fontSize: 10.5, color: C.textFaint, fontWeight: 700, letterSpacing: 0.4, textTransform: "uppercase", width: w, cursor: "pointer" }}>
      <span style={{ display: "flex", alignItems: "center", gap: 4 }}>{label}<ArrowUpDown size={11} /></span>
    </th>
  );

  const totalDues = rows.reduce((s, r) => s + r.dues, 0);
  const activeCount = rows.filter((r) => r.status === "Active").length;

  return (
    <>
      <div style={{ display: "flex", gap: 14, flexWrap: "wrap", marginBottom: 16 }}>
        <KpiCard icon={Users} label="Riders shown" value={rows.length} sub={city === "All" ? "All cities" : city} accent={C.lime} />
        <KpiCard icon={CheckCircle2} label="Active in view" value={activeCount} sub={`${rows.length ? Math.round((activeCount / rows.length) * 100) : 0}% of shown`} accent={C.teal} />
        <KpiCard icon={Banknote} label="Total dues in view" value={totalDues} prefix="₹" sub="Sum across filtered riders" accent={C.amber} />
        <KpiCard icon={Target} label="Avg risk score" value={rows.length ? Math.round(rows.reduce((s, r) => s + r.score, 0) / rows.length) : 0} sub="Higher is healthier" accent={C.violet} />
      </div>

      <Panel title="Rider directory" subtitle="Search, sort, and drill into any rider" minH={420} right={
        <div style={{ display: "flex", gap: 8 }}>
          <div style={{ display: "flex", alignItems: "center", gap: 6, background: "rgba(255,255,255,0.04)", border: `1px solid ${C.border}`, borderRadius: 8, padding: "6px 10px" }}>
            <Search size={13} color={C.textFaint} />
            <input value={query} onChange={(e) => setQuery(e.target.value)} placeholder="Search name or ID…" style={{ background: "transparent", border: "none", outline: "none", color: C.text, fontSize: 12, width: 150 }} />
          </div>
          <Segmented options={["All", "Active", "Overdue", "KYC pending"]} value={statusFilter} onChange={setStatusFilter} />
        </div>
      }>
        <div style={{ overflowX: "auto" }}>
          <table style={{ width: "100%", borderCollapse: "collapse", marginTop: 4 }}>
            <thead>
              <tr style={{ borderBottom: `1px solid ${C.border}` }}>
                <Th label="Rider ID" k="id" />
                <Th label="Name" k="name" />
                <Th label="City" k="city" />
                <Th label="Status" k="status" />
                <Th label="Bike" k="bikeId" />
                <Th label="KYC" k="kycStatus" />
                <Th label="Dues" k="dues" />
                <Th label="Risk score" k="score" />
              </tr>
            </thead>
            <tbody>
              {rows.map((r) => {
                const isHi = highlightId && r.id === highlightId;
                return (
                  <tr key={r.id} onClick={() => onRowClick && onRowClick(r)} ref={(el) => { if (isHi && el) el.scrollIntoView({ behavior: "smooth", block: "center" }); }} className={isHi ? "rowhighlight" : "rowhover"} style={{ borderBottom: `1px solid rgba(255,255,255,0.04)`, borderLeft: isHi ? `2px solid ${C.lime}` : "2px solid transparent", cursor: "pointer" }}>
                    <td style={{ padding: "10px 12px", fontFamily: FM, fontSize: 12, color: C.textDim }}>{r.id}</td>
                    <td style={{ padding: "10px 12px", fontSize: 13, color: C.text }}>{r.name}</td>
                    <td style={{ padding: "10px 12px", fontSize: 12.5, color: C.textDim }}>{r.city}</td>
                    <td style={{ padding: "10px 12px" }}><Badge label={r.status} color={RIDER_STATUS_COLOR[r.status]} /></td>
                    <td style={{ padding: "10px 12px", fontFamily: FM, fontSize: 11.5, color: C.textFaint }}>{r.bikeId}</td>
                    <td style={{ padding: "10px 12px" }}><Badge label={r.kycStatus} color={KYC_COLOR[r.kycStatus]} /></td>
                    <td style={{ padding: "10px 12px", fontFamily: FM, fontSize: 12.5, color: r.dues > 0 ? C.red : C.textFaint }}>{r.dues > 0 ? `₹${r.dues}` : "—"}</td>
                    <td style={{ padding: "10px 12px" }}>
                      <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                        <div style={{ width: 54, height: 6, borderRadius: 3, background: "rgba(255,255,255,0.08)" }}><div style={{ width: `${r.score}%`, height: "100%", borderRadius: 3, background: r.score > 70 ? C.lime : r.score > 50 ? C.amber : C.red }} /></div>
                        <span style={{ fontFamily: FM, fontSize: 11.5, color: C.textDim }}>{r.score}</span>
                      </div>
                    </td>
                  </tr>
                );
              })}
              {rows.length === 0 && (<tr><td colSpan={8} style={{ textAlign: "center", padding: 30, color: C.textFaint, fontSize: 13 }}>No riders match this filter.</td></tr>)}
            </tbody>
          </table>
        </div>
      </Panel>
    </>
  );
}

/* ============================= PAYMENTS ============================= */
function PaymentsTab({ trendData, defaultRate, latestRevenue, latestOverdue, revenueSeries, overdueSeries, rows, highlightId, onRowClick }) {
  return (
    <>
      <div style={{ display: "flex", gap: 14, flexWrap: "wrap", marginBottom: 16 }}>
        <KpiCard icon={Wallet} label="Collected this month" value={latestRevenue} decimals={1} prefix="₹" suffix="L" sub="Across UPI, QR and cash" delta={4.1} accent={C.lime} spark={sparkFrom(revenueSeries)} />
        <KpiCard icon={AlertTriangle} label="Default / overdue rate" value={Number(defaultRate)} decimals={1} suffix="%" sub="Baseline reported: 8–10%" delta={-1.4} invert accent={C.amber} spark={sparkFrom(overdueSeries)} />
        <KpiCard icon={Banknote} label="Outstanding dues" value={latestOverdue} decimals={1} prefix="₹" suffix="L" sub="Across all aging buckets" delta={-2.0} invert accent={C.red} />
        <KpiCard icon={ShieldCheck} label="Immobilization-eligible" value={41} suffix=" riders" sub="Dues ≥ ₹1,500 per policy" delta={3.4} accent={C.violet} />
      </div>

      <div style={{ display: "flex", gap: 14, flexWrap: "wrap", marginBottom: 14 }}>
        <Panel title="Payment method split" subtitle="Share of collections" minH={260}>
          <ResponsiveContainer width="100%" height={240}>
            <PieChart>
              <Pie data={PAYMENT_SPLIT} dataKey="value" nameKey="name" innerRadius={58} outerRadius={86} paddingAngle={3}>
                {PAYMENT_SPLIT.map((d, i) => (<Cell key={i} fill={d.color} stroke={C.panelSolid} strokeWidth={2} />))}
              </Pie>
              <Tooltip content={<CustomTooltip fmt={(v) => `${v}%`} />} />
              <Legend layout="vertical" align="right" verticalAlign="middle" wrapperStyle={{ fontSize: 11, color: C.textDim }} />
            </PieChart>
          </ResponsiveContainer>
          <div style={{ fontSize: 11, color: C.textFaint, marginTop: 4 }}>Opportunity: shift cash (14%) to UPI/QR with auto-reconciliation to cut manual entry.</div>
        </Panel>

        <Panel title="Overdue aging" subtitle="₹ lakh outstanding by age" minH={260}>
          <ResponsiveContainer width="100%" height={240}>
            <BarChart data={OVERDUE_AGING} margin={{ left: -18, right: 8, top: 8 }}>
              <CartesianGrid stroke="rgba(255,255,255,0.05)" vertical={false} />
              <XAxis dataKey="bucket" tick={{ fill: C.textFaint, fontSize: 11 }} axisLine={{ stroke: C.border }} tickLine={false} />
              <YAxis tick={{ fill: C.textFaint, fontSize: 11 }} axisLine={false} tickLine={false} />
              <Tooltip content={<CustomTooltip fmt={fmtL} />} />
              <Bar dataKey="amount" name="Overdue" radius={[4, 4, 0, 0]}>
                {OVERDUE_AGING.map((d, i) => (<Cell key={i} fill={[C.amber, C.amber, C.red, C.red][i]} />))}
              </Bar>
            </BarChart>
          </ResponsiveContainer>
        </Panel>
      </div>

      <Panel title="Revenue vs overdue trend" subtitle="Monthly, ₹ lakh" minH={260}>
        <ResponsiveContainer width="100%" height={240}>
          <ComposedChart data={trendData} margin={{ left: -18, right: 8, top: 8 }}>
            <CartesianGrid stroke="rgba(255,255,255,0.05)" vertical={false} />
            <XAxis dataKey="month" tick={{ fill: C.textFaint, fontSize: 11 }} axisLine={{ stroke: C.border }} tickLine={false} />
            <YAxis tick={{ fill: C.textFaint, fontSize: 11 }} axisLine={false} tickLine={false} />
            <Tooltip content={<CustomTooltip fmt={fmtL} />} />
            <Legend wrapperStyle={{ fontSize: 11, color: C.textDim }} />
            <Bar dataKey="revenue" name="Collected" fill={C.lime} radius={[4, 4, 0, 0]} opacity={0.85} />
            <Line dataKey="overdue" name="Overdue" stroke={C.red} strokeWidth={2.5} dot={{ r: 3 }} />
          </ComposedChart>
        </ResponsiveContainer>
      </Panel>

      <div style={{ marginTop: 14 }}>
        <Panel title="Rider payment status" subtitle="Dues and immobilization risk, per rider" minH={200}>
          <EntityTable
            highlightId={highlightId}
            onRowClick={onRowClick}
            rows={rows}
            columns={[
              { key: "id", label: "Rider ID", render: (r) => <span style={{ fontFamily: FM, color: C.textDim }}>{r.id}</span> },
              { key: "name", label: "Name" },
              { key: "city", label: "City" },
              { key: "dues", label: "Dues", render: (r) => <span style={{ fontFamily: FM, color: r.dues > 0 ? C.red : C.textFaint }}>{r.dues > 0 ? `₹${r.dues}` : "—"}</span> },
              { key: "payStatus", label: "Payment status", render: (r) => <Badge label={paymentStatusOf(r)} color={PAY_STATUS_COLOR[paymentStatusOf(r)]} /> },
            ]}
          />
        </Panel>
      </div>
    </>
  );
}

/* ============================= FLEET ============================= */
function FleetTab({ fleet, trendData, city, utilSeries, rows, highlightId, onRowClick }) {
  const utilPct = Math.round((fleet.active / fleet.total) * 100);
  return (
    <>
      <div style={{ display: "flex", gap: 14, flexWrap: "wrap", marginBottom: 16 }}>
        <KpiCard icon={Bike} label="Total fleet" value={fleet.total} sub={city === "All" ? "Mumbai · Chennai · Kolkata" : city} accent={C.lime} />
        <KpiCard icon={Gauge} label="Fleet utilization" value={utilPct} suffix="%" sub="Active vs total deployed" delta={2.6} accent={C.violet} batteryPct={utilPct} spark={sparkFrom(utilSeries)} />
        <KpiCard icon={Wrench} label="In maintenance" value={fleet.maintenance} sub="Predictive + reported issues" delta={-2.1} invert accent={C.amber} />
        <KpiCard icon={AlertTriangle} label="Immobilized (recovery)" value={fleet.immobilized} sub="Dues ≥ ₹1,500 policy trigger" delta={1.5} accent={C.red} />
      </div>

      <div style={{ display: "flex", gap: 14, flexWrap: "wrap", marginBottom: 14 }}>
        <Panel title="Utilization trend" subtitle="% active vs deployed, monthly" minH={260}>
          <ResponsiveContainer width="100%" height={240}>
            <AreaChart data={trendData} margin={{ left: -18, right: 8, top: 8 }}>
              <defs><linearGradient id="utilGrad" x1="0" y1="0" x2="0" y2="1"><stop offset="0%" stopColor={C.violet} stopOpacity={0.4} /><stop offset="100%" stopColor={C.violet} stopOpacity={0} /></linearGradient></defs>
              <CartesianGrid stroke="rgba(255,255,255,0.05)" vertical={false} />
              <XAxis dataKey="month" tick={{ fill: C.textFaint, fontSize: 11 }} axisLine={{ stroke: C.border }} tickLine={false} />
              <YAxis tick={{ fill: C.textFaint, fontSize: 11 }} axisLine={false} tickLine={false} domain={[50, 90]} />
              <Tooltip content={<CustomTooltip fmt={(v) => `${v}%`} />} />
              <Area type="monotone" dataKey="util" name="Utilization" stroke={C.violet} fill="url(#utilGrad)" strokeWidth={2.5} />
            </AreaChart>
          </ResponsiveContainer>
        </Panel>

        <Panel title="Fleet status" subtitle="Current snapshot" minH={260}>
          <div style={{ display: "flex", flexDirection: "column", gap: 12, marginTop: 10 }}>
            {[{ label: "Active on trip", v: fleet.active, color: C.lime }, { label: "Idle / available", v: fleet.idle, color: C.blue }, { label: "In maintenance", v: fleet.maintenance, color: C.amber }, { label: "Immobilized", v: fleet.immobilized, color: C.red }].map((s, i) => {
              const pct = Math.round((s.v / fleet.total) * 100);
              return (
                <div key={i}>
                  <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12, marginBottom: 4 }}><span style={{ color: C.textDim }}>{s.label}</span><span style={{ fontFamily: FM, color: C.text }}>{fmtNum(s.v)} ({pct}%)</span></div>
                  <div style={{ height: 8, background: "rgba(255,255,255,0.06)", borderRadius: 4 }}><div style={{ width: `${pct}%`, height: "100%", background: s.color, borderRadius: 4, transition: "width .5s ease" }} /></div>
                </div>
              );
            })}
          </div>
        </Panel>
      </div>

      <Panel title="Live IoT / GPS signals" subtitle="Predictive maintenance & geofencing feed" minH={110}>
        <div style={{ display: "flex", gap: 12, flexWrap: "wrap", marginTop: 8 }}>
          {[{ icon: BatteryCharging, label: "Avg battery health", v: "88%", color: C.lime }, { icon: Navigation, label: "Geofence breaches (24h)", v: "3", color: C.amber }, { icon: Wrench, label: "Predictive alerts open", v: "12", color: C.red }, { icon: Radio, label: "Devices reporting live", v: "94%", color: C.teal }].map((s, i) => (
            <div key={i} style={{ flex: 1, minWidth: 140, background: "rgba(255,255,255,0.03)", border: `1px solid ${C.border}`, borderRadius: 10, padding: 12 }}>
              <s.icon size={15} color={s.color} />
              <div style={{ fontFamily: FM, fontSize: 18, fontWeight: 600, marginTop: 8 }}>{s.v}</div>
              <div style={{ fontSize: 11.5, color: C.textDim, marginTop: 2 }}>{s.label}</div>
            </div>
          ))}
        </div>
      </Panel>

      <div style={{ marginTop: 14 }}>
        <Panel title="Fleet register" subtitle="Every bike, numberplate ID, assigned rider and battery" minH={200}>
          <EntityTable
            highlightId={highlightId}
            onRowClick={onRowClick}
            rows={rows}
            columns={[
              { key: "id", label: "Bike ID / plate", render: (r) => <span style={{ fontFamily: FM, color: C.text }}>{r.id}</span> },
              { key: "model", label: "Model" },
              { key: "city", label: "City" },
              { key: "rider", label: "Assigned rider" },
              { key: "status", label: "Status", render: (r) => <Badge label={r.status} color={BIKE_STATUS_COLOR[r.status]} /> },
              { key: "battery", label: "Battery", render: (r) => <div style={{ display: "flex", alignItems: "center", gap: 6 }}><Battery pct={r.battery} color={r.battery > 50 ? C.lime : r.battery > 25 ? C.amber : C.red} w={38} /><span style={{ fontFamily: FM, fontSize: 11, color: C.textDim }}>{r.battery}%</span></div> },
              { key: "lastService", label: "Last service", render: (r) => <span style={{ color: C.textFaint }}>{r.lastService}</span> },
            ]}
          />
        </Panel>
      </div>
    </>
  );
}

/* ============================= SURRENDER ============================= */
function SurrenderTab({ rows, highlightId, onRowClick }) {
  const totalReturns = RETURN_REASONS.reduce((s, d) => s + d.value, 0);
  return (
    <>
      <div style={{ display: "flex", gap: 14, flexWrap: "wrap", marginBottom: 16 }}>
        <KpiCard icon={RotateCcw} label="Surrender requests (month)" value={totalReturns} sub="Across all cities" delta={-2.4} invert accent={C.teal} />
        <KpiCard icon={Clock} label="Avg turnaround" value={34} suffix=" hrs" sub="Target: 24–48h from request to inventory update" delta={-5.0} invert accent={C.lime} />
        <KpiCard icon={CheckCircle2} label="On-time completion" value={82} suffix="%" sub="Within 48h SLA" delta={3.6} accent={C.blue} batteryPct={82} />
        <KpiCard icon={AlertTriangle} label="No-show pickups" value={9} suffix="%" sub="Predicted by ML, auto-rescheduled" delta={-1.8} invert accent={C.amber} />
      </div>

      <div style={{ display: "flex", gap: 14, flexWrap: "wrap", marginBottom: 14 }}>
        <Panel title="Return reasons" subtitle="Current month" minH={260}>
          <ResponsiveContainer width="100%" height={240}>
            <PieChart>
              <Pie data={RETURN_REASONS} dataKey="value" nameKey="name" innerRadius={58} outerRadius={86} paddingAngle={3}>
                {RETURN_REASONS.map((d, i) => (<Cell key={i} fill={d.color} stroke={C.panelSolid} strokeWidth={2} />))}
              </Pie>
              <Tooltip content={<CustomTooltip />} />
              <Legend layout="vertical" align="right" verticalAlign="middle" wrapperStyle={{ fontSize: 11, color: C.textDim }} />
            </PieChart>
          </ResponsiveContainer>
        </Panel>

        <Panel title="Turnaround distribution" subtitle="Request to inventory update" minH={260}>
          <ResponsiveContainer width="100%" height={240}>
            <BarChart data={RETURN_TAT} margin={{ left: -18, right: 8, top: 8 }}>
              <CartesianGrid stroke="rgba(255,255,255,0.05)" vertical={false} />
              <XAxis dataKey="bucket" tick={{ fill: C.textFaint, fontSize: 11 }} axisLine={{ stroke: C.border }} tickLine={false} />
              <YAxis tick={{ fill: C.textFaint, fontSize: 11 }} axisLine={false} tickLine={false} />
              <Tooltip content={<CustomTooltip fmt={(v) => `${v}%`} />} />
              <Bar dataKey="pct" name="Share" radius={[4, 4, 0, 0]}>
                {RETURN_TAT.map((d, i) => (<Cell key={i} fill={[C.lime, C.teal, C.amber, C.red][i]} />))}
              </Bar>
            </BarChart>
          </ResponsiveContainer>
        </Panel>
      </div>

      <Panel title="Surrender workflow" subtitle="Detect → schedule → inspect → update inventory" minH={90}>
        <div style={{ display: "flex", gap: 0, marginTop: 10, borderRadius: 10, overflow: "hidden", border: `1px solid ${C.border}` }}>
          {["Return request detected", "Pickup auto-scheduled + GPS check", "Asset inspection", "Inventory updated in real time"].map((s, i) => (
            <div key={i} style={{ flex: 1, padding: "12px 14px", borderRight: i < 3 ? `1px solid ${C.border}` : "none", display: "flex", alignItems: "center", gap: 8 }}>
              <div style={{ width: 20, height: 20, borderRadius: 99, background: C.limeSoft, color: C.lime, fontSize: 11, fontWeight: 700, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>{i + 1}</div>
              <div style={{ fontSize: 11.5, color: C.text }}>{s}</div>
            </div>
          ))}
        </div>
      </Panel>

      <div style={{ marginTop: 14 }}>
        <Panel title="Surrender requests" subtitle="Rider, bike, reason and current status" minH={180}>
          <EntityTable
            highlightId={highlightId}
            onRowClick={onRowClick}
            rows={rows}
            columns={[
              { key: "id", label: "Request ID", render: (r) => <span style={{ fontFamily: FM, color: C.textDim }}>{r.id}</span> },
              { key: "rider", label: "Rider" },
              { key: "bike", label: "Bike ID", render: (r) => <span style={{ fontFamily: FM, color: C.textDim }}>{r.bike}</span> },
              { key: "city", label: "City" },
              { key: "reason", label: "Reason" },
              { key: "status", label: "Status", render: (r) => <Badge label={r.status} color={SURRENDER_STATUS_COLOR[r.status]} /> },
            ]}
          />
        </Panel>
      </div>
    </>
  );
}

/* ============================= INSIGHTS ============================= */
function InsightsTab({ trendData }) {
  return (
    <>
      <div style={{ display: "flex", gap: 14, flexWrap: "wrap", marginBottom: 16 }}>
        <KpiCard icon={TrendingUp} label="Onboarding run-rate" value={LATEST_TOTAL_ONBOARD} sub={`Target ${KPI_TARGET_ONBOARD}/mo`} delta={7.2} accent={C.lime} batteryPct={Math.round((LATEST_TOTAL_ONBOARD / KPI_TARGET_ONBOARD) * 100)} />
        <KpiCard icon={BarChart3} label="Reports auto-generated" value={248} sub="This month, zero manual pulls" delta={12.4} accent={C.teal} />
        <KpiCard icon={ShieldCheck} label="Audit log entries" value={18400} sub="Every AI action, fully traceable" delta={9.1} accent={C.violet} />
        <KpiCard icon={AlertTriangle} label="Anomalies flagged" value={27} sub="Auto-detected, 6 need review" delta={-3.3} invert accent={C.amber} />
      </div>

      <div style={{ display: "flex", gap: 14, flexWrap: "wrap", marginBottom: 14 }}>
        <Panel title="Consolidated KPI trend" subtitle="Leads · onboarded · utilization, normalized" minH={280}>
          <ResponsiveContainer width="100%" height={260}>
            <LineChart data={trendData} margin={{ left: -18, right: 8, top: 8 }}>
              <CartesianGrid stroke="rgba(255,255,255,0.05)" vertical={false} />
              <XAxis dataKey="month" tick={{ fill: C.textFaint, fontSize: 11 }} axisLine={{ stroke: C.border }} tickLine={false} />
              <YAxis tick={{ fill: C.textFaint, fontSize: 11 }} axisLine={false} tickLine={false} />
              <Tooltip content={<CustomTooltip />} />
              <Legend wrapperStyle={{ fontSize: 11, color: C.textDim }} />
              <Line dataKey="leads" name="Leads" stroke={C.teal} strokeWidth={2} dot={{ r: 2.5 }} />
              <Line dataKey="onboarded" name="Onboarded" stroke={C.lime} strokeWidth={2} dot={{ r: 2.5 }} />
              <Line dataKey="util" name="Utilization %" stroke={C.violet} strokeWidth={2} dot={{ r: 2.5 }} />
            </LineChart>
          </ResponsiveContainer>
        </Panel>

        <Panel title="Executive summary" subtitle="Auto-generated narrative from live data" minH={280}>
          <div style={{ display: "flex", flexDirection: "column", gap: 10, marginTop: 6, fontSize: 12.5, color: C.text, lineHeight: 1.6 }}>
            <div style={{ padding: 10, background: "rgba(255,255,255,0.03)", borderRadius: 8, border: `1px solid ${C.border}` }}><b style={{ color: C.lime }}>Growth: </b>Onboarding run-rate up 7.2% MoM; on pace to reach ~55% of the 450/month target by Q3 if current trajectory holds.</div>
            <div style={{ padding: 10, background: "rgba(255,255,255,0.03)", borderRadius: 8, border: `1px solid ${C.border}` }}><b style={{ color: C.amber }}>Watch: </b>Mumbai default rate ticked up 1.2pp this month — 41 riders now eligible for immobilization under the ₹1,500 policy.</div>
            <div style={{ padding: 10, background: "rgba(255,255,255,0.03)", borderRadius: 8, border: `1px solid ${C.border}` }}><b style={{ color: C.blue }}>Opportunity: </b>Cash payments still 14% of collections — digital push could cut reconciliation effort meaningfully.</div>
            <div style={{ padding: 10, background: "rgba(255,255,255,0.03)", borderRadius: 8, border: `1px solid ${C.border}` }}><b style={{ color: C.violet }}>Fleet: </b>Utilization climbed to 76% platform-wide; Kolkata trails at 70% — expansion market still ramping.</div>
          </div>
        </Panel>
      </div>
    </>
  );
}

/* ============================= LIBRARY ============================= */
function LibraryTab({ reports, onDelete, onOpenChat }) {
  return (
    <>
      <div style={{ marginBottom: 18, display: "flex", justifyContent: "space-between", alignItems: "flex-end", flexWrap: "wrap", gap: 10 }}>
        <div>
          <div style={{ fontFamily: FD, fontSize: 16, fontWeight: 600, marginBottom: 4 }}>Report library</div>
          <div style={{ fontSize: 12.5, color: C.textFaint }}>Every report Sparky has generated. Click the card to reopen that chat, or Download to save the file again.</div>
        </div>
        <div style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 12, color: C.textDim }}>
          <PackageSearch size={14} color={C.textFaint} /> {reports.length} saved
        </div>
      </div>

      {reports.length === 0 ? (
        <div style={{ ...glass, borderRadius: 16, padding: "50px 20px", textAlign: "center" }}>
          <Bot size={28} color={C.textFaint} style={{ marginBottom: 10 }} />
          <div style={{ fontSize: 14, color: C.text, fontWeight: 600, marginBottom: 4 }}>No reports yet</div>
          <div style={{ fontSize: 12.5, color: C.textFaint }}>Ask Sparky a question — like "active bikes in Chennai" — and it'll land here.</div>
        </div>
      ) : (
        <div style={{ display: "grid", gridTemplateColumns: "repeat(2, minmax(0,1fr))", gap: 14 }}>
          {reports.map((r) => (
            <div key={r.id} onClick={() => onOpenChat(r)} style={{ ...glass, borderRadius: 14, padding: 16, cursor: "pointer" }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 8 }}>
                <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                  <div style={{ width: 26, height: 26, borderRadius: 8, background: C.limeSoft, display: "flex", alignItems: "center", justifyContent: "center" }}><FileText size={13} color={C.lime} /></div>
                  <div style={{ fontSize: 10.5, color: C.textFaint, fontFamily: FM }}>{r.createdAt}</div>
                  {r.doc && <Badge label={r.doc.type.toUpperCase()} color={C.blue} />}
                </div>
                <div style={{ display: "flex", gap: 6 }}>
                  {r.doc && (
                    <button onClick={(e) => { e.stopPropagation(); downloadReportDoc(r.doc); }} title="Download again" style={{ width: 26, height: 26, borderRadius: 7, border: `1px solid ${C.border}`, background: C.limeSoft, color: C.lime, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center" }}><Download size={12} /></button>
                  )}
                  <button onClick={(e) => { e.stopPropagation(); onDelete(r.id); }} title="Delete" style={{ width: 26, height: 26, borderRadius: 7, border: `1px solid ${C.border}`, background: "transparent", color: C.textDim, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center" }}><Trash2 size={12} /></button>
                </div>
              </div>
              <div style={{ fontSize: 13, fontWeight: 600, color: C.text, marginBottom: 6 }}>"{r.query}"</div>
              <div style={{ fontSize: 12.5, color: C.textDim, lineHeight: 1.6 }}>{r.content}</div>
              <div style={{ display: "flex", alignItems: "center", gap: 5, marginTop: 10, fontSize: 10.5, color: C.textFaint }}><Bot size={11} /> Click card to reopen in Sparky · use the download icon to save the file again</div>
            </div>
          ))}
        </div>
      )}
    </>
  );
}

/* ============================= COMPARE ============================= */
const COMPARE_ROWS = [
  { label: "Data refresh", old: "Manual Excel pulls into Power BI", nu: "Real-time streaming across all agents" },
  { label: "Channels", old: "3 disconnected tools (Vaayushop, QCall, TrackSmart)", nu: "One unified data model and console" },
  { label: "Decisioning", old: "Dashboards show data, humans decide manually", nu: "AI agents act — qualify, remind, escalate — dashboards show outcomes" },
  { label: "IoT / GPS", old: "Separate app (TrackSmart), not linked to CRM", nu: "Native fleet + rider data in one place" },
  { label: "Predictive alerts", old: "None — reactive reporting only", nu: "Predictive maintenance, default risk, no-show scoring" },
  { label: "Audit & compliance", old: "No structured decision trail", nu: "Every AI action logged: actor, result, model version" },
  { label: "Exceptions", old: "Buried in spreadsheets or chat threads", nu: "Human-in-the-loop approval console, one queue" },
  { label: "Cost model", old: "Per-seat BI licensing + multiple vendor fees", nu: "Flat platform cost, full data ownership" },
  { label: "Customization", old: "Generic CRM fields, limited to vendor roadmap", nu: "Built around your exact 6-agent workflow" },
  { label: "Scale readiness", old: "Manual processes cap growth", nu: "Designed for 400–500 onboardings/month target" },
];

function CompareTab() {
  return (
    <>
      <div style={{ marginBottom: 18 }}>
        <div style={{ fontFamily: FD, fontSize: 16, fontWeight: 600, marginBottom: 4 }}>Vaayushop + Power BI vs Sparkride Command Center</div>
        <div style={{ fontSize: 12.5, color: C.textFaint }}>Same underlying data, fundamentally different capability.</div>
      </div>

      <div style={{ display: "flex", gap: 14, marginBottom: 20, flexWrap: "wrap" }}>
        <div style={{ flex: 1, minWidth: 280, ...glass, borderRadius: 16, padding: 16 }}>
          <div style={{ fontSize: 11, fontWeight: 700, color: C.textFaint, letterSpacing: 0.5, marginBottom: 10 }}>CURRENT — VAAYUSHOP + POWER BI</div>
          {COMPARE_ROWS.map((r, i) => (<div key={i} style={{ padding: "9px 0", borderBottom: i < COMPARE_ROWS.length - 1 ? `1px solid rgba(255,255,255,0.05)` : "none" }}><div style={{ fontSize: 10.5, color: C.textFaint, marginBottom: 2 }}>{r.label}</div><div style={{ fontSize: 12.5, color: C.textDim }}>{r.old}</div></div>))}
        </div>
        <div style={{ flex: 1, minWidth: 280, ...glass, borderRadius: 16, padding: 16, border: `1.5px solid ${C.lime}`, boxShadow: `inset 0 1px 0 rgba(255,255,255,0.08), 0 0 40px ${C.limeSoft}` }}>
          <div style={{ fontSize: 11, fontWeight: 700, color: C.lime, letterSpacing: 0.5, marginBottom: 10 }}>PROPOSED — SPARKRIDE COMMAND CENTER</div>
          {COMPARE_ROWS.map((r, i) => (<div key={i} style={{ padding: "9px 0", borderBottom: i < COMPARE_ROWS.length - 1 ? `1px solid rgba(255,255,255,0.05)` : "none" }}><div style={{ fontSize: 10.5, color: C.textFaint, marginBottom: 2 }}>{r.label}</div><div style={{ fontSize: 12.5, color: C.text, fontWeight: 500 }}>{r.nu}</div></div>))}
        </div>
      </div>

      <div style={{ fontFamily: FD, fontSize: 15, fontWeight: 600, marginBottom: 10 }}>Extra features that close the deal</div>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(3, minmax(0,1fr))", gap: 12 }}>
        {[
          { icon: Zap, title: "6 AI agents, not just dashboards", d: "Lead qualification, onboarding, payments, fleet, surrender and insights act autonomously — the dashboard shows outcomes, not just data." },
          { icon: Bot, title: "Sparky — conversational analytics", d: "Ask any question in plain English and get a live number pulled straight from the dashboard, saved for later." },
          { icon: ShieldCheck, title: "Built-in audit & compliance", d: "Every AI decision logged with actor, action, model version and approval — audit-ready out of the box." },
          { icon: Bell, title: "Human-in-the-loop console", d: "One queue for KYC exceptions, high-value leads and finance escalations — nothing falls through the cracks." },
          { icon: BatteryCharging, title: "Predictive fleet health", d: "ML on IoT/GPS telemetry flags maintenance and anomalies before a cycle breaks down." },
          { icon: Users, title: "Role-based views", d: "Ops, finance, fleet and leadership each get a tailored view from one shared source of truth." },
          { icon: Wallet, title: "No per-seat licensing", d: "Flat platform cost vs stacked Vaayushop + QCall + TrackSmart + Power BI subscriptions." },
          { icon: MapPin, title: "Multi-city ready", d: "Mumbai, Chennai and Kolkata today — built to onboard new cities without rework." },
          { icon: Download, title: "One-click reporting", d: "Audit-ready exports for management, investors and regulators — no manual compilation." },
        ].map((f, i) => (
          <div key={i} style={{ ...glass, borderRadius: 14, padding: 14 }}>
            <div style={{ width: 30, height: 30, borderRadius: 8, background: C.limeSoft, display: "flex", alignItems: "center", justifyContent: "center", marginBottom: 10 }}><f.icon size={15} color={C.lime} /></div>
            <div style={{ fontSize: 13, fontWeight: 600, color: C.text, marginBottom: 5 }}>{f.title}</div>
            <div style={{ fontSize: 11.5, color: C.textDim, lineHeight: 1.5 }}>{f.d}</div>
          </div>
        ))}
      </div>
    </>
  );
}
