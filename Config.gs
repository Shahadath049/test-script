// ================================================================
// VECTOR CLASSES — Config.gs  v2.0
// All IDs, column constants, presets. Verified against real data.
// ================================================================

var MONTHLY_SS_ID = '1J3bjZhHbv2NjexmKDuqMpRiX-lweSaCM2iVgjkiPPU4';
var STUDENT_SS_ID = '1FkVHAxJUTFLMMhrzcbRmV0T5WRWbMSEcXjo8_fPHGQg';
var COST_SS_ID    = '1zEna9k8TIfyde9q7fvlH2SCk8mdpELgC68lzquiqS6A';
var NOTEBOOK_IDS  = {
  '26': '1m68ICASoKzrgv5KyWlnE6yKIuZ4tNoGx6HAvpBXcbGQ',
  '27': '1vpVHUBtWAlc_CoAjvY0Y8NUHpNN2lz0O9s1mKFk9Q0Q'
};

// ── Sheet name format: "Batch 27 March 2026" ──────────────────────
// Student info sheets: "Batch 27 Student", "Batch 26 Student Data"
// Cost sheets: "Cost Sheet March 26" (in MONTHLY_SS_ID)

// ── MONTHLY SHEET — 0-based column indices ────────────────────────
var MC = {
  STUDENT_ID:    0,  // A
  FULL_NAME:     1,  // B
  REFERRED_BY:   2,  // C
  PHYSICS:       3,  // D — enrolled checkbox
  CHEMISTRY:     4,  // E
  MATH:          5,  // F — Higher Math
  BIOLOGY:       6,  // G
  BANGLA_ICT:    7,  // H — Bangla & ICT (H=7, NOT English)
  ENGLISH:       8,  // I — English (I=8)
  TOTAL_AMOUNT:  9,  // J — formula (DO NOT WRITE)
  RECEIPT_NO:   10,  // K — receipt number [WRITABLE] (formula removed)
  ADD_DISCOUNT: 11,  // L — manual discount [WRITABLE]
  PREV_DUE:     12,  // M — previous dues [WRITABLE]
  PAYABLE:      13,  // N — month payable formula (DO NOT WRITE)
  TOTAL_PAYABLE:14,  // O — =N+M formula (DO NOT WRITE)
  PAID_AMOUNT:  15,  // P — [WRITABLE]
  TOTAL_DUE:    16,  // Q — =O-P formula (DO NOT WRITE)
  PAY_DATE:     17,  // R — [WRITABLE]
  E_PHY_TOTAL:  18,  // S — Physics exam total [WRITABLE]
  E_PHY_OBT:    19,  // T — Physics exam obtained [WRITABLE]
  E_CHM_TOTAL:  20,  // U
  E_CHM_OBT:    21,  // V
  E_BIO_TOTAL:  22,  // W
  E_BIO_OBT:    23,  // X
  E_ENG_TOTAL:  24,  // Y
  E_ENG_OBT:    25,  // Z
  E_MTH_TOTAL:  26,  // AA
  E_MTH_OBT:    27,  // AB
  E_EX6_TOTAL:  28,  // AC
  E_EX6_OBT:    29,  // AD
  ATT_PHY_TOT:  30,  // AE
  ATT_PHY_ATT:  31,  // AF
  ATT_CHM_TOT:  32,  // AG
  ATT_CHM_ATT:  33,  // AH
  ATT_MTH_TOT:  34,  // AI
  ATT_MTH_ATT:  35,  // AJ
  ATT_BIO_TOT:  36,  // AK
  ATT_BIO_ATT:  37,  // AL
  ATT_ENG_TOT:  38,  // AM
  ATT_ENG_ATT:  39,  // AN
  ATT_BNG_TOT:  40,  // AO
  ATT_BNG_ATT:  41   // AP
};

// ── STUDENT INFO SHEET — 0-based ─────────────────────────────────
var SC = {
  REG_ID: 0, PHOTO: 1, NAME: 2, INSTITUTION: 3, GUARDIAN_NAME: 4,
  DOB: 5, REG_NO: 6, ROLL_NO: 7, ADDRESS: 8, CONTACT: 9,
  GUARDIAN_CONTACT: 10, REFERENCE: 11,
  PHYSICS: 13, CHEMISTRY: 14, H_MATH: 15, BIOLOGY: 16,
  BANGLA: 17, ICT: 18, ENGLISH: 19, ENROLL_DATE: 20
};

// ── COST SHEET — column indices (0-based) ────────────────────────
// Real sheet structure (verified from spreadsheet):
// Row 1: Section headers  (A=MD name, F=Vector Authority Loan)
// Row 2: Col headers      A=Date, B=Reason, C=Amount | E=Date, G=Reason, H=Amount, I=Due
// Row 3+: Data
// Summary block: L5=total Revenue (IMPORTRANGE formula), L6=Vector Authority Loan, L7=MD expenses, L10=Profit
var COST_COLS = {
  // Section A–C: Personal/MD expenses
  EXP_DATE:   0,  // A
  EXP_REASON: 1,  // B
  EXP_AMOUNT: 2,  // C
  // Section E–I: Authority/Teacher payments (col E=index 4, skip D)
  PAY_DATE:   4,  // E
  PAY_BLANK:  5,  // F (section header row only)
  PAY_NAME:   6,  // G
  PAY_AMOUNT: 7,  // H
  PAY_DUE:    8,  // I
  // Summary: L=11, M=12
  SUM_LABEL:  11, // L
  SUM_VALUE:  12  // M
};
var COST_CATEGORIES = [
  'অফিস ভাড়া','বিদ্যুৎ বিল','প্রিন্ট ও ফটোকপি',
  'প্রশ্নপত্র তৈরি','স্টেশনারি','ব্যানার ও মার্কেটিং',
  'ইন্টারনেট ও রিচার্জ','সাজসজ্জা ও মেরামত',
  'শিক্ষকের বেতন','খাবার ও আপ্যায়ন','বিবিধ'
];

// ── FEE RATES ─────────────────────────────────────────────────────
var FEE_RATES = {
  'Physics':800,'Chemistry':800,'Math':800,'Biology':800,
  'Bangla & ICT':600,'English':600
};

// ── SUBJECT → COLUMN MAPS ─────────────────────────────────────────
var SUBJ_ENROLL_COL = {
  'Physics':MC.PHYSICS,'Chemistry':MC.CHEMISTRY,'Math':MC.MATH,
  'Biology':MC.BIOLOGY,'Bangla & ICT':MC.BANGLA_ICT,'English':MC.ENGLISH
};
var SUBJ_ATT_COLS = {
  'Physics':     {total:MC.ATT_PHY_TOT, attended:MC.ATT_PHY_ATT},
  'Chemistry':   {total:MC.ATT_CHM_TOT, attended:MC.ATT_CHM_ATT},
  'Math':        {total:MC.ATT_MTH_TOT, attended:MC.ATT_MTH_ATT},
  'Biology':     {total:MC.ATT_BIO_TOT, attended:MC.ATT_BIO_ATT},
  'English':     {total:MC.ATT_ENG_TOT, attended:MC.ATT_ENG_ATT},
  'Bangla & ICT':{total:MC.ATT_BNG_TOT, attended:MC.ATT_BNG_ATT}
};
var EXAM_SLOT_COLS = [
  {label:'Physics',     total:MC.E_PHY_TOTAL, obtained:MC.E_PHY_OBT},
  {label:'Chemistry',   total:MC.E_CHM_TOTAL, obtained:MC.E_CHM_OBT},
  {label:'Biology',     total:MC.E_BIO_TOTAL, obtained:MC.E_BIO_OBT},
  {label:'English',     total:MC.E_ENG_TOTAL, obtained:MC.E_ENG_OBT},
  {label:'Higher Math', total:MC.E_MTH_TOTAL, obtained:MC.E_MTH_OBT},
  {label:'Exam 6',      total:MC.E_EX6_TOTAL, obtained:MC.E_EX6_OBT}
];

// ── NOTEBOOK PRESETS ──────────────────────────────────────────────
var NOTEBOOK_REVIEWS = [
  {color:'green',  text:'খুব ভালো হয়েছে। এই ভাবেই নোট করতে থাকো।'},
  {color:'green',  text:'তোমার কাজের পরিচ্ছন্নতা প্রশংসার যোগ্য। সাবাশ!'},
  {color:'green',  text:'অধ্যায়টা খুব যত্ন নিয়ে শেষ করেছ, দেখে খুব ভালো লাগলো।'},
  {color:'green',  text:'তোমার নোট করার ধরণ খুবই সুন্দর এবং গোছানো।'},
  {color:'green',  text:'এভাবে নোট করতে থাকো দিন দিন আরো ভালো হবে।'},
  {color:'orange', text:'কাজ ভালো, তবে আরও একটু সময়মতো জমা দিলে ভালো হয়।'},
  {color:'orange', text:'হাতের লেখা আরও স্পষ্ট করার চেষ্টা করো, তাহলে পড়তে সুবিধা হবে।'},
  {color:'orange', text:'কিছু উত্তর অসম্পূর্ণ মনে হচ্ছে। দয়া করে সম্পূর্ণ করার চেষ্টা করবে।'},
  {color:'orange', text:'চিত্রগুলো সুন্দর হয়েছে, তবে পেন্সিল দিয়ে আরও পরিষ্কারভাবে আঁকবে।'},
  {color:'orange', text:'তুমি ভালো করছো, তবে খাতায় তারিখ অনুযায়ী কাজগুলো করলে আরও ভালো হবে।'},
  {color:'red',    text:'তোমার অনেক কাজ বাকি। দ্রুত শেষ করে খাতা জমা দাও।'},
  {color:'red',    text:'খাতার যত্ন নেওয়া প্রয়োজন। তোমার খাতাটি বেশ অগোছালো।'},
  {color:'red',    text:'তুমি ক্লাসে অন্যমনস্ক থাকছো এবং কাজে পিছিয়ে পড়ছো। সতর্ক হও।'},
  {color:'red',    text:'তোমার কাজে অনেক ভুল দেখা যাচ্ছে। মনোযোগ দিয়ে কাজ করতে হবে।'},
  {color:'red',    text:'অবিলম্বে তোমার অভিভাবকের সাথে কথা বলতে হবে। তোমার অগ্রগতি সন্তোষজনক নয়।'}
];

// ── DATA_START_ROW ────────────────────────────────────────────────
var DATA_START_ROW = 3; // 1-indexed; rows 1+2 are headers

// ── MONTHS ────────────────────────────────────────────────────────
var MONTHS = ['January','February','March','April','May','June',
              'July','August','September','October','November','December'];

// ── COLUMNS TO CLEAR on new month sheet ──────────────────────────
// Exam cols S-AD (1-indexed: 19-30), Attendance AE-AP (31-42),
// Paid Amount P (16), Payment Date R (18)
var CLEAR_ON_NEW_MONTH = [16,18,19,20,21,22,23,24,25,26,27,28,29,30,31,32,33,34,35,36,37,38,39,40,41,42];
