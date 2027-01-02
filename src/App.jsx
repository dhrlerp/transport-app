import React, { useEffect, useMemo, useState, useRef } from "react";
import { createClient } from '@supabase/supabase-js';
import jsPDF from 'jspdf';
import autoTable from 'jspdf-autotable';


const supabaseUrl = 'https://oxnmkgmuerxtzcdhsbuc.supabase.co';
const supabaseKey = 'sb_publishable_T_-uBi1pVO3pB4Oi0a5L1Q_2XOftjCI';
const supabase = createClient(supabaseUrl, supabaseKey);
import * as XLSX from "xlsx";
import "./App.css";

const EXPENSE_TYPES = [
  { value: "PARTY_COMMISSION", label: "Party Commission", partyLabel: "Party Name" },
  { value: "COURIER", label: "Courier", partyLabel: "Courier Company Name" },
  { value: "PETROL", label: "Petrol / Diesel", partyLabel: "Vehicle / Pump Name" },
  { value: "STAFF_ADVANCE", label: "Staff Advance", partyLabel: "Staff Name" },
  { value: "STAFF_SALARY", label: "Staff Salary", partyLabel: "Staff Name" },
  { value: "OFFICE_RENT", label: "Office Rent", partyLabel: "Landlord Name" },
  { value: "ROOM_RENT", label: "Room Rent", partyLabel: "Room / Owner Name" },
  { value: "ELECTRICITY", label: "Electricity Bill", partyLabel: "Meter Name" },
  { value: "INTERNET", label: "Internet / Phone", partyLabel: "Provider Name" },
  { value: "TEA_FOOD", label: "Tea / Food", partyLabel: "Shop Name" },
  { value: "REPAIR", label: "Repair / Maintenance", partyLabel: "Vendor Name" },
  { value: "TRANSPORT", label: "Local Transport", partyLabel: "Driver Name" },
  { value: "OTHER", label: "Other Expense", partyLabel: "Name / Description" },
];

// 🔥🔥🔥 PARTY COMMISSION HELPERS 🔥🔥🔥
const PARTY_COMMISSION_TYPE = "PARTY_COMMISSION";
const isPartyCommission = (type) => type === PARTY_COMMISSION_TYPE;

// 🔥 R2 UPLOAD FUNCTION (Direct Browser to R2)
async function uploadToR2(file, folder, fileName) {
  // 1. Vercel API se temporary upload URL lo
  const response = await fetch("/api/upload", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ fileName, fileType: file.type, folder }),
  });

  const data = await response.json();
  if (!data.success) throw new Error(data.error || "URL generation failed");

  // 2. File ko seedha R2 ke URL par bhejo (Vercel ke server se guzare bina)
  const uploadResponse = await fetch(data.uploadUrl, {
    method: "PUT",
    headers: {
      "Content-Type": file.type,
    },
    body: file,
  });

  if (!uploadResponse.ok) {
    throw new Error("R2 Upload failed");
  }

  // 3. Public URL return karo
  return data.publicUrl;
}

// 🔥 Digital Signature
const SIGNATURE_NAME = "Gautam Sharma";

const COMPANY = {
  name: "Delhi Hyderabad Road Lines",
  address:
    "1017, 10th Floor, Shivalik Shilp, Iscon Cross Road, S.G Highway, Ahmedabad",
  mobile: "9327791999 / 9327891999",
  gst: "24ACZPL1421F1ZO",
  state: "Gujarat",
  code: "24",
  email: "cdpr.dhr@gmail.com",
};


// Code mein COMPANY object ke theek niche ye add karo
const getFirmInfo = (currentFirm, defaultCompany) => {
  return {
    name: currentFirm?.firm_name || defaultCompany.name,
    address: currentFirm?.address || defaultCompany.address,
    mobile: currentFirm?.mobile || defaultCompany.mobile,
    gst: currentFirm?.gst || defaultCompany.gst,
    state: currentFirm?.state || defaultCompany.state,
    code: currentFirm?.code || defaultCompany.code,
    email: currentFirm?.email || defaultCompany.email,
  };
};
const emptyCustomer = {
  name: "",
  partyType: "BOTH",
  gst: "",
  address: "",
  state: "",
  mobile: "",
  email: "",
};

const createEmptyAccount = () => ({
  date: new Date().toISOString().slice(0, 10),
  type: "RECEIPT",
  partyName: "",
  amount: "",
  paymentMode: "BANK",
  referenceNo: "",
  billNo: "",
  billIds: [],
  billAllocations: {},
  billTds: {},
  billDeductions: {},
  billNetAmounts: {},
  allocationType: "ON ACCOUNT",
  tdsType: "NO TDS",
  tdsName: "",
  tanNumber: "",
  tdsAmount: "",
  category: "OTHER",
  remarks: "",
  showBillSelector: false,  
});

const emptyVehicle = {
  vehicleNo: "",
  ownerName: "",
  vehicleType: "",
  capacity: "",
  driverName: "",
  driverMobile: "",
  rcNo: "",
  insuranceExpiry: "",
  fitnessExpiry: "",
  permitExpiry: "",
  pucExpiry: "",
  status: "Active",
};

const createEmptyBilty = () => ({
  bilty: "",
  date: new Date().toISOString().slice(0, 10),

  consignorId: "",
  consignor: "",
  consignorAddress: "",
  consignorGST: "",

  consigneeId: "",
  consignee: "",
  consigneeAddress: "",
  consigneeGST: "",

  pickup: "",
  delivery: "",

  material: "",
  actualWeight: "",
  chargeWeight: "",

  freight: "",
  advance: "",

  vehicleId: "",
  vehicle: "",
  vehicleType: "",
  driver: "",
  driverMobile: "",

  loadingDate: "",
  expectedDelivery: "",
  status: "Booked",
  ewayBillNo: "",
  ewayBillExpiry: "",
    ewayBills: [],  // [{no: "", expiry: ""}, ...]

  materialValue: "",
  remarks: "",
});

const createEmptyTrip = () => ({
  tripNo: "",
  tripDate: new Date().toISOString().slice(0, 10),

  biltyId: "",
  biltyNo: "",

  vehicleId: "",
  vehicleNo: "",
  vehicleType: "",
  driverName: "",
  driverMobile: "",

  brokerName: "",

  from: "",
  to: "",

  bookingFreight: 0,
    // ... existing fields ...
  pendingBilties: [],
  selectedBilties: [],

  lorryFreight: "",
  advance: "",

  status: "DISPATCHED",

  receivedDate: "",

  lorryHireBalance: "",

  damageAddition: "",
  damageDeduction: "",
  haltingAddition: "",
  haltingDeduction: "",
  otherAddition: "",
  otherDeduction: "",

  claimAmount: "",
  claimReason: "",

  remarks: "",
ewayBillNo: "",          // E-Way Bill Number
  ewayBillExpiry: "",      // E-Way Bill Expiry Date
  materialValue: "",       // Material Value (₹)
    brokerSlipUrl: "", // 🔥 YE NAYI LINE ADD KARO

});

function getStorage(key, fallback) {
  try {
    const data = localStorage.getItem(key);
    return data ? JSON.parse(data) : fallback;
  } catch {
    return fallback;
  }
}

function money(value) {
  return Number(value || 0).toLocaleString("en-IN");
}

function formatDate(date) {
  if (!date) return "-";

  const parts = String(date).split("-");

  if (parts.length === 3) {
    return `${parts[2]}/${parts[1]}/${parts[0]}`;
  }

  return date;
}

function getNextNumber(items, field, prefix) {
  let max = 0;

  items.forEach((item) => {
    const value = String(item[field] || "");
    const match = value.match(new RegExp(`${prefix}-(\\d+)`));

    if (match) {
      max = Math.max(max, Number(match[1]));
    }
  });

  return `${prefix}-${String(max + 1).padStart(5, "0")}`;
}

function App() {
  const [page, setPage] = useState("dashboard");

  // 🔥🔥🔥 FIRM STATE 🔥🔥🔥
const [firms, setFirms] = useState([]);
const [currentFirm, setCurrentFirm] = useState(null);
const [firmLoading, setFirmLoading] = useState(true);
// 🔥🔥🔥 END 🔥🔥🔥

    // 🔥🔥🔥 YAHAN PASTE KARO — EXPENSE STATES 🔥🔥🔥
  const [expenses, setExpenses] = useState([]);
  const [expenseSearch, setExpenseSearch] = useState("");
  const [expenseTypeFilter, setExpenseTypeFilter] = useState("");
  const [expenseDateFrom, setExpenseDateFrom] = useState("");
  const [expenseDateTo, setExpenseDateTo] = useState("");
  const [editingExpense, setEditingExpense] = useState(null);

  const createEmptyExpense = () => ({
  id: null,
  expenseDate: new Date().toISOString().slice(0, 10),
  expenseType: "",
  partyName: "",
  amount: "",
  paymentMode: "CASH",
  remarks: "",
  billUrl: "",
  // 🔥 PARTY COMMISSION KE LIYE
  biltyId: "",
  biltyNo: "",
  vehicleNo: "",
  loadingDate: "",
  tripId: "",
  tripNo: "",
  bookingFreight: 0,
  lorryHire: 0,
});

  const [expenseForm, setExpenseForm] = useState(createEmptyExpense());
// =========================================================
// BILL SUBMISSION STATE
// =========================================================
const [submissionSearch, setSubmissionSearch] = useState("");
const [editingSubmission, setEditingSubmission] = useState({});

  const [userRole, setUserRole] = useState("STAFF");
    // =========================================================
  // LOGIN STATE
  // =========================================================
  const [isLoggedIn, setIsLoggedIn] = useState(false);
  const [user, setUser] = useState(null);
  const [loginEmail, setLoginEmail] = useState("");
  const [loginPassword, setLoginPassword] = useState("");
  const [loginLoading, setLoginLoading] = useState(false);

  // ===== LOGIN STATE के आसपास या PENDING BILL GENERATE STATE के पास =====
const [showCamera, setShowCamera] = useState(false);
const [cameraSide, setCameraSide] = useState('front');
const webcamRef = useRef(null);

  // 🔥 UTR MODAL STATE
  const [utrModal, setUtrModal] = useState(null);

  // ===== LOGIN STATE के बाद ये डालो =====
const [showResetPassword, setShowResetPassword] = useState(false);
const [newPassword, setNewPassword] = useState("");
const [confirmPassword, setConfirmPassword] = useState("");

  // Check if user is already logged in
  useEffect(() => {
    const { data: authListener } = supabase.auth.onAuthStateChange((event, session) => {
      if (session) {
        setIsLoggedIn(true);
        setUser(session.user);
      } else {
        setIsLoggedIn(false);
        setUser(null);
      }
          // 🆕 NAYA — Password Recovery Event Handle
    if (event === 'PASSWORD_RECOVERY') {
      // Reset password modal dikhao ya page change karo
      setShowResetPassword(true);  // ← yeh state variable banana hoga
      // Ya direct navigate('/reset-password')
    }
    });
    return () => authListener.subscription.unsubscribe();
  }, []);

  const [reportType, setReportType] = useState("BILTY");
const [reportSearch, setReportSearch] = useState("");
const [reportFromDate, setReportFromDate] = useState("");
const [reportToDate, setReportToDate] = useState("");
const [reportCustomer, setReportCustomer] = useState("");
const [reportBroker, setReportBroker] = useState("");
const [reportPeriod, setReportPeriod] = useState("DAY");
  // ===== PENDING BILL GENERATE STATE =====
  const [showBillGenerateModal, setShowBillGenerateModal] = useState(false);
  const [pendingBillData, setPendingBillData] = useState({
    partyName: "",
    partyGST: "",
    partyAddress: "",
    biltyNo: "",
    biltyId: null,
    totalFreight: 0,
    received: 0,
    pending: 0,
    items: [],
   manualBillNo: "",
  manualAmount: "",
  selectedBilties: []   // 🔥 NAYA — multiple bilty IDs
});



  
// =========================================================
  // DAILY TRACKING STATE
  // =========================================================
  const [trackingVehicles, setTrackingVehicles] = useState([]);
  const [trackingStatusUpdate, setTrackingStatusUpdate] = useState({});
  const [dailyTrackingSearch, setDailyTrackingSearch] = useState("");   // ← NAYA NAAM
  const [trackingFilter, setTrackingFilter] = useState("ALL"); // ALL, IN TRANSIT, DELIVERED

  const [customers, setCustomers] = useState([]);
const [vehicles, setVehicles] = useState([]);
const [bilties, setBilties] = useState([]);
const [trips, setTrips] = useState([]);
const [pods, setPods] = useState([]);
const [bills, setBills] = useState([]);
const [accounts, setAccounts] = useState([]);

  // =========================================================
  // CUSTOMER VISITS STATE
  // =========================================================
  const [customerVisits, setCustomerVisits] = useState([]);
  const [visitForm, setVisitForm] = useState({
    id: null,
    visit_date: new Date().toISOString().slice(0, 10),
    customer_type: "NEW CUSTOMER",
    company_name: "",
    mobile: "",
    email: "",
    address: "",
    remarks: "",
    persons: [{ name: "", designation: "", mobile: "", email: "" }]
  });
  const [editingVisit, setEditingVisit] = useState(null);
  const [visitSearch, setVisitSearch] = useState("");
  const [visitTypeFilter, setVisitTypeFilter] = useState("ALL");
  const [visitFromDate, setVisitFromDate] = useState("");
  const [visitToDate, setVisitToDate] = useState("");
  const [visitReportPeriod, setVisitReportPeriod] = useState("DAY");


    const createEmptyBill = () => ({
    id: null,
    billNo: "",
    date: new Date().toISOString().slice(0, 10),
    partyName: "",
    partyGST: "",
    partyAddress: "",
    billType: "TAX INVOICE",
    vchNo: "",
    biltyNo: "",
    deliveryNote: "",
    paymentTerms: "",
    referenceNo: "",
    destination: "",
    termsOfDelivery: "",
    items: [],
    subtotal: 0,
    cgst: 0,
    sgst: 0,
    total: 0,
    igstRate: 5,
    remarks: "",
    createdAt: new Date().toISOString()
  });

    const createEmptyBillItem = () => ({
    id: Date.now(),
    description: "",
    subDescription: "",      // NAYA - for "Ballarpur to Kolkata" type
    hsn: "996519",
    date: new Date().toISOString().slice(0, 10),
    cnNo: "",                // NAYA - C.N. No.
    lorryNo: "",             // NAYA - Lorry No.
    quantity: 1,
    actualWeight: "",        // NAYA
    chargeWeight: "",        // NAYA
    rate: 0,
    amount: 0,
    type: "DEBIT",
    vchType: "SALES",
    vchNo: ""
  });

  const [billForm, setBillForm] = useState(createEmptyBill());
  const [editingBill, setEditingBill] = useState(null);
  const [billSearch, setBillSearch] = useState("");
  const [printBill, setPrintBill] = useState(null);

  // =========================================================
// 🔥 EMAIL BILL STATE
// =========================================================
const [selectedBillsForEmail, setSelectedBillsForEmail] = useState([]);
const [showEmailModal, setShowEmailModal] = useState(false);
const [emailRecipients, setEmailRecipients] = useState([""]);
const [emailSubject, setEmailSubject] = useState("");
const [emailBody, setEmailBody] = useState("");
const [emailSending, setEmailSending] = useState(false);

  // =========================================================
// POD / DELIVERY MANAGEMENT - STATES
// =========================================================

const createEmptyPOD = () => ({
  id: null,

  tripId: "",
  tripNo: "",
  biltyNo: "",

  vehicleNo: "",
  vehicleType: "",
  driverName: "",
  driverMobile: "",

  consignor: "",
  consignee: "",

  from: "",
  to: "",

  dispatchDate: "",
  deliveryDate: "",

  podNo: "",

  status: "IN TRANSIT",

  receivedBy: "",
  receiverMobile: "",

  shortageAmount: "",
  damageAmount: "",
  claimAmount: "",

  remarks: "",
  documentName: "",
  documentType: "",
  documentData: "",
  documentNameBack: "",
  documentTypeBack: "",
  documentDataBack: "",
});



const [podForm, setPodForm] = useState(
  createEmptyPOD()
);

const [editingPOD, setEditingPOD] = useState(null);

const [podSearch, setPodSearch] = useState("");

const [printPOD, setPrintPOD] = useState(null);



const [printMoneyReceipt, setPrintMoneyReceipt] = useState(null);

const [accountForm, setAccountForm] = useState(
  createEmptyAccount()
);

const [editingAccount, setEditingAccount] =
  useState(null);

const [accountSearch, setAccountSearch] =
  useState("");

const [ledgerParty, setLedgerParty] = useState("");
const [
  customerLedgerParty,
  setCustomerLedgerParty
] = useState("");

const [customerLedgerMode, setCustomerLedgerMode] = useState("PENDING");
const [ledgerFinanceYear, setLedgerFinanceYear] = useState("2025-2026");

const [printLedgerData, setPrintLedgerData] = useState(null);

  const [customerForm, setCustomerForm] = useState(emptyCustomer);
  const [vehicleForm, setVehicleForm] = useState(emptyVehicle);
  const [biltyForm, setBiltyForm] = useState(createEmptyBilty());
  const [tripForm, setTripForm] = useState(createEmptyTrip());

  const [editingCustomer, setEditingCustomer] = useState(null);
  const [editingVehicle, setEditingVehicle] = useState(null);
  const [editingBilty, setEditingBilty] = useState(null);
  const [editingTrip, setEditingTrip] = useState(null);

  const [biltyMode, setBiltyMode] = useState("automatic");

  const [customerSearch, setCustomerSearch] = useState("");
  const [vehicleSearch, setVehicleSearch] = useState("");
  const [biltySearch, setBiltySearch] = useState("");
  const [tripSearch, setTripSearch] = useState("");
  const [podReceivedSearch, setPodReceivedSearch] = useState("");

  const [printBilty, setPrintBilty] = useState(null);
  const [printTrip, setPrintTrip] = useState(null);

  // =========================================================
  // LORRY HIRE BALANCE (LHB) STATE
  // =========================================================
  const [lhbSearch, setLhbSearch] = useState("");
  const [lhbTrip, setLhbTrip] = useState(null);
  const [lhbPayTo, setLhbPayTo] = useState("BROKER");
  const [lhbHalting, setLhbHalting] = useState(0);
  const [lhbDamage, setLhbDamage] = useState(0);
  const [lhbCash, setLhbCash] = useState(0);
  const [lhbBank, setLhbBank] = useState(0);
  const [lhbOther, setLhbOther] = useState(0);
  const [lhbRemarks, setLhbRemarks] = useState("");

    // 🔥 LHB HISTORY STATE (नया)
  const [lhbHistory, setLhbHistory] = useState([]);
  const [showHistory, setShowHistory] = useState(false);

    const lhbCurrentTotal = () => {
    if (!lhbTrip || typeof lhbTrip !== 'object') return 0;
    
    // 🔥 Grouped trip hai to totals use karo
    const hire = lhbTrip._totalLorryFreight !== undefined 
      ? Number(lhbTrip._totalLorryFreight) 
      : Number(lhbTrip.lorryFreight || 0);
    
    const advance = lhbTrip._totalAdvance !== undefined 
      ? Number(lhbTrip._totalAdvance) 
      : Number(lhbTrip.advance || 0);
    
    const additions = Number(lhbHalting || 0);
    const deductions = Number(lhbDamage || 0);
    
    return (hire + additions - deductions) - advance;
  };

const lhbPaidTotal = () => {
  return Number(lhbCash || 0) + Number(lhbBank || 0) + Number(lhbOther || 0);
};

const lhbPending = () => {
  return lhbCurrentTotal() - lhbPaidTotal();
};
  
  // 🔥 LHB HISTORY LOAD FUNCTION
  const loadLhbHistory = async (tripNo) => {
    try {
      const { data, error } = await supabase
        .from('lhb_history')
        .select('*')
        .eq('trip_no', tripNo)
        .order('created_at', { ascending: false });

      if (error) throw error;
      setLhbHistory(data || []);
    } catch (e) {
      console.log("History load error:", e);
      setLhbHistory([]);
    }
  };

  // 🔥🔥🔥 FIRM LOAD FUNCTION 🔥🔥🔥
const loadFirms = async () => {
  try {
    const { data, error } = await supabase
      .from('firms')
      .select('*')
      .eq('is_active', true)
      .order('firm_name');
    
    if (error) throw error;
    
    const allFirms = data || [];
    
    // 🔥 STAFF ke liye SIRF PRIMARY firm
    // (userRole abhi default STAFF hai, login ke baad check hoga)
    const isStaff = userRole !== 'ADMIN';
    
    let firmsToShow = allFirms;
    
    if (isStaff) {
      // Sirf primary firm
      const primaryFirm = allFirms.find(f => f.is_primary === true);
      
      if (primaryFirm) {
        firmsToShow = [primaryFirm];
        console.log("🔒 STAFF mode: Only primary firm loaded:", primaryFirm.firm_name);
      } else {
        // Agar koi primary mark nahi hai to pehli firm
        firmsToShow = allFirms.length > 0 ? [allFirms[0]] : [];
        console.warn("⚠️ No primary firm marked, using first firm");
      }
    } else {
      console.log("👑 ADMIN mode: All firms loaded:", allFirms.length);
    }
    
    setFirms(firmsToShow);
    
    // Current firm set karo
    if (isStaff) {
      // Staff ke liye hamesha primary firm
      if (firmsToShow.length > 0) {
        setCurrentFirm(firmsToShow[0]);
        localStorage.setItem('selected_firm_id', firmsToShow[0].id);
      }
    } else {
      // Admin ke liye saved firm ya pehli firm
      const savedFirmId = localStorage.getItem('selected_firm_id');
      const savedFirm = firmsToShow.find(f => String(f.id) === String(savedFirmId));
      
      if (savedFirm) {
        setCurrentFirm(savedFirm);
      } else if (firmsToShow.length > 0) {
        setCurrentFirm(firmsToShow[0]);
        localStorage.setItem('selected_firm_id', firmsToShow[0].id);
      }
    }
  } catch (e) {
    console.error("Firm load error:", e);
    alert("❌ Firm load failed: " + e.message);
  } finally {
    setFirmLoading(false);
  }
};
// =========================================================
// 🔥 LOAD ALL DATA — FIRM WISE FILTER 🔥
// =========================================================
const loadAllData = async () => {
  try {
    // Agar firm select nahi hui to kuch mat karo
    if (!currentFirm) {
      console.log("⚠️ No firm selected, skipping data load");
      return;
    }

    const firmId = currentFirm.id;
    console.log("📂 Loading data for firm:", currentFirm.firm_name);

    // ✅ CUSTOMERS — firm filter
    let { data: customersData } = await supabase
      .from('customers')
      .select('*')
      .eq('firm_id', firmId);
    if (customersData) setCustomers(customersData);

    // ✅ VEHICLES — firm filter
    let { data: vehiclesData } = await supabase
      .from('vehicles')
      .select('*')
      .eq('firm_id', firmId);
    if (vehiclesData) setVehicles(vehiclesData);

    // ✅ BILTIES — firm filter
    let { data: biltiesData } = await supabase
      .from('bilties')
      .select('*')
      .eq('firm_id', firmId);
    if (biltiesData) setBilties(biltiesData);

    // ✅ TRIPS — firm filter + selectedBilties parse
    let { data: tripsData } = await supabase
      .from('trips')
      .select('*')
      .eq('firm_id', firmId);
    if (tripsData) {
      const parsedTrips = tripsData.map(trip => {
        let parsedBilties = [];
        try {
          if (typeof trip.selectedBilties === 'string') {
            parsedBilties = JSON.parse(trip.selectedBilties);
          } else if (Array.isArray(trip.selectedBilties)) {
            parsedBilties = trip.selectedBilties;
          }
        } catch (e) {
          console.warn("Parse error for trip:", trip.tripNo, e);
          parsedBilties = [];
        }
        if (parsedBilties.length === 0 && trip.biltyId) {
          parsedBilties = [trip.biltyId];
        }
        return { ...trip, selectedBilties: parsedBilties };
      });
      setTrips(parsedTrips);
    }

    // ✅ PODS — firm filter
    let { data: podsData } = await supabase
      .from('pods')
      .select('*')
      .eq('firm_id', firmId);
    if (podsData) setPods(podsData);

    // ✅ BILLS — firm filter
    let { data: billsData } = await supabase
      .from('bills')
      .select('*')
      .eq('firm_id', firmId);
    if (billsData) setBills(billsData);

  // ✅ ACCOUNTS — firm filter
let { data: accountsData, error: accError } = await supabase
  .from('accounts')
  .select('*')
  .eq('firm_id', firmId);  // 🔥 YEH LINE HONI CHAHIYE

if (accError) console.log("Error loading accounts:", accError);
if (accountsData) setAccounts(accountsData);

    // ✅ CUSTOMER VISITS — firm filter
    let { data: visitsData } = await supabase
      .from('customer_visits')
      .select('*')
      .eq('firm_id', firmId)
      .order('visit_date', { ascending: false });
    if (visitsData) setCustomerVisits(visitsData);

    // ✅ EXPENSES — firm filter
    let { data: expensesData } = await supabase
      .from('expenses')
      .select('*')
      .eq('firm_id', firmId)
      .order('expense_date', { ascending: false });
    if (expensesData) setExpenses(expensesData);

    // ✅ TRACKING VEHICLES
    let { data: trackingData } = await supabase.from('tracking').select('*');
    if (trackingData) setTrackingVehicles(trackingData);

    console.log("✅ Data loaded for firm:", currentFirm.firm_name);
  } catch (e) {
    console.log("❌ Error loading data:", e);
  }
};

// =========================================================
// 🔥 USE EFFECTS — FIRM LOAD + DATA LOAD 🔥
// =========================================================

// Firm pehle load karo
useEffect(() => {
  loadFirms();
}, []);

// Jab firm change ho to data reload karo
useEffect(() => {
  if (currentFirm) {
    loadAllData();
  }
}, [currentFirm]);  
// =========================================================
  // AUTO-BACKUP   // ← YE NAYA CODE YAHAN PASTE KAREIN
  // =========================================================

  useEffect(() => {
    if (customers.length > 0 || vehicles.length > 0 || bilties.length > 0) {
      try {
        const backupData = {
          customers,
          vehicles,
          bilties,
          trips,
          accounts,
          pods,
          lastUpdated: new Date().toISOString()
        };
        
        localStorage.setItem('dhr_last_backup', JSON.stringify(backupData));
      } catch (e) {
        console.log('Backup error:', e);
      }
    }
  }, [customers, vehicles, bilties, trips, accounts, pods]);

  // =========================================================
  // NAVIGATION
  // =========================================================
  
  const goTop = () => {
    window.scrollTo({
      top: 0,
      behavior: "smooth",
    });
  };

  const login = async (e) => {
  e.preventDefault();
  setLoginLoading(true);
  try {
    const { data, error } = await supabase.auth.signInWithPassword({
      email: loginEmail,
      password: loginPassword,
    });
    if (error) throw error;
    
    // Role fetch karo
    let role = 'STAFF';
    try {
      const { data: userProfile } = await supabase
        .from('user_roles')
        .select('role')
        .eq('id', data.user.id)
        .single();
      role = userProfile?.role || 'STAFF';
      setUserRole(role);
      console.log("✅ Role set:", role);
    } catch (roleError) {
      console.log("⚠️ No role found, setting default STAFF");
      setUserRole('STAFF');
    }
    
    // 🔥 ROLE SET HONE KE BAAD firms dobara load karo
    // Admin ko saari firms dikhengi, staff ko sirf primary
    setTimeout(() => {
      loadFirms();
    }, 100);
    
    alert(`✅ Login successful!\n\n👤 Role: ${role}`);
  } catch (error) {
    alert("❌ Login failed: " + error.message);
  }
  setLoginLoading(false);
};

  const logout = () => {
    supabase.auth.signOut();
    setIsLoggedIn(false);
    setUser(null);
    setPage("dashboard");
  };
    // =========================================================
  // BILL FUNCTIONS
  // =========================================================

  const getNextBillNumber = () => {
    const year = new Date().getFullYear();
    const month = String(new Date().getMonth() + 1).padStart(2, '0');
    
    const existingBills = bills.filter(bill => 
      bill.billNo && bill.billNo.startsWith(`INV-${year}-${month}`)
    );
    
    const nextNumber = existingBills.length + 1;
    return `INV-${year}-${month}-${String(nextNumber).padStart(4, '0')}`;
  };

  const updateBill = (e) => {
    const { name, value } = e.target;
    setBillForm(prev => ({ ...prev, [name]: value }));
  };

  const updateBillItem = (index, field, value) => {
    const updatedItems = [...billForm.items];
    updatedItems[index] = { ...updatedItems[index], [field]: value };
    
    if (field === 'quantity' || field === 'rate') {
      const qty = parseFloat(updatedItems[index].quantity) || 0;
      const rate = parseFloat(updatedItems[index].rate) || 0;
      updatedItems[index].amount = qty * rate;
    }
    
    const subtotal = updatedItems.reduce((sum, item) => sum + (parseFloat(item.amount) || 0), 0);
    const cgst = subtotal * 0.025;
    const sgst = subtotal * 0.025;
    
    setBillForm(prev => ({
      ...prev,
      items: updatedItems,
      subtotal: subtotal,
      cgst: cgst,
      sgst: sgst,
      total: subtotal + cgst + sgst
    }));
  };

  const addBillItem = () => {
    setBillForm(prev => ({
      ...prev,
      items: [...prev.items, { ...createEmptyBillItem(), id: Date.now() + Math.random() }]
    }));
  };

  const removeBillItem = (index) => {
    const updatedItems = billForm.items.filter((_, i) => i !== index);
    const subtotal = updatedItems.reduce((sum, item) => sum + (parseFloat(item.amount) || 0), 0);
    const cgst = subtotal * 0.025;
    const sgst = subtotal * 0.025;
    
    setBillForm(prev => ({
      ...prev,
      items: updatedItems,
      subtotal: subtotal,
      cgst: cgst,
      sgst: sgst,
      total: subtotal + cgst + sgst
    }));
  };

  const selectBillParty = (partyName) => {
    const customer = customers.find(c => c.name === partyName);
    setBillForm(prev => ({
      ...prev,
      partyName: partyName,
      partyGST: customer?.gst || "",
      partyAddress: customer?.address || ""
    }));
  };

   const saveBill = async () => {
  console.log("🚀 SAVE BILL STARTED");
  console.log("📝 billForm:", billForm);
  
  if (!billForm.partyName) { alert("Please select Party/Customer."); return; }
  if (billForm.items.length === 0) { alert("Please add at least one item."); return; }

  // 🔥 BILL NUMBER GENERATE KARO
  let billNo = billForm.billNo;
  if (!billNo) {
    const year = new Date().getFullYear();
    const month = String(new Date().getMonth() + 1).padStart(2, '0');
    const existingBills = bills.filter(b => 
      b.billNo && b.billNo.startsWith(`INV-${year}-${month}`)
    );
    billNo = `INV-${year}-${month}-${String(existingBills.length + 1).padStart(4, '0')}`;
  }

  // 🔥 ITEMS KO STRING/JSON MEIN CONVERT KARO
  const itemsWithStrings = billForm.items.map(item => ({
    ...item,
    rate: String(item.rate || 0),
    amount: String(item.amount || 0),
    quantity: String(item.quantity || 1),
    actualWeight: String(item.actualWeight || 0),
    chargeWeight: String(item.chargeWeight || 0),
  }));

  const finalData = {
    billNo: billNo,
    date: billForm.date || new Date().toISOString().slice(0, 10),
    partyName: billForm.partyName || "",
    partyGST: billForm.partyGST || "",
    partyAddress: billForm.partyAddress || "",
    billType: billForm.billType || "TAX INVOICE",
    vchNo: billForm.vchNo || "",
    biltyNo: billForm.biltyNo || "",
    deliveryNote: billForm.deliveryNote || "",
    paymentTerms: billForm.paymentTerms || "",
    referenceNo: billForm.referenceNo || "",
    destination: billForm.destination || "",
    termsOfDelivery: billForm.termsOfDelivery || "",
    items: itemsWithStrings,
    subtotal: String(billForm.subtotal || 0),
    cgst: String(billForm.cgst || 0),
    sgst: String(billForm.sgst || 0),
    total: String(billForm.total || 0),
    igstRate: String(billForm.igstRate || 5),
    remarks: billForm.remarks || "",
    createdAt: new Date().toISOString(),
    firm_id: currentFirm.id    
  };

  console.log("💾 FINAL DATA SENDING:", finalData);

  try {
    let result;
    if (editingBill && editingBill.id) {
      result = await supabase
        .from('bills')
        .update(finalData)
        .eq('id', editingBill.id);
    } else {
      result = await supabase
        .from('bills')
        .insert([finalData]);
    }
    
    console.log("📊 RESULT:", result);
    
    if (result.error) throw result.error;
    
    alert(`✅ Bill ${billNo} created successfully!`);
    setBillForm(createEmptyBill());
    setEditingBill(null);
    await loadAllData();
  } catch (e) { 
    console.error("❌ ERROR:", e);
    alert("❌ Error: " + e.message); 
  }
};

  const editBill = (bill) => {
    setBillForm({ ...bill });
    setEditingBill(bill);
    setPage("bills");
  };

    const deleteBill = async (id) => {
    if (!window.confirm("Are you sure you want to delete this bill?")) return;
    try {
      let { error } = await supabase.from('bills').delete().eq('id', id);
      if (!error) { loadAllData(); }
    } catch (e) { alert("❌ Error: " + e.message); }
  };

  // =========================================================
// 🔥 GENERATE PROFESSIONAL PDF BILL WITH DIGITAL SIGNATURE
// =========================================================
const generateBillPDF = (bill) => {
    const firmInfo = getFirmInfo(currentFirm, COMPANY); // 🔥 YE LINE ADD KARO
  const doc = new jsPDF('p', 'mm', 'a4');
  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  let yPos = 15;

  // ===== HEADER =====
  doc.setFontSize(20);
  doc.setFont('helvetica', 'bold');
  doc.setTextColor(16, 42, 67);
  doc.text(firmInfo.name, pageWidth / 2, yPos, { align: 'center' });
  yPos += 7;

  doc.setFontSize(9);
  doc.setFont('helvetica', 'normal');
  doc.setTextColor(80, 80, 80);
  doc.text(firmInfo.address, pageWidth / 2, yPos, { align: 'center' });
  yPos += 5;
  doc.text(`Mobile: ${firmInfo.mobile}`, pageWidth / 2, yPos, { align: 'center' });
  yPos += 5;
  doc.text(`GSTIN/UIN: ${firmInfo.gst} | State: ${firmInfo.state}, Code: ${firmInfo.code}`, pageWidth / 2, yPos, { align: 'center' });
  yPos += 5;
  doc.text(`E-Mail: ${firmInfo.email}`, pageWidth / 2, yPos, { align: 'center' });
  yPos += 4;

  // Line
  doc.setDrawColor(16, 42, 67);
  doc.setLineWidth(0.8);
  doc.line(10, yPos, pageWidth - 10, yPos);
  yPos += 3;

  // Title
  doc.setFontSize(14);
  doc.setFont('helvetica', 'bold');
  doc.setTextColor(16, 42, 67);
  doc.text(bill.billType || "TAX INVOICE", pageWidth / 2, yPos, { align: 'center' });
  yPos += 8;

  // ===== INVOICE NO & DATE =====
  doc.setFontSize(10);
  doc.setFont('helvetica', 'bold');
  doc.setTextColor(0, 0, 0);

  doc.setDrawColor(0);
  doc.setLineWidth(0.3);
  doc.rect(10, yPos, pageWidth - 20, 8);

  doc.text(`Invoice No.: ${bill.billNo || "-"}`, 12, yPos + 5.5);
  doc.text(`Date: ${formatDate(bill.date)}`, pageWidth - 12, yPos + 5.5, { align: 'right' });
  yPos += 10;

  // ===== BUYER DETAILS =====
  doc.setFillColor(240, 248, 255);
  doc.rect(10, yPos, pageWidth - 20, 28, 'F');
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(10);
  doc.setTextColor(16, 42, 67);
  doc.text("BILL TO:", 12, yPos + 6);

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(11);
  doc.setTextColor(0, 0, 0);
  doc.text(bill.partyName || "-", 12, yPos + 12);

  doc.setFont('helvetica', 'normal');
  doc.setFontSize(9);
  const addressLines = doc.splitTextToSize(bill.partyAddress || "-", pageWidth - 25);
  doc.text(addressLines.slice(0, 2), 12, yPos + 17);

  doc.setFont('helvetica', 'bold');
  doc.text(`GSTIN: ${bill.partyGST || "-"}`, 12, yPos + 25);
  yPos += 32;

  // ===== ITEMS TABLE =====
  const tableData = bill.items.map((item, idx) => [
    (idx + 1).toString(),
    item.description || "-",
    item.date ? formatDate(item.date) : formatDate(bill.date),
    item.cnNo || bill.biltyNo || "-",
    item.lorryNo || "-",
    item.actualWeight || "-",
    item.chargeWeight || "-",
    `₹${money(item.rate || 0)}`,
    `₹${money(item.amount || 0)}`
  ]);

  const totalAmount = bill.items.reduce((sum, item) => sum + (parseFloat(item.amount) || 0), 0);
  const igstRate = bill.igstRate || 5;
  const igstAmount = (totalAmount * igstRate) / 100;
  const grandTotal = totalAmount + igstAmount;

  autoTable(doc, {
    startY: yPos,
    head: [['#', 'Description', 'Date', 'C.N. No.', 'Lorry No.', 'Act. Wt', 'Chg. Wt', 'Rate', 'Amount']],
    body: tableData,
    theme: 'grid',
    headStyles: {
      fillColor: [16, 42, 67],
      textColor: [255, 255, 255],
      fontStyle: 'bold',
      fontSize: 9,
      halign: 'center'
    },
    bodyStyles: {
      fontSize: 8,
      textColor: [0, 0, 0]
    },
    columnStyles: {
      0: { halign: 'center', cellWidth: 8 },
      1: { cellWidth: 45 },
      2: { halign: 'center', cellWidth: 18 },
      3: { halign: 'center', cellWidth: 22 },
      4: { halign: 'center', cellWidth: 22 },
      5: { halign: 'center', cellWidth: 15 },
      6: { halign: 'center', cellWidth: 15 },
      7: { halign: 'right', cellWidth: 18 },
      8: { halign: 'right', cellWidth: 22 }
    },
    margin: { left: 10, right: 10 }
  });

  yPos = doc.lastAutoTable.finalY + 5;

  // ===== TOTALS =====
  const totalsX = pageWidth - 80;

  doc.setFontSize(9);
  doc.setFont('helvetica', 'normal');
  doc.setTextColor(0, 0, 0);
  doc.text("Subtotal:", totalsX, yPos);
  doc.text(`₹${money(totalAmount)}`, pageWidth - 12, yPos, { align: 'right' });
  yPos += 5;

  doc.text(`IGST ${igstRate}%:`, totalsX, yPos);
  doc.text(`₹${money(igstAmount)}`, pageWidth - 12, yPos, { align: 'right' });
  yPos += 6;

  doc.setFillColor(16, 42, 67);
  doc.rect(totalsX - 2, yPos - 4, 75, 8, 'F');
  doc.setFont('helvetica', 'bold');
  doc.setTextColor(255, 255, 255);
  doc.text("GRAND TOTAL:", totalsX, yPos + 1);
  doc.text(`₹${money(grandTotal)}`, pageWidth - 12, yPos + 1, { align: 'right' });
  yPos += 12;

  // ===== DIGITAL SIGNATURE =====
  doc.setDrawColor(0);
  doc.setLineWidth(0.3);
  doc.setTextColor(0, 0, 0);

  // Digital signature styled name
  doc.setFont('helvetica', 'bolditalic');
  doc.setFontSize(16);
  doc.setTextColor(0, 51, 153);
  doc.text(SIGNATURE_NAME, pageWidth - 65, pageHeight - 40);

  // Signature line
  doc.setDrawColor(0, 51, 153);
  doc.setLineWidth(0.5);
  doc.line(pageWidth - 70, pageHeight - 36, pageWidth - 15, pageHeight - 36);

  // "Digitally Signed" text
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(8);
  doc.setTextColor(0, 128, 0);
  doc.text("✓ Digitally Signed", pageWidth - 65, pageHeight - 32);

  doc.setTextColor(0, 0, 0);
  doc.setFontSize(9);
  doc.setFont('helvetica', 'bold');
  doc.text(`For ${firmInfo.name}`, pageWidth - 65, pageHeight - 27);

  // Footer
  doc.setFont('helvetica', 'italic');
  doc.setFontSize(7);
  doc.setTextColor(120, 120, 120);
  doc.text("This is a computer generated invoice with digital signature.", pageWidth / 2, pageHeight - 10, { align: 'center' });

  // Return as blob
  const pdfBlob = doc.output('blob');
  return pdfBlob;
};

// =========================================================
// 🔥 BLOB TO BASE64
// =========================================================
const blobToBase64 = (blob) => {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onloadend = () => resolve(reader.result.split(',')[1]);
    reader.onerror = reject;
    reader.readAsDataURL(blob);
  });
};

// =========================================================
// 🔥 SEND BILLS EMAIL VIA SUPABASE EDGE FUNCTION
// =========================================================
const sendBillsEmail = async () => {
    const firmInfo = getFirmInfo(currentFirm, COMPANY); // 🔥 YE LINE ADD KARO

  const validEmails = emailRecipients.filter(e => e.trim() && e.includes("@"));

  if (selectedBillsForEmail.length === 0) {
    alert("Please select at least one bill.");
    return;
  }
  if (validEmails.length === 0) {
    alert("Please enter at least one valid email address.");
    return;
  }

  setEmailSending(true);

  try {
    const billsToSend = bills.filter(b => selectedBillsForEmail.includes(b.id));
    const totalAmount = billsToSend.reduce(
      (sum, b) => sum + Number(b.subtotal || b.total || 0),
      0
    );

    const pdfAttachments = [];
    for (const bill of billsToSend) {
      const pdfBlob = generateBillPDF(bill);
      const pdfBase64 = await blobToBase64(pdfBlob);

      pdfAttachments.push({
        filename: `${bill.billNo || "bill"}.pdf`,
        content: pdfBase64,
      });
    }

    let successCount = 0;
    let failCount = 0;
    const errors = [];

    for (const recipient of validEmails) {
      try {
        const response = await fetch(
          `${supabaseUrl}/functions/v1/send-bill-email`,
          {
            method: "POST",
            headers: {
              "Content-Type": "application/json",
              "Authorization": `Bearer ${supabaseKey}`,
            },
            body: JSON.stringify({
              to: recipient,
              subject: emailSubject || `Invoice from ${firmInfo.name}`, // 
              html: `
                <div style="font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto; color: #333;">
                  <div style="background: #102a43; color: white; padding: 20px; text-align: center;">
              <h2 style="margin: 0;">${firmInfo.name}</h2> // 
                    <p style="margin: 5px 0 0; font-size: 13px;">Transport Management System</p>
                  </div>
                  <div style="padding: 25px 20px;">
                    <p>${(emailBody || "").replace(/\n/g, "<br/>")}</p>
                  </div>
                  <div style="background: #f5f7fa; padding: 15px 20px; font-size: 12px; color: #666; border-top: 2px solid #102a43;">
              <strong>${firmInfo.name}</strong><br/> // 
              ${firmInfo.address}<br/> // 
              Mobile: ${firmInfo.mobile}<br/> // 
              GSTIN: ${firmInfo.gst}<br/> // 
              Email: ${firmInfo.email} // 
                  </div>
                </div>
              `,
              attachments: pdfAttachments,
            }),
          }
        );

        const data = await response.json();

        if (!response.ok) {
          throw new Error(data.error || data.message || "Email sending failed");
        }

        successCount++;
        console.log(`✅ Email sent to: ${recipient}`, data);
      } catch (err) {
        failCount++;
        errors.push(`${recipient}: ${err.message}`);
        console.error(`❌ Failed for ${recipient}:`, err);
      }
    }

    if (successCount > 0) {
      alert(
        `✅ Email sent successfully!\n\n` +
        `📧 Recipients: ${successCount}\n` +
        `📄 Bills Attached: ${billsToSend.length}\n` +
        `💰 Total: ₹${money(totalAmount)}`
      );
      setShowEmailModal(false);
      setSelectedBillsForEmail([]);
      setEmailRecipients([""]);
      setEmailSubject("");
      setEmailBody("");
    }

    if (failCount > 0) {
      alert(
        `⚠️ ${failCount} email(s) failed:\n\n` +
        errors.slice(0, 3).join("\n") +
        (errors.length > 3 ? `\n...and ${errors.length - 3} more` : "")
      );
    }

  } catch (e) {
    console.error("Email error:", e);
    alert("❌ Error: " + e.message);
  }

  setEmailSending(false);
};
  const newBill = () => {
    setEditingBill(null);
    setBillForm({
      ...createEmptyBill(),
      billNo: getNextBillNumber()
    });
    setPage("bills");
  };


  // 🔥 Finance Year Range Generator
const getFinanceYearRange = (fy) => {
  const [startYear, endYear] = fy.split("-").map(Number);
  return {
    from: `${startYear}-04-01`,
    to: `${endYear}-03-31`,
  };
};

// 🔥 Finance Year List
const FINANCE_YEARS = ["2023-2024", "2024-2025", "2025-2026", "2026-2027", "2027-2028"];


  // =========================================================
  // BILTY NUMBER
  // =========================================================

  const getNextBiltyNumber = () => {
    const year = new Date().getFullYear();

    let max = 0;

    bilties.forEach((item) => {
      const match = String(item.bilty || "").match(
        new RegExp(`DHR-${year}-(\\d+)`)
      );

      if (match) {
        max = Math.max(max, Number(match[1]));
      }
    });

    return `DHR-${year}-${String(max + 1).padStart(5, "0")}`;
  };

  const getNextTripNumber = () => {
    return getNextNumber(trips, "tripNo", "TRIP");
  };

  // =========================================================
  // CUSTOMER
  // =========================================================

  const updateCustomer = (e) => {
    const { name, value } = e.target;

    setCustomerForm((prev) => ({
      ...prev,
      [name]: value,
    }));
  };

   const fetchGST = async () => {
  const gst = customerForm.gst.trim().toUpperCase();

  if (!gst) {
    alert("GST Number enter karein.");
    return;
  }

  if (gst.length !== 15) {
    alert("GST Number 15 characters ka hona chahiye.");
    return;
  }

  try {
    // ✅ PROXY API USE KARO (CORS bypass)
    const response = await fetch(`https://api.allorigins.win/raw?url=https://services.gst.gov.in/services/api/gstinfo?gstin=${gst}`);
    const data = await response.json();
    console.log("API Response:", data);

    if (data && data.lgnm) {
      setCustomerForm(prev => ({
        ...prev,
        gst: gst,
        name: data.lgnm || "",
        address: data.adr || "",
        state: data.stcd || "",
        stateCode: gst.substring(0, 2),
      }));
      alert("✅ GST details fetched successfully!");
    } else {
      alert("❌ GSTIN details nahi mili. Sahi number check karein.");
    }
  } catch (error) {
    console.error("Fetch Error:", error);
    alert("❌ GST API Error: Manually enter details.");
  }
};
   const saveCustomer = async () => {
  const name = customerForm.name.trim();
  const gst = customerForm.gst.trim().toUpperCase();
  
  if (!name) { alert("Customer / Party Name enter karein."); return; }
  if (!gst) { alert("GST Number enter karein."); return; }
  if (gst.length !== 15) { alert("GST Number 15 characters ka hona chahiye."); return; }

  try {
    // 🔥 SIRF EXISTING COLUMNS BHEJO - stateCode HATAO
    const customerData = {
  name: name,
  gst: gst,
  partyType: customerForm.partyType || "BOTH",
  address: customerForm.address || "",
  state: customerForm.state || "",
  mobile: customerForm.mobile || "",
  email: customerForm.email || "",
  firm_id: currentFirm?.id || null,  // 🔥 YE LINE ADD KARO
};
    
    console.log("📝 Saving customer:", customerData);

    if (editingCustomer) {
      let { error } = await supabase
        .from('customers')
        .update(customerData)
        .eq('id', editingCustomer);
      if (error) throw error;
      alert("✅ Customer updated successfully.");
    } else {
      let { error } = await supabase
        .from('customers')
        .insert([customerData]);
      if (error) throw error;
      alert("✅ Customer saved successfully.");
    }
    
    setCustomerForm({ ...emptyCustomer });
    setEditingCustomer(null);
    await loadAllData();
    
  } catch (e) { 
    console.error("❌ Save error:", e);
    alert("❌ Error: " + e.message); 
  }
};
  const editCustomer = (customer) => {
    setCustomerForm({
      ...emptyCustomer,
      ...customer,
    });

    setEditingCustomer(customer.id);
    setPage("customers");
    goTop();
  };

    const deleteCustomer = async (id) => {
    if (!window.confirm("Kya aap is customer ko delete karna chahte hain?")) return;
    try {
      let { error } = await supabase.from('customers').delete().eq('id', id);
      if (!error) { loadAllData(); }
    } catch (e) { alert("❌ Error: " + e.message); }
  };

  const customerRoleLabel = (type) => {
    if (type === "CONSIGNOR") return "C/NOR";
    if (type === "CONSIGNEE") return "C/NEE";
    return "C/NOR + C/NEE";
  };

  // =========================================================
  // VEHICLE
  // =========================================================

  const updateVehicle = (e) => {
    const { name, value } = e.target;

    setVehicleForm((prev) => ({
      ...prev,
      [name]: value,
    }));
  };

  const fetchVehicle = () => {
    const number = vehicleForm.vehicleNo.trim().toUpperCase();

    if (!number) {
      alert("Vehicle Number enter karein.");
      return;
    }

    setVehicleForm((prev) => ({
      ...prev,
      vehicleNo: number,
      ownerName: prev.ownerName || "Vehicle Owner",
      vehicleType: prev.vehicleType || "32 Feet",
      capacity: prev.capacity || "25000",
    }));

    alert(
      "Demo vehicle details fill hui hain. Actual RTO API baad mein connect ki ja sakti hai."
    );
  };

   const saveVehicle = async () => {
    const number = vehicleForm.vehicleNo.trim().toUpperCase();

    if (!number) {
      alert("Vehicle Number enter karein.");
      return;
    }

    if (!vehicleForm.vehicleType) {
      alert("Vehicle Type select karein.");
      return;
    }

    // 🔥 DUPLICATE CHECK — Same vehicle number already exists?
    const duplicateVehicle = vehicles.find(
      (item) => 
        String(item.vehicleNo || "").trim().toUpperCase() === number &&
        String(item.id) !== String(editingVehicle)  // Edit mode mein khud ko ignore karo
    );

    if (duplicateVehicle) {
      alert(`❌ Vehicle "${number}" already exists!\n\nPlease edit karke change karein.`);
      return;
    }

       try {
      if (editingVehicle) {
        let { error } = await supabase
          .from('vehicles')
          .update({ 
            ...vehicleForm, 
            vehicleNo: number,
            firm_id: currentFirm?.id || null      // 🔥 YE LINE ADD KARO
          })
          .eq('id', editingVehicle)
          .eq('firm_id', currentFirm?.id);        // 🔥 YE LINE ADD KARO
        if (error) throw error;
        alert("✅ Vehicle updated successfully.");
      } else {
        let { error } = await supabase
          .from('vehicles')
          .insert([{ 
            ...vehicleForm, 
            vehicleNo: number,
            firm_id: currentFirm?.id || null      // 🔥 YE LINE ADD KARO
          }]);
        if (error) throw error;
        alert("✅ Vehicle saved successfully.");
      }
      setVehicleForm({ ...emptyVehicle });
      setEditingVehicle(null);
      loadAllData();
    } catch (e) {
      alert("❌ Error: " + e.message);
    }
  };
  // =========================================================
  // BILTY
  // =========================================================

  const updateBilty = (e) => {
    const { name, value } = e.target;

    setBiltyForm((prev) => ({
      ...prev,
      [name]: value,
    }));
  };

  const selectConsignor = (id) => {
    if (!id) {
      setBiltyForm((prev) => ({
        ...prev,
        consignorId: "",
        consignor: "",
        consignorAddress: "",
        consignorGST: "",
      }));
      return;
    }

    const customer = customers.find(
      (item) => String(item.id) === String(id)
    );

    if (!customer) return;

    setBiltyForm((prev) => ({
      ...prev,
      consignorId: customer.id,
      consignor: customer.name,
      consignorAddress: customer.address,
      consignorGST: customer.gst,
    }));
  };

  const selectConsignee = (id) => {
    if (!id) {
      setBiltyForm((prev) => ({
        ...prev,
        consigneeId: "",
        consignee: "",
        consigneeAddress: "",
        consigneeGST: "",
      }));
      return;
    }

    const customer = customers.find(
      (item) => String(item.id) === String(id)
    );

    if (!customer) return;

    setBiltyForm((prev) => ({
      ...prev,
      consigneeId: customer.id,
      consignee: customer.name,
      consigneeAddress: customer.address,
      consigneeGST: customer.gst,
    }));
  };

  const selectVehicle = (id) => {
    if (!id) {
      setBiltyForm((prev) => ({
        ...prev,
        vehicleId: "",
        vehicle: "",
        vehicleType: "",
        driver: "",
        driverMobile: "",
      }));
      return;
    }

    const vehicle = vehicles.find(
      (item) => String(item.id) === String(id)
    );

    if (!vehicle) return;

    setBiltyForm((prev) => ({
      ...prev,
      vehicleId: vehicle.id,
      vehicle: vehicle.vehicleNo,
      vehicleType: vehicle.vehicleType,
      driver: vehicle.driverName,
      driverMobile: vehicle.driverMobile,
    }));
  };

    const saveBilty = async () => {
  console.log("🚀 SAVE BILTY STARTED");
  console.log("📝 biltyForm:", biltyForm);
  
  // 🔥 YE CHECK KARO - KYA VALUES AA RAHI HAIN?
  console.log("consignorId:", biltyForm.consignorId);
  console.log("consigneeId:", biltyForm.consigneeId);
  console.log("vehicleId:", biltyForm.vehicleId);
  console.log("material:", biltyForm.material);
  console.log("actualWeight:", biltyForm.actualWeight);
  console.log("chargeWeight:", biltyForm.chargeWeight);
  
  if (!biltyForm.consignorId) { alert("Consignor select karein."); return; }
  if (!biltyForm.consigneeId) { alert("Consignee select karein."); return; }
  if (!biltyForm.vehicleId) { alert("Vehicle select karein."); return; }
  if (!biltyForm.material.trim()) { alert("Material enter karein."); return; }
  if (!biltyForm.actualWeight) { alert("Actual Weight enter karein."); return; }
  if (!biltyForm.chargeWeight) { alert("Charge Weight enter karein."); return; }

  let biltyNumber = biltyForm.bilty;
  if (!editingBilty && biltyMode === "automatic") { 
    biltyNumber = getNextBiltyNumber(); 
  }
  if (!biltyNumber.trim()) { alert("Bilty Number enter karein."); return; }

  // 🔥 DUPLICATE BILTY CHECK
  const existingBilty = bilties.find((item) => 
    String(item.bilty || "").trim().toUpperCase() === String(biltyNumber).trim().toUpperCase() &&
    String(item.id) !== String(editingBilty?.id)
  );
  if (existingBilty) { alert(`❌ Bilty "${biltyNumber}" already exists!`); return; }

 const finalData = {
    bilty: biltyNumber,
    date: biltyForm.date || new Date().toISOString().slice(0, 10),
    
    //  CONSIGNOR DETAILS
    consignorId: biltyForm.consignorId || "",
    consignor: biltyForm.consignor || "",
    consignorAddress: biltyForm.consignorAddress || "",   // 
    consignorGST: biltyForm.consignorGST || "",           
    
    //  CONSIGNEE DETAILS
    consigneeId: biltyForm.consigneeId || "",
    consignee: biltyForm.consignee || "",
    consigneeAddress: biltyForm.consigneeAddress || "",   
    consigneeGST: biltyForm.consigneeGST || "",           
    
    pickup: biltyForm.pickup || "",
    delivery: biltyForm.delivery || "",
    material: biltyForm.material || "",
    actualWeight: String(biltyForm.actualWeight || 0),
    chargeWeight: String(biltyForm.chargeWeight || 0),
    freight: String(biltyForm.freight || 0),
    advance: String(biltyForm.advance || 0),
    vehicle: biltyForm.vehicle || "",
    vehicleType: biltyForm.vehicleType || "",
    driver: biltyForm.driver || "",
    driverMobile: biltyForm.driverMobile || "",
    loadingDate: biltyForm.loadingDate || null,
    expectedDelivery: biltyForm.expectedDelivery || null,
    status: biltyForm.status || "Booked",
    ewayBillNo: biltyForm.ewayBillNo || "",
    ewayBillExpiry: biltyForm.ewayBillExpiry || "",
    ewayBills: biltyForm.ewayBills || [],
    materialValue: String(biltyForm.materialValue || 0),
    remarks: biltyForm.remarks || "",
    firm_id: currentFirm?.id || null,
};
  console.log("💾 FINAL DATA SENDING:", finalData);

  try {
    let result;
    if (editingBilty && editingBilty.id) {
      result = await supabase
        .from('bilties')
        .update(finalData)
        .eq('id', editingBilty.id);
    } else {
      result = await supabase
        .from('bilties')
        .insert([finalData]);
    }
    
    console.log("📊 RESULT:", result);
    
    if (result.error) throw result.error;
    
    alert(`✅ Bilty ${biltyNumber} successfully created.`);
    setBiltyForm(createEmptyBilty());
    setEditingBilty(null);
    await loadAllData();
  } catch (e) { 
    console.error("❌ ERROR:", e);
    alert("❌ Error: " + e.message); 
  }
};

    const deleteBilty = async (id) => {
    if (!window.confirm("Kya aap is Bilty ko delete karna chahte hain?")) return;
    try {
      let { error } = await supabase.from('bilties').delete().eq('id', id);
      if (!error) { loadAllData(); }
    } catch (e) { alert("❌ Error: " + e.message); }
  };
  const newBilty = () => {
    setEditingBilty(null);
    setBiltyMode("automatic");

    setBiltyForm({
      ...createEmptyBilty(),
      bilty: getNextBiltyNumber(),
    });

    setPage("bilty");
    goTop();
  };

  const editBilty = (item) => {
  setBiltyForm({
    ...createEmptyBilty(),
    ...item,
    consignorId: item.consignorId || "",
    consigneeId: item.consigneeId || "",
    vehicleId: item.vehicleId || "",
  });
  setEditingBilty(item);
  setPage("bilty");
  goTop();
};

  // =========================================================
  // TRIP
  // =========================================================

  const updateTrip = (e) => {
    const { name, value } = e.target;

    setTripForm((prev) => ({
      ...prev,
      [name]: value,
    }));
  };

const selectTripBilty = (id) => {
  if (!id) {
    setTripForm((prev) => ({
      ...prev,
      biltyId: "",
      biltyNo: "",
      vehicleId: "",
      vehicleNo: "",
      vehicleType: "",
      driverName: "",
      driverMobile: "",
      from: "",
      to: "",
      bookingFreight: 0,
      pendingBilties: [],
      selectedBilties: [],
    }));
    return;
  }

  const bilty = bilties.find(
    (item) => String(item.id) === String(id)
  );

  if (!bilty) return;

  const vehicle = vehicles.find(
    (item) => String(item.id) === String(bilty.vehicleId)
  );

  // 🔥🔥 SABSE IMPORTANT CHANGE 🔥🔥
  // Saari trips ki SAARI bilty IDs nikaalo (selectedBilties array se)
  const allTripBiltyIds = [];
  
  trips.forEach(trip => {
    // Edit mode me current trip ko ignore karo
    if (editingTrip && String(trip.id) === String(editingTrip.id)) return;
    
    // selectedBilties array se saari IDs lo
    if (trip.selectedBilties && Array.isArray(trip.selectedBilties)) {
      trip.selectedBilties.forEach(bId => {
        allTripBiltyIds.push(String(bId));
      });
    }
    
    // Purani trips ke liye biltyId bhi check karo
    if (trip.biltyId) {
      allTripBiltyIds.push(String(trip.biltyId));
    }
  });
  
  console.log("🔍 Already Used Bilty IDs:", allTripBiltyIds);
  console.log("🔍 Current Bilty ID:", String(bilty.id));
  
  // 🔥 PENDING BILTIES: Sirf wahi jo kisi trip me NAHI gayi
  const pendingBilties = bilties.filter(
    (item) => 
      String(item.vehicleId) === String(bilty.vehicleId) && 
      item.status !== "Delivered" &&
      !allTripBiltyIds.includes(String(item.id))
  );
  
  console.log("📦 Pending Bilties:", pendingBilties.map(b => b.bilty));

  const selectedIds = [bilty.id];
  const totalFreight = bilties
    .filter(item => selectedIds.includes(item.id))
    .reduce((sum, item) => sum + Number(item.freight || 0), 0);

  setTripForm((prev) => ({
    ...prev,
    biltyId: bilty.id,
    biltyNo: bilty.bilty,
    vehicleId: bilty.vehicleId || "",
    vehicleNo: bilty.vehicle || vehicle?.vehicleNo || "",
    vehicleType: bilty.vehicleType || vehicle?.vehicleType || "",
    driverName: bilty.driver || vehicle?.driverName || "",
    driverMobile: bilty.driverMobile || vehicle?.driverMobile || "",
    from: bilty.pickup || "",
    to: bilty.delivery || "",
    bookingFreight: totalFreight,
    pendingBilties: pendingBilties,
    selectedBilties: selectedIds,
  }));
};
  const selectTripVehicle = (id) => {
    if (!id) {
      setTripForm((prev) => ({
        ...prev,
        vehicleId: "",
        vehicleNo: "",
        vehicleType: "",
        driverName: "",
        driverMobile: "",
      }));

      return;
    }

    const vehicle = vehicles.find(
      (item) => String(item.id) === String(id)
    );

    if (!vehicle) return;

    setTripForm((prev) => ({
      ...prev,
      vehicleId: vehicle.id,
      vehicleNo: vehicle.vehicleNo,
      vehicleType: vehicle.vehicleType,
      driverName: vehicle.driverName,
      driverMobile: vehicle.driverMobile,
    }));
  };

  const tripTotals = useMemo(() => {
    const lorryFreight = Number(tripForm.lorryFreight || 0);
    const advance = Number(tripForm.advance || 0);

    const damageAddition = Number(tripForm.damageAddition || 0);
    const damageDeduction = Number(tripForm.damageDeduction || 0);

    const haltingAddition = Number(tripForm.haltingAddition || 0);
    const haltingDeduction = Number(tripForm.haltingDeduction || 0);

    const otherAddition = Number(tripForm.otherAddition || 0);
    const otherDeduction = Number(tripForm.otherDeduction || 0);

    const additions =
      damageAddition + haltingAddition + otherAddition;

    const deductions =
      damageDeduction + haltingDeduction + otherDeduction;

    const adjustedLorryHire =
      lorryFreight + additions - deductions;

    const balance =
      adjustedLorryHire - advance;

    const bookingFreight =
      Number(tripForm.bookingFreight || 0);

    const margin =
      bookingFreight - lorryFreight;

    const marginPercent =
      bookingFreight > 0
        ? (margin / bookingFreight) * 100
        : 0;

    return {
      lorryFreight,
      advance,
      additions,
      deductions,
      adjustedLorryHire,
      balance,
      bookingFreight,
      margin,
      marginPercent,
    };
  }, [tripForm]);

        const saveTrip = async () => {
    console.log("🚀 SAVE TRIP STARTED");
    console.log("📝 tripForm:", tripForm);
    
    if (!tripForm.biltyId) { alert("Bilty select karein."); return; }
    if (!tripForm.vehicleId) { alert("Vehicle select karein."); return; }
    if (!tripForm.lorryFreight) { alert("Lorry Freight enter karein."); return; }

    // 🔥 SELECTED BILTIES
    const selectedBilties = Array.isArray(tripForm.selectedBilties) 
      ? tripForm.selectedBilties 
      : [];
    
    if (selectedBilties.length === 0) { 
      alert("At least one Bilty select karein."); 
      return; 
    }

    console.log("🔍 Selected Bilty IDs:", selectedBilties);

    // 🔥 TOTAL FREIGHT
    const totalFreight = bilties
      .filter(b => selectedBilties.includes(b.id))
      .reduce((sum, b) => sum + Number(b.freight || 0), 0);

    // =====================================================
    // EDIT MODE
    // =====================================================
    if (editingTrip && editingTrip.id) {
      const mainBilty = bilties.find(b => String(b.id) === String(selectedBilties[0]));

      const tripData = {
        tripNo: tripForm.tripNo || getNextTripNumber(),
        tripDate: tripForm.tripDate || new Date().toISOString().slice(0, 10),
        biltyId: mainBilty?.id || "",
        biltyNo: mainBilty?.bilty || "",
        selectedBilties: JSON.stringify(selectedBilties),
        vehicleId: tripForm.vehicleId || "",
        vehicleNo: tripForm.vehicleNo || "",
        vehicleType: tripForm.vehicleType || "",
        driverName: tripForm.driverName || "",
        driverMobile: tripForm.driverMobile || "",
        brokerName: tripForm.brokerName || "",
        from: tripForm.from || "",
        to: tripForm.to || "",
        bookingFreight: String(totalFreight || 0),
        lorryFreight: String(tripForm.lorryFreight || 0),
        advance: String(tripForm.advance || 0),
        status: tripForm.status || "DISPATCHED",
        receivedDate: tripForm.receivedDate || null,
        lorryHireBalance: String(tripForm.lorryHireBalance || 0),
        damageAddition: String(tripForm.damageAddition || 0),
        damageDeduction: String(tripForm.damageDeduction || 0),
        haltingAddition: String(tripForm.haltingAddition || 0),
        haltingDeduction: String(tripForm.haltingDeduction || 0),
        otherAddition: String(tripForm.otherAddition || 0),
        otherDeduction: String(tripForm.otherDeduction || 0),
        claimAmount: String(tripForm.claimAmount || 0),
        claimReason: tripForm.claimReason || "",
        remarks: tripForm.remarks || "",
        ewayBillNo: tripForm.ewayBillNo || "",
        ewayBillExpiry: tripForm.ewayBillExpiry || null,
        materialValue: String(tripForm.materialValue || 0),
                brokerSlipUrl: tripForm.brokerSlipUrl || "", // 🔥 YE LINE ADD KARO
                  firm_id: currentFirm?.id || null,  // 🔥 YE LINE ADD KARO


      };

      try {
        const result = await supabase
          .from('trips')
          .update(tripData)
          .eq('id', editingTrip.id);
        
        if (result.error) throw result.error;
        
        alert(`✅ Trip ${tripData.tripNo} updated successfully!`);
        setTripForm(createEmptyTrip());
        setEditingTrip(null);
        await loadAllData();
      } catch (e) { 
        console.error("❌ ERROR:", e);
        alert("❌ Error: " + e.message); 
      }
      return;
    }

    // =====================================================
    // CREATE MODE - हर bilty के लिए अलग row insert
    // =====================================================
    const baseTripNo = tripForm.tripNo || getNextTripNumber();
    const lorryFreightTotal = Number(tripForm.lorryFreight || 0);
    const advanceTotal = Number(tripForm.advance || 0);

    // 🔥 सब selected bilty objects निकालो
    const selectedBiltyObjects = bilties.filter(b => 
      selectedBilties.includes(b.id)
    );

    console.log("📦 Selected Bilty Objects:", selectedBiltyObjects.length);

    // 🔥 Total booking freight
    const totalBookingFreight = selectedBiltyObjects.reduce(
      (sum, b) => sum + Number(b.freight || 0), 
      0
    );

    // 🔥 हर bilty के लिए एक row बनाओ
    const tripRecords = [];
    const allSelectedIds = selectedBilties.map(id => String(id));

    selectedBiltyObjects.forEach((bilty, idx) => {
      const biltyFreight = Number(bilty.freight || 0);

      // Proportional distribution
      const ratio = totalBookingFreight > 0 
        ? biltyFreight / totalBookingFreight 
        : (1 / selectedBiltyObjects.length);
      
      const biltyLorryFreight = lorryFreightTotal * ratio;
      const biltyAdvance = advanceTotal * ratio;
      const biltyBalance = biltyLorryFreight - biltyAdvance;

      const isFirst = idx === 0;

      const tripData = {
        tripNo: baseTripNo,
        tripDate: tripForm.tripDate || new Date().toISOString().slice(0, 10),
        biltyId: bilty.id,
        biltyNo: bilty.bilty,
        // 🔥🔥🔥 ये सबसे important है — JSON STRING में सबकी IDs
        selectedBilties: JSON.stringify(allSelectedIds),
        vehicleId: tripForm.vehicleId || "",
        vehicleNo: tripForm.vehicleNo || "",
        vehicleType: tripForm.vehicleType || "",
        driverName: tripForm.driverName || "",
        driverMobile: tripForm.driverMobile || "",
        brokerName: tripForm.brokerName || "",
        from: bilty.pickup || tripForm.from || "",
        to: bilty.delivery || tripForm.to || "",
        bookingFreight: String(biltyFreight),
        lorryFreight: String(biltyLorryFreight.toFixed(2)),
        advance: String(biltyAdvance.toFixed(2)),
        status: tripForm.status || "DISPATCHED",
        receivedDate: tripForm.receivedDate || null,
        lorryHireBalance: String(biltyBalance.toFixed(2)),
        damageAddition: isFirst ? String(tripForm.damageAddition || 0) : "0",
        damageDeduction: isFirst ? String(tripForm.damageDeduction || 0) : "0",
        haltingAddition: isFirst ? String(tripForm.haltingAddition || 0) : "0",
        haltingDeduction: isFirst ? String(tripForm.haltingDeduction || 0) : "0",
        otherAddition: isFirst ? String(tripForm.otherAddition || 0) : "0",
        otherDeduction: isFirst ? String(tripForm.otherDeduction || 0) : "0",
        claimAmount: isFirst ? String(tripForm.claimAmount || 0) : "0",
        claimReason: isFirst ? (tripForm.claimReason || "") : "",
        remarks: tripForm.remarks || "",
        ewayBillNo: tripForm.ewayBillNo || "",
        ewayBillExpiry: tripForm.ewayBillExpiry || null,
        materialValue: String(tripForm.materialValue || 0),
          firm_id: currentFirm?.id || null,  // 🔥 YE LINE ADD KARO

      };

      tripRecords.push(tripData);
    });

    console.log("📊 TRIP RECORDS TO INSERT:", tripRecords.length);
    console.log("📦 TRIP RECORDS:", tripRecords);

    try {
      // 🔥 BULK INSERT — सब rows एक साथ
      const result = await supabase
        .from('trips')
        .insert(tripRecords);
      
      if (result.error) throw result.error;
      
      // बिल्टी status update
      for (const biltyId of selectedBilties) {
        await supabase
          .from('bilties')
          .update({ status: 'Dispatched' })
          .eq('id', biltyId);
      }
      
      alert(
        `✅ Trip ${baseTripNo} created!\n\n` +
        `📦 ${tripRecords.length} Bilty(s):\n` +
        tripRecords.map(t => `• ${t.biltyNo} → ₹${t.bookingFreight}`).join('\n')
      );
      
      setTripForm(createEmptyTrip());
      setEditingTrip(null);
      await loadAllData();
      
    } catch (e) { 
      console.error("❌ ERROR:", e);
      alert("❌ Error: " + e.message); 
    }
  };
    const deleteTrip = async (id) => {
    if (!window.confirm("Kya aap is Trip ko delete karna chahte hain?")) return;
    try {
      let { error } = await supabase.from('trips').delete().eq('id', id);
      if (!error) { loadAllData(); }
    } catch (e) { alert("❌ Error: " + e.message); }
  };

  // 🔥🔥🔥 EXPENSE FUNCTIONS — PARTY COMMISSION AUTO UPDATE 🔥🔥🔥
const updateExpense = (e) => {
  const { name, value } = e.target;
  setExpenseForm((prev) => ({ ...prev, [name]: value }));
};

const selectExpenseBilty = (biltyId) => {
  if (!biltyId) {
    setExpenseForm((prev) => ({
      ...prev,
      biltyId: "",
      biltyNo: "",
      vehicleNo: "",
      loadingDate: "",
      tripId: "",
      tripNo: "",
      bookingFreight: 0,
      lorryHire: 0,
    }));
    return;
  }

  const bilty = bilties.find((b) => String(b.id) === String(biltyId));
  if (!bilty) return;

  const linkedTrip = trips.find(
    (t) =>
      String(t.biltyId) === String(biltyId) ||
      (Array.isArray(t.selectedBilties) &&
        t.selectedBilties.some((id) => String(id) === String(biltyId)))
  );

  setExpenseForm((prev) => ({
    ...prev,
    biltyId: bilty.id,
    biltyNo: bilty.bilty || "",
    vehicleNo: linkedTrip?.vehicleNo || bilty.vehicle || "",
    loadingDate:
      linkedTrip?.tripDate || bilty.loadingDate || bilty.date || "",
    tripId: linkedTrip?.id || "",
    tripNo: linkedTrip?.tripNo || "",
    bookingFreight: Number(bilty.freight || 0),
    lorryHire: linkedTrip ? Number(linkedTrip.lorryFreight || 0) : 0,
    partyName: prev.partyName || bilty.consignor || "",
  }));
};

// HELPER: Commission ADD karo Bilty + Trip me
const applyCommissionToBiltyAndTrip = async (biltyId, commissionAmount) => {
  if (!biltyId || commissionAmount <= 0) return;

  const bilty = bilties.find((b) => String(b.id) === String(biltyId));
  if (bilty) {
    const newFreight = Number(bilty.freight || 0) + commissionAmount;
    const { error: biltyError } = await supabase
      .from("bilties")
      .update({ freight: String(newFreight) })
      .eq("id", biltyId);
    if (biltyError) throw biltyError;
  }

  const linkedTrips = trips.filter(
    (t) =>
      String(t.biltyId) === String(biltyId) ||
      (Array.isArray(t.selectedBilties) &&
        t.selectedBilties.some((id) => String(id) === String(biltyId)))
  );

  for (const trip of linkedTrips) {
    const totalBilties = Array.isArray(trip.selectedBilties)
      ? trip.selectedBilties.length
      : 1;
    const perTripCommission = commissionAmount / totalBilties;

    const newBookingFreight =
      Number(trip.bookingFreight || 0) + perTripCommission;
    const newLorryFreight =
      Number(trip.lorryFreight || 0) + perTripCommission;

    const { error: tripError } = await supabase
      .from("trips")
      .update({
        bookingFreight: String(newBookingFreight),
        lorryFreight: String(newLorryFreight),
      })
      .eq("id", trip.id);
    if (tripError) throw tripError;
  }
};

// HELPER: Commission REVERSE karo
const reverseCommissionFromBiltyAndTrip = async (biltyId, commissionAmount) => {
  if (!biltyId || commissionAmount <= 0) return;

  const bilty = bilties.find((b) => String(b.id) === String(biltyId));
  if (bilty) {
    const newFreight = Math.max(0, Number(bilty.freight || 0) - commissionAmount);
    const { error: biltyError } = await supabase
      .from("bilties")
      .update({ freight: String(newFreight) })
      .eq("id", biltyId);
    if (biltyError) throw biltyError;
  }

  const linkedTrips = trips.filter(
    (t) =>
      String(t.biltyId) === String(biltyId) ||
      (Array.isArray(t.selectedBilties) &&
        t.selectedBilties.some((id) => String(id) === String(biltyId)))
  );

  for (const trip of linkedTrips) {
    const totalBilties = Array.isArray(trip.selectedBilties)
      ? trip.selectedBilties.length
      : 1;
    const perTripCommission = commissionAmount / totalBilties;

    const newBookingFreight = Math.max(
      0,
      Number(trip.bookingFreight || 0) - perTripCommission
    );
    const newLorryFreight = Math.max(
      0,
      Number(trip.lorryFreight || 0) - perTripCommission
    );

    const { error: tripError } = await supabase
      .from("trips")
      .update({
        bookingFreight: String(newBookingFreight),
        lorryFreight: String(newLorryFreight),
      })
      .eq("id", trip.id);
    if (tripError) throw tripError;
  }
};

const saveExpense = async () => {
  if (!expenseForm.expenseType) { alert("❌ Expense Type select karein"); return; }
  if (!expenseForm.amount || Number(expenseForm.amount) <= 0) { alert("❌ Valid amount daalein"); return; }

  // Party Commission ke liye bilty compulsory
  if (isPartyCommission(expenseForm.expenseType) && !expenseForm.biltyId) {
    alert("❌ Party Commission ke liye Bilty select karna zaroori hai");
    return;
  }

  const commissionAmount = Number(expenseForm.amount);
  const isPC = isPartyCommission(expenseForm.expenseType);

  try {
    const payload = {
      expense_date: expenseForm.expenseDate,
      expense_type: expenseForm.expenseType,
      party_name: expenseForm.partyName || null,
      amount: commissionAmount,
      payment_mode: expenseForm.paymentMode,
      remarks: expenseForm.remarks || null,
      bill_url: expenseForm.billUrl || null,
      created_by: userRole || "ADMIN",
      bilty_id: expenseForm.biltyId || null,
      bilty_no: expenseForm.biltyNo || null,
      vehicle_no: expenseForm.vehicleNo || null,
      loading_date: expenseForm.loadingDate || null,
      trip_id: expenseForm.tripId || null,
      trip_no: expenseForm.tripNo || null,
      booking_freight: Number(expenseForm.bookingFreight || 0),
      lorry_hire: Number(expenseForm.lorryHire || 0),
        firm_id: currentFirm?.id || null,  // 🔥 YE LINE ADD KARO

    };

    if (editingExpense) {
      // Purana reverse karo
      if (isPartyCommission(editingExpense.expense_type)) {
        await reverseCommissionFromBiltyAndTrip(
          editingExpense.bilty_id,
          Number(editingExpense.amount || 0)
        );
      }

      const { error } = await supabase
        .from("expenses")
        .update(payload)
        .eq("id", editingExpense.id);
      if (error) throw error;

      if (isPC) {
        await applyCommissionToBiltyAndTrip(
          expenseForm.biltyId,
          commissionAmount
        );
      }

      alert("✅ Expense Updated + Bilty/Trip Adjust ho gaya!");
    } else {
      const { error } = await supabase.from("expenses").insert([payload]);
      if (error) throw error;

      if (isPC) {
        await applyCommissionToBiltyAndTrip(
          expenseForm.biltyId,
          commissionAmount
        );
      }

      alert(
        isPC
          ? `✅ Party Commission ₹${money(commissionAmount)} saved!\n\n📦 Bilty ka Booking badh gaya\n🚛 Trip ka Lorry Hire badh gaya\n📊 Margin same rahega`
          : "✅ Expense Added Successfully"
      );
    }

    await loadAllData();
    setExpenseForm(createEmptyExpense());
    setEditingExpense(null);
  } catch (err) {
    alert("❌ Error: " + err.message);
  }
};

const editExpense = (item) => {
  setEditingExpense(item);
  setExpenseForm({
    id: item.id,
    expenseDate: item.expense_date,
    expenseType: item.expense_type,
    partyName: item.party_name || "",
    amount: item.amount,
    paymentMode: item.payment_mode || "CASH",
    remarks: item.remarks || "",
    billUrl: item.bill_url || "",
    biltyId: item.bilty_id || "",
    biltyNo: item.bilty_no || "",
    vehicleNo: item.vehicle_no || "",
    loadingDate: item.loading_date || "",
    tripId: item.trip_id || "",
    tripNo: item.trip_no || "",
    bookingFreight: item.booking_freight || 0,
    lorryHire: item.lorry_hire || 0,
  });
  window.scrollTo({ top: 0, behavior: "smooth" });
};

const deleteExpense = async (id) => {
  if (!window.confirm("🗑️ Pakka delete karna hai?\n\nAgar Party Commission hai to Bilty/Trip ka booking aur lorry hire bhi reverse ho jayega.")) return;

  try {
    const expenseToDelete = expenses.find((e) => String(e.id) === String(id));
    if (!expenseToDelete) return;

    if (isPartyCommission(expenseToDelete.expense_type)) {
      await reverseCommissionFromBiltyAndTrip(
        expenseToDelete.bilty_id,
        Number(expenseToDelete.amount || 0)
      );
    }

    const { error } = await supabase.from("expenses").delete().eq("id", id);
    if (error) throw error;

    alert("✅ Expense Deleted + Bilty/Trip reverse ho gaya!");
    await loadAllData();
  } catch (err) {
    alert("❌ Error: " + err.message);
  }
};

// =========================================================
// 🔥 UPDATE POD RECEIVED DATE
// =========================================================
// =========================================================
// 🔥 DELETE POD RECEIVED (Reset POD + Payment Due)
// =========================================================
const deletePodReceived = async (trip) => {
  if (!window.confirm(
    `🗑️ DELETE POD Received?\n\n` +
    `Trip: ${trip.tripNo}\n` +
    `Vehicle: ${trip.vehicleNo}\n` +
    `POD Date: ${formatDate(trip.podReceivedDate)}\n\n` +
    `⚠️ Isse POD, Payment Due Date sab reset ho jayenge.\n` +
    `Continue?`
  )) return;

  try {
    // 🔥 Same tripNo ki SAARI rows reset karo
    const tripIdsToUpdate = [];
    trips.forEach(t => {
      if (String(t.tripNo) === String(trip.tripNo)) {
        tripIdsToUpdate.push(t.id);
      }
    });
    if (tripIdsToUpdate.length === 0) {
      tripIdsToUpdate.push(trip.id);
    }

    const updateData = {
      podReceived: false,
      podReceivedDate: null,
      paymentDueDate: null,       // 🔥 Payment due bhi reset
      paymentStatus: null,        // 🔥 Status reset
      podUpdatedAt: null
    };

    for (const tId of tripIdsToUpdate) {
      const { error } = await supabase
        .from('trips')
        .update(updateData)
        .eq('id', tId);
      
      if (error) throw error;
    }

    alert(
      `✅ POD Received date DELETE ho gayi!\n\n` +
      `Trip: ${trip.tripNo}\n` +
      `Ab tum nayi date daal sakte ho.`
    );
    await loadAllData();
  } catch (e) {
    alert("❌ Error: " + e.message);
  }
};
const updatePodReceived = async (trip, podDate) => {
  if (!podDate) {
    alert("Please POD received date select karein.");
    return;
  }
// =========================================================
// 🔥 SAVE UTR NUMBER (Advance / Balance)
// =========================================================
const saveUtrNumber = async () => {
  if (!utrModal) return;
  if (!utrModal.utr?.trim()) { alert("UTR number enter karein."); return; }
  if (!utrModal.date) { alert("Date select karein."); return; }

  try {
    const tripIdsToUpdate = [];
    trips.forEach(t => {
      if (String(t.tripNo) === String(utrModal.tripNo)) {
        tripIdsToUpdate.push(t.id);
      }
    });
    if (tripIdsToUpdate.length === 0) tripIdsToUpdate.push(utrModal.tripId);

    const updateData = utrModal.type === 'ADVANCE' 
      ? {
          advanceUtr: utrModal.utr.trim(),
          advanceUtrDate: utrModal.date,
        }
      : {
          balanceUtr: utrModal.utr.trim(),
          balanceUtrDate: utrModal.date,
        };

    for (const tId of tripIdsToUpdate) {
      const { error } = await supabase
        .from('trips')
        .update(updateData)
        .eq('id', tId);
      if (error) throw error;
    }

    alert(`✅ ${utrModal.type} UTR saved!\n\nUTR: ${utrModal.utr}\nDate: ${formatDate(utrModal.date)}`);
    setUtrModal(null);
    await loadAllData();
  } catch (e) {
    alert("❌ Error: " + e.message);
  }
};
  try {
    // 🔥 Same tripNo ki SAARI rows update karo
        const tripIdsToUpdate = [];
    
    // Agar grouped trip hai (same tripNo wali saari rows) — FIRM-WISE
    trips.forEach(t => {
      if (
        String(t.tripNo) === String(trip.tripNo) &&
        String(t.firm_id) === String(currentFirm?.id)
      ) {
        tripIdsToUpdate.push(t.id);
      }
    });
    if (tripIdsToUpdate.length === 0) {
      tripIdsToUpdate.push(trip.id);
    }

    const updateData = {
      podReceived: true,
      podReceivedDate: podDate,
      podUpdatedAt: new Date().toISOString()
    };

        for (const tId of tripIdsToUpdate) {
      const { error } = await supabase
        .from('trips')
        .update(updateData)
        .eq('id', tId)
        .eq('firm_id', currentFirm?.id);
      
      if (error) throw error;
    }
    alert(`✅ POD Received date updated successfully!\n\nTrip: ${trip.tripNo}\nDate: ${formatDate(podDate)}`);
    await loadAllData();
  } catch (e) {
    alert("❌ Error: " + e.message);
  }
};
  const newTrip = () => {
    setEditingTrip(null);

    setTripForm({
      ...createEmptyTrip(),
      tripNo: getNextTripNumber(),
    });

    setPage("trips");
    goTop();
  };

  // =========================================================
// EDIT TRIP FUNCTION
// =========================================================

const editTrip = (item) => {
  console.log("✏️ EDIT TRIP CALLED:", item);
  
let selectedBilties = Array.isArray(item.selectedBilties) 
  ? item.selectedBilties 
  : [];
  
  if (selectedBilties.length === 0 && item.biltyId) {
    selectedBilties = [item.biltyId];
  }
  
  // 🔥 Current trip ki Bilty ko selectedBilties mein add karo
  if (item.biltyId && !selectedBilties.includes(item.biltyId)) {
    selectedBilties = [item.biltyId, ...selectedBilties];
  }
  
  // 🔥 PENDING BILTIES CALCULATE (EDIT MODE — current trip ko ignore karo)
  const allTripBiltyIds = trips
    .filter(t => String(t.id) !== String(item.id))
    .map(t => String(t.biltyId));
  
  const pendingBilties = bilties.filter(
    (b) => 
      String(b.vehicleId) === String(item.vehicleId) && 
      b.status !== "Delivered" &&
      !allTripBiltyIds.includes(String(b.id))
  );

  setTripForm({
    ...createEmptyTrip(),
    ...item,
    tripNo: item.tripNo || getNextTripNumber(),
    tripDate: item.tripDate || new Date().toISOString().slice(0, 10),
    biltyId: item.biltyId || "",
    biltyNo: item.biltyNo || "",
    vehicleId: item.vehicleId || "",
    vehicleNo: item.vehicleNo || "",
    vehicleType: item.vehicleType || "",
    driverName: item.driverName || "",
    driverMobile: item.driverMobile || "",
    brokerName: item.brokerName || "",
    from: item.from || "",
    to: item.to || "",
    bookingFreight: Number(item.bookingFreight || 0),
    lorryFreight: item.lorryFreight || "",
    advance: item.advance || "",
    status: item.status || "DISPATCHED",
    receivedDate: item.receivedDate || "",
    lorryHireBalance: item.lorryHireBalance || "",
    damageAddition: item.damageAddition || "",
    damageDeduction: item.damageDeduction || "",
    haltingAddition: item.haltingAddition || "",
    haltingDeduction: item.haltingDeduction || "",
    otherAddition: item.otherAddition || "",
    otherDeduction: item.otherDeduction || "",
    claimAmount: item.claimAmount || "",
    claimReason: item.claimReason || "",
    remarks: item.remarks || "",
    ewayBillNo: item.ewayBillNo || "",
    ewayBillExpiry: item.ewayBillExpiry || "",
    materialValue: item.materialValue || "",
    selectedBilties: selectedBilties,
    pendingBilties: pendingBilties,
  });
  
  setEditingTrip(item);
  setPage("trips");
  goTop();
};

    const renderLoginPage = () => {
    return (
      <div style={{
        display: 'flex',
        justifyContent: 'center',
        alignItems: 'center',
        minHeight: '80vh',
        background: 'linear-gradient(135deg, #102a43 0%, #1a3a5c 100%)'
      }}>
        <div className="card" style={{ width: '400px', padding: '40px', boxShadow: '0 10px 40px rgba(0,0,0,0.2)' }}>
          <h2 style={{ textAlign: 'center', color: '#102a43', marginBottom: '30px' }}>
            🔐 ERP Login
          </h2>
          <form onSubmit={login}>
            <div className="field" style={{ marginBottom: '15px' }}>
              <label>Email</label>
              <input
                type="email"
                value={loginEmail}
                onChange={(e) => setLoginEmail(e.target.value)}
                placeholder="admin@example.com"
                required
              />
            </div>
            <div className="field" style={{ marginBottom: '20px' }}>
              <label>Password</label>
              <input
                type="password"
                value={loginPassword}
                onChange={(e) => setLoginPassword(e.target.value)}
                placeholder="••••••••"
                required
              />
            </div>
            <button className="greenBtn" type="submit" style={{ width: '100%', padding: '12px' }}>
              {loginLoading ? "Please wait..." : "🔐 LOGIN"}
            </button>
          </form>
        </div>
      </div>
    );
  };

      // =========================================================
  // DASHBOARD
  // =========================================================

  const renderDashboard = () => {
    const totalBookingFreight = bilties.reduce(
      (sum, item) => sum + Number(item.freight || 0),
      0
    );

    const totalTripFreight = trips.reduce(
      (sum, item) => sum + Number(item.lorryFreight || 0),
      0
    );

    const estimatedMargin = totalBookingFreight - totalTripFreight;

    const marginPercent =
      totalBookingFreight > 0
        ? (estimatedMargin / totalBookingFreight) * 100
        : 0;

    // =========================================================
    // 🔥 OUTSTANDING CALCULATION (Customer-wise & Total)
    // =========================================================
    const outstandingMap = {};

    // 1. Bills se Total Billed nikalo
    bills.forEach((bill) => {
      const rawParty = String(bill.partyName || "").trim();
      if (!rawParty) return;
      const key = rawParty.toUpperCase();

      if (!outstandingMap[key]) {
        outstandingMap[key] = {
          partyName: rawParty,
          totalBilled: 0,
          totalReceived: 0,
          outstanding: 0,
          billsCount: 0,
        };
      }
      outstandingMap[key].totalBilled += Number(bill.total || 0);
      outstandingMap[key].billsCount += 1;
    });

    // 2. Accounts (MR / Receipts) se Received nikalo
    accounts.forEach((acc) => {
      const type = String(acc.type || "").toUpperCase();
      if (type !== "RECEIPT" && type !== "PAYMENT") return;

      const rawParty = String(acc.partyName || "").trim();
      if (!rawParty) return;
      const key = rawParty.toUpperCase();

      if (!outstandingMap[key]) {
        outstandingMap[key] = {
          partyName: rawParty,
          totalBilled: 0,
          totalReceived: 0,
          outstanding: 0,
          billsCount: 0,
        };
      }

      // Agar TDS deduct hua hai to usko bhi received me count karo (Optional)
      const receivedAmt =
        Number(acc.amount || 0) + Number(acc.tdsAmount || 0);

      outstandingMap[key].totalReceived += receivedAmt;
    });

    // 3. Outstanding = Billed - Received
    const customerOutstanding = Object.values(outstandingMap)
      .map((item) => ({
        ...item,
        outstanding: item.totalBilled - item.totalReceived,
      }))
      .filter((item) => item.outstanding > 0.5) // 0.5 se kam ignore karo (rounding)
      .sort((a, b) => b.outstanding - a.outstanding); // Sabse bada outstanding pehle

    const totalOutstanding = customerOutstanding.reduce(
      (sum, item) => sum + item.outstanding,
      0
    );

    return (
      <>
        <div className="pageTitle">
          <h2>Dashboard</h2>
          <p>Transport Management System</p>
        </div>

        <div className="dashboardCards">
          <div className="dashboardCard" onClick={newBilty}>
            <div className="dashIcon">🧾</div>
            <div>
              <h3>{bilties.length}</h3>
              <p>Total Bilty</p>
            </div>
          </div>

          <div
            className="dashboardCard"
            onClick={() => setPage("customers")}
          >
            <div className="dashIcon">👥</div>
            <div>
              <h3>{customers.length}</h3>
              <p>Total Customers</p>
            </div>
          </div>

          <div
            className="dashboardCard"
            onClick={() => setPage("vehicles")}
          >
            <div className="dashIcon">🚛</div>
            <div>
              <h3>{vehicles.length}</h3>
              <p>Total Vehicles</p>
            </div>
          </div>

          <div className="dashboardCard" onClick={() => setPage("trips")}>
            <div className="dashIcon">📦</div>
            <div>
              <h3>{trips.length}</h3>
              <p>Total LHC</p>
            </div>
          </div>

          {/* 🔥 SIRF ADMIN KE LIYE PAISE WALE CARDS */}
          {userRole === "ADMIN" && (
            <>
              <div className="dashboardCard">
                <div className="dashIcon">₹</div>
                <div>
                  <h3>₹{money(totalBookingFreight)}</h3>
                  <p>Booking Freight</p>
                </div>
              </div>

              <div className="dashboardCard">
                <div className="dashIcon">🚚</div>
                <div>
                  <h3>₹{money(totalTripFreight)}</h3>
                  <p>Trip Freight</p>
                </div>
              </div>

              <div className="dashboardCard">
                <div className="dashIcon">📈</div>
                <div>
                  <h3>₹{money(estimatedMargin)}</h3>
                  <p>Margin {marginPercent.toFixed(2)}%</p>
                </div>
              </div>

              {/* 🔥 NAYA: TOTAL OUTSTANDING CARD */}
              <div
                className="dashboardCard"
                style={{
                  background: "#fff0f0",
                  borderLeft: "4px solid #c62828",
                }}
              >
                <div className="dashIcon">⚠️</div>
                <div>
                  <h3 style={{ color: "#c62828" }}>
                    ₹{money(totalOutstanding)}
                  </h3>
                  <p>Total Outstanding</p>
                </div>
              </div>
            </>
          )}
        </div>

        {/* 🔥 NAYA: CUSTOMER-WISE OUTSTANDING TABLE */}
        {userRole === "ADMIN" && (
          <div className="card" style={{ marginTop: "20px" }}>
            <div className="listHeader">
              <div>
                <h2>📊 Customer-wise Outstanding</h2>
                <p>
                  Total Outstanding:{" "}
                  <strong style={{ color: "#c62828" }}>
                    ₹{money(totalOutstanding)}
                  </strong>
                </p>
              </div>
            </div>

            {customerOutstanding.length === 0 ? (
              <div
                className="empty"
                style={{ padding: "30px", textAlign: "center" }}
              >
                <h3>✅ Koi Outstanding Nahi Hai!</h3>
                <p style={{ color: "#666" }}>
                  Saare customers ka payment receive ho chuka hai.
                </p>
              </div>
            ) : (
              <div className="tableWrapper">
                <table>
                  <thead>
                    <tr>
                      <th>#</th>
                      <th>Customer / Party Name</th>
                      <th>Total Bills</th>
                      <th>Total Billed</th>
                      <th>Total Received</th>
                      <th>Outstanding</th>
                    </tr>
                  </thead>
                  <tbody>
                    {customerOutstanding.map((item, index) => (
                      <tr key={item.partyName}>
                        <td>{index + 1}</td>
                        <td>
                          <strong>{item.partyName}</strong>
                        </td>
                        <td>{item.billsCount}</td>
                        <td>₹{money(item.totalBilled)}</td>
                        <td
                          style={{
                            color: "#16855b",
                            fontWeight: "bold",
                          }}
                        >
                          ₹{money(item.totalReceived)}
                        </td>
                        <td
                          style={{
                            color: "#c62828",
                            fontWeight: "800",
                            fontSize: "15px",
                          }}
                        >
                          ₹{money(item.outstanding)}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        )}

        <div className="card">
          <h2>Quick Actions</h2>

          <div className="quickActions">
            <button className="greenBtn" onClick={newBilty}>
              + CREATE BILTY
            </button>

            <button
              className="blueBtn"
              onClick={() => {
                setCustomerForm({ ...emptyCustomer });
                setEditingCustomer(null);
                setPage("customers");
                goTop();
              }}
            >
              + CUSTOMER MASTER
            </button>

            <button
              className="blueBtn"
              onClick={() => {
                setVehicleForm({ ...emptyVehicle });
                setEditingVehicle(null);
                setPage("vehicles");
                goTop();
              }}
            >
              + VEHICLE MASTER
            </button>

            <button className="greenBtn" onClick={newTrip}>
              + CREATE LHC
            </button>

            <button
              className="blueBtn"
              onClick={backupData}
              style={{ background: "#6b7280" }}
            >
              💾 BACKUP DATA
            </button>

            <button
              className="blueBtn"
              onClick={restoreData}
              style={{ background: "#1769aa" }}
            >
              📂 RESTORE DATA
            </button>
          </div>
        </div>
      </>
    );
  };
  // =========================================================
  // CUSTOMER PAGE
  // =========================================================

  const renderCustomerMaster = () => {
    const filteredCustomers = customers.filter((item) =>
      `${item.name} ${item.gst} ${item.mobile} ${item.partyType}`
        .toLowerCase()
        .includes(customerSearch.toLowerCase())
    );

    return (
    <>
        <div className="pageTitle">
          <h2>Customer Master</h2>
          <p>Customer / Party Master</p>
        </div>

        <div className="card">
          <div className="sectionHeader">
            <h3>
              {editingCustomer
                ? "Edit Customer"
                : "Add New Customer"}
            </h3>
          </div>

          <div className="formGrid">
            <div className="field">
              <label>Customer / Party Name *</label>

              <input
                name="name"
                value={customerForm.name}
                onChange={updateCustomer}
                placeholder="ABC Industries"
              />
            </div>

            <div className="field">
              <label>Party Type *</label>

              <select
                name="partyType"
                value={customerForm.partyType}
                onChange={updateCustomer}
              >
                <option value="CONSIGNOR">
                  C/NOR — Consignor / Sender
                </option>

                <option value="CONSIGNEE">
                  C/NEE — Consignee / Receiver
                </option>

                <option value="BOTH">
                  BOTH — C/NOR + C/NEE
                </option>
              </select>
            </div>

            <div className="field">
              <label>GST Number *</label>

              <div className="inputButton">
                <input
                  name="gst"
                  value={customerForm.gst}
                  onChange={updateCustomer}
                  placeholder="07ABCDE1234F1Z5"
                  maxLength={15}
                />

                <button
                  type="button"
                  className="blueBtn"
                  onClick={fetchGST}
                >
                  FETCH GST
                </button>
              </div>
            </div>

            <div className="field">
              <label>State</label>

              <input
                name="state"
                value={customerForm.state}
                onChange={updateCustomer}
                placeholder="Haryana"
              />
            </div>


            <div className="field">
              <label>Mobile</label>

              <input
                name="mobile"
                value={customerForm.mobile}
                onChange={updateCustomer}
                maxLength={10}
                placeholder="9876543210"
              />
            </div>

            <div className="field">
              <label>Email</label>

              <input
                name="email"
                value={customerForm.email}
                onChange={updateCustomer}
                placeholder="customer@email.com"
              />
            </div>

            <div className="field full">
              <label>Address *</label>

              <textarea
                name="address"
                value={customerForm.address}
                onChange={updateCustomer}
                placeholder="Full customer address"
              />
            </div>
          </div>

          <div className="formButtons">
            {editingCustomer && (
              <button
                className="grayBtn"
                onClick={() => {
                  setEditingCustomer(null);
                  setCustomerForm({ ...emptyCustomer });
                }}
              >
                CANCEL
              </button>
            )}

            <button
              className="greenBtn"
              onClick={saveCustomer}
            >
              {editingCustomer
                ? "UPDATE CUSTOMER"
                : "SAVE CUSTOMER"}
            </button>
          </div>
        </div>

        
        <div className="card">
          <div className="listHeader">
            <div>
              <h2>Customer List</h2>
              <p>Total: {customers.length}</p>
            </div>

            <input
              className="search"
              placeholder="Search customer / GST / mobile..."
              value={customerSearch}
              onChange={(e) =>
                setCustomerSearch(e.target.value)
              }
            />
          </div>

          <div className="tableWrapper">
            <table>
              <thead>
                <tr>
                  <th>#</th>
                  <th>Party Name</th>
                  <th>Type</th>
                  <th>GSTIN</th>
                  <th>Address</th>
                  <th>State</th>
                  <th>Mobile</th>
                  <th>Action</th>
                </tr>
              </thead>

              <tbody>
                {filteredCustomers.map(
                  (item, index) => (
                    <tr key={item.id}>
                      <td>{index + 1}</td>

                      <td>
                        <strong>{item.name}</strong>
                      </td>

                      <td>
                        <span className="statusActive">
                          {customerRoleLabel(
                            item.partyType
                          )}
                        </span>
                      </td>

                      <td>{item.gst}</td>

                      <td>{item.address}</td>

                      <td>{item.state || "-"}</td>

                      <td>{item.mobile || "-"}</td>

                      <td>
                        <button
                          className="editBtn"
                          onClick={() =>
                            editCustomer(item)
                          }
                        >
                          EDIT
                        </button>

                        {userRole === "ADMIN" && (
  <button className="deleteBtn" onClick={() => deleteCustomer(item.id)}>DELETE</button>
)}
                      </td>
                    </tr>
                  )
                )}
              </tbody>
            </table>

            {filteredCustomers.length === 0 && (
              <div className="empty">
                No customers found.
              </div>
            )}
          </div>
        </div>
      </>
    );
  };

  // =========================================================
// 🔥 EDIT VEHICLE FUNCTION
// =========================================================
const editVehicle = (vehicle) => {
  console.log("✏️ EDIT VEHICLE CALLED:", vehicle);
  
  setVehicleForm({
    ...emptyVehicle,
    ...vehicle,
    vehicleNo: vehicle.vehicleNo || "",
    ownerName: vehicle.ownerName || "",
    vehicleType: vehicle.vehicleType || "",
    capacity: vehicle.capacity || "",
    driverName: vehicle.driverName || "",
    driverMobile: vehicle.driverMobile || "",
    rcNo: vehicle.rcNo || "",
    insuranceExpiry: vehicle.insuranceExpiry || "",
    fitnessExpiry: vehicle.fitnessExpiry || "",
    permitExpiry: vehicle.permitExpiry || "",
    pucExpiry: vehicle.pucExpiry || "",
    status: vehicle.status || "Active",
  });
  
  setEditingVehicle(vehicle.id);
  setPage("vehicles");
  goTop();
};

// =========================================================
// 🔥 DELETE VEHICLE FUNCTION
// =========================================================
const deleteVehicle = async (id) => {
  if (!window.confirm("Kya aap is vehicle ko delete karna chahte hain?")) return;
  
  try {
    const { error } = await supabase.from('vehicles').delete().eq('id', id);
    
    if (error) throw error;
    
    alert("✅ Vehicle deleted successfully!");
    await loadAllData();
  } catch (e) {
    alert("❌ Error: " + e.message);
  }
};
  // =========================================================
  // VEHICLE PAGE
  // =========================================================

  const renderVehicleMaster = () => {
    const filteredVehicles = vehicles.filter((item) =>
      `${item.vehicleNo} ${item.ownerName} ${item.driverName} ${item.vehicleType}`
        .toLowerCase()
        .includes(vehicleSearch.toLowerCase())
    );

    return (
      <>
        <div className="pageTitle">
          <h2>Vehicle Master</h2>
          <p>Vehicle & Driver Master</p>
        </div>

        <div className="card">
          <h3>
            {editingVehicle
              ? "Edit Vehicle"
              : "Add New Vehicle"}
          </h3>

          <div className="formGrid">
            <div className="field">
              <label>Vehicle Number *</label>

              <div className="inputButton">
                <input
                  name="vehicleNo"
                  value={vehicleForm.vehicleNo}
                  onChange={updateVehicle}
                  placeholder="HR55AB1234"
                />

                <button
                  type="button"
                  className="blueBtn"
                  onClick={fetchVehicle}
                >
                  FETCH
                </button>
              </div>
            </div>

            <div className="field">
              <label>Owner Name</label>

              <input
                name="ownerName"
                value={vehicleForm.ownerName}
                onChange={updateVehicle}
              />
            </div>

            <div className="field">
              <label>Vehicle Type *</label>

              <select
                name="vehicleType"
                value={vehicleForm.vehicleType}
                onChange={updateVehicle}
              >
                <option value="">
                  Select Vehicle Type
                </option>
                <option>Pickup</option>
                <option>Tata 407</option>
                <option>14 Feet</option>
                <option>17 Feet</option>
                <option>19 Feet</option>
                <option>20 Feet</option>
                <option>22 Feet</option>
                <option>24 Feet</option>
                <option>28 Feet</option>
                <option>32 Feet</option>
                <option>Trailer</option>
                <option>Container</option>
              </select>
            </div>

            <div className="field">
              <label>Capacity (KG)</label>

              <input
                type="number"
                name="capacity"
                value={vehicleForm.capacity}
                onChange={updateVehicle}
                placeholder="25000"
              />
            </div>

            <div className="field">
              <label>Driver Name</label>

              <input
                name="driverName"
                value={vehicleForm.driverName}
                onChange={updateVehicle}
              />
            </div>

            <div className="field">
              <label>Driver Mobile</label>

              <input
                name="driverMobile"
                value={vehicleForm.driverMobile}
                onChange={updateVehicle}
                maxLength={10}
              />
            </div>

            <div className="field">
              <label>RC Number</label>

              <input
                name="rcNo"
                value={vehicleForm.rcNo}
                onChange={updateVehicle}
              />
            </div>

            <div className="field">
              <label>Status</label>

              <select
                name="status"
                value={vehicleForm.status}
                onChange={updateVehicle}
              >
                <option>Active</option>
                <option>Inactive</option>
              </select>
            </div>

            <div className="field">
              <label>Insurance Expiry</label>

              <input
                type="date"
                name="insuranceExpiry"
                value={vehicleForm.insuranceExpiry}
                onChange={updateVehicle}
              />
            </div>

            <div className="field">
              <label>Fitness Expiry</label>

              <input
                type="date"
                name="fitnessExpiry"
                value={vehicleForm.fitnessExpiry}
                onChange={updateVehicle}
              />
            </div>

            <div className="field">
              <label>Permit Expiry</label>

              <input
                type="date"
                name="permitExpiry"
                value={vehicleForm.permitExpiry}
                onChange={updateVehicle}
              />
            </div>

            <div className="field">
              <label>PUC Expiry</label>

              <input
                type="date"
                name="pucExpiry"
                value={vehicleForm.pucExpiry}
                onChange={updateVehicle}
              />
            </div>
          </div>

          <div className="formButtons">
            {editingVehicle && (
              <button
                className="grayBtn"
                onClick={() => {
                  setEditingVehicle(null);
                  setVehicleForm({ ...emptyVehicle });
                }}
              >
                CANCEL
              </button>
            )}

            <button
              className="greenBtn"
              onClick={saveVehicle}
            >
              {editingVehicle
                ? "UPDATE VEHICLE"
                : "SAVE VEHICLE"}
            </button>
          </div>
        </div>

        <div className="card">
          <div className="listHeader">
            <div>
              <h2>Vehicle List</h2>
              <p>Total: {vehicles.length}</p>
            </div>

            <input
              className="search"
              placeholder="Search vehicle / owner / driver..."
              value={vehicleSearch}
              onChange={(e) =>
                setVehicleSearch(e.target.value)
              }
            />
          </div>

          <div className="tableWrapper">
            <table>
              <thead>
                <tr>
                  <th>#</th>
                  <th>Vehicle</th>
                  <th>Owner</th>
                  <th>Type</th>
                  <th>Capacity KG</th>
                  <th>Driver</th>
                  <th>Mobile</th>
                  <th>Status</th>
                  <th>Action</th>
                </tr>
              </thead>

              <tbody>
                {filteredVehicles.map(
                  (item, index) => (
                    <tr key={item.id}>
                      <td>{index + 1}</td>

                      <td>
                        <strong>{item.vehicleNo}</strong>
                      </td>

                      <td>
                        {item.ownerName || "-"}
                      </td>

                      <td>{item.vehicleType}</td>

                      <td>{item.capacity || "-"}</td>

                      <td>
                        {item.driverName || "-"}
                      </td>

                      <td>
                        {item.driverMobile || "-"}
                      </td>

                      <td>
                        <span
                          className={
                            item.status === "Active"
                              ? "statusActive"
                              : "statusInactive"
                          }
                        >
                          {item.status}
                        </span>
                      </td>

                      <td>
                        <button
                          className="editBtn"
                          onClick={() =>
                            editVehicle(item)
                          }
                        >
                          EDIT
                        </button>

                        // Ab aisa karo:
{userRole === "ADMIN" && (
  <button className="deleteBtn" onClick={() => deleteVehicle(item.id)}>DELETE</button>
)}
                      </td>
                    </tr>
                  )
                )}
              </tbody>
            </table>

            {filteredVehicles.length === 0 && (
              <div className="empty">
                No vehicles found.
              </div>
            )}
          </div>
        </div>
      </>
    );
  };

  

// =========================================================
// BILTY PAGE
// =========================================================

const renderBiltyPage = () => {

  const consignors = customers.filter((item) => {
    const type = String(item.partyType || "")
      .trim()
      .toUpperCase();

    return (
      type === "CONSIGNOR" ||
      type === "BOTH"
    );
  });

  const consignees = customers.filter((item) => {
    const type = String(item.partyType || "")
      .trim()
      .toUpperCase();

    return (
      type === "CONSIGNEE" ||
      type === "BOTH"
    );
  });

  const filteredBilties = bilties.filter((item) =>
    `${item.bilty} ${item.consignor} ${item.consignee} ${item.vehicle} ${item.pickup} ${item.delivery}`
      .toLowerCase()
      .includes(biltySearch.toLowerCase())
  );

  // 🔥 STAFF KE LIYE SEARCH RESULT
  const staffFilteredBilties = biltySearch.trim() === "" 
    ? [] 
    : bilties.filter((item) => 
        String(item.bilty || "").toLowerCase().includes(biltySearch.toLowerCase()) ||
        String(item.vehicle || "").toLowerCase().includes(biltySearch.toLowerCase())
      );

    return (
      <>
        <div className="pageTitle">
          <h2>
            {editingBilty ? "Edit Bilty" : "Create Bilty"}
          </h2>

          <p>
            Consignment Note / Transport Document
          </p>
        </div>

        {/* ================= FORM SECTION ================= */}
        <div className="card">
          <div className="biltyTop">
            <div className="field">
              <label>Bilty Number</label>

              <div className="modeButtons">
                <button
                  type="button"
                  className={
                    biltyMode === "automatic"
                      ? "modeActive"
                      : ""
                  }
                  onClick={() => {
                    setBiltyMode("automatic");

                    if (!editingBilty) {
                      setBiltyForm((prev) => ({
                        ...prev,
                        bilty: getNextBiltyNumber(),
                      }));
                    }
                  }}
                >
                  AUTOMATIC
                </button>

                <button
                  type="button"
                  className={
                    biltyMode === "manual"
                      ? "modeActive"
                      : ""
                  }
                  onClick={() => {
                    setBiltyMode("manual");

                    if (!editingBilty) {
                      setBiltyForm((prev) => ({
                        ...prev,
                        bilty: "",
                      }));
                    }
                  }}
                >
                  MANUAL
                </button>
              </div>

              <input
                name="bilty"
                value={biltyForm.bilty}
                disabled={
                  biltyMode === "automatic" &&
                  !editingBilty
                }
                onChange={updateBilty}
                placeholder="DHR-2026-00001"
              />
            </div>

            <div className="field">
              <label>Booking Date</label>

              <input
                type="date"
                name="date"
                value={biltyForm.date}
                onChange={updateBilty}
              />
            </div>
          </div>

          <div className="sectionTitle">
            CONSIGNOR — SENDER / भेजने वाला
          </div>

          <div className="formGrid">
            <div className="field">
              <label>Select C/NOR *</label>

              <select
                value={biltyForm.consignorId}
                onChange={(e) =>
                  selectConsignor(e.target.value)
                }
              >
                <option value="">
                  Select Consignor
                </option>

                {consignors.map((item) => (
                  <option
                    key={item.id}
                    value={item.id}
                  >
                    {item.name} —{" "}
                    {customerRoleLabel(
                      item.partyType
                    )}
                  </option>
                ))}
              </select>
            </div>

            <div className="field">
              <label>Consignor Name</label>

              <input
                name="consignor"
                value={biltyForm.consignor}
                onChange={updateBilty}
              />
            </div>

            <div className="field full">
              <label>Consignor Address</label>

              <textarea
                name="consignorAddress"
                value={biltyForm.consignorAddress}
                onChange={updateBilty}
              />
            </div>

            <div className="field">
              <label>Consignor GSTIN</label>

              <input
                name="consignorGST"
                value={biltyForm.consignorGST}
                onChange={updateBilty}
              />
            </div>
          </div>

          <div className="sectionTitle">
            CONSIGNEE — RECEIVER / लेने वाला
          </div>

          <div className="formGrid">
            <div className="field">
              <label>Select C/NEE *</label>

              <select
                value={biltyForm.consigneeId}
                onChange={(e) =>
                  selectConsignee(e.target.value)
                }
              >
                <option value="">
                  Select Consignee
                </option>

                {consignees.map((item) => (
                  <option
                    key={item.id}
                    value={item.id}
                  >
                    {item.name} —{" "}
                    {customerRoleLabel(
                      item.partyType
                    )}
                  </option>
                ))}
              </select>
            </div>

            <div className="field">
              <label>Consignee Name</label>

              <input
                name="consignee"
                value={biltyForm.consignee}
                onChange={updateBilty}
              />
            </div>

            <div className="field full">
              <label>Consignee Address</label>

              <textarea
                name="consigneeAddress"
                value={biltyForm.consigneeAddress}
                onChange={updateBilty}
              />
            </div>

            <div className="field">
              <label>Consignee GSTIN</label>

              <input
                name="consigneeGST"
                value={biltyForm.consigneeGST}
                onChange={updateBilty}
              />
            </div>
          </div>

          <div className="sectionTitle">
            ROUTE & VEHICLE
          </div>

          <div className="formGrid">
            <div className="field">
              <label>From / Pickup</label>

              <input
                name="pickup"
                value={biltyForm.pickup}
                onChange={updateBilty}
                placeholder="Delhi"
              />
            </div>

            <div className="field">
              <label>To / Delivery</label>

              <input
                name="delivery"
                value={biltyForm.delivery}
                onChange={updateBilty}
                placeholder="Bangalore"
              />
            </div>

            <div className="field">
              <label>Select Vehicle *</label>

              <select
                value={biltyForm.vehicleId}
                onChange={(e) =>
                  selectVehicle(e.target.value)
                }
              >
                <option value="">
                  Select Vehicle
                </option>

                {vehicles
                  .filter(
                    (item) =>
                      item.status === "Active"
                  )
                  .map((item) => (
                    <option
                      key={item.id}
                      value={item.id}
                    >
                      {item.vehicleNo} —{" "}
                      {item.vehicleType}
                    </option>
                  ))}
              </select>
            </div>

            <div className="field">
              <label>Vehicle Type</label>

              <input
                name="vehicleType"
                value={biltyForm.vehicleType}
                onChange={updateBilty}
              />
            </div>

            <div className="field">
              <label>Driver Name</label>

              <input
                name="driver"
                value={biltyForm.driver}
                onChange={updateBilty}
              />
            </div>

            <div className="field">
              <label>Driver Mobile</label>

              <input
                name="driverMobile"
                value={biltyForm.driverMobile}
                onChange={updateBilty}
              />
            </div>
          </div>

          <div className="sectionTitle">
            MATERIAL / WEIGHT / BOOKING FREIGHT
          </div>

          <div className="formGrid">
            <div className="field full">
              <label>Material / Description *</label>

              <input
                name="material"
                value={biltyForm.material}
                onChange={updateBilty}
                placeholder="Solar Material"
              />
            </div>

            <div className="field">
              <label>Actual Weight (KG) *</label>

              <input
                type="number"
                name="actualWeight"
                value={biltyForm.actualWeight}
                onChange={updateBilty}
                placeholder="18500"
              />
            </div>

            <div className="field">
              <label>Charge Weight (KG) *</label>

              <input
                type="number"
                name="chargeWeight"
                value={biltyForm.chargeWeight}
                onChange={updateBilty}
                placeholder="20000"
              />
            </div>

            <div className="field">
              <label>BOOKING FREIGHT (₹)</label>

              <input
                type="number"
                name="freight"
                value={biltyForm.freight}
                onChange={updateBilty}
                placeholder="85000"
              />
            </div>

            <div className="field">
              <label>Advance (₹)</label>

              <input
                type="number"
                name="advance"
                value={biltyForm.advance}
                onChange={updateBilty}
                placeholder="20000"
              />
            </div>
          </div>

          <div className="sectionTitle">
            DELIVERY DETAILS
          </div>

          <div className="formGrid">
            <div className="field">
              <label>Loading Date</label>

              <input
                type="date"
                name="loadingDate"
                value={biltyForm.loadingDate}
                onChange={updateBilty}
              />
            </div>

            <div className="field">
              <label>Expected Delivery</label>

              <input
                type="date"
                name="expectedDelivery"
                value={biltyForm.expectedDelivery}
                onChange={updateBilty}
              />
            </div>

            <div className="field">
              <label>Status</label>

              <select
                name="status"
                value={biltyForm.status}
                onChange={updateBilty}
              >
                <option>Booked</option>
                <option>Loaded</option>
                <option>In Transit</option>
                <option>Delivered</option>
                <option>Cancelled</option>
              </select>
            </div>

            <div className="field full">
              <label>Remarks / Special Instructions</label>

              <textarea
                name="remarks"
                value={biltyForm.remarks}
                onChange={updateBilty}
              />
            </div>
          </div>

          <div className="formButtons">
            {editingBilty && (
              <button
                className="grayBtn"
                onClick={() => {
                  setEditingBilty(null);
                  setBiltyForm(createEmptyBilty());
                }}
              >
                CANCEL
              </button>
            )}

            <div className="sectionTitle">🚚 E-WAY BILL & MATERIAL VALUE</div>

            <div className="formGrid">
              <div className="field">
                <label>Material Value (₹)</label>
                <input
                  type="number"
                  name="materialValue"
                  value={biltyForm.materialValue || ""}
                  onChange={updateBilty}
                  placeholder="e.g., 500000"
                />
              </div>
            </div>

            {/* 🔥 MULTI E-WAY BILL */}
            <div className="sectionTitle" style={{ background: '#c62828', color: 'white', marginTop: '10px' }}>
              📄 MULTI E-WAY BILL
            </div>

            <div className="formGrid">
              <div className="field full">
                <div style={{ display: 'flex', gap: '10px', alignItems: 'center', marginBottom: '10px' }}>
                  <strong>E-Way Bill Details</strong>
                  <button
                    type="button"
                    className="blueBtn"
                    onClick={() => {
                      setBiltyForm(prev => ({
                        ...prev,
                        ewayBills: [...(prev.ewayBills || []), { no: "", expiry: "" }]
                      }));
                    }}
                    style={{ padding: '4px 12px', fontSize: '12px' }}
                  >
                    + ADD E-WAY BILL
                  </button>
                </div>

                {(biltyForm.ewayBills || []).map((item, index) => (
                  <div key={index} style={{ 
                    display: 'flex', 
                    gap: '10px', 
                    alignItems: 'center',
                    marginBottom: '8px',
                    padding: '8px',
                    border: '1px solid #ddd',
                    borderRadius: '6px',
                    background: '#f9f9f9'
                  }}>
                    <div style={{ flex: 1 }}>
                      <input
                        value={item.no || ""}
                        onChange={(e) => {
                          const newEwayBills = [...(biltyForm.ewayBills || [])];
                          newEwayBills[index] = { ...newEwayBills[index], no: e.target.value };
                          setBiltyForm(prev => ({ ...prev, ewayBills: newEwayBills }));
                        }}
                        placeholder="E-Way Bill No."
                        style={{ width: '100%', padding: '6px 10px', borderRadius: '4px', border: '1px solid #ccc' }}
                      />
                    </div>
                    <div style={{ flex: 1 }}>
                      <input
                        type="date"
                        value={item.expiry || ""}
                        onChange={(e) => {
                          const newEwayBills = [...(biltyForm.ewayBills || [])];
                          newEwayBills[index] = { ...newEwayBills[index], expiry: e.target.value };
                          setBiltyForm(prev => ({ ...prev, ewayBills: newEwayBills }));
                        }}
                        style={{ width: '100%', padding: '6px 10px', borderRadius: '4px', border: '1px solid #ccc' }}
                      />
                    </div>
                    <button
                      type="button"
                      className="deleteBtn"
                      onClick={() => {
                        setBiltyForm(prev => ({
                          ...prev,
                          ewayBills: (prev.ewayBills || []).filter((_, i) => i !== index)
                        }));
                      }}
                      style={{ padding: '4px 10px', fontSize: '12px' }}
                    >
                      ✕
                    </button>
                  </div>
                ))}
                
                <small style={{ color: '#666', fontSize: '11px' }}>
                  💡 Multiple E-Way Bills add kar sakte hain (e.g., different vehicles ke liye)
                </small>
              </div>
            </div>

            <button
              className="greenBtn"
              onClick={saveBilty}
            >
              {editingBilty
                ? "UPDATE BILTY"
                : "SAVE BILTY"}
            </button>
          </div>
        </div>

        {/* =====================================================
            ADMIN KE LIYE FULL LIST
        ===================================================== */}
        {userRole === "ADMIN" && (
          <div className="card">
            <div className="listHeader">
              <div>
                <h2>Bilty List</h2>
                <p>Total: {bilties.length}</p>
              </div>

              <input
                className="search"
                placeholder="Search Bilty / Party / Vehicle..."
                value={biltySearch}
                onChange={(e) =>
                  setBiltySearch(e.target.value)
                }
              />
            </div>

            <div className="tableWrapper">
              <table>
                <thead>
                  <tr>
                    <th>Bilty No.</th>
                    <th>Date</th>
                    <th>C/NOR</th>
                    <th>C/NEE</th>
                    <th>From</th>
                    <th>To</th>
                    <th>Vehicle</th>
                    <th>Booking Freight</th>
                    <th>E-Way Bill</th>
                    <th>Material Value</th>
                    <th>Action</th>
                  </tr>
                </thead>

                <tbody>
                  {filteredBilties.map((item) => (
                    <tr key={item.id}>
                      <td>
                        <strong>{item.bilty}</strong>
                      </td>

                      <td>{formatDate(item.date)}</td>

                      <td>{item.consignor}</td>

                      <td>{item.consignee}</td>

                      <td>{item.pickup}</td>

                      <td>{item.delivery}</td>

                      <td>{item.vehicle}</td>

                      <td>
                        ₹{money(item.freight)}
                      </td>
                      <td>
                        {item.ewayBills && item.ewayBills.length > 0 ? (
                          <div>
                            {item.ewayBills.map((ewb, idx) => (
                              <div key={idx} style={{ fontSize: '10px' }}>
                                {ewb.no || "-"} 
                                {ewb.expiry ? ` (${formatDate(ewb.expiry)})` : ""}
                              </div>
                            ))}
                          </div>
                        ) : (
                          item.ewayBillNo || "-"
                        )}
                      </td>
                      <td>₹{money(item.materialValue)}</td>

                      <td>
                        <button
                          className="editBtn"
                          onClick={() =>
                            editBilty(item)
                          }
                        >
                          EDIT
                        </button>

                        <button
                          className="printBtn"
                          onClick={() =>
                            setPrintBilty(item)
                          }
                        >
                          PRINT
                        </button>

                        {userRole === "ADMIN" && (
                          <button className="deleteBtn" onClick={() => deleteBilty(item.id)}>DELETE</button>
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>

              {filteredBilties.length === 0 && (
                <div className="empty">
                  No Bilty found.
                </div>
              )}
            </div>
          </div>
        )}

        {/* =====================================================
            STAFF KE LIYE SIRF SEARCH BAR
        ===================================================== */}
        {userRole === "STAFF" && (
          <div className="card">
            <div className="listHeader">
              <div>
                <h2>Search Bilty</h2>
                <p>Gaadi Number ya Bilty Number daalein</p>
              </div>
              <input
                className="search"
                placeholder="🔍 Gaadi Number / Bilty Number..."
                value={biltySearch}
                onChange={(e) => setBiltySearch(e.target.value)}
              />
            </div>

            {biltySearch.trim() !== "" && (
              <div className="tableWrapper">
                <table>
                  <thead>
                    <tr>
                      <th>Bilty No.</th>
                      <th>Date</th>
                      <th>Vehicle</th>
                      <th>From - To</th>
                      <th>Status</th>
                      <th>Action</th>
                    </tr>
                  </thead>
                  <tbody>
                    {staffFilteredBilties.length > 0 ? (
                      staffFilteredBilties.map((item) => (
                        <tr key={item.id}>
                          <td><strong>{item.bilty}</strong></td>
                          <td>{formatDate(item.date)}</td>
                          <td>{item.vehicle}</td>
                          <td>{item.pickup} → {item.delivery}</td>
                          <td>{item.status}</td>
                          <td>
                            <button className="editBtn" onClick={() => editBilty(item)}>EDIT</button>
                            <button className="printBtn" onClick={() => setPrintBilty(item)}>PRINT</button>
                          </td>
                        </tr>
                      ))
                    ) : (
                      <tr>
                        <td colSpan="6" style={{ textAlign: "center" }}>
                          ❌ Koi Bilty nahi mili is number se.
                        </td>
                      </tr>
                    )}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        )}
      </>
    );
  };
// =========================================================
  // TRIP PAGE
  // =========================================================

  const renderTripPage = () => {
    const filteredTrips = trips.filter((item) =>
      `${item.tripNo} ${item.biltyNo} ${item.vehicleNo} ${item.brokerName} ${item.from} ${item.to} ${item.driverName}`
        .toLowerCase()
        .includes(tripSearch.toLowerCase())
    );

    const podFilteredTrips = podReceivedSearch.trim() 
  ? filteredTrips.filter((item) => `${item.vehicleNo} ${item.tripNo} ${item.biltyNo}`.toLowerCase().includes(podReceivedSearch.toLowerCase()))
  : filteredTrips;

    const margin =
      Number(tripForm.bookingFreight || 0) -
      Number(tripForm.lorryFreight || 0);

    const marginPercent =
      Number(tripForm.bookingFreight || 0) > 0
        ? (margin / Number(tripForm.bookingFreight)) * 100
        : 0;

    return (
      <>
        <div className="pageTitle">
          <h2>
            {editingTrip ? "Edit LHC / Dispatch" : "LHC / Dispatch"}
          </h2>
          <p>Lorry Hire Charges, Advance, Balance & Margin</p>
        </div>

        <div className="tripHeader">
          <div>
            <h3>{editingTrip ? "Edit LHC" : "Create New LHC"}</h3>
          </div>
          <div className="tripNumberBox">
            <strong>LHC No: {tripForm.tripNo || "AUTO GENERATE"}</strong>
          </div>
        </div>

        <div className="card">
          <div className="sectionTitle">BILTY & BROKER</div>

          <div className="formGrid">
            <div className="field">
              <label>Select Bilty *</label>

              <select
  value={tripForm.biltyId}
  onChange={(e) => selectTripBilty(e.target.value)}
>
  <option value="">Select Bilty</option>
 {bilties
  .filter((item) => {
    // 🔥 SABHI TRIPS KI SAARI BILTY IDs (selectedBilties se bhi)
    const allTripBiltyIds = [];
  
  trips.forEach(trip => {
    // Edit mode me current trip ignore karo
    if (editingTrip && String(trip.id) === String(editingTrip.id)) return;
    
    // selectedBilties - DB me text/array dono ho sakta hai
    let tripSelectedBilties = trip.selectedBilties;
    
    // Agar string hai to parse karo
    if (typeof tripSelectedBilties === 'string') {
      try {
        tripSelectedBilties = JSON.parse(tripSelectedBilties);
      } catch (e) {
        tripSelectedBilties = [];
      }
    }
    
    // Agar array hai to saari IDs lo
    if (Array.isArray(tripSelectedBilties)) {
      tripSelectedBilties.forEach(bId => {
        allTripBiltyIds.push(String(bId));
      });
    }
    
    // biltyId bhi add karo (backup)
    if (trip.biltyId) {
      allTripBiltyIds.push(String(trip.biltyId));
    }
  });
      
    // Current bilty ko hamesha show karo (edit mode me)
    const isCurrentBilty = String(item.id) === String(tripForm.biltyId);
    
    return isCurrentBilty || (
      !allTripBiltyIds.includes(String(item.id)) && 
      item.status !== "Delivered"
    );
  })
  .map((item) => (
    <option key={item.id} value={item.id}>
      {item.bilty} — {item.consignor} → {item.consignee}
    </option>
  ))}
</select>
            </div>

            <div className="field">
              <label>Bilty Number</label>

              <input
                value={tripForm.biltyNo}
                readOnly
              />
            </div>

            <div className="field">
              <label>Broker Name</label>

              <input
                name="brokerName"
                value={tripForm.brokerName}
                onChange={updateTrip}
                placeholder="Broker / Party Name"
              />
            </div>

            <div className="field">
              <label>Trip Date</label>

              <input
                type="date"
                name="tripDate"
                value={tripForm.tripDate}
                onChange={updateTrip}
              />
            </div>
          </div>
         {/* 🔥 YAHAN ADD KARO - BILTY & BROKER SECTION KE BAAD */}
{tripForm.pendingBilties && tripForm.pendingBilties.length > 1 && (
  <div className="sectionTitle">📦 MULTI BILTY SELECTION</div>
)}

{tripForm.pendingBilties && tripForm.pendingBilties.length > 1 && (
  <div className="formGrid">
    <div className="field full">
      <label>Select Multiple Biltiy for this Trip</label>
      <div style={{ display: 'flex', flexDirection: 'column', gap: '8px', maxHeight: '150px', overflowY: 'auto', border: '1px solid #ddd', padding: '10px', borderRadius: '6px' }}>
        {tripForm.pendingBilties.map((item) => (
          <label key={item.id} style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
            <input
              type="checkbox"
              checked={tripForm.selectedBilties?.includes(item.id)}
              onChange={(e) => {
                const checked = e.target.checked;
                setTripForm((prev) => {
                  const selected = prev.selectedBilties || [];
                  let newSelected;
                  if (checked) {
                    newSelected = [...selected, item.id];
                  } else {
                    newSelected = selected.filter(id => id !== item.id);
                  }
                  
                  // 🔥 TOTAL FREIGHT RECALCULATE
                  const totalFreight = bilties
                    .filter(b => newSelected.includes(b.id))
                    .reduce((sum, b) => sum + Number(b.freight || 0), 0);
                  
                  return { 
                    ...prev, 
                    selectedBilties: newSelected,
                    bookingFreight: totalFreight  // 🔥 UPDATE TOTAL
                  };
                });
              }}
            />
            <span>{item.bilty} - {item.consignor} → {item.consignee} (₹{money(item.freight)})</span>
          </label>
        ))}
      </div>
      <small style={{ color: '#666' }}>💡 Same vehicle ki multiple bilties select karein</small>
    </div>
  </div>
)}


          <div className="sectionTitle">
            VEHICLE & ROUTE
          </div>

          <div className="formGrid">
            <div className="field">
              <label>Select Vehicle *</label>

              <select
                value={tripForm.vehicleId}
                onChange={(e) =>
                  selectTripVehicle(e.target.value)
                }
              >
                <option value="">
                  Select Vehicle
                </option>

                {vehicles
                  .filter(
                    (item) =>
                      item.status === "Active"
                  )
                  .map((item) => (
                    <option
                      key={item.id}
                      value={item.id}
                    >
                      {item.vehicleNo} —{" "}
                      {item.vehicleType}
                    </option>
                  ))}
              </select>
            </div>

            <div className="field">
              <label>Vehicle Number</label>

              <input
                value={tripForm.vehicleNo}
                readOnly
              />
            </div>

            <div className="field">
              <label>Vehicle Type</label>

              <input
                value={tripForm.vehicleType}
                readOnly
              />
            </div>

            <div className="field">
              <label>Driver Name</label>

              <input
                value={tripForm.driverName}
                readOnly
              />
            </div>

            <div className="field">
              <label>Driver Mobile</label>

              <input
                value={tripForm.driverMobile}
                readOnly
              />
            </div>

            <div className="field">
              <label>From</label>

              <input
                name="from"
                value={tripForm.from}
                onChange={updateTrip}
                placeholder="Delhi"
              />
            </div>

            <div className="field">
              <label>To</label>

              <input
                name="to"
                value={tripForm.to}
                onChange={updateTrip}
                placeholder="Bangalore"
              />
            </div>

            <div className="field">
              <label>Status</label>

              <select
                name="status"
                value={tripForm.status}
                onChange={updateTrip}
              >
                <option>DISPATCHED</option>
                <option>IN TRANSIT</option>
                <option>RECEIVED</option>
                <option>DELIVERED</option>
                <option>CANCELLED</option>
              </select>
            </div>
          </div>

          <div className="sectionTitle">
            LORRY HIRE & FREIGHT
          </div>

          <div className="formGrid">
            <div className="field">
              <label>
                Booking Freight
              </label>

              <input
                value={`₹ ${money(
                  tripForm.bookingFreight
                )}`}
                readOnly
              />

              <small>
                Bilty se automatic aata hai
              </small>
            </div>

            <div className="field">
              <label>
                Lorry Freight / Hire *
              </label>

              <input
                type="number"
                name="lorryFreight"
                value={tripForm.lorryFreight}
                onChange={updateTrip}
                placeholder="65000"
              />
            </div>

            <div className="field">
              <label>Advance Paid</label>

              <input
                type="number"
                name="advance"
                value={tripForm.advance}
                onChange={updateTrip}
                placeholder="20000"
              />
            </div>

            <div className="field">
              <label>Current Lorry Balance</label>

              <input
                value={`₹ ${money(
                  tripTotals.lorryFreight -
                    tripTotals.advance
                )}`}
                readOnly
              />
            </div>
          </div>

          <div className="marginBox">
            <div>
              <span>BOOKING FREIGHT</span>
              <strong>
                ₹{money(tripTotals.bookingFreight)}
              </strong>
            </div>

            <div>
              <span>LORRY FREIGHT</span>
              <strong>
                ₹{money(tripTotals.lorryFreight)}
              </strong>
            </div>

            <div>
              <span>ESTIMATED MARGIN</span>
              <strong>
                ₹{money(tripTotals.margin)}
              </strong>
            </div>

            <div>
              <span>MARGIN %</span>
              <strong>
                {tripTotals.marginPercent.toFixed(2)}%
              </strong>
            </div>
          </div>

          <div className="sectionTitle">
            RECEIVED / LORRY HIRE BALANCE
          </div>

          <div className="formGrid">
            <div className="field">
              <label>Received Date</label>

              <input
                type="date"
                name="receivedDate"
                value={tripForm.receivedDate}
                onChange={updateTrip}
              />
            </div>

            <div className="field">
              <label>Lorry Hire Balance</label>

              <input
                value={`₹ ${money(
                  tripTotals.balance
                )}`}
                readOnly
              />
            </div>
          </div>

          <div className="sectionTitle">
            DAMAGE / HALTING / OTHER ADJUSTMENTS
          </div>

          <div className="formGrid">
            <div className="field">
              <label>Damage Addition</label>

              <input
                type="number"
                name="damageAddition"
                value={tripForm.damageAddition}
                onChange={updateTrip}
                placeholder="0"
              />
            </div>

            <div className="field">
              <label>Damage Deduction</label>

              <input
                type="number"
                name="damageDeduction"
                value={tripForm.damageDeduction}
                onChange={updateTrip}
                placeholder="0"
              />
            </div>

            <div className="field">
              <label>Halting Addition</label>

              <input
                type="number"
                name="haltingAddition"
                value={tripForm.haltingAddition}
                onChange={updateTrip}
                placeholder="0"
              />
            </div>

            <div className="field">
              <label>Halting Deduction</label>

              <input
                type="number"
                name="haltingDeduction"
                value={tripForm.haltingDeduction}
                onChange={updateTrip}
                placeholder="0"
              />
            </div>

            <div className="field">
              <label>Other Addition</label>

              <input
                type="number"
                name="otherAddition"
                value={tripForm.otherAddition}
                onChange={updateTrip}
                placeholder="0"
              />
            </div>

            <div className="field">
              <label>Other Deduction</label>

              <input
                type="number"
                name="otherDeduction"
                value={tripForm.otherDeduction}
                onChange={updateTrip}
                placeholder="0"
              />
            </div>
          </div>

          <div className="adjustmentSummary">
            <div>
              <span>Total Addition</span>
              <strong>
                ₹{money(tripTotals.additions)}
              </strong>
            </div>

            <div>
              <span>Total Deduction</span>
              <strong>
                ₹{money(tripTotals.deductions)}
              </strong>
            </div>

            <div>
              <span>Final Lorry Hire</span>
              <strong>
                ₹{money(
                  tripTotals.adjustedLorryHire
                )}
              </strong>
            </div>

                      {/* 🔥 BROKER SLIP UPLOAD SECTION */}
          <div className="sectionTitle">📄 BROKER SLIP UPLOAD</div>
          <div className="formGrid">
            <div className="field full">
              <label>Broker Slip (PDF / Image)</label>
              <input 
                type="file" 
                accept="image/*,.pdf"
                onChange={async (e) => {
                  const file = e.target.files[0];
                  if (!file) return;
                  try {
                    alert("Uploading slip to R2...");
                    // Yahan uploadToR2 function call ho raha hai
                    const url = await uploadToR2(file, "broker-slips", `broker-${tripForm.tripNo}-${Date.now()}`);
                    setTripForm(prev => ({ ...prev, brokerSlipUrl: url }));
                    alert("✅ Broker Slip Uploaded Successfully!");
                  } catch (err) {
                    alert("❌ Upload failed: " + err.message);
                  }
                }}
                style={{ padding: '10px', border: '1px solid #ccc', borderRadius: '6px', width: '100%' }}
              />
              
              {/* Agar pehle se slip upload hai toh link dikhao */}
              {tripForm.brokerSlipUrl && (
                <div style={{ marginTop: '10px' }}>
                  <a href={tripForm.brokerSlipUrl} target="_blank" rel="noreferrer" className="blueBtn" style={{ textDecoration: 'none', padding: '8px 15px', display: 'inline-block' }}>
                    📄 View Uploaded Slip
                  </a>
                </div>
              )}
            </div>
          </div>

            <div>
              <span>Final Balance</span>
              <strong>
                ₹{money(
                  tripTotals.adjustedLorryHire -
                    tripTotals.advance
                )}
              </strong>
            </div>
          </div>

          <div className="sectionTitle">
            CLAIM MANAGEMENT
          </div>

          <div className="formGrid">
            <div className="field">
              <label>Claim Amount</label>

              <input
                type="number"
                name="claimAmount"
                value={tripForm.claimAmount}
                onChange={updateTrip}
                placeholder="0"
              />
            </div>

            <div className="field full">
              <label>Claim Reason / Damage Details</label>

              <textarea
                name="claimReason"
                value={tripForm.claimReason}
                onChange={updateTrip}
                placeholder="Complete damage / material damage / shortage details..."
              />
            </div>

            <div className="field full">
              <label>Trip Remarks</label>

              <textarea
                name="remarks"
                value={tripForm.remarks}
                onChange={updateTrip}
                placeholder="Any special instruction..."
              />
            </div>
          </div>

          <div className="formButtons">
            {editingTrip && (
              <button
                className="grayBtn"
                onClick={() => {
                  setEditingTrip(null);
                  setTripForm(createEmptyTrip());
                }}
              >
                CANCEL
              </button>
            )}

            <button
              className="greenBtn"
              onClick={saveTrip}
            >
              {editingTrip
                ? "UPDATE TRIP"
                : "SAVE TRIP / DISPATCH"}
            </button>
          </div>
        </div>

        <div className="card">
          <div className="listHeader">
            <div>
              <h2>LHC / Dispatch List</h2>
              <p>Total: {trips.length}</p>
            </div>

            <div style={{ display: 'flex', gap: '10px', alignItems: 'center', flexWrap: 'wrap' }}>
  <input
    className="search"
    placeholder="🔍 Search Trip / Bilty / Vehicle / Broker..."
    value={tripSearch}
    onChange={(e) =>
      setTripSearch(e.target.value)
    }
    style={{ flex: 1, minWidth: '200px' }}
  />
  <input
    className="search"
    placeholder="🚚 POD Received - Vehicle No. dalo"
    value={podReceivedSearch}
    onChange={(e) =>
      setPodReceivedSearch(e.target.value)
    }
    style={{ 
      flex: 1, 
      minWidth: '200px',
      borderColor: '#16855b',
      borderWidth: '2px'
    }}
  />
</div>
          </div>

          <div className="tableWrapper">
            <table>
             <thead>
  <tr>
    <th>LHC No.</th>
    <th>Bilty</th>
    <th>Broker</th>
    <th>Vehicle</th>
    <th>From</th>
    <th>To</th>
    <th>Lorry Freight</th>
    <th>Advance</th>
    <th>Balance</th>
    <th>Margin %</th>
    <th>Status</th>
    <th>POD Received</th>
    <th>Action</th>
  </tr>
</thead>

              <tbody>
                {podFilteredTrips.map((item) => {
                  const booking = Number(
                    item.bookingFreight || 0
                  );

                  const hire = Number(
                    item.lorryFreight || 0
                  );

                  const advance = Number(
                    item.advance || 0
                  );

                  const margin = booking - hire;

                  const percentage =
                    booking > 0
                      ? (margin / booking) * 100
                      : 0;

                  const finalBalance =
                    hire +
                    Number(item.damageAddition || 0) +
                    Number(item.haltingAddition || 0) +
                    Number(item.otherAddition || 0) -
                    Number(item.damageDeduction || 0) -
                    Number(item.haltingDeduction || 0) -
                    Number(item.otherDeduction || 0) -
                    advance;

                  return (
                    <tr key={item.id}>
                      <td>
                        <strong>{item.tripNo}</strong>
                      </td>
        <td>
          {Array.isArray(item.selectedBilties) && item.selectedBilties.length > 1 ? (
            <div>
              {item.selectedBilties.map((bId, idx) => {
                const b = bilties.find(x => String(x.id) === String(bId));
                return b ? (
                  <div key={idx} style={{ fontSize: '11px', lineHeight: '1.4' }}>
                    • {b.bilty}
                  </div>
                ) : null;
              })}
            </div>
          ) : (
            item.biltyNo
          )}
        </td>

                      <td>
                        {item.brokerName || "-"}
                      </td>

                      <td>{item.vehicleNo}</td>

                      <td>{item.from}</td>

                      <td>{item.to}</td>

                      <td>₹{money(hire)}</td>

{/* 🔥 ADVANCE + UTR */}
<td style={{ minWidth: '150px' }}>
  <div style={{ fontWeight: 'bold' }}>₹{money(advance)}</div>
  {item.advanceUtr ? (
    <div style={{ fontSize: '10px', color: '#16855b', marginTop: '3px' }}>
      <div>✅ {item.advanceUtr}</div>
      <div style={{ color: '#666' }}>📅 {formatDate(item.advanceUtrDate)}</div>
      <button
        onClick={() => setUtrModal({
          type: 'ADVANCE',
          tripId: item.id,
          tripNo: item.tripNo,
          amount: advance,
          utr: item.advanceUtr || '',
          date: item.advanceUtrDate || new Date().toISOString().slice(0, 10),
        })}
        style={{
          marginTop: '3px',
          padding: '2px 6px',
          background: '#1769aa',
          color: 'white',
          border: 'none',
          borderRadius: '3px',
          fontSize: '9px',
          cursor: 'pointer'
        }}
      >
        ✏️ EDIT
      </button>
    </div>
  ) : (
    <button
      onClick={() => setUtrModal({
        type: 'ADVANCE',
        tripId: item.id,
        tripNo: item.tripNo,
        amount: advance,
        utr: '',
        date: new Date().toISOString().slice(0, 10),
      })}
      style={{
        marginTop: '3px',
        padding: '3px 8px',
        background: '#c62828',
        color: 'white',
        border: 'none',
        borderRadius: '4px',
        fontSize: '10px',
        cursor: 'pointer',
        fontWeight: 'bold'
      }}
    >
      + UTR
    </button>
  )}
</td>
                     {/* 🔥 BALANCE + UTR */}
<td style={{ minWidth: '150px' }}>
  <div style={{ fontWeight: 'bold', color: finalBalance < 0 ? '#c62828' : '#16855b' }}>
    ₹{money(finalBalance)}
  </div>
  {item.balanceUtr ? (
    <div style={{ fontSize: '10px', color: '#16855b', marginTop: '3px' }}>
      <div>✅ {item.balanceUtr}</div>
      <div style={{ color: '#666' }}>📅 {formatDate(item.balanceUtrDate)}</div>
      <button
        onClick={() => setUtrModal({
          type: 'BALANCE',
          tripId: item.id,
          tripNo: item.tripNo,
          amount: finalBalance,
          utr: item.balanceUtr || '',
          date: item.balanceUtrDate || new Date().toISOString().slice(0, 10),
        })}
        style={{
          marginTop: '3px',
          padding: '2px 6px',
          background: '#1769aa',
          color: 'white',
          border: 'none',
          borderRadius: '3px',
          fontSize: '9px',
          cursor: 'pointer'
        }}
      >
        ✏️ EDIT
      </button>
    </div>
  ) : (
    <button
      onClick={() => setUtrModal({
        type: 'BALANCE',
        tripId: item.id,
        tripNo: item.tripNo,
        amount: finalBalance,
        utr: '',
        date: new Date().toISOString().slice(0, 10),
      })}
      style={{
        marginTop: '3px',
        padding: '3px 8px',
        background: '#c62828',
        color: 'white',
        border: 'none',
        borderRadius: '4px',
        fontSize: '10px',
        cursor: 'pointer',
        fontWeight: 'bold'
      }}
    >
      + UTR
    </button>
  )}
</td>
                      <td>
                        <strong>
                          {percentage.toFixed(2)}%
                        </strong>
                      </td>

                      <td>
  <span className="statusActive">
    {item.status}
  </span>
</td>

{/* 🔥 POD RECEIVED COLUMN — WITH EDIT & DELETE */}
<td style={{ textAlign: 'center' }}>
  {item.podReceived ? (
    <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', gap: '5px' }}>
      <span style={{ 
        background: '#e8f5e9', 
        color: '#16855b', 
        padding: '3px 10px', 
        borderRadius: '12px',
        fontSize: '11px',
        fontWeight: 'bold',
        whiteSpace: 'nowrap'
      }}>
        ✅ {formatDate(item.podReceivedDate)}
      </span>
      <div style={{ display: 'flex', gap: '4px' }}>
        <button
          onClick={() => {
            const date = prompt(
              `✏️ EDIT POD Received Date\n\nTrip: ${item.tripNo}\nVehicle: ${item.vehicleNo}\nCurrent: ${formatDate(item.podReceivedDate)}\n\nNew date (YYYY-MM-DD):`,
              item.podReceivedDate || new Date().toISOString().slice(0, 10)
            );
            if (date && /^\d{4}-\d{2}-\d{2}$/.test(date)) {
              updatePodReceived(item, date);
            } else if (date) {
              alert("❌ Sahi date format daalein: YYYY-MM-DD");
            }
          }}
          style={{
            padding: '3px 8px',
            background: '#1769aa',
            color: 'white',
            border: 'none',
            borderRadius: '4px',
            fontSize: '10px',
            cursor: 'pointer',
            fontWeight: 'bold'
          }}
        >
          ✏️ EDIT
        </button>
        <button
          onClick={() => deletePodReceived(item)}
          style={{
            padding: '3px 8px',
            background: '#c62828',
            color: 'white',
            border: 'none',
            borderRadius: '4px',
            fontSize: '10px',
            cursor: 'pointer',
            fontWeight: 'bold'
          }}
        >
          🗑️
        </button>
      </div>
    </div>
  ) : (
    <button
      onClick={() => {
        const date = prompt(
          `📅 POD Received Date for Trip ${item.tripNo} (Vehicle: ${item.vehicleNo})\n\nFormat: YYYY-MM-DD (e.g., 2026-09-24)`,
          new Date().toISOString().slice(0, 10)
        );
        if (date && /^\d{4}-\d{2}-\d{2}$/.test(date)) {
          updatePodReceived(item, date);
        } else if (date) {
          alert("❌ Sahi date format daalein: YYYY-MM-DD");
        }
      }}
      style={{
        padding: '4px 12px',
        background: '#c62828',
        color: 'white',
        border: 'none',
        borderRadius: '6px',
        fontSize: '11px',
        cursor: 'pointer',
        fontWeight: 'bold'
      }}
    >
      ⏳ POD Pending
    </button>
  )}
</td>

<td>
  <button
    className="editBtn"
    onClick={() =>
      editTrip(item)
    }
  >
    EDIT
  </button>

                        <button
                          className="printBtn"
                          onClick={() =>
                            setPrintTrip(item)
                          }
                        >
                          PRINT
                        </button>

                        // Ab aisa karo:
{userRole === "ADMIN" && (
  <button className="deleteBtn" onClick={() => deleteTrip(item.id)}>DELETE</button>
)}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>

            {filteredTrips.length === 0 && (
              <div className="empty">
                No Trip found.
              </div>
            )}
          </div>
        </div>
      </>
    );
  };

// 🔥🔥🔥 YAHAN PASTE KARO — RENDER EXPENSES PAGE 🔥🔥🔥
  const renderExpensesPage = () => {
    if (typeof userRole !== "undefined" && userRole !== "ADMIN") {
      return (
        <div className="card" style={{ padding: "40px", textAlign: "center" }}>
          <div style={{ fontSize: "50px", marginBottom: "15px" }}>🔒</div>
          <h2>Access Denied</h2>
          <p style={{ color: "#666" }}>Ye page sirf Admin ke liye hai.</p>
        </div>
      );
    }

    const filteredExpenses = expenses.filter((item) => {
      const searchMatch = `${item.expense_type} ${item.party_name || ""} ${item.remarks || ""}`
        .toLowerCase()
        .includes(expenseSearch.toLowerCase());
      const typeMatch = !expenseTypeFilter || item.expense_type === expenseTypeFilter;
      const dateMatch =
        (!expenseDateFrom || item.expense_date >= expenseDateFrom) &&
        (!expenseDateTo || item.expense_date <= expenseDateTo);
      return searchMatch && typeMatch && dateMatch;
    });

    const totalAmount = filteredExpenses.reduce((sum, e) => sum + Number(e.amount || 0), 0);
    const today = new Date().toISOString().slice(0, 10);
    const todayTotal = expenses
      .filter((e) => e.expense_date === today)
      .reduce((sum, e) => sum + Number(e.amount || 0), 0);
    const thisMonth = today.slice(0, 7);
    const monthTotal = expenses
      .filter((e) => (e.expense_date || "").startsWith(thisMonth))
      .reduce((sum, e) => sum + Number(e.amount || 0), 0);

    const byCategory = {};
    filteredExpenses.forEach((e) => {
      const key = e.expense_type || "OTHER";
      byCategory[key] = (byCategory[key] || 0) + Number(e.amount || 0);
    });

    const selectedType = EXPENSE_TYPES.find((t) => t.value === expenseForm.expenseType);
    const partyLabel = selectedType?.partyLabel || "Name / Description";

    return (
      <>
        <div className="pageTitle">
          <h2>🧾 Daily Expenses</h2>
          <p>All daily expenses — Party Commission, Courier, Petrol, Rent & More</p>
        </div>

        {/* Summary Cards */}
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(200px, 1fr))", gap: "15px", marginBottom: "20px" }}>
          <div className="card" style={{ padding: "20px", textAlign: "center" }}>
            <div style={{ fontSize: "12px", color: "#666" }}>TODAY'S EXPENSE</div>
            <div style={{ fontSize: "24px", fontWeight: "bold", color: "#c62828" }}>₹{money(todayTotal)}</div>
          </div>
          <div className="card" style={{ padding: "20px", textAlign: "center" }}>
            <div style={{ fontSize: "12px", color: "#666" }}>THIS MONTH</div>
            <div style={{ fontSize: "24px", fontWeight: "bold", color: "#1769aa" }}>₹{money(monthTotal)}</div>
          </div>
          <div className="card" style={{ padding: "20px", textAlign: "center" }}>
            <div style={{ fontSize: "12px", color: "#666" }}>FILTERED TOTAL</div>
            <div style={{ fontSize: "24px", fontWeight: "bold", color: "#16855b" }}>₹{money(totalAmount)}</div>
          </div>
          <div className="card" style={{ padding: "20px", textAlign: "center" }}>
            <div style={{ fontSize: "12px", color: "#666" }}>TOTAL ENTRIES</div>
            <div style={{ fontSize: "24px", fontWeight: "bold", color: "#333" }}>{filteredExpenses.length}</div>
          </div>
        </div>

        {/* Add/Edit Form */}
        <div className="card">
          <div className="sectionTitle">
            {editingExpense ? "✏️ EDIT EXPENSE" : "➕ ADD NEW EXPENSE"}
          </div>
          <div className="formGrid">
            <div className="field">
              <label>Expense Date *</label>
              <input type="date" name="expenseDate" value={expenseForm.expenseDate} onChange={updateExpense} />
            </div>
            <div className="field">
              <label>Expense Type *</label>
              <select name="expenseType" value={expenseForm.expenseType} onChange={updateExpense}>
                <option value="">Select Type</option>
                {EXPENSE_TYPES.map((t) => (
                  <option key={t.value} value={t.value}>{t.label}</option>
                ))}
              </select>
            </div>
            <div className="field">
              <label>{partyLabel}</label>
              <input name="partyName" value={expenseForm.partyName} onChange={updateExpense} placeholder={partyLabel} />
            </div>
            {/* 🔥 PARTY COMMISSION SPECIAL FIELDS */}
{isPartyCommission(expenseForm.expenseType) && (
  <>
    <div className="field">
      <label>Select Bilty *</label>
      <select
        value={expenseForm.biltyId}
        onChange={(e) => selectExpenseBilty(e.target.value)}
      >
        <option value="">-- Select Bilty --</option>
        {bilties.map((b) => (
          <option key={b.id} value={b.id}>
            {b.bilty} — {b.consignor} → {b.consignee}
          </option>
        ))}
      </select>
      <small style={{ color: "#666" }}>
        💡 Bilty select karte hi Vehicle, Loading Date, Trip No, Booking Freight, Lorry Hire auto-fill hoga
      </small>
    </div>

    <div className="field">
      <label>Bilty Number</label>
      <input value={expenseForm.biltyNo} readOnly style={{ background: "#f0f0f0" }} />
    </div>

    <div className="field">
      <label>Vehicle No.</label>
      <input value={expenseForm.vehicleNo} readOnly style={{ background: "#f0f0f0" }} />
    </div>

    <div className="field">
      <label>Loading Date</label>
      <input type="date" value={expenseForm.loadingDate} readOnly style={{ background: "#f0f0f0" }} />
    </div>

    <div className="field">
      <label>Trip No.</label>
      <input value={expenseForm.tripNo || "-"} readOnly style={{ background: "#f0f0f0" }} />
    </div>

    <div className="field">
      <label>Current Booking Freight (₹)</label>
      <input type="number" value={expenseForm.bookingFreight} readOnly style={{ background: "#f0f0f0" }} />
    </div>

    <div className="field">
      <label>Current Lorry Hire (₹)</label>
      <input type="number" value={expenseForm.lorryHire} readOnly style={{ background: "#f0f0f0" }} />
    </div>

    {/* 🔥 MARGIN PREVIEW */}
    <div className="field full">
      <div
        style={{
          padding: "15px",
          background: "#fff8e1",
          border: "2px solid #ed6c02",
          borderRadius: "8px",
          display: "grid",
          gridTemplateColumns: "1fr 1fr 1fr",
          gap: "10px",
          textAlign: "center",
        }}
      >
        <div>
          <div style={{ fontSize: "11px", color: "#666" }}>NEW BOOKING FREIGHT</div>
          <div style={{ fontSize: "16px", fontWeight: "bold", color: "#1769aa" }}>
            ₹{money(Number(expenseForm.bookingFreight || 0) + Number(expenseForm.amount || 0))}
          </div>
          <div style={{ fontSize: "10px", color: "#999" }}>
            (₹{money(expenseForm.bookingFreight)} + ₹{money(expenseForm.amount)})
          </div>
        </div>
        <div>
          <div style={{ fontSize: "11px", color: "#666" }}>NEW LORRY HIRE</div>
          <div style={{ fontSize: "16px", fontWeight: "bold", color: "#c62828" }}>
            ₹{money(Number(expenseForm.lorryHire || 0) + Number(expenseForm.amount || 0))}
          </div>
          <div style={{ fontSize: "10px", color: "#999" }}>
            (₹{money(expenseForm.lorryHire)} + ₹{money(expenseForm.amount)})
          </div>
        </div>
        <div>
          <div style={{ fontSize: "11px", color: "#666" }}>EXACT MARGIN (SAME)</div>
          <div
            style={{
              fontSize: "18px",
              fontWeight: "bold",
              color: "#16855b",
            }}
          >
            ₹{money(
              Number(expenseForm.bookingFreight || 0) -
                Number(expenseForm.lorryHire || 0)
            )}
          </div>
          <div style={{ fontSize: "10px", color: "#999" }}>
            (Booking - Lorry Hire = Same rehta hai)
          </div>
        </div>
      </div>
    </div>
  </>
)}
            <div className="field">
              <label>Amount (₹) *</label>
              <input type="number" name="amount" value={expenseForm.amount} onChange={updateExpense} placeholder="1000" />
            </div>
            <div className="field">
              <label>Payment Mode</label>
              <select name="paymentMode" value={expenseForm.paymentMode} onChange={updateExpense}>
                <option value="CASH">Cash</option>
                <option value="BANK">Bank / NEFT</option>
                <option value="UPI">UPI</option>
                <option value="CHEQUE">Cheque</option>
                <option value="CARD">Card</option>
              </select>
            </div>
            <div className="field full">
              <label>Remarks / Note</label>
              <textarea name="remarks" value={expenseForm.remarks} onChange={updateExpense} placeholder="Any note about this expense..." rows="2" />
            </div>
            <div className="field full">
              <label>Bill / Receipt Upload (Optional)</label>
              <input
                type="file"
                accept="image/*,.pdf"
                onChange={async (e) => {
                  const file = e.target.files[0];
                  if (!file) return;
                  try {
                    alert("Uploading bill...");
                    const url = await uploadToR2(file, "expense-bills", `expense-${Date.now()}`);
                    setExpenseForm((prev) => ({ ...prev, billUrl: url }));
                    alert("✅ Bill uploaded!");
                  } catch (err) {
                    alert("❌ Upload failed: " + err.message);
                  }
                }}
                style={{ padding: "10px", border: "1px solid #ccc", borderRadius: "6px", width: "100%" }}
              />
              {expenseForm.billUrl && (
                <div style={{ marginTop: "10px" }}>
                  <a href={expenseForm.billUrl} target="_blank" rel="noreferrer" className="blueBtn" style={{ textDecoration: "none", padding: "6px 12px", display: "inline-block", fontSize: "12px" }}>
                    📄 View Uploaded Bill
                  </a>
                </div>
              )}
            </div>
          </div>
          <div className="formButtons">
            {editingExpense && (
              <button className="grayBtn" onClick={() => { setEditingExpense(null); setExpenseForm(createEmptyExpense()); }}>
                CANCEL
              </button>
            )}
            <button className="greenBtn" onClick={saveExpense}>
              {editingExpense ? "UPDATE EXPENSE" : "SAVE EXPENSE"}
            </button>
          </div>
        </div>

        {/* Expense List */}
        <div className="card">
          <div className="listHeader">
            <div>
              <h2>Expense List</h2>
              <p>Total: {expenses.length}</p>
            </div>
          </div>

          <div style={{ display: "grid", gridTemplateColumns: "2fr 1fr 1fr 1fr", gap: "10px", marginBottom: "15px" }}>
            <input className="search" placeholder="🔍 Search party name / remarks..." value={expenseSearch} onChange={(e) => setExpenseSearch(e.target.value)} />
            <select className="search" value={expenseTypeFilter} onChange={(e) => setExpenseTypeFilter(e.target.value)}>
              <option value="">All Types</option>
              {EXPENSE_TYPES.map((t) => (
                <option key={t.value} value={t.value}>{t.label}</option>
              ))}
            </select>
            <input type="date" className="search" value={expenseDateFrom} onChange={(e) => setExpenseDateFrom(e.target.value)} title="From Date" />
            <input type="date" className="search" value={expenseDateTo} onChange={(e) => setExpenseDateTo(e.target.value)} title="To Date" />
          </div>

          <div className="tableWrapper">
            <table>
             <thead>
  <tr>
    <th>Date</th>
    <th>Type</th>
    <th>Party / Name</th>
    <th>Bilty No.</th>
    <th>Vehicle No.</th>
    <th>Loading Date</th>
    <th>Booking Freight</th>
    <th>Lorry Hire</th>
    <th>Commission</th>
    <th>Exact Margin</th>
    <th>Mode</th>
    <th>Bill</th>
    <th>Action</th>
  </tr>
</thead>
              <tbody>
                {filteredExpenses.length === 0 ? (
                  <tr>
                    <td colSpan="13" style={{ textAlign: "center", padding: "40px", color: "#999" }}>
                      No expenses found. Add your first expense above ☝️
                    </td>
                  </tr>
                ) : (
                  filteredExpenses.map((item) => {
                    const typeLabel = EXPENSE_TYPES.find((t) => t.value === item.expense_type)?.label || item.expense_type;
                    return (
    <tr key={item.id}>
  <td>{formatDate(item.expense_date)}</td>
  <td>
    <span style={{ background: "#e3f2fd", color: "#1769aa", padding: "3px 10px", borderRadius: "10px", fontSize: "11px", fontWeight: "bold", whiteSpace: "nowrap" }}>
      {typeLabel}
    </span>
  </td>
  <td>{item.party_name || "-"}</td>
  <td>{item.bilty_no || "-"}</td>
  <td>{item.vehicle_no || "-"}</td>
  <td>{item.loading_date ? formatDate(item.loading_date) : "-"}</td>
  <td>₹{money(item.booking_freight)}</td>
  <td>₹{money(item.lorry_hire)}</td>
  <td style={{ fontWeight: "bold", color: "#c62828" }}>₹{money(item.amount)}</td>
  <td style={{ fontWeight: "bold", color: (() => {
    const m = Number(item.booking_freight || 0) - Number(item.lorry_hire || 0);
    return m < 0 ? "#c62828" : "#16855b";
  })() }}>
    ₹{money(Number(item.booking_freight || 0) - Number(item.lorry_hire || 0))}
  </td>
  <td style={{ fontSize: "11px" }}>{item.payment_mode || "CASH"}</td>
  <td style={{ textAlign: "center" }}>
    {item.bill_url ? (
      <a href={item.bill_url} target="_blank" rel="noreferrer" style={{ textDecoration: "none", fontSize: "16px" }} title="View Bill">📄</a>
    ) : (
      <span style={{ color: "#ccc" }}>—</span>
    )}
  </td>
  <td>
    <button className="editBtn" onClick={() => editExpense(item)}>EDIT</button>
    <button className="deleteBtn" onClick={() => deleteExpense(item.id)}>DELETE</button>
  </td>
</tr>
                    );
                  })
                )}
              </tbody>
            </table>
          </div>

          {Object.keys(byCategory).length > 0 && (
            <>
              <div className="sectionTitle" style={{ marginTop: "25px" }}>📊 Category-wise Breakdown (Filtered)</div>
              <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(180px, 1fr))", gap: "10px" }}>
                {Object.entries(byCategory).map(([type, amt]) => {
                  const label = EXPENSE_TYPES.find((t) => t.value === type)?.label || type;
                  return (
                    <div key={type} style={{ padding: "12px", background: "#f5f5f5", borderRadius: "8px", borderLeft: "4px solid #1769aa" }}>
                      <div style={{ fontSize: "11px", color: "#666" }}>{label}</div>
                      <div style={{ fontSize: "16px", fontWeight: "bold", color: "#c62828" }}>₹{money(amt)}</div>
                    </div>
                  );
                })}
              </div>
            </>
          )}
        </div>
      </>
    );
  };


  // =========================================================
// 🔥 SEND LHB PAYMENT DETAILS VIA WHATSAPP
// =========================================================
const sendLHBWhatsApp = (trip, phone) => {
    const firmInfo = getFirmInfo(currentFirm, COMPANY); // 🔥 YE LINE ADD KARO

  // Bilty numbers nikalo
  let biltyNumbers = "";
  if (Array.isArray(trip._allBiltyNos) && trip._allBiltyNos.length > 0) {
    biltyNumbers = trip._allBiltyNos.join(", ");
  } else if (Array.isArray(trip.selectedBilties) && trip.selectedBilties.length > 0) {
    biltyNumbers = trip.selectedBilties
      .map(bId => {
        const b = bilties.find(x => String(x.id) === String(bId));
        return b ? b.bilty : null;
      })
      .filter(Boolean)
      .join(", ");
  } else {
    biltyNumbers = trip.biltyNo || "-";
  }

  // 🔥 CALCULATIONS
  const hire = trip._totalLorryFreight !== undefined 
    ? Number(trip._totalLorryFreight) 
    : Number(trip.lorryFreight || 0);
  
  const advance = trip._totalAdvance !== undefined 
    ? Number(trip._totalAdvance) 
    : Number(trip.advance || 0);

  const halting = Number(lhbHalting || 0);
  const damage = Number(lhbDamage || 0);
  
  const cashPaid = Number(lhbCash || 0);
  const bankPaid = Number(lhbBank || 0);
  const challanDeduction = Number(lhbOther || 0);
  
  // 🔥 TOTAL PAID = Cash + NEFT + Challan
  const totalPaid = cashPaid + bankPaid + challanDeduction;
  
  // 🔥 BALANCE = Hire - Advance (payment se pehle)
  const currentBalance = (hire + halting - damage) - advance;
  
  // 🔥 PENDING = Balance - Total Paid (payment ke baad)
  const pendingBalance = currentBalance - totalPaid;

  const today = new Date().toISOString().slice(0, 10);

  // 🔥 MESSAGE
  const message = 
`${firmInfo.name}

PAYMENT RECEIPT

Trip No - ${trip.tripNo || "-"}
Date - ${formatDate(today)}
Bilty No - ${biltyNumbers}
Vehicle No - ${trip.vehicleNo || "-"}
Lorry Hire - ${money(hire)}
Advance - ${money(advance)}
Balance - ${money(currentBalance)}


Cash - Rs.${money(cashPaid)}
NEFT/Bank - Rs.${money(bankPaid)}
Challan Deduction - Rs.${money(challanDeduction)}

Final Paid - ${money(totalPaid)} /-

Pending Balance - Rs.${money(pendingBalance)}

Broker - ${trip.brokerName || trip.ownerName || "-"}

Thank You`;

  const cleanPhone = phone.replace(/[^0-9]/g, "");
  const whatsappUrl = `https://wa.me/91${cleanPhone}?text=${encodeURIComponent(message)}`;
  
  window.location.href = whatsappUrl;
};



        // =========================================================
  // LORRY HIRE BALANCE PAGE — FULL FIXED VERSION
  // =========================================================

  const renderLHBalancePage = () => {
    // 🔥 GROUP BY TRIPNO
    const groupedTripsMap = new Map();

    trips.forEach((item) => {
      const key = String(item.tripNo || item.id);
      
      if (!groupedTripsMap.has(key)) {
        groupedTripsMap.set(key, {
          ...item,
          _allTripIds: [item.id],
          _allBiltyNos: [item.biltyNo],
          _totalLorryFreight: Number(item.lorryFreight || 0),
          _totalAdvance: Number(item.advance || 0),
          _totalLhbPaid: Number(item.lhbPaid || 0),
          _totalLhbCash: Number(item.lhbCash || 0),
          _totalLhbBank: Number(item.lhbBank || 0),
          _totalLhbOther: Number(item.lhbOther || 0),
        });
      } else {
        const existing = groupedTripsMap.get(key);
        existing._allTripIds.push(item.id);
        existing._allBiltyNos.push(item.biltyNo);
        existing._totalLorryFreight += Number(item.lorryFreight || 0);
        existing._totalAdvance += Number(item.advance || 0);
        existing._totalLhbPaid += Number(item.lhbPaid || 0);
        existing._totalLhbCash += Number(item.lhbCash || 0);
        existing._totalLhbBank += Number(item.lhbBank || 0);
        existing._totalLhbOther += Number(item.lhbOther || 0);
      }
    });

    const groupedTrips = Array.from(groupedTripsMap.values());

    // 🔥 FIX: सभी trips दिखाओ (paid + pending) — filter हटा दिया
    const filteredTripsLHB = groupedTrips.filter((item) => {
      const searchText = String(lhbSearch || "").trim().toLowerCase();
      if (searchText) {
        const allText = `${item.tripNo || ""} ${item._allBiltyNos.join(" ")} ${item.vehicleNo || ""} ${item.brokerName || ""} ${item.from || ""} ${item.to || ""}`.toLowerCase();
        if (!allText.includes(searchText)) return false;
      }
      return true;   // ✅ सभी trips दिखेंगे
    });

    // 🔥 HISTORY LOAD FUNCTION
    const loadLhbHistory = async (tripNo) => {
      try {
        const { data, error } = await supabase
          .from('lhb_history')
          .select('*')
          .eq('trip_no', tripNo)
                .eq('firm_id', currentFirm?.id)  // 🔥 YE LINE ADD KARO

          .order('created_at', { ascending: false });

        if (error) throw error;
        setLhbHistory(data || []);
      } catch (e) {
        console.log("History load error:", e);
        setLhbHistory([]);
      }
    };

    // 🔥 SELECT TRIP — Fixed version
    const handleSelectTrip = (tripId) => {
      let trip = null;

      for (const groupedItem of filteredTripsLHB) {
        const tripIds = groupedItem._allTripIds || [groupedItem.id];
        const matchFound = tripIds.some(tId => String(tId) === String(tripId));
        if (matchFound) {
          trip = groupedItem;
          break;
        }
      }

      if (!trip) {
        for (const groupedItem of groupedTrips) {
          const tripIds = groupedItem._allTripIds || [groupedItem.id];
          const matchFound = tripIds.some(tId => String(tId) === String(tripId));
          if (matchFound) {
            trip = groupedItem;
            break;
          }
        }
      }

      if (!trip) {
        alert("❌ Trip not found. Please refresh the page.");
        return;
      }

      setLhbTrip({ ...trip });
      setLhbPayTo(trip.brokerName ? "BROKER" : "OWNER");
      setLhbHalting(Number(trip.haltingAddition || 0) + Number(trip.haltingDeduction || 0));
      setLhbDamage(Number(trip.damageAddition || 0) + Number(trip.damageDeduction || 0));
      setLhbCash(0);
      setLhbBank(0);
      setLhbOther(0);
      setLhbRemarks("");
      setShowHistory(false);
    };

    // 🔥 EDIT TRIP — Purani values prefill करो
    const handleEditTrip = (item) => {
      const hasPaid = Number(item._totalLhbPaid || 0) > 0;

      if (!window.confirm(
        hasPaid
          ? `✏️ EDIT MODE\n\nTrip: ${item.tripNo}\nAlready Paid: ₹${money(item._totalLhbPaid)}\n\nPurani values prefill ho jayengi. Correct karke SAVE karo.`
          : `💰 NEW PAYMENT\n\nTrip: ${item.tripNo}\nAbhi koi payment nahi hui.\n\nNaya payment add karne ke liye OK dabayein.`
      )) return;

      handleSelectTrip(item.id);

      // Purani values prefill
      if (hasPaid) {
        setTimeout(() => {
          setLhbCash(Number(item._totalLhbCash || 0));
          setLhbBank(Number(item._totalLhbBank || 0));
          setLhbOther(Number(item._totalLhbOther || 0));
          setLhbHalting(Number(item.lhbHalting || 0));
          setLhbDamage(Number(item.lhbDamage || 0));
          setLhbRemarks(item.lhbRemarks || "");
        }, 100);
      }
    };

    // 🔥 DELETE PAYMENT
    const handleDeletePayment = async (item) => {
      const paid = Number(item._totalLhbPaid || 0);

      if (paid === 0) {
        alert("❌ Is trip ki koi payment nahi hui hai. Delete karne ke liye kuch nahi hai.");
        return;
      }

      if (!window.confirm(
        `❌ DELETE PAYMENT\n\n` +
        `Trip: ${item.tripNo}\n` +
        `Paid Amount: ₹${money(paid)}\n\n` +
        `Cash: ₹${money(item._totalLhbCash)}\n` +
        `Bank: ₹${money(item._totalLhbBank)}\n` +
        `Challan: ₹${money(item._totalLhbOther)}\n\n` +
        `Yeh action undo nahi hoga!\n` +
        `Continue?`
      )) return;

      try {
        const tripIdsToUpdate = item._allTripIds || [item.id];

        for (const tId of tripIdsToUpdate) {
          const { error } = await supabase
            .from('trips')
            .update({
              lhbPayTo: "",
              lhbHalting: "0",
              lhbDamage: "0",
              lhbCash: "0",
              lhbBank: "0",
              lhbOther: "0",
              challanBiltyDeduction: "0",
              lhbRemarks: "",
              lhbPaid: "0",
              lhbPending: "0",
              lhbUpdatedAt: null
            })
            .eq('id', tId);
          if (error) throw error;
        }

        alert(`✅ Trip ${item.tripNo} ki LHB payment DELETE ho gayi!`);
        await loadAllData();
      } catch (e) {
        alert("❌ Error: " + e.message);
      }
    };

    // 🔥 SAVE BALANCE
    const handleSaveBalance = async () => {
      if (!lhbTrip) {
        alert("Please select a Trip first.");
        return;
      }

      // POD CHECK
      if (!lhbTrip.podReceived) {
        const proceed = window.confirm(
          `⚠️ POD NOT RECEIVED!\n\n` +
          `Trip: ${lhbTrip.tripNo}\n` +
          `Vehicle: ${lhbTrip.vehicleNo}\n\n` +
          `Is trip ki POD abhi receive nahi hui hai.\n\n` +
          `Kya aap still balance pay karna chahte hain?`
        );
        if (!proceed) return;
      }

      // DUPLICATE CHECK
      const originalTrip = trips.find(t => String(t.id) === String(lhbTrip.id));
      if (originalTrip) {
        const alreadyPaid = Number(originalTrip.lhbPaid || 0);
        const alreadyCash = Number(originalTrip.lhbCash || 0);
        const alreadyBank = Number(originalTrip.lhbBank || 0);
        const alreadyOther = Number(originalTrip.lhbOther || 0);
        const alreadyTotalPaid = alreadyPaid || (alreadyCash + alreadyBank + alreadyOther);

        if (alreadyTotalPaid > 0 || originalTrip.lhbUpdatedAt) {
          const proceed = window.confirm(
            `⚠️ WARNING!\n\n` +
            `Is Trip (${originalTrip.tripNo}) ki LHB entry ALREADY ho chuki hai.\n\n` +
            `Already Paid: ₹${alreadyTotalPaid}\n\n` +
            `Kya aap dobara update karna chahte hain?`
          );
          if (!proceed) return;
        }
      }

      const totalPayment = lhbPaidTotal();

       const updateData = {
    lhbPayTo: lhbPayTo || "BROKER",
    lhbHalting: String(lhbHalting || 0),
    lhbDamage: String(lhbDamage || 0),
    lhbCash: String(lhbCash || 0),
    lhbBank: String(lhbBank || 0),
    lhbOther: String(lhbOther || 0),
    lhbRemarks: lhbRemarks || "",
    lhbPaid: String(totalPayment),
    lhbPending: String(lhbCurrentTotal() - totalPayment),
    lhbUpdatedAt: new Date().toISOString(),
    // 🔥 YE 2 LINES ADD KARO
    balanceUtr: utrModal?.utr?.trim() || "",
    balanceUtrDate: utrModal?.date || new Date().toISOString().slice(0, 10),
  };
           try {
        const tripIdsToUpdate = lhbTrip._allTripIds || [lhbTrip.id];
        
        // 🔥 Sirf FIRST row me pura amount, baaki me 0
        for (let i = 0; i < tripIdsToUpdate.length; i++) {
          const tId = tripIdsToUpdate[i];
          const isFirst = i === 0;
          
          const rowUpdateData = {
            ...updateData,
            lhbHalting: isFirst ? String(lhbHalting || 0) : "0",
            lhbDamage: isFirst ? String(lhbDamage || 0) : "0",
            lhbCash: isFirst ? String(lhbCash || 0) : "0",
            lhbBank: isFirst ? String(lhbBank || 0) : "0",
            lhbOther: isFirst ? String(lhbOther || 0) : "0",
            lhbPaid: isFirst ? String(totalPayment) : "0",
            lhbPending: isFirst ? String(lhbCurrentTotal() - totalPayment) : "0",
          };
          
          const { error } = await supabase
            .from('trips')
            .update(rowUpdateData)
            .eq('id', tId);
          if (error) throw error;
        }

        // HISTORY SAVE
        try {
          await supabase.from('lhb_history').insert([{
            trip_no: lhbTrip.tripNo,
            vehicle_no: lhbTrip.vehicleNo,
            payment_date: new Date().toISOString().slice(0, 10),
            cash: String(lhbCash || 0),
            bank: String(lhbBank || 0),
            challan: String(lhbOther || 0),
            halting: String(lhbHalting || 0),
            damage: String(lhbDamage || 0),
            total_paid: String(totalPayment),
            pending: String(lhbCurrentTotal() - totalPayment),
            remarks: lhbRemarks || "",
            action_type: "PAYMENT",
            firm_id: currentFirm?.id || null
          }]);
        } catch (histErr) {
          console.log("History save failed:", histErr);
        }

        alert("✅ Lorry Hire Balance updated successfully!");
        setLhbTrip(null);
        setLhbSearch("");
        setLhbHalting(0);
        setLhbDamage(0);
        setLhbCash(0);
        setLhbBank(0);
        setLhbOther(0);
        setLhbRemarks("");
        setUtrModal(null);
        setShowHistory(false);
        await loadAllData();
      } catch (e) {
        alert("❌ Error: " + e.message);
      }
    };

    return (
      <>
        <div className="pageTitle" style={{
          background: 'linear-gradient(135deg, #102a43 0%, #1a3a5c 100%)',
          padding: '25px 30px',
          borderRadius: '10px',
          color: 'white',
          marginBottom: '25px'
        }}>
          <div>
            <h2 style={{ color: 'white', margin: 0, fontSize: '24px' }}>💰 Lorry Hire Balance (LHB)</h2>
            <p style={{ color: '#b8d4e8', margin: '5px 0 0', fontSize: '13px' }}>
              Trip / LHC number se Balance Pay karo — Paid & Pending dono dikhte hain
            </p>
          </div>
        </div>

        {/* SEARCH SECTION */}
        <div className="card" style={{ padding: '20px' }}>
          <div className="inputButton">
            <input
              type="text"
              value={lhbSearch}
              onChange={(e) => setLhbSearch(e.target.value)}
              placeholder="🔍 Trip / LHC Number, Bilty No, Vehicle No search karo"
              style={{ flex: 1, padding: '14px 16px', fontSize: '16px', border: '2px solid #dfe6ed', borderRadius: '8px' }}
            />
          </div>

          <div className="tableWrapper" style={{ marginTop: '15px' }}>
            <table>
              <thead>
                <tr>
                  <th>Trip No.</th>
                  <th>Bilty No.</th>
                  <th>Vehicle</th>
                  <th>Broker / Owner</th>
                  <th>Lorry Freight</th>
                  <th>Advance</th>
                  <th>Paid</th>
                  <th>Pending</th>
                  <th>POD</th>
                  <th>Status</th>
                  <th>Action</th>
                </tr>
              </thead>
              <tbody>
                {filteredTripsLHB.map((item) => {
                  const totalPaid = Number(item._totalLhbPaid || 0);
                  const currentBalance = (item._totalLorryFreight - item._totalAdvance);
                  const pending = currentBalance - totalPaid;
                  const hasPaid = totalPaid > 0;

                  return (
                    <tr key={item.id}>
                      <td><strong>{item.tripNo}</strong></td>
                      <td>
                        {item._allBiltyNos && item._allBiltyNos.length > 1 ? (
                          <div>
                            {item._allBiltyNos.map((bNo, idx) => (
                              <div key={idx} style={{ fontSize: '11px', lineHeight: '1.4' }}>
                                • {bNo}
                              </div>
                            ))}
                          </div>
                        ) : (
                          item.biltyNo || "-"
                        )}
                      </td>
                      <td>{item.vehicleNo}</td>
                      <td>{item.brokerName || item.ownerName || "-"}</td>
                      <td>₹{money(item._totalLorryFreight)}</td>
                      <td>₹{money(item._totalAdvance)}</td>

                      {/* PAID COLUMN */}
                      <td style={{ color: '#16855b', fontWeight: 'bold' }}>
                        ₹{money(totalPaid)}
                      </td>

                      {/* PENDING COLUMN */}
                      <td style={{
                        color: pending > 0 ? '#c62828' : '#16855b',
                        fontWeight: 'bold'
                      }}>
                        ₹{money(Math.max(0, pending))}
                      </td>

                      {/* POD STATUS */}
                      <td style={{ textAlign: 'center' }}>
                        {item.podReceived ? (
                          <span style={{
                            background: '#e8f5e9', color: '#16855b',
                            padding: '3px 10px', borderRadius: '12px',
                            fontSize: '11px', fontWeight: 'bold', whiteSpace: 'nowrap'
                          }}>
                            ✅ {formatDate(item.podReceivedDate)}
                          </span>
                        ) : (
                          <span style={{
                            background: '#ffebee', color: '#c62828',
                            padding: '3px 10px', borderRadius: '12px',
                            fontSize: '11px', fontWeight: 'bold', whiteSpace: 'nowrap'
                          }}>
                            ⏳ Pending
                          </span>
                        )}
                      </td>

                      <td>{item.status}</td>

                      {/* 🔥 ACTION BUTTONS — हमेशा दिखेंगे */}
                      <td style={{ whiteSpace: 'nowrap' }}>
                        {/* BALANCE button — payment entry के लिए */}
                        <button
                          className="blueBtn"
                          onClick={() => handleSelectTrip(item.id)}
                          style={{ marginRight: '5px' }}
                        >
                          💰 BALANCE
                        </button>

                        {/* EDIT button — अगर payment है तो */}
                        {hasPaid && (
                          <button
                            className="editBtn"
                            onClick={() => handleEditTrip(item)}
                            style={{ marginRight: '5px' }}
                          >
                            ✏️ EDIT
                          </button>
                        )}

                        {/* DELETE button — अगर payment है तो */}
                        {hasPaid && (
                          <button
                            className="deleteBtn"
                            onClick={() => handleDeletePayment(item)}
                          >
                            🗑️ DELETE
                          </button>
                        )}
                      </td>
                    </tr>
                  );
                })}
                {filteredTripsLHB.length === 0 && (
                  <tr>
                    <td colSpan="11" className="empty">Koi Trip nahi mila.</td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        </div>

        {/* SELECTED TRIP DETAILS */}
        {lhbTrip && (
          <div className="card" style={{ padding: '20px', marginTop: '20px' }}>
            <h3 style={{ color: '#102a43' }}>💰 Trip Details: {lhbTrip.tripNo}</h3>

            <div className="marginBox">
              <div>
                <span>Lorry Freight</span>
                <strong>₹{money(lhbTrip._totalLorryFreight || lhbTrip.lorryFreight)}</strong>
              </div>
              <div>
                <span>Advance Paid</span>
                <strong>₹{money(lhbTrip._totalAdvance || lhbTrip.advance)}</strong>
              </div>
              <div>
                <span>Already Paid (LHB)</span>
                <strong style={{ color: '#16855b' }}>₹{money(lhbTrip._totalLhbPaid || 0)}</strong>
              </div>
              <div>
                <span>Total Balance</span>
                <strong style={{ color: '#c62828' }}>
                  ₹{money(lhbCurrentTotal())}
                </strong>
              </div>
            </div>

            <div className="sectionTitle">PAY TO (BROKER / OWNER)</div>
            <div className="formGrid">
              <div className="field">
                <label>Payment Kisko Karna Hai?</label>
                <select value={lhbPayTo} onChange={(e) => setLhbPayTo(e.target.value)}>
                  <option value="BROKER">BROKER (Broker Name: {lhbTrip.brokerName || "-"})</option>
                  <option value="OWNER">OWNER (Owner Name: {lhbTrip.ownerName || "-"})</option>
                </select>
              </div>
            </div>

            <div className="sectionTitle">ADJUSTMENTS (HALTING & DAMAGE)</div>
            <div className="formGrid">
              <div className="field">
                <label>Halting Addition (+)</label>
                <input type="number" value={lhbHalting} onChange={(e) => setLhbHalting(e.target.value)} placeholder="0" />
              </div>
              <div className="field">
                <label>Damage Deduction (-)</label>
                <input type="number" value={lhbDamage} onChange={(e) => setLhbDamage(e.target.value)} placeholder="0" />
              </div>
            </div>

            <div className="sectionTitle">PAYMENT MODE (SPLIT PAYMENT)</div>
            <div className="formGrid">
              <div className="field">
                <label>Cash Amount (₹)</label>
                <input type="number" value={lhbCash} onChange={(e) => setLhbCash(e.target.value)} placeholder="0" />
              </div>
              <div className="field">
                <label>NEFT / Bank Transfer (₹)</label>
                <input type="number" value={lhbBank} onChange={(e) => setLhbBank(e.target.value)} placeholder="0" />
              </div>
              <div className="field">
                <label>Challan & Bilty Deduction (₹)</label>
                <input type="number" value={lhbOther} onChange={(e) => setLhbOther(e.target.value)} placeholder="0" />
              </div>
              <div className="field full">
                <label>Remarks</label>
                <textarea value={lhbRemarks} onChange={(e) => setLhbRemarks(e.target.value)} placeholder="Payment remarks" />
              </div>
            </div>

            <div className="marginBox" style={{ marginTop: '15px' }}>
              <div>
                <span>Current Balance</span>
                <strong>₹{money(lhbCurrentTotal())}</strong>
              </div>
              <div>
                <span>Cash Paid</span>
                <strong>₹{money(lhbCash)}</strong>
              </div>
              <div>
                <span>NEFT Paid</span>
                <strong>₹{money(lhbBank)}</strong>
              </div>
              <div>
                <span>Challan & Bilty Deduction</span>
                <strong>₹{money(lhbOther)}</strong>
              </div>
              <div>
                <span>Total Paid (This Entry)</span>
                <strong>₹{money(lhbPaidTotal())}</strong>
              </div>
              <div>
                <span>Pending After This</span>
                <strong style={{ color: '#c62828' }}>₹{money(lhbPending())}</strong>
              </div>
            </div>

            <div className="formButtons">
              <button
                className="blueBtn"
                onClick={() => {
                  setLhbTrip(null);
                  setLhbSearch("");
                  setLhbHalting(0);
                  setLhbDamage(0);
                  setLhbCash(0);
                  setLhbBank(0);
                  setLhbOther(0);
                  setLhbRemarks("");
                  setShowHistory(false);
                }}
              >
                RESET
              </button>

              <button className="greenBtn" onClick={handleSaveBalance}>
                ✅ SAVE BALANCE
              </button>

              <button
                className="blueBtn"
                onClick={async () => {
                  await loadLhbHistory(lhbTrip.tripNo);
                  setShowHistory(!showHistory);
                }}
                style={{ background: '#6b7280' }}
              >
                📜 {showHistory ? 'HIDE HISTORY' : 'SHOW HISTORY'}
              </button>

              <button
                className="blueBtn"
                onClick={() => {
                  const phone = prompt("📱 WhatsApp Number (10 digit):", lhbTrip.driverMobile || "");
                  if (!phone) return;
                  if (!/^[0-9]{10}$/.test(phone.trim())) {
                    alert("❌ Sahi 10-digit mobile number daalein.");
                    return;
                  }
                  sendLHBWhatsApp(lhbTrip, phone.trim());
                }}
                style={{ background: '#25D366', borderColor: '#25D366' }}
              >
                📱 SEND WHATSAPP
              </button>
            </div>

            {/* HISTORY TABLE */}
            {showHistory && (
              <div style={{ marginTop: '20px', padding: '15px', background: '#f8fafc', borderRadius: '8px', border: '1px solid #e5e7eb' }}>
                <h4 style={{ color: '#102a43', marginTop: 0 }}>📜 Payment History — {lhbTrip.tripNo}</h4>
                {lhbHistory.length === 0 ? (
                  <div style={{ padding: '20px', textAlign: 'center', color: '#666' }}>
                    📭 Is trip ki koi payment history nahi hai.
                  </div>
                ) : (
                  <div className="tableWrapper">
                    <table>
                      <thead>
                        <tr>
                          <th>#</th>
                          <th>Date</th>
                          <th>Cash</th>
                          <th>Bank</th>
                          <th>Challan</th>
                          <th>Total Paid</th>
                          <th>Pending</th>
                          <th>Remarks</th>
                        </tr>
                      </thead>
                      <tbody>
                        {lhbHistory.map((h, idx) => (
                          <tr key={h.id}>
                            <td>{idx + 1}</td>
                            <td>{formatDate(h.payment_date)}</td>
                            <td>₹{money(h.cash)}</td>
                            <td>₹{money(h.bank)}</td>
                            <td>₹{money(h.challan)}</td>
                            <td style={{ color: '#16855b', fontWeight: 'bold' }}>₹{money(h.total_paid)}</td>
                            <td style={{ color: '#c62828', fontWeight: 'bold' }}>₹{money(h.pending)}</td>
                            <td style={{ fontSize: '11px' }}>{h.remarks || '-'}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            )}
          </div>
        )}
      </>
    );
  };

    // =========================================================
  // POD / DELIVERY MANAGEMENT - FUNCTIONS
  // =========================================================

  const updatePOD = (e) => {
    const { name, value } = e.target;

    setPodForm((prev) => ({
      ...prev,
      [name]: value,
    }));
  };


  // =========================================================
  // SELECT TRIP FOR POD
  // =========================================================

  const selectPODTrip = (tripId) => {
    const trip = trips.find(
      (item) => String(item.id) === String(tripId)
    );

    if (!trip) {
      setPodForm(createEmptyPOD());
      return;
    }

    const linkedBilty = bilties.find(
      (item) =>
        String(item.id) === String(trip.biltyId)
    );

    setPodForm((prev) => ({
      ...prev,

      tripId: trip.id,
      tripNo: trip.tripNo || "",
      biltyNo: trip.biltyNo || "",

      vehicleNo: trip.vehicleNo || "",
      vehicleType: trip.vehicleType || "",
      driverName: trip.driverName || "",
      driverMobile: trip.driverMobile || "",

      consignor:
        linkedBilty?.consignor ||
        trip.consignor ||
        "",

      consignee:
        linkedBilty?.consignee ||
        trip.consignee ||
        "",

      from: trip.from || "",
      to: trip.to || "",

      dispatchDate:
        trip.tripDate ||
        linkedBilty?.loadingDate ||
        "",

      status:
        trip.status === "DELIVERED"
          ? "DELIVERED"
          : "IN TRANSIT",
    }));
  };


  // =========================================================
  // SAVE POD
  // =========================================================

    const savePOD = async () => {
  if (!podForm.tripId) {
    alert("Please select Trip.");
    return;
  }
  
  
  // 🔥 R2 UPLOAD START
  let frontUrl = podForm.documentData || "";
  let backUrl = podForm.documentDataBack || "";

  // FRONT SIDE R2 PE UPLOAD KARO
  if (podForm.documentData && podForm.documentData.startsWith("data:")) {
    try {
      const frontRes = await fetch(podForm.documentData);
      const frontBlob = await frontRes.blob();
      const frontFile = new File([frontBlob], podForm.documentName || "front.jpg", { type: podForm.documentType });

      frontUrl = await uploadToR2(frontFile, "pod", `${podForm.biltyNo}-front-${Date.now()}.jpg`);
      console.log("✅ Front uploaded to R2:", frontUrl);
    } catch (e) {
      alert("❌ Front upload failed: " + e.message);
      return;
    }
  }

  // BACK SIDE R2 PE UPLOAD KARO
  if (podForm.documentDataBack && podForm.documentDataBack.startsWith("data:")) {
    try {
      const backRes = await fetch(podForm.documentDataBack);
      const backBlob = await backRes.blob();
      const backFile = new File([backBlob], podForm.documentNameBack || "back.jpg", { type: podForm.documentTypeBack });

      backUrl = await uploadToR2(backFile, "pod", `${podForm.biltyNo}-back-${Date.now()}.jpg`);
      console.log("✅ Back uploaded to R2:", backUrl);
    } catch (e) {
      alert("❌ Back upload failed: " + e.message);
      return;
    }
  }
 // 🔥 R2 UPLOAD END

  // 🔥 POD NUMBER AUTO GENERATE
  let autoPodNo = podForm.podNo;
  if (!autoPodNo || autoPodNo.trim() === "") {
    const year = new Date().getFullYear();
    const nextNumber = pods.length + 1;
    autoPodNo = `POD-${year}-${String(nextNumber).padStart(5, "0")}`;
  }

  // 🔥 DELIVERY DATE AUTO GENERATE (YE LINES MISSING THI)
  let autoDeliveryDate = podForm.deliveryDate;
  if (!autoDeliveryDate || autoDeliveryDate.trim() === "") {
    autoDeliveryDate = new Date().toISOString().slice(0, 10);
  }

  const podData = {
    id: undefined,
    ...podForm,
    podNo: autoPodNo,
    deliveryDate: autoDeliveryDate,

// 🔥 YE 3 LINES YAHAN ADD KARO (Khali "" ko 0 banane ke liye)
    shortageAmount: Number(podForm.shortageAmount || 0),
    damageAmount: Number(podForm.damageAmount || 0),
    claimAmount: Number(podForm.claimAmount || 0),

    // FRONT SIDE
    documentName: podForm.documentName || "",
    documentType: podForm.documentType || "",
    documentData: frontUrl,        // 🔥 R2 URL save karo
    // 🆕 BACK SIDE
    documentNameBack: podForm.documentNameBack || "",
    documentTypeBack: podForm.documentTypeBack || "",
    documentDataBack: backUrl,     // 🔥 R2 URL save karo
      firm_id: currentFirm?.id || null,  // 🔥 YE LINE ADD KARO

  };
  try {
// 🔥 YE 2 LINES YAHAN ADD KARO (try ke theek baad)
    delete podData.id;
    if (podData.id) delete podData.id;

    if (editingPOD) {
      let { error } = await supabase.from('pods').update(podData).eq('id', editingPOD);
      if (!error) {
        setEditingPOD(null);
        setPodForm(createEmptyPOD());
        alert("POD updated successfully.");
      }
    } else {
      let { error } = await supabase.from('pods').insert([podData]);
      if (!error) {
        setPodForm(createEmptyPOD());
        alert("POD saved successfully.");
      }
    }

        // 🔥 POD SAVE HONE KE BAAD, TRIP MEIN POD RECEIVED UPDATE KARO
    if (!editingPOD) { // Sirf naya POD save karte waqt update karo
      try {
        const podDate = podForm.deliveryDate || new Date().toISOString().slice(0, 10);
        
                // Trip table mein same tripNo wali saari rows update karo (FIRM-WISE)
        const { error: tripUpdateError } = await supabase
          .from('trips')
          .update({ 
            podReceived: true,
            podReceivedDate: podDate,
            podUpdatedAt: new Date().toISOString()
          })
          .eq('tripNo', podForm.tripNo)
          .eq('firm_id', currentFirm?.id);
          

        if (tripUpdateError) {
          console.error("Trip POD update error:", tripUpdateError);
        } else {
          console.log("✅ Trip POD Received updated automatically!");
        }
      } catch (e) {
        console.error("Error updating trip POD:", e);
      }
    }
    loadAllData();
  } catch (e) {
    alert("❌ Error: " + e.message);
  }
};

  const editPOD = (item) => {
    setPodForm({
      ...createEmptyPOD(),
      ...item,
      id: item.id,
    });
    setEditingPOD(item);
    setPage("pod");
    goTop();
  };

  // =========================================================
  // DELETE POD
  // =========================================================

    const deletePOD = async (id) => {
    if (!window.confirm("Are you sure you want to delete this POD?")) return;
    try {
      let { error } = await supabase.from('pods').delete().eq('id', id);
      if (!error) {
        loadAllData();
      }
    } catch (e) {
      alert("❌ Error: " + e.message);
    }
  };

  // =========================================================
  // VIEW POD DOCUMENT
  // =========================================================

  const viewPODDocument = (item, side = 'front') => {
  let documentData, documentName;
  
  if (side === 'front') {
    documentData = item.documentData;
    documentName = item.documentName || "Front Side";
  } else {
    documentData = item.documentDataBack;
    documentName = item.documentNameBack || "Back Side";
  }
  
  if (!documentData) {
    alert(`Is POD ki ${side} side upload nahi hai.`);
    return;
  }

  const newWindow = window.open();
  if (!newWindow) {
    alert("Popup blocked hai. Please browser mein popup allow karein.");
    return;
  }

  // Check if it's an image
  if (item.documentType && item.documentType.startsWith("image/")) {
    newWindow.document.write(`
      <html>
        <head>
          <title>${documentName}</title>
        </head>
        <body style="margin:0; padding:20px; background:#f3f4f6; text-align:center;">
          <h2>${documentName}</h2>
          <img src="${documentData}" style="max-width:100%; max-height:90vh; object-fit:contain;" />
        </body>
      </html>
    `);
  } else {
    newWindow.document.write(`
      <html>
        <head>
          <title>${documentName}</title>
        </head>
        <body style="margin:0;">
          <iframe src="${documentData}" style="width:100%; height:100vh; border:none;"></iframe>
        </body>
      </html>
    `);
  }
  newWindow.document.close();
};

  // =========================================================
  // GENERATE POD NUMBER
  // =========================================================

  const getNextPODNumber = () => {
    const year = new Date().getFullYear();

    return `POD-${year}-${String(
      pods.length + 1
    ).padStart(5, "0")}`;
  };
  // =========================================================
  // POD / DELIVERY PAGE
  // =========================================================

  const renderPODPage = () => {
  // =====================================================
  // DEVICE DETECTION
  // =====================================================
  const isMobile = /Android|iPhone|iPad|iPod|Opera Mini|IEMobile|Mobile/i.test(navigator.userAgent);
  
  const filteredPODs = pods.filter((item) =>
    `
      ${item.podNo}
      ${item.tripNo}
      ${item.biltyNo}
      ${item.vehicleNo}
      ${item.driverName}
      ${item.consignor}
      ${item.consignee}
      ${item.from}
      ${item.to}
      ${item.status}
    `
      .toLowerCase()
      .includes(podSearch.toLowerCase())
  );

  // =====================================================
  // BILTY SEARCH FUNCTION
  // =====================================================
  const searchBiltyForPOD = (biltyNo) => {
    if (!biltyNo.trim()) {
      setPodForm(prev => ({
        ...prev,
        biltyNo: "",
        from: "",
        to: "",
        consignor: "",
        consignee: "",
        vehicleNo: "",
        driverName: "",
        driverMobile: "",
        tripNo: "",
        tripId: ""
      }));
      return;
    }

    const foundBilty = bilties.find(
      (item) => String(item.bilty || "").trim().toUpperCase() === String(biltyNo).trim().toUpperCase()
    );

    if (!foundBilty) {
      alert("❌ Bilty number not found! Please check.");
      return;
    }

    const foundTrip = trips.find(
      (item) => String(item.biltyId) === String(foundBilty.id)
    );

    setPodForm(prev => ({
      ...prev,
      biltyNo: foundBilty.bilty,
      from: foundBilty.pickup || "",
      to: foundBilty.delivery || "",
      consignor: foundBilty.consignor || "",
      consignee: foundBilty.consignee || "",
      vehicleNo: foundTrip?.vehicleNo || foundBilty.vehicle || "",
      driverName: foundTrip?.driverName || foundBilty.driver || "",
      driverMobile: foundTrip?.driverMobile || foundBilty.driverMobile || "",
      tripNo: foundTrip?.tripNo || "",
      tripId: foundTrip?.id || "",
      dispatchDate: foundTrip?.tripDate || foundBilty.loadingDate || "",
    }));

    alert(`✅ Bilty ${foundBilty.bilty} found! From: ${foundBilty.pickup} → To: ${foundBilty.delivery}`);
  };

  // =====================================================
  // CAPTURE FROM CAMERA
  // =====================================================
  const captureFromCamera = () => {
    const imageSrc = webcamRef.current.getScreenshot();
    if (!imageSrc) {
      alert("❌ Could not capture image. Please try again.");
      return;
    }

    if (cameraSide === 'front') {
      setPodForm(prev => ({
        ...prev,
        documentName: `Front_${Date.now()}.jpg`,
        documentType: "image/jpeg",
        documentData: imageSrc
      }));
    } else {
      setPodForm(prev => ({
        ...prev,
        documentNameBack: `Back_${Date.now()}.jpg`,
        documentTypeBack: "image/jpeg",
        documentDataBack: imageSrc
      }));
    }
    setShowCamera(false);
    alert(`✅ ${cameraSide === 'front' ? 'Front' : 'Back'} side captured successfully!`);
  };

  return (
    <>
      {/* =====================================================
          CAMERA MODAL (Only on Mobile)
      ===================================================== */}
      {showCamera && isMobile && (
        <div className="printOverlay" onClick={() => setShowCamera(false)}>
          <div 
            className="printDocument" 
            style={{ 
              maxWidth: '500px', 
              margin: '50px auto', 
              padding: '20px',
              background: 'white',
              borderRadius: '12px',
              boxShadow: '0 10px 40px rgba(0,0,0,0.3)'
            }}
            onClick={(e) => e.stopPropagation()}
          >
            <h2 style={{ margin: '0 0 10px 0', color: '#102a43' }}>
              📸 Scan {cameraSide === 'front' ? 'Front' : 'Back'} Side
            </h2>
            <p style={{ color: '#666', fontSize: '13px', marginBottom: '15px' }}>
              {cameraSide === 'front' ? 'Front side' : 'Back side'} of POD document
            </p>
            
            <div style={{ 
              background: '#000', 
              borderRadius: '8px', 
              overflow: 'hidden',
              marginBottom: '15px'
            }}>
              <Webcam
                audio={false}
                ref={webcamRef}
                screenshotFormat="image/jpeg"
                videoConstraints={{
                  facingMode: 'environment'
                }}
                style={{ width: '100%', height: 'auto' }}
                onUserMediaError={(e) => {
                  alert("❌ Camera access denied! Please allow camera permission.");
                  setShowCamera(false);
                }}
              />
            </div>

            <div style={{ display: 'flex', gap: '12px', justifyContent: 'center' }}>
              <button
                className="grayBtn"
                onClick={() => setShowCamera(false)}
                style={{ padding: '12px 24px' }}
              >
                ❌ CANCEL
              </button>
              <button
                className="greenBtn"
                onClick={captureFromCamera}
                style={{ padding: '12px 24px' }}
              >
                📸 CAPTURE
              </button>
            </div>
          </div>
        </div>
      )}

      {/* =====================================================
          PAGE HEADER
      ===================================================== */}
      <div className="pageTitle">
        <h2>{editingPOD ? "Edit POD / Delivery" : "POD / Delivery Management"}</h2>
        <p>
          {isMobile ? '📱 Scan & Upload' : '💻 Upload'} — Bilty number search → Auto fill → {isMobile ? 'Scan' : 'Upload'}
        </p>
      </div>

      {/* =====================================================
          POD FORM
      ===================================================== */}
      <div className="card">
        <div className="tripHeader">
          <div>
            <h3>{editingPOD ? "Edit POD" : "Create POD / Delivery"}</h3>
          </div>
          <div className="tripNumberBox">
            <strong>POD No: {podForm.podNo || getNextPODNumber()}</strong>
          </div>
        </div>

        {/* =====================================================
            BILTY SEARCH
        ===================================================== */}
        <div className="sectionTitle" style={{ background: '#1769aa', color: 'white', padding: '10px 15px', borderRadius: '6px' }}>
          🔍 SEARCH BILTY NUMBER
        </div>

        <div className="formGrid">
          <div className="field">
            <label>Bilty Number *</label>
            <div className="inputButton">
              <input
                type="text"
                value={podForm.biltyNo}
                onChange={(e) => {
                  setPodForm(prev => ({ ...prev, biltyNo: e.target.value }));
                }}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') {
                    e.preventDefault();
                    searchBiltyForPOD(podForm.biltyNo);
                  }
                }}
                placeholder="Type Bilty No. and press Enter"
                style={{ flex: 1 }}
              />
              <button
                type="button"
                className="blueBtn"
                onClick={() => searchBiltyForPOD(podForm.biltyNo)}
                style={{ whiteSpace: 'nowrap' }}
              >
                🔍 SEARCH
              </button>
            </div>
            <small style={{ color: '#666', fontSize: '11px' }}>
              💡 Bilty number dalo aur Enter press karo — From, To, Consignor, Vehicle sab auto fill ho jayega!
            </small>
          </div>
        </div>

        {/* =====================================================
            AUTO-FILLED DETAILS
        ===================================================== */}
        <div className="sectionTitle">📋 ROUTE & PARTY DETAILS</div>

        <div className="formGrid">
          <div className="field">
            <label>Trip No.</label>
            <input value={podForm.tripNo} readOnly style={{ background: '#f0f0f0' }} />
          </div>
          <div className="field">
            <label>From</label>
            <input value={podForm.from} readOnly style={{ background: '#f0f0f0' }} />
          </div>
          <div className="field">
            <label>To</label>
            <input value={podForm.to} readOnly style={{ background: '#f0f0f0' }} />
          </div>
          
          <div className="field">
            <label>Vehicle No.</label>
            <input value={podForm.vehicleNo} readOnly style={{ background: '#f0f0f0' }} />
          </div>
          <div className="field">
            <label>Driver Name</label>
            <input value={podForm.driverName} readOnly style={{ background: '#f0f0f0' }} />
          </div>
          <div className="field">
            <label>Driver Mobile</label>
            <input value={podForm.driverMobile} readOnly style={{ background: '#f0f0f0' }} />
          </div>
        </div>

             
        {/* =====================================================
            POD SCAN / UPLOAD - FRONT & BACK
        ===================================================== */}
        <div className="sectionTitle" style={{ background: '#c62828', color: 'white', padding: '10px 15px', borderRadius: '6px' }}>
          📸 POD {isMobile ? 'SCAN' : 'UPLOAD'} — FRONT & BACK
        </div>

        <div className="formGrid">
          {/* FRONT SIDE */}
          <div className="field" style={{ border: '2px solid #1769aa', padding: '15px', borderRadius: '8px' }}>
            <label style={{ fontWeight: 'bold', color: '#1769aa' }}>📄 Front Side *</label>
            
            {isMobile ? (
              <>
                <button
                  type="button"
                  className="blueBtn"
                  onClick={() => {
                    setCameraSide('front');
                    setShowCamera(true);
                  }}
                  style={{ width: '100%', padding: '12px', marginBottom: '10px', fontSize: '16px' }}
                >
                  📸 SCAN FRONT SIDE
                </button>
                <input
                  type="file"
                  accept="image/*,.pdf"
                  onChange={(e) => {
                    const file = e.target.files?.[0];
                    if (!file) return;
                    if (file.size > 5 * 1024 * 1024) {
                      alert("Document size maximum 5 MB ho sakta hai.");
                      e.target.value = "";
                      return;
                    }
                    const reader = new FileReader();
                    reader.onload = () => {
                      setPodForm((prev) => ({
                        ...prev,
                        documentName: file.name,
                        documentType: file.type,
                        documentData: reader.result,
                      }));
                    };
                    reader.readAsDataURL(file);
                  }}
                  style={{ padding: '8px', width: '100%' }}
                />
                <small style={{ color: '#666', fontSize: '11px' }}>
                  💡 SCAN button use karein ya file upload karein
                </small>
              </>
            ) : (
              <input
                type="file"
                accept="image/*,.pdf"
                onChange={(e) => {
                  const file = e.target.files?.[0];
                  if (!file) return;
                  if (file.size > 5 * 1024 * 1024) {
                    alert("Document size maximum 5 MB ho sakta hai.");
                    e.target.value = "";
                    return;
                  }
                  const reader = new FileReader();
                  reader.onload = () => {
                    setPodForm((prev) => ({
                      ...prev,
                      documentName: file.name,
                      documentType: file.type,
                      documentData: reader.result,
                    }));
                  };
                  reader.readAsDataURL(file);
                }}
                style={{ padding: '8px', width: '100%' }}
              />
            )}
            
            {podForm.documentName && (
              <div style={{ marginTop: "8px", padding: "8px", background: "#e3f2fd", borderRadius: "6px" }}>
                ✅ <strong>{podForm.documentName}</strong>
                <button
                  type="button"
                  className="deleteBtn"
                  style={{ marginLeft: "10px" }}
                  onClick={() =>
                    setPodForm((prev) => ({
                      ...prev,
                      documentName: "",
                      documentType: "",
                      documentData: "",
                    }))
                  }
                >
                  REMOVE
                </button>
              </div>
            )}
          </div>

          {/* BACK SIDE */}
          <div className="field" style={{ border: '2px solid #6b7280', padding: '15px', borderRadius: '8px' }}>
            <label style={{ fontWeight: 'bold', color: '#6b7280' }}>📄 Back Side (Optional)</label>
            
            {isMobile ? (
              <>
                <button
                  type="button"
                  className="blueBtn"
                  onClick={() => {
                    setCameraSide('back');
                    setShowCamera(true);
                  }}
                  style={{ width: '100%', padding: '12px', marginBottom: '10px', fontSize: '16px', background: '#6b7280' }}
                >
                  📸 SCAN BACK SIDE
                </button>
                <input
                  type="file"
                  accept="image/*,.pdf"
                  onChange={(e) => {
                    const file = e.target.files?.[0];
                    if (!file) return;
                    if (file.size > 5 * 1024 * 1024) {
                      alert("Document size maximum 5 MB ho sakta hai.");
                      e.target.value = "";
                      return;
                    }
                    const reader = new FileReader();
                    reader.onload = () => {
                      setPodForm((prev) => ({
                        ...prev,
                        documentNameBack: file.name,
                        documentTypeBack: file.type,
                        documentDataBack: reader.result,
                      }));
                    };
                    reader.readAsDataURL(file);
                  }}
                  style={{ padding: '8px', width: '100%' }}
                />
                <small style={{ color: '#666', fontSize: '11px' }}>
                  💡 SCAN button use karein ya file upload karein
                </small>
              </>
            ) : (
              <input
                type="file"
                accept="image/*,.pdf"
                onChange={(e) => {
                  const file = e.target.files?.[0];
                  if (!file) return;
                  if (file.size > 5 * 1024 * 1024) {
                    alert("Document size maximum 5 MB ho sakta hai.");
                    e.target.value = "";
                    return;
                  }
                  const reader = new FileReader();
                  reader.onload = () => {
                    setPodForm((prev) => ({
                      ...prev,
                      documentNameBack: file.name,
                      documentTypeBack: file.type,
                      documentDataBack: reader.result,
                    }));
                  };
                  reader.readAsDataURL(file);
                }}
                style={{ padding: '8px', width: '100%' }}
              />
            )}
            
            {podForm.documentNameBack && (
              <div style={{ marginTop: "8px", padding: "8px", background: "#f3f4f6", borderRadius: "6px" }}>
                ✅ <strong>{podForm.documentNameBack}</strong>
                <button
                  type="button"
                  className="deleteBtn"
                  style={{ marginLeft: "10px" }}
                  onClick={() =>
                    setPodForm((prev) => ({
                      ...prev,
                      documentNameBack: "",
                      documentTypeBack: "",
                      documentDataBack: "",
                    }))
                  }
                >
                  REMOVE
                </button>
              </div>
            )}
          </div>
        </div>

              {/* =====================================================
            BUTTONS
        ===================================================== */}
        <div className="formButtons">
          {editingPOD && (
            <button
              className="grayBtn"
              onClick={() => {
                setEditingPOD(null);
                setPodForm(createEmptyPOD());
              }}
            >
              CANCEL
            </button>
          )}
          <button className="greenBtn" onClick={savePOD}>
            {editingPOD ? "UPDATE POD" : "SAVE POD"}
          </button>
        </div>
      </div>

      {/* =====================================================
          POD LIST
      ===================================================== */}
      <div className="card">
        <div className="listHeader">
          <div>
            <h2>POD / Delivery List</h2>
            <p>Total: {pods.length}</p>
          </div>
          <input
            className="search"
            placeholder="Search POD / Trip / Bilty / Vehicle / Party..."
            value={podSearch}
            onChange={(e) => setPodSearch(e.target.value)}
          />
        </div>

        <div className="tableWrapper">
          <table>
            <thead>
              <tr>
                <th>POD No.</th>
                <th>Bilty</th>
                <th>From</th>
                <th>To</th>
                <th>Vehicle</th>
                <th>Delivery Date</th>
                <th>Status</th>
                <th>Claim</th>
                <th>Scan</th>
                <th>Action</th>
              </tr>
            </thead>
            <tbody>
              {filteredPODs.map((item) => (
                <tr key={item.id}>
                  <td><strong>{item.podNo}</strong></td>
                  <td>{item.biltyNo}</td>
                  <td>{item.from}</td>
                  <td>{item.to}</td>
                  <td>{item.vehicleNo}</td>
                  <td>{formatDate(item.deliveryDate)}</td>
                  <td>
                    <span className={item.status === "DELIVERED" ? "statusActive" : "statusInactive"}>
                      {item.status}
                    </span>
                  </td>
                  <td>₹{money(item.claimAmount)}</td>
                  <td>
                    {item.documentData && <span style={{ color: '#16855b' }}>📄Front</span>}
                    {item.documentDataBack && <span style={{ color: '#1769aa', marginLeft: '5px' }}>📄Back</span>}
                    {!item.documentData && !item.documentDataBack && <span style={{ color: '#999' }}>❌</span>}
                  </td>
                  <td>
                    <button className="editBtn" onClick={() => editPOD(item)}>EDIT</button>
                    {item.documentData && (
                      <button 
                        className="printBtn" 
                        onClick={() => viewPODDocument(item, 'front')}
                        style={{ background: '#1769aa' }}
                      >
                        📄 Front
                      </button>
                    )}
                    {item.documentDataBack && (
                      <button 
                        className="printBtn" 
                        onClick={() => viewPODDocument(item, 'back')}
                        style={{ background: '#6b7280' }}
                      >
                        📄 Back
                      </button>
                    )}
                    // Ab aisa karo:
{userRole === "ADMIN" && (
  <button className="deleteBtn" onClick={() => deletePOD(item.id)}>DELETE</button>
)}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
          {filteredPODs.length === 0 && <div className="empty">No POD found.</div>}
        </div>
      </div>
    </>
  );
};

  // =========================================================
  // ACCOUNTS FUNCTIONS
  // =========================================================

  const updateAccount = (e) => {
    const { name, value } = e.target;

    setAccountForm((prev) => ({
      ...prev,
      [name]: value,
    }));
  };

   const saveAccount = async () => {
  console.log("🚀 SAVE ACCOUNT STARTED");
  console.log("📝 accountForm:", accountForm);
  console.log("🏢 currentFirm:", currentFirm);

  // ✅ FIRM CHECK — sabse pehle
  if (!currentFirm?.id) {
    alert("❌ Firm load nahi hua! Page refresh karein.");
    return;
  }

  if (!accountForm.date) { alert("Date select karein."); return; }
  if (!accountForm.partyName.trim()) { alert("Party Name enter karein."); return; }

  let finalAmount = Number(accountForm.amount || 0);

  if (accountForm.allocationType === "BILL" && accountForm.billIds && accountForm.billIds.length > 0) {
    const calculatedAdjustAmount = accountForm.billIds.reduce((sum, billId) => {
      return sum + Number(accountForm.billAllocations?.[billId] || 0);
    }, 0);

    if (calculatedAdjustAmount <= 0) {
      alert("❌ Please adjust amount enter karein niche bill settlement table mein.");
      return;
    }
    finalAmount = calculatedAdjustAmount;
  }

  if (finalAmount <= 0) {
    alert("Valid amount enter karein.");
    return;
  }

// 🔥 Bill numbers nikaalo
const selectedBillNos = (accountForm.billIds || []).map(id => {
  const b = bills.find(x => String(x.id) === String(id));
  return b?.billNo || "";
}).filter(Boolean);
const finalBillNo = accountForm.billNo || selectedBillNos.join(", ");

console.log("🔥 BILLS SELECTED:", accountForm.billIds);
console.log("🔥 BILL NO:", finalBillNo);
console.log("🔥 ALLOCATIONS:", accountForm.billAllocations);

  const finalAccountData = {
    firm_id: currentFirm.id,
    date: accountForm.date,
    type: accountForm.type || "RECEIPT",
    party_name: accountForm.partyName || "",
    amount: String(finalAmount),
    payment_mode: accountForm.paymentMode || "BANK",
    reference_no: accountForm.referenceNo || "",
    category: accountForm.category || "OTHER",
    remarks: accountForm.remarks || "",
    allocation_type: accountForm.allocationType || "ON ACCOUNT",
    tds_type: accountForm.tdsType || "NO TDS",
    tds_name: accountForm.tdsName || "",
    tan_number: accountForm.tanNumber || "",
    tds_amount: String(accountForm.tdsAmount || 0),
    bill_no: finalBillNo,
    bill_ids: JSON.stringify(accountForm.billIds || []),
    bill_allocations: JSON.stringify(accountForm.billAllocations || {}),
    bill_tds: JSON.stringify(accountForm.billTds || {}),
    bill_deductions: JSON.stringify(accountForm.billDeductions || {}),
    bill_net_amounts: JSON.stringify(accountForm.billNetAmounts || {}),
  };

  // 🔥 Receipt number sirf insert ke time
  if (!editingAccount && finalAccountData.type === "RECEIPT") {
    finalAccountData.money_receipt_no = `MR-${new Date().getFullYear()}-${String(accounts.length + 1).padStart(4, "0")}`;
  }

  console.log("💾 PAYLOAD:", finalAccountData);

  try {
    let result;
    if (editingAccount && editingAccount.id) {
      result = await supabase
        .from('accounts')
        .update(finalAccountData)
        .eq('id', editingAccount.id)
        .eq('firm_id', currentFirm.id);
    } else {
      result = await supabase
        .from('accounts')
        .insert([finalAccountData]);
    }

    console.log("📊 RESULT:", result);
    if (result.error) throw result.error;

    alert("✅ Account Entry saved successfully.");
    setAccountForm(createEmptyAccount());
    setEditingAccount(null);
// 🔥 Direct refresh — accounts turant update
const { data: freshAccounts } = await supabase
  .from('accounts')
  .select('*')
  .eq('firm_id', currentFirm.id);
if (freshAccounts) setAccounts(freshAccounts);
  } catch (e) {
    console.error("❌ ERROR:", e);
    alert("❌ Error: " + e.message);
  }
};


// 🔥 EDIT ACCOUNT
const editAccount = (account) => {
  setEditingAccount(account);
  setAccountForm({
    id: account.id,
    date: account.date || new Date().toISOString().slice(0, 10),
    type: account.type || "RECEIPT",
    partyName: account.party_name || account.partyName || "",
    amount: account.amount || "",
    paymentMode: account.payment_mode || account.paymentMode || "BANK",
    referenceNo: account.reference_no || account.referenceNo || "",
    billNo: account.bill_no || account.billNo || "",
    billIds: Array.isArray(account.bill_ids) ? account.bill_ids : [],
    billAllocations: account.bill_allocations || {},
    billTds: account.bill_tds || {},
    billDeductions: account.bill_deductions || {},
    billNetAmounts: account.bill_net_amounts || {},
    allocationType: account.allocation_type || "ON ACCOUNT",
    tdsType: account.tds_type || "NO TDS",
    tdsName: account.tds_name || "",
    tanNumber: account.tan_number || "",
    tdsAmount: account.tds_amount || "",
    category: account.category || "OTHER",
    remarks: account.remarks || "",
    showBillSelector: false,
  });
  window.scrollTo({ top: 0, behavior: "smooth" });
};

// 🔥 DELETE ACCOUNT
const deleteAccount = async (id) => {
  if (!window.confirm("Pakka delete karna hai?")) return;
  try {
    const { error } = await supabase
      .from("accounts")
      .delete()
      .eq("id", id)
      .eq("firm_id", currentFirm.id);
    if (error) throw error;
    alert("✅ Deleted!");
    await loadAllData();
  } catch (e) {
    alert("❌ Error: " + e.message);
  }
};
  // =========================================================
  // ACCOUNTS SUMMARY
  // =========================================================

  const totalReceipt = accounts
    .filter((item) => item.type === "RECEIPT")
    .reduce(
      (total, item) =>
        total + Number(item.amount || 0),
      0
    );

  const totalPayment = accounts
    .filter((item) => item.type === "PAYMENT")
    .reduce(
      (total, item) =>
        total + Number(item.amount || 0),
      0
    );

  const totalExpense = accounts
    .filter((item) => item.type === "EXPENSE")
    .reduce(
      (total, item) =>
        total + Number(item.amount || 0),
      0
    );

  const accountBalance =
    totalReceipt -
    totalPayment -
    totalExpense;
  // =========================================================
  // ACCOUNTS PAGE
  // =========================================================

  const renderAccountsPage = () => {
   const filteredAccounts = accounts.filter((item) =>
  `
    ${item.date || ""}
    ${item.type || ""}
    ${item.party_name || item.partyName || ""}
    ${item.amount || ""}
    ${item.payment_mode || item.paymentMode || ""}
    ${item.reference_no || item.referenceNo || ""}
    ${item.bill_no || item.billNo || ""}
    ${item.category || ""}
    ${item.remarks || ""}
  `
    .toLowerCase()
    .includes(accountSearch.toLowerCase())
);

    return (
  <>
    <div className="pageTitle">
      <h2>Accounts</h2>
          <p>
            Receipt, Payment, Expense & Ledger Management
          </p>
        </div>


        {/* =====================================================
            ACCOUNT SUMMARY
        ===================================================== */}

        <div className="marginBox">

          <div>
            <span>TOTAL RECEIPT</span>

            <strong>
              ₹{money(totalReceipt)}
            </strong>
          </div>

          <div>
            <span>TOTAL PAYMENT</span>

            <strong>
              ₹{money(totalPayment)}
            </strong>
          </div>

          <div>
            <span>TOTAL EXPENSE</span>

            <strong>
              ₹{money(totalExpense)}
            </strong>
          </div>

          <div>
            <span>NET BALANCE</span>

            <strong>
              ₹{money(accountBalance)}
            </strong>
          </div>

        </div>


        {/* =====================================================
            ACCOUNT FORM
        ===================================================== */}

        <div className="card">

          <div className="tripHeader">

            <div>
              <h3>
                {editingAccount
                  ? "Edit Account Entry"
                  : "New Account Entry"}
              </h3>
            </div>

          </div>


          <div className="sectionTitle">
            TRANSACTION DETAILS
          </div>


          <div className="formGrid">

            <div className="field">
              <label>Date *</label>

              <input
                type="date"
                name="date"
                value={accountForm.date}
                onChange={updateAccount}
              />
            </div>

            {accountForm.type === "RECEIPT" && (
    <div className="field">
      <label>Money Receipt No.</label>

      <input
        type="text"
        value={
          editingAccount?.moneyReceiptNo ||
          "AUTO GENERATE"
        }
        readOnly
        style={{
          fontWeight: "700",
          letterSpacing: "0.5px",
        }}
      />
    </div>
  )}




            <div className="field">
              <label>Entry Type *</label>

              <select
                name="type"
                value={accountForm.type}
                onChange={updateAccount}
              >
                <option value="RECEIPT">
                  RECEIPT
                </option>

                <option value="PAYMENT">
                  PAYMENT
                </option>

                <option value="EXPENSE">
                  EXPENSE
                </option>
              </select>
            </div>


           <div className="field">
  <label>Party Name *</label>
  <select
    name="partyName"
    value={accountForm.partyName}
    onChange={(e) => {
      updateAccount(e);
      // Jab party change ho toh purane selected bills clear ho jayein
      setAccountForm((prev) => ({
        ...prev,
        partyName: e.target.value,
        billIds: [],
        billAllocations: {},
        billTds: {},
        billDeductions: {},
      }));
    }}
  >
    <option value="">-- Select Customer / Party --</option>
    {/* 🔥 Unique Customer Names nikaalein (Bills + Bilties se) */}
    {[
      ...new Set([
        ...bills.map((b) => b.partyName),
        ...bilties.map((b) => b.consignor),
        ...bilties.map((b) => b.consignee),
      ]),
    ]
      .filter(Boolean)
      .sort()
      .map((name) => (
        <option key={name} value={name}>
          {name}
        </option>
      ))}
  </select>
</div>


  <div className="field">
    <label>Entry Allocation</label>

    <select
      name="allocationType"
      value={accountForm.allocationType || "ON ACCOUNT"}
      onChange={updateAccount}
    >
      <option value="ON ACCOUNT">
        ON ACCOUNT
      </option>

      <option value="BILL">
        AGAINST BILL
      </option>
    </select>
  </div>



{accountForm.allocationType === "BILL" && (
  <div className="field full">
    <label>Pending Bills / Bilty</label>

    <div
      style={{
        display: "flex",
        justifyContent: "space-between",
        alignItems: "center",
        marginBottom: "10px",
      }}
    >
      <strong>Select Pending Bills</strong>
      <button
        type="button"
        className="blueBtn"
        onClick={() => {
          setAccountForm((prev) => ({
            ...prev,
            showBillSelector: !prev.showBillSelector,
          }));
        }}
      >
        {accountForm.showBillSelector ? "− CLOSE BILLS" : "+ ADD BILL"}
      </button>
    </div>

    {accountForm.showBillSelector && (
      <div className="card" style={{ marginBottom: "15px", padding: "15px" }}>
        <h4>Customer Pending Bills</h4>

        <div className="tableWrapper">
          <table>
            <thead>
              <tr>
                <th>Select</th>
                <th>Bill No.</th>
                <th>Bilty No.</th>
                <th>Date</th>
                <th>Party</th>
                <th>Bill Amount</th>
                <th>Already Adjusted</th>
                <th>Pending</th>
                <th>Adjust Amount</th>
                <th>TDS</th>
                <th>Deduction</th>
              </tr>
            </thead>
            <tbody>
              {(() => {
                if (!accountForm.partyName) {
                  return (
                    <tr>
                      <td colSpan="11" style={{ textAlign: "center", color: "#999", padding: "20px" }}>
                        Pehle Party Name select karein.
                      </td>
                    </tr>
                  );
                }

                const selectedParty = String(accountForm.partyName).trim().toUpperCase();
                let pendingItems = [];

               bills.forEach((bill) => {
  const billParty = String(bill.partyName || "").trim().toUpperCase();
  
  if (selectedParty === billParty) {
    const billAmount = Number(bill.subtotal || bill.total || 0);
    const billIdStr = String(bill.id);
    
    const adjusted = accounts.reduce((sum, account) => {
      if (account.id === editingAccount?.id) return sum;
      
      // 🔥 JSON string parse karo
      let allocations = account.bill_allocations || account.billAllocations || {};
      if (typeof allocations === "string") {
        try { allocations = JSON.parse(allocations); } catch { allocations = {}; }
      }
      
      let tdsMap = account.bill_tds || account.billTds || {};
      if (typeof tdsMap === "string") {
        try { tdsMap = JSON.parse(tdsMap); } catch { tdsMap = {}; }
      }
      
      let deductions = account.bill_deductions || account.billDeductions || {};
      if (typeof deductions === "string") {
        try { deductions = JSON.parse(deductions); } catch { deductions = {}; }
      }

      const allocation = allocations?.[billIdStr] || allocations?.[bill.id];
      const tdsVal = tdsMap?.[billIdStr] || tdsMap?.[bill.id];
      const deductionVal = deductions?.[billIdStr] || deductions?.[bill.id];
      
      return sum + Number(allocation || 0) + Number(tdsVal || 0) + Number(deductionVal || 0);
    }, 0);

    const pending = billAmount - adjusted;
    if (pending > 0.01) {
      pendingItems.push({
        ...bill,
        billAmount,
        alreadyAdjusted: adjusted,
        pending,
      });
    }
  }
});

                if (pendingItems.length === 0) {
                  return (
                    <tr>
                      <td colSpan="11" style={{ textAlign: "center", color: "#16855b", padding: "20px", fontWeight: "bold" }}>
                        ✅ No pending bills found for this customer.
                      </td>
                    </tr>
                  );
                }

                return pendingItems.map((item) => {
                  const selected = (accountForm.billIds || []).includes(String(item.id));

                  return (
                    <tr key={item.id}>
                      <td>
                        <input
                          type="checkbox"
                          checked={selected}
                          onChange={(e) => {
                            const checked = e.target.checked;
                            setAccountForm((prev) => {
                              const oldIds = prev.billIds || [];
                              const oldAllocations = prev.billAllocations || {};
                              const oldTds = prev.billTds || {};
                              const oldDeductions = prev.billDeductions || {};

                             if (checked) {
  const newBillIds = [...oldIds, String(item.id)];
  const selectedBillNos = newBillIds.map(id => {
    const b = bills.find(x => String(x.id) === String(id));
    return b?.billNo || "";
  }).filter(Boolean);

  return {
    ...prev,
    billIds: newBillIds,
    billNo: selectedBillNos.join(", "),   // 🔥 YE LINE
    billAllocations: { ...oldAllocations, [item.id]: oldAllocations[item.id] || "" },
    billTds: { ...oldTds, [item.id]: oldTds[item.id] || "" },
    billDeductions: { ...oldDeductions, [item.id]: oldDeductions[item.id] || "" },
  };
} else {
  const newIds = oldIds.filter((id) => id !== String(item.id));
  const selectedBillNos = newIds.map(id => {
    const b = bills.find(x => String(x.id) === String(id));
    return b?.billNo || "";
  }).filter(Boolean);

  const newAllocations = { ...oldAllocations };
  const newTds = { ...oldTds };
  const newDeductions = { ...oldDeductions };
  delete newAllocations[item.id];
  delete newTds[item.id];
  delete newDeductions[item.id];

  return {
    ...prev,
    billIds: newIds,
    billNo: selectedBillNos.join(", "),   // 🔥 YE LINE
    billAllocations: newAllocations,
    billTds: newTds,
    billDeductions: newDeductions,
  };
}
                            });
                          }}
                        />
                      </td>
                      
                      {/* 🔥 BILL NO. COLUMN */}
                      <td style={{ whiteSpace: 'nowrap' }}>
                        <strong>{item.billNo || "-"}</strong>
                      </td>

                      {/* 🔥 BILTY NO. COLUMN */}
                      <td style={{ whiteSpace: 'nowrap' }}>
                        <strong>{item.biltyNo || item.bilty || "-"}</strong>
                      </td>

                      <td style={{ whiteSpace: 'nowrap' }}>{formatDate(item.date)}</td>
                      
                      <td style={{ maxWidth: '180px', fontSize: '13px' }}>
                        {item.partyName || "-"}
                      </td>
                      
                      <td>₹{money(item.billAmount)}</td>
                      <td>₹{money(item.alreadyAdjusted)}</td>
                      <td><strong style={{ color: "#c62828" }}>₹{money(item.pending)}</strong></td>
                      
                      <td>
                        <input
                          type="number"
                          min="0"
                          value={accountForm.billAllocations?.[item.id] || ""}
                          onChange={(e) => {
                            const value = e.target.value;
                            setAccountForm((prev) => ({
                              ...prev,
                              billAllocations: { ...(prev.billAllocations || {}), [item.id]: value },
                            }));
                          }}
                          placeholder="0"
                          style={{ width: "80px", padding: "6px", border: "1px solid #ccc", borderRadius: "4px" }}
                          disabled={!selected}
                        />
                      </td>
                      <td>
                        <input
                          type="number"
                          min="0"
                          value={accountForm.billTds?.[item.id] || ""}
                          onChange={(e) => {
                            const value = e.target.value;
                            setAccountForm((prev) => ({
                              ...prev,
                              billTds: { ...(prev.billTds || {}), [item.id]: value },
                            }));
                          }}
                          placeholder="0"
                          style={{ width: "70px", padding: "6px", border: "1px solid #ccc", borderRadius: "4px" }}
                          disabled={!selected}
                        />
                      </td>
                      <td>
                        <input
                          type="number"
                          min="0"
                          value={accountForm.billDeductions?.[item.id] || ""}
                          onChange={(e) => {
                            const value = e.target.value;
                            setAccountForm((prev) => ({
                              ...prev,
                              billDeductions: { ...(prev.billDeductions || {}), [item.id]: value },
                            }));
                          }}
                          placeholder="0"
                          style={{ width: "80px", padding: "6px", border: "1px solid #ccc", borderRadius: "4px" }}
                          disabled={!selected}
                        />
                      </td>
                    </tr>
                  );
                });
              })()}
            </tbody>
          </table>
        </div>
      </div>
    )}

    {(accountForm.billIds || []).length > 0 && (
      <div className="tableWrapper">
        <table>
          <thead>
            <tr>
              <th>Bill No.</th>
              <th>Bill Amount</th>
              <th>Adjust Amount</th>
              <th>TDS</th>
              <th>Deduction</th>
              <th>Net Received</th>
              <th>Pending</th>
              <th>Remove</th>
            </tr>
          </thead>
          <tbody>
            {(accountForm.billIds || []).map((billId) => {
              const bill = bills.find((item) => String(item.id) === String(billId));
              
              if (!bill) return null;

              const billAmount = Number(bill.subtotal || bill.total || 0);
              const adjust = Number(accountForm.billAllocations?.[billId] || 0);
              const tds = Number(accountForm.billTds?.[billId] || 0);
              const deduction = Number(accountForm.billDeductions?.[billId] || 0);
              const netReceived = adjust;
              const settlement = adjust + tds + deduction;
              const pending = Math.max(0, billAmount - settlement);

              return (
                <tr key={billId}>
                  <td><strong>{bill.billNo || "-"}</strong></td>
                  <td>₹{money(billAmount)}</td>
                  <td>
                    <input
                      type="number"
                      min="0"
                      value={accountForm.billAllocations?.[billId] || ""}
                      onChange={(e) => {
                        const value = e.target.value;
                        setAccountForm((prev) => ({
                          ...prev,
                          billAllocations: { ...(prev.billAllocations || {}), [billId]: value },
                        }));
                      }}
                      placeholder="Adjust"
                      style={{ width: "80px", padding: "6px", border: "1px solid #ccc", borderRadius: "4px" }}
                    />
                  </td>
                  <td>
                    <input
                      type="number"
                      min="0"
                      value={accountForm.billTds?.[billId] || ""}
                      onChange={(e) => {
                        const value = e.target.value;
                        setAccountForm((prev) => ({
                          ...prev,
                          billTds: { ...(prev.billTds || {}), [billId]: value },
                        }));
                      }}
                      placeholder="TDS"
                      style={{ width: "70px", padding: "6px", border: "1px solid #ccc", borderRadius: "4px" }}
                    />
                  </td>
                  <td>
                    <input
                      type="number"
                      min="0"
                      value={accountForm.billDeductions?.[billId] || ""}
                      onChange={(e) => {
                        const value = e.target.value;
                        setAccountForm((prev) => ({
                          ...prev,
                          billDeductions: { ...(prev.billDeductions || {}), [billId]: value },
                        }));
                      }}
                      placeholder="Deduction"
                      style={{ width: "80px", padding: "6px", border: "1px solid #ccc", borderRadius: "4px" }}
                    />
                  </td>
                  <td><strong>₹{money(netReceived)}</strong></td>
                  <td><strong>₹{money(pending)}</strong></td>
                  <td>
                    <button
                      type="button"
                      className="deleteBtn"
                      onClick={() => {
                        setAccountForm((prev) => {
                          const newIds = (prev.billIds || []).filter((id) => String(id) !== String(billId));
                          const allocations = { ...(prev.billAllocations || {}) };
                          const tds = { ...(prev.billTds || {}) };
                          const deductions = { ...(prev.billDeductions || {}) };
                          delete allocations[billId];
                          delete tds[billId];
                          delete deductions[billId];
                          return {
                            ...prev,
                            billIds: newIds,
                            billAllocations: allocations,
                            billTds: tds,
                            billDeductions: deductions,
                          };
                        });
                      }}
                    >
                      REMOVE
                    </button>
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
    )}
  </div>
)}
  <div className="field">
    <label>TDS Type</label>

    <select
      name="tdsType"
      value={accountForm.tdsType || "NO TDS"}
      onChange={updateAccount}
    >
      <option value="NO TDS">
        NO TDS
      </option>

      <option value="TDS">
        TDS
      </option>
    </select>
  </div>

  <div className="field">
    <label>TDS Name</label>

    <select
      name="tdsName"
      value={accountForm.tdsName || ""}
      onChange={updateAccount}
    >
      <option value="">
        Select TDS Name
      </option>

      {[...new Set(
        customers
          .map((item) => item.name)
          .filter(Boolean)
      )].map((name) => (
        <option key={name} value={name}>
          {name}
        </option>
      ))}
    </select>
  </div>

  <div className="field">
    <label>TAN Number</label>

    <input
      type="text"
      name="tanNumber"
      value={accountForm.tanNumber || ""}
      onChange={updateAccount}
      placeholder="TAN Number"
    />
  </div>

  <div className="field">
    <label>TDS Amount</label>

    <input
      type="number"
      name="tdsAmount"
      value={accountForm.tdsAmount || ""}
      onChange={updateAccount}
      placeholder="TDS Amount"
    />
  </div>


            <div className="field">
              <label>Amount *</label>

              <input
                type="number"
                name="amount"
                value={accountForm.amount}
                onChange={updateAccount}
                placeholder="50000"
              />
            </div>


            <div className="field">
              <label>Payment Mode</label>

              <select
                name="paymentMode"
                value={accountForm.paymentMode}
                onChange={updateAccount}
              >
                <option value="BANK">
                  BANK
                </option>

                <option value="CASH">
                  CASH
                </option>

                <option value="UPI">
                  UPI
                </option>

                <option value="CHEQUE">
                  CHEQUE
                </option>
              </select>
            </div>


            <div className="field">
              <label>Reference / Cheque No.</label>

              <input
                type="text"
                name="referenceNo"
                value={accountForm.referenceNo}
                onChange={updateAccount}
                placeholder="UTR / Cheque Number"
              />
            </div>


            <div className="field">
              <label>Expense Category</label>

              <select
                name="category"
                value={accountForm.category}
                onChange={updateAccount}
              >
                <option value="OTHER">
                  OTHER
                </option>

                <option value="DIESEL">
                  DIESEL
                </option>

                <option value="TOLL">
                  TOLL
                </option>

                <option value="REPAIR">
                  REPAIR
                </option>

                <option value="LOADING">
                  LOADING / UNLOADING
                </option>

                <option value="DRIVER">
                  DRIVER EXPENSE
                </option>

                <option value="OFFICE">
                  OFFICE EXPENSE
                </option>
              </select>
            </div>


            <div className="field full">
              <label>Remarks</label>

              <textarea
                name="remarks"
                value={accountForm.remarks}
                onChange={updateAccount}
                placeholder="Payment / receipt / expense details..."
              />
            </div>

          </div>


          <div className="formButtons">

            {editingAccount && (
              <button
                className="grayBtn"
                onClick={() => {
                  setEditingAccount(null);
                  setAccountForm(
                    createEmptyAccount()
                  );
                }}
              >
                CANCEL
              </button>
            )}


            <button
              className="greenBtn"
              onClick={saveAccount}
            >
              {editingAccount
                ? "UPDATE ENTRY"
                : "SAVE ENTRY"}
            </button>

          </div>

        </div>

  {/* =====================================================
      PARTY WISE LEDGER
  ===================================================== */}

  <div className="card">

    <div className="listHeader">

      <div>
        <h2>Party Wise Ledger</h2>
        <p>Receipt / Payment / Expense ka party-wise balance</p>
      </div>

      <select
        className="search"
        value={ledgerParty}
        onChange={(e) => setLedgerParty(e.target.value)}
      >
        <option value="">Select Party</option>

        {[...new Set(
  accounts
    .map((item) => item.party_name || item.partyName)
    .filter(Boolean)
)].map((party) => (
          <option key={party} value={party}>
            {party}
          </option>
        ))}
      </select>

    </div>

  {/* =====================================================
      CUSTOMER WISE LEDGER REPORT
  ===================================================== */}

<div className="card">

    <div className="listHeader">

      <div>
        <h2>Customer Wise Ledger Report</h2>

        <p>
          Customer ka Bill, Receipt, TDS, Deduction aur Pending
        </p>
      </div>

      <div style={{ display: 'flex', gap: '10px', alignItems: 'center' }}>
        <select
          className="search"
          value={customerLedgerParty}
          onChange={(e) =>
            setCustomerLedgerParty(e.target.value)
          }
          style={{ minWidth: '200px' }}
        >
          <option value="">
            Select Customer
          </option>

          {[...new Set(
            customers
              .map((item) => item.name)
              .filter(Boolean)
          )].map((name) => (
            <option
              key={name}
              value={name}
            >
              {name}
            </option>
          ))}

        </select>

        {/* 🔥 PRINT BUTTON */}
        {customerLedgerParty && (
          <button
            className="greenBtn"
            onClick={() => {
  // 🔥 billRows yahan khud calculate karo (safe)
  const partyUpper = String(customerLedgerParty || "").trim().toUpperCase();
  const customerBills = bills.filter(
    (bill) => String(bill.partyName || "").trim().toUpperCase() === partyUpper
  );

  const billRows = customerBills.map((bill) => {
    try {
      const billId = String(bill.id || "");
      const billAmount = Number(bill?.subtotal || bill?.freight || 0);
      const billNumber = bill?.bilty || bill?.billNo || "-";
      const biltyNo = bill?.biltyNo || bill?.bilty || "-";
      const billDate = bill?.date || new Date().toISOString().slice(0, 10);

      const received = accounts.reduce(
        (sum, account) => sum + Number(account?.billAllocations?.[billId] || 0), 0
      );
      const tds = accounts.reduce(
        (sum, account) => sum + Number(account?.billTds?.[billId] || 0), 0
      );
      const deduction = accounts.reduce(
        (sum, account) => sum + Number(account?.billDeductions?.[billId] || 0), 0
      );
      const pending = Math.max(0, billAmount - received - tds - deduction);

      return {
        bill, billNumber, biltyNo, billDate,
        billAmount, received, tds, deduction, pending
      };
    } catch (e) {
      return null;
    }
  }).filter(Boolean);

  // Get current customer data
  const selectedCustomer = customers.find(
    (item) =>
      String(item.name || "").trim().toUpperCase() ===
      String(customerLedgerParty || "").trim().toUpperCase()
  );

  const customerName = selectedCustomer?.name || customerLedgerParty;
  const customerAddress = selectedCustomer?.address || "";
  const customerGST = selectedCustomer?.gst || selectedCustomer?.gstin || "";

  const totalBills = billRows.reduce((sum, item) => sum + item.billAmount, 0);
  const totalReceived = billRows.reduce((sum, item) => sum + item.received, 0);
  const totalTDS = billRows.reduce((sum, item) => sum + item.tds, 0);
  const totalDeduction = billRows.reduce((sum, item) => sum + item.deduction, 0);
  const totalPending = billRows.reduce((sum, item) => sum + item.pending, 0);

  const printWindow = window.open('', '_blank', 'width=1000,height=700');
  if (!printWindow) {
    alert("Popup blocked! Please allow popups.");
    return;
  }

  let tableRows = '';
  billRows.forEach((item) => {
    tableRows += `
      <tr>
        <td>${formatDate(item.billDate)}</td>
        <td>${item.billNumber || "-"}</td>
        <td>${item.biltyNo || "-"}</td>
        <td class="right">₹${money(item.billAmount)}</td>
        <td class="right">₹${money(item.received)}</td>
        <td class="right">₹${money(item.tds)}</td>
        <td class="right">₹${money(item.deduction)}</td>
        <td class="right">₹${money(item.pending)}</td>
      </tr>
    `;
  });

  printWindow.document.write(`
    <html>
      <head>
        <title>Customer Ledger - ${customerName}</title>
        <style>
          body { font-family: Arial, sans-serif; margin: 30px; }
          .company { text-align: center; font-size: 20px; font-weight: bold; margin-bottom: 5px; }
          .subtitle { text-align: center; color: #666; margin-bottom: 20px; font-size: 14px; }
          .customer-name { text-align: center; font-size: 18px; font-weight: bold; margin: 20px 0 10px; }
          .summary { display: grid; grid-template-columns: repeat(4, 1fr); gap: 10px; margin: 20px 0; }
          .summary-item { border: 1px solid #000; padding: 12px; text-align: center; border-radius: 4px; }
          .summary-item span { font-size: 12px; color: #666; }
          .summary-item strong { display: block; font-size: 20px; margin-top: 5px; }
          table { width: 100%; border-collapse: collapse; margin-top: 20px; }
          th, td { border: 1px solid #000; padding: 8px 10px; text-align: left; font-size: 13px; }
          th { background: #f0f0f0; font-weight: bold; }
          .right { text-align: right; }
          .address { margin: 10px 0; padding: 10px; background: #f9f9f9; border: 1px solid #ddd; border-radius: 4px; }
          tfoot tr { background: #f0f0f0; font-weight: bold; }
          .footer { text-align: center; margin-top: 30px; color: #666; font-size: 12px; border-top: 1px solid #ddd; padding-top: 15px; }
        </style>
      </head>
      <body>
        <div class="company">${COMPANY.name}</div>
        <div class="subtitle">Customer Wise Ledger Report</div>
        <div class="customer-name">${customerName}</div>
        <div class="address">
          <strong>Address:</strong> ${customerAddress || "-"}<br/>
          <strong>GSTIN:</strong> ${customerGST || "-"}
        </div>
        <div class="summary">
          <div class="summary-item"><span>Total Bill</span><strong>₹${money(totalBills)}</strong></div>
          <div class="summary-item"><span>Total Received</span><strong>₹${money(totalReceived)}</strong></div>
          <div class="summary-item"><span>Total TDS</span><strong>₹${money(totalTDS)}</strong></div>
          <div class="summary-item" style="border-color: #c62828;"><span>Total Pending</span><strong style="color: #c62828;">₹${money(totalPending)}</strong></div>
        </div>
        <table>
          <thead>
            <tr>
              <th>Date</th><th>Bill No.</th><th>Bilty No.</th>
              <th class="right">Bill Amount</th><th class="right">Received</th>
              <th class="right">TDS</th><th class="right">Deduction</th><th class="right">Pending</th>
            </tr>
          </thead>
          <tbody>
            ${tableRows || `<tr><td colspan="8" style="text-align:center;">No bills found.</td></tr>`}
          </tbody>
          <tfoot>
            <tr>
              <td colspan="3">TOTAL (${billRows.length} Bills)</td>
              <td class="right">₹${money(totalBills)}</td>
              <td class="right">₹${money(totalReceived)}</td>
              <td class="right">₹${money(totalTDS)}</td>
              <td class="right">₹${money(totalDeduction)}</td>
              <td class="right">₹${money(totalPending)}</td>
            </tr>
          </tfoot>
        </table>
        <div class="footer">This is a computer generated report.</div>
      </body>
    </html>
  `);
  printWindow.document.close();
  printWindow.focus();
  printWindow.print();
}}
            style={{ padding: '10px 20px', whiteSpace: 'nowrap' }}
          >
            🖨️ PRINT LEDGER
          </button>
        )}
      </div>

    </div>
    
    
    {customerLedgerParty && (() => {

      /* =================================================
        CUSTOMER DETAILS
      ================================================= */

      const selectedCustomer = customers.find(
        (item) =>
          String(item.name || "")
            .trim()
            .toUpperCase() ===
          String(customerLedgerParty || "")
            .trim()
            .toUpperCase()
      );

      const customerName =
        selectedCustomer?.name ||
        customerLedgerParty;

      const customerAddress =
        selectedCustomer?.address ||
        "";

      const customerGST =
        selectedCustomer?.gst ||
        selectedCustomer?.gstin ||
        "";


/* =================================================
        CUSTOMER BILLS (SIRF GENERATED BILLS)
      ================================================= */

      // 🔥 SIRF GENERATED BILLS (MANUAL + AUTO GENERATED) — Bilty se nahi
      const manualBills = bills.filter(
        (bill) => {
          const party =
            String(customerName || "")
              .trim()
              .toUpperCase();

          const billParty =
            String(bill.partyName || "")
              .trim()
              .toUpperCase();

          return billParty === party;
        }
      );

      // 🔥 SIRF MANUAL BILLS (KOI BILTY SE NAHI)
      const customerBills = manualBills;

      console.log("🔍 customerBills:", customerBills);
      console.log("🔍 customerBills length:", customerBills.length);


      /* =================================================
        BILL WISE CALCULATION
      ================================================= */

      const billRows = customerBills.map(
  (bill) => {
    try {
      const billId = String(bill.id || "");
      
      // 🔥 SAFE ACCESS — Agar field exist nahi karti toh default value
      const billAmount = Number(bill?.subtotal || bill?.freight || 0);
      const billNumber = bill?.bilty || bill?.billNo || "-";
      const biltyNo = bill?.biltyNo || bill?.bilty || "-";
      const billDate = bill?.date || new Date().toISOString().slice(0, 10);

      const received = accounts.reduce(
        (sum, account) => {
          return sum + Number(account?.billAllocations?.[billId] || 0);
        },
        0
      );

      const tds = accounts.reduce(
        (sum, account) => {
          return sum + Number(account?.billTds?.[billId] || 0);
        },
        0
      );

      const deduction = accounts.reduce(
        (sum, account) => {
          return sum + Number(account?.billDeductions?.[billId] || 0);
        },
        0
      );

      const pending = Math.max(0, billAmount - received - tds - deduction);

      return {
        bill: bill,
        billNumber: billNumber,
        biltyNo: biltyNo,
        billDate: billDate,
        billAmount: billAmount,
        received: received,
        tds: tds,
        deduction: deduction,
        pending: pending
      };
    } catch (e) {
      console.error("Error processing bill:", bill, e);
      return null; // 🔥 Error wali bill ko skip karo
    }
  }
).filter(item => item !== null); 

      /* =================================================
        CUSTOMER TOTALS
      ================================================= */

      const totalBills =
        billRows.reduce(
          (sum, item) =>
            sum + item.billAmount,
          0
        );


      const totalReceived =
        billRows.reduce(
          (sum, item) =>
            sum + item.received,
          0
        );


      const totalTDS =
        billRows.reduce(
          (sum, item) =>
            sum + item.tds,
          0
        );


      const totalDeduction =
        billRows.reduce(
          (sum, item) =>
            sum + item.deduction,
          0
        );


      const totalPending =
        billRows.reduce(
          (sum, item) =>
            sum + item.pending,
          0
        );
    
              const printCustomerLedger = () => {
        const selectedCustomer = customers.find(
          (item) =>
            String(item.name || "").trim().toUpperCase() ===
            String(customerLedgerParty || "").trim().toUpperCase()
        );

        const customerName = selectedCustomer?.name || customerLedgerParty;
        const customerAddress = selectedCustomer?.address || "";
        const customerGST = selectedCustomer?.gst || selectedCustomer?.gstin || "";

        const printWindow = window.open('', '_blank', 'width=1000,height=700');
        if (!printWindow) {
          alert("Popup blocked! Please allow popups.");
          return;
        }

        let tableRows = '';
        billRows.forEach((item) => {
          tableRows += `
            <tr>
              <td>${formatDate(item.billDate)}</td>
              <td>${item.billNumber || "-"}</td>
              <td>${item.biltyNo || "-"}</td>
              <td class="right">₹${money(item.billAmount)}</td>
              <td class="right">₹${money(item.received)}</td>
              <td class="right">₹${money(item.tds)}</td>
              <td class="right">₹${money(item.deduction)}</td>
              <td class="right">₹${money(item.pending)}</td>
            </tr>
          `;
        });

        printWindow.document.write(`
          <html>
            <head>
              <title>Customer Ledger - ${customerName}</title>
              <style>
                body { font-family: Arial, sans-serif; margin: 30px; }
                .company { text-align: center; font-size: 20px; font-weight: bold; margin-bottom: 5px; }
                .subtitle { text-align: center; color: #666; margin-bottom: 20px; font-size: 14px; }
                .customer-name { text-align: center; font-size: 18px; font-weight: bold; margin: 20px 0 10px; }
                .summary { display: grid; grid-template-columns: repeat(4, 1fr); gap: 10px; margin: 20px 0; }
                .summary-item { border: 1px solid #000; padding: 12px; text-align: center; border-radius: 4px; }
                .summary-item span { font-size: 12px; color: #666; }
                .summary-item strong { display: block; font-size: 20px; margin-top: 5px; }
                table { width: 100%; border-collapse: collapse; margin-top: 20px; }
                th, td { border: 1px solid #000; padding: 8px 10px; text-align: left; font-size: 13px; }
                th { background: #f0f0f0; font-weight: bold; }
                .right { text-align: right; }
                .address { margin: 10px 0; padding: 10px; background: #f9f9f9; border: 1px solid #ddd; border-radius: 4px; }
                tfoot tr { background: #f0f0f0; font-weight: bold; }
                .footer { text-align: center; margin-top: 30px; color: #666; font-size: 12px; border-top: 1px solid #ddd; padding-top: 15px; }
              </style>
            </head>
            <body>
              <div class="company">${COMPANY.name}</div>
              <div class="subtitle">Customer Wise Ledger Report</div>
              <div class="customer-name">${customerName}</div>
              <div class="address">
                <strong>Address:</strong> ${customerAddress || "-"}<br/>
                <strong>GSTIN:</strong> ${customerGST || "-"}
              </div>
              <div class="summary">
                <div class="summary-item"><span>Total Bill</span><strong>₹${money(totalBills)}</strong></div>
                <div class="summary-item"><span>Total Received</span><strong>₹${money(totalReceived)}</strong></div>
                <div class="summary-item"><span>Total TDS</span><strong>₹${money(totalTDS)}</strong></div>
                <div class="summary-item" style="border-color: #c62828;"><span>Total Pending</span><strong style="color: #c62828;">₹${money(totalPending)}</strong></div>
              </div>
              <table>
                <thead>
                  <tr>
                    <th>Date</th><th>Bill No.</th><th>Bilty No.</th>
                    <th class="right">Bill Amount</th><th class="right">Received</th>
                    <th class="right">TDS</th><th class="right">Deduction</th><th class="right">Pending</th>
                  </tr>
                </thead>
                <tbody>
                  ${tableRows || `<tr><td colspan="8" style="text-align:center;">No bills found.</td></tr>`}
                </tbody>
                <tfoot>
                  <tr>
                    <td colspan="3">TOTAL (${billRows.length} Bills)</td>
                    <td class="right">₹${money(totalBills)}</td>
                    <td class="right">₹${money(totalReceived)}</td>
                    <td class="right">₹${money(totalTDS)}</td>
                    <td class="right">₹${money(totalDeduction)}</td>
                    <td class="right">₹${money(totalPending)}</td>
                  </tr>
                </tfoot>
              </table>
              <div class="footer">This is a computer generated report.</div>
            </body>
          </html>
        `);
        printWindow.document.close();
        printWindow.focus();
        printWindow.print();
      };

      /* =================================================
        CUSTOMER MONEY RECEIPTS
      ================================================= */

      const customerReceipts =
  accounts
    .filter(
      (item) =>
        item.type === "RECEIPT" &&
        String(item.party_name || item.partyName || "")
          .trim()
          .toUpperCase() ===
        String(customerName || "")
          .trim()
          .toUpperCase()
    )
          .sort(
            (a, b) =>
              new Date(a.date) -
              new Date(b.date)
          );


      return (
        <>
          <div style={{ display: 'flex', justifyContent: 'flex-end', marginBottom: '15px' }}>
            <button
              className="greenBtn"
              onClick={printCustomerLedger}
              style={{ padding: '10px 20px', whiteSpace: 'nowrap' }}
            >
              🖨️ PRINT LEDGER
            </button>
          </div>
          {/* =================================================
            CUSTOMER SUMMARY
          ================================================= */}

          <div className="marginBox">

            <div>
              <span>CUSTOMER NAME</span>

              <strong>
                {customerName}
              </strong>
            </div>


            <div>
              <span>GSTIN</span>

              <strong>
                {customerGST || "-"}
              </strong>
            </div>


            <div>
              <span>TOTAL BILL</span>

              <strong>
                ₹{money(totalBills)}
              </strong>
            </div>


            <div>
              <span>TOTAL RECEIVED</span>

              <strong>
                ₹{money(totalReceived)}
              </strong>
            </div>


            <div>
              <span>TOTAL TDS</span>

              <strong>
                ₹{money(totalTDS)}
              </strong>
            </div>


            <div>
              <span>TOTAL DEDUCTION</span>

              <strong>
                ₹{money(totalDeduction)}
              </strong>
            </div>


            <div>
              <span>TOTAL PENDING</span>

              <strong>
                ₹{money(totalPending)}
              </strong>
            </div>

          </div>


          {/* =================================================
            CUSTOMER ADDRESS
          ================================================= */}

          <div
            className="remarks"
            style={{
              marginTop: "15px"
            }}
          >

            <strong>
              CUSTOMER ADDRESS
            </strong>

            <p>
              {customerAddress || "-"}
            </p>

          </div>


          {/* =================================================
            BILL / BILTY WISE DETAILS
          ================================================= */}

          <div className="sectionTitle">

            BILL / BILTY WISE OUTSTANDING

          </div>


          <div className="tableWrapper">

            <table>

              <thead>

                <tr>

                  <th>
                    Date
                  </th>

                 <th>Bill No.</th>

        <th>Bilty No.</th>    {/* 🔥 NAYA COLUMN */}


                  <th>
                    Bill Amount
                  </th>

                  <th>
                    Received
                  </th>

                  <th>
                    TDS
                  </th>

                  <th>
                    Deduction
                  </th>

                  <th>
                    Pending
                  </th>

                </tr>

              </thead>


              <tbody>

                {billRows.map(
                  (item) => (

                    <tr
                      key={item.bill.id}
                    >

                      <td>
  {formatDate(item.billDate)}
</td>


                      <td>
  <strong>
    {item.billNumber || "-"}
  </strong>
</td>


                      <td>
                        ₹
                        {money(
                          item.billAmount
                        )}
                      </td>


                      <td>
                        ₹
                        {money(
                          item.received
                        )}
                      </td>


                      <td>
                        ₹
                        {money(
                          item.tds
                        )}
                      </td>


                      <td>
                        ₹
                        {money(
                          item.deduction
                        )}
                      </td>


                      <td>

                        <strong>
                          ₹
                          {money(
                            item.pending
                          )}
                        </strong>

                      </td>

                    </tr>

                  )
                )}


                {billRows.length === 0 && (

                  <tr>

                    <td
                      colSpan="7"
                      style={{
                        textAlign: "center"
                      }}
                    >
                      Is customer ki koi
                      bilty nahi mili.
                    </td>

                  </tr>

                )}

              </tbody>


              {billRows.length > 0 && (

                <tfoot>

                  <tr>

                    <th>
                      TOTAL
                    </th>

                    <th>
                      {billRows.length} Bills
                    </th>

                    <th>
                      ₹{money(totalBills)}
                    </th>

                    <th>
                      ₹{money(totalReceived)}
                    </th>

                    <th>
                      ₹{money(totalTDS)}
                    </th>

                    <th>
                      ₹{money(totalDeduction)}
                    </th>

                    <th>
                      ₹{money(totalPending)}
                    </th>

                  </tr>

                </tfoot>

              )}

            </table>

          </div>


          {/* =================================================
            MONEY RECEIPT WISE DETAILS
          ================================================= */}

          <div className="sectionTitle">

            CUSTOMER MONEY RECEIPT LEDGER

          </div>


          <div className="tableWrapper">

            <table>

              <thead>

                <tr>

                <th>
                  Date
                </th>

                <th>
                  Money Receipt No.
                </th>

                <th>
                  Payment Mode
                </th>

                <th>
                  Reference / Cheque No.
                </th>

                <th>
                  Amount
                </th>

              </tr>

            </thead>


            <tbody>

              {customerReceipts.map(
                (item) => (

                  <tr
                    key={item.id}
                  >

                    <td>
                      {formatDate(
                        item.date
                      )}
                    </td>


                    <td>

                      <strong>
                        {item.moneyReceiptNo ||
                          "-"}
                      </strong>

                    </td>


                    <td>
                      {item.paymentMode ||
                        "-"}
                    </td>


                    <td>
                      {item.referenceNo ||
                        "-"}
                    </td>


                    <td>

                      <strong>
                        ₹
                        {money(
                          item.amount
                        )}
                      </strong>

                    </td>

                  </tr>

                )
              )}


              {customerReceipts.length ===
                0 && (

                <tr>

                  <td
                    colSpan="5"
                    style={{
                      textAlign: "center"
                    }}
                  >
                    Is customer ki koi
                    money receipt nahi hai.
                  </td>

                </tr>

              )}

            </tbody>


            {customerReceipts.length > 0 && (

              <tfoot>

                <tr>

                  <th
                    colSpan="4"
                  >
                    TOTAL RECEIPT
                  </th>

                  <th>

                    ₹
                    {money(
                      customerReceipts.reduce(
                        (sum, item) =>
                          sum +
                          Number(
                            item.amount || 0
                          ),
                        0
                      )
                    )}

                  </th>

                </tr>

              </tfoot>

            )}

          </table>

        </div>

      </>

    );

  })()}

</div> 
</div>


  {ledgerParty && (() => {

    const partyEntries = accounts
  .filter(
    (item) =>
      String(item.party_name || item.partyName || "")
        .trim()
        .toUpperCase() ===
      ledgerParty.trim().toUpperCase()
  )
  .sort(
    (a, b) =>
      new Date(a.date) -
      new Date(b.date)
  );


    let balance = 0;

    return (
      <>

        {/* PARTY SUMMARY */}

        <div className="marginBox">

          <div>
            <span>PARTY</span>

            <strong>
              {ledgerParty}
            </strong>
          </div>


          <div>
            <span>TOTAL RECEIPT</span>

            <strong>
              ₹
              {money(
                partyEntries
                  .filter(
                    (item) =>
                      item.type === "RECEIPT"
                  )
                  .reduce(
                    (sum, item) =>
                      sum +
                      Number(
                        item.amount || 0
                      ),
                    0
                  )
              )}
            </strong>
          </div>


          <div>
            <span>TOTAL PAYMENT</span>

            <strong>
              ₹
              {money(
                partyEntries
                  .filter(
                    (item) =>
                      item.type === "PAYMENT"
                  )
                  .reduce(
                    (sum, item) =>
                      sum +
                      Number(
                        item.amount || 0
                      ),
                    0
                  )
              )}
            </strong>
          </div>


          <div>
            <span>NET BALANCE</span>

            <strong>
              ₹
              {money(
                partyEntries.reduce(
                  (sum, item) => {

                    const amount =
                      Number(
                        item.amount || 0
                      );

                    if (
                      item.type ===
                      "RECEIPT"
                    ) {
                      return sum + amount;
                    }

                    return sum - amount;
                  },
                  0
                )
              )}
            </strong>
          </div>

        </div>


        {/* LEDGER TABLE */}

        <div className="tableWrapper">

          <table>

            <thead>

              <tr>
                <th>Date</th>
                <th>Type</th>
                <th>Particular</th>
                <th>Debit</th>
                <th>Credit</th>
                <th>Balance</th>
              </tr>

            </thead>


            <tbody>

              {partyEntries.map((item) => {

                const amount =
                  Number(
                    item.amount || 0
                  );

                if (
                  item.type ===
                  "RECEIPT"
                ) {
                  balance += amount;
                } else {
                  balance -= amount;
                }

                return (
                  <tr key={item.id}>

                    <td>
                      {formatDate(
                        item.date
                      )}
                    </td>


                    <td>
                      <span
                        className={
                          item.type ===
                          "RECEIPT"
                            ? "statusActive"
                            : "statusInactive"
                        }
                      >
                        {item.type}
                      </span>
                    </td>


                    <td>

                      <strong>
                        {item.category ||
                          item.remarks ||
                          "-"}
                      </strong>

                    </td>


                    <td>
                      {item.type !==
                        "RECEIPT"
                        ? `₹${money(amount)}`
                        : "-"}
                    </td>


                    <td>
                      {item.type ===
                        "RECEIPT"
                        ? `₹${money(amount)}`
                        : "-"}
                    </td>


                    <td>

                      <strong>
                        ₹
                        {money(balance)}
                      </strong>

                    </td>

                  </tr>
                );

              })}

            </tbody>

          </table>


          {partyEntries.length === 0 && (
            <div className="empty">
              Is party ki koi account entry nahi hai.
            </div>
          )}

        </div>

      </>
    );

  })()}
  

        {/* =====================================================
            ACCOUNT LIST
        ===================================================== */}

        <div className="card">

          <div className="listHeader">

            <div>
              <h2>
                Accounts / Ledger
              </h2>

              <p>
                Total Entries: {accounts.length}
              </p>
            </div>

            <input
              className="search"
              placeholder="Search Party / Type / Reference..."
              value={accountSearch}
              onChange={(e) =>
                setAccountSearch(e.target.value)
              }
            />

          </div>

          <div className="tableWrapper">

            <table>

              <thead>

                <tr>
                  <th>Date</th>
                  <th>Type</th>
                  <th>Party</th>
                  <th>Category</th>
                  <th>Mode</th>
                  <th>Reference</th>
                  <th>Money Receipt</th> 
                  <th>Bill No</th>           
                  <th>Amount</th>
                  <th>Action</th>
                </tr>

              </thead>

              <tbody>

                {filteredAccounts.map(
                  (item) => (
                    <tr key={item.id}>

                      <td>
                        {formatDate(item.date)}
                      </td>

                      <td>
                        <span
                          className={
                            item.type === "RECEIPT"
                              ? "statusActive"
                              : "statusInactive"
                          }
                        >
                          {item.type}
                        </span>
                      </td>

                      <td>
  <strong>
    {item.party_name || item.partyName || "-"}
  </strong>
</td>

<td>
  {item.category || "-"}
</td>

<td>
  {item.payment_mode || item.paymentMode || "-"}
</td>

<td>
  {item.reference_no || item.referenceNo || "-"}
</td>

<td>
  {item.type === "RECEIPT"
    ? (
        <strong>
          {item.money_receipt_no || item.moneyReceiptNo || "-"}
        </strong>
      )
    : "-"}
</td>

<td>{item.bill_no || item.billNo || "-"}</td>

                      <td>
                        ₹{money(item.amount)}
                      </td>

                      <td>

                        <button
                          className="editBtn"
                          onClick={() =>
                            editAccount(item)
                          }
                        >
                          EDIT
                        </button>

                        {item.type === "RECEIPT" && (
                          <button
  className="greenBtn"
  onClick={() => {
    const r = item;
    const partyName = r.party_name || r.partyName || "-";
    const receiptNo = r.money_receipt_no || r.moneyReceiptNo || "-";
    const mode = r.payment_mode || r.paymentMode || "-";
    const refNo = r.reference_no || r.referenceNo || "-";
    const billNo = r.bill_no || r.billNo || "-";
    const amount = Number(r.amount || 0).toLocaleString('en-IN');
    const dateStr = r.date ? r.date.split('-').reverse().join('/') : "-";
    const remarks = r.remarks || "-";

    // Customer ka address aur GSTIN nikaalo
    const cust = customers.find(c => c.name === partyName);
    const custAddress = cust?.address || "-";
    const custGst = cust?.gst || "-";

    // 🔥 BILL DETAILS PARSE KARO (JSON string ya object dono handle)
    let billIds = r.bill_ids || r.billIds || [];
    if (typeof billIds === "string") {
      try { billIds = JSON.parse(billIds); } catch { billIds = []; }
    }

    let billAllocations = r.bill_allocations || r.billAllocations || {};
    if (typeof billAllocations === "string") {
      try { billAllocations = JSON.parse(billAllocations); } catch { billAllocations = {}; }
    }

    let billTds = r.bill_tds || r.billTds || {};
    if (typeof billTds === "string") {
      try { billTds = JSON.parse(billTds); } catch { billTds = {}; }
    }

    let billDeductions = r.bill_deductions || r.billDeductions || {};
    if (typeof billDeductions === "string") {
      try { billDeductions = JSON.parse(billDeductions); } catch { billDeductions = {}; }
    }

    // 🔥 Bill rows banao
    let billRowsHtml = "";
    if (Array.isArray(billIds) && billIds.length > 0) {
      billIds.forEach((billId) => {
        const bill = bills.find(b => String(b.id) === String(billId));
        const bNo = bill?.billNo || billId;
        const bDate = bill?.date ? bill.date.split('-').reverse().join('/') : "-";
        const adj = Number(billAllocations[billId] || 0).toLocaleString('en-IN');
        const tdsVal = Number(billTds[billId] || 0).toLocaleString('en-IN');
        const dedVal = Number(billDeductions[billId] || 0).toLocaleString('en-IN');

        billRowsHtml += `
          <tr>
            <td>${bNo}</td>
            <td>${bDate}</td>
            <td style="text-align:right;">₹${adj}</td>
            <td style="text-align:right;">₹${tdsVal}</td>
            <td style="text-align:right;">₹${dedVal}</td>
          </tr>
        `;
      });
    }

    const firmName = currentFirm?.firm_name || COMPANY.name;
    const firmAddr = currentFirm?.address || COMPANY.address;
    const firmMobile = currentFirm?.mobile || COMPANY.mobile;
    const firmGst = currentFirm?.gst || COMPANY.gst;
    const firmState = currentFirm?.state || COMPANY.state;
    const firmEmail = currentFirm?.email || COMPANY.email;

    const printWin = window.open('', '_blank', 'width=1000,height=800');
    if (!printWin) { alert("Popup blocked!"); return; }

    printWin.document.write(`
      <html>
        <head>
          <title>Money Receipt - ${receiptNo}</title>
          <style>
            body { font-family: Arial, sans-serif; padding: 30px; color: #000; max-width: 800px; margin: 0 auto; }
            .header { text-align: center; margin-bottom: 20px; }
            .header h1 { margin: 0; font-size: 22px; text-transform: uppercase; color: #000; }
            .header p { margin: 3px 0; font-size: 12px; }
            .header hr { border: 1.5px solid #000; margin: 15px 0; }
            .title { text-align: center; font-size: 18px; font-weight: bold; letter-spacing: 2px; margin: 5px 0; }
            .subtitle { text-align: center; font-size: 11px; color: #555; margin-bottom: 20px; }
            table { width: 100%; border-collapse: collapse; margin-bottom: 15px; }
            .box-table td, .box-table th { border: 1px solid #000; padding: 8px; font-size: 13px; }
            .box-table th { background: #f0f0f0; text-align: center; }
            .label { font-weight: bold; }
            .amount-row { font-weight: bold; background: #f0f0f0; }
            .remarks-box { border: 1px solid #000; padding: 15px; text-align: center; margin-bottom: 40px; }
            .remarks-box .title { font-size: 12px; margin-bottom: 5px; }
            .signatures { display: flex; justify-content: space-between; margin-top: 50px; text-align: center; font-size: 12px; }
            .signatures div { width: 30%; }
            .sig-line { margin-top: 40px; }
            .footer { text-align: center; font-size: 10px; color: #666; margin-top: 30px; }
            .split { display: flex; border: 1px solid #000; margin-bottom: 15px; }
            .split > div { padding: 10px; width: 50%; }
            .split > div:first-child { border-right: 1px solid #000; }
            .split-head { background: #f0f0f0; font-weight: bold; font-size: 12px; padding: 6px 10px; border-bottom: 1px solid #000; }
          </style>
        </head>
        <body>

          <!-- HEADER -->
          <div class="header">
            <h1>${firmName}</h1>
            <p>${firmAddr}</p>
            <p>Mobile: ${firmMobile}</p>
            <p>GSTIN/UIN: ${firmGst} | State: ${firmState}</p>
            <p>E-Mail: ${firmEmail}</p>
            <hr/>
            <div class="title">MONEY RECEIPT</div>
            <div class="subtitle">PAYMENT RECEIPT / ACKNOWLEDGEMENT</div>
          </div>

          <!-- RECEIPT NO & DATE BOX -->
          <table class="box-table">
            <tr>
              <td style="width: 25%;" class="label">Money Receipt No.</td>
              <td style="width: 25%;"><strong>${receiptNo}</strong></td>
              <td style="width: 25%; text-align: right;" class="label">Receipt Date</td>
              <td style="width: 25%; text-align: right;">${dateStr}</td>
            </tr>
            <tr>
              <td class="label">Payment Mode</td>
              <td colspan="3">${mode}</td>
            </tr>
          </table>

          <!-- RECEIVED FROM & REFERENCE -->
          <div class="split">
            <div>
              <div class="split-head">RECEIVED FROM</div>
              <div>
                <strong>${partyName}</strong><br/>
                <span style="font-size: 12px;">Address: ${custAddress}</span><br/>
                <span style="font-size: 12px;">GSTIN: ${custGst}</span>
              </div>
            </div>
            <div>
              <div class="split-head">REFERENCE</div>
              <div>
                <strong>${refNo}</strong>
                ${billNo !== "-" ? `<br/><span style="font-size:12px;"><strong>Bill No:</strong> ${billNo}</span>` : ""}
              </div>
            </div>
          </div>

          <!-- PARTICULARS & AMOUNT -->
          <table class="box-table">
            <thead>
              <tr>
                <th style="text-align: left; width: 70%;">PARTICULAR</th>
                <th style="text-align: right; width: 30%;">AMOUNT</th>
              </tr>
            </thead>
            <tbody>
              <tr>
                <td>Payment / Receipt Amount</td>
                <td style="text-align: right; font-weight: bold;">₹${amount}</td>
              </tr>
              <tr class="amount-row">
                <td>TOTAL RECEIVED</td>
                <td style="text-align: right;">₹${amount}</td>
              </tr>
            </tbody>
          </table>

          <!-- 🔥 BILL WISE DETAILS TABLE (Naya) -->
          ${billRowsHtml ? `
          <table class="box-table">
            <thead>
              <tr>
                <th style="text-align:left;">Bill No.</th>
                <th style="text-align:left;">Bill Date</th>
                <th style="text-align:right;">Adjust Amt</th>
                <th style="text-align:right;">TDS</th>
                <th style="text-align:right;">Deduction</th>
              </tr>
            </thead>
            <tbody>
              ${billRowsHtml}
            </tbody>
          </table>
          ` : ""}

          <!-- REMARKS -->
          <div class="remarks-box">
            <div class="title">REMARKS</div>
            <div>${remarks}</div>
          </div>

          <!-- SIGNATURES -->
          <div class="signatures">
            <div>
              <div>RECEIVED BY</div>
              <div class="sig-line">Signature</div>
            </div>
            <div>
              <div>PARTY</div>
              <div class="sig-line">Signature</div>
            </div>
            <div>
              <div>FOR ${firmName}</div>
              <div class="sig-line">Authorized Signatory</div>
            </div>
          </div>

          <div class="footer">This is a computer generated Money Receipt.</div>

        </body>
      </html>
    `);
    printWin.document.close();
    printWin.focus();
    printWin.print();
  }}
>
  PRINT RECEIPT
</button>
                        )}

                       // Ab aisa karo:
{userRole === "ADMIN" && (
  <button className="deleteBtn" onClick={() => deleteAccount(item.id)}>DELETE</button>
)}
                      </td>

                    </tr>
                  )
                )}

              </tbody>

            </table>

            {filteredAccounts.length === 0 && (
              <div className="empty">
                No Account Entry found.
              </div>
            )}

          </div>

        </div>

        {/* 🔥 FIXED MONEY RECEIPT PRINT MODAL */}
        {printMoneyReceipt && (
          <div style={{
            position: 'fixed', top: 0, left: 0, right: 0, bottom: 0,
            background: 'rgba(0,0,0,0.7)', zIndex: 9999,
            display: 'flex', justifyContent: 'center', alignItems: 'center',
            padding: '20px'
          }}>
            <div style={{
              background: 'white', padding: '20px', borderRadius: '8px',
              maxWidth: '850px', width: '100%', maxHeight: '95vh', overflow: 'auto'
            }}>
              
              <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: '15px' }}>
                <h3 style={{ margin: 0 }}>Money Receipt Preview</h3>
                <button className="grayBtn" onClick={() => setPrintMoneyReceipt(null)}>✕ CLOSE</button>
              </div>

              <div id="money-receipt-print" style={{ padding: '30px', border: '2px solid #000', color: '#000', background: '#fff' }}>
                
                <div style={{ textAlign: 'center', marginBottom: '20px' }}>
                  <h1 style={{ margin: 0, fontSize: '22px', textTransform: 'uppercase' }}>
                    {currentFirm?.firm_name || COMPANY.name}
                  </h1>
                  <p style={{ margin: '5px 0', fontSize: '12px' }}>{currentFirm?.address || COMPANY.address}</p>
                  <p style={{ margin: '2px 0', fontSize: '12px' }}>Mobile: {currentFirm?.mobile || COMPANY.mobile}</p>
                  <p style={{ margin: '2px 0', fontSize: '12px' }}>GSTIN/UIN: {currentFirm?.gst || COMPANY.gst} | State: {currentFirm?.state || COMPANY.state}</p>
                  <p style={{ margin: '2px 0', fontSize: '12px' }}>E-Mail: {currentFirm?.email || COMPANY.email}</p>
                  <hr style={{ border: '1px solid #000', margin: '15px 0' }} />
                  <h2 style={{ margin: '5px 0', fontSize: '18px', letterSpacing: '2px' }}>MONEY RECEIPT</h2>
                  <p style={{ margin: 0, fontSize: '11px', color: '#555' }}>PAYMENT RECEIPT / ACKNOWLEDGEMENT</p>
                </div>

                <table style={{ width: '100%', borderCollapse: 'collapse', border: '1px solid #000', marginBottom: '15px' }}>
                  <tbody>
                    <tr>
                      <td style={{ padding: '8px', fontWeight: 'bold', width: '25%' }}>Money Receipt No.</td>
                      <td style={{ padding: '8px', width: '25%' }}>
                        <strong>{printMoneyReceipt.money_receipt_no || printMoneyReceipt.moneyReceiptNo || "-"}</strong>
                      </td>
                      <td style={{ padding: '8px', fontWeight: 'bold', width: '25%' }}>Receipt Date</td>
                      <td style={{ padding: '8px' }}>{formatDate(printMoneyReceipt.date)}</td>
                    </tr>
                    <tr>
                      <td style={{ padding: '8px', fontWeight: 'bold' }}>Payment Mode</td>
                      <td style={{ padding: '8px' }} colSpan={3}>
                        {printMoneyReceipt.payment_mode || printMoneyReceipt.paymentMode || "-"}
                      </td>
                    </tr>
                  </tbody>
                </table>

                <table style={{ width: '100%', borderCollapse: 'collapse', border: '1px solid #000', marginBottom: '15px' }}>
                  <thead>
                    <tr style={{ background: '#f0f0f0', borderBottom: '1px solid #000' }}>
                      <th style={{ padding: '8px', textAlign: 'left', width: '50%' }}>RECEIVED FROM</th>
                      <th style={{ padding: '8px', textAlign: 'left', width: '50%' }}>REFERENCE</th>
                    </tr>
                  </thead>
                  <tbody>
                    <tr>
                      <td style={{ padding: '10px', verticalAlign: 'top' }}>
                        <strong>{printMoneyReceipt.party_name || printMoneyReceipt.partyName || "-"}</strong>
                        {(() => {
                          const pName = printMoneyReceipt.party_name || printMoneyReceipt.partyName;
                          const cust = customers.find(c => c.name === pName);
                          return (
                            <div style={{ fontSize: '12px', marginTop: '5px' }}>
                              <div>Address: {cust?.address || "-"}</div>
                              <div>GSTIN: {cust?.gst || "-"}</div>
                            </div>
                          );
                        })()}
                      </td>
                      <td style={{ padding: '10px', verticalAlign: 'top' }}>
                        <strong>{printMoneyReceipt.reference_no || printMoneyReceipt.referenceNo || "-"}</strong>
                        {(printMoneyReceipt.bill_no || printMoneyReceipt.billNo) && (
                          <div style={{ fontSize: '12px', marginTop: '5px' }}>
                            Bill No: {printMoneyReceipt.bill_no || printMoneyReceipt.billNo}
                          </div>
                        )}
                      </td>
                    </tr>
                  </tbody>
                </table>

                <table style={{ width: '100%', borderCollapse: 'collapse', border: '1px solid #000', marginBottom: '15px' }}>
                  <thead>
                    <tr style={{ background: '#f0f0f0', borderBottom: '1px solid #000' }}>
                      <th style={{ padding: '8px', textAlign: 'left' }}>PARTICULAR</th>
                      <th style={{ padding: '8px', textAlign: 'right', width: '30%' }}>AMOUNT</th>
                    </tr>
                  </thead>
                  <tbody>
                    <tr>
                      <td style={{ padding: '10px' }}>Payment / Receipt Amount</td>
                      <td style={{ padding: '10px', textAlign: 'right', fontWeight: 'bold' }}>
                        ₹{money(printMoneyReceipt.amount)}
                      </td>
                    </tr>
                    <tr style={{ background: '#f0f0f0', borderTop: '1px solid #000', fontWeight: 'bold' }}>
                      <td style={{ padding: '8px' }}>TOTAL RECEIVED</td>
                      <td style={{ padding: '8px', textAlign: 'right' }}>₹{money(printMoneyReceipt.amount)}</td>
                    </tr>
                  </tbody>
                </table>

                <div style={{ border: '1px solid #000', padding: '10px', textAlign: 'center', marginBottom: '40px' }}>
                  <div style={{ fontWeight: 'bold', fontSize: '12px', marginBottom: '5px' }}>REMARKS</div>
                  <div>{printMoneyReceipt.remarks || "-"}</div>
                </div>

                <div style={{ display: 'flex', justifyContent: 'space-between', marginTop: '50px', fontSize: '12px', textAlign: 'center' }}>
                  <div>
                    <div>RECEIVED BY</div>
                    <div style={{ marginTop: '40px' }}>Signature</div>
                  </div>
                  <div>
                    <div>PARTY</div>
                    <div style={{ marginTop: '40px' }}>Signature</div>
                  </div>
                  <div>
                    <div>FOR {currentFirm?.firm_name || COMPANY.name}</div>
                    <div style={{ marginTop: '40px' }}>Authorized Signatory</div>
                  </div>
                </div>

              </div>

              <div style={{ marginTop: '20px', textAlign: 'center' }}>
                <button
                  className="greenBtn"
                  onClick={() => {
                    const printContent = document.getElementById('money-receipt-print').innerHTML;
                    const printWindow = window.open('', '_blank');
                    printWindow.document.write(`
                      <html>
                        <head><title>Money Receipt</title></head>
                        <body style="font-family: Arial; padding: 20px;">${printContent}</body>
                      </html>
                    `);
                    printWindow.document.close();
                    printWindow.print();
                  }}
                >
                  🖨️ PRINT RECEIPT
                </button>
              </div>

            </div>
          </div>
        )}

        {/* 🔥 MONEY RECEIPT PRINT MODAL */}
{printMoneyReceipt && (
  <div style={{
    position: 'fixed',
    top: 0, left: 0, right: 0, bottom: 0,
    background: 'rgba(0,0,0,0.6)',
    zIndex: 9999,
    display: 'flex',
    justifyContent: 'center',
    alignItems: 'center',
    padding: '20px'
  }}>
    <div style={{
      background: 'white',
      padding: '30px',
      borderRadius: '10px',
      maxWidth: '800px',
      width: '100%',
      maxHeight: '90vh',
      overflow: 'auto'
    }}>
      <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: '20px' }}>
        <h2>Money Receipt</h2>
        <button
          className="grayBtn"
          onClick={() => setPrintMoneyReceipt(null)}
        >
          ✕ CLOSE
        </button>
      </div>

      <div id="money-receipt-print" style={{ padding: '20px', border: '2px solid #102a43' }}>
        <div style={{ textAlign: 'center', marginBottom: '20px' }}>
          <h2 style={{ margin: 0 }}>{COMPANY.name}</h2>
          <p style={{ margin: '5px 0', fontSize: '12px' }}>{COMPANY.address}</p>
          <p style={{ margin: '5px 0', fontSize: '12px' }}>
            Mobile: {COMPANY.mobile} | GST: {COMPANY.gst}
          </p>
        </div>

        <h3 style={{ textAlign: 'center', borderTop: '2px solid #102a43', borderBottom: '2px solid #102a43', padding: '10px' }}>
          MONEY RECEIPT
        </h3>

        <table style={{ width: '100%', marginTop: '20px', borderCollapse: 'collapse' }}>
          <tbody>
            <tr>
              <td style={{ padding: '8px', fontWeight: 'bold', width: '40%' }}>Receipt No.</td>
              <td style={{ padding: '8px' }}>
                {printMoneyReceipt.money_receipt_no || printMoneyReceipt.moneyReceiptNo || "-"}
              </td>
            </tr>
            <tr>
              <td style={{ padding: '8px', fontWeight: 'bold' }}>Date</td>
              <td style={{ padding: '8px' }}>{formatDate(printMoneyReceipt.date)}</td>
            </tr>
            <tr>
              <td style={{ padding: '8px', fontWeight: 'bold' }}>Party Name</td>
              <td style={{ padding: '8px' }}>
                {printMoneyReceipt.party_name || printMoneyReceipt.partyName || "-"}
              </td>
            </tr>
            <tr>
              <td style={{ padding: '8px', fontWeight: 'bold' }}>Amount</td>
              <td style={{ padding: '8px', fontSize: '18px', fontWeight: 'bold' }}>
                ₹{money(printMoneyReceipt.amount)}
              </td>
            </tr>
            <tr>
              <td style={{ padding: '8px', fontWeight: 'bold' }}>Payment Mode</td>
              <td style={{ padding: '8px' }}>
                {printMoneyReceipt.payment_mode || printMoneyReceipt.paymentMode || "-"}
              </td>
            </tr>
            <tr>
              <td style={{ padding: '8px', fontWeight: 'bold' }}>Reference No.</td>
              <td style={{ padding: '8px' }}>
                {printMoneyReceipt.reference_no || printMoneyReceipt.referenceNo || "-"}
              </td>
            </tr>
            <tr>
              <td style={{ padding: '8px', fontWeight: 'bold' }}>Bill No.</td>
              <td style={{ padding: '8px' }}>
                {printMoneyReceipt.bill_no || printMoneyReceipt.billNo || "-"}
              </td>
            </tr>
            <tr>
              <td style={{ padding: '8px', fontWeight: 'bold' }}>Category</td>
              <td style={{ padding: '8px' }}>
                {printMoneyReceipt.category || "-"}
              </td>
            </tr>
            <tr>
              <td style={{ padding: '8px', fontWeight: 'bold' }}>Remarks</td>
              <td style={{ padding: '8px' }}>
                {printMoneyReceipt.remarks || "-"}
              </td>
            </tr>
          </tbody>
        </table>

        {(() => {
          let billIds = printMoneyReceipt.bill_ids || printMoneyReceipt.billIds || [];
          if (typeof billIds === "string") {
            try { billIds = JSON.parse(billIds); } catch { billIds = []; }
          }
          let billAllocations = printMoneyReceipt.bill_allocations || printMoneyReceipt.billAllocations || {};
          if (typeof billAllocations === "string") {
            try { billAllocations = JSON.parse(billAllocations); } catch { billAllocations = {}; }
          }
          let billTds = printMoneyReceipt.bill_tds || printMoneyReceipt.billTds || {};
          if (typeof billTds === "string") {
            try { billTds = JSON.parse(billTds); } catch { billTds = {}; }
          }
          let billDeductions = printMoneyReceipt.bill_deductions || printMoneyReceipt.billDeductions || {};
          if (typeof billDeductions === "string") {
            try { billDeductions = JSON.parse(billDeductions); } catch { billDeductions = {}; }
          }

          if (!Array.isArray(billIds) || billIds.length === 0) return null;

          return (
            <div style={{ marginTop: '20px' }}>
              <h4>Bill Details</h4>
              <table style={{ width: '100%', borderCollapse: 'collapse' }}>
                <thead>
                  <tr style={{ background: '#102a43', color: 'white' }}>
                    <th style={{ padding: '8px', border: '1px solid #ccc' }}>Bill No.</th>
                    <th style={{ padding: '8px', border: '1px solid #ccc' }}>Adjust</th>
                    <th style={{ padding: '8px', border: '1px solid #ccc' }}>TDS</th>
                    <th style={{ padding: '8px', border: '1px solid #ccc' }}>Deduction</th>
                  </tr>
                </thead>
                <tbody>
                  {billIds.map((billId) => {
                    const bill = bills.find(b => String(b.id) === String(billId));
                    return (
                      <tr key={billId}>
                        <td style={{ padding: '8px', border: '1px solid #ccc' }}>
                          {bill?.billNo || billId}
                        </td>
                        <td style={{ padding: '8px', border: '1px solid #ccc' }}>
                          ₹{money(billAllocations[billId] || 0)}
                        </td>
                        <td style={{ padding: '8px', border: '1px solid #ccc' }}>
                          ₹{money(billTds[billId] || 0)}
                        </td>
                        <td style={{ padding: '8px', border: '1px solid #ccc' }}>
                          ₹{money(billDeductions[billId] || 0)}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          );
        })()}

        <div style={{ marginTop: '40px', textAlign: 'right' }}>
          <p style={{ margin: 0 }}>For {COMPANY.name}</p>
          <p style={{ margin: '30px 0 0', fontStyle: 'italic' }}>Authorized Signatory</p>
        </div>
      </div>

      <div style={{ marginTop: '20px', textAlign: 'center' }}>
        <button
          className="greenBtn"
          onClick={() => {
            const printContent = document.getElementById('money-receipt-print').innerHTML;
            const printWindow = window.open('', '_blank');
            printWindow.document.write(`
              <html>
                <head><title>Money Receipt</title></head>
                <body style="font-family: Arial; padding: 20px;">${printContent}</body>
              </html>
            `);
            printWindow.document.close();
            printWindow.print();
          }}
        >
          🖨️ PRINT
        </button>
      </div>
    </div>
  </div>
)}
      </>
    );
  };

  // =========================================================
// 🔥 BULK IMPORT BILLS FROM EXCEL (LEDGER FORMAT)
// =========================================================
const importBillsFromExcel = (e) => {
  const file = e.target.files?.[0];
  if (!file) return;

  const reader = new FileReader();
  reader.onload = async (event) => {
    try {
      const data = new Uint8Array(event.target.result);
      const workbook = XLSX.read(data, { type: 'array' });
      const sheet = workbook.Sheets[workbook.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(sheet);

      if (rows.length === 0) {
        alert("❌ Excel file mein koi data nahi hai.");
        return;
      }

      if (!window.confirm(`${rows.length} bills import karne hain?`)) {
        e.target.value = "";
        return;
      }

      let successCount = 0;
      let errorCount = 0;
      const errors = [];

      for (const row of rows) {
        try {
          const parseDate = (dateVal) => {
            if (!dateVal) return new Date().toISOString().slice(0, 10);
            
            if (typeof dateVal === 'string' && /^\d{4}-\d{2}-\d{2}/.test(dateVal)) {
              return dateVal.slice(0, 10);
            }
            
            if (typeof dateVal === 'number') {
              const excelDate = new Date((dateVal - 25569) * 86400 * 1000);
              return excelDate.toISOString().slice(0, 10);
            }
            
            if (typeof dateVal === 'string' && /^\d{2}-\d{2}-\d{4}$/.test(dateVal)) {
              const [dd, mm, yyyy] = dateVal.split('-');
              return `${yyyy}-${mm}-${dd}`;
            }
            
            const d = new Date(dateVal);
            if (!isNaN(d.getTime())) {
              return d.toISOString().slice(0, 10);
            }
            
            return new Date().toISOString().slice(0, 10);
          };

          const billNo = String(row["Ref. No."] || "").trim();
          const partyName = String(row["Party Name"] || "").trim();
          const amount = Number(row["Amount"] || row["Pending"] || 0);
          const pending = Number(row["Pending"] || amount || 0);
          const overdueDays = Number(row["Overdue Days"] || 0);
          const billDate = parseDate(row["Date"]);
          const submissionDate = parseDate(row["Bill Submission Date"] || row["Date"]);

          if (!billNo) {
            errorCount++;
            errors.push(`Row missing Ref. No.`);
            continue;
          }

          if (!partyName) {
            errorCount++;
            errors.push(`${billNo}: Party Name missing`);
            continue;
          }

          const existing = bills.find(
            b => String(b.billNo || "").trim().toUpperCase() === billNo.toUpperCase() &&
                 String(b.partyName || "").trim().toUpperCase() === partyName.toUpperCase()
          );
          
          if (existing) {
            errorCount++;
            errors.push(`${billNo} already exists`);
            continue;
          }

          const billData = {
            billNo: billNo,
            date: billDate,
            partyName: partyName,
            partyGST: "",
            partyAddress: "",
            billType: "TAX INVOICE",
            vchNo: billNo,
            biltyNo: "",
            items: [{
              id: Date.now() + Math.random(),
              description: `Freight Charges - ${billNo}`,
              subDescription: "",
              hsn: "996519",
              date: billDate,
              cnNo: "",
              lorryNo: "",
              quantity: "1",
              actualWeight: "0",
              chargeWeight: "0",
              rate: String(amount),
              amount: String(amount),
            }],
            subtotal: String(amount),
            cgst: "0",
            sgst: "0",
            total: String(amount),
            igstRate: "5",
            remarks: `Imported from ledger | Pending: ₹${pending} | Overdue: ${overdueDays} days | Submission: ${submissionDate}`,
                        createdAt: new Date().toISOString(),
            firm_id: currentFirm?.id || null
          };


          const { error } = await supabase.from('bills').insert([billData]);
          if (error) throw error;
          successCount++;
          
        } catch (err) {
          errorCount++;
          errors.push(`${row["Ref. No."] || "Unknown"}: ${err.message}`);
        }
      }

      alert(
        `✅ Import Complete!\n\n` +
        `✅ Success: ${successCount}\n` +
        `❌ Failed: ${errorCount}\n\n` +
        (errors.length > 0 ? `First 5 errors:\n${errors.slice(0, 5).join('\n')}` : "")
      );

      await loadAllData();
      e.target.value = "";
    } catch (err) {
      console.error("Import error:", err);
      alert("❌ Excel read error: " + err.message);
    }
  };
  reader.readAsArrayBuffer(file);
};
// =========================================================
// BILL SUBMISSION PAGE
// =========================================================
const renderBillSubmissionPage = () => {
  // 🔥 SIRF WAHI BILLS DIKHAO JINKI SUBMISSION DATE NAHI HAI
  const pendingSubmissionBills = bills.filter((bill) => {
    // Search filter
    if (submissionSearch.trim()) {
      const term = submissionSearch.toLowerCase();
      const searchText = `
        ${bill.billNo || ""}
        ${bill.partyName || ""}
        ${bill.date || ""}
        ${bill.remarks || ""}
      `.toLowerCase();
      if (!searchText.includes(term)) return false;
    }

    // 🔥 Submission Date check karo (remarks se ya alag field se)
    const remarks = String(bill.remarks || "");
    const hasSubmissionDate = remarks.includes("Submission:");

    return !hasSubmissionDate;
  });

  // 🔥 SUBMISSION DATE UPDATE FUNCTION
  const handleUpdateSubmissionDate = async (bill, submissionDate) => {
    if (!submissionDate) {
      alert("Please submission date select karein.");
      return;
    }

    try {
      // Purane remarks se "Submission: ..." hatado
      let oldRemarks = String(bill.remarks || "");
      oldRemarks = oldRemarks.replace(/\s*\|\s*Submission:\s*\d{4}-\d{2}-\d{2}/g, "");
      oldRemarks = oldRemarks.replace(/Submission:\s*\d{4}-\d{2}-\d{2}\s*\|?\s*/g, "");

      // Naye remarks banao
      const newRemarks = oldRemarks.trim()
        ? `${oldRemarks.trim()} | Submission: ${submissionDate}`
        : `Submission: ${submissionDate}`;

      const { error } = await supabase
        .from('bills')
        .update({ remarks: newRemarks })
        .eq('id', bill.id);

      if (error) throw error;

      alert(`✅ ${bill.billNo} ki submission date update ho gayi: ${formatDate(submissionDate)}`);
      
      // Editing state clear karo
      setEditingSubmission(prev => {
        const updated = { ...prev };
        delete updated[bill.id];
        return updated;
      });

      await loadAllData();
    } catch (e) {
      alert("❌ Error: " + e.message);
    }
  };

  return (
    <>
      {/* PAGE HEADER */}
      <div className="pageTitle" style={{
        background: 'linear-gradient(135deg, #102a43 0%, #1a3a5c 100%)',
        padding: '25px 30px',
        borderRadius: '10px',
        color: 'white',
        marginBottom: '25px'
      }}>
        <div>
          <h2 style={{ color: 'white', margin: 0, fontSize: '24px' }}>📤 Bill Submission</h2>
          <p style={{ color: '#b8d4e8', margin: '5px 0 0', fontSize: '13px' }}>
            Bills ki submission date update karein — update ke baad list se hat jayegi
          </p>
        </div>
      </div>

      {/* STATS */}
      <div style={{
        display: 'grid',
        gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))',
        gap: '16px',
        marginBottom: '25px'
      }}>
        <div className="dashboardCard" style={{ padding: '18px 20px', background: 'white', borderRadius: '12px', boxShadow: '0 2px 8px rgba(0,0,0,0.06)' }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
            <div style={{ fontSize: '28px' }}>⏳</div>
            <div>
              <div style={{ fontSize: '22px', fontWeight: '700', color: '#c62828' }}>{pendingSubmissionBills.length}</div>
              <div style={{ fontSize: '12px', color: '#6b7280' }}>Pending Submission</div>
            </div>
          </div>
        </div>
        <div className="dashboardCard" style={{ padding: '18px 20px', background: 'white', borderRadius: '12px', boxShadow: '0 2px 8px rgba(0,0,0,0.06)' }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
            <div style={{ fontSize: '28px' }}>📋</div>
            <div>
              <div style={{ fontSize: '22px', fontWeight: '700', color: '#1769aa' }}>{bills.length}</div>
              <div style={{ fontSize: '12px', color: '#6b7280' }}>Total Bills</div>
            </div>
          </div>
        </div>
        <div className="dashboardCard" style={{ padding: '18px 20px', background: 'white', borderRadius: '12px', boxShadow: '0 2px 8px rgba(0,0,0,0.06)' }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
            <div style={{ fontSize: '28px' }}>✅</div>
            <div>
              <div style={{ fontSize: '22px', fontWeight: '700', color: '#16855b' }}>{bills.length - pendingSubmissionBills.length}</div>
              <div style={{ fontSize: '12px', color: '#6b7280' }}>Submitted</div>
            </div>
          </div>
        </div>
      </div>

      {/* SEARCH */}
      <div className="card" style={{ padding: '20px', marginBottom: '20px' }}>
        <div style={{ display: 'flex', gap: '12px', alignItems: 'center' }}>
          <input
            type="text"
            value={submissionSearch}
            onChange={(e) => setSubmissionSearch(e.target.value)}
            placeholder="🔍 Search Bill No. / Party Name..."
            style={{
              flex: 1,
              padding: '12px 16px',
              fontSize: '15px',
              border: '2px solid #dfe6ed',
              borderRadius: '8px',
              outline: 'none'
            }}
          />
          <button
            className="grayBtn"
            onClick={() => setSubmissionSearch("")}
            style={{ padding: '12px 20px' }}
          >
            🔄 Reset
          </button>
        </div>
      </div>

      {/* BILLS LIST */}
      <div className="card">
        <div className="listHeader">
          <div>
            <h2>Pending Submission Bills</h2>
            <p>Total: {pendingSubmissionBills.length}</p>
          </div>
        </div>

        <div className="tableWrapper">
          <table>
            <thead>
              <tr>
                <th>#</th>
                <th>Bill Date</th>
                <th>Bill Number</th>
                <th>Party Name</th>
                <th>Submission Date</th>
                <th>Action</th>
              </tr>
            </thead>
            <tbody>
              {pendingSubmissionBills.length === 0 ? (
                <tr>
                  <td colSpan="6" style={{ textAlign: 'center', padding: '40px' }}>
                    <div style={{ fontSize: '48px', marginBottom: '10px' }}>✅</div>
                    <h3 style={{ color: '#16855b', margin: '0 0 5px 0' }}>All Bills Submitted!</h3>
                    <p style={{ color: '#666', margin: 0 }}>Saari bills ki submission date update ho chuki hai.</p>
                  </td>
                </tr>
              ) : (
                pendingSubmissionBills.map((bill, index) => (
                  <tr key={bill.id}>
                    <td>{index + 1}</td>
                    <td>{formatDate(bill.date)}</td>
                    <td><strong>{bill.billNo}</strong></td>
                    <td>{bill.partyName}</td>
                    <td>
                      <input
                        type="date"
                        value={editingSubmission[bill.id] || ""}
                        onChange={(e) => 
                          setEditingSubmission(prev => ({
                            ...prev,
                            [bill.id]: e.target.value
                          }))
                        }
                        style={{
                          padding: '8px 12px',
                          border: '1px solid #ccc',
                          borderRadius: '6px',
                          fontSize: '13px',
                          width: '100%'
                        }}
                      />
                    </td>
                    <td>
                      <button
                        className="greenBtn"
                        onClick={() => 
                          handleUpdateSubmissionDate(bill, editingSubmission[bill.id])
                        }
                        style={{ padding: '8px 16px', fontSize: '12px' }}
                      >
                        ✅ UPDATE
                      </button>
                    </td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
      </div>
    </>
  );
};
  // =========================================================
  // BILL PAGE
  // =========================================================

  const renderBillPage = () => {
            const filteredBills = bills.filter(bill => {
      const searchTerm = billSearch.toLowerCase().trim();
      if (!searchTerm) return true;
      
      // Bill No search
      if (bill.billNo?.toLowerCase().includes(searchTerm)) return true;
      
      // Party Name search
      if (bill.partyName?.toLowerCase().includes(searchTerm)) return true;
      
      // Bilty No search (new)
      if (bill.biltyNo?.toLowerCase().includes(searchTerm)) return true;
      
      // Voucher No search (new)
      if (bill.vchNo?.toLowerCase().includes(searchTerm)) return true;
      
      // Item Description search
      const itemMatch = bill.items.some(item => 
        item.description?.toLowerCase().includes(searchTerm)
      );
      if (itemMatch) return true;
      
      return false;
    });

    return (
      <>
        <div className="pageTitle">
          <h2>{editingBill ? "Edit Bill" : "New Bill"}</h2>
          <p>Professional Bill / Invoice - Tally Prime Style</p>
        </div>

        <div className="card">
          <div className="biltyTop">
                        <div className="field">
                                      <div className="field">
              <label>IRN</label>
              <input
                name="irn"
                value={billForm.irn || ""}
                onChange={updateBill}
                placeholder="e-Invoice IRN"
              />
            </div>
            <div className="field">
              <label>Ack No.</label>
              <input
                name="ackNo"
                value={billForm.ackNo || ""}
                onChange={updateBill}
                placeholder="Acknowledgement No."
              />
            </div>
            <div className="field">
              <label>Ack Date</label>
              <input
                type="date"
                name="ackDate"
                value={billForm.ackDate || ""}
                onChange={updateBill}
              />
            </div>
            <div className="field">
              <label>Delivery Note</label>
              <input
                name="deliveryNote"
                value={billForm.deliveryNote || ""}
                onChange={updateBill}
                placeholder="Delivery Note"
              />
            </div>
            <div className="field">
              <label>Payment Terms</label>
              <input
                name="paymentTerms"
                value={billForm.paymentTerms || ""}
                onChange={updateBill}
                placeholder="Mode/Terms of Payment"
              />
            </div>
              <label>Bill / Invoice No.</label>
              <div className="inputButton">
                <input
                  name="billNo"
                  value={billForm.billNo}
                  onChange={updateBill}
                  placeholder="Manual or Auto (Leave blank for auto)"
                />
                <button
                  type="button"
                  className="blueBtn"
                  onClick={() => {
                    const autoNo = getNextBillNumber();
                    setBillForm(prev => ({ ...prev, billNo: autoNo }));
                  }}
                  style={{ whiteSpace: 'nowrap' }}
                >
                  AUTO
                </button>
              </div>
              <small style={{ color: '#666', fontSize: '11px' }}>
                💡 Manual enter karein ya AUTO click karein
              </small>
            </div>
            <div className="field">
              <label>Date</label>
              <input
                type="date"
                name="date"
                value={billForm.date}
                onChange={updateBill}
              />
            </div>
          </div>

          <div className="sectionTitle">PARTY / CUSTOMER DETAILS</div>
          
          <div className="formGrid">
            <div className="field">
              <label>Party Name *</label>
              <select
                value={billForm.partyName}
                onChange={(e) => selectBillParty(e.target.value)}
              >
                <option value="">Select Party</option>
                {customers.map(c => (
                  <option key={c.id} value={c.name}>{c.name}</option>
                ))}
              </select>
            </div>
            <div className="field">
              <label>GSTIN</label>
              <input value={billForm.partyGST} readOnly />
            </div>
            <div className="field full">
              <label>Address</label>
              <input value={billForm.partyAddress} readOnly />
            </div>
          </div>

                    <div className="sectionTitle">BILL TYPE</div>
          
          <div className="formGrid">
            <div className="field">
              <label>Bill Type</label>
              <select
                name="billType"
                value={billForm.billType || "SALES"}
                onChange={updateBill}
              >
                <option value="TAX INVOICE">🧾 TAX INVOICE</option>
                <option value="CREDIT NOTE">📝 CREDIT NOTE</option>
                <option value="DEBIT NOTE">📝 DEBIT NOTE</option>
                <option value="JOURNAL">📒 JOURNAL</option>
                <option value="RECEIPT">💵 RECEIPT</option>
                <option value="PAYMENT">💳 PAYMENT</option>
              </select>
            </div>
            <div className="field">
              <label>Voucher No.</label>
              <input
                name="vchNo"
                value={billForm.vchNo || billForm.billNo}
                onChange={updateBill}
                placeholder="DHRL/0001/26-27"
              />
            </div>
              <div className="field">
              <label>Bilty / LR No.</label>
              <input
                name="biltyNo"
                value={billForm.biltyNo || ""}
                onChange={updateBill}
                placeholder="Search ke liye Bilty No."
              />
              <small style={{ color: '#666', fontSize: '11px' }}>
                🔍 Is number se bill search kar sakte hain
              </small>
            </div>
            </div>
          <div className="sectionTitle">ITEM DETAILS</div>

          <div className="tableWrapper">
            <table>
                             <thead>
                <tr>
                  <th style={{ width: '5%' }}>#</th>
                  <th style={{ width: '18%' }}>Particulars</th>
                  <th style={{ width: '10%' }}>Date</th>
                  <th style={{ width: '10%' }}>C.N. No.</th>
                  <th style={{ width: '12%' }}>Lorry No.</th>
                  <th style={{ width: '8%' }}>Act. Wt</th>
                  <th style={{ width: '8%' }}>Chg. Wt</th>
                  <th style={{ width: '10%' }}>Rate</th>
                  <th style={{ width: '12%' }}>Amount</th>
                  <th style={{ width: '7%' }}>Action</th>
                </tr>
              </thead>
              <tbody>
                {billForm.items.map((item, index) => (
                                                     <tr key={item.id}>
                    <td style={{ textAlign: 'center' }}>{index + 1}</td>
                    <td>
                      <input
                        value={item.description}
                        onChange={(e) => updateBillItem(index, 'description', e.target.value)}
                        placeholder="Particulars"
                        style={{ marginBottom: '3px' }}
                      />
                      <input
                        value={item.subDescription || ""}
                        onChange={(e) => updateBillItem(index, 'subDescription', e.target.value)}
                        placeholder="Sub Description (Optional)"
                        style={{ fontSize: '11px', color: '#666' }}
                      />
                    </td>
                    <td>
                      <input
                        type="date"
                        value={item.date || billForm.date}
                        onChange={(e) => updateBillItem(index, 'date', e.target.value)}
                      />
                    </td>
                    <td>
                      <input
                        value={item.cnNo || ""}
                        onChange={(e) => updateBillItem(index, 'cnNo', e.target.value)}
                        placeholder="C.N. No."
                      />
                    </td>
                    <td>
                      <input
                        value={item.lorryNo || ""}
                        onChange={(e) => updateBillItem(index, 'lorryNo', e.target.value)}
                        placeholder="Lorry No."
                      />
                    </td>
                    <td>
                      <input
                        type="number"
                        value={item.actualWeight || ""}
                        onChange={(e) => updateBillItem(index, 'actualWeight', parseFloat(e.target.value) || 0)}
                        placeholder="Wt"
                        step="0.001"
                      />
                    </td>
                    <td>
                      <input
                        type="number"
                        value={item.chargeWeight || ""}
                        onChange={(e) => updateBillItem(index, 'chargeWeight', parseFloat(e.target.value) || 0)}
                        placeholder="Wt"
                        step="0.001"
                      />
                    </td>
                    <td>
                      <input
                        type="number"
                        value={item.rate}
                        onChange={(e) => updateBillItem(index, 'rate', parseFloat(e.target.value) || 0)}
                        min="0"
                        step="0.01"
                      />
                    </td>
                    <td>
                      <strong>₹{money(item.amount)}</strong>
                    </td>
                    <td>
                      <button className="deleteBtn" onClick={() => removeBillItem(index)}>✕</button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>

          <button className="blueBtn" onClick={addBillItem} style={{ marginTop: '10px' }}>
            + ADD ITEM
          </button>

          <div className="sectionTitle">TAX & TOTAL</div>

          <div className="marginBox">
            <div>
              <span>Subtotal</span>
              <strong>₹{money(billForm.subtotal)}</strong>
            </div>
            <div>
              <span>CGST (2.5%)</span>
    <strong>₹{money(billForm.subtotal * 0.025)}</strong>
            </div>
            <div>
              <span>SGST (2.5%)</span>
    <strong>₹{money(billForm.subtotal * 0.025)}</strong>
            </div>
            <div style={{ background: '#102a43', color: 'white', padding: '10px', borderRadius: '6px' }}>
              <span style={{ color: 'white' }}>TOTAL</span>
              <strong style={{ color: 'white', fontSize: '22px' }}>₹{money(billForm.total)}</strong>
            </div>
          </div>

          <div className="field full">
            <label>Remarks</label>
            <textarea
              name="remarks"
              value={billForm.remarks}
              onChange={updateBill}
              placeholder="Any special instructions..."
            />
          </div>

          <div className="formButtons">
            {editingBill && (
              <button className="grayBtn" onClick={() => {
                setEditingBill(null);
                setBillForm(createEmptyBill());
              }}>
                CANCEL
              </button>
            )}
            <button className="greenBtn" onClick={saveBill}>
              {editingBill ? "UPDATE BILL" : "SAVE BILL"}
            </button>
          </div>
        </div>

                       <div className="card">
          <div className="listHeader">
            <div>
              <h2>Bill / Invoice List</h2>
              <p>Total: {bills.length}</p>
              {selectedBillsForEmail.length > 0 && (
                <p style={{ color: '#1769aa', fontWeight: 'bold', marginTop: '5px' }}>
                  ✅ {selectedBillsForEmail.length} bill(s) selected — Total ₹{money(
                    bills.filter(b => selectedBillsForEmail.includes(b.id))
                      .reduce((sum, b) => sum + Number(b.subtotal || b.total || 0), 0)
                  )}
                </p>
              )}
            </div>
            
            <div style={{ display: 'flex', gap: '10px', alignItems: 'center', flexWrap: 'wrap' }}>
              {selectedBillsForEmail.length > 0 && (
                <button
                  className="greenBtn"
                  onClick={() => {
                    // Common party का email auto-fill
                    const selectedBillsData = bills.filter(b => selectedBillsForEmail.includes(b.id));
                    const firstParty = selectedBillsData[0]?.partyName;
                    const customer = customers.find(c => c.name === firstParty);
                    setEmailRecipients([customer?.email || ""]);
                    
                    // Default subject & body
                    setEmailSubject(`Invoice(s) from ${COMPANY.name}`);
                    setEmailBody(
                      `Dear ${firstParty || "Customer"},\n\n` +
                      `Please find attached invoice(s).\n\n` +
                      `Total Bills: ${selectedBillsForEmail.length}\n` +
                      `Total Amount: ₹${money(
                        selectedBillsData.reduce((sum, b) => sum + Number(b.subtotal || b.total || 0), 0)
                      )}\n\n` +
                      `Best Regards,\nGautam Sharma\n${COMPANY.name}\n${COMPANY.mobile}`
                    );
                    
                    setShowEmailModal(true);
                  }}
                  style={{ padding: '10px 18px', background: '#16855b', color: 'white' }}
                >
                  📧 EMAIL {selectedBillsForEmail.length} BILL(S)
                </button>
              )}
              
              <input
                className="search"
                placeholder="Search Bill / Party..."
                value={billSearch}
                onChange={(e) => setBillSearch(e.target.value)}
              />
              
              <label 
                className="blueBtn" 
                style={{ 
                  padding: '10px 18px', 
                  cursor: 'pointer', 
                  whiteSpace: 'nowrap',
                  display: 'inline-block',
                  background: '#16855b',
                  color: 'white'
                }}
              >
                📥 IMPORT TALLY
                <input
                  type="file"
                  accept=".xlsx,.xls,.csv"
                  onChange={importBillsFromExcel}
                  style={{ display: 'none' }}
                />
              </label>
            </div>
          </div>

          <div className="tableWrapper">
            <table>
              <thead>
                <tr>
                  <th style={{ width: '40px' }}>
                    <input
                      type="checkbox"
                      checked={filteredBills.length > 0 && filteredBills.every(b => selectedBillsForEmail.includes(b.id))}
                      onChange={(e) => {
                        if (e.target.checked) {
                          setSelectedBillsForEmail(filteredBills.map(b => b.id));
                        } else {
                          setSelectedBillsForEmail([]);
                        }
                      }}
                      style={{ cursor: 'pointer', width: '16px', height: '16px' }}
                    />
                  </th>
                  <th>Bill No.</th>
                  <th>Bilty No.</th>
                  <th>Vch No.</th>
                  <th>Date</th>
                  <th>Party</th>
                  <th>Items</th>
                  <th>Total</th>
                  <th>Action</th>
                </tr>
              </thead>
              <tbody>
                {filteredBills.map(bill => (
                  <tr key={bill.id} style={{ background: selectedBillsForEmail.includes(bill.id) ? '#e8f5e9' : 'transparent' }}>
                    <td>
                      <input
                        type="checkbox"
                        checked={selectedBillsForEmail.includes(bill.id)}
                        onChange={(e) => {
                          if (e.target.checked) {
                            setSelectedBillsForEmail([...selectedBillsForEmail, bill.id]);
                          } else {
                            setSelectedBillsForEmail(selectedBillsForEmail.filter(id => id !== bill.id));
                          }
                        }}
                        style={{ cursor: 'pointer', width: '16px', height: '16px' }}
                      />
                    </td>
                    <td><strong>{bill.billNo}</strong></td>
                    <td>{bill.biltyNo || "-"}</td>
                    <td>{bill.vchNo || "-"}</td>
                    <td>{formatDate(bill.date)}</td>
                    <td>{bill.partyName}</td>
                    <td>{bill.items.length}</td>
                    <td><strong>₹{money(bill.subtotal || bill.total)}</strong></td>
                    <td>
                      <button className="editBtn" onClick={() => editBill(bill)}>EDIT</button>
                      <button className="printBtn" onClick={() => setPrintBill(bill)}>PRINT</button>
                     // Ab aisa karo:
{userRole === "ADMIN" && (
  <button className="deleteBtn" onClick={() => deleteBill(bill.id)}>DELETE</button>
)}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      </>
    );
  };

// =========================================================
// REPORTS PAGE
// =========================================================
  const renderReportsPage = () => {

    // =====================================================
    // REPORT SEARCH / FILTER HELPERS
    // =====================================================

    const reportSearchText = String(reportSearch || "").trim().toUpperCase();
    const reportMatches = (...values) => {
      if (!reportSearchText) return true;
      return values.some((value) =>
        String(value || "").toUpperCase().includes(reportSearchText)
      );
    };

    const reportDateMatches = (dateValue) => {
      if (!dateValue) return true;
      const date = String(dateValue).slice(0, 10);
      if (reportFromDate && date < reportFromDate) return false;
      if (reportToDate && date > reportToDate) return false;
      return true;
    };

    
    // 🔥 Bilty ka Bill Number nikalne ka helper (Multiple Bilty support)
    const getBillNumberForBilty = (biltyNo) => {
      if (!biltyNo) return "-";
      
      const biltyUpper = String(biltyNo).trim().toUpperCase();
      
      const foundBill = bills.find((bill) => {
        // 1. Direct match - bill.biltyNo
        if (String(bill.biltyNo || "").trim().toUpperCase() === biltyUpper) {
          return true;
        }
        
        // 2. Vch No match
        if (String(bill.vchNo || "").trim().toUpperCase() === biltyUpper) {
          return true;
        }
        
        // 3. Items में C.N. No. match (Multiple Bilty के लिए)
        if (Array.isArray(bill.items)) {
          return bill.items.some((item) => 
            String(item.cnNo || "").trim().toUpperCase() === biltyUpper
          );
        }
        
        return false;
      });
      
      return foundBill ? foundBill.billNo : "-";
    };

    // =====================================================
    // FILTERED DATA
    // =====================================================

    const filteredBilties = bilties.filter((item) => {
      return (
        reportDateMatches(item.date) &&
        (!reportCustomer ||
          String(item.consignor || "").toUpperCase() === String(reportCustomer).toUpperCase() ||
          String(item.consignee || "").toUpperCase() === String(reportCustomer).toUpperCase()) &&
        reportMatches(item.bilty, item.consignor, item.consignee, item.pickup, item.delivery, item.vehicle, item.material)
      );
    });

     // 🔥 GROUP TRIPS BY TRIPNO — Same trip ki saari bilties ek row mein
    const groupedTripsMap = new Map();
    
    trips.forEach((item) => {
      // 🔥 Date filter
      if (!reportDateMatches(item.tripDate)) return;
      
      // 🔥 Broker filter
      if (reportBroker && 
          String(item.brokerName || "").toUpperCase() !== String(reportBroker).toUpperCase()) {
        return;
      }
      
      // 🔥 Search filter
      if (!reportMatches(item.tripNo, item.biltyNo, item.vehicleNo, item.driverName, item.brokerName, item.from, item.to, item.status)) {
        return;
      }
      
      const key = String(item.tripNo || item.id);
      
      if (!groupedTripsMap.has(key)) {
        groupedTripsMap.set(key, {
          ...item,
          _allTripIds: [item.id],
          _allBiltyNos: [item.biltyNo],
          _totalBookingFreight: Number(item.bookingFreight || 0),
          _totalLorryFreight: Number(item.lorryFreight || 0),
          _totalAdvance: Number(item.advance || 0),
          _totalHaltingAddition: Number(item.haltingAddition || 0),
          _totalHaltingDeduction: Number(item.haltingDeduction || 0),
          _totalDamageAddition: Number(item.damageAddition || 0),
          _totalDamageDeduction: Number(item.damageDeduction || 0),
          _totalOtherAddition: Number(item.otherAddition || 0),
          _totalOtherDeduction: Number(item.otherDeduction || 0),
_totalChallanDeduction: Number(item.lhbOther || 0),
        });
      } else {
        const existing = groupedTripsMap.get(key);
        if (item.biltyNo && !existing._allBiltyNos.includes(item.biltyNo)) {
          existing._allBiltyNos.push(item.biltyNo);
        }
        existing._allTripIds.push(item.id);
        existing._totalBookingFreight += Number(item.bookingFreight || 0);
        existing._totalLorryFreight += Number(item.lorryFreight || 0);
        existing._totalAdvance += Number(item.advance || 0);
        existing._totalHaltingAddition += Number(item.haltingAddition || 0);
        existing._totalHaltingDeduction += Number(item.haltingDeduction || 0);
        existing._totalDamageAddition += Number(item.damageAddition || 0);
        existing._totalDamageDeduction += Number(item.damageDeduction || 0);
        existing._totalOtherAddition += Number(item.otherAddition || 0);
        existing._totalOtherDeduction += Number(item.otherDeduction || 0);
existing._totalChallanDeduction += Number(item.lhbOther || 0);
      }
    });
    
    // 🔥 SORT BY DATE (latest pehle)
    const filteredTrips = Array.from(groupedTripsMap.values()).sort((a, b) => {
      const dateA = new Date(a.tripDate || "2000-01-01");
      const dateB = new Date(b.tripDate || "2000-01-01");
      if (dateB - dateA !== 0) return dateB - dateA;
      return String(a.tripNo || "").localeCompare(String(b.tripNo || ""));
    });

    const filteredAccounts = accounts.filter((item) => {
      return (
        reportDateMatches(item.date) &&
        (!reportCustomer ||
          String(item.partyName || "").toUpperCase() === String(reportCustomer).toUpperCase()) &&
        reportMatches(item.partyName, item.referenceNo, item.moneyReceiptNo, item.billNo, item.type, item.category, item.paymentMode, item.remarks)
      );
    });

    const filteredVehicles = vehicles.filter((item) => {
      return reportMatches(item.vehicleNo, item.ownerName, item.vehicleType, item.driverName, item.driverMobile, item.rcNo);
    });
    
               // =====================================================
    // OUTSTANDING REPORT CALCULATION (BASED ON BILLS)
    // =====================================================
    const today = new Date();
    today.setHours(0, 0, 0, 0);

    // Sirf wahi Bills jo pending hain (Bill ke partyName se match karo)
    const outstandingBills = bills.filter((bill) => {
      if (!reportDateMatches(bill.date)) return false;
      
      const totalAmount = Number(bill.subtotal || bill.total || 0);
      const totalReceived = accounts
        .filter(acc => 
           String(acc.partyName || "").toUpperCase() === String(bill.partyName || "").toUpperCase()
        )
        .reduce((sum, acc) => sum + Number(acc.amount || 0), 0);
      
      const pending = totalAmount - totalReceived;
      return pending > 0;
    });

    const getOutstandingRows = () => {
      // Bill ke partyName se unique customers nikalo
      const uniqueCustomers = [...new Set(
        outstandingBills.flatMap(b => [b.partyName]).filter(Boolean)
      )];

      return uniqueCustomers.map(custName => {
        const custBills = outstandingBills.filter(b => 
          String(b.partyName || "").trim().toUpperCase() === String(custName || "").trim().toUpperCase()
        );
        
        let totals = { "0-30": 0, "30-60": 0, "60-120": 0, "120-180": 0, "180+": 0, "Total": 0 };
        let billRows = [];

        custBills.forEach(b => {
          const amount = Number(b.subtotal || b.total || 0);
          const received = accounts
            .filter(acc => acc.partyName === b.partyName)
            .reduce((sum, acc) => sum + Number(acc.amount || 0), 0);
          const pending = amount - received;

          if (pending > 0) {
            const billDate = new Date(b.date);
            const diffDays = Math.ceil(Math.abs(today - billDate) / (1000 * 60 * 60 * 24));
            let ageBucket = "180+";
            if (diffDays <= 30) ageBucket = "0-30";
            else if (diffDays <= 60) ageBucket = "30-60";
            else if (diffDays <= 120) ageBucket = "60-120";
            else if (diffDays <= 180) ageBucket = "120-180";

            totals[ageBucket] += pending;
            totals["Total"] += pending;

            // Bill details
           // 🔥 SUBMISSION DATE NIKALO
let submissionDate = "-";
const billRemarks = String(b.remarks || "");
const submissionMatch = billRemarks.match(/Submission:\s*(\d{4}-\d{2}-\d{2})/);
if (submissionMatch) {
  submissionDate = submissionMatch[1];
}

billRows.push({
  billNo: b.billNo || "-",
  biltyNo: b.biltyNo || "-",
  date: b.date,
  ageBucket: ageBucket,
  pending: pending,
  partyName: b.partyName,
  billType: b.billType || "TAX INVOICE",
  total: amount,
  received: received,
  submissionDate: submissionDate
});
          }
        });
        return { customer: custName, totals, billRows };
      });
    };

    const outstandingRows = getOutstandingRows();
    // =====================================================
// PENDING BILTY BILL CALCULATION (FIXED - Bill Generated Filter)
// =====================================================
const pendingBilties = bilties.filter((item) => {
  // 1. Check Date
  if (!reportDateMatches(item.date)) return false;

  // 2. Check Customer Filter
  if (reportCustomer && 
      String(item.consignor).toUpperCase() !== String(reportCustomer).toUpperCase() && 
      String(item.consignee).toUpperCase() !== String(reportCustomer).toUpperCase()) {
    return false;
  }

  // =====================================================
  // 🔥 STEP 3: CHECK IF BILL ALREADY GENERATED
  // =====================================================
  const biltyNo = String(item.bilty || "").trim().toUpperCase();

  const billExists = bills.some((bill) => {
    // Direct match - bill.biltyNo field
    if (String(bill.biltyNo || "").trim().toUpperCase() === biltyNo) {
      return true;
    }

    // Match by Vch No (some bills use bilty no as vchNo)
    if (String(bill.vchNo || "").trim().toUpperCase() === biltyNo) {
      return true;
    }

    // Match by items - C.N. No. inside bill items
    if (Array.isArray(bill.items)) {
      return bill.items.some((billItem) => {
        const cnNo = String(billItem.cnNo || "").trim().toUpperCase();
        const desc = String(billItem.description || "").trim().toUpperCase();
        return (
          cnNo === biltyNo ||
          desc.includes(biltyNo)
        );
      });
    }

    return false;
  });

  // 🔥 Agar Bill already generate ho chuka hai toh PENDING list me mat dikhao
  if (billExists) return false;

  // =====================================================
  // STEP 4: CALCULATE PENDING AMOUNT
  // =====================================================
  const totalFreight = Number(item.freight || 0);
  
  const totalReceived = accounts
    .filter(acc => 
       String(acc.partyName).toUpperCase() === String(item.consignor).toUpperCase() || 
       String(acc.partyName).toUpperCase() === String(item.consignee).toUpperCase()
    )
    .reduce((sum, acc) => sum + Number(acc.amount || 0), 0);

  const pending = totalFreight - totalReceived;

  return pending > 0;
});
    
                    {/* =====================================================
            OUTSTANDING CUSTOMER REPORT (BILL BASED)
        ===================================================== */}

              {reportType === "OUTSTANDING" && (
          <div className="card" style={{ padding: '20px' }}>
            <div className="listHeader">
              <div>
                <h2 style={{ color: '#102a43' }}>📊 Customer Outstanding Report</h2>
                <p>Ageing Analysis (Bill ke partyName se)</p>
              </div>
            </div>

            <div className="tableWrapper">
              <table>
                <thead>
                  <tr>
                    <th style={{ textAlign: 'left' }}>Customer Name</th>
                    <th style={{ textAlign: 'left' }}>Bill No.</th>
                    <th style={{ textAlign: 'left' }}>Bilty No.</th>
                    <th style={{ textAlign: 'left' }}>Bill Date</th>
                    <th style={{ textAlign: 'left' }}>Bill Submission Date</th>
                    <th>0-30 Days</th>
                    <th>30-60 Days</th>
                    <th>60-120 Days</th>
                    <th>120-180 Days</th>
                    <th>180+ Days</th>
                    <th>Pending Amount</th>
                    <th>Action</th>
                  </tr>
                </thead>
                <tbody>
                  {outstandingRows.length > 0 ? (
                    outstandingRows.map((row, index) => (
                      <React.Fragment key={index}>
                        <tr style={{ background: '#f0f8ff', fontWeight: 'bold' }}>
                          <td colSpan="4">{row.customer}</td>
                          <td style={{ textAlign: 'center' }}>₹{money(row.totals["0-30"])}</td>
                          <td style={{ textAlign: 'center' }}>₹{money(row.totals["30-60"])}</td>
                          <td style={{ textAlign: 'center' }}>₹{money(row.totals["60-120"])}</td>
                          <td style={{ textAlign: 'center' }}>₹{money(row.totals["120-180"])}</td>
                          <td style={{ textAlign: 'center' }}>₹{money(row.totals["180+"])}</td>
                          <td style={{ textAlign: 'center', background: '#fff8e1' }}>₹{money(row.totals.Total)}</td>
                          <td></td>
                        </tr>

                        {row.billRows.map((bill, billIndex) => (
                          <tr key={`${index}-${billIndex}`}>
                            <td></td>
                            <td>{bill.billNo}</td>
                            <td>{bill.biltyNo}</td>
                            <td>{formatDate(bill.date)}</td>
                            <td style={{ textAlign: 'center', color: bill.submissionDate !== "-" ? '#16855b' : '#999' }}>
                              {bill.submissionDate && bill.submissionDate !== "-" 
                                ? formatDate(bill.submissionDate) 
                                : "-"}
                            </td>
                            <td style={{ textAlign: 'center' }}>
                              {bill.ageBucket === "0-30" ? `₹${money(bill.pending)}` : "-"}
                            </td>
                            <td style={{ textAlign: 'center' }}>
                              {bill.ageBucket === "30-60" ? `₹${money(bill.pending)}` : "-"}
                            </td>
                            <td style={{ textAlign: 'center' }}>
                              {bill.ageBucket === "60-120" ? `₹${money(bill.pending)}` : "-"}
                            </td>
                            <td style={{ textAlign: 'center' }}>
                              {bill.ageBucket === "120-180" ? `₹${money(bill.pending)}` : "-"}
                            </td>
                            <td style={{ textAlign: 'center' }}>
                              {bill.ageBucket === "180+" ? `₹${money(bill.pending)}` : "-"}
                            </td>
                            <td style={{ textAlign: 'center', fontWeight: 'bold' }}>₹{money(bill.pending)}</td>
                            <td>
                              <button
                                className="printBtn"
                                onClick={() => {
                                  const printWindow = window.open('', '_blank', 'width=800,height=600');
                                  if (!printWindow) {
                                    alert("Popup blocked! Please allow popups.");
                                    return;
                                  }
                                  printWindow.document.write(`
                                    <html>
                                      <head>
                                        <title>Bill Print - ${bill.billNo || "-"}</title>
                                        <style>
                                          body { font-family: Arial, sans-serif; margin: 30px; }
                                          h2 { text-align: center; border-bottom: 2px solid #000; padding-bottom: 10px; }
                                          table { width: 100%; border-collapse: collapse; margin-top: 20px; }
                                          th, td { border: 1px solid #000; padding: 10px; text-align: left; }
                                          th { background: #f0f0f0; }
                                          .right { text-align: right; }
                                        </style>
                                      </head>
                                      <body>
                                        <h2>Outstanding Bill Report</h2>
                                        <table>
                                          <tr><th>Bill No:</th><td>${bill.billNo || "-"}</td></tr>
                                          <tr><th>Bilty No:</th><td>${bill.biltyNo || "-"}</td></tr>
                                          <tr><th>Date:</th><td>${formatDate(bill.date)}</td></tr>
                                          <tr><th>Party Name:</th><td>${bill.partyName}</td></tr>
                                          <tr><th>Bill Type:</th><td>${bill.billType}</td></tr>
                                          <tr><th>Total Amount:</th><td class="right">₹${money(bill.total)}</td></tr>
                                          <tr><th>Received:</th><td class="right">₹${money(bill.received)}</td></tr>
                                          <tr><th style="background:#c62828; color:white;">Pending Amount:</th><td class="right" style="background:#c62828; color:white; font-weight:bold;">₹${money(bill.pending)}</td></tr>
                                        </table>
                                      </body>
                                    </html>
                                  `);
                                  printWindow.document.close();
                                  printWindow.focus();
                                  printWindow.print();
                                }}
                              >
                                🖨️ PRINT
                              </button>
                            </td>
                          </tr>
                        ))}
                      </React.Fragment>
                    ))
                  ) : (
                    <tr>
                      <td colSpan="12" style={{ textAlign: 'center', padding: '20px' }}>
                        ✅ Sabhi customers ka bill clear hai. Koi outstanding nahi hai.
                      </td>
                    </tr>
                  )}
                </tbody>

                {outstandingRows.length > 0 && (
                  <tfoot>
                    <tr style={{ background: '#102a43', color: 'white' }}>
                      <th colSpan="4" style={{ color: 'white' }}>GRAND TOTAL</th>
                      <th style={{ color: 'white' }}>₹{money(outstandingRows.reduce((s, r) => s + r.totals["0-30"], 0))}</th>
                      <th style={{ color: 'white' }}>₹{money(outstandingRows.reduce((s, r) => s + r.totals["30-60"], 0))}</th>
                      <th style={{ color: 'white' }}>₹{money(outstandingRows.reduce((s, r) => s + r.totals["60-120"], 0))}</th>
                      <th style={{ color: 'white' }}>₹{money(outstandingRows.reduce((s, r) => s + r.totals["120-180"], 0))}</th>
                      <th style={{ color: 'white' }}>₹{money(outstandingRows.reduce((s, r) => s + r.totals["180+"], 0))}</th>
                      <th style={{ background: '#c62828', color: 'white', fontWeight: 'bold' }}>₹{money(outstandingRows.reduce((s, r) => s + r.totals.Total, 0))}</th>
                      <th></th>
                    </tr>
                  </tfoot>
                )}
              </table>
            </div>
          </div>
        )}
    // =====================================================
    // PENDING BILTY BILL GENERATE
    // =====================================================

            {reportType === "PENDING_BILL" && (
          <div className="card" style={{ padding: '20px' }}>
            <div className="listHeader">
              <div>
                <h2 style={{ color: '#c62828' }}>⏳ Pending Bilty Bill</h2>
                <p>Total Pending: {pendingBilties.length}</p>
              </div>
            </div>

            {pendingBilties.length === 0 && (
              <div className="empty" style={{ 
                padding: '40px', 
                textAlign: 'center',
                background: '#f0f8f0',
                borderRadius: '8px',
                border: '2px solid #16855b'
              }}>
                <h3 style={{ color: '#16855b', margin: '0 0 10px 0' }}>✅ All Bills Generated!</h3>
                <p style={{ color: '#555', margin: '0' }}>
                  Sabhi pending bilties ke bills generate ho chuke hain.
                  <br />
                  Koi pending bilty nahi hai.
                </p>
              </div>
            )}

            {pendingBilties.length > 0 && (
              <div className="tableWrapper">
                <table>
                  <thead>
                    <tr>
                      <th>Bilty No.</th>
                      <th>Date</th>
                      <th>Consignor</th>
                      <th>Consignee</th>
                      <th>Total Freight</th>
                      <th>Received</th>
                      <th>Pending</th>
                      <th>Status</th>
                      <th>Action</th>
                    </tr>
                  </thead>
                  <tbody>
                    {pendingBilties.map((item) => {
                      const totalFreight = Number(item.freight || 0);
                      const totalReceived = accounts
                        .filter(acc => acc.partyName === item.consignor || acc.partyName === item.consignee)
                        .reduce((sum, acc) => sum + Number(acc.amount || 0), 0);
                      const pending = totalFreight - totalReceived;
                      
                      const customer = customers.find(c => c.name === item.consignor);
                      
                      return (
                        <tr key={item.id}>
                          <td><strong>{item.bilty}</strong></td>
                          <td>{formatDate(item.date)}</td>
                          <td>{item.consignor}</td>
                          <td>{item.consignee}</td>
                          <td>₹{money(totalFreight)}</td>
                          <td>₹{money(totalReceived)}</td>
                          <td><strong style={{ color: '#c62828' }}>₹{money(pending)}</strong></td>
                          <td><span className="statusInactive">{item.status || "Pending"}</span></td>
                          <td>
                            <button
                              className="printBtn"
                              onClick={() => {
                                setPendingBillData({
                                  partyName: customer?.name || item.consignor || "",
                                  partyGST: customer?.gst || "",
                                  partyAddress: customer?.address || "",
                                  biltyNo: item.bilty,
                                  biltyId: item.id,
                                  totalFreight: totalFreight,
                                  received: totalReceived,
                                  pending: pending,
                                  items: [{
                                    id: Date.now(),
                                    description: `Lorry Freight - ${item.bilty}`,
                                    subDescription: `${item.pickup || ""} to ${item.delivery || ""}`,
                                    date: item.date || new Date().toISOString().slice(0, 10),
                                    cnNo: item.bilty,
                                    lorryNo: item.vehicle || "",
                                    actualWeight: item.actualWeight || "",
                                    chargeWeight: item.chargeWeight || "",
                                    rate: pending || 0,
                                    amount: pending || 0,
                                    hsn: "996519"
                                  }]
                                });
                                setShowBillGenerateModal(true);
                              }}
                              style={{
                                padding: '6px 12px',
                                background: '#1769aa',
                                color: 'white',
                                border: 'none',
                                borderRadius: '4px',
                                cursor: 'pointer',
                                fontSize: '11px',
                                fontWeight: 'bold'
                              }}
                            >
                              ⚡ Generate Bill
                            </button>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        )}
    const customersList = [...new Set(customers.map((item) => item.name).filter(Boolean))];
    const brokersList = [...new Set(trips.map((item) => item.brokerName).filter(Boolean))];

    const resetReportFilters = () => {
      setReportSearch("");
      setReportFromDate("");
      setReportToDate("");
      setReportCustomer("");
      setReportBroker("");
      setReportPeriod("DAY");
    };

      // =========================================================
  // EXCEL EXPORT HANDLER
  // =========================================================

  const handleExportExcel = () => {
    let data = [];
    let filename = "";
    let headers = [];

    if (reportType === "BILTY") {
      data = filteredBilties;
      filename = "Bilty_Report";
      headers = [
        { key: 'bilty', label: 'Bilty No.' },
        { key: 'date', label: 'Date' },
        { key: 'consignor', label: 'Consignor' },
        { key: 'consignee', label: 'Consignee' },
        { key: 'pickup', label: 'From' },
        { key: 'delivery', label: 'To' },
        { key: 'freight', label: 'Freight' },
        { key: 'status', label: 'Status' },
      ];
    } 
    else if (reportType === "CUSTOMER") {
      data = filteredBilties.filter((item) => {
        if (!reportCustomer) return true;
        const c = String(reportCustomer).toUpperCase();
        return String(item.consignor).toUpperCase() === c || String(item.consignee).toUpperCase() === c;
      });
      filename = "Customer_Report";
      headers = [
        { key: 'bilty', label: 'Bilty No.' },
        { key: 'date', label: 'Date' },
        { key: 'consignor', label: 'Consignor' },
        { key: 'consignee', label: 'Consignee' },
        { key: 'freight', label: 'Freight' },
      ];
    }
    else if (reportType === "TRIP") {
      data = filteredTrips;
      filename = "Trip_Report";
      headers = [
        { key: 'tripNo', label: 'Trip No.' },
        { key: 'tripDate', label: 'Date' },
        { key: 'biltyNo', label: 'Bilty No.' },
        { key: 'vehicleNo', label: 'Vehicle' },
        { key: 'driverName', label: 'Driver' },
        { key: 'brokerName', label: 'Broker' },
        { key: 'lorryFreight', label: 'Lorry Freight' },
        { key: 'status', label: 'Status' },
      ];
    }
    else if (reportType === "RECEIPT") {
      data = filteredAccounts.filter(item => item.type === "RECEIPT");
      filename = "Receipt_Report";
      headers = [
        { key: 'date', label: 'Date' },
        { key: 'moneyReceiptNo', label: 'Receipt No.' },
        { key: 'partyName', label: 'Customer' },
        { key: 'amount', label: 'Amount' },
      ];
    }
    else if (reportType === "LORRY") {
      data = filteredVehicles;
      filename = "Vehicle_Report";
      headers = [
        { key: 'vehicleNo', label: 'Vehicle No.' },
        { key: 'ownerName', label: 'Owner' },
        { key: 'vehicleType', label: 'Type' },
        { key: 'driverName', label: 'Driver' },
        { key: 'status', label: 'Status' },
      ];
    }

      else if (reportType === "PENDING_BILL") {
    // 🔥 Pending Bilty Bill export
    data = pendingBilties.map((item) => {
      const totalFreight = Number(item.freight || 0);
      const totalReceived = accounts
        .filter(acc => acc.partyName === item.consignor || acc.partyName === item.consignee)
        .reduce((sum, acc) => sum + Number(acc.amount || 0), 0);
      const pending = totalFreight - totalReceived;

      return {
        bilty: item.bilty || "-",
        date: item.date || "-",
        consignor: item.consignor || "-",
        consignee: item.consignee || "-",
        totalFreight: totalFreight,
        received: totalReceived,
        pending: pending,
        status: item.status || "Pending"
      };
    });
    filename = "Pending_Bilty_Bill";
    headers = [
      { key: 'bilty', label: 'Bilty No.' },
      { key: 'date', label: 'Date' },
      { key: 'consignor', label: 'Consignor' },
      { key: 'consignee', label: 'Consignee' },
      { key: 'totalFreight', label: 'Total Freight' },
      { key: 'received', label: 'Received' },
      { key: 'pending', label: 'Pending' },
      { key: 'status', label: 'Status' },
    ];
  }
  else if (reportType === "OUTSTANDING") {
    // 🔥 Customer Outstanding export (flattened)
    const rows = [];
    outstandingRows.forEach((row) => {
      row.billRows.forEach((bill) => {
        rows.push({
          customer: row.customer,
          billNo: bill.billNo || "-",
          biltyNo: bill.biltyNo || "-",
          date: bill.date || "-",
          submissionDate: bill.submissionDate || "-",
          ageBucket: bill.ageBucket || "-",
          pending: bill.pending || 0,
        });
      });
    });
    data = rows;
    filename = "Customer_Outstanding";
    headers = [
      { key: 'customer', label: 'Customer Name' },
      { key: 'billNo', label: 'Bill No.' },
      { key: 'biltyNo', label: 'Bilty No.' },
      { key: 'date', label: 'Bill Date' },
      { key: 'submissionDate', label: 'Bill Submission Date' },
      { key: 'ageBucket', label: 'Age Bucket' },
      { key: 'pending', label: 'Pending Amount' },
    ];
  }
    else {
      alert("❌ Export not supported for this report type.");
      return;
    }

    if (data.length === 0) {
      alert("❌ No data found with current filters.");
      return;
    }

    exportToExcel(data, filename, headers);
  };

    return (
      <>

                      {/* =====================================================
            OUTSTANDING CUSTOMER REPORT (AGEING) - WITH BILL NO.
        ===================================================== */}

        {reportType === "OUTSTANDING" && (
          <div className="card" style={{ padding: '20px' }}>
            <div className="listHeader">
              <div>
                <h2 style={{ color: '#102a43' }}>📊 Customer Outstanding Report</h2>
                <p>Ageing Analysis (Bill No. ke saath)</p>
              </div>
            </div>

            <div className="tableWrapper">
              <table>
                <thead>
                  <tr>
                    <th style={{ textAlign: 'left' }}>Customer Name</th>
                    <th style={{ textAlign: 'left' }}>Bill No.</th>
                    <th style={{ textAlign: 'left' }}>Bill Date</th>
                    <th>0-30 Days</th>
                    <th>30-60 Days</th>
                    <th>60-120 Days</th>
                    <th>120-180 Days</th>
                    <th>180+ Days</th>
                    <th>Pending Amount</th>
                    <th>Bill Submission Date</th>
                  </tr>
                </thead>
                <tbody>
                  {outstandingRows.length > 0 ? (
                    outstandingRows.map((row, index) => (
                      <>
                        {/* Customer ka Total Row */}
                        <tr style={{ background: '#f0f8ff', fontWeight: 'bold' }}>
                          <td colSpan="3">{row.customer}</td>
                          <td style={{ textAlign: 'center' }}>₹{money(row.totals["0-30"])}</td>
                          <td style={{ textAlign: 'center' }}>₹{money(row.totals["30-60"])}</td>
                          <td style={{ textAlign: 'center' }}>₹{money(row.totals["60-120"])}</td>
                          <td style={{ textAlign: 'center' }}>₹{money(row.totals["120-180"])}</td>
                          <td style={{ textAlign: 'center' }}>₹{money(row.totals["180+"])}</td>
                          <td style={{ textAlign: 'center', background: '#fff8e1' }}>₹{money(row.totals.Total)}</td>
                          <td></td>
                        </tr>

                        {/* Har Bill ki Row */}
                        {row.billRows.map((bill, billIndex) => (
                          <tr key={`${index}-${billIndex}`}>
                            <td></td>
                            <td>{bill.billNo}</td>
                            <td>{formatDate(bill.date)}</td>
                            <td style={{ textAlign: 'center' }}>
                              {bill.ageBucket === "0-30" ? `₹${money(bill.pending)}` : "-"}
                            </td>
                            <td style={{ textAlign: 'center' }}>
                              {bill.ageBucket === "30-60" ? `₹${money(bill.pending)}` : "-"}
                            </td>
                            <td style={{ textAlign: 'center' }}>
                              {bill.ageBucket === "60-120" ? `₹${money(bill.pending)}` : "-"}
                            </td>
                            <td style={{ textAlign: 'center' }}>
                              {bill.ageBucket === "120-180" ? `₹${money(bill.pending)}` : "-"}
                            </td>
                            <td style={{ textAlign: 'center' }}>
                              {bill.ageBucket === "180+" ? `₹${money(bill.pending)}` : "-"}
                            </td>
                                                       <td style={{ textAlign: 'center', fontWeight: 'bold' }}>₹{money(bill.pending)}</td>
                            <td>
                              {bill.submissionDate && bill.submissionDate !== "-" 
                                ? formatDate(bill.submissionDate) 
                                : "-"}
                            </td>
                          </tr>
                        ))}
                      </>
                    ))
                  ) : (
                    <tr>
                      <td colSpan="10" style={{ textAlign: 'center', padding: '20px' }}>
                        ✅ Sabhi customers ka bill clear hai. Koi outstanding nahi hai.
                      </td>
                    </tr>
                  )}
                </tbody>

                {outstandingRows.length > 0 && (
                  <tfoot>
                    <tr style={{ background: '#102a43', color: 'white' }}>
                      <th colSpan="3" style={{ color: 'white' }}>GRAND TOTAL</th>
                      <th style={{ color: 'white' }}>₹{money(outstandingRows.reduce((s, r) => s + r.totals["0-30"], 0))}</th>
                      <th style={{ color: 'white' }}>₹{money(outstandingRows.reduce((s, r) => s + r.totals["30-60"], 0))}</th>
                      <th style={{ color: 'white' }}>₹{money(outstandingRows.reduce((s, r) => s + r.totals["60-120"], 0))}</th>
                      <th style={{ color: 'white' }}>₹{money(outstandingRows.reduce((s, r) => s + r.totals["120-180"], 0))}</th>
                      <th style={{ color: 'white' }}>₹{money(outstandingRows.reduce((s, r) => s + r.totals["180+"], 0))}</th>
                      <th style={{ background: '#c62828', color: 'white', fontWeight: 'bold' }}>₹{money(outstandingRows.reduce((s, r) => s + r.totals.Total, 0))}</th>
                      <th></th>
                    </tr>
                  </tfoot>
                )}
              </table>
            </div>
          </div>
        )}
        {/* =====================================================
            REPORT PAGE HEADER - PROFESSIONAL
        ===================================================== */}

        <div className="pageTitle" style={{
          background: 'linear-gradient(135deg, #102a43 0%, #1a3a5c 100%)',
          padding: '25px 30px',
          borderRadius: '10px',
          color: 'white',
          marginBottom: '25px'
        }}>
          <div>
            <h2 style={{ color: 'white', margin: 0, fontSize: '24px' }}>📊 Reports Dashboard</h2>
            <p style={{ color: '#b8d4e8', margin: '5px 0 0', fontSize: '13px' }}>
              Business Reports, Ledger, Bilty, Bill, Money Receipt, Lorry & Trip Reports
            </p>
          </div>
        </div>

        {/* =====================================================
            REPORT CATEGORY - PROFESSIONAL GRID
        ===================================================== */}

        <div className="card" style={{ padding: '20px' }}>
          <div className="sectionTitle" style={{
            fontSize: '14px',
            fontWeight: '800',
            color: '#102a43',
            marginBottom: '15px'
          }}>
            📋 REPORT CATEGORY
          </div>

          <div style={{
            display: 'grid',
            gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))',
            gap: '12px'
          }}>
            <button
              type="button"
              className={reportType === "BILTY" ? "blueBtn" : ""}
              onClick={() => { setReportType("BILTY"); resetReportFilters(); }}
              style={{
                padding: '14px 18px',
                borderRadius: '8px',
                border: '2px solid #dfe6ed',
                background: reportType === "BILTY" ? '#1769aa' : 'white',
                color: reportType === "BILTY" ? 'white' : '#334e68',
                fontWeight: '700',
                fontSize: '13px',
                cursor: 'pointer',
                transition: 'all 0.2s',
                textAlign: 'center'
              }}
            >
              🚚 Bilty Reports
            </button>

            <button
              type="button"
              className={reportType === "CUSTOMER" ? "blueBtn" : ""}
              onClick={() => { setReportType("CUSTOMER"); resetReportFilters(); }}
              style={{
                padding: '14px 18px',
                borderRadius: '8px',
                border: '2px solid #dfe6ed',
                background: reportType === "CUSTOMER" ? '#1769aa' : 'white',
                color: reportType === "CUSTOMER" ? 'white' : '#334e68',
                fontWeight: '700',
                fontSize: '13px',
                cursor: 'pointer',
                transition: 'all 0.2s',
                textAlign: 'center'
              }}
            >
              👤 Customer Reports
            </button>

            <button
              type="button"
              className={reportType === "BROKER" ? "blueBtn" : ""}
              onClick={() => { setReportType("BROKER"); resetReportFilters(); }}
              style={{
                padding: '14px 18px',
                borderRadius: '8px',
                border: '2px solid #dfe6ed',
                background: reportType === "BROKER" ? '#1769aa' : 'white',
                color: reportType === "BROKER" ? 'white' : '#334e68',
                fontWeight: '700',
                fontSize: '13px',
                cursor: 'pointer',
                transition: 'all 0.2s',
                textAlign: 'center'
              }}
            >
              🤝 Broker Reports
            </button>

            {/* 🔥 NAYA: BILL VS BOOKING REPORT BUTTON */}
            <button
              type="button"
              className={reportType === "BILL_VS_BKG" ? "blueBtn" : ""}
              onClick={() => { setReportType("BILL_VS_BKG"); resetReportFilters(); }}
              style={{
                padding: '14px 18px',
                borderRadius: '8px',
                border: '2px solid #6b21a8',
                background: reportType === "BILL_VS_BKG" ? '#6b21a8' : 'white',
                color: reportType === "BILL_VS_BKG" ? 'white' : '#6b21a8',
                fontWeight: '700',
                fontSize: '13px',
                cursor: 'pointer',
                transition: 'all 0.2s',
                textAlign: 'center'
              }}
            >
              ⚖️ Bill vs Booking
            </button>

            <button
              type="button"
              className={reportType === "BILL" ? "blueBtn" : ""}
              onClick={() => { setReportType("BILL"); resetReportFilters(); }}
              style={{
                padding: '14px 18px',
                borderRadius: '8px',
                border: '2px solid #dfe6ed',
                background: reportType === "BILL" ? '#1769aa' : 'white',
                color: reportType === "BILL" ? 'white' : '#334e68',
                fontWeight: '700',
                fontSize: '13px',
                cursor: 'pointer',
                transition: 'all 0.2s',
                textAlign: 'center'
              }}
            >
              🧾 Bill Reports
            </button>

            <button
              type="button"
              className={reportType === "RECEIPT" ? "blueBtn" : ""}
              onClick={() => { setReportType("RECEIPT"); resetReportFilters(); }}
              style={{
                padding: '14px 18px',
                borderRadius: '8px',
                border: '2px solid #dfe6ed',
                background: reportType === "RECEIPT" ? '#1769aa' : 'white',
                color: reportType === "RECEIPT" ? 'white' : '#334e68',
                fontWeight: '700',
                fontSize: '13px',
                cursor: 'pointer',
                transition: 'all 0.2s',
                textAlign: 'center'
              }}
            >
              💰 Money Receipt
            </button>

            <button
              type="button"
              className={reportType === "LORRY" ? "blueBtn" : ""}
              onClick={() => { setReportType("LORRY"); resetReportFilters(); }}
              style={{
                padding: '14px 18px',
                borderRadius: '8px',
                border: '2px solid #dfe6ed',
                background: reportType === "LORRY" ? '#1769aa' : 'white',
                color: reportType === "LORRY" ? 'white' : '#334e68',
                fontWeight: '700',
                fontSize: '13px',
                cursor: 'pointer',
                transition: 'all 0.2s',
                textAlign: 'center'
              }}
            >
              🚛 Lorry Reports
            </button>

            <button
              type="button"
              className={reportType === "CUSTOMER_SUMMARY" ? "blueBtn" : ""}
              onClick={() => { setReportType("CUSTOMER_SUMMARY"); resetReportFilters(); }}
              style={{
                padding: '14px 18px',
                borderRadius: '8px',
                border: '2px solid #dfe6ed',
                background: reportType === "CUSTOMER_SUMMARY" ? '#1769aa' : 'white',
                color: reportType === "CUSTOMER_SUMMARY" ? 'white' : '#334e68',
                fontWeight: '700',
                fontSize: '13px',
                cursor: 'pointer',
                transition: 'all 0.2s',
                textAlign: 'center'
              }}
            >
              📊 Customer Summary
            </button>

            <button
              type="button"
              className={reportType === "TRIP" ? "blueBtn" : ""}
              onClick={() => { setReportType("TRIP"); resetReportFilters(); }}
              style={{
                padding: '14px 18px',
                borderRadius: '8px',
                border: '2px solid #dfe6ed',
                background: reportType === "TRIP" ? '#1769aa' : 'white',
                color: reportType === "TRIP" ? 'white' : '#334e68',
                fontWeight: '700',
                fontSize: '13px',
                cursor: 'pointer',
                transition: 'all 0.2s',
                textAlign: 'center'
              }}
            >
              📦 Trip Reports
            </button>

            {/* ===== NEW: PENDING BILTY BILL GENERATE ===== */}
            <button
              type="button"
              className={reportType === "PENDING_BILL" ? "blueBtn" : ""}
              onClick={() => { setReportType("PENDING_BILL"); resetReportFilters(); }}
              style={{
                padding: '14px 18px',
                borderRadius: '8px',
                border: '2px solid #dfe6ed',
                background: reportType === "PENDING_BILL" ? '#c62828' : 'white',
                color: reportType === "PENDING_BILL" ? 'white' : '#c62828',
                fontWeight: '700',
                fontSize: '13px',
                cursor: 'pointer',
                transition: 'all 0.2s',
                textAlign: 'center',
                borderColor: reportType === "PENDING_BILL" ? '#c62828' : '#c62828'
              }}
            >
              ⏳ Pending Bilty Bill
            </button>
          </div>
        </div>

                    {/* ===== NEW: CUSTOMER OUTSTANDING ===== */}
            <button
              type="button"
              className={reportType === "OUTSTANDING" ? "blueBtn" : ""}
              onClick={() => { setReportType("OUTSTANDING"); resetReportFilters(); }}
              style={{
                padding: '14px 18px',
                borderRadius: '8px',
                border: '2px solid #dfe6ed',
                background: reportType === "OUTSTANDING" ? '#102a43' : 'white',
                color: reportType === "OUTSTANDING" ? 'white' : '#102a43',
                fontWeight: '700',
                fontSize: '13px',
                cursor: 'pointer',
                transition: 'all 0.2s',
                textAlign: 'center'
              }}
            >
              📊 Customer Outstanding
            </button>

        {/* =====================================================
            REPORT FILTERS - PROFESSIONAL
        ===================================================== */}

        <div className="card" style={{ padding: '20px' }}>
          <div className="sectionTitle" style={{
            fontSize: '14px',
            fontWeight: '800',
            color: '#102a43',
            marginBottom: '15px'
          }}>
            🔍 REPORT FILTERS
          </div>

          <div className="formGrid">
            <div className="field">
              <label>Report Period</label>
              <select
                value={reportPeriod}
                onChange={(e) => setReportPeriod(e.target.value)}
                style={{ height: '42px', padding: '0 12px', width: '100%' }}
              >
                <option value="DAY">Day Wise</option>
                <option value="MONTH">Month Wise</option>
                <option value="YEAR">Year Wise</option>
                <option value="CUSTOM">Custom Date</option>
              </select>
            </div>

            <div className="field">
              <label>From Date</label>
              <input
                type="date"
                value={reportFromDate}
                onChange={(e) => setReportFromDate(e.target.value)}
                style={{ height: '42px', padding: '0 12px', width: '100%' }}
              />
            </div>

            <div className="field">
              <label>To Date</label>
              <input
                type="date"
                value={reportToDate}
                onChange={(e) => setReportToDate(e.target.value)}
                style={{ height: '42px', padding: '0 12px', width: '100%' }}
              />
            </div>

            <div className="field">
              <label>Customer</label>
              <select
                value={reportCustomer}
                onChange={(e) => setReportCustomer(e.target.value)}
                style={{ height: '42px', padding: '0 12px', width: '100%' }}
              >
                <option value="">All Customers</option>
                {customersList.map((name) => (
                  <option key={name} value={name}>{name}</option>
                ))}
              </select>
            </div>

            <div className="field">
              <label>Broker</label>
              <select
                value={reportBroker}
                onChange={(e) => setReportBroker(e.target.value)}
                style={{ height: '42px', padding: '0 12px', width: '100%' }}
              >
                <option value="">All Brokers</option>
                {brokersList.map((name) => (
                  <option key={name} value={name}>{name}</option>
                ))}
              </select>
            </div>

            <div className="field">
              <label>Search</label>
              <input
                type="text"
                value={reportSearch}
                onChange={(e) => setReportSearch(e.target.value)}
                placeholder="Search Bilty / Bill / Customer / Vehicle..."
                style={{ height: '42px', padding: '0 12px', width: '100%' }}
              />
            </div>
          </div>

          <div style={{
            display: 'flex',
            gap: '12px',
            marginTop: '18px',
            flexWrap: 'wrap'
          }}>
            <button
              type="button"
              className="blueBtn"
              onClick={resetReportFilters}
              style={{ padding: '10px 24px' }}
            >
              🔄 RESET FILTER
            </button>

                          {/* ============ PRINT REPORT BUTTON ============ */}
            <button
              type="button"
              onClick={() => {
                const totalData = filteredBilties.length + filteredTrips.length + filteredAccounts.length + filteredVehicles.length;
                if (totalData === 0) {
                  alert("❌ No data to print! Please apply filters first.");
                  return;
                }

                // 1. Naya popup window kholo
                const printWindow = window.open('', '_blank', 'width=1000,height=700');
                if (!printWindow) {
                  alert("Popup blocked! Please allow popups for this site.");
                  return;
                }

                // 2. Window mein HTML likho
                printWindow.document.write(`
                  <html>
                    <head>
                      <title>Business Report</title>
                      <style>
                        body { font-family: Arial, sans-serif; margin: 20px; }
                        h2 { margin-bottom: 20px; }
                        table { width: 100%; border-collapse: collapse; margin-top: 10px; }
                        th, td { border: 1px solid #333; padding: 8px; font-size: 12px; text-align: left; }
                        th { background: #f0f0f0; }
                      </style>
                    </head>
                    <body>
                      <h2>📊 Report</h2>
                      <!-- Yahan hum directly table ka HTML inject kar rahe hain -->
                      <div id="printArea"></div>
                    </body>
                  </html>
                `);
                
                printWindow.document.close();

                // 3. Current page se table ka HTML copy karke new window mein daalo
                setTimeout(() => {
                  const tables = document.querySelectorAll('.content table');
                  let tableHTML = '';
                  tables.forEach(table => {
                    tableHTML += table.outerHTML;
                  });
                  
                  // HTML inject karo
                  const printDiv = printWindow.document.getElementById('printArea');
                  if (printDiv) {
                    printDiv.innerHTML = tableHTML;
                    
                    // Print command run karo
                    printWindow.focus();
                    printWindow.print();
                  }
                }, 500); // 500ms wait karo taaki window load ho jaye
              }}
              style={{
                padding: '10px 24px',
                background: '#16855b',
                color: 'white',
                border: 'none',
                borderRadius: '6px',
                fontWeight: '700',
                cursor: 'pointer'
              }}
            >
              🖨️ PRINT REPORT
            </button>

            <button
  type="button"
  className="blueBtn"
  onClick={handleExportExcel}
  style={{ padding: '10px 24px', background: '#16855b', color: 'white', border: 'none', borderRadius: '6px', fontWeight: '700', cursor: 'pointer' }}
>
  📊 EXPORT EXCEL
</button>
          </div>
        </div>

        {/* =====================================================
            PENDING BILTY BILL GENERATE - REPORT
        ===================================================== */}

                {reportType === "PENDING_BILL" && (
          <div className="card" style={{ padding: '20px' }}>
            <div className="listHeader">
              <div>
                <h2 style={{ color: '#c62828' }}>⏳ Pending Bilty Bill</h2>
                <p>Total Pending: {pendingBilties.length}</p>
              </div>
            </div>

            <div className="tableWrapper">
              <table>
                <thead>
                  <tr>
                    <th>Bilty No.</th>
                    <th>Date</th>
                    <th>Consignor</th>
                    <th>Consignee</th>
                    <th>Total Freight</th>
                    <th>Received</th>
                    <th>Pending</th>
                    <th>Status</th>
                    <th>Action</th>
                  </tr>
                </thead>
                <tbody>
                  {pendingBilties.length > 0 ? (
                    pendingBilties.map((item) => {
                      const totalFreight = Number(item.freight || 0);
                      const totalReceived = accounts
                        .filter(acc => acc.partyName === item.consignor || acc.partyName === item.consignee)
                        .reduce((sum, acc) => sum + Number(acc.amount || 0), 0);
                      const pending = totalFreight - totalReceived;
                      
                      // Get customer details for pre-fill
                      const customer = customers.find(c => c.name === item.consignor);
                      
                      return (
                        <tr key={item.id}>
                          <td><strong>{item.bilty}</strong></td>
                          <td>{formatDate(item.date)}</td>
                          <td>{item.consignor}</td>
                          <td>{item.consignee}</td>
                          <td>₹{money(totalFreight)}</td>
                          <td>₹{money(totalReceived)}</td>
                          <td><strong style={{ color: '#c62828' }}>₹{money(pending)}</strong></td>
                          <td><span className="statusInactive">{item.status || "Pending"}</span></td>
                          <td>
                            <button
                              className="printBtn"
                              onClick={() => {
                                // Pre-fill data from customer master
                                setPendingBillData({
                                  partyName: customer?.name || item.consignor || "",
                                  partyGST: customer?.gst || "",
                                  partyAddress: customer?.address || "",
                                  biltyNo: item.bilty,
                                  biltyId: item.id,
                                  totalFreight: totalFreight,
                                  received: totalReceived,
                                  pending: pending,
                                  items: [{
                                    id: Date.now(),
                                    description: `Lorry Freight - ${item.bilty}`,
                                    subDescription: `${item.pickup || ""} to ${item.delivery || ""}`,
                                    date: item.date || new Date().toISOString().slice(0, 10),
                                    cnNo: item.bilty,
                                    lorryNo: item.vehicle || "",
                                    actualWeight: item.actualWeight || "",
                                    chargeWeight: item.chargeWeight || "",
                                    rate: pending || 0,
                                    amount: pending || 0,
                                    hsn: "996519"
                                  }]
                                });
                                setShowBillGenerateModal(true);
                              }}
                              style={{
                                padding: '6px 12px',
                                background: '#1769aa',
                                color: 'white',
                                border: 'none',
                                borderRadius: '4px',
                                cursor: 'pointer',
                                fontSize: '11px',
                                fontWeight: 'bold'
                              }}
                            >
                              ⚡ Generate Bill
                            </button>
                          </td>
                        </tr>
                      );
                    })
                  ) : (
                    <tr>
                      <td colSpan="9" className="empty">No pending bilties found.</td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {/* ===================================================== */}
        {/* BILL VS BOOKING REPORT */}
        {/* ===================================================== */}
        {reportType === "BILL_VS_BKG" && (() => {
          // 1. Filter bilties by date, customer, search
          const filteredForBkg = bilties.filter((item) => {
            if (reportFromDate && item.date < reportFromDate) return false;
            if (reportToDate && item.date > reportToDate) return false;

            if (reportPeriod === "MONTH" && reportFromDate) {
              const itemMonth = item.date?.slice(0, 7);
              const filterMonth = reportFromDate.slice(0, 7);
              if (itemMonth !== filterMonth) return false;
            }
            if (reportPeriod === "YEAR" && reportFromDate) {
              const itemYear = item.date?.slice(0, 4);
              const filterYear = reportFromDate.slice(0, 4);
              if (itemYear !== filterYear) return false;
            }

            if (reportCustomer) {
              const cust = String(reportCustomer).trim().toUpperCase();
              const consignor = String(item.consignor || "").trim().toUpperCase();
              const consignee = String(item.consignee || "").trim().toUpperCase();
              if (consignor !== cust && consignee !== cust) return false;
            }

            if (reportSearch) {
              const q = reportSearch.trim().toUpperCase();
              const hay = `${item.bilty} ${item.consignor} ${item.consignee} ${item.vehicle} ${item.pickup} ${item.delivery}`.toUpperCase();
              if (!hay.includes(q)) return false;
            }

            return true;
          });

                   // 2. 🔥 BILL-WISE GROUPING (Multi-Bilty Bill = 1 Row)
          const billGroups = {};
          const noBillRows = [];

          filteredForBkg.forEach((bilty) => {
            // Linked Trip dhoondo
            const linkedTrip = trips.find(
              (t) =>
                String(t.biltyId) === String(bilty.id) ||
                (Array.isArray(t.selectedBilties) &&
                  t.selectedBilties.map(String).includes(String(bilty.id))) ||
                String(t.biltyNo || "").trim().toUpperCase() ===
                  String(bilty.bilty || "").trim().toUpperCase()
            );

            // Linked Bill dhoondo
            const linkedBill = bills.find(
              (b) =>
                String(b.biltyNo || "").trim().toUpperCase() ===
                  String(bilty.bilty || "").trim().toUpperCase() ||
                (Array.isArray(b.items) &&
                  b.items.some(
                    (it) =>
                      String(it.cnNo || "").trim().toUpperCase() ===
                      String(bilty.bilty || "").trim().toUpperCase()
                  ))
            );

            const bkgAmount = Number(bilty.freight || 0);

            const haltingAdd = Number(linkedTrip?.haltingAddition || 0);
            const haltingDed = Number(linkedTrip?.haltingDeduction || 0);
            const haltingNet = haltingAdd - haltingDed;

            const damageDed = Number(linkedTrip?.damageDeduction || 0);
            const otherDed = Number(linkedTrip?.otherDeduction || 0);
            const totalDeduction = damageDed + otherDed + haltingDed;

            if (linkedBill) {
              const billKey = String(linkedBill.id || linkedBill.billNo).trim();

              if (!billGroups[billKey]) {
                // 🔥 BILL AMOUNT WITHOUT GST (Subtotal use karo)
                let billAmtWithoutGST = 0;
                if (
                  linkedBill.subtotal !== undefined &&
                  linkedBill.subtotal !== null &&
                  linkedBill.subtotal !== ""
                ) {
                  billAmtWithoutGST = Number(linkedBill.subtotal || 0);
                } else if (Array.isArray(linkedBill.items)) {
                  billAmtWithoutGST = linkedBill.items.reduce(
                    (sum, it) => sum + Number(it.amount || 0),
                    0
                  );
                }

                billGroups[billKey] = {
                  biltyNos: [],
                  billNo: linkedBill.billNo || "-",
                  partyName: linkedBill.partyName || bilty.consignor || "-",
                  truckNos: [],
                  fromToList: [],
                  billAmount: billAmtWithoutGST,
                  bkgAmount: 0,
                  halting: 0,
                  deduction: 0,
                  hasBill: true,
                };
              }

              const group = billGroups[billKey];

              // Bilty No add karo (duplicate na ho)
              if (bilty.bilty && !group.biltyNos.includes(bilty.bilty)) {
                group.biltyNos.push(bilty.bilty);
              }

              // Truck No add karo
              const truck = linkedTrip?.vehicleNo || bilty.vehicle || "";
              if (truck && !group.truckNos.includes(truck)) {
                group.truckNos.push(truck);
              }

              // Route add karo
              const route = `${bilty.pickup || "-"} → ${bilty.delivery || "-"}`;
              if (!group.fromToList.includes(route)) {
                group.fromToList.push(route);
              }

              // Amounts add karo
              group.bkgAmount += bkgAmount;
              group.halting += haltingNet;
              group.deduction += totalDeduction;
            } else {
              // Bill nahi bana to alag row
              noBillRows.push({
                biltyNos: [bilty.bilty],
                billNo: "-",
                partyName: bilty.consignor || "-",
                truckNos: [linkedTrip?.vehicleNo || bilty.vehicle || "-"],
                fromToList: [
                  `${bilty.pickup || "-"} → ${bilty.delivery || "-"}`,
                ],
                billAmount: 0,
                bkgAmount,
                halting: haltingNet,
                deduction: totalDeduction,
                hasBill: false,
              });
            }
          });

          // Final rows banao
          const rows = [
            ...Object.values(billGroups).map((g) => ({
              ...g,
              biltyNo: g.biltyNos.join(", "),
              truckNo: g.truckNos.join(", "),
              from: g.fromToList.join(" | "),
              to: "",
              diff: g.billAmount - g.bkgAmount,
            })),
            ...noBillRows.map((g) => ({
              ...g,
              biltyNo: g.biltyNos.join(", "),
              truckNo: g.truckNos.join(", "),
              from: g.fromToList.join(" | "),
              to: "",
              diff: 0 - g.bkgAmount,
            })),
          ];
          
          // 3. Grand totals
          const grandBill = rows.reduce((s, r) => s + r.billAmount, 0);
          const grandBkg = rows.reduce((s, r) => s + r.bkgAmount, 0);
          const grandDiff = rows.reduce((s, r) => s + r.diff, 0);
          const grandHalting = rows.reduce((s, r) => s + r.halting, 0);
          const grandDeduction = rows.reduce((s, r) => s + r.deduction, 0);

          // 4. Excel Export
          const exportToExcel = () => {
            const excelData = rows.map((r, i) => ({
              "Sr No": i + 1,
              "Bilty No": r.biltyNo,
              "Bill No": r.billNo,
              "Party Name": r.partyName,
              "Truck No": r.truckNo,
              From: r.from,
              To: r.to,
              "Bill Amt (Without GST)": r.billAmount,
              "BKG Amount (₹)": r.bkgAmount,
              "Difference (₹)": r.diff,
              "Halting (₹)": r.halting,
              "Deduction (₹)": r.deduction,
            }));

            const ws = XLSX.utils.json_to_sheet(excelData);
            const wb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(wb, ws, "Bill vs Booking");
            XLSX.writeFile(wb, `Bill_Vs_Booking_${new Date().toISOString().slice(0, 10)}.xlsx`);
          };

          // 5. Print
          const printReport = () => {
            if (rows.length === 0) {
              alert("❌ No data to print!");
              return;
            }

            const printWindow = window.open("", "_blank", "width=1200,height=800");
            if (!printWindow) {
              alert("Popup blocked! Please allow popups.");
              return;
            }

            const html = `
              <html>
                <head>
                  <title>Bill vs Booking Report</title>
                  <style>
                    body { font-family: Arial, sans-serif; margin: 20px; }
                    h2 { text-align: center; margin-bottom: 5px; }
                    p.sub { text-align: center; color: #666; margin-top: 0; font-size: 12px; }
                    table { width: 100%; border-collapse: collapse; margin-top: 15px; }
                    th, td { border: 1px solid #333; padding: 6px 8px; font-size: 11px; }
                    th { background: #102a43; color: white; text-align: center; }
                    td { text-align: left; }
                    td.num { text-align: right; font-weight: bold; }
                    .pos { color: #c62828; }
                    .neg { color: #d97706; }
                    .zero { color: #16855b; }
                    tr:nth-child(even) { background: #f5f7fa; }
                    tfoot td { background: #102a43; color: white; font-weight: bold; }
                  </style>
                </head>
                <body>
                  <h2>⚖️ Bill vs Booking Report</h2>
                  <p class="sub">Total Records: ${rows.length} | Printed: ${new Date().toLocaleString()}</p>
                  <table>
                    <thead>
                      <tr>
                        <th>#</th><th>Bilty No</th><th>Bill No</th><th>Party Name</th><th>Truck No</th>
                        <th>From</th><th>To</th><th>Bill Amount</th><th>BKG Amount</th>
                        <th>Difference</th><th>Halting</th><th>Deduction</th>
                      </tr>
                    </thead>
                    <tbody>
                      ${rows.map((r, i) => `
                        <tr>
                          <td>${i + 1}</td><td>${r.biltyNo}</td><td>${r.billNo}</td><td>${r.partyName}</td>
                          <td>${r.truckNo}</td><td>${r.from}</td><td>${r.to}</td>
                          <td class="num">₹${money(r.billAmount)}</td>
                          <td class="num">₹${money(r.bkgAmount)}</td>
                          <td class="num ${r.diff === 0 ? "zero" : r.diff > 0 ? "pos" : "neg"}">${
                            r.diff === 0 ? "₹0" : `${r.diff > 0 ? "+" : "-"}₹${money(Math.abs(r.diff))}`
                          }</td>
                          <td class="num">₹${money(r.halting)}</td>
                          <td class="num">₹${money(r.deduction)}</td>
                        </tr>
                      `).join("")}
                    </tbody>
                    <tfoot>
                      <tr>
                        <td colspan="7">GRAND TOTAL</td>
                        <td class="num">₹${money(grandBill)}</td>
                        <td class="num">₹${money(grandBkg)}</td>
                        <td class="num">${grandDiff === 0 ? "₹0" : `${grandDiff > 0 ? "+" : "-"}₹${money(Math.abs(grandDiff))}`}</td>
                        <td class="num">₹${money(grandHalting)}</td>
                        <td class="num">₹${money(grandDeduction)}</td>
                      </tr>
                    </tfoot>
                  </table>
                </body>
              </html>
            `;

            printWindow.document.write(html);
            printWindow.document.close();
            setTimeout(() => {
              printWindow.focus();
              printWindow.print();
            }, 500);
          };

          // 6. Render
          return (
            <div className="card" style={{ padding: '20px' }}>
              <div className="listHeader">
                <div>
                  <h2 style={{ color: '#6b21a8' }}>⚖️ Bill vs Booking Report</h2>
                  <p>Total Records: {rows.length}</p>
                </div>
                <div style={{ display: 'flex', gap: '10px' }}>
                  <button type="button" onClick={exportToExcel}
                    style={{ padding: '10px 20px', background: '#16855b', color: 'white', border: 'none', borderRadius: '6px', fontWeight: '700', cursor: 'pointer' }}>
                    📊 EXPORT EXCEL
                  </button>
                  <button type="button" onClick={printReport}
                    style={{ padding: '10px 20px', background: '#1769aa', color: 'white', border: 'none', borderRadius: '6px', fontWeight: '700', cursor: 'pointer' }}>
                    🖨️ PRINT
                  </button>
                </div>
              </div>

              <div className="tableWrapper" style={{ overflowX: 'auto' }}>
                <table style={{ minWidth: '1300px', fontSize: '12px' }}>
                  <thead>
                    <tr>
                      <th>#</th><th>Bilty No</th><th>Bill No</th><th>Party Name</th><th>Truck No</th>
                      <th>From</th><th>To</th>
                      <th style={{ textAlign: 'right' }}>Bill Amt (No GST)</th>
                      <th style={{ textAlign: 'right' }}>BKG Amount</th>
                      <th style={{ textAlign: 'right' }}>Difference</th>
                      <th style={{ textAlign: 'right' }}>Halting</th>
                      <th style={{ textAlign: 'right' }}>Deduction</th>
                    </tr>
                  </thead>
                  <tbody>
                    {rows.length === 0 ? (
                      <tr>
                        <td colSpan="12" style={{ textAlign: 'center', padding: '30px', color: '#666' }}>
                          📭 No records found. Apply filters to see data.
                        </td>
                      </tr>
                    ) : (
                      rows.map((r, i) => (
                        <tr key={i}>
                          <td style={{ textAlign: 'center' }}>{i + 1}</td>
                          <td><strong>{r.biltyNo}</strong></td>
                          <td>{r.hasBill ? <strong style={{ color: '#102a43' }}>{r.billNo}</strong> : <span style={{ color: '#999' }}>-</span>}</td>
                          <td>{r.partyName}</td>
                          <td>{r.truckNo}</td>
                          <td>{r.from}</td>
                          <td>{r.to}</td>
                          <td style={{ textAlign: 'right', fontWeight: 'bold' }}>
                            {r.hasBill ? `₹${money(r.billAmount)}` : '-'}
                          </td>
                          <td style={{ textAlign: 'right', fontWeight: 'bold', color: '#102a43' }}>
                            ₹{money(r.bkgAmount)}
                          </td>
                          <td style={{
                            textAlign: 'right', fontWeight: 'bold',
                            color: r.diff === 0 ? '#16855b' : r.diff > 0 ? '#c62828' : '#d97706'
                          }}>
                            {r.hasBill
                              ? r.diff === 0 ? '₹0' : `${r.diff > 0 ? '+' : '-'}₹${money(Math.abs(r.diff))}`
                              : '-'}
                          </td>
                          <td style={{ textAlign: 'right', color: r.halting !== 0 ? '#1769aa' : '#666' }}>
                            ₹{money(r.halting)}
                          </td>
                          <td style={{ textAlign: 'right', color: r.deduction !== 0 ? '#c62828' : '#666' }}>
                            ₹{money(r.deduction)}
                          </td>
                        </tr>
                      ))
                    )}
                  </tbody>
                  {rows.length > 0 && (
                    <tfoot>
                      <tr style={{ background: '#102a43', color: 'white', fontWeight: 'bold' }}>
                        <td colSpan="7" style={{ textAlign: 'right', padding: '10px' }}>GRAND TOTAL</td>
                        <td style={{ textAlign: 'right', padding: '10px' }}>₹{money(grandBill)}</td>
                        <td style={{ textAlign: 'right', padding: '10px' }}>₹{money(grandBkg)}</td>
                        <td style={{ textAlign: 'right', padding: '10px' }}>
                          {grandDiff === 0 ? '₹0' : `${grandDiff > 0 ? '+' : '-'}₹${money(Math.abs(grandDiff))}`}
                        </td>
                        <td style={{ textAlign: 'right', padding: '10px' }}>₹{money(grandHalting)}</td>
                        <td style={{ textAlign: 'right', padding: '10px' }}>₹{money(grandDeduction)}</td>
                      </tr>
                    </tfoot>
                  )}
                </table>
              </div>
            </div>
          );
        })()}

        {/* =====================================================
            OTHER REPORT TYPES - (Keep existing code here)
        ===================================================== */}

        {/* BILTY REPORT */}
        {reportType === "BILTY" && (
          <div className="card">
            <div className="listHeader">
              <div>
                <h2>🚚 Bilty Report</h2>
                <p>Total Bilty: {filteredBilties.length}</p>
              </div>
            </div>
            <div className="tableWrapper">
              <table>
                <thead>
                  <tr>
                    <th>Date</th>
                    <th>Bilty No.</th>
                    <th>Consignor</th>
                    <th>Consignee</th>
                    <th>From</th>
                    <th>To</th>
                    <th>Vehicle</th>
                    <th>Freight</th>
                    <th>Status</th>
                  </tr>
                </thead>
                <tbody>
                  {filteredBilties.map((item) => (
                    <tr key={item.id}>
                      <td>{formatDate(item.date)}</td>
                      <td><strong>{item.bilty}</strong></td>
                      <td>{item.consignor}</td>
                      <td>{item.consignee}</td>
                      <td>{item.pickup}</td>
                      <td>{item.delivery}</td>
                      <td>{item.vehicle}</td>
                      <td>₹{money(item.freight)}</td>
                      <td>{item.status}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {/* CUSTOMER REPORT */}
        {reportType === "CUSTOMER" && (
          <div className="card">
            <div className="listHeader">
              <div>
                <h2>👤 Customer Report</h2>
                <p>Customer wise Bilty Details</p>
              </div>
            </div>
            <div className="tableWrapper">
              <table>
                <thead>
                  <tr>
                    <th>Date</th>
                    <th>Bilty No.</th>
                    <th>Customer</th>
                    <th>Consignee</th>
                    <th>From</th>
                    <th>To</th>
                    <th>Freight</th>
                  </tr>
                </thead>
                <tbody>
                  {filteredBilties.filter((item) => {
                    if (!reportCustomer) return true;
                    const customer = String(reportCustomer).trim().toUpperCase();
                    return String(item.consignor || "").trim().toUpperCase() === customer ||
                           String(item.consignee || "").trim().toUpperCase() === customer;
                  }).map((item) => (
                    <tr key={item.id}>
                      <td>{formatDate(item.date)}</td>
                      <td><strong>{item.bilty}</strong></td>
                      <td>{item.consignor}</td>
                      <td>{item.consignee}</td>
                      <td>{item.pickup}</td>
                      <td>{item.delivery}</td>
                      <td>₹{money(item.freight)}</td>
                      <td>{item.ewayBillNo || "-"}</td>
                    <td>₹{money(item.materialValue)}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {/* BROKER REPORT */}
        {reportType === "BROKER" && (
          <div className="card">
            <div className="listHeader">
              <div>
                <h2>🤝 Broker Report</h2>
                <p>Broker wise Trip Details</p>
              </div>
            </div>
            <div className="tableWrapper">
              <table>
                <thead>
                  <tr>
                    <th>Date</th>
                    <th>Trip No.</th>
                    <th>Bilty No.</th>
                    <th>Broker</th>
                    <th>Vehicle</th>
                    <th>From</th>
                    <th>To</th>
                    <th>Lorry Hire</th>
                  </tr>
                </thead>
                <tbody>
                  {filteredTrips.filter((item) => {
                    if (!reportBroker) return true;
                    return String(item.brokerName || "").trim().toUpperCase() === String(reportBroker).trim().toUpperCase();
                  }).map((item) => (
                    <tr key={item.id}>
                      <td>{formatDate(item.tripDate)}</td>
                      <td><strong>{item.tripNo}</strong></td>
                      <td>{item.biltyNo}</td>
                      <td>{item.brokerName}</td>
                      <td>{item.vehicleNo}</td>
                      <td>{item.from}</td>
                      <td>{item.to}</td>
                      <td>₹{money(item.lorryFreight)}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {/* RECEIPT REPORT */}
        {reportType === "RECEIPT" && (
          <div className="card">
            <div className="listHeader">
              <div>
                <h2>💰 Money Receipt Report</h2>
                <p>Total Receipt: {filteredAccounts.filter(item => item.type === "RECEIPT").length}</p>
              </div>
            </div>
            <div className="tableWrapper">
              <table>
                <thead>
                  <tr>
                    <th>Date</th>
                    <th>Money Receipt No.</th>
                    <th>Customer</th>
                    <th>Payment Mode</th>
                    <th>Reference</th>
                    <th>Amount</th>
                  </tr>
                </thead>
                <tbody>
  {filteredAccounts.filter(item => item.type === "RECEIPT").map((item) => (
    <tr key={item.id}>
      <td>{formatDate(item.date)}</td>
      <td><strong>{item.money_receipt_no || item.moneyReceiptNo || "-"}</strong></td>
      <td>{item.party_name || item.partyName || "-"}</td>
      <td>{item.payment_mode || item.paymentMode || "-"}</td>
      <td>{item.reference_no || item.referenceNo || "-"}</td>
      <td>₹{money(item.amount)}</td>
    </tr>
  ))}
</tbody>
              </table>
            </div>
          </div>
        )}

        {/* LORRY REPORT */}
        {reportType === "LORRY" && (
          <div className="card">
            <div className="listHeader">
              <div>
                <h2>🚛 Lorry / Vehicle Report</h2>
                <p>Vehicle wise owner details</p>
              </div>
            </div>
            <div className="tableWrapper">
              <table>
                <thead>
                  <tr>
                    <th>Vehicle No.</th>
                    <th>Owner Name</th>
                    <th>Vehicle Type</th>
                    <th>Capacity</th>
                    <th>Driver</th>
                    <th>Driver Mobile</th>
                    <th>Status</th>
                  </tr>
                </thead>
                <tbody>
                  {filteredVehicles.map((item) => (
                    <tr key={item.id}>
                      <td><strong>{item.vehicleNo}</strong></td>
                      <td>{item.ownerName}</td>
                      <td>{item.vehicleType}</td>
                      <td>{item.capacity}</td>
                      <td>{item.driverName}</td>
                      <td>{item.driverMobile}</td>
                      <td><span className={item.status === "Active" ? "statusActive" : "statusInactive"}>{item.status}</span></td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}

     {/* ========================================================= */}
{/* CUSTOMER SUMMARY WITH MARGIN ANALYSIS & ALL DETAILS */}
{/* ========================================================= */}
{reportType === "CUSTOMER_SUMMARY" && (
  <div className="card">
    <div className="listHeader">
      <div>
        <h2 style={{ color: '#102a43' }}>📊 Customer Summary with Complete Details</h2>
        <p>
          {reportPeriod === "DAY" && "📅 Day Wise"}
          {reportPeriod === "MONTH" && "📆 Month Wise"}
          {reportPeriod === "YEAR" && "📅 Year Wise"}
          {reportPeriod === "CUSTOM" && "📅 Custom Date"}
          {reportFromDate && reportToDate && ` (${formatDate(reportFromDate)} to ${formatDate(reportToDate)})`}
        </p>
      </div>
    </div>

    <div className="tableWrapper" style={{ overflowX: 'auto' }}>
      <table style={{ minWidth: '1400px', fontSize: '12px' }}>
        <thead>
          <tr>
            <th style={{ textAlign: 'center', width: '5%' }}>#</th>
            <th style={{ textAlign: 'left', width: '12%' }}>Bilty No.</th>
            <th style={{ textAlign: 'left', width: '10%' }}>Date</th>
            <th style={{ textAlign: 'left', width: '12%' }}>Lorry No.</th>
            <th style={{ textAlign: 'left', width: '18%' }}>Party Name</th>
            <th style={{ textAlign: 'right', width: '10%' }}>Bill Amt (₹)</th>
            <th style={{ textAlign: 'right', width: '10%' }}>Lorry Hire (₹)</th>
            <th style={{ textAlign: 'right', width: '10%' }}>Advance (₹)</th>
            <th style={{ textAlign: 'right', width: '10%' }}>Balance (₹)</th>
            <th style={{ textAlign: 'right', width: '10%' }}>Halting (₹)</th>
            <th style={{ textAlign: 'center', width: '8%' }}>Balance Paid</th>
            <th style={{ textAlign: 'right', width: '10%' }}>Deduction (₹)</th>
            <th style={{ textAlign: 'right', width: '10%' }}>Margin (₹)</th>
            <th style={{ textAlign: 'right', width: '10%' }}>Margin %</th>
          </tr>
        </thead>
        <tbody>
          {(() => {
            // =============================================
            // 1. FILTER BILTIES BY DATE
            // =============================================
            let filteredBiltiesForSummary = bilties.filter((item) => {
              if (reportFromDate && item.date < reportFromDate) return false;
              if (reportToDate && item.date > reportToDate) return false;
              
              if (reportPeriod === "MONTH" && reportFromDate) {
                const itemMonth = item.date?.slice(0, 7);
                const filterMonth = reportFromDate.slice(0, 7);
                if (itemMonth !== filterMonth) return false;
              }
              if (reportPeriod === "YEAR" && reportFromDate) {
                const itemYear = item.date?.slice(0, 4);
                const filterYear = reportFromDate.slice(0, 4);
                if (itemYear !== filterYear) return false;
              }
              return true;
            });

            // =============================================
            // 2. GROUP BY CUSTOMER (Consignor)
            // =============================================
            const customerMap = new Map();

            filteredBiltiesForSummary.forEach((bilty) => {
              const customerName = bilty.consignor || "Unknown";
              
              if (!customerMap.has(customerName)) {
                customerMap.set(customerName, {
  customer: customerName,
  bilties: [],
  totalBookingFreight: 0,
  totalLorryHire: 0,
  totalAdvance: 0,
  totalHalting: 0,
  totalDeduction: 0,
  totalMargin: 0,
  totalChallanDeduction: 0,   // 🔥 NAYA
  count: 0
});
              }
              
              const customerData = customerMap.get(customerName);
              
              // Find trip for this bilty
              const trip = trips.find((t) => String(t.biltyId) === String(bilty.id));
              
              // Calculate values
              const bookingFreight = Number(bilty.freight || 0);
              const lorryHire = trip ? Number(trip.lorryFreight || 0) : 0;
              const advance = trip ? Number(trip.advance || 0) : 0;
              
              // HALTING = Halting Addition - Halting Deduction
              const haltingAddition = trip ? Number(trip.haltingAddition || 0) : 0;
              const haltingDeduction = trip ? Number(trip.haltingDeduction || 0) : 0;
              const haltingNet = haltingAddition - haltingDeduction;
              
              // OTHER = Other Addition (Commission - NOT added to margin)
              const otherAddition = trip ? Number(trip.otherAddition || 0) : 0;
              
              // DEDUCTION = Damage Deduction + Other Deduction + Halting Deduction
              const damageDeduction = trip ? Number(trip.damageDeduction || 0) : 0;
              const otherDeduction = trip ? Number(trip.otherDeduction || 0) : 0;
              const totalDeduction = damageDeduction + otherDeduction + haltingDeduction;
              
              // CORRECTED LORRY HIRE = Original Lorry Hire + Halting Net + Other Addition (Commission)
              // Other Addition (Commission) is added to Lorry Hire but NOT to Margin
              const correctedLorryHire = lorryHire + haltingNet + otherAddition;
              
              // 🔥 Challan & Bilty Deduction (LHB entry se)
const challanBiltyDeduction = trip ? Number(trip.lhbOther || 0) : 0;

              // Balance = Corrected Lorry Hire - Advance
              const balance = correctedLorryHire - advance;
              
              // 🔥 MARGIN = Booking - Corrected Lorry Hire + Challan Deduction
// Challan Deduction aapki company ka profit badhata hai
const margin = bookingFreight - correctedLorryHire 

              // Check if balance is paid (from LHB records)
              const lhbCash = trip ? Number(trip.lhbCash || 0) : 0;
              const lhbBank = trip ? Number(trip.lhbBank || 0) : 0;
              const lhbOther = trip ? Number(trip.lhbOther || 0) : 0;
              const totalPaid = lhbCash + lhbBank + lhbOther;
              const balancePaid = totalPaid >= balance && balance > 0 ? "✅ YES" : balance <= 0 ? "✅ YES" : "⏳ NO";
              
              // Margin %
              const marginPercent = bookingFreight > 0 ? (margin / bookingFreight) * 100 : 0;
              
              customerData.bilties.push({
                bilty: bilty,
                trip: trip,
                bookingFreight: bookingFreight,
                lorryHire: lorryHire,
                correctedLorryHire: correctedLorryHire,
                advance: advance,
                  challanBiltyDeduction: challanBiltyDeduction,
                balance: balance,
                haltingNet: haltingNet,
                haltingAddition: haltingAddition,
                haltingDeduction: haltingDeduction,
                otherAddition: otherAddition,
                totalDeduction: totalDeduction,
                damageDeduction: damageDeduction,
                otherDeduction: otherDeduction,
                margin: margin,
                marginPercent: marginPercent,
                balancePaid: balancePaid,
                totalPaid: totalPaid,
                vehicleNo: trip?.vehicleNo || bilty.vehicle || "-",
                status: trip?.status || bilty.status || "Booked"
              });
              
              customerData.totalBookingFreight += bookingFreight;
              customerData.totalLorryHire += correctedLorryHire; // Use corrected Lorry Hire
              customerData.totalAdvance += advance;
              if (!customerData.totalChallanDeduction) customerData.totalChallanDeduction = 0;
customerData.totalChallanDeduction += challanBiltyDeduction;
              customerData.totalHalting += haltingNet;
              customerData.totalDeduction += totalDeduction;
              customerData.totalMargin += margin;
              customerData.count += 1;
            });

            // =============================================
            // 3. CONVERT MAP TO ARRAY
            // =============================================
            const customerSummary = Array.from(customerMap.values())
              .filter(item => item.count > 0)
              .sort((a, b) => b.totalBookingFreight - a.totalBookingFreight);

            // =============================================
            // 4. GRAND TOTALS
            // =============================================
            const grandTotalBooking = customerSummary.reduce((sum, item) => sum + item.totalBookingFreight, 0);
            const grandTotalHire = customerSummary.reduce((sum, item) => sum + item.totalLorryHire, 0);
            const grandTotalAdvance = customerSummary.reduce((sum, item) => sum + item.totalAdvance, 0);
            const grandTotalHalting = customerSummary.reduce((sum, item) => sum + item.totalHalting, 0);
            const grandTotalDeduction = customerSummary.reduce((sum, item) => sum + item.totalDeduction, 0);
            const grandTotalMargin = grandTotalBooking - grandTotalHire;
            const grandMarginPercent = grandTotalBooking > 0 ? (grandTotalMargin / grandTotalBooking) * 100 : 0;

            // =============================================
            // 5. RENDER
            // =============================================
            let srNo = 0;

            if (customerSummary.length === 0) {
              return (
                <tr>
                  <td colSpan="14" style={{ textAlign: 'center', padding: '40px' }}>
                    <h3 style={{ color: '#666' }}>📭 No data found</h3>
                    <p style={{ color: '#999' }}>No bilties found with current filters.</p>
                  </td>
                </tr>
              );
            }

            return customerSummary.map((item) => {
              srNo++;
              const marginPercent = item.totalBookingFreight > 0 
                ? (item.totalMargin / item.totalBookingFreight) * 100 
                : 0;

              // Check if all balances are paid for this customer
              const allPaid = item.bilties.every(b => b.balancePaid === "✅ YES");

              return (
                <React.Fragment key={item.customer}>
                  {/* Customer Header Row */}
                  <tr style={{ background: allPaid ? '#e8f5e9' : '#fff8e1', fontWeight: 'bold' }}>
                    <td colSpan="5" style={{ fontSize: '14px', color: '#102a43' }}>
                      👤 {item.customer} ({item.count} Bilt{item.count > 1 ? 'ies' : 'y'})
                      {allPaid ? ' ✅ All Paid' : ''}
                    </td>
                    <td style={{ textAlign: 'right', fontSize: '14px', fontWeight: 'bold' }}>₹{money(item.totalBookingFreight)}</td>
                    <td style={{ textAlign: 'right', fontSize: '14px', fontWeight: 'bold' }}>₹{money(item.totalLorryHire)}</td>
                    <td style={{ textAlign: 'right', fontSize: '14px', fontWeight: 'bold' }}>₹{money(item.totalAdvance)}</td>
                    <td style={{ textAlign: 'right', fontSize: '14px', fontWeight: 'bold' }}>₹{money(item.totalLorryHire - item.totalAdvance)}</td>
                    <td style={{ textAlign: 'right', fontSize: '14px', fontWeight: 'bold' }}>₹{money(item.totalHalting)}</td>
                    <td style={{ textAlign: 'center', fontSize: '13px' }}>
                      <span className={allPaid ? "statusActive" : "statusInactive"}>
                        {allPaid ? "✅ YES" : "⏳ PARTIAL"}
                      </span>
                    </td>
                    <td style={{ textAlign: 'right', fontSize: '14px', fontWeight: 'bold' }}>₹{money(item.totalDeduction)}</td>
                    <td style={{ textAlign: 'right', fontSize: '14px', fontWeight: 'bold', color: item.totalMargin < 0 ? '#c62828' : '#16855b' }}>
                      ₹{money(item.totalMargin)}
                    </td>
                    <td style={{ textAlign: 'right', fontSize: '14px', fontWeight: 'bold', color: marginPercent < 0 ? '#c62828' : '#16855b' }}>
                      {marginPercent.toFixed(2)}%
                    </td>
                  </tr>

                  {/* Individual Bilty Rows */}
                  {item.bilties.map((biltyItem, index) => {
                    const biltyMarginPercent = biltyItem.bookingFreight > 0 
                      ? (biltyItem.margin / biltyItem.bookingFreight) * 100 
                      : 0;
                    
                    return (
                      <tr key={`${item.customer}-${index}`} style={{ fontSize: '12px' }}>
                        <td style={{ textAlign: 'center' }}>{srNo}.{index + 1}</td>
                        <td><strong>{biltyItem.bilty.bilty || "-"}</strong></td>
                        <td>{formatDate(biltyItem.bilty.date)}</td>
                        <td>{biltyItem.vehicleNo}</td>
                        <td>{biltyItem.bilty.consignor || "-"}</td>
                        <td style={{ textAlign: 'right' }}>₹{money(biltyItem.bookingFreight)}</td>
                        <td style={{ textAlign: 'right', fontWeight: 'bold', color: biltyItem.correctedLorryHire !== biltyItem.lorryHire ? '#1769aa' : '#102a43' }}>
                          ₹{money(biltyItem.correctedLorryHire)}
                          {biltyItem.otherAddition > 0 && <span style={{ fontSize: '9px', color: '#1769aa' }}> *</span>}
                        </td>
                        <td style={{ textAlign: 'right' }}>₹{money(biltyItem.advance)}</td>
                        <td style={{ textAlign: 'right', fontWeight: 'bold', color: biltyItem.balance < 0 ? '#c62828' : '#16855b' }}>
                          ₹{money(biltyItem.balance)}
                        </td>
                        <td style={{ textAlign: 'right', color: biltyItem.haltingNet !== 0 ? '#1769aa' : '#666' }}>
                          ₹{money(biltyItem.haltingNet)}
                        </td>
                        <td style={{ textAlign: 'center' }}>
                          <span className={biltyItem.balancePaid === "✅ YES" ? "statusActive" : "statusInactive"}>
                            {biltyItem.balancePaid}
                          </span>
                        </td>
                        <td style={{ textAlign: 'right' }}>₹{money(biltyItem.totalDeduction)}</td>
                        <td style={{ textAlign: 'right', fontWeight: 'bold', color: biltyItem.margin < 0 ? '#c62828' : '#16855b' }}>
                          ₹{money(biltyItem.margin)}
                        </td>
                        <td style={{ textAlign: 'right', fontWeight: 'bold', color: biltyItem.margin < 0 ? '#c62828' : '#16855b' }}>
                          {biltyMarginPercent.toFixed(2)}%
                        </td>
                      </tr>
                    );
                  })}
                </React.Fragment>
              );
            });
          })()}
        </tbody>

        {/* =====================================================
            GRAND TOTAL FOOTER
        ===================================================== */}
        {(() => {
          const customerSummary = Array.from(
            new Map(
              bilties
                .filter((item) => {
                  if (reportFromDate && item.date < reportFromDate) return false;
                  if (reportToDate && item.date > reportToDate) return false;
                  return true;
                })
                .map((b) => [b.consignor, b])
            ).values()
          ).map((b) => ({
            customer: b.consignor || "Unknown",
            totalBookingFreight: bilties
              .filter((item) => item.consignor === b.consignor)
              .reduce((sum, item) => sum + Number(item.freight || 0), 0),
            totalLorryHire: bilties
              .filter((item) => item.consignor === b.consignor)
              .reduce((sum, item) => {
                const trip = trips.find((t) => String(t.biltyId) === String(item.id));
                if (!trip) return sum;
                const lorryHire = Number(trip.lorryFreight || 0);
                const haltingNet = Number(trip.haltingAddition || 0) - Number(trip.haltingDeduction || 0);
                const otherAddition = Number(trip.otherAddition || 0);
                return sum + lorryHire + haltingNet + otherAddition;
              }, 0),
            totalAdvance: bilties
              .filter((item) => item.consignor === b.consignor)
              .reduce((sum, item) => {
                const trip = trips.find((t) => String(t.biltyId) === String(item.id));
                return sum + Number(trip?.advance || 0);
              }, 0),
            totalHalting: bilties
              .filter((item) => item.consignor === b.consignor)
              .reduce((sum, item) => {
                const trip = trips.find((t) => String(t.biltyId) === String(item.id));
                if (!trip) return sum;
                return sum + Number(trip.haltingAddition || 0) - Number(trip.haltingDeduction || 0);
              }, 0),
            totalDeduction: bilties
              .filter((item) => item.consignor === b.consignor)
              .reduce((sum, item) => {
                const trip = trips.find((t) => String(t.biltyId) === String(item.id));
                if (!trip) return sum;
                return sum + Number(trip.damageDeduction || 0) + Number(trip.otherDeduction || 0) + Number(trip.haltingDeduction || 0);
              }, 0)
          }));

          const grandBooking = customerSummary.reduce((sum, item) => sum + item.totalBookingFreight, 0);
          const grandHire = customerSummary.reduce((sum, item) => sum + item.totalLorryHire, 0);
          const grandAdvance = customerSummary.reduce((sum, item) => sum + item.totalAdvance, 0);
          const grandHalting = customerSummary.reduce((sum, item) => sum + item.totalHalting, 0);
          const grandDeduction = customerSummary.reduce((sum, item) => sum + item.totalDeduction, 0);
          const grandMargin = grandBooking - grandHire;
          const grandPercent = grandBooking > 0 ? (grandMargin / grandBooking) * 100 : 0;

          if (grandBooking === 0) return null;

          return (
            <tfoot>
              <tr style={{ background: '#102a43', color: 'white', fontWeight: 'bold', fontSize: '14px' }}>
                <td colSpan="5" style={{ textAlign: 'right', color: 'white' }}>
                  GRAND TOTAL ({customerSummary.length} Customers)
                </td>
                <td style={{ textAlign: 'right', color: 'white' }}>₹{money(grandBooking)}</td>
                <td style={{ textAlign: 'right', color: '#c8e6c9' }}>₹{money(grandHire)}</td>
                <td style={{ textAlign: 'right', color: 'white' }}>₹{money(grandAdvance)}</td>
                <td style={{ textAlign: 'right', color: '#c8e6c9' }}>₹{money(grandHire - grandAdvance)}</td>
                <td style={{ textAlign: 'right', color: '#c8e6c9' }}>₹{money(grandHalting)}</td>
                <td style={{ textAlign: 'center', color: 'white' }}>-</td>
                <td style={{ textAlign: 'right', color: '#c8e6c9' }}>₹{money(grandDeduction)}</td>
                <td style={{ textAlign: 'right', color: grandMargin < 0 ? '#ffcdd2' : '#c8e6c9', fontWeight: 'bold' }}>
                  ₹{money(grandMargin)}
                </td>
                <td style={{ textAlign: 'right', color: grandMargin < 0 ? '#ffcdd2' : '#c8e6c9', fontWeight: 'bold' }}>
                  {grandPercent.toFixed(2)}%
                </td>
              </tr>
            </tfoot>
          );
        })()}
      </table>
    </div>

    {/* =====================================================
        LEGEND
    ===================================================== */}
    {(() => {
      const hasData = bilties.some((item) => {
        if (reportFromDate && item.date < reportFromDate) return false;
        if (reportToDate && item.date > reportToDate) return false;
        return true;
      });
      
      if (!hasData) return null;
      
      return (
        <div style={{ 
          marginTop: '15px', 
          padding: '12px 16px', 
          background: '#f8fafc', 
          borderRadius: '8px',
          fontSize: '11px',
          color: '#666',
          display: 'flex',
          gap: '20px',
          flexWrap: 'wrap',
          border: '1px solid #e5e7eb'
        }}>
          <div>
            <span style={{ fontWeight: 'bold' }}>📌 Legend:</span>
          </div>
          <div>
            <span style={{ color: '#16855b' }}>● Green</span>
            <span style={{ color: '#c62828', marginLeft: '12px' }}>● Red</span>
            <span style={{ color: '#1769aa', marginLeft: '12px' }}>● Adjusted</span>
          </div>
          <div>
            <span style={{ fontWeight: 'bold' }}>* Lorry Hire:</span>
            <span style={{ marginLeft: '5px' }}>Includes Halting + Other Addition (Commission)</span>
          </div>
          <div>
            <span style={{ fontWeight: 'bold' }}>Balance Paid:</span>
            <span style={{ marginLeft: '5px' }}>✅ YES = Fully Paid | ⏳ NO = Pending</span>
          </div>
          <div>
            <span style={{ fontWeight: 'bold' }}>Margin:</span>
            <span style={{ marginLeft: '5px' }}>Green = Profit | Red = Loss</span>
          </div>
        </div>
      );
    })()}
  </div>
)}

{/* TRIP REPORT - WITH MONTH WISE GROUPING */}
{reportType === "TRIP" && (
  <div className="card">
    <div className="listHeader">
      <div>
        <h2>📦 Complete Trip Report</h2>
        <p>
          Total Trips: {filteredTrips.length} 
          {reportFromDate && reportToDate && ` | Period: ${formatDate(reportFromDate)} to ${formatDate(reportToDate)}`}
        </p>
      </div>
    </div>
    
    {(() => {
      // 🔥 MONTH WISE GROUP KARO
      const groupedByMonth = filteredTrips.reduce((acc, trip) => {
        const tripDate = trip.tripDate || "";
        const monthKey = tripDate.slice(0, 7); // YYYY-MM
        
        if (!acc[monthKey]) {
          acc[monthKey] = [];
        }
        acc[monthKey].push(trip);
        return acc;
      }, {});
      
      // 🔥 MONTHS KO SORT KARO (latest pehle)
      const sortedMonths = Object.keys(groupedByMonth).sort((a, b) => b.localeCompare(a));
      
      // 🔥 MONTH NAME NIKALO
      const getMonthName = (monthKey) => {
        if (!monthKey) return "Unknown";
        const [year, month] = monthKey.split("-");
        const monthNames = ["January", "February", "March", "April", "May", "June", 
                           "July", "August", "September", "October", "November", "December"];
        const monthIndex = parseInt(month, 10) - 1;
        return `${monthNames[monthIndex]} ${year}`;
      };
      
      // 🔥 GRAND TOTAL CALCULATE KARO
      const grandTotal = {
        booking: 0, hire: 0, advance: 0, balance: 0,
        halting: 0, damage: 0, other: 0, finalHire: 0,
        challan: 0, margin: 0
      };
      
      filteredTrips.forEach((item) => {
        const bookingFreight = Number(item.bookingFreight || 0);
        const lorryHire = Number(item.lorryFreight || 0);
        const advance = Number(item.advance || 0);
const challanBiltyDeduction = Number(item.lhbOther || 0);
        
        const haltingAddition = Number(item.haltingAddition || 0);
        const haltingDeduction = Number(item.haltingDeduction || 0);
        const damageAddition = Number(item.damageAddition || 0);
        const damageDeduction = Number(item.damageDeduction || 0);
        const otherAddition = Number(item.otherAddition || 0);
        const otherDeduction = Number(item.otherDeduction || 0);
        
        const totalAdditions = haltingAddition + damageAddition + otherAddition;
        const totalDeductions = haltingDeduction + damageDeduction + otherDeduction;
        const finalHire = lorryHire + totalAdditions - totalDeductions;
        const balance = finalHire - advance;
        const margin = bookingFreight - lorryHire 
        
        grandTotal.booking += bookingFreight;
        grandTotal.hire += lorryHire;
        grandTotal.advance += advance;
        grandTotal.balance += balance;
        grandTotal.halting += (haltingAddition - haltingDeduction);
        grandTotal.damage += (damageAddition - damageDeduction);
        grandTotal.other += (otherAddition - otherDeduction);
        grandTotal.finalHire += finalHire;
        grandTotal.challan += challanBiltyDeduction;
        grandTotal.margin += margin;
      });
      
      if (filteredTrips.length === 0) {
        return (
          <div className="empty" style={{ padding: '40px', textAlign: 'center' }}>
            <h3>📭 No Trip found with current filters</h3>
          </div>
        );
      }
      
      return (
        <>
          <div className="tableWrapper" style={{ overflowX: 'auto' }}>
            <table style={{ minWidth: '1200px', fontSize: '12px' }}>
              <thead>
                <tr>
                  <th>Date</th>
                  <th>Trip No.</th>
                  <th>Bilty No.</th>
                  <th>Bill No.</th>
                  <th>Vehicle</th>
                  <th>Driver</th>
                  <th>Broker</th>
                  <th>From</th>
                  <th>To</th>
                  <th style={{ textAlign: 'right' }}>Booking Freight (₹)</th>
                  <th style={{ textAlign: 'right' }}>Lorry Hire (₹)</th>
                  <th style={{ textAlign: 'right' }}>Halting (+/-)</th>
                  <th style={{ textAlign: 'right' }}>Damage (+/-)</th>
                  <th style={{ textAlign: 'right' }}>Other (+/-)</th>
                  <th style={{ textAlign: 'right' }}>Final Hire (₹)</th>
                  <th style={{ textAlign: 'right' }}>Advance (₹)</th>
                  <th style={{ textAlign: 'right' }}>Balance (₹)</th>
                  <th style={{ textAlign: 'right' }}>Challan Deduction (₹)</th>
                  <th style={{ textAlign: 'right' }}>Margin (₹)</th>
                  <th style={{ textAlign: 'right' }}>Margin %</th>
                  <th>Status</th>
                </tr>
              </thead>
              <tbody>
                {sortedMonths.map((monthKey) => {
                  const monthTrips = groupedByMonth[monthKey];
                  const monthName = getMonthName(monthKey);
                  
                  // 🔥 MONTH TOTALS
                  let monthTotal = {
                    booking: 0, hire: 0, advance: 0, balance: 0,
                    halting: 0, damage: 0, other: 0, finalHire: 0,
                    challan: 0, margin: 0
                  };
                  
                  monthTrips.forEach((item) => {
                    const bookingFreight = Number(item.bookingFreight || 0);
                    const lorryHire = Number(item.lorryFreight || 0);
                    const advance = Number(item.advance || 0);
                    const challanBiltyDeduction = Number(item.challanBiltyDeduction || item.lhbOther || 0);
                    
                    const haltingAddition = Number(item.haltingAddition || 0);
                    const haltingDeduction = Number(item.haltingDeduction || 0);
                    const damageAddition = Number(item.damageAddition || 0);
                    const damageDeduction = Number(item.damageDeduction || 0);
                    const otherAddition = Number(item.otherAddition || 0);
                    const otherDeduction = Number(item.otherDeduction || 0);
                    
                    const totalAdditions = haltingAddition + damageAddition + otherAddition;
                    const totalDeductions = haltingDeduction + damageDeduction + otherDeduction;
                    const finalHire = lorryHire + totalAdditions - totalDeductions;
                    const balance = finalHire - advance;
                    const margin = bookingFreight - lorryHire 
                    
                    monthTotal.booking += bookingFreight;
                    monthTotal.hire += lorryHire;
                    monthTotal.advance += advance;
                    monthTotal.balance += balance;
                    monthTotal.halting += (haltingAddition - haltingDeduction);
                    monthTotal.damage += (damageAddition - damageDeduction);
                    monthTotal.other += (otherAddition - otherDeduction);
                    monthTotal.finalHire += finalHire;
                    monthTotal.challan += challanBiltyDeduction;
                    monthTotal.margin += margin;
                  });
                  
                  const monthMarginPercent = monthTotal.booking > 0 
                    ? (monthTotal.margin / monthTotal.booking) * 100 
                    : 0;
                  
                  return (
                    <React.Fragment key={monthKey}>
                      {/* 🔥 MONTH HEADER ROW */}
                      <tr style={{ 
                        background: 'linear-gradient(135deg, #102a43 0%, #1a3a5c 100%)', 
                        color: 'white',
                        fontWeight: 'bold'
                      }}>
                        <td colSpan="21" style={{ 
                          padding: '12px 15px', 
                          fontSize: '14px',
                          color: 'white',
                          letterSpacing: '0.5px'
                        }}>
                          📅 {monthName} ({monthTrips.length} Trip{monthTrips.length > 1 ? 's' : ''})
                        </td>
                      </tr>
                      
                      {/* 🔥 TRIPS OF THIS MONTH */}
                      {monthTrips.map((item) => {
  // 🔥 GROUPED TOTALS USE KARO
  const bookingFreight = Number(item._totalBookingFreight || item.bookingFreight || 0);
  const lorryHire = Number(item._totalLorryFreight || item.lorryFreight || 0);
  const advance = Number(item._totalAdvance || item.advance || 0);
  const challanBiltyDeduction = Number(item._totalChallanDeduction || 0);
  
  const haltingAddition = Number(item._totalHaltingAddition || 0);
  const haltingDeduction = Number(item._totalHaltingDeduction || 0);
  const damageAddition = Number(item._totalDamageAddition || 0);
  const damageDeduction = Number(item._totalDamageDeduction || 0);
  const otherAddition = Number(item._totalOtherAddition || 0);
  const otherDeduction = Number(item._totalOtherDeduction || 0);
                        
                        const haltingNet = haltingAddition - haltingDeduction;
                        const damageNet = damageAddition - damageDeduction;
                        const otherNet = otherAddition - otherDeduction;
                        
                        const totalAdditions = haltingAddition + damageAddition + otherAddition;
                        const totalDeductions = haltingDeduction + damageDeduction + otherDeduction;
                        const finalHire = lorryHire + totalAdditions - totalDeductions;
                        const balance = finalHire - advance;
                        const margin = bookingFreight - lorryHire 
                        const marginPercent = bookingFreight > 0 ? (margin / bookingFreight) * 100 : 0;
                        
                        const hasAdjustments = (haltingNet !== 0 || damageNet !== 0 || otherNet !== 0);
                        
                        return (
                          <tr key={item.id} style={hasAdjustments ? { background: '#f0f8ff' } : {}}>
                            <td>{formatDate(item.tripDate)}</td>
                            <td><strong>{item.tripNo}</strong></td>
                            <td>
  {item._allBiltyNos && item._allBiltyNos.length > 0 ? (
    <div>
      {item._allBiltyNos.map((bNo, idx) => (
        <div key={idx} style={{ fontSize: '11px', lineHeight: '1.4', fontWeight: 'bold' }}>
          • {bNo}
        </div>
      ))}
    </div>
  ) : (
    item.biltyNo || "-"
  )}
</td>
{/* 🔥 Bill Number Column - Multiple Bilty का Same Bill */}
<td>
  {(() => {
    // Saari bilties ke liye same bill dhundho
    const biltyList = item._allBiltyNos && item._allBiltyNos.length > 0 
      ? item._allBiltyNos 
      : [item.biltyNo];
    
    // Unique bill numbers nikalo
    const uniqueBills = [...new Set(
      biltyList
        .map(bNo => getBillNumberForBilty(bNo))
        .filter(bNo => bNo && bNo !== "-")
    )];
    
    // अगर कोई bill नहीं मिला
    if (uniqueBills.length === 0) {
      return <span style={{ color: '#999', fontSize: '11px' }}>-</span>;
    }
    
    // एक या उससे ज़्यादा unique bills
    return (
      <div>
        {uniqueBills.map((billNo, idx) => (
          <div 
            key={idx} 
            style={{ 
              fontSize: '11px', 
              lineHeight: '1.4',
              color: '#16855b',
              fontWeight: 'bold',
              background: '#e8f5e9',
              padding: '2px 6px',
              borderRadius: '4px',
              marginBottom: '2px',
              display: 'inline-block'
            }}
          >
            🧾 {billNo}
          </div>
        ))}
      </div>
    );
  })()}
</td>
                            <td>{item.vehicleNo}</td>
                            <td>{item.driverName}</td>
                            <td>{item.brokerName || "-"}</td>
                            <td>{item.from}</td>
                            <td>{item.to}</td>
                            <td style={{ textAlign: 'right', fontWeight: 'bold' }}>₹{money(bookingFreight)}</td>
                            <td style={{ textAlign: 'right' }}>₹{money(lorryHire)}</td>
                            <td style={{ textAlign: 'right', color: haltingNet > 0 ? '#16855b' : haltingNet < 0 ? '#c62828' : '#666' }}>
                              {haltingNet !== 0 ? `₹${money(haltingNet)}` : '-'}
                            </td>
                            <td style={{ textAlign: 'right', color: damageNet > 0 ? '#16855b' : damageNet < 0 ? '#c62828' : '#666' }}>
                              {damageNet !== 0 ? `₹${money(damageNet)}` : '-'}
                            </td>
                            <td style={{ textAlign: 'right', color: otherNet > 0 ? '#16855b' : otherNet < 0 ? '#c62828' : '#666' }}>
                              {otherNet !== 0 ? `₹${money(otherNet)}` : '-'}
                            </td>
                            <td style={{ textAlign: 'right', fontWeight: 'bold', color: finalHire !== lorryHire ? '#1769aa' : '#102a43' }}>
                              ₹{money(finalHire)}
                            </td>
                            <td style={{ textAlign: 'right' }}>₹{money(advance)}</td>
                            <td style={{ textAlign: 'right', fontWeight: 'bold', color: balance < 0 ? '#c62828' : '#16855b' }}>
                              ₹{money(balance)}
                            </td>
                            <td style={{ textAlign: 'right', color: challanBiltyDeduction > 0 ? '#1769aa' : '#666', fontWeight: challanBiltyDeduction > 0 ? 'bold' : 'normal' }}>
                              {challanBiltyDeduction > 0 ? `₹${money(challanBiltyDeduction)}` : '-'}
                            </td>
                            <td style={{ textAlign: 'right', fontWeight: 'bold', color: margin < 0 ? '#c62828' : '#16855b' }}>
                              ₹{money(margin)}
                            </td>
                            <td style={{ textAlign: 'right', fontWeight: 'bold', color: marginPercent < 0 ? '#c62828' : marginPercent > 30 ? '#1769aa' : '#16855b' }}>
                              {marginPercent.toFixed(2)}%
                            </td>
                            <td>
                              <span className={item.status === "DELIVERED" || item.status === "RECEIVED" ? "statusActive" : "statusInactive"}>
                                {item.status}
                              </span>
                            </td>
                          </tr>
                        );
                      })}
                      
                      {/* 🔥 MONTH SUB-TOTAL ROW */}
                      <tr style={{ 
                        background: '#e8f5e9', 
                        fontWeight: 'bold',
                        borderTop: '2px solid #16855b',
                        borderBottom: '2px solid #16855b'
                      }}>
                        <td colSpan="9" style={{ textAlign: 'right', color: '#102a43', fontSize: '13px' }}>
                          📊 {monthName} Total →
                        </td>
                        <td style={{ textAlign: 'right', color: '#102a43' }}>₹{money(monthTotal.booking)}</td>
                        <td style={{ textAlign: 'right', color: '#102a43' }}>₹{money(monthTotal.hire)}</td>
                        <td style={{ textAlign: 'right', color: monthTotal.halting !== 0 ? '#102a43' : '#666' }}>
                          {monthTotal.halting !== 0 ? `₹${money(monthTotal.halting)}` : '-'}
                        </td>
                        <td style={{ textAlign: 'right', color: monthTotal.damage !== 0 ? '#102a43' : '#666' }}>
                          {monthTotal.damage !== 0 ? `₹${money(monthTotal.damage)}` : '-'}
                        </td>
                        <td style={{ textAlign: 'right', color: monthTotal.other !== 0 ? '#102a43' : '#666' }}>
                          {monthTotal.other !== 0 ? `₹${money(monthTotal.other)}` : '-'}
                        </td>
                        <td style={{ textAlign: 'right', color: '#102a43' }}>₹{money(monthTotal.finalHire)}</td>
                        <td style={{ textAlign: 'right', color: '#102a43' }}>₹{money(monthTotal.advance)}</td>
                        <td style={{ textAlign: 'right', color: '#102a43' }}>₹{money(monthTotal.balance)}</td>
                        <td style={{ textAlign: 'right', color: '#102a43' }}>₹{money(monthTotal.challan)}</td>
                        <td style={{ textAlign: 'right', color: monthTotal.margin < 0 ? '#c62828' : '#16855b', fontWeight: 'bold' }}>
                          ₹{money(monthTotal.margin)}
                        </td>
                        <td style={{ textAlign: 'right', color: monthTotal.margin < 0 ? '#c62828' : '#16855b', fontWeight: 'bold' }}>
                          {monthMarginPercent.toFixed(2)}%
                        </td>
                        <td></td>
                      </tr>
                    </React.Fragment>
                  );
                })}
              </tbody>
              
              {/* 🔥 GRAND TOTAL FOOTER */}
              <tfoot>
                <tr style={{ 
                  background: '#102a43', 
                  color: 'white', 
                  fontWeight: 'bold',
                  fontSize: '13px'
                }}>
                  <td colSpan="9" style={{ textAlign: 'right', color: 'white', padding: '12px' }}>
                    🎯 GRAND TOTAL ({filteredTrips.length} Trips | {sortedMonths.length} Months) →
                  </td>
                  <td style={{ textAlign: 'right', color: 'white' }}>₹{money(grandTotal.booking)}</td>
                  <td style={{ textAlign: 'right', color: '#c8e6c9' }}>₹{money(grandTotal.hire)}</td>
                  <td style={{ textAlign: 'right', color: grandTotal.halting !== 0 ? '#c8e6c9' : 'white' }}>
                    {grandTotal.halting !== 0 ? `₹${money(grandTotal.halting)}` : '-'}
                  </td>
                  <td style={{ textAlign: 'right', color: grandTotal.damage !== 0 ? '#c8e6c9' : 'white' }}>
                    {grandTotal.damage !== 0 ? `₹${money(grandTotal.damage)}` : '-'}
                  </td>
                  <td style={{ textAlign: 'right', color: grandTotal.other !== 0 ? '#c8e6c9' : 'white' }}>
                    {grandTotal.other !== 0 ? `₹${money(grandTotal.other)}` : '-'}
                  </td>
                  <td style={{ textAlign: 'right', color: '#c8e6c9' }}>₹{money(grandTotal.finalHire)}</td>
                  <td style={{ textAlign: 'right', color: 'white' }}>₹{money(grandTotal.advance)}</td>
                  <td style={{ textAlign: 'right', color: '#c8e6c9' }}>₹{money(grandTotal.balance)}</td>
                  <td style={{ textAlign: 'right', color: '#c8e6c9' }}>₹{money(grandTotal.challan)}</td>
                  <td style={{ textAlign: 'right', color: grandTotal.margin < 0 ? '#ffcdd2' : '#c8e6c9', fontWeight: 'bold' }}>
                    ₹{money(grandTotal.margin)}
                  </td>
                  <td style={{ textAlign: 'right', color: grandTotal.margin < 0 ? '#ffcdd2' : '#c8e6c9', fontWeight: 'bold' }}>
                    {grandTotal.booking > 0 ? ((grandTotal.margin / grandTotal.booking) * 100).toFixed(2) : '0.00'}%
                  </td>
                  <td></td>
                </tr>
              </tfoot>
            </table>
          </div>
          
          {/* LEGEND */}
          <div style={{ 
            marginTop: '15px', 
            padding: '12px 16px', 
            background: '#f8fafc', 
            borderRadius: '8px',
            fontSize: '12px',
            color: '#666',
            display: 'flex',
            gap: '20px',
            flexWrap: 'wrap',
            border: '1px solid #e5e7eb'
          }}>
            <div><span style={{ fontWeight: 'bold' }}>📌 Legend:</span></div>
            <div>
              <span style={{ color: '#16855b' }}>● Positive</span>
              <span style={{ color: '#c62828', marginLeft: '12px' }}>● Negative</span>
              <span style={{ color: '#1769aa', marginLeft: '12px' }}>● Adjusted</span>
            </div>
            <div>
              <span style={{ fontWeight: 'bold' }}>📅 Month-wise:</span>
              <span style={{ marginLeft: '5px' }}>Latest month pehle</span>
            </div>
            <div>
              <span style={{ fontWeight: 'bold' }}>Margin %:</span>
              <span style={{ marginLeft: '5px' }}>Green = Profit | Red = Loss</span>
            </div>
          </div>
        </>
      );
    })()}
  </div>
)}

        {/* BILL REPORT */}
        {reportType === "BILL" && (
          <div className="card">
            <div className="listHeader">
              <div>
                <h2>🧾 Bill Report</h2>
                <p>Bill related account entries</p>
              </div>
            </div>
            <div className="tableWrapper">
              <table>
                <thead>
                  <tr>
                    <th>Date</th>
                    <th>Customer</th>
                    <th>Bill No.</th>
                    <th>Reference</th>
                    <th>Amount</th>
                    <th>TDS</th>
                    <th>Deduction</th>
                  </tr>
                </thead>
               <tbody>
  {filteredAccounts.map((item) => {
    const tdsMap = item.bill_tds || item.billTds || {};
    const deductionMap = item.bill_deductions || item.billDeductions || {};
    const tds = Object.values(tdsMap).reduce((sum, value) => sum + Number(value || 0), 0);
    const deduction = Object.values(deductionMap).reduce((sum, value) => sum + Number(value || 0), 0);
    return (
      <tr key={item.id}>
        <td>{formatDate(item.date)}</td>
        <td>{item.party_name || item.partyName || "-"}</td>
        <td>{item.bill_no || item.billNo || "-"}</td>
        <td>{item.reference_no || item.referenceNo || "-"}</td>
        <td>₹{money(item.amount)}</td>
        <td>₹{money(tds)}</td>
        <td>₹{money(deduction)}</td>
      </tr>
    );
  })}
</tbody>
              </table>
            </div>
          </div>
        )}
      </>
    );
  };
    // =========================================================
  // CONSIGNMENT TRACKING
  // =========================================================
  const [trackingSearch, setTrackingSearch] = useState("");
  const [trackingResult, setTrackingResult] = useState(null);
  const [trackingLoading, setTrackingLoading] = useState(false);

   // =========================================================
// CONSIGNMENT TRACKING — BILTY / TRIP / BILL / MR SEARCH
// =========================================================
const searchConsignment = (searchTerm) => {
  console.log("🔍 SEARCH STARTED:", searchTerm);

  if (!searchTerm || !searchTerm.trim()) {
    alert("Please enter Bilty No / Trip No / Bill No / MR No.");
    return;
  }

  setTrackingLoading(true);

  const term = String(searchTerm).trim().toUpperCase();
  console.log("🔍 Search Term:", term);

  try {
    // 1. Bilty Search
    let bilty = bilties.find(
      (item) => String(item.bilty || "").trim().toUpperCase() === term
    );

    // 2. Trip Search
    let trip = trips.find(
      (item) =>
        String(item.tripNo || "").trim().toUpperCase() === term ||
        String(item.biltyNo || "").trim().toUpperCase() === term
    );

    // 3. Bill Search
    let bill = bills.find(
      (item) => String(item.billNo || "").trim().toUpperCase() === term
    );

    // 4. 🔥 MR (MONEY RECEIPT) SEARCH — referenceNo me MR-2026-0001 hota hai
    let mr = accounts.find((item) => {
      const ref = String(item.referenceNo || "").trim().toUpperCase();
      const mrNo = String(item.mrNo || item.moneyReceiptNo || "").trim().toUpperCase(); // backup fields
      const type = String(item.type || "").toUpperCase();
      return (ref === term || mrNo === term) && (type === "RECEIPT" || type === "PAYMENT");
    });

    console.log("📦 Bilty:", bilty?.bilty, "| 🚛 Trip:", trip?.tripNo, "| 🧾 Bill:", bill?.billNo, "| 💰 MR:", mr?.referenceNo);

    // =====================================================
    // 🔥 AGAR MR MILA TO USKE BILLS / BILTY / TRIP DHOONDO
    // =====================================================
    if (mr) {
      // MR ke billIds se bills dhoondo
      if (Array.isArray(mr.billIds) && mr.billIds.length > 0) {
        const mrBillIds = mr.billIds.map(String);
        const foundBills = bills.filter((b) => mrBillIds.includes(String(b.id)));
        if (foundBills.length > 0 && !bill) {
          bill = foundBills[0];
        }
      }

      // Agar billIds khali hai to remarks ya referenceNo me Bill No match karo
      if (!bill && mr.remarks) {
        const foundBill = bills.find((b) =>
          String(mr.remarks || "").toUpperCase().includes(String(b.billNo || "").toUpperCase())
        );
        if (foundBill) bill = foundBill;
      }

      // Bill mila to uske biltyNo se bilty dhoondo
      if (bill && !bilty && bill.biltyNo) {
        bilty = bilties.find(
          (b) => String(b.bilty || "").trim().toUpperCase() === String(bill.biltyNo).trim().toUpperCase()
        );
      }

      // Ya phir bill ke items me CN No se bilty dhoondo
      if (bill && !bilty && Array.isArray(bill.items)) {
        for (const item of bill.items) {
          if (item.cnNo) {
            const found = bilties.find(
              (b) => String(b.bilty || "").trim().toUpperCase() === String(item.cnNo).trim().toUpperCase()
            );
            if (found) {
              bilty = found;
              break;
            }
          }
        }
      }

      // Agar MR me partyName hai aur bill me party same hai to bill dhoondo
      if (!bill && mr.partyName) {
        const foundBill = bills.find(
          (b) => String(b.partyName || "").trim().toUpperCase() === String(mr.partyName).trim().toUpperCase()
        );
        if (foundBill) {
          bill = foundBill;
          if (!bilty && bill.biltyNo) {
            bilty = bilties.find(
              (b) => String(b.bilty || "").trim().toUpperCase() === String(bill.biltyNo).trim().toUpperCase()
            );
          }
        }
      }
    }

    // =====================================================
    // 🔥 AGAR BILL MILA TO BILTY DHOONDO
    // =====================================================
    if (bill && !bilty) {
      if (bill.biltyNo) {
        bilty = bilties.find(
          (b) => String(b.bilty || "").trim().toUpperCase() === String(bill.biltyNo).trim().toUpperCase()
        );
      }
      if (!bilty && Array.isArray(bill.items)) {
        for (const item of bill.items) {
          if (item.cnNo) {
            const found = bilties.find(
              (b) => String(b.bilty || "").trim().toUpperCase() === String(item.cnNo).trim().toUpperCase()
            );
            if (found) {
              bilty = found;
              break;
            }
          }
        }
      }
    }

    // =====================================================
    // 🔥 AGAR TRIP MILA TO USKI BILTY DHOONDO
    // =====================================================
    if (trip && !bilty) {
      if (trip.biltyId) {
        bilty = bilties.find((b) => String(b.id) === String(trip.biltyId));
      }
      if (!bilty && Array.isArray(trip.selectedBilties) && trip.selectedBilties.length > 0) {
        bilty = bilties.find((b) => String(b.id) === String(trip.selectedBilties[0]));
      }
      if (!bilty && trip.biltyNo) {
        bilty = bilties.find(
          (b) => String(b.bilty || "").trim().toUpperCase() === String(trip.biltyNo).trim().toUpperCase()
        );
      }
    }

    // =====================================================
    // 🔥 AGAR BILTY MILI TO USKE TRIPS DHOONDO
    // =====================================================
    let linkedTrips = [];
    if (trip) linkedTrips.push(trip);
    if (bilty) {
      const bTrips = trips.filter(
        (t) =>
          String(t.biltyId) === String(bilty.id) ||
          (Array.isArray(t.selectedBilties) && t.selectedBilties.map(String).includes(String(bilty.id))) ||
          String(t.biltyNo || "").trim().toUpperCase() === String(bilty.bilty || "").trim().toUpperCase()
      );
      bTrips.forEach((t) => {
        if (!linkedTrips.find((x) => String(x.id) === String(t.id))) {
          linkedTrips.push(t);
        }
      });
    }
    if (linkedTrips.length > 0 && !trip) {
      trip = linkedTrips[0];
    }

    // =====================================================
    // 🔥 AGAR BILTY MILI TO USKE BILLS DHOONDO
    // =====================================================
    let linkedBills = [];
    if (bill) linkedBills.push(bill);
    if (bilty) {
      const bBills = bills.filter(
        (b) =>
          String(b.biltyNo || "").trim().toUpperCase() === String(bilty.bilty || "").trim().toUpperCase() ||
          (Array.isArray(b.items) &&
            b.items.some((it) => String(it.cnNo || "").trim().toUpperCase() === String(bilty.bilty || "").trim().toUpperCase()))
      );
      bBills.forEach((b) => {
        if (!linkedBills.find((x) => String(x.id) === String(b.id))) {
          linkedBills.push(b);
        }
      });
    }

    // =====================================================
    // 🔥 LINKED BILLS / PARTY SE SAARE MR DHOONDO
    // =====================================================
    let linkedMRs = [];
    if (mr) linkedMRs.push(mr);

    const billIds = linkedBills.map((b) => String(b.id));
    const billNos = linkedBills.map((b) => String(b.billNo || "").toUpperCase()).filter(Boolean);

    // Party names nikaalo (consignor / consignee / bill party)
    const partyNames = new Set();
    if (bilty?.consignor) partyNames.add(String(bilty.consignor).trim().toUpperCase());
    if (bilty?.consignee) partyNames.add(String(bilty.consignee).trim().toUpperCase());
    if (bill?.partyName) partyNames.add(String(bill.partyName).trim().toUpperCase());

    accounts.forEach((acc) => {
      const type = String(acc.type || "").toUpperCase();
      if (type !== "RECEIPT" && type !== "PAYMENT") return;

      let isMatch = false;

      // 1. billIds match
      if (Array.isArray(acc.billIds) && acc.billIds.some((id) => billIds.includes(String(id)))) {
        isMatch = true;
      }

      // 2. referenceNo ya remarks me Bill No
      const refStr = `${acc.referenceNo || ""} ${acc.remarks || ""}`.toUpperCase();
      if (billNos.some((bn) => refStr.includes(bn))) {
        isMatch = true;
      }

      // 3. Party Name match (agar bilty/bill ka party match kare)
      if (partyNames.has(String(acc.partyName || "").trim().toUpperCase())) {
        isMatch = true;
      }

      if (isMatch) {
        if (!linkedMRs.find((x) => String(x.id) === String(acc.id))) {
          linkedMRs.push(acc);
        }
      }
    });

    // =====================================================
    // 🔥 KUCH BHI NAHI MILA TO EXIT
    // =====================================================
    if (!bilty && !trip && !bill && !mr && linkedMRs.length === 0) {
      setTrackingResult(null);
      setTrackingLoading(false);
      alert("❌ Koi record nahi mila!\n\nSahi Bilty No / Trip No / Bill No / MR No daalein.");
      return;
    }

    // =====================================================
    // POD DHOONDO
    // =====================================================
    let pod = null;
    if (bilty) {
      pod = pods.find(
        (item) => String(item.biltyNo || "").trim().toUpperCase() === String(bilty.bilty || "").trim().toUpperCase()
      );
    }
    if (!pod && trip) {
      pod = pods.find(
        (item) => String(item.tripNo || "").trim().toUpperCase() === String(trip.tripNo || "").trim().toUpperCase()
      );
    }

        // =====================================================
    // 💰 FINANCIALS CALCULATE — MULTI-BILTY TOTAL FREIGHT
    // =====================================================
    
    // 🔥 STEP 1: Trip ki SAARI bilties dhoondo (agar trip multi-bilty hai)
    let tripBilties = [];
    if (trip) {
      // Trip me selectedBilties (array) se saari bilty IDs nikaalo
      if (Array.isArray(trip.selectedBilties) && trip.selectedBilties.length > 0) {
        tripBilties = bilties.filter((b) =>
          trip.selectedBilties.map(String).includes(String(b.id))
        );
      }
      // Agar selectedBilties khali hai to biltyId / biltyNo se dhoondo
      if (tripBilties.length === 0) {
        if (trip.biltyId) {
          const b = bilties.find((x) => String(x.id) === String(trip.biltyId));
          if (b) tripBilties = [b];
        }
        if (tripBilties.length === 0 && trip.biltyNo) {
          const b = bilties.find(
            (x) => String(x.bilty || "").trim().toUpperCase() === String(trip.biltyNo).trim().toUpperCase()
          );
          if (b) tripBilties = [b];
        }
      }
    }

    // 🔥 STEP 2: Agar Bilty se search hua hai to uske linked trip ki saari bilties bhi include karo
    if (bilty && linkedTrips.length > 0) {
      linkedTrips.forEach((t) => {
        if (Array.isArray(t.selectedBilties) && t.selectedBilties.length > 0) {
          const found = bilties.filter((b) =>
            t.selectedBilties.map(String).includes(String(b.id))
          );
          found.forEach((b) => {
            if (!tripBilties.find((x) => String(x.id) === String(b.id))) {
              tripBilties.push(b);
            }
          });
        }
        if (t.biltyId) {
          const b = bilties.find((x) => String(x.id) === String(t.biltyId));
          if (b && !tripBilties.find((x) => String(x.id) === String(b.id))) {
            tripBilties.push(b);
          }
        }
      });
    }

    // 🔥 STEP 3: Agar sirf bilty mili hai (koi trip nahi) to wahi ek bilty
    if (bilty && tripBilties.length === 0) {
      tripBilties = [bilty];
    }

    // 🔥 STEP 4: Total Freight calculate karo (SAARI linked bilties ka)
    const totalFreight = tripBilties.reduce(
      (sum, b) => sum + Number(b.freight || 0),
      0
    );

    // Agar tripBilties khali hai (sirf bill/MR mila) to bill total ya bilty freight use karo
    const freight = totalFreight > 0 
      ? totalFreight 
      : Number(bilty?.freight || bill?.total || 0);

    // Total Received = Linked MRs ka sum
    const received = linkedMRs.reduce((sum, m) => sum + Number(m.amount || 0), 0);
    const pending = freight - received;

    // Trip LHB totals
    const tripHire = Number(trip?.lorryFreight || 0);
    const tripAdvance = Number(trip?.advance || 0);
    const tripHalting = Number(trip?.haltingAddition || 0) + Number(trip?.haltingDeduction || 0);
    const tripDamage = Number(trip?.damageAddition || 0) + Number(trip?.damageDeduction || 0);
    const tripBalance = tripHire + tripHalting - tripDamage - tripAdvance;
    const tripPaid = Number(trip?.lhbCash || 0) + Number(trip?.lhbBank || 0) + Number(trip?.lhbOther || 0);
    const tripPending = tripBalance - tripPaid;

    // 🔥 Total Booking Freight (Trip ka) — multi-bilty trip ke liye
    const totalBookingFreight = trip ? Number(trip.bookingFreight || 0) : 0;
    // =====================================================
    // SET FINAL RESULT
    // =====================================================
        setTrackingResult({
      searchTerm: term,
      matchedBy: mr ? "MR" : bilty ? "BILTY" : trip ? "TRIP" : "BILL",
      bilty: bilty || null,
      trip: trip || null,
      allTrips: linkedTrips,
      pod: pod || null,
      bill: bill || linkedBills[0] || null,
      allBills: linkedBills,
      mr: mr || linkedMRs[0] || null,
      allMRs: linkedMRs,
      
      // 🔥 NAYE FIELDS — Multi-Bilty Total
      tripBilties: tripBilties,           // Saari linked bilties
      totalFreight: totalFreight,         // Saari bilties ka total
      totalBookingFreight: totalBookingFreight,
      
      // Financials
      freight: freight,                   // Ab ye total freight hoga
      received,
      pending,
      ewayBillNo: bilty?.ewayBillNo || "",
      ewayBillExpiry: bilty?.ewayBillExpiry || "",
      materialValue: bilty?.materialValue || 0,
      tripHire,
      tripAdvance,
      tripDamage,
      tripBalance,
      tripPaid,
      tripPending,
      ownerName: trip?.ownerName || bilty?.ownerName || "",
      vehicleNo: trip?.vehicleNo || bilty?.vehicle || "",
    });

    setTrackingLoading(false);
  } catch (e) {
    console.error("❌ SEARCH ERROR:", e);
    setTrackingResult(null);
    setTrackingLoading(false);
    alert("❌ Error: " + e.message);
  }
};
  const renderTrackingPage = () => {
  const r = trackingResult;

  return (
    <>
      {/* HEADER */}
      <div className="pageTitle" style={{
        background: 'linear-gradient(135deg, #102a43 0%, #1a3a5c 100%)',
        padding: '25px 30px',
        borderRadius: '10px',
        color: 'white',
        marginBottom: '25px'
      }}>
        <h2 style={{ color: 'white', margin: 0, fontSize: '24px' }}>📦 Consignment Tracking</h2>
        <p style={{ color: '#b8d4e8', margin: '5px 0 0', fontSize: '13px' }}>
          Bilty No / Trip No / Bill No / Money Receipt (MR) No se track karein
        </p>
      </div>

      {/* SEARCH BOX */}
      <div className="card" style={{ padding: '20px', marginBottom: '20px' }}>
        <div style={{ display: 'flex', gap: '10px', alignItems: 'center' }}>
          <input
            type="text"
            value={trackingSearch}
            onChange={(e) => setTrackingSearch(e.target.value)}
            placeholder="🔍 Bilty / Trip / Bill / MR No. (e.g., MR-2026-0001)"
            style={{
              flex: 1, padding: '14px 16px', fontSize: '16px',
              border: '2px solid #dfe6ed', borderRadius: '8px', outline: 'none'
            }}
            onKeyDown={(e) => {
              if (e.key === 'Enter') { e.preventDefault(); searchConsignment(trackingSearch); }
            }}
          />
          <button className="blueBtn" onClick={() => searchConsignment(trackingSearch)}
            style={{ padding: '14px 30px', fontSize: '16px', borderRadius: '8px', fontWeight: '700' }}>
            🚀 TRACK
          </button>
          {r && (
            <button className="grayBtn" onClick={() => { setTrackingResult(null); setTrackingSearch(""); }}
              style={{ padding: '14px 20px' }}>
              CLEAR
            </button>
          )}
        </div>
      </div>

      {trackingLoading && <p className="empty">Searching...</p>}

      {!trackingLoading && !r && (
        <div className="empty" style={{ padding: '50px', textAlign: 'center', background: 'white', borderRadius: '10px' }}>
          <h3>Bilty / Trip / Bill / MR Number se Track karein</h3>
          <p style={{ color: '#666' }}>Poora record, Freight, Bill, MR, Trip, POD sab yahan dikhega.</p>
        </div>
      )}

      {!trackingLoading && r && (
        <div className="trackingDetails">

          {/* MATCHED BADGE */}
          <div style={{ marginBottom: '15px', padding: '10px 15px', background: '#e3f2fd', borderRadius: '8px', fontSize: '13px', color: '#102a43' }}>
            🔎 <strong>Search:</strong> "{r.searchTerm}" &nbsp;|&nbsp;
            <strong>Matched By:</strong>{" "}
            <span style={{ background: '#102a43', color: 'white', padding: '2px 10px', borderRadius: '12px', fontSize: '11px', fontWeight: 'bold' }}>
              {r.matchedBy}
            </span>
          </div>

          {/* CARD 1: C/NOR & C/NEE */}
          {r.bilty && (
            <div className="card" style={{ padding: '20px', marginBottom: '20px' }}>
              <div style={{ borderBottom: '2px solid #eee', paddingBottom: '15px', marginBottom: '15px' }}>
                <h3 style={{ margin: 0, color: '#102a43' }}>👥 Party Details</h3>
              </div>
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '20px' }}>
                <div style={{ background: '#f0f8ff', padding: '15px', borderRadius: '8px', borderLeft: '4px solid #1769aa' }}>
                  <div style={{ fontSize: '12px', color: '#666', fontWeight: 'bold', marginBottom: '5px' }}>🚚 C/NOR (Consignor)</div>
                  <div style={{ fontSize: '18px', fontWeight: '800', color: '#102a43' }}>{r.bilty.consignor || '-'}</div>
                  {r.bilty.consignorAddress && <div style={{ fontSize: '12px', color: '#555', marginTop: '4px' }}>{r.bilty.consignorAddress}</div>}
                  {r.bilty.consignorGST && <div style={{ fontSize: '12px', color: '#16855b', marginTop: '4px', fontWeight: 'bold' }}>GST: {r.bilty.consignorGST}</div>}
                </div>
                <div style={{ background: '#f0fff4', padding: '15px', borderRadius: '8px', borderLeft: '4px solid #16855b' }}>
                  <div style={{ fontSize: '12px', color: '#666', fontWeight: 'bold', marginBottom: '5px' }}>📥 C/NEE (Consignee)</div>
                  <div style={{ fontSize: '18px', fontWeight: '800', color: '#102a43' }}>{r.bilty.consignee || '-'}</div>
                  {r.bilty.consigneeAddress && <div style={{ fontSize: '12px', color: '#555', marginTop: '4px' }}>{r.bilty.consigneeAddress}</div>}
                  {r.bilty.consigneeGST && <div style={{ fontSize: '12px', color: '#16855b', marginTop: '4px', fontWeight: 'bold' }}>GST: {r.bilty.consigneeGST}</div>}
                </div>
              </div>
            </div>
          )}

          {/* CARD 2: BILTY DETAILS */}
          {r.bilty && (
            <div className="card" style={{ padding: '20px', marginBottom: '20px' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', borderBottom: '2px solid #eee', paddingBottom: '15px', marginBottom: '15px' }}>
                <h3 style={{ margin: 0, color: '#102a43' }}>🧾 Bilty Details</h3>
                <span className="statusActive" style={{ padding: '4px 12px', borderRadius: '20px', fontSize: '12px' }}>
                  {r.bilty.status || 'N/A'}
                </span>
              </div>
              <div className="formGrid" style={{ marginBottom: '0' }}>
                <div className="field"><label style={{ color: '#888', fontSize: '12px' }}>Bilty No.</label><div style={{ fontWeight: 'bold', fontSize: '16px' }}>{r.bilty.bilty}</div></div>
                <div className="field"><label style={{ color: '#888', fontSize: '12px' }}>Date</label><div style={{ fontWeight: 'bold', fontSize: '16px' }}>{formatDate(r.bilty.date)}</div></div>
                <div className="field"><label style={{ color: '#888', fontSize: '12px' }}>From</label><div style={{ fontWeight: 'bold', fontSize: '16px' }}>{r.bilty.pickup || '-'}</div></div>
                <div className="field"><label style={{ color: '#888', fontSize: '12px' }}>To</label><div style={{ fontWeight: 'bold', fontSize: '16px' }}>{r.bilty.delivery || '-'}</div></div>
                <div className="field"><label style={{ color: '#888', fontSize: '12px' }}>Material</label><div style={{ fontWeight: 'bold', fontSize: '16px' }}>{r.bilty.material || '-'}</div></div>
                <div className="field"><label style={{ color: '#888', fontSize: '12px' }}>Freight</label><div style={{ fontWeight: 'bold', fontSize: '16px' }}>₹{money(r.bilty.freight)}</div></div>
              </div>
            </div>
          )}

          {/* CARD 3: 🔥 MONEY RECEIPT (MR) DETAILS — NAYA CARD */}
          {r.allMRs && r.allMRs.length > 0 && (
            <div className="card" style={{ padding: '20px', marginBottom: '20px' }}>
              <div style={{ borderBottom: '2px solid #eee', paddingBottom: '15px', marginBottom: '15px' }}>
                <h3 style={{ margin: 0, color: '#102a43' }}>💰 Money Receipt (MR) Details</h3>
              </div>
              <div className="tableWrapper">
                <table>
                  <thead>
                    <tr>
                      <th>MR No.</th>
                      <th>MR Date</th>
                      <th>Type</th>
                      <th>Party</th>
                      <th>Category</th>
                      <th>Mode</th>
                      <th>Ref No.</th>
                      <th>Amount</th>
                      <th>TDS</th>
                      <th>Remarks</th>
                    </tr>
                  </thead>
                  <tbody>
                    {r.allMRs.map((mr) => (
                      <tr key={mr.id}>
                        <td><strong style={{ color: '#102a43' }}>{mr.referenceNo || '-'}</strong></td>
                        <td>{formatDate(mr.date)}</td>
                        <td><span className="statusActive">{mr.type}</span></td>
                        <td><strong>{mr.partyName || '-'}</strong></td>
                        <td>{mr.category || 'OTHER'}</td>
                        <td>{mr.paymentMode || '-'}</td>
                        <td>{mr.referenceNo || '-'}</td>
                        <td style={{ fontWeight: 'bold', color: '#059669' }}>₹{money(mr.amount)}</td>
                        <td>{mr.tdsAmount ? `₹${money(mr.tdsAmount)}` : '-'}</td>
                        <td>{mr.remarks || '-'}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
              <div style={{ marginTop: '12px', padding: '12px', background: '#f0f9ff', borderRadius: '6px', fontWeight: 'bold', color: '#102a43' }}>
                💰 Total MR Received: ₹{money(r.allMRs.reduce((s, m) => s + Number(m.amount || 0), 0))}
              </div>
            </div>
          )}

          {/* CARD 4: BILL DETAILS */}
          {r.allBills && r.allBills.length > 0 && (
            <div className="card" style={{ padding: '20px', marginBottom: '20px' }}>
              <div style={{ borderBottom: '2px solid #eee', paddingBottom: '15px', marginBottom: '15px' }}>
                <h3 style={{ margin: 0, color: '#102a43' }}>🧾 Bill Details</h3>
              </div>
              {r.allBills.map((bill) => (
                <div key={bill.id} style={{ border: '1px solid #e5e7eb', borderRadius: '8px', padding: '15px', marginBottom: '15px', background: '#fafbfc' }}>
                  <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(160px, 1fr))', gap: '12px', marginBottom: '10px' }}>
                    <div><small style={{ color: '#888' }}>Bill No.</small><div style={{ fontWeight: 'bold', color: '#102a43', fontSize: '15px' }}>{bill.billNo || '-'}</div></div>
                    <div><small style={{ color: '#888' }}>Bill Date</small><div style={{ fontWeight: 'bold' }}>{formatDate(bill.date)}</div></div>
                    <div><small style={{ color: '#888' }}>Party</small><div style={{ fontWeight: 'bold' }}>{bill.partyName || '-'}</div></div>
                    <div><small style={{ color: '#888' }}>Bilty No.</small><div>{bill.biltyNo || '-'}</div></div>
                    <div><small style={{ color: '#888' }}>Grand Total</small><div style={{ fontWeight: '800', color: '#059669', fontSize: '16px' }}>₹{money(bill.total)}</div></div>
                  </div>
                  {Array.isArray(bill.items) && bill.items.length > 0 && (
                    <div className="tableWrapper">
                      <table style={{ fontSize: '12px' }}>
                        <thead><tr><th>#</th><th>Description</th><th>CN No</th><th>Lorry No</th><th>Rate</th><th>Amount</th></tr></thead>
                        <tbody>
                          {bill.items.map((it, i) => (
                            <tr key={i}>
                              <td>{i + 1}</td><td>{it.description || '-'}</td><td>{it.cnNo || '-'}</td>
                              <td>{it.lorryNo || '-'}</td><td>₹{money(it.rate)}</td><td>₹{money(it.amount)}</td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  )}
                </div>
              ))}
            </div>
          )}

        {/* CARD 5: FREIGHT SUMMARY — MULTI-BILTY TOTAL */}
<div className="card" style={{ padding: '20px', marginBottom: '20px' }}>
  <div style={{ borderBottom: '2px solid #eee', paddingBottom: '15px', marginBottom: '15px' }}>
    <h3 style={{ margin: 0, color: '#102a43' }}>💰 Freight Summary</h3>
  </div>

  {/* 🔥 Agar multi-bilty trip hai to saari bilties ki list dikhao */}
  {r.tripBilties && r.tripBilties.length > 0 && (
    <div style={{ marginBottom: '15px' }}>
      <div style={{ fontSize: '13px', color: '#666', fontWeight: 'bold', marginBottom: '8px' }}>
        📦 Linked Bilties ({r.tripBilties.length})
      </div>
      <div className="tableWrapper">
        <table style={{ fontSize: '13px' }}>
          <thead>
            <tr>
              <th>Bilty No</th>
              <th>Date</th>
              <th>Consignor</th>
              <th>Consignee</th>
              <th>Freight</th>
            </tr>
          </thead>
          <tbody>
            {r.tripBilties.map((b) => (
              <tr key={b.id}>
                <td><strong>{b.bilty}</strong></td>
                <td>{formatDate(b.date)}</td>
                <td>{b.consignor || '-'}</td>
                <td>{b.consignee || '-'}</td>
                <td style={{ fontWeight: 'bold', color: '#102a43' }}>₹{money(b.freight)}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  )}

  {/* 🔥 Total Freight Summary Cards */}
  <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(150px, 1fr))', gap: '15px' }}>
    <div style={{ background: '#f0f8ff', padding: '15px', borderRadius: '8px' }}>
      <div style={{ fontSize: '12px', color: '#666' }}>
        Total Freight {r.tripBilties && r.tripBilties.length > 1 ? `(${r.tripBilties.length} Bilties)` : ''}
      </div>
      <div style={{ fontSize: '20px', fontWeight: '800', color: '#102a43' }}>
        ₹{money(r.freight)}
      </div>
    </div>
    <div style={{ background: '#f0fff4', padding: '15px', borderRadius: '8px' }}>
      <div style={{ fontSize: '12px', color: '#666' }}>Received</div>
      <div style={{ fontSize: '20px', fontWeight: '800', color: '#16855b' }}>
        ₹{money(r.received)}
      </div>
    </div>
    <div style={{ background: '#fff0f0', padding: '15px', borderRadius: '8px' }}>
      <div style={{ fontSize: '12px', color: '#666' }}>Pending</div>
      <div style={{ fontSize: '20px', fontWeight: '800', color: '#c62828' }}>
        ₹{money(r.pending)}
      </div>
    </div>
  </div>
</div>

         {/* CARD 6: TRIP & VEHICLE */}
<div className="card" style={{ padding: '20px', marginBottom: '20px' }}>
  <div style={{ borderBottom: '2px solid #eee', paddingBottom: '15px', marginBottom: '15px' }}>
    <h3 style={{ margin: 0, color: '#102a43' }}>🚛 Trip & Vehicle Details</h3>
  </div>

  {r.allTrips && r.allTrips.length > 0 ? (
    <>
      <div className="tableWrapper">
        <table>
          <thead>
            <tr>
              <th>Trip No</th>
              <th>Date</th>
              <th>Vehicle</th>
              <th>Driver</th>
              <th>Driver Mobile</th>
              <th>Broker</th>
              <th>From</th>
              <th>To</th>
              <th>Lorry Hire</th>
              <th>Status</th>
            </tr>
          </thead>
          <tbody>
            {r.allTrips.map((t) => {
              // 🔥 Agar trip me driver mobile nahi hai to vehicle master se dhoondo
              const vehicleMaster = vehicles.find(
                (v) => String(v.vehicleNo || "").trim().toUpperCase() === String(t.vehicleNo || "").trim().toUpperCase()
              );
              const driverMobile = t.driverMobile || vehicleMaster?.driverMobile || "";
              const driverName = t.driverName || vehicleMaster?.driverName || "";

              return (
                <tr key={t.id}>
                  <td><strong>{t.tripNo}</strong></td>
                  <td>{formatDate(t.tripDate)}</td>
                  <td>{t.vehicleNo}</td>
                  <td>{driverName || '-'}</td>
                  <td>
                    {driverMobile ? (
                      <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                        <span style={{ fontWeight: 'bold', color: '#102a43' }}>{driverMobile}</span>
                        <a
                          href={`tel:${driverMobile}`}
                          style={{
                            textDecoration: 'none',
                            background: '#16855b',
                            color: 'white',
                            padding: '4px 10px',
                            borderRadius: '6px',
                            fontSize: '12px',
                            fontWeight: 'bold',
                            display: 'inline-flex',
                            alignItems: 'center',
                            gap: '4px'
                          }}
                        >
                          📞 Call
                        </a>
                      </div>
                    ) : '-'}
                  </td>
                  <td>{t.brokerName || '-'}</td>
                  <td>{t.from}</td>
                  <td>{t.to}</td>
                  <td>₹{money(t.lorryFreight)}</td>
                  <td>{t.status}</td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>

      {/* 🔥 Quick Driver Info Card (agar driver mobile mila to alag se bada button) */}
      {r.allTrips.map((t) => {
        const vehicleMaster = vehicles.find(
          (v) => String(v.vehicleNo || "").trim().toUpperCase() === String(t.vehicleNo || "").trim().toUpperCase()
        );
        const driverMobile = t.driverMobile || vehicleMaster?.driverMobile || "";
        const driverName = t.driverName || vehicleMaster?.driverName || "";
        if (!driverMobile) return null;
        return (
          <div
            key={`driver-${t.id}`}
            style={{
              marginTop: '15px',
              padding: '15px',
              background: '#f0fff4',
              borderRadius: '8px',
              borderLeft: '4px solid #16855b',
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center',
              flexWrap: 'wrap',
              gap: '10px'
            }}
          >
            <div>
              <div style={{ fontSize: '12px', color: '#666' }}>🚛 Driver ({t.vehicleNo})</div>
              <div style={{ fontSize: '18px', fontWeight: '800', color: '#102a43' }}>
                {driverName || 'Driver'} — {driverMobile}
              </div>
            </div>
            <a
              href={`tel:${driverMobile}`}
              style={{
                textDecoration: 'none',
                background: '#16855b',
                color: 'white',
                padding: '12px 24px',
                borderRadius: '8px',
                fontSize: '16px',
                fontWeight: 'bold',
                boxShadow: '0 4px 10px rgba(22,133,91,0.3)'
              }}
            >
              📞 CALL DRIVER
            </a>
          </div>
        );
      })}
    </>
  ) : (
    <p style={{ color: '#888' }}>Is record ke liye koi Trip assign nahi hai.</p>
  )}
</div>

          {/* CARD 7: POD */}
          <div className="card" style={{ padding: '20px', marginBottom: '20px' }}>
            <div style={{ borderBottom: '2px solid #eee', paddingBottom: '15px', marginBottom: '15px' }}>
              <h3 style={{ margin: 0, color: '#102a43' }}>📋 POD / Delivery Status</h3>
            </div>
            {r.pod ? (
              <div className="formGrid">
                <div className="field"><label style={{ color: '#888', fontSize: '12px' }}>POD No.</label><div style={{ fontWeight: 'bold', fontSize: '16px' }}>{r.pod.podNo}</div></div>
                <div className="field"><label style={{ color: '#888', fontSize: '12px' }}>Delivery Date</label><div style={{ fontWeight: 'bold', fontSize: '16px' }}>{formatDate(r.pod.deliveryDate)}</div></div>
                <div className="field"><label style={{ color: '#888', fontSize: '12px' }}>Received By</label><div style={{ fontWeight: 'bold', fontSize: '16px' }}>{r.pod.receivedBy || '-'}</div></div>
                <div style={{ gridColumn: 'span 2', marginTop: '10px', display: 'flex', gap: '10px' }}>
                  {r.pod.documentData && <a href={r.pod.documentData} target="_blank" rel="noreferrer" style={{ textDecoration: 'none', padding: '10px 15px', background: '#1769aa', color: 'white', borderRadius: '6px', fontWeight: 'bold' }}>📄 View Front Side</a>}
                  {r.pod.documentDataBack && <a href={r.pod.documentDataBack} target="_blank" rel="noreferrer" style={{ textDecoration: 'none', padding: '10px 15px', background: '#16855b', color: 'white', borderRadius: '6px', fontWeight: 'bold' }}>📄 View Back Side</a>}
                </div>
              </div>
            ) : (
              <div style={{ padding: '20px', textAlign: 'center', background: '#f0f8ff', borderRadius: '8px' }}>
                <strong style={{ color: '#1769aa' }}>📭 POD abhi scan nahi hui hai.</strong>
              </div>
            )}
          </div>

        </div>
      )}
    </>
  );
};
  // =========================================================
  // CUSTOMER VISITS FUNCTIONS
  // =========================================================

  const newVisit = () => {
    setEditingVisit(null);
    setVisitForm({
      id: null,
      visit_date: new Date().toISOString().slice(0, 10),
      customer_type: "NEW CUSTOMER",
      company_name: "",
      mobile: "",
      email: "",
      address: "",
      remarks: "",
      persons: [{ name: "", designation: "", mobile: "", email: "" }]
    });
    setPage("customerVisits");
    goTop();
  };

  const editVisit = (item) => {
    setVisitForm({
      id: item.id,
      visit_date: item.visit_date || new Date().toISOString().slice(0, 10),
      customer_type: item.customer_type || "NEW CUSTOMER",
      company_name: item.company_name || "",
      mobile: item.mobile || "",
      email: item.email || "",
      address: item.address || "",
      remarks: item.remarks || "",
      persons: Array.isArray(item.persons) && item.persons.length > 0
        ? item.persons
        : [{ name: "", designation: "", mobile: "", email: "" }]
    });
    setEditingVisit(item);
    setPage("customerVisits");
    goTop();
  };

  const updateVisitForm = (field, value) => {
    setVisitForm((prev) => ({ ...prev, [field]: value }));
  };

  const updatePersonField = (index, field, value) => {
    setVisitForm((prev) => {
      const updated = [...prev.persons];
      updated[index] = { ...updated[index], [field]: value };
      return { ...prev, persons: updated };
    });
  };

  const addPersonField = () => {
    setVisitForm((prev) => ({
      ...prev,
      persons: [...prev.persons, { name: "", designation: "", mobile: "", email: "" }]
    }));
  };

  const removePersonField = (index) => {
    if (visitForm.persons.length <= 1) {
      alert("At least one person required.");
      return;
    }
    setVisitForm((prev) => ({
      ...prev,
      persons: prev.persons.filter((_, i) => i !== index)
    }));
  };

  const saveVisit = async () => {
    if (!visitForm.company_name.trim()) {
      alert("Company / Customer Name enter karein.");
      return;
    }
    if (!visitForm.mobile.trim()) {
      alert("Mobile Number enter karein.");
      return;
    }
    if (!/^[0-9]{10}$/.test(visitForm.mobile)) {
      alert("Mobile Number 10 digits ka hona chahiye.");
      return;
    }

    // Filter empty persons
    const cleanPersons = visitForm.persons.filter(
      (p) => p.name.trim() !== "" || p.mobile.trim() !== ""
    );

    const finalData = {
      visit_date: visitForm.visit_date || new Date().toISOString().slice(0, 10),
      customer_type: visitForm.customer_type || "NEW CUSTOMER",
      company_name: visitForm.company_name.trim(),
      mobile: visitForm.mobile.trim(),
      email: visitForm.email.trim(),
      address: visitForm.address.trim(),
      remarks: visitForm.remarks.trim(),
      persons: cleanPersons,
        firm_id: currentFirm?.id || null,  // 🔥 YE LINE ADD KARO

    };

    try {
      let result;
      if (editingVisit && editingVisit.id) {
        result = await supabase
          .from('customer_visits')
          .update(finalData)
          .eq('id', editingVisit.id);
      } else {
        result = await supabase
          .from('customer_visits')
          .insert([finalData]);
      }

      if (result.error) throw result.error;

      alert(`✅ Customer Visit ${editingVisit ? "updated" : "saved"} successfully!`);
      setVisitForm({
        id: null,
        visit_date: new Date().toISOString().slice(0, 10),
        customer_type: "NEW CUSTOMER",
        company_name: "",
        mobile: "",
        email: "",
        address: "",
        remarks: "",
        persons: [{ name: "", designation: "", mobile: "", email: "" }]
      });
      setEditingVisit(null);
      await loadAllData();
    } catch (e) {
      console.error("❌ ERROR:", e);
      alert("❌ Error: " + e.message);
    }
  };

  const deleteVisit = async (id) => {
    if (!window.confirm("Kya aap is Customer Visit ko delete karna chahte hain?")) return;
    try {
      const { error } = await supabase.from('customer_visits').delete().eq('id', id);
      if (error) throw error;
      await loadAllData();
      alert("✅ Deleted successfully!");
    } catch (e) {
      alert("❌ Error: " + e.message);
    }
  };

  const exportVisitsExcel = () => {
    const filtered = getFilteredVisits();

    if (filtered.length === 0) {
      alert("❌ No data to export.");
      return;
    }

    const exportData = [];
    filtered.forEach((visit) => {
      if (visit.persons && visit.persons.length > 0) {
        visit.persons.forEach((person, idx) => {
          exportData.push({
            "Visit Date": visit.visit_date,
            "Customer Type": visit.customer_type,
            "Company Name": visit.company_name,
            "Company Mobile": visit.mobile,
            "Company Email": visit.email,
            "Address": visit.address,
            "Person #": idx + 1,
            "Person Name": person.name || "",
            "Designation": person.designation || "",
            "Person Mobile": person.mobile || "",
            "Person Email": person.email || "",
            "Remarks": visit.remarks || "",
          });
        });
      } else {
        exportData.push({
          "Visit Date": visit.visit_date,
          "Customer Type": visit.customer_type,
          "Company Name": visit.company_name,
          "Company Mobile": visit.mobile,
          "Company Email": visit.email,
          "Address": visit.address,
          "Person #": "-",
          "Person Name": "-",
          "Designation": "-",
          "Person Mobile": "-",
          "Person Email": "-",
          "Remarks": visit.remarks || "",
        });
      }
    });

    const ws = XLSX.utils.json_to_sheet(exportData);
    ws['!cols'] = [
      { wch: 15 }, { wch: 18 }, { wch: 30 }, { wch: 15 }, { wch: 25 },
      { wch: 40 }, { wch: 10 }, { wch: 25 }, { wch: 20 }, { wch: 15 }, { wch: 25 }, { wch: 30 }
    ];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Customer Visits");
    const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    const blob = new Blob([wbout], { type: 'application/octet-stream' });
    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = `Customer_Visits_${new Date().toISOString().slice(0, 10)}.xlsx`;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    alert(`✅ ${exportData.length} records exported!`);
  };

  const getFilteredVisits = () => {
    return customerVisits.filter((item) => {
      // Type filter
      if (visitTypeFilter !== "ALL" && item.customer_type !== visitTypeFilter) return false;

      // Date filter
      const date = String(item.visit_date || "").slice(0, 10);
      if (visitFromDate && date < visitFromDate) return false;
      if (visitToDate && date > visitToDate) return false;

      // Period filter
      if (visitReportPeriod === "MONTH" && visitFromDate) {
        if (date.slice(0, 7) !== visitFromDate.slice(0, 7)) return false;
      }
      if (visitReportPeriod === "YEAR" && visitFromDate) {
        if (date.slice(0, 4) !== visitFromDate.slice(0, 4)) return false;
      }

      // Search filter
      if (visitSearch.trim()) {
        const term = visitSearch.toLowerCase();
        const searchText = `
          ${item.company_name || ""}
          ${item.mobile || ""}
          ${item.email || ""}
          ${item.address || ""}
          ${item.remarks || ""}
          ${(item.persons || []).map(p => `${p.name} ${p.designation} ${p.mobile} ${p.email}`).join(" ")}
        `.toLowerCase();
        if (!searchText.includes(term)) return false;
      }

      return true;
    });
  };

  const printVisits = () => {
    const filtered = getFilteredVisits();
    if (filtered.length === 0) {
      alert("❌ No data to print.");
      return;
    }

    const printWindow = window.open('', '_blank', 'width=1100,height=800');
    if (!printWindow) {
      alert("Popup blocked! Please allow popups.");
      return;
    }

    let rows = "";
    filtered.forEach((visit) => {
      const persons = visit.persons || [];
      if (persons.length > 0) {
        persons.forEach((p, i) => {
          rows += `
            <tr>
              ${i === 0 ? `<td rowspan="${persons.length}">${formatDate(visit.visit_date)}</td>` : ""}
              ${i === 0 ? `<td rowspan="${persons.length}"><span class="badge">${visit.customer_type}</span></td>` : ""}
              ${i === 0 ? `<td rowspan="${persons.length}">${visit.company_name}</td>` : ""}
              ${i === 0 ? `<td rowspan="${persons.length}">${visit.mobile}</td>` : ""}
              <td>${p.name || "-"}</td>
              <td>${p.designation || "-"}</td>
              <td>${p.mobile || "-"}</td>
              <td>${p.email || "-"}</td>
            </tr>
          `;
        });
      } else {
        rows += `
          <tr>
            <td>${formatDate(visit.visit_date)}</td>
            <td><span class="badge">${visit.customer_type}</span></td>
            <td>${visit.company_name}</td>
            <td>${visit.mobile}</td>
            <td>-</td><td>-</td><td>-</td><td>-</td>
          </tr>
        `;
      }
    });

    printWindow.document.write(`
      <html>
        <head>
          <title>Customer Visits Report</title>
          <style>
            body { font-family: Arial, sans-serif; margin: 20px; }
            .company { text-align: center; font-size: 22px; font-weight: bold; }
            .subtitle { text-align: center; color: #666; font-size: 14px; margin-bottom: 20px; }
            table { width: 100%; border-collapse: collapse; margin-top: 20px; font-size: 12px; }
            th, td { border: 1px solid #333; padding: 6px 8px; text-align: left; }
            th { background: #102a43; color: white; }
            .badge { background: #1769aa; color: white; padding: 2px 8px; border-radius: 10px; font-size: 10px; }
            tfoot { background: #f0f0f0; font-weight: bold; }
          </style>
        </head>
        <body>
          <div class="company">${COMPANY.name}</div>
          <div class="subtitle">Customer Visits Report</div>
          <table>
            <thead>
              <tr>
                <th>Date</th>
                <th>Type</th>
                <th>Company</th>
                <th>Company Mobile</th>
                <th>Person Name</th>
                <th>Designation</th>
                <th>Person Mobile</th>
                <th>Person Email</th>
              </tr>
            </thead>
            <tbody>${rows}</tbody>
            <tfoot>
              <tr>
                <td colspan="8">TOTAL VISITS: ${filtered.length}</td>
              </tr>
            </tfoot>
          </table>
        </body>
      </html>
    `);
    printWindow.document.close();
    printWindow.focus();
    setTimeout(() => printWindow.print(), 500);
  };

  // =========================================================
  // CUSTOMER VISITS PAGE
  // =========================================================

  const renderCustomerVisitsPage = () => {
    const filtered = getFilteredVisits();

    return (
      <>
        <div className="pageTitle" style={{
          background: 'linear-gradient(135deg, #102a43 0%, #1a3a5c 100%)',
          padding: '25px 30px',
          borderRadius: '10px',
          color: 'white',
          marginBottom: '25px'
        }}>
          <div>
            <h2 style={{ color: 'white', margin: 0, fontSize: '24px' }}>📋 Customer Visit Entry</h2>
            <p style={{ color: '#b8d4e8', margin: '5px 0 0', fontSize: '13px' }}>
              Daily Customer Visit Records — New / Existing / Pipeline
            </p>
          </div>
        </div>

        {/* FORM */}
        <div className="card">
          <h3>{editingVisit ? "Edit Customer Visit" : "New Customer Visit"}</h3>

          <div className="sectionTitle">VISIT DETAILS</div>
          <div className="formGrid">
            <div className="field">
              <label>Visit Date *</label>
              <input
                type="date"
                value={visitForm.visit_date}
                onChange={(e) => updateVisitForm("visit_date", e.target.value)}
              />
            </div>

            <div className="field">
              <label>Customer Type *</label>
              <select
                value={visitForm.customer_type}
                onChange={(e) => updateVisitForm("customer_type", e.target.value)}
              >
                <option value="NEW CUSTOMER">🆕 NEW CUSTOMER</option>
                <option value="EXISTING CUSTOMER">🔄 EXISTING CUSTOMER</option>
                <option value="PIPLINE CUSTOMER">📊 PIPELINE CUSTOMER</option>
                <option value="OTHER">📌 OTHER</option>
              </select>
            </div>
          </div>

          <div className="sectionTitle">COMPANY / CUSTOMER DETAILS</div>
          <div className="formGrid">
            <div className="field full">
              <label>Company / Customer Name *</label>
              <input
                value={visitForm.company_name}
                onChange={(e) => updateVisitForm("company_name", e.target.value)}
                placeholder="ABC Industries Pvt. Ltd."
              />
            </div>

            <div className="field">
              <label>Mobile Number *</label>
              <input
                value={visitForm.mobile}
                onChange={(e) => updateVisitForm("mobile", e.target.value)}
                placeholder="9876543210"
                maxLength={10}
              />
            </div>

            <div className="field">
              <label>Email ID</label>
              <input
                type="email"
                value={visitForm.email}
                onChange={(e) => updateVisitForm("email", e.target.value)}
                placeholder="company@email.com"
              />
            </div>

            <div className="field full">
              <label>Address</label>
              <textarea
                value={visitForm.address}
                onChange={(e) => updateVisitForm("address", e.target.value)}
                placeholder="Full address"
              />
            </div>

            <div className="field full">
              <label>Remarks</label>
              <textarea
                value={visitForm.remarks}
                onChange={(e) => updateVisitForm("remarks", e.target.value)}
                placeholder="Visit purpose, notes..."
              />
            </div>
          </div>

          {/* PERSONS */}
          <div className="sectionTitle">👥 PERSONS CONTACTED</div>

          {visitForm.persons.map((person, idx) => (
            <div key={idx} style={{
              border: '1px solid #dfe6ed',
              padding: '12px',
              borderRadius: '8px',
              marginBottom: '12px',
              background: '#f8fafc'
            }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: '8px' }}>
                <strong style={{ color: '#102a43' }}>Person #{idx + 1}</strong>
                {visitForm.persons.length > 1 && (
                  <button
                    className="deleteBtn"
                    onClick={() => removePersonField(idx)}
                    style={{ padding: '3px 10px', fontSize: '11px' }}
                  >
                    ✕ REMOVE
                  </button>
                )}
              </div>
              <div className="formGrid">
                <div className="field">
                  <label>Person Name</label>
                  <input
                    value={person.name || ""}
                    onChange={(e) => updatePersonField(idx, "name", e.target.value)}
                    placeholder="Full Name"
                  />
                </div>
                <div className="field">
                  <label>Designation</label>
                  <input
                    value={person.designation || ""}
                    onChange={(e) => updatePersonField(idx, "designation", e.target.value)}
                    placeholder="Manager / Owner"
                  />
                </div>
                <div className="field">
                  <label>Mobile Number</label>
                  <input
                    value={person.mobile || ""}
                    onChange={(e) => updatePersonField(idx, "mobile", e.target.value)}
                    placeholder="9876543210"
                    maxLength={10}
                  />
                </div>
                <div className="field">
                  <label>Email ID</label>
                  <input
                    value={person.email || ""}
                    onChange={(e) => updatePersonField(idx, "email", e.target.value)}
                    placeholder="person@email.com"
                  />
                </div>
              </div>
            </div>
          ))}

          <button className="blueBtn" onClick={addPersonField} style={{ marginTop: '8px' }}>
            + ADD ANOTHER PERSON
          </button>

          <div className="formButtons" style={{ marginTop: '20px' }}>
            {editingVisit && (
              <button
                className="grayBtn"
                onClick={() => {
                  setEditingVisit(null);
                  setVisitForm({
                    id: null,
                    visit_date: new Date().toISOString().slice(0, 10),
                    customer_type: "NEW CUSTOMER",
                    company_name: "",
                    mobile: "",
                    email: "",
                    address: "",
                    remarks: "",
                    persons: [{ name: "", designation: "", mobile: "", email: "" }]
                  });
                }}
              >
                CANCEL
              </button>
            )}
            <button className="greenBtn" onClick={saveVisit}>
              {editingVisit ? "UPDATE VISIT" : "SAVE VISIT"}
            </button>
          </div>
        </div>

        {/* FILTERS */}
        <div className="card">
          <div className="sectionTitle">🔍 FILTERS & REPORT</div>
          <div className="formGrid">
            <div className="field">
              <label>Report Period</label>
              <select value={visitReportPeriod} onChange={(e) => setVisitReportPeriod(e.target.value)}>
                <option value="DAY">Day Wise</option>
                <option value="MONTH">Month Wise</option>
                <option value="YEAR">Year Wise</option>
                <option value="CUSTOM">Custom Date</option>
              </select>
            </div>
            <div className="field">
              <label>From Date</label>
              <input type="date" value={visitFromDate} onChange={(e) => setVisitFromDate(e.target.value)} />
            </div>
            <div className="field">
              <label>To Date</label>
              <input type="date" value={visitToDate} onChange={(e) => setVisitToDate(e.target.value)} />
            </div>
            <div className="field">
              <label>Customer Type</label>
              <select value={visitTypeFilter} onChange={(e) => setVisitTypeFilter(e.target.value)}>
                <option value="ALL">All Types</option>
                <option value="NEW CUSTOMER">New Customer</option>
                <option value="EXISTING CUSTOMER">Existing Customer</option>
                <option value="PIPLINE CUSTOMER">Pipeline Customer</option>
                <option value="OTHER">Other</option>
              </select>
            </div>
            <div className="field full">
              <label>Search</label>
              <input
                value={visitSearch}
                onChange={(e) => setVisitSearch(e.target.value)}
                placeholder="Search by company, mobile, person name..."
              />
            </div>
          </div>

          <div style={{ display: 'flex', gap: '12px', marginTop: '15px', flexWrap: 'wrap' }}>
            <button
              className="grayBtn"
              onClick={() => {
                setVisitSearch("");
                setVisitTypeFilter("ALL");
                setVisitFromDate("");
                setVisitToDate("");
                setVisitReportPeriod("DAY");
              }}
            >
              🔄 RESET
            </button>
            <button className="greenBtn" onClick={exportVisitsExcel}>
              📊 EXPORT EXCEL
            </button>
            <button className="printBtn" onClick={printVisits} style={{ background: '#1769aa' }}>
              🖨️ PRINT REPORT
            </button>
          </div>
        </div>

        {/* LIST */}
        <div className="card">
          <div className="listHeader">
            <div>
              <h2>Customer Visits List</h2>
              <p>Showing: {filtered.length} of {customerVisits.length}</p>
            </div>
          </div>

          <div className="tableWrapper">
            <table>
              <thead>
                <tr>
                  <th>Date</th>
                  <th>Type</th>
                  <th>Company</th>
                  <th>Mobile</th>
                  <th>Email</th>
                  <th>Persons</th>
                  <th>Action</th>
                </tr>
              </thead>
              <tbody>
                {filtered.map((item) => (
                  <tr key={item.id}>
                    <td>{formatDate(item.visit_date)}</td>
                    <td>
                      <span style={{
                        padding: '3px 10px',
                        borderRadius: '12px',
                        fontSize: '11px',
                        fontWeight: 'bold',
                        background:
                          item.customer_type === "NEW CUSTOMER" ? "#e8f5e9" :
                          item.customer_type === "EXISTING CUSTOMER" ? "#e3f2fd" :
                          item.customer_type === "PIPLINE CUSTOMER" ? "#fff3e0" : "#f3f4f6",
                        color:
                          item.customer_type === "NEW CUSTOMER" ? "#16855b" :
                          item.customer_type === "EXISTING CUSTOMER" ? "#1769aa" :
                          item.customer_type === "PIPLINE CUSTOMER" ? "#ed6c02" : "#666"
                      }}>
                        {item.customer_type}
                      </span>
                    </td>
                    <td><strong>{item.company_name}</strong></td>
                    <td>{item.mobile}</td>
                    <td>{item.email || "-"}</td>
                    <td>
                      {(item.persons || []).map((p, i) => (
                        <div key={i} style={{ fontSize: '11px' }}>
                          • {p.name || "-"} {p.designation ? `(${p.designation})` : ""}
                        </div>
                      ))}
                    </td>
                    <td>
                      <button className="editBtn" onClick={() => editVisit(item)}>EDIT</button>
{userRole === "ADMIN" && (
  <button className="deleteBtn" onClick={() => deleteVisit(item.id)}>DELETE</button>
)}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>

            {filtered.length === 0 && (
              <div className="empty">No customer visits found.</div>
            )}
          </div>
        </div>
      </>
    );
  };

// =========================================================
// DAILY TRACKING PAGE - WITH DRIVER NUMBER & LOCATION
// =========================================================

const renderDailyTrackingPage = () => {
  // =====================================================
  // HELPER FUNCTIONS
  // =====================================================

  // 🔥 SIRF UN VEHICLES KO SHOW KARO JINKE TRIPS HAIN
  const activeVehicles = vehicles.filter((v) => {
    const hasTrip = trips.some((t) => String(t.vehicleId) === String(v.id));
    return hasTrip;
  });

  // 🔥 VEHICLE KA LATEST STATUS FETCH KARO
  const getVehicleStatus = (vehicleId) => {
    const vehicleTrips = trips.filter((t) => String(t.vehicleId) === String(vehicleId));
    if (vehicleTrips.length === 0) return { status: "NOT DISPATCHED", color: "#6b7280", bg: "#f3f4f6" };
    
    const latestTrip = vehicleTrips.sort((a, b) => 
      new Date(b.tripDate) - new Date(a.tripDate)
    )[0];
    
    const statusMap = {
      "DISPATCHED": { status: "🚀 Dispatched", color: "#1769aa", bg: "#e3f2fd" },
      "IN TRANSIT": { status: "🚛 In Transit", color: "#ed6c02", bg: "#fff3e0" },
      "RECEIVED": { status: "📦 Received", color: "#16855b", bg: "#e8f5e9" },
      "DELIVERED": { status: "✅ Delivered", color: "#16855b", bg: "#e8f5e9" },
      "CANCELLED": { status: "❌ Cancelled", color: "#c62828", bg: "#ffebee" },
    };
    
    return statusMap[latestTrip.status] || { status: latestTrip.status || "UNKNOWN", color: "#6b7280", bg: "#f3f4f6" };
  };

  // 🔥 HAR VEHICLE KA LATEST TRIP
  const getLatestTrip = (vehicleId) => {
    const vehicleTrips = trips.filter((t) => String(t.vehicleId) === String(vehicleId));
    if (vehicleTrips.length === 0) return null;
    return vehicleTrips.sort((a, b) => new Date(b.tripDate) - new Date(a.tripDate))[0];
  };

  const getTripCount = (vehicleId) => {
    return trips.filter((t) => String(t.vehicleId) === String(vehicleId)).length;
  };

  // 🔥 IN TRANSIT VEHICLES FILTER (SIRF IN TRANSIT / DISPATCHED)
  const inTransitVehicles = activeVehicles.filter((v) => {
    const status = getVehicleStatus(v.id);
    return status.status.includes("Transit") || status.status.includes("Dispatched");
  });

  // =====================================================
  // FILTER VEHICLES
  // =====================================================

  const filteredVehicles = inTransitVehicles.filter((v) => {
    if (!dailyTrackingSearch.trim()) return true;
    const search = dailyTrackingSearch.toLowerCase().trim();
    return (
      v.vehicleNo?.toLowerCase().includes(search) ||
      v.driverName?.toLowerCase().includes(search) ||
      v.driverMobile?.toLowerCase().includes(search) ||
      v.ownerName?.toLowerCase().includes(search) ||
      v.vehicleType?.toLowerCase().includes(search)
    );
  });

  // =====================================================
  // UPDATE LOCATION FUNCTION
  // =====================================================

  const handleUpdateLocation = async (vehicleId, currentLocation) => {
    try {
      const latestTrip = getLatestTrip(vehicleId);
      if (!latestTrip) {
        alert("❌ No trip found for this vehicle.");
        return;
      }

      const { error } = await supabase
        .from('trips')
        .update({ 
          currentLocation: currentLocation,
          lastUpdated: new Date().toISOString()
        })
        .eq('id', latestTrip.id);

      if (error) throw error;
      
      alert(`✅ Location updated to "${currentLocation}" successfully!`);
      await loadAllData();
    } catch (e) {
      alert("❌ Error: " + e.message);
    }
  };

  // =====================================================
  // UPDATE STATUS FUNCTION
  // =====================================================

  const handleStatusUpdate = async (vehicleId, newStatus) => {
    try {
      const latestTrip = getLatestTrip(vehicleId);
      if (!latestTrip) {
        alert("❌ No trip found for this vehicle.");
        return;
      }

      const { error } = await supabase
        .from('trips')
        .update({ status: newStatus })
        .eq('id', latestTrip.id);

      if (error) throw error;
      
      alert(`✅ Status updated to ${newStatus} successfully!`);
      await loadAllData();
    } catch (e) {
      alert("❌ Error: " + e.message);
    }
  };

  // =====================================================
  // STATISTICS
  // =====================================================

  const totalVehicles = activeVehicles.length;
  const inTransit = inTransitVehicles.length;
  const delivered = activeVehicles.filter(v => getVehicleStatus(v.id).status.includes("Delivered") || getVehicleStatus(v.id).status.includes("Received")).length;
  const pending = totalVehicles - delivered;

  // =====================================================
  // RENDER
  // =====================================================

  return (
    <>
      {/* PAGE HEADER */}
      <div className="pageTitle" style={{
        background: 'linear-gradient(135deg, #0a1628 0%, #1a3a5c 50%, #2d6a9f 100%)',
        padding: '30px 35px',
        borderRadius: '16px',
        color: 'white',
        marginBottom: '30px',
        boxShadow: '0 8px 32px rgba(0,0,0,0.15)',
        position: 'relative',
        overflow: 'hidden'
      }}>
        <div style={{ position: 'relative', zIndex: 2 }}>
          <h2 style={{ color: 'white', margin: 0, fontSize: '28px', fontWeight: '700', letterSpacing: '-0.5px' }}>
            🚚 Live Fleet Tracking
          </h2>
          <p style={{ color: 'rgba(255,255,255,0.8)', margin: '8px 0 0', fontSize: '14px', fontWeight: '300' }}>
            Real-time vehicle monitoring & location tracking
          </p>
        </div>
        <div style={{
          position: 'absolute',
          right: '-20px',
          top: '-20px',
          width: '150px',
          height: '150px',
          borderRadius: '50%',
          background: 'rgba(255,255,255,0.05)',
          zIndex: 1
        }} />
        <div style={{
          position: 'absolute',
          right: '60px',
          bottom: '-40px',
          width: '100px',
          height: '100px',
          borderRadius: '50%',
          background: 'rgba(255,255,255,0.03)',
          zIndex: 1
        }} />
      </div>

      {/* STATISTICS CARDS */}
      <div style={{
        display: 'grid',
        gridTemplateColumns: 'repeat(auto-fit, minmax(180px, 1fr))',
        gap: '16px',
        marginBottom: '25px'
      }}>
        <div className="dashboardCard" style={{ padding: '18px 20px', background: 'white', borderRadius: '12px', boxShadow: '0 2px 8px rgba(0,0,0,0.06)' }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
            <div style={{ fontSize: '28px' }}>🚛</div>
            <div>
              <div style={{ fontSize: '22px', fontWeight: '700', color: '#102a43' }}>{totalVehicles}</div>
              <div style={{ fontSize: '12px', color: '#6b7280' }}>Total Vehicles</div>
            </div>
          </div>
        </div>
        <div className="dashboardCard" style={{ padding: '18px 20px', background: 'white', borderRadius: '12px', boxShadow: '0 2px 8px rgba(0,0,0,0.06)' }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
            <div style={{ fontSize: '28px' }}>🔄</div>
            <div>
              <div style={{ fontSize: '22px', fontWeight: '700', color: '#ed6c02' }}>{inTransit}</div>
              <div style={{ fontSize: '12px', color: '#6b7280' }}>In Transit</div>
            </div>
          </div>
        </div>
        <div className="dashboardCard" style={{ padding: '18px 20px', background: 'white', borderRadius: '12px', boxShadow: '0 2px 8px rgba(0,0,0,0.06)' }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
            <div style={{ fontSize: '28px' }}>✅</div>
            <div>
              <div style={{ fontSize: '22px', fontWeight: '700', color: '#16855b' }}>{delivered}</div>
              <div style={{ fontSize: '12px', color: '#6b7280' }}>Delivered</div>
            </div>
          </div>
        </div>
        <div className="dashboardCard" style={{ padding: '18px 20px', background: 'white', borderRadius: '12px', boxShadow: '0 2px 8px rgba(0,0,0,0.06)' }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
            <div style={{ fontSize: '28px' }}>⏳</div>
            <div>
              <div style={{ fontSize: '22px', fontWeight: '700', color: '#c62828' }}>{pending}</div>
              <div style={{ fontSize: '12px', color: '#6b7280' }}>Pending</div>
            </div>
          </div>
        </div>
      </div>

      {/* SEARCH & FILTER */}
      <div className="card" style={{ padding: '20px 24px', marginBottom: '25px', borderRadius: '12px', boxShadow: '0 2px 8px rgba(0,0,0,0.06)' }}>
        <div style={{ display: 'flex', gap: '14px', flexWrap: 'wrap', alignItems: 'center' }}>
          <div style={{ flex: 1, minWidth: '200px', position: 'relative' }}>
            <span style={{ position: 'absolute', left: '12px', top: '50%', transform: 'translateY(-50%)', fontSize: '16px' }}>🔍</span>
            <input
              type="text"
              value={dailyTrackingSearch}
              onChange={(e) => setDailyTrackingSearch(e.target.value)}
              placeholder="Search by Vehicle No, Driver, Owner, Mobile..."
              style={{
                width: '100%',
                padding: '11px 14px 11px 40px',
                border: '2px solid #e5e7eb',
                borderRadius: '10px',
                fontSize: '14px',
                outline: 'none',
                transition: 'all 0.2s',
                background: '#fafbfc'
              }}
              onFocus={(e) => e.target.style.borderColor = '#1769aa'}
              onBlur={(e) => e.target.style.borderColor = '#e5e7eb'}
            />
          </div>
          <button
            onClick={() => {
              setDailyTrackingSearch("");
            }}
            style={{
              padding: '11px 20px',
              background: '#f3f4f6',
              border: 'none',
              borderRadius: '10px',
              fontSize: '13px',
              fontWeight: '600',
              color: '#4b5563',
              cursor: 'pointer',
              transition: 'all 0.2s'
            }}
            onMouseEnter={(e) => e.target.style.background = '#e5e7eb'}
            onMouseLeave={(e) => e.target.style.background = '#f3f4f6'}
          >
            🔄 Reset
          </button>
        </div>
      </div>

      {/* VEHICLE CARDS GRID */}
      {filteredVehicles.length === 0 ? (
        <div className="card" style={{ padding: '60px 30px', textAlign: 'center', borderRadius: '12px' }}>
          <div style={{ fontSize: '48px', marginBottom: '12px' }}>🚫</div>
          <h3 style={{ color: '#102a43', margin: '0 0 8px 0', fontSize: '20px' }}>No Vehicles In Transit</h3>
          <p style={{ color: '#6b7280', margin: '0', fontSize: '14px' }}>
            {dailyTrackingSearch ? `No results for "${dailyTrackingSearch}"` : 'No vehicles currently in transit.'}
          </p>
        </div>
      ) : (
        <div style={{
          display: 'grid',
          gridTemplateColumns: 'repeat(auto-fill, minmax(380px, 1fr))',
          gap: '20px'
        }}>
          {filteredVehicles.map((vehicle) => {
            const statusInfo = getVehicleStatus(vehicle.id);
            const latestTrip = getLatestTrip(vehicle.id);
            const tripCount = getTripCount(vehicle.id);

            return (
              <div key={vehicle.id} className="card" style={{
                padding: '20px',
                borderRadius: '14px',
                boxShadow: '0 2px 12px rgba(0,0,0,0.07)',
                borderLeft: `4px solid ${statusInfo.color}`,
                transition: 'all 0.3s ease',
                background: 'white',
                position: 'relative',
                overflow: 'hidden'
              }}
              onMouseEnter={(e) => {
                e.currentTarget.style.boxShadow = '0 8px 30px rgba(0,0,0,0.12)';
                e.currentTarget.style.transform = 'translateY(-3px)';
              }}
              onMouseLeave={(e) => {
                e.currentTarget.style.boxShadow = '0 2px 12px rgba(0,0,0,0.07)';
                e.currentTarget.style.transform = 'translateY(0)';
              }}>
                {/* Header */}
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', marginBottom: '12px' }}>
                  <div>
                    <h3 style={{ margin: '0', fontSize: '20px', fontWeight: '700', color: '#102a43', letterSpacing: '-0.3px' }}>
                      {vehicle.vehicleNo}
                    </h3>
                    <div style={{ display: 'flex', gap: '8px', marginTop: '4px', flexWrap: 'wrap' }}>
                      <span style={{ fontSize: '12px', color: '#6b7280', background: '#f3f4f6', padding: '2px 10px', borderRadius: '4px' }}>
                        🚗 {vehicle.vehicleType || 'N/A'}
                      </span>
                      <span style={{ fontSize: '12px', color: '#6b7280', background: '#f3f4f6', padding: '2px 10px', borderRadius: '4px' }}>
                        📦 {tripCount} Trip{tripCount > 1 ? 's' : ''}
                      </span>
                    </div>
                  </div>
                  <span style={{
                    padding: '4px 14px',
                    borderRadius: '20px',
                    fontSize: '12px',
                    fontWeight: '600',
                    background: statusInfo.bg,
                    color: statusInfo.color,
                    whiteSpace: 'nowrap'
                  }}>
                    {statusInfo.status}
                  </span>
                </div>

                {/* Driver, Owner & Mobile Details */}
                <div style={{ padding: '12px 14px', background: '#f8fafc', borderRadius: '8px', marginBottom: '12px' }}>
                  <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '8px' }}>
                    <div>
                      <span style={{ fontSize: '11px', color: '#6b7280' }}>👤 Owner</span>
                      <div style={{ fontSize: '14px', fontWeight: '500', color: '#102a43' }}>{vehicle.ownerName || '-'}</div>
                    </div>
                    <div>
                      <span style={{ fontSize: '11px', color: '#6b7280' }}>🧑‍✈️ Driver</span>
                      <div style={{ fontSize: '14px', fontWeight: '500', color: '#102a43' }}>
                        {vehicle.driverName || '-'}
                      </div>
                    </div>
                    {/* 🔥 DRIVER MOBILE NUMBER - SEPARATE ROW */}
                    <div style={{ gridColumn: 'span 2' }}>
                      <span style={{ fontSize: '11px', color: '#6b7280' }}>📱 Driver Mobile</span>
                      <div style={{ 
                        fontSize: '15px', 
                        fontWeight: '600', 
                        color: '#1769aa',
                        display: 'flex',
                        alignItems: 'center',
                        gap: '8px'
                      }}>
                        {vehicle.driverMobile || '-'}
                        {vehicle.driverMobile && (
                          <a 
                            href={`tel:${vehicle.driverMobile}`}
                            style={{
                              fontSize: '12px',
                              background: '#e3f2fd',
                              padding: '2px 10px',
                              borderRadius: '4px',
                              color: '#1769aa',
                              textDecoration: 'none'
                            }}
                          >
                            📞 Call
                          </a>
                        )}
                      </div>
                    </div>
                  </div>
                </div>

                {/* Trip Details with Location */}
                {latestTrip && (
                  <div style={{ padding: '10px 14px', background: '#f0f7ff', borderRadius: '8px', marginBottom: '14px' }}>
                    <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1fr', gap: '6px' }}>
                      <div>
                        <span style={{ fontSize: '10px', color: '#6b7280', textTransform: 'uppercase', letterSpacing: '0.3px' }}>Route</span>
                        <div style={{ fontSize: '13px', fontWeight: '500', color: '#102a43' }}>
                          {latestTrip.from || '-'} → {latestTrip.to || '-'}
                        </div>
                      </div>
                      <div>
                        <span style={{ fontSize: '10px', color: '#6b7280', textTransform: 'uppercase', letterSpacing: '0.3px' }}>Bilty</span>
                        <div style={{ fontSize: '13px', fontWeight: '500', color: '#102a43' }}>{latestTrip.biltyNo || '-'}</div>
                      </div>
                      <div>
                        <span style={{ fontSize: '10px', color: '#6b7280', textTransform: 'uppercase', letterSpacing: '0.3px' }}>Freight</span>
                        <div style={{ fontSize: '13px', fontWeight: '500', color: '#102a43' }}>₹{money(latestTrip.lorryFreight)}</div>
                      </div>
                    </div>
                    
                    {/* 🔥 CURRENT LOCATION - EDITABLE */}
                    <div style={{ 
                      marginTop: '10px', 
                      padding: '10px', 
                      background: '#e3f2fd', 
                      borderRadius: '6px',
                      display: 'flex',
                      alignItems: 'center',
                      justifyContent: 'space-between',
                      gap: '10px',
                      flexWrap: 'wrap'
                    }}>
                      <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                        <span style={{ fontSize: '16px' }}>📍</span>
                        <div>
                          <span style={{ fontSize: '11px', color: '#6b7280' }}>Current Location</span>
                          <div style={{ fontSize: '14px', fontWeight: '600', color: '#102a43' }}>
                            {latestTrip.currentLocation || '📍 Update Location'}
                          </div>
                        </div>
                      </div>
                      
                      {/* 🔥 UPDATE LOCATION BUTTON */}
                      <button
                        style={{
                          padding: '6px 14px',
                          background: '#1769aa',
                          color: 'white',
                          border: 'none',
                          borderRadius: '6px',
                          fontSize: '12px',
                          cursor: 'pointer',
                          fontWeight: '500'
                        }}
                        onClick={() => {
                          const location = prompt(`Enter current location for ${vehicle.vehicleNo}:`, latestTrip.currentLocation || '');
                          if (location !== null && location.trim() !== '') {
                            handleUpdateLocation(vehicle.id, location.trim());
                          }
                        }}
                      >
                        ✏️ Update Location
                      </button>
                    </div>
                  </div>
                )}

                {/* Action Buttons */}
                <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap', marginTop: '4px' }}>
                  <button
                    className="blueBtn"
                    onClick={() => handleStatusUpdate(vehicle.id, "DISPATCHED")}
                    style={{ padding: '6px 14px', fontSize: '12px', borderRadius: '8px', flex: 1, minWidth: '70px' }}
                  >
                    🚀 Dispatch
                  </button>
                  <button
                    className="blueBtn"
                    onClick={() => handleStatusUpdate(vehicle.id, "IN TRANSIT")}
                    style={{ padding: '6px 14px', fontSize: '12px', borderRadius: '8px', flex: 1, minWidth: '70px', background: '#ed6c02', borderColor: '#ed6c02' }}
                  >
                    🚛 Transit
                  </button>
                  <button
                    className="greenBtn"
                    onClick={() => handleStatusUpdate(vehicle.id, "DELIVERED")}
                    style={{ padding: '6px 14px', fontSize: '12px', borderRadius: '8px', flex: 1, minWidth: '70px' }}
                  >
                    ✅ Deliver
                  </button>
                </div>
              </div>
            );
          })}
        </div>
      )}

      {/* FOOTER STATS */}
      <div style={{
        marginTop: '30px',
        padding: '16px 20px',
        background: 'white',
        borderRadius: '12px',
        boxShadow: '0 2px 8px rgba(0,0,0,0.06)',
        display: 'flex',
        justifyContent: 'space-between',
        alignItems: 'center',
        flexWrap: 'wrap',
        gap: '10px'
      }}>
        <div style={{ fontSize: '13px', color: '#6b7280' }}>
          Showing <strong style={{ color: '#102a43' }}>{filteredVehicles.length}</strong> vehicles in transit
        </div>
        <div style={{ display: 'flex', gap: '16px', fontSize: '12px' }}>
          <span>🟦 <span style={{ color: '#102a43' }}>Dispatched</span></span>
          <span>🟧 <span style={{ color: '#102a43' }}>In Transit</span></span>
          <span>🟩 <span style={{ color: '#102a43' }}>Delivered</span></span>
        </div>
      </div>
    </>
  );
};
  // =========================================================
  // PROFESSIONAL BILTY PRINT
  // =========================================================
const renderPrintBilty = () => {
    const firmInfo = getFirmInfo(currentFirm, COMPANY);
    if (!printBilty) return null;

    const balance =
      Number(printBilty.freight || 0) -
      Number(printBilty.advance || 0);

    return (

      <div className="printOverlay">
        <div className="printDocument biltyPrintDocument">
          <div className="printHeader">
            <h1>{firmInfo.name}</h1>
<p>{firmInfo.address}</p>
<p><strong>Mobile:</strong> {firmInfo.mobile}</p>


            <p>
              <strong>GSTIN/UIN:</strong>{" "}
              {firmInfo.gst}{" "} // 
              | <strong>State:</strong>{" "}
              {firmInfo.state}{" "} // 
              | <strong>Code:</strong>{" "}
              {firmInfo.code} // 
            </p>

            <p>
              <strong>E-Mail:</strong>{" "}
              {firmInfo.email} // 
            </p>
          </div>

          <div className="printTitle">
            CONSIGNMENT NOTE / BILTY
          </div>

          <div className="printSubTitle">
            TRANSPORT DOCUMENT
          </div>

          <div className="printInfo">
            <div>
              <strong>Bilty / CN Number</strong>
              <br />
              {printBilty.bilty}
            </div>

            <div>
              <strong>Booking Date</strong>
              <br />
              {formatDate(printBilty.date)}
            </div>
          </div>

          <div className="printParties">
            <div>
              <h3>CONSIGNOR — SENDER</h3>

              <strong>
                {printBilty.consignor}
              </strong>

              <p>
                {printBilty.consignorAddress}
              </p>

              <p>
                <strong>GSTIN:</strong>{" "}
                {printBilty.consignorGST}
              </p>
            </div>

            <div>
              <h3>CONSIGNEE — RECEIVER</h3>

              <strong>
                {printBilty.consignee}
              </strong>

              <p>
                {printBilty.consigneeAddress}
              </p>

              <p>
                <strong>GSTIN:</strong>{" "}
                {printBilty.consigneeGST}
              </p>
            </div>
          </div>

          <table className="printTable">
            <tbody>
              <tr>
                <th>FROM / PICKUP</th>
                <th>TO / DELIVERY</th>
                <th>VEHICLE NO.</th>
                <th>VEHICLE TYPE</th>
              </tr>

              <tr>
                <td>{printBilty.pickup}</td>
                <td>{printBilty.delivery}</td>
                <td>{printBilty.vehicle}</td>
                <td>{printBilty.vehicleType}</td>
              </tr>

              <tr>
                <th>MATERIAL</th>
                <th>ACTUAL WEIGHT</th>
                <th>CHARGE WEIGHT</th>
                <th>DRIVER</th>
              </tr>

              <tr>
                <td>{printBilty.material}</td>

                <td>
  {printBilty.actualWeight ? `${Number(printBilty.actualWeight).toLocaleString("en-IN")} KG` : "-"}
</td>

<td>
  {printBilty.chargeWeight ? `${Number(printBilty.chargeWeight).toLocaleString("en-IN")} KG` : "-"}
</td>

                <td>
                  {printBilty.driver}
                  <br />
                  {printBilty.driverMobile}
                </td>
              </tr>
            </tbody>
          </table>

        <table className="freightTable">
  <tbody>
    <tr>
      <th>FREIGHT DETAILS</th>
      <th>AMOUNT</th>
    </tr>

    {/* 🔥 SIRF TBB AT BKG — Freight amount HIDDEN */}
    <tr>
      <td>FREIGHT</td>
      <td><strong>TBB AT BKG</strong></td>
    </tr>

    {/* 🔥 ADVANCE bhi hide karna hai to ye hatao, warna ye rakho */}
    <tr>
      <td>ADVANCE RECEIVED</td>
      <td><strong>TBB AT BKG</strong></td>
    </tr>

    {/* 🔥 BALANCE bhi hide karna hai to ye hatao, warna ye rakho */}
    <tr>
      <th>BALANCE FREIGHT PAYABLE</th>
      <th>TBB AT BKG</th>
    </tr>
  </tbody>
</table>

          <table className="printTable">
            <tbody>
              <tr>
                <th>LOADING DATE</th>
                <th>EXPECTED DELIVERY</th>
                <th>STATUS</th>
              </tr>

              <tr>
                <td>
                  {formatDate(
                    printBilty.loadingDate
                  )}
                </td>

                <td>
                  {formatDate(
                    printBilty.expectedDelivery
                  )}
                </td>

                <td>{printBilty.status}</td>
              </tr>
            </tbody>
          </table>

          <div className="remarks">
            <strong>
              REMARKS / SPECIAL INSTRUCTIONS
            </strong>

            <p>
              {printBilty.remarks || "-"}
            </p>
          </div>

          <div className="terms">
            <h3>TERMS & CONDITIONS</h3>

            <ol>
              <li>
                Goods are transported at owner's
                risk unless otherwise agreed in
                writing.
              </li>

              <li>
                Consignor is responsible for
                correct description, quantity,
                weight and value of goods.
              </li>

              <li>
                Shortage or damage should be
                reported at the time of delivery.
              </li>

              <li>
                Freight and other charges are
                payable as agreed.
              </li>

              <li>
                Delivery will be made against
                proper acknowledgement from
                consignee.
              </li>

              <li>
                This Consignment Note is subject
                to applicable transport laws and
                regulations.
              </li>
            </ol>
          </div>

          <div className="signatures">
            <div>
              <strong>CONSIGNOR / SENDER</strong>
              <div className="signatureSpace">
                Signature
              </div>
            </div>

            <div>
              <strong>DRIVER / RECEIVER</strong>
              <div className="signatureSpace">
                Signature
              </div>
            </div>

            <div>
              <strong>
            FOR {firmInfo.name} //
              </strong>
              <div className="signatureSpace">
                Authorized Signatory
              </div>
            </div>
          </div>

          <p className="computerGenerated">
            This is a computer generated transport
            document.
          </p>

          <div className="printButtons">
            <button
              className="greenBtn"
              onClick={() => window.print()}
            >
              PRINT BILTY
            </button>

            <button
              className="grayBtn"
              onClick={() => setPrintBilty(null)}
            >
              CLOSE
            </button>
          </div>
        </div>
      </div>
    );
  };

  // =========================================================
// 🔥 SEND TRIP DETAILS VIA WHATSAPP
// =========================================================
const sendTripWhatsApp = (trip, phone) => {
    const firmInfo = getFirmInfo(currentFirm, COMPANY); // 🔥 YE LINE ADD KARO

  // Saari bilty numbers nikalo
  let biltyNumbers = "";
  if (Array.isArray(trip.selectedBilties) && trip.selectedBilties.length > 0) {
    biltyNumbers = trip.selectedBilties
      .map(bId => {
        const b = bilties.find(x => String(x.id) === String(bId));
        return b ? b.bilty : null;
      })
      .filter(Boolean)
      .join(", ");
  } else {
    biltyNumbers = trip.biltyNo || "-";
  }

  // Calculations
  const hire = Number(trip.lorryFreight || 0);
  const advance = Number(trip.advance || 0);
  const challanDeduction = Number(trip.challanBiltyDeduction || trip.lhbOther || 0);
  
  const totalAdditions = 
    Number(trip.damageAddition || 0) + 
    Number(trip.haltingAddition || 0) + 
    Number(trip.otherAddition || 0);
  
  const totalDeductions = 
    Number(trip.damageDeduction || 0) + 
    Number(trip.haltingDeduction || 0) + 
    Number(trip.otherDeduction || 0);
  
  const finalHire = hire + totalAdditions - totalDeductions;
  const balance = finalHire - advance;

  // 🔥 WHATSAPP MESSAGE TEMPLATE
  const message = 
`🚛 *${firmInfo.name}*
━━━━━━━━━━━━━━━━━━━━

*TRIP DETAILS*

📋 *Trip No:* ${trip.tripNo || "-"}
📅 *Trip Date:* ${formatDate(trip.tripDate)}
🧾 *Bilty No(s):* ${biltyNumbers}

━━━━━━━━━━━━━━━━━━━━

🚚 *Vehicle No:* ${trip.vehicleNo || "-"}
🚗 *Vehicle Type:* ${trip.vehicleType || "-"}
👤 *Driver:* ${trip.driverName || "-"}
📞 *Driver Mobile:* ${trip.driverMobile || "-"}

━━━━━━━━━━━━━━━━━━━━

📍 *From:* ${trip.from || "-"}
🎯 *To:* ${trip.to || "-"}

━━━━━━━━━━━━━━━━━━━━

💰 *LORRY HIRE DETAILS*

🚛 Lorry Hire: ₹${money(hire)}
${advance > 0 ? `💵 Advance Paid: ₹${money(advance)}\n` : ""}${totalAdditions > 0 ? `➕ Additions: ₹${money(totalAdditions)}\n` : ""}${totalDeductions > 0 ? `➖ Deductions: ₹${money(totalDeductions)}\n` : ""}${challanDeduction > 0 ? `📄 Challan Deduction: ₹${money(challanDeduction)}\n` : ""}
━━━━━━━━━━━━━━━━━━━━

✅ *Final Lorry Hire:* ₹${money(finalHire)}
🔴 *Balance Payable:* ₹${money(balance)}

━━━━━━━━━━━━━━━━━━━━

${trip.brokerName ? `🤝 Broker: ${trip.brokerName}\n` : ""}${trip.remarks ? `📝 Remarks: ${trip.remarks}\n` : ""}
🙏 *Thank You!*`;

  // WhatsApp URL open karo
  const cleanPhone = phone.replace(/[^0-9]/g, "");
  const whatsappUrl = `https://wa.me/91${cleanPhone}?text=${encodeURIComponent(message)}`;
  
  window.open(whatsappUrl, "_blank");
};

  // =========================================================
  // PROFESSIONAL TRIP PRINT - UPDATED WITH HALTING ADDITION
  // IMPORTANT: BOOKING FREIGHT + MARGIN NOT PRINTED
  // =========================================================

  const renderPrintTrip = () => {
    if (!printTrip) return null;
      const firmInfo = getFirmInfo(currentFirm, COMPANY); // 🔥 YE LINE ADD KARO


    const hire = Number(printTrip.lorryFreight || 0);
    const advance = Number(printTrip.advance || 0);

    // 🔥 INDIVIDUAL ADDITIONS & DEDUCTIONS
    const damageAddition = Number(printTrip.damageAddition || 0);
    const haltingAddition = Number(printTrip.haltingAddition || 0);
    const otherAddition = Number(printTrip.otherAddition || 0);

    const damageDeduction = Number(printTrip.damageDeduction || 0);
    const haltingDeduction = Number(printTrip.haltingDeduction || 0);
    const otherDeduction = Number(printTrip.otherDeduction || 0);

    const totalAdditions = damageAddition + haltingAddition + otherAddition;
    const totalDeductions = damageDeduction + haltingDeduction + otherDeduction;

    const finalHire = hire + totalAdditions - totalDeductions;
    const balance = finalHire - advance;

    return (
      <div className="printOverlay">
        <div className="printDocument tripPrintDocument">
          <div className="printHeader">
            <h1>{firmInfo.name}</h1> // 
            <p>{firmInfo.address}</p> // 
            <p><strong>Mobile:</strong> {firmInfo.mobile}</p> // 
            <p><strong>GSTIN/UIN:</strong> {firmInfo.gst} | <strong>State:</strong> {firmInfo.state}</p> // 
            <p><strong>E-Mail:</strong> {firmInfo.email}</p> // 
          </div>

          <div className="printTitle">TRIP / DISPATCH DOCUMENT</div>
          <div className="printSubTitle">LORRY HIRE / TRANSPORT DISPATCH</div>

          <div className="printInfo">
            <div>
              <strong>Trip Number</strong>
              <br />
              {printTrip.tripNo}
            </div>
            <div>
              <strong>Trip Date</strong>
              <br />
              {formatDate(printTrip.tripDate)}
            </div>
                     <div>
  <strong>Bilty Number(s)</strong>
  <br />
  {Array.isArray(printTrip.selectedBilties) && printTrip.selectedBilties.length > 0 ? (
    <div>
      {printTrip.selectedBilties.map((bId, idx) => {
        const b = bilties.find(x => String(x.id) === String(bId));
        return b ? (
          <div key={idx} style={{ fontSize: '11px', lineHeight: '1.5', fontWeight: 'bold' }}>
            {b.bilty}
          </div>
        ) : null;
      })}
    </div>
  ) : (
    printTrip.biltyNo || "-"
  )}
</div>
          </div>

          <div className="printParties">
            <div>
              <h3>ROUTE</h3>
              <p><strong>FROM:</strong> {printTrip.from}</p>
              <p><strong>TO:</strong> {printTrip.to}</p>
            </div>
            <div>
              <h3>BROKER</h3>
              <strong>{printTrip.brokerName || "-"}</strong>
              <p>Dispatch Status: {printTrip.status}</p>
            </div>
          </div>

          <table className="printTable">
            <tbody>
              <tr>
                <th>VEHICLE NO.</th>
                <th>VEHICLE TYPE</th>
                <th>DRIVER NAME</th>
                <th>DRIVER MOBILE</th>
              </tr>
              <tr>
                <td>{printTrip.vehicleNo}</td>
                <td>{printTrip.vehicleType}</td>
                <td>{printTrip.driverName}</td>
                <td>{printTrip.driverMobile}</td>
              </tr>
            </tbody>
          </table>
          {/* 🔥 UPDATED: LORRY HIRE WITH HALTING ADDITION */}
          <table className="freightTable">
            <tbody>
              <tr>
                <th>LORRY HIRE DETAILS</th>
                <th>AMOUNT</th>
              </tr>

              {/* Base Lorry Freight */}
              <tr>
                <td><strong>Lorry Freight / Hire</strong></td>
                <td><strong>₹{money(hire)}</strong></td>
              </tr>

              {/* 🔥 ADVANCE - SEPARATE */}
              <tr style={{ background: '#fff3e0' }}>
                <td><strong style={{ color: '#c62828' }}>ADVANCE PAID</strong></td>
                <td><strong style={{ color: '#c62828' }}>₹{money(advance)}</strong></td>
              </tr>

              {/* 🔥 HALTING ADDITION - SEPARATE */}
              <tr style={{ background: '#e3f2fd' }}>
                <td><strong style={{ color: '#1769aa' }}>HALTING ADDITION</strong></td>
                <td><strong style={{ color: '#1769aa' }}>₹{money(haltingAddition)}</strong></td>
              </tr>

              {/* Damage Addition - Only if > 0 */}
              {damageAddition > 0 && (
                <tr>
                  <td>Damage Addition</td>
                  <td>₹{money(damageAddition)}</td>
                </tr>
              )}

              {/* Other Addition - Only if > 0 */}
              {otherAddition > 0 && (
                <tr>
                  <td>Other Addition</td>
                  <td>₹{money(otherAddition)}</td>
                </tr>
              )}

              {/* Damage Deduction - Only if > 0 */}
              {damageDeduction > 0 && (
                <tr>
                  <td>Damage Deduction</td>
                  <td>₹{money(damageDeduction)}</td>
                </tr>
              )}

              {/* Halting Deduction - Only if > 0 */}
              {haltingDeduction > 0 && (
                <tr>
                  <td>Halting Deduction</td>
                  <td>₹{money(haltingDeduction)}</td>
                </tr>
              )}

              {/* Other Deduction - Only if > 0 */}
              {otherDeduction > 0 && (
                <tr>
                  <td>Other Deduction</td>
                  <td>₹{money(otherDeduction)}</td>
                </tr>
              )}

              {/* Total Addition */}
              <tr style={{ background: '#e8f5e9' }}>
                <td><strong>Total Addition</strong></td>
                <td><strong>₹{money(totalAdditions)}</strong></td>
              </tr>

              {/* Total Deduction */}
              <tr style={{ background: '#ffebee' }}>
                <td><strong>Total Deduction</strong></td>
                <td><strong>₹{money(totalDeductions)}</strong></td>
              </tr>

              {/* 🔥 FINAL LORRY HIRE */}
              <tr style={{ background: '#102a43', color: 'white' }}>
                <th style={{ color: 'white' }}>FINAL LORRY HIRE</th>
                <th style={{ color: 'white' }}>₹{money(finalHire)}</th>
              </tr>

              {/* 🔥 BALANCE PAYABLE */}
              <tr style={{ background: '#c62828', color: 'white' }}>
                <th style={{ color: 'white', fontSize: '16px' }}>BALANCE PAYABLE</th>
                <th style={{ color: 'white', fontSize: '18px' }}>₹{money(balance)}</th>
              </tr>
            </tbody>
          </table>

          <table className="printTable">
            <tbody>
              <tr>
                <th>RECEIVED DATE</th>
                <th>STATUS</th>
                <th>CLAIM AMOUNT</th>
              </tr>
              <tr>
                <td>{formatDate(printTrip.receivedDate)}</td>
                <td>{printTrip.status}</td>
                <td>₹{money(printTrip.claimAmount)}</td>
              </tr>
            </tbody>
          </table>

          <div className="remarks">
            <strong>DAMAGE / CLAIM / SPECIAL INSTRUCTIONS</strong>
            <p>{printTrip.claimReason || "-"}</p>
            <p><strong>Remarks:</strong> {printTrip.remarks || "-"}</p>
          </div>

          <div className="signatures">
            <div>
              <strong>BROKER</strong>
              <div className="signatureSpace">Signature</div>
            </div>
            <div>
              <strong>DRIVER</strong>
              <div className="signatureSpace">Signature</div>
            </div>
            <div>
        <strong>FOR {firmInfo.name}</strong> // 
              <div className="signatureSpace">Authorized Signatory</div>
            </div>
          </div>

          <p className="computerGenerated">This is a computer generated transport document.</p>

                    <div className="printButtons" style={{ display: 'flex', gap: '10px', flexWrap: 'wrap', justifyContent: 'center' }}>
            <button className="greenBtn" onClick={() => window.print()}>🖨️ PRINT TRIP</button>
            
            {/* 🔥 NAYA: WHATSAPP SEND BUTTON */}
            <button 
              className="blueBtn" 
              onClick={() => {
                const phone = prompt("📱 WhatsApp Number daalein (10 digit, e.g., 9876543210):", printTrip.driverMobile || "");
                if (!phone) return;
                if (!/^[0-9]{10}$/.test(phone.trim())) {
                  alert("❌ Sahi 10-digit mobile number daalein.");
                  return;
                }
                sendTripWhatsApp(printTrip, phone.trim());
              }}
              style={{ background: '#25D366', borderColor: '#25D366' }}
            >
              📱 SEND WHATSAPP
            </button>
            
            <button className="grayBtn" onClick={() => setPrintTrip(null)}>CLOSE</button>
          </div>
        </div>
      </div>
    );
  };
  // =========================================================
// PROFESSIONAL POD PRINT
// =========================================================

const renderPrintPOD = () => {
  if (!printPOD) return null;
    const firmInfo = getFirmInfo(currentFirm, COMPANY); // 🔥 YE LINE ADD KARO


  return (
    <div className="printOverlay">

      <div className="printDocument">

        <div className="printHeader">

                    <h1>{firmInfo.name}</h1> // 

                   <p>{firmInfo.address}</p> // 

                   <p><strong>Mobile:</strong> {firmInfo.mobile}</p> // 


                  <p><strong>GSTIN/UIN:</strong> {firmInfo.gst}</p> // 

                   <p><strong>E-Mail:</strong> {firmInfo.email}</p> // 


        </div>


        <div className="printTitle">
          PROOF OF DELIVERY
        </div>

        <div className="printSubTitle">
          POD / DELIVERY CONFIRMATION
        </div>


        <div className="printInfo">

          <div>
            <strong>POD Number</strong>
            <br />
            {printPOD.podNo}
          </div>

          <div>
            <strong>Trip Number</strong>
            <br />
            {printPOD.tripNo}
          </div>

          <div>
            <strong>Bilty Number</strong>
            <br />
            {printPOD.biltyNo}
          </div>

        </div>


        <div className="printParties">

          <div>

            <h3>
              CONSIGNOR
            </h3>

            <strong>
              {printPOD.consignor ||
                "-"}
            </strong>

          </div>


          <div>

            <h3>
              CONSIGNEE
            </h3>

            <strong>
              {printPOD.consignee ||
                "-"}
            </strong>

          </div>

        </div>


        <table className="printTable">

          <tbody>

            <tr>

              <th>
                FROM
              </th>

              <th>
                TO
              </th>

              <th>
                VEHICLE
              </th>

              <th>
                DRIVER
              </th>

            </tr>


            <tr>

              <td>
                {printPOD.from}
              </td>

              <td>
                {printPOD.to}
              </td>

              <td>
                {printPOD.vehicleNo}
              </td>

              <td>
                {printPOD.driverName}
                <br />
                {printPOD.driverMobile}
              </td>

            </tr>


            <tr>

              <th>
                DISPATCH DATE
              </th>

              <th>
                DELIVERY DATE
              </th>

              <th>
                STATUS
              </th>

              <th>
                RECEIVED BY
              </th>

            </tr>


            <tr>

              <td>
                {formatDate(
                  printPOD.dispatchDate
                )}
              </td>

              <td>
                {formatDate(
                  printPOD.deliveryDate
                )}
              </td>

              <td>
                {printPOD.status}
              </td>

              <td>
                {printPOD.receivedBy}
                <br />
                {printPOD.receiverMobile}
              </td>

            </tr>

          </tbody>

        </table>


        <table className="freightTable">

          <tbody>

            <tr>
              <th>
                DAMAGE / CLAIM DETAILS
              </th>

              <th>
                AMOUNT
              </th>
            </tr>


            <tr>
              <td>
                Shortage Amount
              </td>

              <td>
                ₹
                {money(
                  printPOD.shortageAmount
                )}
              </td>
            </tr>


            <tr>
              <td>
                Damage Amount
              </td>

              <td>
                ₹
                {money(
                  printPOD.damageAmount
                )}
              </td>
            </tr>


            <tr>
              <td>
                Claim Amount
              </td>

              <td>
                ₹
                {money(
                  printPOD.claimAmount
                )}
              </td>
            </tr>

          </tbody>

        </table>


        <div className="remarks">

          <strong>
            DELIVERY REMARKS
          </strong>

          <p>
            {printPOD.remarks ||
              "-"}
          </p>

        </div>


        <div className="signatures">

          <div>
            <strong>
              RECEIVER
            </strong>

            <div className="signatureSpace">
              Signature
            </div>
          </div>


          <div>
            <strong>
              DRIVER
            </strong>

            <div className="signatureSpace">
              Signature
            </div>
          </div>


          <div>
            <strong>
              FOR {COMPANY.name}
            </strong>

            <div className="signatureSpace">
              Authorized Signatory
            </div>
          </div>

        </div>


        <p className="computerGenerated">
          This is a computer generated
          Proof of Delivery document.
        </p>


        <div className="printButtons">

          <button
            className="greenBtn"
            onClick={() =>
              window.print()
            }
          >
            PRINT POD
          </button>


          <button
            className="grayBtn"
            onClick={() =>
              setPrintPOD(null)
            }
          >
            CLOSE
          </button>

        </div>

      </div>

    </div>
  );
};

const getNextMoneyReceiptNumber = () => {
  const year = new Date().getFullYear();

  const existingNumbers = accounts
    .filter((item) => item.type === "RECEIPT")
    .map((item) => {
      const receiptNo = String(
        item.moneyReceiptNo || ""
      );

      const match = receiptNo.match(
        /MR-\d{4}-(\d+)/
      );

      return match
        ? Number(match[1])
        : 0;
    });

  const nextNumber =
    existingNumbers.length > 0
      ? Math.max(...existingNumbers) + 1
      : 1;

  return `MR-${year}-${String(
    nextNumber
  ).padStart(4, "0")}`;
};

// =========================================================
// 🔥 UTR UPDATE MODAL
// =========================================================
const renderUtrModal = () => {
  if (!utrModal) return null;

  const isAdvance = utrModal.type === 'ADVANCE';

  return (
    <div className="printOverlay" onClick={() => setUtrModal(null)}>
      <div
        className="printDocument"
        style={{
          maxWidth: '450px',
          margin: '80px auto',
          padding: '25px',
          background: 'white',
          borderRadius: '12px',
          boxShadow: '0 10px 40px rgba(0,0,0,0.3)'
        }}
        onClick={(e) => e.stopPropagation()}
      >
        <h2 style={{ margin: '0 0 5px 0', color: '#102a43' }}>
          {isAdvance ? '💵 Advance UTR' : '💰 Balance UTR'}
        </h2>
        <p style={{ color: '#666', fontSize: '13px', marginBottom: '20px' }}>
          Trip: <strong>{utrModal.tripNo}</strong> | 
          Amount: <strong>₹{money(utrModal.amount)}</strong>
        </p>

        <div style={{ marginBottom: '15px' }}>
          <label style={{ display: 'block', fontWeight: 'bold', marginBottom: '5px', fontSize: '13px' }}>
            UTR / Transaction Ref No. *
          </label>
          <input
            type="text"
            value={utrModal.utr}
            onChange={(e) => setUtrModal(prev => ({ ...prev, utr: e.target.value }))}
            placeholder="e.g., HDFCN1234567890"
            autoFocus
            style={{
              width: '100%',
              padding: '12px',
              border: '2px solid #1769aa',
              borderRadius: '6px',
              fontSize: '15px',
              fontWeight: 'bold',
              fontFamily: 'monospace'
            }}
          />
        </div>

        <div style={{ marginBottom: '20px' }}>
          <label style={{ display: 'block', fontWeight: 'bold', marginBottom: '5px', fontSize: '13px' }}>
            Payment Date *
          </label>
          <input
            type="date"
            value={utrModal.date}
            onChange={(e) => setUtrModal(prev => ({ ...prev, date: e.target.value }))}
            style={{
              width: '100%',
              padding: '12px',
              border: '1px solid #ccc',
              borderRadius: '6px',
              fontSize: '15px'
            }}
          />
        </div>

        <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end' }}>
          <button
            className="grayBtn"
            onClick={() => setUtrModal(null)}
            style={{ padding: '10px 24px' }}
          >
            CANCEL
          </button>
          <button
            className="greenBtn"
            onClick={saveUtrNumber}
            style={{ padding: '10px 24px' }}
          >
            ✅ SAVE UTR
          </button>
        </div>
      </div>
    </div>
  );
};

  // =========================================================
  // PENDING BILL GENERATE MODAL
  // =========================================================

  const renderPendingBillModal = () => {
    if (!showBillGenerateModal) return null;

    const handleGenerateBill = async () => {
  if (!pendingBillData.partyName.trim()) {
    alert("Please enter Party Name.");
    return;
  }

  // 🔥 AUTO BILL NUMBER GENERATE
  const year = new Date().getFullYear();
  const month = String(new Date().getMonth() + 1).padStart(2, '0');
  const existingBills = bills.filter(b => 
    b.billNo && b.billNo.startsWith(`INV-${year}-${month}`)
  );
  const autoBillNo = `INV-${year}-${month}-${String(existingBills.length + 1).padStart(4, '0')}`;

  

    // 🔥 MANUAL BILL NO (agar user ne daala hai to wo, warna auto)
  const finalBillNo = pendingBillData.manualBillNo?.trim() || autoBillNo;
  

    // 🔥 SELECTED BILTIES SE ITEMS BANAO
  const selectedBiltyObjs = bilties.filter(b => 
    (pendingBillData.selectedBilties || []).includes(String(b.id))
  );

  const totalBiltyFreight = selectedBiltyObjs.reduce(
    (sum, b) => sum + Number(b.freight || 0), 
    0
  );

  // 🔥 MANUAL BILL AMOUNT (agar user ne daala hai to wo, warna bilty total ya pending)
  const finalAmount = Number(pendingBillData.manualAmount) > 0 
    ? Number(pendingBillData.manualAmount) 
    : (totalBiltyFreight > 0 ? totalBiltyFreight : Number(pendingBillData.pending || 0));

const biltyItems = selectedBiltyObjs.map((b) => ({
  id: Date.now() + Math.random(),
  description: `Lorry Freight - ${b.bilty}`,
  subDescription: `${b.pickup || ""} → ${b.delivery || ""}`,
  date: b.date || new Date().toISOString().slice(0, 10),
  cnNo: b.bilty || "",
  lorryNo: b.vehicle || "",
  actualWeight: b.actualWeight || "",
  chargeWeight: b.chargeWeight || "",
  rate: Number(b.freight || 0),
  amount: Number(b.freight || 0),
  hsn: "996519"
}));
  // 🔥 ITEMS KO STRING MEIN CONVERT KARO (Supabase compatibility)
   const itemsArray = (biltyItems.length > 0 ? biltyItems : (pendingBillData.items.length > 0 ? pendingBillData.items : [{
    id: Date.now(),
    description: `Lorry Freight - ${pendingBillData.biltyNo || "Pending"}`,
    subDescription: "",
    date: new Date().toISOString().slice(0, 10),
    cnNo: pendingBillData.biltyNo || "",
    lorryNo: "",
    actualWeight: "",
    chargeWeight: "",
      rate: finalAmount,
    amount: finalAmount,
    hsn: "996519"
    }])).map(i => ({
    ...i,
    rate: String(i.rate || 0),
    amount: String(i.amount || 0),
    quantity: String(i.quantity || 1),
    actualWeight: String(i.actualWeight || 0),
    chargeWeight: String(i.chargeWeight || 0),
  }));

    const newBill = {
    billNo: finalBillNo,                                    // 👈 CHANGE 1
    date: new Date().toISOString().slice(0, 10),
    partyName: pendingBillData.partyName,
    partyGST: pendingBillData.partyGST || "",
    partyAddress: pendingBillData.partyAddress || "",
    billType: "TAX INVOICE",
    vchNo: `VCH-${pendingBillData.biltyNo || Date.now()}`,
biltyNo: selectedBiltyObjs.length > 0 
  ? selectedBiltyObjs.map(b => b.bilty).join(", ") 
  : (pendingBillData.biltyNo || ""),
      items: itemsArray,
    subtotal: String(finalAmount),                          // 👈 CHANGE 2
    cgst: "0",
    sgst: "0",
    total: String(finalAmount),                             // 👈 CHANGE 3
    igstRate: "5",
    remarks: `Generated from pending bilty ${pendingBillData.biltyNo || ""}`,
    createdAt: new Date().toISOString(),
    firm_id: currentFirm?.id || null    
};

  try {
    const { error } = await supabase.from('bills').insert([newBill]);
    if (error) throw error;

    alert(`✅ Bill ${finalBillNo} generated successfully!\n\n💰 Amount: ₹${money(finalAmount)}`);    setShowBillGenerateModal(false);
    await loadAllData();
  } catch (e) {
    alert("❌ Error: " + e.message);
  }
};

    return (
      <div className="printOverlay" onClick={() => setShowBillGenerateModal(false)}>
        <div 
          className="printDocument" 
          style={{ 
            maxWidth: '600px', 
            margin: '50px auto', 
            padding: '30px',
            background: 'white',
            borderRadius: '10px',
            boxShadow: '0 10px 40px rgba(0,0,0,0.3)',
            maxHeight: '90vh',
            overflowY: 'auto'
          }}
          onClick={(e) => e.stopPropagation()}
        >
          <h2 style={{ margin: '0 0 20px 0', color: '#102a43', borderBottom: '2px solid #102a43', paddingBottom: '10px' }}>
            ⏳ Generate Bill from Pending Bilty
          </h2>

          <div style={{ marginBottom: '15px' }}>
            <label style={{ display: 'block', fontWeight: 'bold', marginBottom: '5px', fontSize: '13px' }}>
              Bilty No. <span style={{ color: '#666', fontWeight: 'normal' }}>({pendingBillData.biltyNo || "-"})</span>
            </label>
          </div>
          {/* 🔥 MANUAL BILL NUMBER */}
          <div style={{ marginBottom: '15px' }}>
            <label style={{ display: 'block', fontWeight: 'bold', marginBottom: '5px', fontSize: '13px' }}>
              Bill Number <span style={{ color: '#666', fontWeight: 'normal' }}>(khali chhodo to auto)</span>
            </label>
            <input
              type="text"
              value={pendingBillData.manualBillNo || ""}
              onChange={(e) => setPendingBillData(prev => ({ ...prev, manualBillNo: e.target.value }))}
              style={{
                width: '100%',
                padding: '10px 12px',
                border: '1px solid #ccc',
                borderRadius: '6px',
                fontSize: '14px'
              }}
              placeholder="e.g. INV-2025-001"
            />
          </div>

          {/* 🔥 MANUAL BILL AMOUNT */}
          <div style={{ marginBottom: '15px' }}>
            <label style={{ display: 'block', fontWeight: 'bold', marginBottom: '5px', fontSize: '13px' }}>
              Bill Amount <span style={{ color: '#666', fontWeight: 'normal' }}>(khali chhodo to pending)</span>
            </label>
            <input
              type="number"
              value={pendingBillData.manualAmount || ""}
              onChange={(e) => setPendingBillData(prev => ({ ...prev, manualAmount: e.target.value }))}
              style={{
                width: '100%',
                padding: '10px 12px',
                border: '1px solid #ccc',
                borderRadius: '6px',
                fontSize: '14px'
              }}
              placeholder={`Pending: ₹${money(pendingBillData.pending)}`}
            />
          </div>

          <div style={{ marginBottom: '15px' }}>
            <label style={{ display: 'block', fontWeight: 'bold', marginBottom: '5px', fontSize: '13px' }}>
              Total Freight: ₹{money(pendingBillData.totalFreight)} | Received: ₹{money(pendingBillData.received)} | 
              <span style={{ color: '#c62828' }}> Pending: ₹{money(pendingBillData.pending)}</span>
            </label>
          </div>

         {/* 🔥 PARTY NAME — DROPDOWN + MANUAL ENTRY */}
<div style={{ marginBottom: '15px' }}>
  <label style={{ display: 'block', fontWeight: 'bold', marginBottom: '5px', fontSize: '13px' }}>
    Party Name <span style={{ color: 'red' }}>*</span>
  </label>

  <select
    value={
      customers.some(
        (c) => String(c.name || "").trim().toUpperCase() === String(pendingBillData.partyName || "").trim().toUpperCase()
      )
        ? pendingBillData.partyName
        : (pendingBillData.partyName ? "OTHER" : "")
    }
    onChange={(e) => {
      const val = e.target.value;
      if (val === "OTHER") {
        setPendingBillData((prev) => ({ ...prev, partyName: "", partyGST: "", partyAddress: "" }));
      } else {
        const customer = customers.find(
          (c) => String(c.name || "").trim().toUpperCase() === String(val).trim().toUpperCase()
        );
        setPendingBillData((prev) => ({
          ...prev,
          partyName: val,
          partyGST: customer?.gst || "",
          partyAddress: customer?.address || ""
        }));
      }
    }}
    style={{
      width: '100%',
      padding: '10px 12px',
      border: '1px solid #ccc',
      borderRadius: '6px',
      fontSize: '14px'
    }}
  >
    <option value="">-- Select Customer --</option>
    {customers.map((c) => (
      <option key={c.id} value={c.name}>{c.name}</option>
    ))}
    <option value="OTHER">➕ Other (Manual Entry)</option>
  </select>

  {/* 🔥 MANUAL ENTRY — jab "Other" select ho ya koi customer na mile */}
  {(pendingBillData.partyName === "" ||
    !customers.some(
      (c) => String(c.name || "").trim().toUpperCase() === String(pendingBillData.partyName || "").trim().toUpperCase()
    )) && (
    <input
      type="text"
      value={pendingBillData.partyName}
      onChange={(e) => setPendingBillData((prev) => ({ ...prev, partyName: e.target.value }))}
      placeholder="Enter Party Name manually"
      style={{
        width: '100%',
        padding: '10px 12px',
        border: '1px solid #ccc',
        borderRadius: '6px',
        fontSize: '14px',
        marginTop: '8px'
      }}
    />
  )}
</div>
          {/* 🔥 MULTIPLE BILTY SELECTION */}
          {pendingBillData.partyName && (
            <div style={{ marginBottom: '15px' }}>
              <label style={{ display: 'block', fontWeight: 'bold', marginBottom: '8px', fontSize: '13px' }}>
                Select Pending Bilties <span style={{ color: '#666', fontWeight: 'normal' }}>(multiple select karo)</span>
              </label>
              <div style={{
                maxHeight: '200px',
                overflowY: 'auto',
                border: '1px solid #ddd',
                borderRadius: '6px',
                padding: '10px',
                background: '#fafafa'
              }}>
                {(() => {
                  const partyBilties = bilties.filter((b) => {
                    const match = String(b.consignor || "").trim().toUpperCase() ===
                      String(pendingBillData.partyName || "").trim().toUpperCase();
                    const isPending = b.status !== "Delivered";
                    const notInvoiced = !bills.some(bill =>
                      String(bill.biltyNo || "").trim().toUpperCase() === String(b.bilty || "").trim().toUpperCase()
                    );
                    return match && isPending && notInvoiced;
                  });

                  if (partyBilties.length === 0) {
                    return (
                      <div style={{ color: '#999', fontSize: '12px', textAlign: 'center', padding: '10px' }}>
                        Is party ki koi pending bilty nahi hai.
                      </div>
                    );
                  }

                  return partyBilties.map((b) => {
                    const isSelected = (pendingBillData.selectedBilties || []).includes(String(b.id));
                    return (
                      <label key={b.id} style={{
                        display: 'flex',
                        alignItems: 'center',
                        gap: '10px',
                        padding: '8px',
                        borderBottom: '1px solid #eee',
                        cursor: 'pointer',
                        fontSize: '13px'
                      }}>
                        <input
                          type="checkbox"
                          checked={isSelected}
                          onChange={(e) => {
                            const checked = e.target.checked;
                            setPendingBillData((prev) => {
                              const old = prev.selectedBilties || [];
                              if (checked) {
                                return { ...prev, selectedBilties: [...old, String(b.id)] };
                              } else {
                                return { ...prev, selectedBilties: old.filter(id => id !== String(b.id)) };
                              }
                            });
                          }}
                        />
                        <span style={{ flex: 1 }}>
                          <strong>{b.bilty}</strong> — {b.consignor}
                          <br />
                          <span style={{ color: '#666' }}>
                            Freight: ₹{money(b.freight)} | {b.pickup} → {b.delivery}
                          </span>
                        </span>
                      </label>
                    );
                  });
                })()}
              </div>

              {(pendingBillData.selectedBilties || []).length > 0 && (
                <div style={{
                  marginTop: '10px',
                  padding: '8px 12px',
                  background: '#e8f5e9',
                  borderRadius: '6px',
                  fontSize: '13px',
                  color: '#16855b'
                }}>
                  ✅ {pendingBillData.selectedBilties.length} bilty selected —
                  Total Freight: ₹{money(
                    bilties
                      .filter(b => (pendingBillData.selectedBilties || []).includes(String(b.id)))
                      .reduce((sum, b) => sum + Number(b.freight || 0), 0)
                  )}
                </div>
              )}
            </div>
          )}
          <div style={{ marginBottom: '15px' }}>
            <label style={{ display: 'block', fontWeight: 'bold', marginBottom: '5px', fontSize: '13px' }}>
              GSTIN
            </label>
            <input
              type="text"
              value={pendingBillData.partyGST}
              onChange={(e) => setPendingBillData(prev => ({ ...prev, partyGST: e.target.value }))}
              style={{
                width: '100%',
                padding: '10px 12px',
                border: '1px solid #ccc',
                borderRadius: '6px',
                fontSize: '14px'
              }}
              placeholder="Enter GSTIN (Optional)"
            />
          </div>

          <div style={{ marginBottom: '20px' }}>
            <label style={{ display: 'block', fontWeight: 'bold', marginBottom: '5px', fontSize: '13px' }}>
              Address
            </label>
            <textarea
              value={pendingBillData.partyAddress}
              onChange={(e) => setPendingBillData(prev => ({ ...prev, partyAddress: e.target.value }))}
              style={{
                width: '100%',
                padding: '10px 12px',
                border: '1px solid #ccc',
                borderRadius: '6px',
                fontSize: '14px',
                minHeight: '60px',
                resize: 'vertical'
              }}
              placeholder="Enter Address (Optional)"
            />
          </div>

          <div style={{ 
            display: 'flex', 
            gap: '12px', 
            justifyContent: 'flex-end',
            borderTop: '1px solid #eee',
            paddingTop: '15px'
          }}>
            <button
              className="grayBtn"
              onClick={() => setShowBillGenerateModal(false)}
              style={{ padding: '10px 24px' }}
            >
              CANCEL
            </button>
            <button
              className="greenBtn"
              onClick={handleGenerateBill}
              style={{ padding: '10px 24px' }}
            >
              ✅ GENERATE BILL
            </button>
          </div>
        </div>
      </div>
    );
  };
const renderPrintMoneyReceipt = () => {
  if (!printMoneyReceipt) return null;
    const firmInfo = getFirmInfo(currentFirm, COMPANY); // 🔥 YE LINE ADD KARO


  const receipt = printMoneyReceipt;

  const receiptBills =
    receipt.billIds || [];
      // CUSTOMER MASTER SE ADDRESS + GST FETCH
  const receiptCustomer = customers.find(
    (item) =>
      String(item.name || "")
        .trim()
        .toUpperCase() ===
      String(receipt.partyName || "")
        .trim()
        .toUpperCase()
  );

  const customerAddress =
    receiptCustomer?.address || "";

  const customerGST =
    receiptCustomer?.gst ||
    receiptCustomer?.gstin ||
    "";

  return (
    <div className="printOverlay">

      <div className="printDocument">

        {/* HEADER */}

        <div className="printHeader">

                    <h1>{firmInfo.name}</h1> //

                   <p>{firmInfo.address}</p> // 

                   <p><strong>Mobile:</strong> {firmInfo.mobile}</p> // 

                    <p><strong>GSTIN/UIN:</strong> {firmInfo.gst}</p> // 

                   <p><strong>E-Mail:</strong> {firmInfo.email}</p> // 

        </div>


        {/* TITLE */}

        <div className="printTitle">
          MONEY RECEIPT
        </div>

        <div className="printSubTitle">
          PAYMENT RECEIPT / ACKNOWLEDGEMENT
        </div>


        {/* RECEIPT INFO */}

        <div className="printInfo">

          <div>
            <strong>
              Money Receipt No.
            </strong>

            <br />

            {receipt.moneyReceiptNo ||
              "-"}
          </div>


          <div>
            <strong>
              Receipt Date
            </strong>

            <br />

            {formatDate(
              receipt.date
            )}
          </div>


          <div>
            <strong>
              Payment Mode
            </strong>

            <br />

            {receipt.paymentMode ||
              "-"}
          </div>

        </div>


        {/* PARTY */}

<div className="printParties">

  <div>

    <h3>
      RECEIVED FROM
    </h3>

    <strong>
      {receipt.partyName || "-"}
    </strong>

    <p>
      <strong>Address:</strong>{" "}
      {customerAddress || "-"}
    </p>

    <p>
      <strong>GSTIN:</strong>{" "}
      {customerGST || "-"}
    </p>

  </div>


  <div>

    <h3>
      REFERENCE
    </h3>

    <strong>
      {receipt.referenceNo || "-"}
    </strong>

  </div>

</div>

        {/* AMOUNT */}

        <table className="freightTable">

          <tbody>

            <tr>

              <th>
                PARTICULAR
              </th>

              <th>
                AMOUNT
              </th>

            </tr>


            <tr>

              <td>
                Payment / Receipt Amount
              </td>

              <td>
                ₹
                {money(
                  receipt.amount
                )}
              </td>

            </tr>


            <tr>

              <th>
                TOTAL RECEIVED
              </th>

              <th>
                ₹
                {money(
                  receipt.amount
                )}
              </th>

            </tr>

          </tbody>

        </table>


        {/* BILL DETAILS */}

        {receiptBills.length > 0 && (

          <div
            style={{
              marginTop: "20px",
            }}
          >

            <h3>
              BILL / BILTY ADJUSTMENT
            </h3>


            <table className="printTable">

              <thead>

                <tr>

                  <th>
                    BILTY NO.
                  </th>

                  <th>
                    ADJUSTMENT
                  </th>

                  <th>
                    TDS
                  </th>

                  <th>
                    DEDUCTION
                  </th>

                </tr>

              </thead>


              <tbody>

                {receiptBills.map(
                  (billId) => {

                    const bill =
                      bilties.find(
                        (item) =>
                          String(
                            item.id
                          ) ===
                          String(
                            billId
                          )
                      );

                    if (!bill) {
                      return null;
                    }

                    return (
                      <tr
                        key={billId}
                      >

                        <td>
                          {bill.bilty ||
                            "-"}
                        </td>

                        <td>
                          ₹
                          {money(
                            receipt
                              .billAllocations
                              ?.[
                                billId
                              ] || 0
                          )}
                        </td>

                        <td>
                          ₹
                          {money(
                            receipt
                              .billTds
                              ?.[
                                billId
                              ] || 0
                          )}
                        </td>

                        <td>
                          ₹
                          {money(
                            receipt
                              .billDeductions
                              ?.[
                                billId
                              ] || 0
                          )}
                        </td>

                      </tr>
                    );

                  }
                )}

              </tbody>

            </table>

          </div>

        )}


        {/* REMARKS */}

        <div className="remarks">

          <strong>
            REMARKS
          </strong>

          <p>
            {receipt.remarks ||
              "-"}
          </p>

        </div>


        {/* SIGNATURE */}

        <div className="signatures">

          <div>
            <strong>
              RECEIVED BY
            </strong>

            <div className="signatureSpace">
              Signature
            </div>
          </div>


          <div>
            <strong>
              PARTY
            </strong>

            <div className="signatureSpace">
              Signature
            </div>
          </div>


          <div>
            <strong>
              FOR {COMPANY.name}
            </strong>

            <div className="signatureSpace">
              Authorized Signatory
            </div>
          </div>

        </div>


        <p className="computerGenerated">
          This is a computer generated
          Money Receipt.
        </p>


        {/* BUTTONS */}

        <div className="printButtons">

          <button
            className="greenBtn"
            onClick={() =>
              window.print()
            }
          >
            PRINT RECEIPT
          </button>


          <button
            className="grayBtn"
            onClick={() =>
              setPrintMoneyReceipt(null)
            }
          >
            CLOSE
          </button>

        </div>

      </div>

    </div>
  );
};

  // =========================================================
  // PROFESSIONAL BILL PRINT - TALLY STYLE
  // =========================================================
       const renderPrintBill = () => {
      // 🔥 NULL SAFETY: agar printBill null/invalid hai to crash na ho
      if (!printBill || typeof printBill !== "object") return null;

      const firmInfo = getFirmInfo(currentFirm, COMPANY);

      // 🔥 NULL SAFETY: agar items array nahi hai to empty array
      const safeItems = Array.isArray(printBill?.items) ? printBill.items : [];

      // Calculate totals (safeItems use karo, printBill.items nahi)
      const totalAmount = safeItems.reduce(
        (sum, item) => sum + (parseFloat(item?.amount) || 0),
        0
      );
      const taxableValue = totalAmount;
      const igstRate = Number(printBill?.igstRate) || 5;
      const igstAmount = (taxableValue * igstRate) / 100;
      const grandTotal = taxableValue + igstAmount;

      // Format date
      const billDate =
        printBill?.date || new Date().toISOString().slice(0, 10);

      // Number to words function
      const numberToWords = (num) => {
        // 🔥 NaN safety
        if (!num || isNaN(num) || num === 0) return "Zero";

        const ones = ['', 'One', 'Two', 'Three', 'Four', 'Five', 'Six', 'Seven', 'Eight', 'Nine',
          'Ten', 'Eleven', 'Twelve', 'Thirteen', 'Fourteen', 'Fifteen', 'Sixteen', 'Seventeen', 'Eighteen', 'Nineteen'];
        const tens = ['', '', 'Twenty', 'Thirty', 'Forty', 'Fifty', 'Sixty', 'Seventy', 'Eighty', 'Ninety'];

        const numToWords = (n) => {
          if (n < 20) return ones[n];
          if (n < 100) return tens[Math.floor(n / 10)] + (n % 10 ? ' ' + ones[n % 10] : '');
          if (n < 1000) return ones[Math.floor(n / 100)] + ' Hundred' + (n % 100 ? ' ' + numToWords(n % 100) : '');
          if (n < 100000) return numToWords(Math.floor(n / 1000)) + ' Thousand' + (n % 1000 ? ' ' + numToWords(n % 1000) : '');
          if (n < 10000000) return numToWords(Math.floor(n / 100000)) + ' Lakh' + (n % 100000 ? ' ' + numToWords(n % 100000) : '');
          return numToWords(Math.floor(n / 10000000)) + ' Crore' + (n % 10000000 ? ' ' + numToWords(n % 10000000) : '');
        };   
      const rupees = Math.floor(num);
      const paise = Math.round((num - rupees) * 100);
      
      let result = numToWords(rupees) + ' Rupees';
      if (paise > 0) {
        result += ' and ' + numToWords(paise) + ' Paise';
      }
      return result;
    };

    return (
      <div className="printOverlay">
        <div className="printDocument" style={{
          border: '2px solid #000',
          padding: '5mm',
          background: 'white',
          fontFamily: 'Arial, Helvetica, sans-serif',
          maxWidth: '210mm',
          margin: '0 auto'
        }}>
          
                   {/* ===== SECTION 1: COMPANY HEADER ===== */}
          <div style={{ textAlign: 'center', borderBottom: '2px solid #000', paddingBottom: '10px' }}>
            <h1 style={{ margin: '0 0 5px 0', fontSize: '24px', fontWeight: 'bold', textTransform: 'uppercase', letterSpacing: '0.5px' }}>
              {firmInfo.name}
            </h1>
            <p style={{ margin: '0 0 4px 0', fontSize: '11px', fontWeight: '500' }}>
              {firmInfo.address}
            </p>
            <p style={{ margin: '0 0 2px 0', fontSize: '10px', fontWeight: 'bold' }}>
              Mobile: {firmInfo.mobile} | GSTIN/UIN: {firmInfo.gst}
            </p>
            <p style={{ margin: '0 0 2px 0', fontSize: '10px' }}>
              State Name : {firmInfo.state}, Code : {firmInfo.code}
            </p>
            <p style={{ margin: '0', fontSize: '10px' }}>
              E-Mail : {firmInfo.email}
            </p>
          </div>
             {/* ===== INVOICE NO. & DATE ===== */}
          <div style={{
            display: 'grid',
            gridTemplateColumns: '1fr 1fr',
            border: '1px solid #000',
            marginTop: '10px'
          }}>
            <div style={{
              padding: '6px 10px',
              borderRight: '1px solid #000',
              display: 'flex',
              justifyContent: 'space-between'
            }}>
              <strong>Invoice No.</strong>
              <span>{printBill.billNo || "-"}</span>
            </div>
            <div style={{
              padding: '6px 10px',
              display: 'flex',
              justifyContent: 'space-between'
            }}>
              <strong>Dated</strong>
              <span>{formatDate(billDate)}</span>
            </div>
          </div>
                        {/* ===== SECTION 2: BUYER (BILL TO) - LEFT SIDE ===== */}
<div style={{
  border: '1px solid #000',
  marginTop: '10px',
  padding: '12px 15px',
  textAlign: 'left'
}}>
  <div style={{
    fontWeight: 'bold',
    fontSize: '11px',
    borderBottom: '1px solid #000',
    paddingBottom: '5px',
    marginBottom: '8px',
    textAlign: 'left'
  }}>
    Buyer (Bill to)
  </div>
  <div style={{
    fontWeight: 'bold',
    fontSize: '11px',
    marginTop: '5px',
    textAlign: 'left'
  }}>
    {printBill.partyName || "-"}
  </div>
  <div style={{
    fontSize: '10px',
    marginTop: '3px',
    lineHeight: '1.5',
    textAlign: 'left'
  }}>
    {(() => {
      let addr = String(printBill.partyAddress || "").trim();
      
      // 🔥 Address mein se "GSTIN/UIN : ..." ya "GSTIN: ..." hata do
      addr = addr.replace(/GSTIN\s*\/?\s*UIN\s*[:\-]?\s*[A-Z0-9]{15}/gi, "");
      addr = addr.replace(/GSTIN\s*[:\-]?\s*[A-Z0-9]{15}/gi, "");
      addr = addr.replace(/GSTIN\s*\/?\s*UIN\s*[:\-]?/gi, "");
      addr = addr.replace(/GSTIN\s*[:\-]?/gi, "");
      
      // Extra spaces aur newlines clean karo
      addr = addr.replace(/\s+/g, " ").trim();
      
      return addr || "-";
    })()}
  </div>
  {/* ✅ GSTIN — sirf ek baar */}
  <div style={{
    fontSize: '10px',
    marginTop: '4px',
    textAlign: 'left'
  }}>
    <span style={{ fontWeight: 'bold' }}>GSTIN/UIN :</span> {printBill.partyGST || "-"}
  </div>
</div>
{/* ===== SECTION 7: MAIN TABLE ===== */}

          <table style={{
  width: '100%',
  borderCollapse: 'collapse',
  marginTop: '10px',
  fontSize: '9px',
  border: '1px solid #000'
}}>
  <thead>
    <tr>
      <th style={{ border: '1px solid #000', padding: '6px', background: '#102a43', color: 'white', textAlign: 'center', width: '5%' }}>#</th>
      <th style={{ border: '1px solid #000', padding: '6px', background: '#102a43', color: 'white', textAlign: 'left', width: '20%' }}>Particulars</th>
      <th style={{ border: '1px solid #000', padding: '6px', background: '#102a43', color: 'white', textAlign: 'center', width: '10%' }}>Date</th>
      <th style={{ border: '1px solid #000', padding: '6px', background: '#102a43', color: 'white', textAlign: 'center', width: '10%' }}>C.N. No.</th>
      <th style={{ border: '1px solid #000', padding: '6px', background: '#102a43', color: 'white', textAlign: 'center', width: '12%' }}>Lorry No.</th>
      <th style={{ border: '1px solid #000', padding: '6px', background: '#102a43', color: 'white', textAlign: 'center', width: '8%' }}>Act. Wt</th>
      <th style={{ border: '1px solid #000', padding: '6px', background: '#102a43', color: 'white', textAlign: 'center', width: '8%' }}>Chg. Wt</th>
      <th style={{ border: '1px solid #000', padding: '6px', background: '#102a43', color: 'white', textAlign: 'right', width: '12%' }}>Rate (₹)</th>
      <th style={{ border: '1px solid #000', padding: '6px', background: '#102a43', color: 'white', textAlign: 'right', width: '15%' }}>Amount (₹)</th>
    </tr>
  </thead>
  <tbody>
    {safeItems.length > 0 ? (
  safeItems.map((item, index) => (
    <tr key={item?.id || index}>
      <td style={{ border: '1px solid #000', padding: '4px 6px', textAlign: 'center' }}>{index + 1}</td>
      <td style={{ border: '1px solid #000', padding: '4px 6px', textAlign: 'left' }}>
        <strong>{item?.description || "-"}</strong>
        {item?.subDescription && (
          <div style={{ fontSize: '7px', color: '#555' }}>{item.subDescription}</div>
        )}
      </td>
      <td style={{ border: '1px solid #000', padding: '4px 6px', textAlign: 'center' }}>{item?.date ? formatDate(item.date) : formatDate(billDate)}</td>
      <td style={{ border: '1px solid #000', padding: '4px 6px', textAlign: 'center' }}>{item?.cnNo || printBill?.biltyNo || "-"}</td>
      <td style={{ border: '1px solid #000', padding: '4px 6px', textAlign: 'center' }}>{item?.lorryNo || printBill?.vehicleNo || "-"}</td>
      <td style={{ border: '1px solid #000', padding: '4px 6px', textAlign: 'center' }}>{item?.actualWeight || item?.quantity || '-'}</td>
      <td style={{ border: '1px solid #000', padding: '4px 6px', textAlign: 'center' }}>{item?.chargeWeight || item?.quantity || '-'}</td>
      <td style={{ border: '1px solid #000', padding: '4px 6px', textAlign: 'right' }}>{money(item?.rate || 0)}</td>
      <td style={{ border: '1px solid #000', padding: '4px 6px', textAlign: 'right', fontWeight: 'bold' }}>{money(item?.amount || 0)}</td>
    </tr>
  ))
) : (
  <tr>
    <td colSpan="9" style={{ border: '1px solid #000', padding: '20px', textAlign: 'center' }}>No items in this bill</td>
  </tr>
)}
  </tbody>
  <tfoot>
    <tr style={{ background: '#f0f0f0', fontWeight: 'bold' }}>
      <td colSpan="8" style={{ border: '1px solid #000', padding: '6px 8px', textAlign: 'right' }}>TOTAL</td>
      <td style={{ border: '1px solid #000', padding: '6px 8px', textAlign: 'right', fontWeight: 'bold' }}>{money(totalAmount)}</td>
    </tr>
  </tfoot>
</table>
                 {/* ===== SECTION 8: AMOUNT IN WORDS - LEFT ALIGNED ===== */}
          <div style={{
            border: '1px solid #000',
            marginTop: '10px',
            padding: '8px 12px',
            background: '#f9f9f9',
            textAlign: 'left'
          }}>
            <strong style={{ display: 'block', textAlign: 'left' }}>Amount Chargeable (in words)</strong>
            <div style={{
              fontWeight: 'bold',
              fontSize: '11px',
              textAlign: 'left',
              marginTop: '2px'
            }}>
              {numberToWords(totalAmount)} Only
            </div>
          </div>
          {/* ===== SECTION 9: TAX TABLE ===== */}
          <table style={{
  width: '100%',
  borderCollapse: 'collapse',
  marginTop: '10px',
  fontSize: '9px',
  border: '1px solid #000'
}}>
  <thead>
    <tr>
      <th style={{ border: '1px solid #000', padding: '6px', background: '#102a43', color: 'white', textAlign: 'left' }}>HSN/SAC</th>
      <th style={{ border: '1px solid #000', padding: '6px', background: '#102a43', color: 'white', textAlign: 'right' }}>Taxable Value</th>
      <th style={{ border: '1px solid #000', padding: '6px', background: '#102a43', color: 'white', textAlign: 'right' }}>IGST 5%</th>
      <th style={{ border: '1px solid #000', padding: '6px', background: '#102a43', color: 'white', textAlign: 'right' }}>Total</th>
    </tr>
  </thead>
  <tbody>
    {safeItems.length > 0 ? (
  safeItems.map((item, index) => (
    <tr key={`tax-${index}`}>
      <td style={{ border: '1px solid #000', padding: '4px 6px' }}>{item?.hsn || "996519"}</td>
      <td style={{ border: '1px solid #000', padding: '4px 6px', textAlign: 'right' }}>{money(item?.amount || 0)}</td>
      <td style={{ border: '1px solid #000', padding: '4px 6px', textAlign: 'right' }}>{money((item?.amount || 0) * (igstRate / 100))}</td>
      <td style={{ border: '1px solid #000', padding: '4px 6px', textAlign: 'right' }}>{money((item?.amount || 0) * (igstRate / 100))}</td>
    </tr>
  ))
) : (
  <tr>
    <td colSpan="4" style={{ border: '1px solid #000', padding: '6px', textAlign: 'center' }}>No items</td>
  </tr>
)}
  </tbody>
  <tfoot>
    <tr style={{ background: '#f0f0f0', fontWeight: 'bold' }}>
      <td style={{ border: '1px solid #000', padding: '6px' }}>Total</td>
      <td style={{ border: '1px solid #000', padding: '6px', textAlign: 'right' }}>{money(taxableValue)}</td>
      <td style={{ border: '1px solid #000', padding: '6px', textAlign: 'right' }}>{money(igstAmount)}</td>
      <td style={{ border: '1px solid #000', padding: '6px', textAlign: 'right' }}>{money(igstAmount)}</td>
    </tr>
  </tfoot>
</table>

                  {/* ===== SECTION 10: TAX AMOUNT IN WORDS - LEFT ALIGNED ===== */}
          <div style={{
            border: '1px solid #000',
            marginTop: '10px',
            padding: '8px 12px',
            background: '#f9f9f9',
            textAlign: 'left'
          }}>
            <strong style={{ display: 'block', textAlign: 'left' }}>Tax Amount (in words)</strong>
            <div style={{
              fontWeight: 'bold',
              fontSize: '11px',
              textAlign: 'left',
              marginTop: '2px'
            }}>
              {numberToWords(igstAmount)} Only
            </div>
          </div>
                   {/* ===== SECTION 11: REVERSE CHARGE - LEFT ALIGNED ===== */}
          <div style={{
            border: '1px solid #000',
            marginTop: '10px',
            padding: '6px 12px',
            fontWeight: 'bold',
            fontSize: '10px',
            background: '#fff3e0',
            textAlign: 'left'
          }}>
            Amount of tax subject to Reverse Charge
          </div>
        

        {/* ===== SECTION 13: DIGITAL SIGNATURE ===== */}
<div style={{
  marginTop: '12px',
  paddingTop: '10px',
  borderTop: '2px solid #000',
  display: 'flex',
  justifyContent: 'space-between',
  alignItems: 'flex-end',
  pageBreakInside: 'avoid',
  breakInside: 'avoid'
}}>
  {/* Left - Computer generated note */}
  <div style={{
    fontSize: '8px',
    color: '#666',
    maxWidth: '300px',
    textAlign: 'left',
    fontStyle: 'italic'
  }}>
    This is a computer generated invoice with digital signature.
  </div>

  {/* Right - Digital Signature */}
  <div style={{
    textAlign: 'center',
    minWidth: '180px'
  }}>
    {/* 🔥 Signature Image (agar base64 available hai) */}
    {typeof SIGNATURE_IMAGE_BASE64 !== 'undefined' && SIGNATURE_IMAGE_BASE64 && (
      <img 
        src={SIGNATURE_IMAGE_BASE64} 
        alt="Signature"
        style={{
          maxWidth: '180px',
          maxHeight: '55px',
          objectFit: 'contain',
          marginBottom: '4px',
          display: 'block',
          margin: '0 auto 4px'
        }}
      />
    )}
    
    {/* 🔥 Signature Text */}
    <div style={{
      fontFamily: "'Brush Script MT', 'Segoe Script', 'Lucida Handwriting', cursive",
      fontSize: '22px',
      fontWeight: 'bold',
      color: '#003399',
      fontStyle: 'italic',
      letterSpacing: '1px',
      marginBottom: '2px',
      lineHeight: '1.2'
    }}>
      Gautam Sharma
    </div>
    
    {/* Signature Line */}
    <div style={{
      borderTop: '2px solid #003399',
      paddingTop: '6px',
      marginTop: '4px',
      fontSize: '10px',
      fontWeight: 'bold',
      color: '#000'
    }}>
      Authorized Signatory
    </div>
    
    {/* Digitally Signed Badge */}
    <div style={{
      fontSize: '9px',
      color: '#008000',
      marginTop: '4px',
      fontWeight: 'bold'
    }}>
      ✓ Digitally Signed
    </div>
    
    {/* Company Name */}
    <div style={{
      fontSize: '9px',
      fontWeight: 'bold',
      marginTop: '2px',
      color: '#102a43'
    }}>
      for {firmInfo.name}
    </div>
  </div>
</div>
          {/* ===== SECTION 14: COMPUTER GENERATED ===== */}
          <p style={{ textAlign: 'center', fontSize: '8px', color: '#666', marginTop: '10px' }}>
            This is a computer generated invoice.
          </p>

          {/* ===== BUTTONS ===== */}
         <div className="printButtons" style={{ display: 'flex', justifyContent: 'center', gap: '10px', marginTop: '15px' }}>
  <button className="greenBtn" onClick={() => window.print()}>🖨️ PRINT BILL</button>
  <button 
  className="blueBtn" 
  onClick={() => {
    // Professional PDF: Browser ke print dialog se "Save as PDF"
    // Same format jo screen par dikh raha hai
    window.print();
  }}
>
  📥 DOWNLOAD PDF
</button>
  <button className="grayBtn" onClick={() => setPrintBill(null)}>✕ CLOSE</button>
</div>
        </div>
      </div>
    );
  };
  // =========================================================
  // BACKUP & RESTORE FUNCTIONS
  // =========================================================

const backupData = () => {
  alert("✅ Data automatically cloud (Supabase) mein safe hai. Manual backup ki zarurat nahi hai.");
};
  const restoreData = () => {
  alert("❌ Data cloud se already restore ho chuka hai. Manual restore nahi hoga.");
};

// =========================================================
// EXCEL EXPORT FUNCTION
// =========================================================

const exportToExcel = (data, filename, headers) => {
  if (!data || data.length === 0) {
    alert("❌ No data to export!");
    return;
  }

  try {
    const exportData = data.map((item) => {
      const row = {};
      headers.forEach((h) => {
        row[h.label] = item[h.key] || "-";
      });
      return row;
    });

    const ws = XLSX.utils.json_to_sheet(exportData);
    ws['!cols'] = headers.map(() => ({ wch: 22 }));

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Report");

    const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    const blob = new Blob([wbout], { type: 'application/octet-stream' });
    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = `${filename}_${new Date().toISOString().slice(0, 10)}.xlsx`;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);

    alert(`✅ ${data.length} records exported!`);
  } catch (e) {
    alert("❌ Error: " + e.message);
  }
};

// =========================================================
  // LOGIN CHECK
  // =========================================================

   if (!isLoggedIn) {
    return (
      <div className="app">
        <header className="header">
          <div>
            <h1>{currentFirm?.firm_name || COMPANY.name}</h1>
            <p>Transport Management System</p>
          </div>

          <div style={{ display: 'flex', alignItems: 'center', gap: '15px' }}>
            {/* 🔥🔥🔥 FIRM SELECTOR 🔥🔥🔥 */}
            <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
              <label style={{ color: 'white', fontWeight: 'bold', fontSize: '13px' }}>
                🏢 Firm:
              </label>
              <select
                value={currentFirm?.id || ""}
                onChange={(e) => {
                  const selected = firms.find(f => String(f.id) === String(e.target.value));
                  if (selected) {
                    setCurrentFirm(selected);
                    localStorage.setItem('selected_firm_id', selected.id);
                  }
                }}
                style={{
                  padding: '8px 15px',
                  borderRadius: '6px',
                  border: '2px solid white',
                  background: 'white',
                  color: '#102a43',
                  fontWeight: 'bold',
                  fontSize: '13px',
                  cursor: 'pointer',
                  minWidth: '200px'
                }}
              >
                {firms.map((firm) => (
                  <option key={firm.id} value={firm.id}>
                    {firm.firm_name}
                  </option>
                ))}
              </select>
            </div>

            <div className="headerRight">
              <strong>GSTIN: {currentFirm?.gst || COMPANY.gst}</strong>
            </div>
          </div>
        </header>
        {renderLoginPage()}
      </div>
    );
  }
// 🔥 Firm loading screen
if (firmLoading) {
  return (
    <div className="app" style={{ display: 'flex', justifyContent: 'center', alignItems: 'center', minHeight: '100vh' }}>
      <div style={{ textAlign: 'center' }}>
        <div style={{ fontSize: '48px', marginBottom: '15px' }}>🏢</div>
        <h2>Loading Firms...</h2>
        <p style={{ color: '#666' }}>Please wait</p>
      </div>
    </div>
  );
}

// 🔥 Agar koi firm nahi hai
if (!firmLoading && firms.length === 0) {
  return (
    <div className="app" style={{ display: 'flex', justifyContent: 'center', alignItems: 'center', minHeight: '100vh' }}>
      <div style={{ textAlign: 'center', padding: '40px' }}>
        <div style={{ fontSize: '48px', marginBottom: '15px' }}>⚠️</div>
        <h2>No Firms Found</h2>
        <p style={{ color: '#666' }}>Supabase me firms table me data add karo</p>
      </div>
    </div>
  );
}

  // =========================================================
  // MAIN LAYOUT
  // =========================================================
   return (
    <div className="app">
<header className="header">
  <div>
    <h1>{currentFirm?.firm_name || COMPANY.name}</h1>

    <p>
      Transport Management System
    </p>
  </div>

  <div style={{ display: 'flex', alignItems: 'center', gap: '15px' }}>
    {/* 🔥🔥🔥 FIRM SELECTOR — SIRF ADMIN KE LIYE 🔥🔥🔥 */}
{userRole === "ADMIN" && (
  <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
    <label style={{ color: 'white', fontWeight: 'bold', fontSize: '13px' }}>
      🏢 Firm:
    </label>
    <select
      value={currentFirm?.id || ""}
      onChange={(e) => {
        const selected = firms.find(f => String(f.id) === String(e.target.value));
        if (selected) {
          setCurrentFirm(selected);
          localStorage.setItem('selected_firm_id', selected.id);
        }
      }}
      style={{
        padding: '8px 15px',
        borderRadius: '6px',
        border: '2px solid white',
        background: 'white',
        color: '#102a43',
        fontWeight: 'bold',
        fontSize: '13px',
        cursor: 'pointer',
        minWidth: '200px'
      }}
    >
      {firms.map((firm) => (
        <option key={firm.id} value={firm.id}>
          {firm.firm_name}
        </option>
      ))}
    </select>
  </div>
)}
    <div className="headerRight">
      <strong>
        GSTIN: {currentFirm?.gst || COMPANY.gst}
      </strong>
    </div>
  </div>
</header>
      <div className="layout">
              <aside className="sidebar">
          <button className={page === "dashboard" ? "navActive" : ""} onClick={() => { setPage("dashboard"); goTop(); }}>
            🏠 Dashboard
          </button>

          <button onClick={logout} style={{ background: '#c62828', color: 'white', marginTop: '20px' }}>
            🚪 LOGOUT
          </button>

          {/* 🔥 SABHI PAGES (Staff aur Admin dono ke liye) */}
          <button onClick={() => setPage("customers")}>👥 Customer Master</button>
          <button onClick={() => setPage("vehicles")}>🚛 Vehicle Master</button>
          <button onClick={() => setPage("bilty")}>🧾 Bilty / CN</button>
          <button onClick={() => setPage("trips")}>📦 LHC / Dispatch</button>
          <button onClick={() => setPage("lhb")}>💰 Lorry Hire Balance</button>
          <button onClick={() => setPage("accounts")}>💰 Accounts</button>
          <button onClick={() => setPage("bills")}>🧾 Bills / Invoice</button>
          <button onClick={() => setPage("billSubmission")}>📤 Bill Submission</button>
          <button onClick={() => setPage("pod")}>📦 POD / Delivery</button>
          <button onClick={() => setPage("customerVisits")}>📋 Customer Visits</button>
          <button onClick={() => setPage("dailyTracking")}>🚚 Daily Tracking</button>
          <button onClick={() => setPage("tracking")}>📦 Consignment Tracking</button>

          {/* 🔥 SIRF ADMIN KE LIYE REPORT PAGE */}
          {userRole === "ADMIN" && (
            <button onClick={() => setPage("reports")}>📊 Reports</button>
          )}

          {userRole === "ADMIN" && (
  <button onClick={() => setPage("expenses")}>🧾 Daily Expenses</button>
)}

      

</aside>
<main className="content">
  {page === "dashboard" && renderDashboard()}
  {page === "customers" && renderCustomerMaster()}
  {page === "vehicles" && renderVehicleMaster()}
  {page === "bilty" && renderBiltyPage()}
  {page === "trips" && renderTripPage()}
  {page === "pod" && renderPODPage()}
  {page === "lhb" && renderLHBalancePage()}
  {page === "accounts" && renderAccountsPage()}
  {page === "bills" && renderBillPage()}
  {page === "billSubmission" && renderBillSubmissionPage()}
  {page === "reports" && renderReportsPage()}
  {page === "tracking" && renderTrackingPage()}
    {page === "dailyTracking" && renderDailyTrackingPage()}
      {page === "customerVisits" && renderCustomerVisitsPage()}
      {page === "expenses" && userRole === "ADMIN" && renderExpensesPage()}

</main>
      </div>

      {/* ===== RESET PASSWORD MODAL ===== */}
{showResetPassword && (
  <div className="printOverlay" onClick={() => setShowResetPassword(false)}>
    <div 
      className="printDocument" 
      style={{ 
        maxWidth: '450px', 
        margin: '80px auto', 
        padding: '30px',
        background: 'white',
        borderRadius: '12px',
        boxShadow: '0 10px 40px rgba(0,0,0,0.3)'
      }}
      onClick={(e) => e.stopPropagation()}
    >
      <h2 style={{ margin: '0 0 5px 0', color: '#102a43' }}>🔐 Reset Password</h2>
      <p style={{ color: '#666', fontSize: '14px', marginBottom: '20px' }}>
        Enter your new password below
      </p>

      <div style={{ marginBottom: '15px' }}>
        <label style={{ display: 'block', fontWeight: 'bold', marginBottom: '5px', fontSize: '13px' }}>
          New Password *
        </label>
        <input
          type="password"
          value={newPassword}
          onChange={(e) => setNewPassword(e.target.value)}
          placeholder="Enter new password"
          style={{
            width: '100%',
            padding: '10px 12px',
            border: '1px solid #ccc',
            borderRadius: '6px',
            fontSize: '14px'
          }}
        />
      </div>

      <div style={{ marginBottom: '20px' }}>
        <label style={{ display: 'block', fontWeight: 'bold', marginBottom: '5px', fontSize: '13px' }}>
          Confirm Password *
        </label>
        <input
          type="password"
          value={confirmPassword}
          onChange={(e) => setConfirmPassword(e.target.value)}
          placeholder="Confirm new password"
          style={{
            width: '100%',
            padding: '10px 12px',
            border: '1px solid #ccc',
            borderRadius: '6px',
            fontSize: '14px'
          }}
        />
      </div>

      <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end' }}>
        <button
          className="grayBtn"
          onClick={() => {
            setShowResetPassword(false);
            setNewPassword("");
            setConfirmPassword("");
          }}
          style={{ padding: '10px 24px' }}
        >
          CANCEL
        </button>
        <button
          className="greenBtn"
          onClick={async () => {
            if (newPassword.length < 6) {
              alert("Password at least 6 characters long hona chahiye.");
              return;
            }
            if (newPassword !== confirmPassword) {
              alert("Passwords match nahi kar rahe. Please re-enter.");
              return;
            }

            const { data, error } = await supabase.auth.updateUser({
              password: newPassword
            });

            if (error) {
              alert("❌ Error: " + error.message);
            } else {
              alert("✅ Password updated successfully!");
              setShowResetPassword(false);
              setNewPassword("");
              setConfirmPassword("");
            }
          }}
          style={{ padding: '10px 24px' }}
        >
          UPDATE PASSWORD
        </button>
      </div>
    </div>
  </div>
)}

     <footer>
  {currentFirm?.firm_name || COMPANY.name} © 2026 | Transport Management System {/* 🔥 CHANGE */}
</footer>


      {printBilty && renderPrintBilty()}
      {printTrip && renderPrintTrip()}
      {printPOD && renderPrintPOD()}
      {printMoneyReceipt &&
        renderPrintMoneyReceipt()}
                   {showBillGenerateModal && renderPendingBillModal()}
                   {utrModal && renderUtrModal()}
      {printBill && renderPrintBill()}

      {/* ========================================================= */}
      {/* EMAIL BILLS MODAL */}
      {/* ========================================================= */}
      {showEmailModal && (
        <div className="printOverlay" onClick={() => !emailSending && setShowEmailModal(false)}>
          <div
            className="printDocument"
            style={{
              maxWidth: '600px',
              margin: '50px auto',
              padding: '30px',
              background: 'white',
              borderRadius: '12px',
              boxShadow: '0 10px 40px rgba(0,0,0,0.3)',
              maxHeight: '90vh',
              overflowY: 'auto'
            }}
            onClick={(e) => e.stopPropagation()}
          >
            <h2 style={{ margin: '0 0 5px 0', color: '#102a43' }}>📧 Email Bills to Customer</h2>
            <p style={{ color: '#666', fontSize: '13px', marginBottom: '20px' }}>
              {selectedBillsForEmail.length} bill(s) will be sent as PDF attachments
            </p>

            {/* Bill List Summary */}
            <div style={{
              background: '#f0f8ff',
              padding: '12px',
              borderRadius: '8px',
              marginBottom: '20px',
              fontSize: '12px',
              maxHeight: '120px',
              overflowY: 'auto',
              border: '1px solid #dfe6ed'
            }}>
              <strong style={{ color: '#102a43' }}>📄 Bills to send:</strong>
              {bills.filter(b => selectedBillsForEmail.includes(b.id)).map(b => (
                <div key={b.id} style={{ padding: '4px 0', borderBottom: '1px solid #e5e7eb', display: 'flex', justifyContent: 'space-between' }}>
                  <span>• {b.billNo} — {b.partyName}</span>
                  <strong>₹{money(b.subtotal || b.total)}</strong>
                </div>
              ))}
            </div>

            {/* Recipients */}
            <div style={{ marginBottom: '15px' }}>
              <label style={{ display: 'block', fontWeight: 'bold', marginBottom: '8px', fontSize: '13px' }}>
                📧 Recipient Email(s) *
              </label>
              {emailRecipients.map((email, idx) => (
                <div key={idx} style={{ display: 'flex', gap: '8px', marginBottom: '8px' }}>
                  <input
                    type="email"
                    value={email}
                    onChange={(e) => {
                      const newRecipients = [...emailRecipients];
                      newRecipients[idx] = e.target.value;
                      setEmailRecipients(newRecipients);
                    }}
                    placeholder="customer@email.com"
                    style={{
                      flex: 1,
                      padding: '10px 12px',
                      border: '1px solid #ccc',
                      borderRadius: '6px',
                      fontSize: '14px'
                    }}
                  />
                  {emailRecipients.length > 1 && (
                    <button
                      type="button"
                      className="deleteBtn"
                      onClick={() => {
                        setEmailRecipients(emailRecipients.filter((_, i) => i !== idx));
                      }}
                      style={{ padding: '8px 12px' }}
                    >
                      ✕
                    </button>
                  )}
                </div>
              ))}
              <button
                type="button"
                className="blueBtn"
                onClick={() => setEmailRecipients([...emailRecipients, ""])}
                style={{ padding: '6px 14px', fontSize: '12px', marginTop: '5px' }}
              >
                + ADD ANOTHER EMAIL
              </button>
            </div>

            {/* Subject */}
            <div style={{ marginBottom: '15px' }}>
              <label style={{ display: 'block', fontWeight: 'bold', marginBottom: '5px', fontSize: '13px' }}>
                Subject
              </label>
              <input
                type="text"
                value={emailSubject}
                onChange={(e) => setEmailSubject(e.target.value)}
                style={{
                  width: '100%',
                  padding: '10px 12px',
                  border: '1px solid #ccc',
                  borderRadius: '6px',
                  fontSize: '14px'
                }}
              />
            </div>

            {/* Body */}
            <div style={{ marginBottom: '20px' }}>
              <label style={{ display: 'block', fontWeight: 'bold', marginBottom: '5px', fontSize: '13px' }}>
                Message
              </label>
              <textarea
                value={emailBody}
                onChange={(e) => setEmailBody(e.target.value)}
                style={{
                  width: '100%',
                  padding: '10px 12px',
                  border: '1px solid #ccc',
                  borderRadius: '6px',
                  fontSize: '13px',
                  minHeight: '120px',
                  resize: 'vertical',
                  fontFamily: 'Arial, sans-serif'
                }}
              />
            </div>

            {/* Info */}
            <div style={{
              background: '#e8f5e9',
              padding: '10px',
              borderRadius: '6px',
              marginBottom: '20px',
              fontSize: '12px',
              color: '#16855b'
            }}>
              ✅ {selectedBillsForEmail.length} PDF(s) will be attached automatically with digital signature
            </div>

            {/* Buttons */}
            <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end' }}>
              <button
                className="grayBtn"
                onClick={() => setShowEmailModal(false)}
                disabled={emailSending}
                style={{ padding: '10px 24px' }}
              >
                CANCEL
              </button>
              <button
                className="greenBtn"
                onClick={sendBillsEmail}
                disabled={emailSending}
                style={{ padding: '10px 24px' }}
              >
                {emailSending ? "⏳ Sending..." : "📤 SEND EMAIL"}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
    
  );
}

export default App;