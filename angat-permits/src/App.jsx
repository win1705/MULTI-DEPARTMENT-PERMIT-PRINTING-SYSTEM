import React, { useState, useEffect, useRef } from 'react';
import {
  Printer,
  RotateCcw,
  CheckSquare,
  Square,
  ChevronDown,
  ChevronRight,
  Building2,
  HeartPulse,
  Leaf,
  ChartNoAxesCombined,
  FileText,
  Layers,
  Search,
  X,
  Download,
  History,
  Trash2,
  Pencil,
} from 'lucide-react';
import * as XLSX from 'xlsx';
import { supabase } from './supabaseClient';

// Initial empty/default form states
const INITIAL_COMMON = {
  businessName: 'Delrio Home Made',
  ownerName: 'Maureen Del Rosario',
  address: 'Sta. Lucia, Angat, Bulacan',
  contactNo: '0917-123-4567',
  typeOfBusiness: 'Baking',
  orNo: '1',
  amount: '730.00',
  datePaid: '2026-12-28',
  dateIssued: '2026-12-28',
};

const INITIAL_MPDO = {
  lcDecisionNo: '0001',
  seriesOf: '2027',
  tctArpNo: 'TCT-123456',
  projectLocation: 'Sta. Lucia, Angat, Bulacan',
  rightOverLand: 'Owned / Leasehold',
  landArea: '120.00',
  buildingArea: '80.00',
  evaluationOfFacts:
    'Under the 2017-2027 Comprehensive Land Use Plan (CLUP), this area is zoned for residential/commercial use. The proposed baking establishment conforms with the zoning regulations of the Municipality of Angat.',
  decision: 'Locational Clearance Granted.',
  zcNo: 'NEW-2027-001',
  planningOfficer: 'ENGR. ARNEL M. TRINIDAD JR.',
  mayorName: 'REYNANTE S. BAUTISTA',
};

const INITIAL_MHO = {
  sanitaryPermitNo: 'SP-2027-0001',
  expirationDate: 'December 31, 2026',
  recommendingOfficer: 'ARLENE A. PAYUMO',
  healthOfficer: 'JIMMY H. CRUZ, MD, FPCP',
};

const INITIAL_OME = {
  certificateNo: 'CAI-2027-0001',
  feePaid: '500.00',
  characterOfOccupancy: '',
  group: '',
  occupancyCertNo: 'CO-2024-0192',
  occupancyDateIssued: '2024-06-15',
  buildingOfficial: 'JEROME T. DEL ROSARIO',
};

const INITIAL_MENRO = {
  isBigEstablishment: false,
  seriesNo: '0001-2027',
  eccCnc: '',
  wastewaterPermit: '',
  wastewaterValidUntil: '',
  pco: '',
  pcoValidUntil: '',
  permitToOperate: '',
  permitToOperateValidUntil: '',
  hazWasteGenId: '',
  hazWasteValidUntil: '',
  licenseToOperate: '',
  licenseToOperateValidUntil: '',
  check1: 'complied',
  check2: 'complied',
  check3: 'complied',
  check4: 'complied',
  desludgingDate: '',
  menroOfficer: 'EVELIZA J. DE GUZMAN',
};

const getTodayISO = () => {
  const now = new Date();
  const year = now.getFullYear();
  const month = String(now.getMonth() + 1).padStart(2, '0');
  const day = String(now.getDate()).padStart(2, '0');
  return `${year}-${month}-${day}`;
};

const EMPTY_COMMON = {
  businessName: '',
  ownerName: '',
  address: '',
  contactNo: '',
  typeOfBusiness: '',
  orNo: '',
  amount: '',
  datePaid: '',
  dateIssued: getTodayISO(),
};

const formatDisplayDate = (isoDate) => {
  if (!isoDate) return '';
  const date = new Date(isoDate + 'T00:00:00');
  if (isNaN(date.getTime())) return isoDate;
  return date.toLocaleDateString('en-US', {
    year: 'numeric',
    month: 'long',
    day: 'numeric',
  });
};

// Official Department & Municipal Logos from /public
const SealPlaceholder = ({ label }) => {
  const logoMap = {
    'Angat Seal': '/angat-seal.png',
    MPDO: '/mpdo.png',
    MENRO: '/menro.png',
    Engineering: '/engineering.png',
  };

  const src = logoMap[label];
  if (!src) return null;

  return (
    <img
      src={src}
      alt={label}
      className="w-25 h-25 object-contain shrink-0"
    />
  );
};

export default function App() {
  const [common, setCommon] = useState(EMPTY_COMMON);
  const [mpdo, setMpdo] = useState({
    ...INITIAL_MPDO,
    lcDecisionNo: '',
    tctArpNo: '',
    projectLocation: '',
    landArea: '',
    buildingArea: '',
    zcNo: '',
  });
  const [mho, setMho] = useState({
    ...INITIAL_MHO,
    sanitaryPermitNo: '',
  });
  const [ome, setOme] = useState({
    ...INITIAL_OME,
    certificateNo: '',
    feePaid: '',
    characterOfOccupancy: '',
    occupancyCertNo: '',
    occupancyDateIssued: '',
  });
  const [menro, setMenro] = useState({
    ...INITIAL_MENRO,
    seriesNo: '',
    eccCnc: '',
    check1: '',
    check2: '',
    check3: '',
    check4: '',
    desludgingDate: '',
  });

  // 'mpdo' | 'mho' | 'ome' | 'menro' | 'all' | 'logs'
  const [activeTab, setActiveTab] = useState('mpdo');
  const [selectedPermits, setSelectedPermits] = useState({
    mpdo: true,
    mho: true,
    ome: true,
    menro: true,
  });

  const [openSections, setOpenSections] = useState({
    common: true,
    mpdo: false,
    mho: false,
    ome: false,
    menro: false,
  });

  // Helper: Show only the active department section (or selected ones in All Selected tab)
  const shouldShowSection = (deptId) => {
    if (activeTab === 'all') return selectedPermits[deptId];
    if (activeTab === 'logs') return false;
    return activeTab === deptId;
  };

  // Masterlist Autofill States
  const [searchQuery, setSearchQuery] = useState('');
  const [suggestions, setSuggestions] = useState([]);
  const [isSearching, setIsSearching] = useState(false);
  const [showDropdown, setShowDropdown] = useState(false);
  const searchBoxRef = useRef(null);

  // Recent Logs States
  const [recentLogs, setRecentLogs] = useState([]);
  const [logFilter, setLogFilter] = useState('all'); // 'all' | 'today' | 'week' | 'month'
  const [logSearch, setLogSearch] = useState('');
  const [logDeptFilter, setLogDeptFilter] = useState('ALL'); // 'ALL' | 'MPDO' | 'MHO' | 'OME' | 'MENRO'

  // Edit / Update & Print Flow States
  const [editingLogId, setEditingLogId] = useState(null);
  const [lastPrintedLog, setLastPrintedLog] = useState(null);

  // Custom Delete Confirmation Modal State
  const [deleteTarget, setDeleteTarget] = useState(null);

  const fetchLogs = async () => {
    if (!supabase) return;
    const { data, error } = await supabase
      .from('permit_logs')
      .select('*')
      .order('created_at', { ascending: false })
      .limit(200);

    if (!error && data) {
      setRecentLogs(data);
    }
  };

  useEffect(() => {
    fetchLogs();
  }, []);

  // Filter logs by date, department & search text
  const filteredLogs = recentLogs.filter((log) => {
    const logDate = new Date(log.created_at);
    const now = new Date();
    let dateMatch = true;

    if (logFilter === 'today') {
      dateMatch = logDate.toDateString() === now.toDateString();
    } else if (logFilter === 'week') {
      const weekAgo = new Date();
      weekAgo.setDate(now.getDate() - 7);
      dateMatch = logDate >= weekAgo;
    } else if (logFilter === 'month') {
      dateMatch =
        logDate.getMonth() === now.getMonth() &&
        logDate.getFullYear() === now.getFullYear();
    }
    if (!dateMatch) return false;

    // Filter per department
    if (logDeptFilter !== 'ALL') {
      const depts = (log.departments || '').toUpperCase();
      if (!depts.includes(logDeptFilter)) return false;
    }

    const q = logSearch.trim().toLowerCase();
    if (!q) return true;
    return (
      (log.business_name || '').toLowerCase().includes(q) ||
      (log.owner_name || '').toLowerCase().includes(q) ||
      (log.or_no || '').toLowerCase().includes(q) ||
      (log.departments || '').toLowerCase().includes(q)
    );
  });

  // Open custom delete confirmation modal
  const requestDeleteLog = (log) => {
    setDeleteTarget(log);
  };

  // Actually delete from Supabase after confirmation in modal
  const confirmDeleteLog = async () => {
    if (!deleteTarget || !supabase) return;

    const { error } = await supabase
      .from('permit_logs')
      .delete()
      .eq('id', deleteTarget.id);

    if (error) {
      alert('Failed to delete log: ' + error.message);
      setDeleteTarget(null);
      return;
    }

    setRecentLogs((prev) => prev.filter((item) => item.id !== deleteTarget.id));
    if (editingLogId === deleteTarget.id) setEditingLogId(null);
    if (lastPrintedLog?.id === deleteTarget.id) setLastPrintedLog(null);
    setDeleteTarget(null);
  };

    // Export to Excel (.xlsx) — respects selected department filter
  const handleExportExcel = () => {
    if (recentLogs.length === 0) return;

    const dateAndSearchFiltered = recentLogs.filter((log) => {
      const logDate = new Date(log.created_at);
      const now = new Date();
      let dateMatch = true;

      if (logFilter === 'today') {
        dateMatch = logDate.toDateString() === now.toDateString();
      } else if (logFilter === 'week') {
        const weekAgo = new Date();
        weekAgo.setDate(now.getDate() - 7);
        dateMatch = logDate >= weekAgo;
      } else if (logFilter === 'month') {
        dateMatch =
          logDate.getMonth() === now.getMonth() &&
          logDate.getFullYear() === now.getFullYear();
      }
      if (!dateMatch) return false;

      const q = logSearch.trim().toLowerCase();
      if (!q) return true;
      return (
        (log.business_name || '').toLowerCase().includes(q) ||
        (log.owner_name || '').toLowerCase().includes(q) ||
        (log.or_no || '').toLowerCase().includes(q) ||
        (log.departments || '').toLowerCase().includes(q)
      );
    });

    if (dateAndSearchFiltered.length === 0) return;

    const mapRows = (logs) =>
      logs.map((log) => ({
        'Date Logged': new Date(log.created_at).toLocaleString('en-PH'),
        'Business Name': log.business_name || '',
        'Owner Name': log.owner_name || '',
        Address: log.address || '',
        'Type of Business': log.type_of_business || '',
        'Contact No.': log.contact_no || '',
        'Departments Printed': log.departments || '',
        'O.R. No.': log.or_no || '',
        Amount: log.amount || '',
        'Date Paid': log.date_paid || '',
        'Date Issued': log.date_issued || '',
      }));

    const mapMenroRows = (logs) =>
      logs.map((log) => {
        const m = log.menro_details || {};
        return {
          'Date Logged': new Date(log.created_at).toLocaleString('en-PH'),
          'Series No.': m.seriesNo || '',
          'O.R. No.': log.or_no || '',
          Amount: log.amount || '',
          'Business Name': log.business_name || '',
          'Owner Name': log.owner_name || '',
          Address: log.address || '',
          'Contact No.': log.contact_no || '',
          'Type of Business': log.type_of_business || '',
          'Date Issued': log.date_issued || '',
          'ECC / CNC': m.eccCnc || '',
          'Establishment Type': m.isBigEstablishment
            ? 'Big Establishment'
            : 'Small Establishment',
          'Wastewater Discharge Permit': m.wastewaterPermit || '',
          'Wastewater Valid Until': m.wastewaterValidUntil || '',
          'Pollution Control Officer (PCO)': m.pco || '',
          'PCO Valid Until': m.pcoValidUntil || '',
          'Permit to Operate': m.permitToOperate || '',
          'Permit to Operate Valid Until': m.permitToOperateValidUntil || '',
          HazWasteGenID: m.hazWasteGenId || '',
          'HazWasteGenID Valid Until': m.hazWasteValidUntil || '',
          'License to Operate': m.licenseToOperate || '',
          'License to Operate Valid Until': m.licenseToOperateValidUntil || '',
          '1. Segregation at Source': m.check1 || '',
          '2. Two Container Bins': m.check2 || '',
          '3. Cleanliness of Store Area': m.check3 || '',
          '4. Hygienic Septic Tank': m.check4 || '',
          'Date of Desludging (Latest)': m.desludgingDate || '',
          'MENRO Officer': m.menroOfficer || '',
        };
      });

    const wb = XLSX.utils.book_new();
    const todayStr = new Date().toISOString().slice(0, 10);

    // Kapag may specific department na napili (ex. MENRO), yun lang ang i-export
    if (logDeptFilter !== 'ALL') {
      const deptLogs = dateAndSearchFiltered.filter((log) =>
        (log.departments || '').toUpperCase().includes(logDeptFilter)
      );
      if (deptLogs.length === 0) return;

      const rows =
        logDeptFilter === 'MENRO' ? mapMenroRows(deptLogs) : mapRows(deptLogs);

      const ws = XLSX.utils.json_to_sheet(rows);
      XLSX.utils.book_append_sheet(wb, ws, logDeptFilter);
      XLSX.writeFile(wb, `angat-permit-logs-${logDeptFilter}-${logFilter}-${todayStr}.xlsx`);
      return;
    }

    // Kapag ALL, i-export ang ALL + hiwalay na sheet bawat department
    const wsAll = XLSX.utils.json_to_sheet(mapRows(dateAndSearchFiltered));
    XLSX.utils.book_append_sheet(wb, wsAll, 'ALL');

    ['MPDO', 'MHO', 'OME', 'MENRO'].forEach((dept) => {
      const deptLogs = dateAndSearchFiltered.filter((log) =>
        (log.departments || '').toUpperCase().includes(dept)
      );
      const rows =
        deptLogs.length === 0
          ? [{ Info: `No ${dept} records for selected filter` }]
          : dept === 'MENRO'
          ? mapMenroRows(deptLogs)
          : mapRows(deptLogs);

      const ws = XLSX.utils.json_to_sheet(rows);
      XLSX.utils.book_append_sheet(wb, ws, dept);
    });

    XLSX.writeFile(wb, `angat-permit-logs-${logFilter}-${todayStr}.xlsx`);
  };

  // Export to PDF — separate page per department (landscape)
  const handleExportPDF = () => {
    if (filteredLogs.length === 0) return;

    const dateLabel =
      logFilter === 'all'
        ? 'All Records'
        : logFilter === 'today'
        ? 'Today'
        : logFilter === 'week'
        ? 'Last 7 Days'
        : 'This Month';

    const generatedAt = new Date().toLocaleString('en-PH');

    const targetDepts =
      logDeptFilter === 'ALL'
        ? ['MPDO', 'MHO', 'OME', 'MENRO']
        : [logDeptFilter];

    const sectionsHtml = targetDepts
      .map((dept) => {
        const deptLogs = filteredLogs.filter((log) =>
          (log.departments || '').toUpperCase().includes(dept)
        );
        if (deptLogs.length === 0) return '';

        const rowsHtml = deptLogs
          .map(
            (log, i) => `
            <tr>
              <td>${i + 1}</td>
              <td>${new Date(log.created_at).toLocaleString('en-PH', {
                month: 'short',
                day: 'numeric',
                year: 'numeric',
                hour: '2-digit',
                minute: '2-digit',
              })}</td>
              <td><strong>${log.business_name || '—'}</strong></td>
              <td>${log.owner_name || '—'}</td>
              <td>${log.departments || '—'}</td>
              <td>${log.or_no || '—'}</td>
              <td style="text-align:right;">${log.amount ? '₱' + log.amount : '—'}</td>
            </tr>`
          )
          .join('');

        return `
          <section class="dept-page">
            <h2>Angat Permit Logs — ${dept}</h2>
            <div class="meta">Filter: ${dateLabel} • Total ${dept} Records: ${deptLogs.length} • Generated: ${generatedAt}</div>
            <table>
              <thead>
                <tr>
                  <th>#</th>
                  <th>Date &amp; Time</th>
                  <th>Business Name</th>
                  <th>Owner</th>
                  <th>Departments</th>
                  <th>O.R. No.</th>
                  <th style="text-align:right;">Amount</th>
                </tr>
              </thead>
              <tbody>${rowsHtml}</tbody>
            </table>
          </section>`;
      })
      .filter(Boolean)
      .join('');

    if (!sectionsHtml) return;

    const title = `Angat Permit Logs — ${logDeptFilter === 'ALL' ? 'All Departments (Per Page)' : logDeptFilter}`;
        const existingFrame = document.getElementById('pdf-print-frame');
    if (existingFrame) existingFrame.remove();

    const iframe = document.createElement('iframe');
    iframe.id = 'pdf-print-frame';
    iframe.style.position = 'fixed';
    iframe.style.right = '0';
    iframe.style.bottom = '0';
    iframe.style.width = '0';
    iframe.style.height = '0';
    iframe.style.border = '0';
    document.body.appendChild(iframe);

    const doc = iframe.contentWindow.document;
    doc.open();
    doc.write(`
      <!DOCTYPE html>
      <html>
        <head>
          <title>${title}</title>
          <style>
            @page { size: landscape; margin: 12mm; }
            body { font-family: Arial, Helvetica, sans-serif; font-size: 11px; color: #111; margin: 0; }
            .dept-page { page-break-after: always; break-after: page; }
            .dept-page:last-child { page-break-after: auto; break-after: auto; }
            h2 { margin: 0 0 4px 0; font-size: 16px; }
            .meta { margin-bottom: 12px; color: #555; font-size: 11px; }
            table { width: 100%; border-collapse: collapse; }
            th, td { border: 1px solid #cbd5e1; padding: 6px 8px; text-align: left; }
            th { background: #f1f5f9; font-size: 10px; text-transform: uppercase; }
          </style>
        </head>
        <body>${sectionsHtml}</body>
      </html>
    `);
    doc.close();

    iframe.onload = () => {
      iframe.contentWindow.focus();
      iframe.contentWindow.print();
    };
  };
  // Close dropdown when clicking outside
  useEffect(() => {
    const handleClickOutside = (e) => {
      if (searchBoxRef.current && !searchBoxRef.current.contains(e.target)) {
        setShowDropdown(false);
      }
    };
    document.addEventListener('mousedown', handleClickOutside);
    return () => document.removeEventListener('mousedown', handleClickOutside);
  }, []);

  // Debounced search against Supabase `businesses` table
  useEffect(() => {
    const q = searchQuery.trim();
    if (!q || q.length < 2 || !supabase) {
      setSuggestions([]);
      return;
    }

    const timer = setTimeout(async () => {
      setIsSearching(true);
      const { data, error } = await supabase
        .from('businesses')
        .select('*')
        .or(`business_name.ilike.%${q}%,owner_name.ilike.%${q}%`)
        .limit(8);

      if (!error && data) {
        setSuggestions(data);
        setShowDropdown(true);
      }
      setIsSearching(false);
    }, 250);

    return () => clearTimeout(timer);
  }, [searchQuery]);

  // Autofill handler
  const handleSelectBusiness = (biz) => {
    const bizName = biz.business_name || '';
    const owner = biz.owner_name || '';
    const addr =
      biz.business_address ||
      biz.address ||
      (biz.barangay ? `${biz.barangay}, Angat, Bulacan` : '');
    const lineOfBiz =
      biz.line_of_business ||
      biz.business_type ||
      biz.nature_of_business ||
      '';
    const contact = biz.contact_no || biz.mobile_no || '';

    setCommon((prev) => ({
      ...prev,
      businessName: bizName,
      ownerName: owner,
      address: addr,
      typeOfBusiness: lineOfBiz,
      contactNo: contact,
    }));

    setMpdo((prev) => ({
      ...prev,
      projectLocation: addr,
    }));

    setOme((prev) => ({
      ...prev,
      characterOfOccupancy: lineOfBiz || prev.characterOfOccupancy,
    }));

    setSearchQuery(bizName);
    setShowDropdown(false);
  };

  const toggleSection = (key) => {
    setOpenSections((prev) => {
      const isCurrentlyOpen = prev[key];
      return {
        common: false,
        mpdo: false,
        mho: false,
        ome: false,
        menro: false,
        [key]: !isCurrentlyOpen,
      };
    });
  };

  const toggleSelectedPermit = (key) => {
    setSelectedPermits((prev) => ({ ...prev, [key]: !prev[key] }));
  };

  const handleReset = () => {
    setCommon(EMPTY_COMMON);
    setSearchQuery('');
    setSuggestions([]);
    setShowDropdown(false);
    setEditingLogId(null);
    setMpdo({
      ...INITIAL_MPDO,
      lcDecisionNo: '',
      tctArpNo: '',
      projectLocation: '',
      landArea: '',
      buildingArea: '',
      zcNo: '',
    });
    setMho({ ...INITIAL_MHO, sanitaryPermitNo: '' });
    setOme({
      ...INITIAL_OME,
      certificateNo: '',
      feePaid: '',
      occupancyCertNo: '',
      occupancyDateIssued: '',
    });
    setMenro({
      ...INITIAL_MENRO,
      seriesNo: '',
      eccCnc: '',
      check1: '',
      check2: '',
      check3: '',
      check4: '',
      desludgingDate: '',
    });
  };

  // Load a log record back into the form for editing
  const handleEditLog = (log) => {
    if (!log) return;
    setCommon({
      businessName: log.business_name || '',
      ownerName: log.owner_name || '',
      address: log.address || '',
      contactNo: log.contact_no || '',
      typeOfBusiness: log.type_of_business || '',
      orNo: log.or_no || '',
      amount: log.amount || '',
      datePaid: log.date_paid || '',
      dateIssued: log.date_issued || '',
    });
    setMpdo((prev) => ({ ...prev, projectLocation: log.address || '' }));
    setOme((prev) => ({
      ...prev,
      characterOfOccupancy: log.type_of_business || prev.characterOfOccupancy,
    }));
    if (log.menro_details) {
      setMenro((prev) => ({ ...prev, ...log.menro_details }));
    }
    setEditingLogId(log.id);
    setOpenSections((prev) => ({ ...prev, common: true }));

    const firstDept = (log.departments || '').split(',')[0].trim().toLowerCase();
    if (['mpdo', 'mho', 'ome', 'menro'].includes(firstDept)) {
      setActiveTab(firstDept);
    } else {
      setActiveTab('all');
    }
  };

  const handlePrint = async () => {
    if (supabase && (common.businessName || common.ownerName)) {
      const printedDepts =
        activeTab === 'all'
          ? departments
              .filter((d) => selectedPermits[d.id])
              .map((d) => d.label)
              .join(', ')
          : activeTab.toUpperCase();

      if (printedDepts && activeTab !== 'logs') {
        const payload = {
          business_name: common.businessName,
          owner_name: common.ownerName,
          address: common.address,
          type_of_business: common.typeOfBusiness,
          contact_no: common.contactNo,
          departments: printedDepts,
          or_no: common.orNo,
          amount: common.amount,
          date_paid: common.datePaid,
          date_issued: common.dateIssued,
          ...(printedDepts.includes('MENRO') ? { menro_details: menro } : {}),
        };

        if (editingLogId) {
          const { data, error } = await supabase
            .from('permit_logs')
            .update(payload)
            .eq('id', editingLogId)
            .select()
            .single();

          if (error) {
            console.error('Update error:', error);
            alert('Failed to update log: ' + error.message);
            return;
          }

          if (data) {
            setRecentLogs((prev) =>
              prev.map((item) => (item.id === editingLogId ? data : item))
            );
            setLastPrintedLog(data);
            setEditingLogId(null);
          }
        } else {
          const { data, error } = await supabase
            .from('permit_logs')
            .insert([payload])
            .select()
            .single();

          if (error) {
            console.error('Insert error:', error);
            alert('Failed to save log: ' + error.message);
            return;
          }

          if (data) {
            setRecentLogs((prev) => [data, ...prev]);
            setLastPrintedLog(data);
          }
        }
      }
    }

    window.print();
  };

  const selectedCount = Object.values(selectedPermits).filter(Boolean).length;

  const departments = [
    { id: 'mpdo', label: 'MPDO', full: 'Locational Clearance', icon: ChartNoAxesCombined },
    { id: 'mho', label: 'MHO', full: 'Sanitary Permit', icon: HeartPulse },
    { id: 'ome', label: 'OME', full: 'Annual Inspection', icon: Building2 },
    { id: 'menro', label: 'MENRO', full: 'Environmental Clearance', icon: Leaf },
  ];

  // --- TEMPLATE 1: MPDO ---
  const renderMPDO = () => (
    <div
      className="a4-sheet bg-white text-black shadow-xl border border-slate-200 mx-auto flex flex-col justify-between p-[14mm] text-[11px] leading-snug print-page"
      style={{ fontFamily: 'Arial, Helvetica, sans-serif' }}
    >
      <div>
        <div className="bg-gradient-to-r from-[#5B9BD5] to-[#4A86C8] px-4 py-3 flex items-center justify-between rounded-sm">
          <div className="text-white">
            <h1 className="text-[15px] font-bold tracking-tight leading-tight">
              Municipal Planning and Development Office
            </h1>
            <p className="text-[11px] font-normal opacity-95">
              Angat, Bulacan / angat.mpdc@gmail.com
            </p>
          </div>
          <SealPlaceholder label="MPDO" />
        </div>

        <div className="bg-[#C5D99F] text-[#2F4F1E] text-center font-bold tracking-wider uppercase py-1.5 mt-3 text-[13px] rounded-sm border border-[#B6D084]">
          DECISION ON LOCATIONAL CLEARANCE
        </div>

        <div className="mt-3 flex flex-col items-center">
          <div className="border border-black px-6 py-1 text-center font-bold text-[12px] min-w-[270px] tabular-nums">
            LC Decision No. {mpdo.lcDecisionNo || '______'} - Series of {mpdo.seriesOf || '______'}
          </div>
          <div className="text-[11px] mt-1 font-normal tabular-nums">
            {formatDisplayDate(common.dateIssued) || '________________________'}
          </div>
        </div>

        <table className="w-full border-collapse border border-black mt-3 text-[10.5px]">
          <tbody>
            <tr>
              <td className="border border-black p-1.5 w-1/2 bg-[#EBF1DE]">
                <div className="text-[9px] text-gray-700 font-semibold">Name of Applicant/Representative/Owner</div>
                <div className="font-bold text-center text-[11px] min-h-[16px] mt-0.5">{common.ownerName}</div>
              </td>
              <td className="border border-black p-1.5 w-1/2 bg-[#EBF1DE]">
                <div className="text-[9px] text-gray-700 font-semibold">Name of Business / Establishment</div>
                <div className="font-bold text-center text-[11px] min-h-[16px] mt-0.5">{common.businessName}</div>
              </td>
            </tr>
            <tr>
              <td className="border border-black p-1.5">
                <div className="flex justify-between gap-2">
                  <div className="flex-1">
                    <div className="text-[9px] text-gray-700 font-semibold">Address</div>
                    <div className="font-normal text-center min-h-[15px] mt-0.5">{common.address}</div>
                  </div>
                  <div className="w-28 border-l border-black pl-2">
                    <div className="text-[9px] text-gray-700 font-semibold">Contact No.</div>
                    <div className="font-normal text-center min-h-[15px] mt-0.5 tabular-nums">{common.contactNo}</div>
                  </div>
                </div>
              </td>
              <td className="border border-black p-1.5">
                <div className="text-[9px] text-gray-700 font-semibold">TCT No. / ARP No.</div>
                <div className="font-normal text-center min-h-[15px] mt-0.5 tabular-nums">{mpdo.tctArpNo}</div>
              </td>
            </tr>
            <tr>
              <td className="border border-black p-1.5 bg-[#EBF1DE]">
                <div className="text-[9px] text-gray-700 font-semibold">Name / Type of Project/Business</div>
                <div className="font-bold text-center min-h-[15px] mt-0.5">{common.typeOfBusiness}</div>
              </td>
              <td className="border border-black p-1.5 bg-[#EBF1DE]">
                <div className="text-[9px] text-gray-700 font-semibold">Project/Business Location</div>
                <div className="font-bold text-center min-h-[15px] mt-0.5">{mpdo.projectLocation || common.address}</div>
              </td>
            </tr>
            <tr>
              <td className="border border-black p-1.5">
                <div className="text-[9px] text-gray-700 font-semibold">Right Over Land</div>
                <div className="font-bold text-center min-h-[15px] mt-0.5">{mpdo.rightOverLand}</div>
              </td>
              <td className="border border-black p-1.5">
                <div className="flex justify-between">
                  <div className="w-1/2 pr-2 border-r border-black">
                    <div className="text-[9px] text-gray-700 font-semibold">Land Area</div>
                    <div className="font-bold text-center mt-0.5 tabular-nums">
                      {mpdo.landArea || '0.00'} <span className="text-[9px] font-semibold">SQ. M</span>
                    </div>
                  </div>
                  <div className="w-1/2 pl-2">
                    <div className="text-[9px] text-gray-700 font-semibold">Building</div>
                    <div className="font-bold text-center mt-0.5 tabular-nums">
                      {mpdo.buildingArea || '0.00'} <span className="text-[9px] font-semibold">SQ.M</span>
                    </div>
                  </div>
                </div>
              </td>
            </tr>
            <tr>
              <td colSpan={2} className="border border-black p-2 bg-[#EBF1DE]">
                <div className="text-[9px] text-gray-700 font-semibold mb-1">Evaluation of Facts</div>
                <p className="text-center text-[10.5px] leading-relaxed px-2 min-h-[44px]">
                  {mpdo.evaluationOfFacts}
                </p>
              </td>
            </tr>
            <tr>
              <td colSpan={2} className="border border-black p-2">
                <div className="text-[9px] text-gray-700 font-semibold">Decision</div>
                <div className="text-center font-bold italic text-[14px] mt-0.5">{mpdo.decision}</div>
              </td>
            </tr>
          </tbody>
        </table>

        <div className="mt-4 text-[10px] space-y-3">
          <div>
            <div className="font-bold uppercase text-[10px] mb-1">CONDITIONS:</div>
            <ul className="space-y-0.5 pl-1">
              <li>[/] All conditions stipulated herein form part of this decision and are subject to monitoring.</li>
              <li>[/] Non-compliance therewith shall be a cause for cancellation or legal action.</li>
              <li>[/] Applicable requirements and provisions of existing laws shall be complied with.</li>
              <li>[/] No activity other than applied for and granted shall be conducted within the project site.</li>
              <li>[/] No expansion, alteration or improvement shall be done without clearance with this office.</li>
              <li>[/] Any misrepresentation, false statement or allegation material to the issuance of this decision shall be sufficient cause for its revocation.</li>
            </ul>
          </div>
          <div>
            <div className="font-bold uppercase text-[10px] mb-1">ADDITIONAL CONDITIONS:</div>
            <ul className="space-y-0.5 pl-1">
              <li>[/] Provision as to setback, yard requirements, bulk, easement area &amp; height shall strictly conform with the requirements of the National Building Code of the Philippines.</li>
              <li>[/] This decision shall be considered revoked if project is not commenced within one (1) year.</li>
            </ul>
          </div>
        </div>
      </div>

      <div className="mt-6">
        <div className="flex justify-between items-end">
          <div className="text-[10px] space-y-1 bg-[#EBF1DE] p-2.5 border border-gray-400 min-w-[205px] tabular-nums">
            <div className="flex justify-between gap-4">
              <span className="font-semibold text-gray-800">ZC No.:</span>
              <span className="font-bold">{mpdo.zcNo || 'NEW-'}</span>
            </div>
            <div className="flex justify-between gap-4">
              <span className="font-semibold text-gray-800">O.R. No.:</span>
              <span className="font-bold">{common.orNo || '0'}</span>
            </div>
            <div className="flex justify-between gap-4">
              <span className="font-semibold text-gray-800">Amount:</span>
              <span className="font-bold">₱{common.amount || '0.00'}</span>
            </div>
            <div className="flex justify-between gap-4">
              <span className="font-semibold text-gray-800">Date:</span>
              <span className="font-bold">{formatDisplayDate(common.datePaid) || '—'}</span>
            </div>
          </div>

          <div className="text-center w-64">
            <div className="border-t border-black pt-1 font-bold text-[11px]">{mpdo.planningOfficer}</div>
            <div className="text-[10px] text-gray-800">Planning Officer III</div>
          </div>
        </div>

        <div className="mt-6 text-center w-64 mx-auto">
          <div className="text-[10px] text-left pl-[0%] mb-5 text-gray-800">Noted by:</div>
          <div className="border-t border-black pt-1 font-bold text-[11px]">{mpdo.mayorName}</div>
          <div className="text-[10px] text-gray-800">Municipal Mayor</div>
        </div>
      </div>
    </div>
  );

  // --- TEMPLATE 2: MHO ---
  const renderMHO = () => (
    <div
      className="a4-sheet bg-white text-black shadow-xl border border-slate-200 mx-auto p-[14mm] print-page"
      style={{ fontFamily: 'Georgia, "Times New Roman", serif' }}
    >
      <div className="border-[6px] border-[#7BB661] h-full w-full p-8 flex flex-col justify-between">
        <div>
          <div className="flex items-center justify-center gap-5">
            <SealPlaceholder label="Angat Seal" />
            <div className="text-center" style={{ fontFamily: 'Arial, Helvetica, sans-serif' }}>
              <div className="text-[11px] uppercase tracking-wide">REPUBLIC OF THE PHILIPPINES</div>
              <div className="text-[11px] uppercase tracking-wide">PROVINCE OF BULACAN</div>
              <div className="text-[11px] uppercase tracking-wide">MUNICIPALITY OF ANGAT</div>
              <div className="text-[14px] font-bold uppercase tracking-wider mt-1.5">
                MUNICIPAL HEALTH OFFICE
              </div>
            </div>
            <div className="w-16 shrink-0" />
          </div>

          <div className="bg-[#7BB661] text-white text-center font-bold text-[19px] tracking-wide uppercase py-2.5 px-6 mx-auto mt-8 max-w-[92%]">
            SANITARY PERMIT TO OPERATE
          </div>

          <div className="mt-10 space-y-6 text-[13px]" style={{ fontFamily: 'Arial, Helvetica, sans-serif' }}>
                        <div>
              <div className="flex items-end gap-3">
                <span className="shrink-0 text-gray-900">Issued to</span>
                <div className="flex-1 border-b-2 border-black text-center font-bold text-[16px] pb-0.5 min-h-[26px]">
                  {common.businessName || common.ownerName}
                </div>
              </div>
              <div
                className="text-[11px] italic mt-1 text-center pl-[68px]"
                style={{ fontFamily: 'Georgia, "Times New Roman", serif' }}
              >
                (Registered Name)
              </div>
            </div>

            <div className="flex flex-col items-center">
              <div className="w-full border-b-2 border-black text-center font-bold text-[15px] pb-0.5 min-h-[26px]">
                {common.typeOfBusiness}
              </div>
              <div className="text-[11px] italic mt-1" style={{ fontFamily: 'Georgia, "Times New Roman", serif' }}>
                (Type of Establishment)
              </div>
            </div>

            <div className="flex items-end gap-3 pt-2">
              <span className="shrink-0 text-gray-900">Address</span>
              <div className="flex-1 border-b-2 border-black text-center font-semibold text-[14px] pb-0.5 min-h-[24px]">
                {common.address}
              </div>
            </div>

            <div className="grid grid-cols-2 gap-6 pt-4 text-[12.5px] tabular-nums">
              <div className="flex items-end gap-2">
                <span className="shrink-0 text-gray-900">Sanitary Permit No.</span>
                <div className="flex-1 border-b border-black text-center font-bold pb-0.5 min-h-[20px]">
                  {mho.sanitaryPermitNo}
                </div>
              </div>
              <div className="flex items-end gap-2">
                <span className="shrink-0 text-gray-900">Date Issued:</span>
                <div className="flex-1 border-b border-black text-center font-bold pb-0.5 min-h-[20px]">
                  {formatDisplayDate(common.dateIssued)}
                </div>
              </div>
            </div>

            <div className="flex items-end gap-3 max-w-[75%] text-[12.5px] tabular-nums">
              <span className="shrink-0 text-gray-900">Date of Expiration:</span>
              <div className="flex-1 border-b border-black text-center font-bold text-[14px] pb-0.5 min-h-[22px]">
                {mho.expirationDate}
              </div>
            </div>
          </div>

          <p className="mt-10 text-center text-[12px] text-gray-900 leading-relaxed px-4" style={{ fontFamily: 'Arial, Helvetica, sans-serif' }}>
            This permit is not transferable and will be revoked for violation of the Sanitary Rules,
            Laws or Regulations of <strong>P.D. 522 &amp; P.D. 856</strong> and Pertinent Local Ordinances.
          </p>
        </div>

        <div className="mt-12" style={{ fontFamily: 'Arial, Helvetica, sans-serif' }}>
          <div className="space-y-8">
            <div className="w-72">
              <div className="text-[12px] font-bold mb-6">Recommending Approval:</div>
              <div className="text-center">
                <div className="font-bold text-[13px] border-t border-black pt-1">
                  {mho.recommendingOfficer}
                </div>
                <div className="text-[10.5px] font-semibold text-gray-800">
                  SANITARY INSPECTOR - OIC
                </div>
              </div>
            </div>

            <div className="w-72">
              <div className="text-[12px] font-bold mb-6">Approved by:</div>
              <div className="text-center">
                <div className="font-bold text-[13px] border-t border-black pt-1" style={{ fontFamily: 'Georgia, "Times New Roman", serif' }}>
                  {mho.healthOfficer}
                </div>
                <div className="text-[11px] text-gray-800" style={{ fontFamily: 'Georgia, "Times New Roman", serif' }}>
                  Municipal Health Officer
                </div>
              </div>
            </div>
          </div>

          <div className="text-center font-bold text-[14px] uppercase tracking-wide mt-14" style={{ fontFamily: 'Georgia, "Times New Roman", serif' }}>
            (THIS MUST BE DISPLAYED WITHIN PUBLIC VIEW)
          </div>
        </div>
      </div>
    </div>
  );

  // --- TEMPLATE 3: OME ---
  const renderOME = () => (
    <div
      className="a4-sheet bg-white text-black shadow-xl border border-slate-200 mx-auto p-[13mm] print-page"
      style={{ fontFamily: '"Times New Roman", Georgia, serif' }}
    >
      <div className="border-[4px] double border-[#2F5496] h-full w-full p-7 flex flex-col justify-between text-[11px] leading-relaxed" style={{ borderStyle: 'double', borderWidth: '6px' }}>
        <div>
          <div className="flex items-center justify-between gap-3">
            <SealPlaceholder label="Angat Seal" />
            <div className="text-center">
              <div className="text-[10.5px] italic">Republic of the Philippines</div>
              <div className="text-[10.5px] italic">Municipality of Angat</div>
              <div className="text-[10.5px] italic">Province of Bulacan</div>
              <div className="text-[13px] font-bold tracking-wide mt-1 uppercase">
                TANGGAPAN NG PUNONG PANGGUSALI
              </div>
              <div className="text-[10.5px] italic text-gray-800">
                (Office of the Municipal Engineer)
              </div>
            </div>
            <SealPlaceholder label="Engineering" />
          </div>

          <div className="border-t-[2px] border-[#2F5496] mt-3 mb-3" />

          <div className="text-center">
            <span className="inline-block border border-[#2F5496] bg-slate-50 px-6 py-1 font-bold text-[13.5px] tracking-wide uppercase">
              CERTIFICATE OF ANNUAL INSPECTION
            </span>
          </div>

          <div className="mt-5 flex justify-center">
            <div className="w-72 space-y-1 text-[10.5px] tabular-nums">
              <div className="flex items-end gap-2">
                <span className="w-32 text-right">Certificate No.:</span>
                <span className="flex-1 border-b border-black font-bold text-center min-h-[16px]">
                  {ome.certificateNo}
                </span>
              </div>
              <div className="flex items-end gap-2">
                <span className="w-32 text-right">Fee Paid:</span>
                <span className="flex-1 border-b border-black font-bold text-center min-h-[16px]">
                  {ome.feePaid ? `₱${ome.feePaid}` : ''}
                </span>
              </div>
              <div className="flex items-end gap-2">
                <span className="w-32 text-right">Official Receipt No.:</span>
                <span className="flex-1 border-b border-black font-bold text-center min-h-[16px]">
                  {common.orNo}
                </span>
              </div>
              <div className="flex items-end gap-2">
                <span className="w-32 text-right">Date Paid:</span>
                <span className="flex-1 border-b border-black font-bold text-center min-h-[16px]">
                  {formatDisplayDate(common.datePaid)}
                </span>
              </div>
            </div>
          </div>

          <div className="flex justify-end mt-4">
            <div className="w-44 text-center tabular-nums">
              <div className="border-b border-black font-bold text-[10.5px] min-h-[16px]">
                {formatDisplayDate(common.dateIssued)}
              </div>
              <div className="text-[9.5px] text-gray-800">Date Issued</div>
            </div>
          </div>

          <p className="mt-5 indent-8 text-justify text-[11px]">
            This Certificate of Annual Inspection is issued/granted pursuant to pertinent provision of
            Rule III of the National Building Code, <strong>PD 1096</strong>.
          </p>

          <div className="mt-4 space-y-2 text-[10.5px] px-4 tabular-nums">
            <div className="flex items-end gap-2">
              <span className="w-44 shrink-0">Name of Owner/Lessee:</span>
              <span className="flex-1 border-b border-black font-bold px-2 min-h-[16px]">
                {common.ownerName} {common.businessName ? `(${common.businessName})` : ''}
              </span>
            </div>
            <div className="flex items-end gap-4">
              <div className="flex items-end gap-2 flex-1">
                <span className="w-44 shrink-0">Character of Occupancy:</span>
                <span className="flex-1 border-b border-black font-bold px-2 min-h-[16px]">
                  {ome.characterOfOccupancy || common.typeOfBusiness}
                </span>
              </div>
              <div className="flex items-end gap-2 w-40">
                <span className="shrink-0">Group:</span>
                <span className="flex-1 border-b border-black font-bold text-center min-h-[16px]">
                  {ome.group}
                </span>
              </div>
            </div>
            <div className="flex items-end gap-2">
              <span className="w-44 shrink-0">Located at/along:</span>
              <span className="flex-1 border-b border-black font-bold px-2 min-h-[16px]">
                {common.address}
              </span>
            </div>
            <div className="flex items-end gap-4">
              <div className="flex items-end gap-2 flex-1">
                <span className="w-44 shrink-0">Under Certificate of Occupancy No.:</span>
                <span className="flex-1 border-b border-black font-bold px-2 min-h-[16px]">
                  {ome.occupancyCertNo}
                </span>
              </div>
              <div className="flex items-end gap-2 w-48">
                <span className="shrink-0">Date Issued:</span>
                <span className="flex-1 border-b border-black font-bold text-center min-h-[16px]">
                  {formatDisplayDate(ome.occupancyDateIssued)}
                </span>
              </div>
            </div>
            <div className="flex items-end gap-4">
              <div className="flex items-end gap-2 flex-1">
                <span className="w-44 shrink-0">With Official Receipt No.:</span>
                <span className="flex-1 border-b border-black font-bold px-2 min-h-[16px]">
                  {common.orNo}
                </span>
              </div>
              <div className="flex items-end gap-2 w-48">
                <span className="shrink-0">Date Paid:</span>
                <span className="flex-1 border-b border-black font-bold text-center min-h-[16px]">
                  {formatDisplayDate(common.datePaid)}
                </span>
              </div>
            </div>
          </div>

          <div className="mt-6 space-y-3 text-justify text-[10.5px] leading-relaxed">
            <p className="indent-8">
              The Owner/Lessee shall properly maintain the building/structure to enhance architectural
              well-being, structural stability, sanitation and fire-protective properties and shall not be
              occupied or used for purposes other than its intended use as stated above.
            </p>
            <p className="indent-8">
              No alteration/addition/repairs/new electrical/electronics and/or mechanical/plumbing/sanitary
              installation shall be made thereon without a permit therefore.
            </p>
            <p className="indent-8">
              The designer is aware that under Article 1723 of the Civil Code of the Philippines he is
              responsible for damages if within fifteen (15) years from the completion of the structure,
              it should collapse due to defect in the plans or specifications or defect in the ground.
              He is therefore enjoined to conduct annual inspections of the structure to ensure that the
              conditions under which the structure were designed are not violated or abused.
            </p>
            <p className="indent-8">
              A certified copy thereof shall be posted within the premises of the building and shall not
              be removed without authority from the Municipal Engineer.
            </p>
          </div>
        </div>

                <div className="mt-8">
          <div className="flex justify-end pr-4">
            <div className="relative text-center w-64 pt-10">
              <img
                src="/ome-signature.png"
                alt="Municipal Engineer Signature"
                className="w-40 h-auto mx-auto absolute -top-4 left-1/2 -translate-x-1/2 pointer-events-none mix-blend-multiply select-none"
              />
              <div className="relative z-10 border-t border-black pt-1 font-bold text-[12px]">
                {ome.buildingOfficial}
              </div>
              <div className="relative z-10 text-[10px] tracking-wide uppercase">
                MUNICIPAL ENGINEER
              </div>
            </div>
          </div>


          <div className="mt-8 text-[9.5px] text-gray-900 leading-snug">
            <div className="font-bold mb-1">Note:</div>
            <p className="indent-6 text-justify">
              The owner/occupant of the building under the character of occupancy, Group B to J shall
              notify in writing the Office of the Municipal Engineer for granting/issuance of an Annual
              Inspection Certificate after one (1) year from the date of the issuance of this certificate
              and yearly thereafter.
            </p>
          </div>
        </div>
      </div>
    </div>
  );

  // --- TEMPLATE 4: MENRO ---
  const renderMENRO = () => (
    <div
      className="a4-sheet bg-white text-black shadow-xl border border-slate-200 mx-auto p-[15mm] text-[10px] print-page"
      style={{ fontFamily: 'Arial, Helvetica, sans-serif' }}
    >
      {/* One-line green border sa buong page */}
      <div className="relative overflow-hidden border-[3px] border-[#2B5B26] h-full w-full p-[6mm] flex flex-col">

        <div>
          {/* Header */}
          <div className="flex items-center justify-between gap-2">
            <SealPlaceholder label="Angat Seal" />
            <div className="text-center leading-tight">
              <div className="text-[9.5px] italic">Republic of the Philippines</div>
              <div className="text-[9.5px] italic">Province of Bulacan</div>
              <div className="text-[9.5px] italic">Municipality of Angat</div>
              <div className="text-[12px] font-bold text-[#2B5B26] tracking-tight mt-0.5 uppercase">
                OFFICE OF THE MUNICIPAL ENVIRONMENT AND NATURAL RESOURCES
              </div>
              <div className="text-[9px] italic text-gray-800 tabular-nums">
                Tel. No. (044) 792-3243 loc. 116 | Email: menroangat@gmail.com | FB: MENRO Angat
              </div>
            </div>
            <SealPlaceholder label="MENRO" />
          </div>

          <div className="border-t-[2px] border-[#2B5B26] mt-2 mb-1.5" />
          <div className="bg-[#2B5B26] text-white text-center font-bold text-[15px] py-1 tracking-wide rounded-[2px]">
            Environmental Inspection Clearance
          </div>

          {/* Series / OR / Amount Box */}
          <div className="flex justify-end mt-2">
            <div className="border border-black px-2.5 py-1 text-[9.5px] min-w-[175px] leading-tight tabular-nums">
              <div className="flex justify-between gap-2">
                <span className="font-semibold">SERIES NO.:</span>
                <span className="font-bold">{menro.seriesNo || '—'}</span>
              </div>
              <div className="flex justify-between gap-2">
                <span className="font-semibold text-red-600">OR NO.:</span>
                <span className="font-bold text-red-600">{common.orNo || '—'}</span>
              </div>
              <div className="flex justify-between gap-2">
                <span className="font-semibold">AMOUNT:</span>
                <span className="font-bold">{common.amount || '0.00'}</span>
              </div>
            </div>
          </div>

          {/* Main Details (Compressed) */}
          <div className="mt-1.5 space-y-1 w-full text-[10px] tabular-nums">
            {[
              ['Business Name:', common.businessName],
              ['Owner:', common.ownerName],
              ['Address:', common.address],
              ['Contact No.:', common.contactNo],
              ['Type of Business:', common.typeOfBusiness],
              ['Date Issued:', formatDisplayDate(common.dateIssued)],
              ['ECC/CNC:', menro.eccCnc],
            ].map(([label, val]) => (
              <div key={label} className="flex items-end gap-2">
                <span className="w-44 text-left font-bold shrink-0">{label}</span>
                <span className="flex-1 border-b border-black px-1.5 font-normal min-h-[14px] leading-tight">
                  {val}
                </span>
              </div>
            ))}
          </div>

          {/* Big Establishment Compliance (Compressed) */}
          <div className="mt-3">
            <div className="font-bold text-[9.5px] leading-tight">
              <span className="text-[#2B5B26] italic">MENRO COMPLIANCE:</span>{' '}
              <span className="italic">
                (FOR BIG ESTABLISHMENT/PIGGERY/POULTRY/FACTORY/CRUSHING PLANT/HOSPITAL/CLINIC)
              </span>
            </div>
            <div className="mt-1.5 space-y-1 w-full text-[9.5px] tabular-nums">
              {[
                ['Wastewater Discharge Permit:', menro.wastewaterPermit, menro.wastewaterValidUntil],
                ['Pollution Control Officer:', menro.pco, menro.pcoValidUntil],
                ['Permit to Operate:', menro.permitToOperate, menro.permitToOperateValidUntil],
                ['HazWasteGenID:', menro.hazWasteGenId, menro.hazWasteValidUntil],
                ['License to Operate:', menro.licenseToOperate, menro.licenseToOperateValidUntil],
              ].map(([label, val, valid]) => (
                <div key={label} className="space-y-0.5">
                  <div className="flex items-end gap-2">
                    <span className="w-44 text-left font-bold shrink-0">{label}</span>
                    <span className="flex-1 border-b border-gray-500 px-1.5 min-h-[13px] leading-tight">
                      {val}
                    </span>
                  </div>
                  <div className="flex items-end gap-2">
                    <span className="w-44 text-left font-bold shrink-0">Valid Until:</span>
                    <span className="flex-1 border-b border-gray-500 px-1.5 min-h-[13px] leading-tight">
                      {formatDisplayDate(valid)}
                    </span>
                  </div>
                </div>
              ))}
            </div>
          </div>

          {/* Small Establishment Checklist (Nilapit ang checkboxes sa text) */}
          <div className="mt-3.5 max-w-[85%]">
            <div className="flex justify-between items-end mb-1">
              <div className="font-bold text-[9.5px]">
                <span className="text-[#2B5B26] italic">MENRO COMPLIANCE</span>{' '}
                <span className="italic">(FOR SMALL ESTABLISHMENT/BUSINESS/STORE)</span>
              </div>
              <div className="flex gap-6.5 pr-2 font-bold text-[9px]">
                <span>COMPLIED</span>
                <span>NO</span>
              </div>
            </div>

            <div className="space-y-1 text-[9px] pl-1">
              {[
                { key: 'check1', num: 1, text: 'FOLLOWS SEGREGATION AT SOURCE', note: '(ORDINANCE NO. 2017-001)' },
                { key: 'check2', num: 2, text: 'TWO CONTAINER BINS FOR BIO/NON-BIO/RECYCLABLE', note: '' },
                { key: 'check3', num: 3, text: 'CLEANLINESS OF STORE AREA ANYTIME OF THE DAY', note: '' },
                { key: 'check4', num: 4, text: 'HYGIENIC SEPTIC TANK', note: '' },
              ].map((item) => (
                <div key={item.key} className="flex items-center justify-between pr-2">
                  <div className="font-bold leading-tight">
                    {item.num} &nbsp; {item.text}{' '}
                    {item.note && <span className="text-[#2B5B26] italic">{item.note}</span>}
                  </div>
                  <div className="flex gap-11 items-center">
                    <div className="w-3.5 h-3.5 border border-black flex items-center justify-center font-bold text-[10px]">
                      {menro[item.key] === 'complied' ? '✓' : ''}
                    </div>
                    <div className="w-3.5 h-3.5 border border-[#2B5B26] flex items-center justify-center font-bold text-[10px] text-[#2B5B26]">
                      {menro[item.key] === 'no' ? '✓' : ''}
                    </div>
                  </div>
                </div>
              ))}
            </div>

            <div className="mt-2 pl-6 flex items-end gap-2 w-full text-[9px] tabular-nums">
              <span className="font-bold shrink-0">DATE OF DESLUDGING OF SEPTIC TANK (latest):</span>
              <span className="flex-1 border-b border-black px-2 font-normal min-h-[14px] leading-tight">
                {formatDisplayDate(menro.desludgingDate)}
              </span>
            </div>
          </div>

          <p className="mt-3 text-center italic text-[9.5px]">
            I hereby certify that all information I have provided are true and correct, based on my knowledge.
          </p>
        </div>

               {/* Signatures */}
        <div className="mt-10 grid grid-cols-2 gap-8 items-start pb-1">
          <div className="text-center mx-5">
            <div className="text-[9px] mb-6">&nbsp;</div>
            <div className="font-bold text-[11px] border-b border-black pb-0.5 min-h-[16px] leading-tight">
              {common.ownerName}
            </div>
            <div className="pt-1 leading-tight">
              <div className="text-[8.5px] text-[#2B5B26] font-semibold">
                PRINTED NAME &amp; SIGNATURE
              </div>
              <div className="text-[10px] font-bold text-[#2B5B26]">OWNER</div>
            </div>
          </div>

          <div className="text-center mx-5">
            <div className="text-[9px] text-left mb-6 text-gray-800">Verified by:</div>
            <div className="min-h-[16px] pb-0.5 border-b border-black leading-tight">&nbsp;</div>
            <div className="pt-1 leading-tight">
              <div className="font-bold text-[11px]">{menro.menroOfficer}</div>
              <div className="text-[9.5px] font-bold text-[#2B5B26]">MENRO</div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );

  // --- DEDICATED RECENT LOGS PAGE ---
  const renderLogsPage = () => (
    <div className="w-full max-w-6xl mx-auto bg-white rounded-xl border border-slate-200 shadow-sm overflow-hidden">
      <div className="p-5 border-b border-slate-200 bg-slate-50 flex flex-col sm:flex-row sm:items-center justify-between gap-4">
        <div>
          <h2 className="text-lg font-bold text-slate-900 flex items-center gap-2">
            <History className="w-5 h-5 text-emerald-700" />
            Recent Print Logs
          </h2>
          <p className="text-xs text-slate-600 mt-0.5">
            Showing {filteredLogs.length} of {recentLogs.length} recorded prints
            {logDeptFilter !== 'ALL' ? ` • ${logDeptFilter}` : ''}
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
                    <button
            onClick={handleExportExcel}
            disabled={filteredLogs.length === 0}
            className="flex items-center gap-2 px-3.5 py-2 bg-emerald-700 hover:bg-emerald-800 disabled:opacity-40 text-white text-xs font-bold rounded-lg shadow-xs transition cursor-pointer"
          >
            <Download className="w-4 h-4" />
            {logDeptFilter === 'ALL'
              ? 'Export Excel (Per Dept Sheet)'
              : `Export Excel (${logDeptFilter})`}
          </button>

          <button
            onClick={handleExportPDF}
            disabled={filteredLogs.length === 0}
            className="flex items-center gap-2 px-3.5 py-2 bg-slate-900 hover:bg-slate-800 disabled:opacity-40 text-white text-xs font-bold rounded-lg shadow-xs transition cursor-pointer"
          >
            <Printer className="w-4 h-4" />
            Export PDF ({filteredLogs.length})
          </button>
        </div>
      </div>

      {/* Filters & Search Bar */}
      <div className="p-4 border-b border-slate-200 space-y-3">
        <div className="flex flex-col sm:flex-row items-stretch sm:items-center justify-between gap-3">
          {/* Date Filter */}
          <div className="flex flex-wrap gap-1.5">
            {[
              ['all', 'All Records'],
              ['today', 'Today'],
              ['week', 'Last 7 Days'],
              ['month', 'This Month'],
            ].map(([val, lbl]) => (
              <button
                key={val}
                onClick={() => setLogFilter(val)}
                className={`px-3 py-1.5 text-xs font-semibold rounded-md border transition cursor-pointer ${
                  logFilter === val
                    ? 'bg-slate-900 text-white border-slate-900'
                    : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                }`}
              >
                {lbl}
              </button>
            ))}
          </div>

          {/* Search */}
          <div className="relative w-full sm:w-72">
            <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={logSearch}
              onChange={(e) => setLogSearch(e.target.value)}
              placeholder="Filter logs (Business, Owner, OR, Dept)..."
              className="w-full bg-white border border-slate-300 rounded-md pl-9 pr-8 py-1.5 text-xs text-slate-900 focus:outline-none focus:border-emerald-600 focus:ring-1 focus:ring-emerald-600"
            />
            {logSearch && (
              <button
                onClick={() => setLogSearch('')}
                className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            )}
          </div>
        </div>

        {/* Department Filter Row */}
        <div className="flex flex-wrap items-center gap-1.5">
          <span className="text-[11px] font-semibold text-slate-500 mr-1">Department:</span>
          {['ALL', 'MPDO', 'MHO', 'OME', 'MENRO'].map((dept) => (
            <button
              key={dept}
              onClick={() => setLogDeptFilter(dept)}
              className={`px-2.5 py-1 text-[11px] font-semibold rounded-md border transition cursor-pointer ${
                logDeptFilter === dept
                  ? 'bg-emerald-700 text-white border-emerald-700'
                  : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-50'
              }`}
            >
              {dept}
            </button>
          ))}
        </div>
      </div>

      {/* Table */}
      <div className="overflow-x-auto max-h-[calc(100vh-300px)] overflow-y-auto">
        <table className="w-full text-left border-collapse text-xs">
          <thead className="bg-slate-100 text-slate-700 font-semibold sticky top-0 border-b border-slate-200 z-10">
            <tr>
              <th className="py-3 px-4">Date &amp; Time</th>
              <th className="py-3 px-4">Business Name</th>
              <th className="py-3 px-4">Owner</th>
              <th className="py-3 px-4">Departments</th>
              <th className="py-3 px-4">O.R. No.</th>
              <th className="py-3 px-4 text-right">Amount</th>
              <th className="py-3 px-4 text-center">Action</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-200">
            {filteredLogs.length === 0 ? (
              <tr>
                <td colSpan={7} className="py-12 text-center text-slate-400">
                  No matching print logs found.
                </td>
              </tr>
            ) : (
              filteredLogs.map((log) => (
                <tr key={log.id} className="hover:bg-slate-50 transition">
                  <td className="py-3 px-4 text-slate-600 whitespace-nowrap tabular-nums">
                    {new Date(log.created_at).toLocaleString('en-PH', {
                      month: 'short',
                      day: 'numeric',
                      year: 'numeric',
                      hour: '2-digit',
                      minute: '2-digit',
                    })}
                  </td>
                  <td className="py-3 px-4 font-semibold text-slate-900">
                    {log.business_name || '—'}
                  </td>
                  <td className="py-3 px-4 text-slate-700">{log.owner_name || '—'}</td>
                  <td className="py-3 px-4">
                    <span className="inline-block px-2 py-0.5 bg-emerald-50 text-emerald-800 border border-emerald-200 rounded text-[11px] font-semibold">
                      {log.departments}
                    </span>
                  </td>
                  <td className="py-3 px-4 text-slate-700 tabular-nums">{log.or_no || '—'}</td>
                  <td className="py-3 px-4 text-right text-slate-800 font-medium tabular-nums">
                    {log.amount ? `₱${log.amount}` : '—'}
                  </td>
                  <td className="py-3 px-4 text-center">
                    <div className="flex items-center justify-center gap-1">
                      <button
                        onClick={() => handleEditLog(log)}
                        className="p-1.5 text-slate-400 hover:text-amber-600 hover:bg-amber-50 rounded transition cursor-pointer"
                        title="Edit record"
                      >
                        <Pencil className="w-4 h-4" />
                      </button>
                      <button
                        onClick={() => requestDeleteLog(log)}
                        className="p-1.5 text-slate-400 hover:text-red-600 hover:bg-red-50 rounded transition cursor-pointer"
                        title="Delete log"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </div>
                  </td>
                </tr>
              ))
            )}
          </tbody>
        </table>
      </div>
    </div>
  );

  const renderPermitById = (id) => {
    switch (id) {
      case 'mpdo':
        return renderMPDO();
      case 'mho':
        return renderMHO();
      case 'ome':
        return renderOME();
      case 'menro':
        return renderMENRO();
      default:
        return null;
    }
  };

  return (
    <div className="min-h-screen bg-slate-100 text-slate-900 flex flex-col lg:flex-row">
      {/* Print & A4 Exact Styles */}
      <style>{`
        .a4-sheet {
          width: 210mm;
          min-height: 297mm;
          box-sizing: border-box;
        }
        @media print {
          @page {
            size: A4 portrait;
            margin: 0;
          }
          body, html {
            background: white !important;
            margin: 0 !important;
            padding: 0 !important;
          }
          .no-print {
            display: none !important;
          }
          .print-container {
            padding: 0 !important;
            margin: 0 !important;
            background: white !important;
            display: block !important;
            overflow: visible !important;
          }
          .a4-sheet {
            width: 210mm !important;
            height: 297mm !important;
            box-shadow: none !important;
            border: none !important;
            margin: 0 !important;
            page-break-after: always;
            break-after: page;
            -webkit-print-color-adjust: exact !important;
            print-color-adjust: exact !important;
          }
          .a4-sheet:last-child {
            page-break-after: auto;
            break-after: auto;
          }
        }
      `}</style>

      {/* SIDEBAR: Clean Light Mode Single Entry Form */}
      <aside className="no-print w-full lg:w-[400px] xl:w-[430px] bg-white border-r border-slate-200 flex flex-col lg:h-screen lg:sticky lg:top-0 overflow-hidden shrink-0 shadow-sm">
        {/* Sidebar Header */}
        <div className="p-4 border-b border-slate-200 bg-slate-50">
          <div className="flex items-center justify-between gap-2">
            {/* Logos + Title sa iisang row */}
            <div className="flex items-center gap-2.5 min-w-0">
              <div className="flex items-center gap-1 shrink-0">
                <img
                  src="/angat-seal.png"
                  alt="Angat Seal"
                  className="w-8 h-8 object-contain"
                />
                <img
                  src="/bagong-pilipinas.png"
                  alt="Bagong Pilipinas"
                  className="w-8 h-8 object-contain"
                />
                <img
                  src="/bplo-logo.png"
                  alt="BPLO Angat"
                  className="w-8 h-8 object-contain"
                />
              </div>

              <div className="min-w-0 border-l border-slate-300 pl-2.5">
                <h1 className="text-[13px] font-bold leading-tight text-slate-900 truncate">
                  Municipality of Angat
                </h1>
                <p className="text-[11px] font-semibold text-emerald-700 leading-tight truncate">
                  Permit System
                </p>
                <p className="text-[9.5px] text-slate-500 leading-tight truncate">
                  Multi-Department A4 Hub
                </p>
              </div>
            </div>

            <button
              onClick={handleReset}
              className="p-1.5 bg-white border border-slate-300 hover:bg-red-50 hover:text-red-600 hover:border-red-200 text-slate-500 rounded-md transition cursor-pointer shrink-0"
              title="Reset / Clear Form"
            >
              <RotateCcw className="w-4 h-4" />
            </button>
          </div>

          {/* Editing Mode Indicator Banner */}
          {editingLogId && (
            <div className="mt-2.5 px-2.5 py-1.5 bg-amber-50 border border-amber-200 rounded-md flex items-center justify-between text-[11px] text-amber-800">
              <span className="font-semibold">Editing existing log record</span>
              <button
                onClick={handleReset}
                className="underline hover:text-amber-950 font-semibold cursor-pointer"
              >
                Cancel
              </button>
            </div>
          )}

          {/* Masterlist Autofill Search */}
          <div className="mt-3 relative" ref={searchBoxRef}>
            <div className="relative">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                onFocus={() => suggestions.length > 0 && setShowDropdown(true)}
                placeholder="Search masterlist (Business, Owner)..."
                className="w-full bg-white border border-slate-300 rounded-md pl-8 pr-7 py-1.5 text-xs text-slate-900 focus:outline-none focus:border-emerald-600 focus:ring-1 focus:ring-emerald-600"
              />
              {searchQuery && (
                <button
                  onClick={() => {
                    setSearchQuery('');
                    setSuggestions([]);
                    setShowDropdown(false);
                  }}
                  className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600"
                >
                  <X className="w-3.5 h-3.5" />
                </button>
              )}
            </div>

            {showDropdown && (
              <div className="absolute left-0 right-0 mt-1 bg-white border border-slate-200 rounded-md shadow-lg z-30 max-h-56 overflow-y-auto">
                {isSearching ? (
                  <div className="px-3 py-2 text-[11px] text-slate-500">Searching...</div>
                ) : suggestions.length > 0 ? (
                  suggestions.map((biz, idx) => (
                    <button
                      key={biz.id || idx}
                      onClick={() => handleSelectBusiness(biz)}
                      className="w-full text-left px-3 py-2 hover:bg-emerald-50 border-b border-slate-100 last:border-b-0 transition"
                    >
                      <div className="text-xs font-semibold text-slate-900 truncate">
                        {biz.business_name}
                      </div>
                      <div className="text-[10.5px] text-slate-500 truncate">
                        {biz.owner_name}
                        {biz.barangay ? ` • ${biz.barangay}` : ''}
                      </div>
                    </button>
                  ))
                ) : (
                  <div className="px-3 py-2 text-[11px] text-slate-500">
                    No matching business found.
                  </div>
                )}
              </div>
            )}
          </div>
        </div>

        {/* Scrollable Form Fields */}
        <div className="flex-1 overflow-y-auto p-4 space-y-3 bg-slate-50/50">
          {/* Common Fields Section */}
          <div className="bg-white border border-slate-200 rounded-lg overflow-hidden shadow-xs">
            <button
              onClick={() => toggleSection('common')}
              className="w-full px-3.5 py-2.5 flex items-center justify-between text-xs font-semibold uppercase tracking-wider text-emerald-800 hover:bg-slate-50 transition"
            >
              <span>Common Business Details</span>
              {openSections.common ? <ChevronDown className="w-4 h-4" /> : <ChevronRight className="w-4 h-4" />}
            </button>
            {openSections.common && (
              <div className="p-3.5 pt-2 space-y-2.5 border-t border-slate-200">
                <div>
                  <label className="block text-[11px] font-medium text-slate-600 mb-1">Business Name / Establishment</label>
                  <input
                    type="text"
                    value={common.businessName}
                    onChange={(e) => setCommon({ ...common, businessName: e.target.value })}
                    className="w-full bg-white border border-slate-300 rounded px-2.5 py-1.5 text-xs text-slate-900 focus:outline-none focus:border-emerald-600"
                    placeholder="e.g. Delrio Home Made"
                  />
                </div>
                <div>
                  <label className="block text-[11px] font-medium text-slate-600 mb-1">Owner / Applicant / Lessee</label>
                  <input
                    type="text"
                    value={common.ownerName}
                    onChange={(e) => setCommon({ ...common, ownerName: e.target.value })}
                    className="w-full bg-white border border-slate-300 rounded px-2.5 py-1.5 text-xs text-slate-900 focus:outline-none focus:border-emerald-600"
                    placeholder="e.g. Maureen Del Rosario"
                  />
                </div>
                <div>
                  <label className="block text-[11px] font-medium text-slate-600 mb-1">Address / Business Location</label>
                  <input
                    type="text"
                    value={common.address}
                    onChange={(e) => setCommon({ ...common, address: e.target.value })}
                    className="w-full bg-white border border-slate-300 rounded px-2.5 py-1.5 text-xs text-slate-900 focus:outline-none focus:border-emerald-600"
                    placeholder="e.g. Sta. Lucia, Angat, Bulacan"
                  />
                </div>
                <div className="grid grid-cols-2 gap-2.5">
                  <div>
                    <label className="block text-[11px] font-medium text-slate-600 mb-1">Type of Business</label>
                    <input
                      type="text"
                      value={common.typeOfBusiness}
                      onChange={(e) => setCommon({ ...common, typeOfBusiness: e.target.value })}
                      className="w-full bg-white border border-slate-300 rounded px-2.5 py-1.5 text-xs text-slate-900 focus:outline-none focus:border-emerald-600"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] font-medium text-slate-600 mb-1">Contact No.</label>
                    <input
                      type="text"
                      value={common.contactNo}
                      onChange={(e) => setCommon({ ...common, contactNo: e.target.value })}
                      className="w-full bg-white border border-slate-300 rounded px-2.5 py-1.5 text-xs text-slate-900 tabular-nums focus:outline-none focus:border-emerald-600"
                    />
                  </div>
                </div>
                <div className="grid grid-cols-2 gap-2.5">
                  <div>
                    <label className="block text-[11px] font-medium text-slate-600 mb-1">O.R. No.</label>
                    <input
                      type="text"
                      value={common.orNo}
                      onChange={(e) => setCommon({ ...common, orNo: e.target.value })}
                      className="w-full bg-white border border-slate-300 rounded px-2.5 py-1.5 text-xs text-slate-900 tabular-nums focus:outline-none focus:border-emerald-600"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] font-medium text-slate-600 mb-1">Amount (₱)</label>
                    <input
                      type="text"
                      value={common.amount}
                      onChange={(e) => setCommon({ ...common, amount: e.target.value })}
                      className="w-full bg-white border border-slate-300 rounded px-2.5 py-1.5 text-xs text-slate-900 tabular-nums focus:outline-none focus:border-emerald-600"
                    />
                  </div>
                </div>
                <div className="grid grid-cols-2 gap-2.5">
                  <div>
                    <label className="block text-[11px] font-medium text-slate-600 mb-1">Date Paid</label>
                    <input
                      type="date"
                      value={common.datePaid}
                      onChange={(e) => setCommon({ ...common, datePaid: e.target.value })}
                      className="w-full bg-white border border-slate-300 rounded px-2.5 py-1.5 text-xs text-slate-900 tabular-nums focus:outline-none focus:border-emerald-600"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] font-medium text-slate-600 mb-1">Date Issued</label>
                    <input
                      type="date"
                      value={common.dateIssued}
                      onChange={(e) => setCommon({ ...common, dateIssued: e.target.value })}
                      className="w-full bg-white border border-slate-300 rounded px-2.5 py-1.5 text-xs text-slate-900 tabular-nums focus:outline-none focus:border-emerald-600"
                    />
                  </div>
                </div>
              </div>
            )}
          </div>

          {/* MPDO Specific */}
          {shouldShowSection('mpdo') && (
            <div className="bg-white border border-slate-200 rounded-lg overflow-hidden shadow-xs">
              <button
                onClick={() => toggleSection('mpdo')}
                className="w-full px-3.5 py-2.5 flex items-center justify-between text-xs font-semibold text-sky-700 hover:bg-slate-50 transition"
              >
                <span className="flex items-center gap-2"><Building2 className="w-3.5 h-3.5" /> MPDO — Locational Clearance</span>
                {openSections.mpdo ? <ChevronDown className="w-4 h-4" /> : <ChevronRight className="w-4 h-4" />}
              </button>
              {openSections.mpdo && (
                <div className="p-3.5 pt-2 space-y-2.5 border-t border-slate-200">
                  <div className="grid grid-cols-2 gap-2.5">
                    <div>
                      <label className="block text-[11px] font-medium text-slate-600 mb-1">LC Decision No.</label>
                      <input
                        type="text"
                        value={mpdo.lcDecisionNo}
                        onChange={(e) => setMpdo({ ...mpdo, lcDecisionNo: e.target.value })}
                        className="w-full bg-white border border-slate-300 rounded px-2.5 py-1.5 text-xs text-slate-900 tabular-nums"
                      />
                    </div>
                    <div>
                      <label className="block text-[11px] font-medium text-slate-600 mb-1">Series Of</label>
                      <input
                        type="text"
                        value={mpdo.seriesOf}
                        onChange={(e) => setMpdo({ ...mpdo, seriesOf: e.target.value })}
                        className="w-full bg-white border border-slate-300 rounded px-2.5 py-1.5 text-xs text-slate-900 tabular-nums"
                      />
                    </div>
                  </div>
                  <div className="grid grid-cols-2 gap-2.5">
                    <div>
                      <label className="block text-[11px] font-medium text-slate-600 mb-1">TCT / ARP No.</label>
                      <input
                        type="text"
                        value={mpdo.tctArpNo}
                        onChange={(e) => setMpdo({ ...mpdo, tctArpNo: e.target.value })}
                        className="w-full bg-white border border-slate-300 rounded px-2.5 py-1.5 text-xs text-slate-900 tabular-nums"
                      />
                    </div>
                    <div>
                      <label className="block text-[11px] font-medium text-slate-600 mb-1">ZC No.</label>
                      <input
                        type="text"
                        value={mpdo.zcNo}
                        onChange={(e) => setMpdo({ ...mpdo, zcNo: e.target.value })}
                        className="w-full bg-white border border-slate-300 rounded px-2.5 py-1.5 text-xs text-slate-900 tabular-nums"
                      />
                    </div>
                  </div>
                  <div className="grid grid-cols-2 gap-2.5">
                    <div>
                      <label className="block text-[11px] font-medium text-slate-600 mb-1">Land Area (SQ. M.)</label>
                      <input
                        type="text"
                        value={mpdo.landArea}
                        onChange={(e) => setMpdo({ ...mpdo, landArea: e.target.value })}
                        className="w-full bg-white border border-slate-300 rounded px-2.5 py-1.5 text-xs text-slate-900 tabular-nums"
                      />
                    </div>
                    <div>
                      <label className="block text-[11px] font-medium text-slate-600 mb-1">Building Area (SQ. M.)</label>
                      <input
                        type="text"
                        value={mpdo.buildingArea}
                        onChange={(e) => setMpdo({ ...mpdo, buildingArea: e.target.value })}
                        className="w-full bg-white border border-slate-300 rounded px-2.5 py-1.5 text-xs text-slate-900 tabular-nums"
                      />
                    </div>
                  </div>
                  <div>
                    <label className="block text-[11px] font-medium text-slate-600 mb-1">Right Over Land</label>
                    <input
                      type="text"
                      value={mpdo.rightOverLand}
                      onChange={(e) => setMpdo({ ...mpdo, rightOverLand: e.target.value })}
                      className="w-full bg-white border border-slate-300 rounded px-2.5 py-1.5 text-xs text-slate-900"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] font-medium text-slate-600 mb-1">Evaluation of Facts</label>
                    <textarea
                      rows={3}
                      value={mpdo.evaluationOfFacts}
                      onChange={(e) => setMpdo({ ...mpdo, evaluationOfFacts: e.target.value })}
                      className="w-full bg-white border border-slate-300 rounded px-2.5 py-1.5 text-xs text-slate-900"
                    />
                  </div>
                </div>
              )}
            </div>
          )}

          {/* MHO Specific */}
          {shouldShowSection('mho') && (
            <div className="bg-white border border-slate-200 rounded-lg overflow-hidden shadow-xs">
              <button
                onClick={() => toggleSection('mho')}
                className="w-full px-3.5 py-2.5 flex items-center justify-between text-xs font-semibold text-emerald-700 hover:bg-slate-50 transition"
              >
                <span className="flex items-center gap-2"><HeartPulse className="w-3.5 h-3.5" /> MHO — Sanitary Permit</span>
                {openSections.mho ? <ChevronDown className="w-4 h-4" /> : <ChevronRight className="w-4 h-4" />}
              </button>
              {openSections.mho && (
                <div className="p-3.5 pt-2 space-y-2.5 border-t border-slate-200">
                  <div>
                    <label className="block text-[11px] font-medium text-slate-600 mb-1">Sanitary Permit No.</label>
                    <input
                      type="text"
                      value={mho.sanitaryPermitNo}
                      onChange={(e) => setMho({ ...mho, sanitaryPermitNo: e.target.value })}
                      className="w-full bg-white border border-slate-300 rounded px-2.5 py-1.5 text-xs text-slate-900 tabular-nums"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] font-medium text-slate-600 mb-1">Date of Expiration</label>
                    <input
                      type="text"
                      value={mho.expirationDate}
                      onChange={(e) => setMho({ ...mho, expirationDate: e.target.value })}
                      className="w-full bg-white border border-slate-300 rounded px-2.5 py-1.5 text-xs text-slate-900 tabular-nums"
                    />
                  </div>
                </div>
              )}
            </div>
          )}

          {/* OME Specific */}
          {shouldShowSection('ome') && (
            <div className="bg-white border border-slate-200 rounded-lg overflow-hidden shadow-xs">
              <button
                onClick={() => toggleSection('ome')}
                className="w-full px-3.5 py-2.5 flex items-center justify-between text-xs font-semibold text-indigo-800 hover:bg-slate-50 transition"
              >
                <span className="flex items-center gap-2"><ChartNoAxesCombined className="w-3.5 h-3.5" /> OME — Annual Inspection</span>
                {openSections.ome ? <ChevronDown className="w-4 h-4" /> : <ChevronRight className="w-4 h-4" />}
              </button>
              {openSections.ome && (
                <div className="p-3.5 pt-2 space-y-2.5 border-t border-slate-200">
                  <div className="grid grid-cols-2 gap-2.5">
                    <div>
                      <label className="block text-[11px] font-medium text-slate-600 mb-1">Certificate No.</label>
                      <input
                        type="text"
                        value={ome.certificateNo}
                        onChange={(e) => setOme({ ...ome, certificateNo: e.target.value })}
                        className="w-full bg-white border border-slate-300 rounded px-2.5 py-1.5 text-xs text-slate-900 tabular-nums"
                      />
                    </div>
                    <div>
                      <label className="block text-[11px] font-medium text-slate-600 mb-1">Fee Paid (₱)</label>
                      <input
                        type="text"
                        value={ome.feePaid}
                        onChange={(e) => setOme({ ...ome, feePaid: e.target.value })}
                        className="w-full bg-white border border-slate-300 rounded px-2.5 py-1.5 text-xs text-slate-900 tabular-nums"
                      />
                    </div>
                  </div>
                  <div className="grid grid-cols-2 gap-2.5">
                    <div>
                      <label className="block text-[11px] font-medium text-slate-600 mb-1">Character of Occupancy</label>
                      <input
                        type="text"
                        value={ome.characterOfOccupancy}
                        onChange={(e) => setOme({ ...ome, characterOfOccupancy: e.target.value })}
                        className="w-full bg-white border border-slate-300 rounded px-2.5 py-1.5 text-xs text-slate-900"
                      />
                    </div>
                    <div>
                      <label className="block text-[11px] font-medium text-slate-600 mb-1">Group</label>
                      <input
                        type="text"
                        value={ome.group}
                        onChange={(e) => setOme({ ...ome, group: e.target.value })}
                        className="w-full bg-white border border-slate-300 rounded px-2.5 py-1.5 text-xs text-slate-900"
                      />
                    </div>
                  </div>
                  <div className="grid grid-cols-2 gap-2.5">
                    <div>
                      <label className="block text-[11px] font-medium text-slate-600 mb-1">Cert. of Occupancy No.</label>
                      <input
                        type="text"
                        value={ome.occupancyCertNo}
                        onChange={(e) => setOme({ ...ome, occupancyCertNo: e.target.value })}
                        className="w-full bg-white border border-slate-300 rounded px-2.5 py-1.5 text-xs text-slate-900 tabular-nums"
                      />
                    </div>
                    <div>
                      <label className="block text-[11px] font-medium text-slate-600 mb-1">Occupancy Date</label>
                      <input
                        type="date"
                        value={ome.occupancyDateIssued}
                        onChange={(e) => setOme({ ...ome, occupancyDateIssued: e.target.value })}
                        className="w-full bg-white border border-slate-300 rounded px-2.5 py-1.5 text-xs text-slate-900 tabular-nums"
                      />
                    </div>
                  </div>
                </div>
              )}
            </div>
          )}

          {/* MENRO Specific */}
          {shouldShowSection('menro') && (
            <div className="bg-white border border-slate-200 rounded-lg overflow-hidden shadow-xs">
              <button
                onClick={() => toggleSection('menro')}
                className="w-full px-3.5 py-2.5 flex items-center justify-between text-xs font-semibold text-green-800 hover:bg-slate-50 transition"
              >
                <span className="flex items-center gap-2"><Leaf className="w-3.5 h-3.5" /> MENRO — Environmental Clearance</span>
                {openSections.menro ? <ChevronDown className="w-4 h-4" /> : <ChevronRight className="w-4 h-4" />}
              </button>
              {openSections.menro && (
                <div className="p-3.5 pt-2 space-y-2.5 border-t border-slate-200">
                  <div className="grid grid-cols-2 gap-2.5">
                    <div>
                      <label className="block text-[11px] font-medium text-slate-600 mb-1">Series No.</label>
                      <input
                        type="text"
                        value={menro.seriesNo}
                        onChange={(e) => setMenro({ ...menro, seriesNo: e.target.value })}
                        className="w-full bg-white border border-slate-300 rounded px-2.5 py-1.5 text-xs text-slate-900 tabular-nums"
                      />
                    </div>
                    <div>
                      <label className="block text-[11px] font-medium text-slate-600 mb-1">ECC / CNC</label>
                      <input
                        type="text"
                        value={menro.eccCnc}
                        onChange={(e) => setMenro({ ...menro, eccCnc: e.target.value })}
                        className="w-full bg-white border border-slate-300 rounded px-2.5 py-1.5 text-xs text-slate-900"
                      />
                    </div>
                  </div>
                  <div>
                    <label className="block text-[11px] font-medium text-slate-600 mb-1">Date of Desludging (Latest)</label>
                    <input
                      type="date"
                      value={menro.desludgingDate}
                      onChange={(e) => setMenro({ ...menro, desludgingDate: e.target.value })}
                      className="w-full bg-white border border-slate-300 rounded px-2.5 py-1.5 text-xs text-slate-900 tabular-nums"
                    />
                  </div>

                  {/* Big Establishment Toggle */}
                  <label className="flex items-start gap-2 pt-1 cursor-pointer select-none">
                    <input
                      type="checkbox"
                      checked={menro.isBigEstablishment}
                      onChange={(e) =>
                        setMenro({ ...menro, isBigEstablishment: e.target.checked })
                      }
                      className="mt-0.5 rounded border-slate-300 text-emerald-700 focus:ring-emerald-600"
                    />
                    <span className="text-[11px] font-semibold text-slate-700 leading-tight">
                      Big Establishment{' '}
                      <span className="font-normal text-slate-500">
                        (Piggery / Poultry / Factory / Crushing Plant / Hospital / Clinic)
                      </span>
                    </span>
                  </label>

                  {menro.isBigEstablishment && (
                    <div className="p-2.5 bg-slate-50 border border-slate-200 rounded-md space-y-2.5">
                      {[
                        ['Wastewater Discharge Permit', 'wastewaterPermit', 'wastewaterValidUntil'],
                        ['Pollution Control Officer', 'pco', 'pcoValidUntil'],
                        ['Permit to Operate', 'permitToOperate', 'permitToOperateValidUntil'],
                        ['HazWasteGenID', 'hazWasteGenId', 'hazWasteValidUntil'],
                        ['License to Operate', 'licenseToOperate', 'licenseToOperateValidUntil'],
                      ].map(([title, key, validKey]) => (
                        <div key={key} className="space-y-1">
                          <label className="block text-[10.5px] font-semibold text-slate-700">
                            {title}
                          </label>
                          <div className="grid grid-cols-2 gap-2">
                            <input
                              type="text"
                              placeholder="Permit / ID / Name"
                              value={menro[key]}
                              onChange={(e) =>
                                setMenro({ ...menro, [key]: e.target.value })
                              }
                              className="w-full bg-white border border-slate-300 rounded px-2 py-1 text-[11px] text-slate-900"
                            />
                            <input
                              type="date"
                              title="Valid Until"
                              value={menro[validKey]}
                              onChange={(e) =>
                                setMenro({ ...menro, [validKey]: e.target.value })
                              }
                              className="w-full bg-white border border-slate-300 rounded px-2 py-1 text-[11px] text-slate-900 tabular-nums"
                            />
                          </div>
                        </div>
                      ))}
                    </div>
                  )}

                  <div className="pt-1">
                    <div className="text-[11px] text-slate-600 font-semibold mb-1.5">Small Establishment Checklist</div>
                    {[
                      ['check1', '1. Segregation at Source'],
                      ['check2', '2. Two Container Bins'],
                      ['check3', '3. Cleanliness of Store Area'],
                      ['check4', '4. Hygienic Septic Tank'],
                    ].map(([k, lbl]) => (
                      <div key={k} className="flex items-center justify-between text-[11px] py-1">
                        <span className="text-slate-700">{lbl}</span>
                        <div className="flex gap-2">
                          <button
                            onClick={() => setMenro({ ...menro, [k]: menro[k] === 'complied' ? '' : 'complied' })}
                            className={`px-2 py-0.5 rounded text-[10px] font-semibold transition border ${
                              menro[k] === 'complied'
                                ? 'bg-emerald-600 text-white border-emerald-600'
                                : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-100'
                            }`}
                          >
                            YES
                          </button>
                          <button
                            onClick={() => setMenro({ ...menro, [k]: menro[k] === 'no' ? '' : 'no' })}
                            className={`px-2 py-0.5 rounded text-[10px] font-semibold transition border ${
                              menro[k] === 'no'
                                ? 'bg-red-600 text-white border-red-600'
                                : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-100'
                            }`}
                          >
                            NO
                          </button>
                        </div>
                      </div>
                    ))}
                  </div>
                </div>
              )}
            </div>
          )}
        </div>
      </aside>

      {/* MAIN AREA: Preview Toolbar + A4 Print Area / Recent Logs Page */}
      <main className="flex-1 flex flex-col min-w-0">
        {/* Top Toolbar */}
        <header className="no-print bg-white border-b border-slate-200 px-4 py-3 flex flex-wrap items-center justify-between gap-3 sticky top-0 z-20 shadow-xs">
          {/* Department Tabs + All Selected + Recent Logs Page Tab */}
          <div className="flex flex-wrap items-center gap-1.5">
            {departments.map((dept) => {
              const Icon = dept.icon;
              const isActive = activeTab === dept.id;
              return (
                <div key={dept.id} className="flex items-center">
                  <button
                    onClick={() => {
                      setActiveTab(dept.id);
                      setOpenSections({
                        common: false,
                        mpdo: false,
                        mho: false,
                        ome: false,
                        menro: false,
                        [dept.id]: true,
                      });
                    }}
                    className={`flex items-center gap-1.5 px-3 py-1.5 rounded-l-md text-xs font-semibold transition border cursor-pointer ${
                      isActive
                        ? 'bg-slate-900 text-white border-slate-900'
                        : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                    }`}
                  >
                    <Icon className={`w-3.5 h-3.5 ${isActive ? 'text-emerald-400' : 'text-slate-500'}`} />
                    {dept.label}
                  </button>
                  <button
                    onClick={() => toggleSelectedPermit(dept.id)}
                    className="px-1.5 py-1.5 bg-white border border-l-0 border-slate-300 rounded-r-md hover:bg-slate-100 text-slate-500 cursor-pointer"
                    title={`Include ${dept.label} in Print All Selected`}
                  >
                    {selectedPermits[dept.id] ? (
                      <CheckSquare className="w-3.5 h-3.5 text-emerald-600" />
                    ) : (
                      <Square className="w-3.5 h-3.5 text-slate-300" />
                    )}
                  </button>
                </div>
              );
            })}

            <button
              onClick={() => setActiveTab('all')}
              className={`flex items-center gap-1.5 px-3 py-1.5 rounded-md text-xs font-semibold transition border ml-1 cursor-pointer ${
                activeTab === 'all'
                  ? 'bg-emerald-700 text-white border-emerald-700'
                  : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
              }`}
            >
              <Layers className="w-3.5 h-3.5" />
              All Selected ({selectedCount})
            </button>

            <button
              onClick={() => {
                setActiveTab('logs');
                fetchLogs();
              }}
              className={`flex items-center gap-1.5 px-3 py-1.5 rounded-md text-xs font-semibold transition border ml-1 cursor-pointer ${
                activeTab === 'logs'
                  ? 'bg-slate-900 text-white border-slate-900'
                  : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
              }`}
            >
              <History className="w-3.5 h-3.5" />
              Recent Logs ({recentLogs.length})
            </button>
          </div>

          {/* Action Buttons (hidden when viewing Logs page) */}
          {activeTab !== 'logs' && (
            <div className="flex flex-wrap items-center gap-2">
              {!editingLogId && (lastPrintedLog || recentLogs[0]) && (
                <button
                  onClick={() => handleEditLog(lastPrintedLog || recentLogs[0])}
                  className="flex items-center gap-1.5 px-3 py-2 bg-white border border-slate-300 hover:bg-slate-50 text-slate-700 text-xs font-semibold rounded-lg transition cursor-pointer"
                  title="Edit last printed record"
                >
                  <Pencil className="w-3.5 h-3.5" />
                  Edit Last Print
                </button>
              )}

              <button
                onClick={handleReset}
                className="flex items-center gap-1.5 px-3 py-2 bg-white border border-slate-300 hover:bg-red-50 hover:text-red-600 hover:border-red-200 text-slate-600 text-xs font-semibold rounded-lg transition cursor-pointer"
                title="Clear form and start a new record"
              >
                <RotateCcw className="w-3.5 h-3.5" />
                Clear Form
              </button>

              <button
                onClick={handlePrint}
                className={`flex items-center gap-2 px-4 py-2 text-white text-xs font-bold rounded-lg shadow-sm transition cursor-pointer ${
                  editingLogId
                    ? 'bg-amber-600 hover:bg-amber-700'
                    : 'bg-emerald-700 hover:bg-emerald-800'
                }`}
              >
                <Printer className="w-4 h-4" />
                {editingLogId
                  ? 'Update & Print'
                  : activeTab === 'all'
                  ? `Save & Print (${selectedCount})`
                  : `Save & Print ${activeTab.toUpperCase()}`}
              </button>
            </div>
          )}
        </header>

        {/* Main Content Canvas */}
        <div className="print-container flex-1 overflow-auto bg-slate-200/70 p-4 sm:p-8 flex flex-col items-center gap-8">
          {activeTab === 'logs' ? (
            renderLogsPage()
          ) : activeTab === 'all' ? (
            departments.filter((d) => selectedPermits[d.id]).length > 0 ? (
              departments
                .filter((d) => selectedPermits[d.id])
                .map((d) => <div key={d.id}>{renderPermitById(d.id)}</div>)
            ) : (
              <div className="no-print text-center text-slate-500 py-20">
                No permits selected. Check at least one department box above to preview and print.
              </div>
            )
          ) : (
            renderPermitById(activeTab)
          )}
        </div>
      </main>

      {/* Custom Delete Confirmation Modal */}
      {deleteTarget && (
        <div
          className="no-print fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-[2px] p-4"
          onClick={() => setDeleteTarget(null)}
        >
          <div
            className="bg-white rounded-xl border border-slate-200 shadow-2xl w-full max-w-sm p-5"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="flex items-start gap-3">
              <div className="w-10 h-10 rounded-full bg-red-50 border border-red-100 flex items-center justify-center shrink-0">
                <Trash2 className="w-5 h-5 text-red-600" />
              </div>
              <div className="min-w-0">
                <h3 className="text-sm font-bold text-slate-900">
                  Delete Print Log
                </h3>
                <p className="text-xs text-slate-600 mt-1 leading-relaxed">
                  Are you sure you want to delete{' '}
                  <span className="font-semibold text-slate-900">
                    "{deleteTarget.business_name || deleteTarget.owner_name || 'this record'}"
                  </span>
                  ? This action cannot be undone.
                </p>
              </div>
            </div>

            <div className="flex items-center justify-end gap-2 mt-5">
              <button
                onClick={() => setDeleteTarget(null)}
                className="px-3.5 py-1.5 text-xs font-semibold text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 transition cursor-pointer"
              >
                Cancel
              </button>
              <button
                onClick={confirmDeleteLog}
                className="px-3.5 py-1.5 text-xs font-bold text-white bg-red-600 rounded-lg hover:bg-red-700 shadow-xs transition cursor-pointer"
              >
                Delete
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
