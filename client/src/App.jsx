import { useEffect, useMemo, useState } from 'react';
import ExcelJS from 'exceljs';
import {
  ShieldAlert,
  LayoutDashboard,
  ClipboardList,
  AlertTriangle,
  PlusCircle,
  Activity,
  Users,
  Bell,
  FileSpreadsheet,
  History,
  Search,
  Pencil,
  Trash2,
  LogOut,
  Printer,
  Lock,
  X
} from 'lucide-react';
import api from './services/api';

const STATUS_OPTIONS = ['Pending', 'Verified', 'Dispatched', 'Resolved'];

const NAV_ITEMS = [
  { id: 'dashboard', label: 'Dashboard', icon: LayoutDashboard, roles: ['admin', 'official'] },
  { id: 'all-incidents', label: 'All Incidents', icon: ClipboardList, roles: ['admin'] },
  { id: 'urgent-alerts', label: 'Urgent Alerts', icon: AlertTriangle, roles: ['admin'] },
  { id: 'new-entry', label: 'New Entry', icon: PlusCircle, roles: ['admin'] },
  { id: 'responder-load', label: 'Responder & Ambulance Load', icon: Activity, roles: ['admin'] },
  { id: 'roster', label: 'BHERT & Ambulance Roster', icon: Users, roles: ['admin'] },
  { id: 'notifications', label: 'Notifications', icon: Bell, roles: ['admin'] },
  { id: 'reports-export', label: 'Reports & Export', icon: FileSpreadsheet, roles: ['admin', 'official'] },
  { id: 'activity-log', label: 'Activity Log', icon: History, roles: ['admin'] }
];

const emptyForm = {
  incident_code: '',
  incident_type: '',
  location: '',
  status: 'Pending',
  ambulance_unit: '',
  trip_notes: '',
  deployed_personnel: '',
  post_incident_action: '',
  reported_by: ''
};

const statusBadgeStyles = {
  Pending: 'bg-orange-100 text-orange-800 border-orange-300',
  Verified: 'bg-blue-100 text-blue-800 border-blue-300',
  Dispatched: 'bg-orange-500 text-white border-orange-600',
  Resolved: 'bg-blue-700 text-white border-blue-800'
};

function escapeHtml(value) {
  return String(value ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

export default function App() {
  // Auth state
  const [userSession, setUserSession] = useState(null);
  const [loginRole, setLoginRole] = useState('admin');
  const [username, setUsername] = useState('');
  const [password, setPassword] = useState('');
  const [loginError, setLoginError] = useState('');

  // App state
  const [activePage, setActivePage] = useState('dashboard');
  const [incidents, setIncidents] = useState([]);
  const [activities, setActivities] = useState([]);
  const [search, setSearch] = useState('');
  const [statusFilter, setStatusFilter] = useState('All');

  // New Entry page form state
  const [newForm, setNewForm] = useState(emptyForm);

  // Edit Pop-up Modal state
  const [editModalOpen, setEditModalOpen] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [editForm, setEditForm] = useState(emptyForm);

  // View Pop-up Modal state
  const [selectedIncident, setSelectedIncident] = useState(null);

  const [loading, setLoading] = useState(false);
  const [error, setError] = useState('');
  const [message, setMessage] = useState('');

  const isAdmin = userSession?.role === 'admin';

  const visibleNavItems = useMemo(() => {
    if (!userSession) return [];
    return NAV_ITEMS.filter(item => item.roles.includes(userSession.role));
  }, [userSession]);

  const authHeaders = useMemo(
    () => ({ headers: { 'x-user-role': userSession?.role || 'official' } }),
    [userSession]
  );

  async function loadData(term = search, statusVal = statusFilter) {
    setLoading(true);
    setError('');
    try {
      const [incRes, actRes] = await Promise.all([
        api.get('/incidents', { params: { search: term, status: statusVal } }),
        api.get('/incidents/activity')
      ]);
      setIncidents(incRes.data.incidents || []);
      setActivities(actRes.data.activities || []);
    } catch {
      setError('Cannot connect to LEIA backend/MySQL. Ensure server and database are running.');
    } finally {
      setLoading(false);
    }
  }

  useEffect(() => {
    if (userSession) {
      loadData('', 'All');
    }
  }, [userSession]);

  function handleLoginSubmit(e) {
    e.preventDefault();
    setLoginError('');

    const cleanUser = username.trim();
    const cleanPass = password.trim();

    if (!cleanUser || !cleanPass) {
      setLoginError('Please enter both username and password.');
      return;
    }

    if (loginRole === 'admin') {
      if (cleanUser === 'admin183' && cleanPass === 'bhert183') {
        setUserSession({
          role: 'admin',
          name: 'BHERT Nurse Admin',
          username: cleanUser
        });
      } else {
        setLoginError('Invalid Admin credentials. Use admin183 / bhert183 or click Demo Admin.');
        return;
      }
    } else {
      if (cleanUser === 'official183' && cleanPass === 'brgy183') {
        setUserSession({
          role: 'official',
          name: 'Barangay 183 Official',
          username: cleanUser
        });
      } else {
        setLoginError('Invalid Barangay Official credentials. Use official183 / brgy183 or click Demo Official.');
        return;
      }
    }

    setActivePage('dashboard');
    setUsername('');
    setPassword('');
    setMessage('');
    setError('');
  }

  function fillDemoCredentials(roleType) {
    setLoginRole(roleType);
    setLoginError('');
    if (roleType === 'admin') {
      setUsername('admin183');
      setPassword('bhert183');
    } else {
      setUsername('official183');
      setPassword('brgy183');
    }
  }

  function handleLogout() {
    setUserSession(null);
    setSelectedIncident(null);
    setEditModalOpen(false);
    setEditingId(null);
    setNewForm(emptyForm);
    setEditForm(emptyForm);
    setMessage('');
    setError('');
  }

  function startNewEntry() {
    if (!isAdmin) return;
    setNewForm(emptyForm);
    setActivePage('new-entry');
    setMessage('');
    setError('');
  }

  function openEditModal(item) {
    if (!isAdmin) return;
    setEditForm({
      incident_code: item.incident_code || '',
      incident_type: item.incident_type || '',
      location: item.location || '',
      status: item.status || 'Pending',
      ambulance_unit: item.ambulance_unit || '',
      trip_notes: item.trip_notes || '',
      deployed_personnel: item.deployed_personnel || '',
      post_incident_action: item.post_incident_action || '',
      reported_by: item.reported_by || ''
    });
    setEditingId(item.id);
    setEditModalOpen(true);
    setMessage('');
    setError('');
  }

  function closeEditModal() {
    setEditModalOpen(false);
    setEditingId(null);
    setEditForm(emptyForm);
  }

  async function createIncident(e) {
    e.preventDefault();
    if (!isAdmin) return;
    setError('');
    setMessage('');

    try {
      await api.post('/incidents', newForm, authHeaders);
      setMessage('New incident log created successfully.');
      setNewForm(emptyForm);
      setActivePage('all-incidents');
      await loadData();
    } catch (err) {
      setError(err.response?.data?.message || 'Failed to create incident log.');
    }
  }

  async function updateIncident(e) {
    e.preventDefault();
    if (!isAdmin || editingId === null) return;
    setError('');
    setMessage('');

    try {
      await api.put(`/incidents/${editingId}`, editForm, authHeaders);
      if (selectedIncident?.id === editingId) {
        setSelectedIncident({ ...selectedIncident, ...editForm });
      }
      setMessage('Incident log updated successfully.');
      closeEditModal();
      await loadData();
    } catch (err) {
      setError(err.response?.data?.message || 'Failed to update incident log.');
    }
  }

  async function deleteIncident(item) {
    if (!isAdmin) return;
    if (!window.confirm(`Delete incident ${item.incident_code} (${item.incident_type})?`)) return;
    setError('');
    setMessage('');

    try {
      await api.delete(`/incidents/${item.id}`, authHeaders);
      if (selectedIncident?.id === item.id) setSelectedIncident(null);
      setMessage('Incident log deleted.');
      await loadData();
    } catch (err) {
      setError(err.response?.data?.message || 'Failed to delete incident log.');
    }
  }

  const counts = useMemo(() => {
    const map = { Pending: 0, Verified: 0, Dispatched: 0, Resolved: 0 };
    for (const item of incidents) {
      if (map[item.status] !== undefined) map[item.status] += 1;
    }
    return map;
  }, [incidents]);

  const maxCount = Math.max(1, ...Object.values(counts));

  const urgentIncidents = useMemo(
    () => incidents.filter(i => i.status === 'Pending' || i.status === 'Dispatched'),
    [incidents]
  );

  const responderWorkload = useMemo(() => {
    const tally = new Map();
    for (const item of incidents) {
      const names = (item.deployed_personnel || 'Unassigned')
        .split(',')
        .map(n => n.trim())
        .filter(Boolean);
      for (const person of names) {
        const current = tally.get(person) || { person, total: 0, active: 0 };
        current.total += 1;
        if (item.status !== 'Resolved') current.active += 1;
        tally.set(person, current);
      }
    }
    return Array.from(tally.values()).sort((a, b) => b.total - a.total);
  }, [incidents]);

  function handlePrintSheet() {
    const printWindow = window.open('', '_blank', 'width=1200,height=800');
    if (!printWindow) {
      setError('Pop-up blocked. Please allow pop-ups in your browser to open the spreadsheet print view.');
      return;
    }

    const generatedDate = new Date().toLocaleDateString('en-PH', {
      year: 'numeric',
      month: 'long',
      day: 'numeric'
    });

    const rowsHtml = incidents
      .map((item, idx) => {
        const isUrgent = item.status === 'Pending' || item.status === 'Dispatched';
        const rowBg = idx % 2 === 1 ? '#f1f5f9' : '#ffffff';
        const statusBg = isUrgent ? '#ffedd5' : '#dbeafe';
        const statusColor = isUrgent ? '#c2410c' : '#1d4ed8';

        return `
          <tr style="background-color: ${rowBg};">
            <td class="center bold">${escapeHtml(item.incident_code)}</td>
            <td>${escapeHtml(item.incident_type)}</td>
            <td>${escapeHtml(item.location)}</td>
            <td class="center bold" style="background-color: ${statusBg}; color: ${statusColor};">
              ${escapeHtml(item.status)}
            </td>
            <td>${escapeHtml(item.ambulance_unit || 'N/A')}</td>
            <td>${escapeHtml(item.trip_notes || 'N/A')}</td>
            <td>${escapeHtml(item.deployed_personnel || 'N/A')}</td>
            <td>${escapeHtml(item.post_incident_action || 'N/A')}</td>
            <td>${escapeHtml(item.reported_by)}</td>
          </tr>
        `;
      })
      .join('');

    const html = `
      <!DOCTYPE html>
      <html>
        <head>
          <title>LEIA Barangay 183 — Spreadsheet Print View</title>
          <style>
            @page {
              size: A4 landscape;
              margin: 12mm;
            }
            * {
              box-sizing: border-box;
              -webkit-print-color-adjust: exact !important;
              print-color-adjust: exact !important;
            }
            body {
              font-family: Calibri, Arial, sans-serif;
              margin: 0;
              padding: 16px;
              color: #0f172a;
              background: #ffffff;
            }
            .sheet-title {
              text-align: center;
              font-size: 18px;
              font-weight: 700;
              color: #1e3a8a;
              margin: 0 0 4px 0;
            }
            .sheet-subtitle {
              text-align: center;
              font-size: 11px;
              font-style: italic;
              color: #475569;
              margin: 0 0 12px 0;
            }
            table {
              width: 100%;
              border-collapse: collapse;
              font-size: 11px;
            }
            th {
              background-color: #1e3a8a;
              color: #ffffff;
              font-weight: 700;
              text-align: center;
              padding: 7px 6px;
              border: 1px solid #cbd5e1;
              border-bottom: 3px solid #f97316;
            }
            td {
              padding: 6px;
              border: 1px solid #cbd5e1;
              vertical-align: middle;
              word-break: break-word;
            }
            .center {
              text-align: center;
            }
            .bold {
              font-weight: 700;
            }
            .spacer td {
              border: none;
              height: 10px;
              background: #ffffff;
            }
            .totals td {
              background-color: #e2e8f0;
              font-weight: 700;
              border-top: 1px solid #94a3b8;
              border-bottom: 3px double #1e3a8a;
              padding: 7px 6px;
            }
          </style>
        </head>
        <body>
          <h1 class="sheet-title">LEIA — Barangay 183 Emergency Incident &amp; Dispatch Report</h1>
          <p class="sheet-subtitle">Generated on ${escapeHtml(generatedDate)} | Filter: ${escapeHtml(statusFilter)}</p>
          <table>
            <thead>
              <tr>
                <th>Incident Code</th>
                <th>Incident Type</th>
                <th>Location (Brgy. 183)</th>
                <th>Status</th>
                <th>Ambulance Unit</th>
                <th>Trip / Dispatch Notes</th>
                <th>Deployed Personnel</th>
                <th>Post-Incident Action</th>
                <th>Reported By</th>
              </tr>
            </thead>
            <tbody>
              ${rowsHtml || '<tr><td colspan="9" class="center">No incident records found.</td></tr>'}
              <tr class="spacer"><td colspan="9"></td></tr>
              <tr class="totals">
                <td>Total Records</td>
                <td class="center">${incidents.length}</td>
                <td>Pending: ${counts.Pending}</td>
                <td>Verified: ${counts.Verified}</td>
                <td>Dispatched: ${counts.Dispatched}</td>
                <td>Resolved: ${counts.Resolved}</td>
                <td colspan="3">Prepared via LEIA System — Barangay 183</td>
              </tr>
            </tbody>
          </table>
          <script>
            window.onload = function () {
              window.focus();
              window.print();
            };
          </script>
        </body>
      </html>
    `;

    printWindow.document.open();
    printWindow.document.write(html);
    printWindow.document.close();
  }

  async function handleExportExcel() {
    const workbook = new ExcelJS.Workbook();
    workbook.creator = 'LEIA Barangay 183';
    workbook.created = new Date();

    const worksheet = workbook.addWorksheet('Brgy 183 Incident Logs', {
      pageSetup: {
        paperSize: 9,
        orientation: 'landscape',
        fitToPage: true,
        fitToWidth: 1,
        fitToHeight: 0
      }
    });

    worksheet.mergeCells('A1:I1');
    const titleCell = worksheet.getCell('A1');
    titleCell.value = 'LEIA — Barangay 183 Emergency Incident & Dispatch Report';
    titleCell.font = { name: 'Calibri', size: 15, bold: true, color: { argb: 'FF1E3A8A' } };
    titleCell.alignment = { vertical: 'middle', horizontal: 'center' };
    worksheet.getRow(1).height = 28;

    worksheet.mergeCells('A2:I2');
    const subCell = worksheet.getCell('A2');
    subCell.value = `Generated on ${new Date().toLocaleDateString('en-PH', {
      year: 'numeric',
      month: 'long',
      day: 'numeric'
    })} | Filter: ${statusFilter}`;
    subCell.font = { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF475569' } };
    subCell.alignment = { vertical: 'middle', horizontal: 'center' };
    worksheet.getRow(2).height = 20;

    const headers = [
      'Incident Code',
      'Incident Type',
      'Location (Brgy. 183)',
      'Status',
      'Ambulance Unit',
      'Trip / Dispatch Notes',
      'Deployed Personnel',
      'Post-Incident Action',
      'Reported By'
    ];

    const headerRow = worksheet.addRow(headers);
    headerRow.height = 24;
    headerRow.eachCell(cell => {
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF1E3A8A' }
      };
      cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
      cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FF1E3A8A' } },
        bottom: { style: 'medium', color: { argb: 'FFF97316' } },
        left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
        right: { style: 'thin', color: { argb: 'FFCBD5E1' } }
      };
    });

    incidents.forEach((item, index) => {
      const row = worksheet.addRow([
        item.incident_code,
        item.incident_type,
        item.location,
        item.status,
        item.ambulance_unit || 'N/A',
        item.trip_notes || 'N/A',
        item.deployed_personnel || 'N/A',
        item.post_incident_action || 'N/A',
        item.reported_by
      ]);

      row.height = 22;
      const isEven = index % 2 === 1;

      row.eachCell((cell, colNumber) => {
        cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF1E293B' } };
        cell.alignment = {
          vertical: 'middle',
          horizontal: colNumber === 1 || colNumber === 4 ? 'center' : 'left',
          wrapText: true
        };
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: isEven ? 'FFF1F5F9' : 'FFFFFFFF' }
        };
        cell.border = {
          top: { style: 'thin', color: { argb: 'FFE2E8F0' } },
          bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
          left: { style: 'thin', color: { argb: 'FFE2E8F0' } },
          right: { style: 'thin', color: { argb: 'FFE2E8F0' } }
        };

        if (colNumber === 4) {
          const isUrgent = item.status === 'Pending' || item.status === 'Dispatched';
          cell.font = {
            name: 'Calibri',
            size: 10,
            bold: true,
            color: { argb: isUrgent ? 'FFC2410C' : 'FF1D4ED8' }
          };
          cell.fill = {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { argb: isUrgent ? 'FFFFEDD5' : 'FFDBEAFE' }
          };
        }
      });
    });

    worksheet.addRow([]);
    const summaryRow = worksheet.addRow([
      'Total Records',
      incidents.length,
      `Pending: ${counts.Pending}`,
      `Verified: ${counts.Verified}`,
      `Dispatched: ${counts.Dispatched}`,
      `Resolved: ${counts.Resolved}`,
      '',
      '',
      ''
    ]);
    summaryRow.height = 22;
    summaryRow.eachCell((cell, colNumber) => {
      if (colNumber <= 6) {
        cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF0F172A' } };
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FFE2E8F0' }
        };
        cell.border = {
          top: { style: 'thin', color: { argb: 'FF94A3B8' } },
          bottom: { style: 'double', color: { argb: 'FF1E3A8A' } }
        };
        cell.alignment = { vertical: 'middle', horizontal: colNumber === 2 ? 'center' : 'left' };
      }
    });

    worksheet.columns = [
      { width: 16 },
      { width: 28 },
      { width: 26 },
      { width: 15 },
      { width: 20 },
      { width: 30 },
      { width: 28 },
      { width: 36 },
      { width: 20 }
    ];

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
    const url = window.URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `LEIA_Brgy183_Report_${new Date().toISOString().slice(0, 10)}.xlsx`;
    link.click();
    window.URL.revokeObjectURL(url);

    setMessage('Formatted Excel report (.xlsx) downloaded and ready for printing.');
  }

  // ==================== LOGIN SCREEN ====================
  if (!userSession) {
    return (
      <div className="flex min-h-screen items-center justify-center bg-blue-50/60 p-4 text-slate-800">
        <div className="w-full max-w-md rounded-2xl border border-blue-200 bg-white p-7 shadow-md">
          <div className="mb-6 flex items-center gap-3 border-b border-blue-100 pb-4">
            <div className="rounded-xl bg-orange-500 p-2.5 text-white">
              <ShieldAlert size={26} />
            </div>
            <div>
              <h1 className="text-xl font-bold text-blue-950">LEIA — Barangay 183</h1>
              <p className="text-xs text-slate-500">Local Emergency Incident &amp; Action System</p>
            </div>
          </div>

          <div className="mb-5 grid grid-cols-2 gap-2 rounded-xl bg-blue-50 p-1.5">
            <button
              type="button"
              onClick={() => {
                setLoginRole('admin');
                setLoginError('');
              }}
              className={`rounded-lg py-2 text-xs font-bold transition ${
                loginRole === 'admin'
                  ? 'bg-blue-800 text-white shadow-xs'
                  : 'text-blue-900 hover:bg-white'
              }`}
            >
              Admin Login (Nurse)
            </button>
            <button
              type="button"
              onClick={() => {
                setLoginRole('official');
                setLoginError('');
              }}
              className={`rounded-lg py-2 text-xs font-bold transition ${
                loginRole === 'official'
                  ? 'bg-orange-500 text-white shadow-xs'
                  : 'text-blue-900 hover:bg-white'
              }`}
            >
              Barangay Official Login
            </button>
          </div>

          <form onSubmit={handleLoginSubmit} className="space-y-4">
            <div>
              <label className="block text-xs font-semibold text-blue-950">
                {loginRole === 'admin' ? 'Admin Username' : 'Barangay Official Username'}
              </label>
              <input
                type="text"
                value={username}
                onChange={e => setUsername(e.target.value)}
                placeholder={loginRole === 'admin' ? 'admin183' : 'official183'}
                className="mt-1 w-full rounded-lg border border-slate-300 p-2.5 text-sm outline-none focus:border-blue-600"
              />
            </div>

            <div>
              <label className="block text-xs font-semibold text-blue-950">Password</label>
              <input
                type="password"
                value={password}
                onChange={e => setPassword(e.target.value)}
                placeholder="••••••••"
                className="mt-1 w-full rounded-lg border border-slate-300 p-2.5 text-sm outline-none focus:border-blue-600"
              />
            </div>

            {loginError && (
              <p role="alert" className="rounded-lg border border-orange-300 bg-orange-50 p-2.5 text-xs font-medium text-orange-800">
                {loginError}
              </p>
            )}

            <button
              type="submit"
              className="flex w-full items-center justify-center gap-2 rounded-lg bg-blue-800 py-2.5 text-sm font-semibold text-white hover:bg-blue-900"
            >
              <Lock size={16} />
              Sign in as {loginRole === 'admin' ? 'BHERT Nurse Admin' : 'Barangay Official'}
            </button>
          </form>

          <div className="mt-5 rounded-xl border border-orange-200 bg-orange-50/60 p-3 text-xs text-slate-700">
            <p className="font-semibold text-orange-800">Quick Demo Login Fill:</p>
            <div className="mt-2 flex gap-2">
              <button
                type="button"
                onClick={() => fillDemoCredentials('admin')}
                className="rounded-md bg-blue-700 px-2.5 py-1 font-semibold text-white hover:bg-blue-800"
              >
                Demo Admin
              </button>
              <button
                type="button"
                onClick={() => fillDemoCredentials('official')}
                className="rounded-md bg-orange-500 px-2.5 py-1 font-semibold text-white hover:bg-orange-600"
              >
                Demo Official
              </button>
            </div>
          </div>
        </div>
      </div>
    );
  }

  // ==================== AUTHENTICATED MULTI-PAGE WORKSPACE ====================
  function renderSearchAndFilterBar() {
    return (
      <div className="mb-5 flex flex-col gap-3 rounded-xl border border-blue-100 bg-white p-3 shadow-xs sm:flex-row">
        <div className="flex flex-1 items-center gap-2.5 rounded-lg border border-slate-200 px-3">
          <Search size={18} className="text-blue-600" />
          <input
            type="text"
            className="w-full py-2 text-sm outline-none"
            placeholder="Search incident code, type, location, ambulance, personnel..."
            value={search}
            onChange={e => {
              const nextTerm = e.target.value;
              setSearch(nextTerm);
              loadData(nextTerm, statusFilter);
            }}
          />
        </div>
        <select
          aria-label="Filter by status"
          value={statusFilter}
          onChange={e => {
            const nextStatus = e.target.value;
            setStatusFilter(nextStatus);
            loadData(search, nextStatus);
          }}
          className="rounded-lg border border-blue-200 bg-white px-3 py-2 text-sm font-medium text-blue-950 outline-none focus:border-blue-600"
        >
          <option value="All">All Statuses</option>
          {STATUS_OPTIONS.map(st => (
            <option key={st} value={st}>{st}</option>
          ))}
        </select>
      </div>
    );
  }

  function renderIncidentsTable(list, allowEditDelete = isAdmin) {
    return (
      <div className="overflow-x-auto rounded-xl border border-blue-100 bg-white shadow-xs">
        <table className="w-full min-w-[820px] text-left text-sm">
          <thead className="bg-blue-900 text-white">
            <tr>
              <th className="p-3.5">Code &amp; Incident</th>
              <th className="p-3.5">Location</th>
              <th className="p-3.5">Ambulance &amp; Personnel</th>
              <th className="p-3.5">Status</th>
              <th className="p-3.5">Actions</th>
            </tr>
          </thead>
          <tbody>
            {loading ? (
              <tr>
                <td colSpan="5" className="p-6 text-center text-slate-500">Loading records...</td>
              </tr>
            ) : list.length === 0 ? (
              <tr>
                <td colSpan="5" className="p-6 text-center text-slate-500">No incident records found.</td>
              </tr>
            ) : (
              list.map(item => (
                <tr key={item.id} className="border-t border-slate-100 hover:bg-blue-50/40">
                  <td className="p-3.5">
                    <p className="text-xs font-bold text-orange-600">{item.incident_code}</p>
                    <p className="font-semibold text-blue-950">{item.incident_type}</p>
                    <p className="text-xs text-slate-500">Reported by: {item.reported_by}</p>
                  </td>
                  <td className="p-3.5 text-slate-700">{item.location}</td>
                  <td className="p-3.5">
                    <p className="font-medium text-blue-900">{item.ambulance_unit || 'No Ambulance'}</p>
                    <p className="text-xs text-slate-500">{item.deployed_personnel || 'Unassigned'}</p>
                  </td>
                  <td className="p-3.5">
                    <span
                      className={`inline-block rounded-full border px-2.5 py-0.5 text-xs font-semibold ${
                        statusBadgeStyles[item.status] || 'bg-slate-100 text-slate-700'
                      }`}
                    >
                      {item.status}
                    </span>
                  </td>
                  <td className="p-3.5">
                    <div className="flex items-center gap-2">
                      <button
                        type="button"
                        onClick={() => setSelectedIncident(item)}
                        className="rounded-md border border-blue-200 bg-blue-50 px-2.5 py-1.5 text-xs font-semibold text-blue-800 hover:bg-blue-100"
                      >
                        View
                      </button>
                      {allowEditDelete && (
                        <>
                          <button
                            type="button"
                            onClick={() => openEditModal(item)}
                            aria-label={`Edit ${item.incident_code}`}
                            className="rounded-md bg-blue-700 p-1.5 text-white hover:bg-blue-800"
                          >
                            <Pencil size={15} />
                          </button>
                          <button
                            type="button"
                            onClick={() => deleteIncident(item)}
                            aria-label={`Delete ${item.incident_code}`}
                            className="rounded-md bg-orange-500 p-1.5 text-white hover:bg-orange-600"
                          >
                            <Trash2 size={15} />
                          </button>
                        </>
                      )}
                    </div>
                  </td>
                </tr>
              ))
            )}
          </tbody>
        </table>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-white text-slate-800">
      <header className="bg-blue-900 text-white">
        <div className="mx-auto flex max-w-7xl flex-wrap items-center justify-between gap-4 px-5 py-3.5 md:px-8">
          <div className="flex items-center gap-3">
            <div className="rounded-lg bg-orange-500 p-2 text-white">
              <ShieldAlert size={22} />
            </div>
            <div>
              <h1 className="text-lg font-bold tracking-tight">LEIA — Barangay 183</h1>
              <p className="text-xs text-blue-200">
                Signed in as <span className="font-semibold text-white">{userSession.name}</span> ({isAdmin ? 'Admin' : 'Barangay Official — View, Search & Print/Export'})
              </p>
            </div>
          </div>

          <button
            type="button"
            onClick={handleLogout}
            className="flex items-center gap-1.5 rounded-lg border border-blue-700 bg-blue-950 px-3 py-2 text-xs font-semibold text-blue-100 hover:bg-orange-500 hover:border-orange-500 hover:text-white"
          >
            <LogOut size={15} />
            Logout
          </button>
        </div>

        <nav aria-label="Primary Navigation" className="border-t-2 border-orange-500 bg-white text-blue-950">
          <div className="mx-auto flex max-w-7xl gap-1 overflow-x-auto px-5 py-2 md:px-8">
            {visibleNavItems.map(item => {
              const Icon = item.icon;
              const isActive = activePage === item.id;
              return (
                <button
                  key={item.id}
                  type="button"
                  onClick={() => {
                    setActivePage(item.id);
                    setError('');
                    setMessage('');
                  }}
                  className={`flex shrink-0 items-center gap-2 rounded-lg px-3.5 py-2 text-xs font-semibold transition ${
                    isActive
                      ? 'bg-blue-800 text-white shadow-xs'
                      : 'text-blue-950 hover:bg-blue-50 hover:text-blue-800'
                  }`}
                >
                  <Icon size={15} className={isActive ? 'text-orange-400' : 'text-orange-500'} />
                  {item.label}
                </button>
              );
            })}
          </div>
        </nav>
      </header>

      <main className="mx-auto max-w-7xl px-5 py-7 md:px-8">
        {message && (
          <div role="status" className="mb-4 rounded-lg border border-blue-300 bg-blue-50 p-3 text-sm font-medium text-blue-900">
            {message}
          </div>
        )}
        {error && (
          <div role="alert" className="mb-4 rounded-lg border border-orange-400 bg-orange-50 p-3 text-sm font-medium text-orange-900">
            {error}
          </div>
        )}

        {/* 1. DASHBOARD */}
        {activePage === 'dashboard' && (
          <div>
            <div className="mb-6 flex flex-wrap items-center justify-between gap-4">
              <div>
                <span className="inline-block rounded-full bg-orange-100 px-3 py-1 text-xs font-semibold text-orange-700">
                  Dashboard Overview
                </span>
                <h2 className="mt-1.5 text-2xl font-bold text-blue-950">
                  Barangay 183 Emergency Summary
                </h2>
              </div>
              <div className="flex gap-2.5">
                <button
                  type="button"
                  onClick={handleExportExcel}
                  className="flex items-center gap-2 rounded-lg border-2 border-blue-700 bg-white px-4 py-2 text-xs font-semibold text-blue-800 hover:bg-blue-50"
                >
                  <FileSpreadsheet size={16} className="text-orange-500" />
                  Export Excel
                </button>
                {isAdmin && (
                  <button
                    type="button"
                    onClick={startNewEntry}
                    className="flex items-center gap-2 rounded-lg bg-orange-500 px-4 py-2 text-xs font-semibold text-white hover:bg-orange-600"
                  >
                    <PlusCircle size={16} />
                    New Entry
                  </button>
                )}
              </div>
            </div>

            <div className="mb-6 grid gap-5 lg:grid-cols-3">
              <div className="grid grid-cols-2 gap-4 lg:col-span-2">
                <div className="rounded-xl border border-blue-100 bg-white p-4 shadow-xs">
                  <p className="text-xs font-semibold text-blue-700">TOTAL INCIDENTS</p>
                  <p className="mt-2 text-3xl font-bold text-blue-950">{incidents.length}</p>
                </div>
                <div className="rounded-xl border border-orange-200 bg-white p-4 shadow-xs">
                  <p className="text-xs font-semibold text-orange-700">DISPATCHED AMBULANCES</p>
                  <p className="mt-2 text-3xl font-bold text-orange-600">{counts.Dispatched}</p>
                </div>
                <div className="rounded-xl border border-blue-100 bg-white p-4 shadow-xs">
                  <p className="text-xs font-semibold text-blue-700">PENDING &amp; VERIFIED</p>
                  <p className="mt-2 text-3xl font-bold text-blue-900">{counts.Pending + counts.Verified}</p>
                </div>
                <div className="rounded-xl border border-blue-100 bg-white p-4 shadow-xs">
                  <p className="text-xs font-semibold text-blue-700">RESOLVED CASES</p>
                  <p className="mt-2 text-3xl font-bold text-blue-950">{counts.Resolved}</p>
                </div>
              </div>

              <div className="rounded-xl border border-blue-100 bg-white p-4 shadow-xs">
                <h3 className="text-sm font-bold text-blue-950">Incident Status Chart</h3>
                <div className="mt-4 space-y-3">
                  {STATUS_OPTIONS.map(st => {
                    const val = counts[st] || 0;
                    const pct = Math.round((val / maxCount) * 100);
                    const barColor = st === 'Pending' || st === 'Dispatched' ? 'bg-orange-500' : 'bg-blue-700';
                    return (
                      <div key={st}>
                        <div className="mb-1 flex justify-between text-xs font-medium">
                          <span>{st}</span>
                          <span className="font-bold text-blue-950">{val}</span>
                        </div>
                        <div className="h-2.5 w-full rounded-full bg-blue-50">
                          <div className={`h-full rounded-full ${barColor}`} style={{ width: `${pct}%` }} />
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>
            </div>

            {renderSearchAndFilterBar()}
            {renderIncidentsTable(incidents, false)}
          </div>
        )}

        {/* 2. ALL INCIDENTS */}
        {activePage === 'all-incidents' && isAdmin && (
          <div>
            <div className="mb-5 flex flex-wrap items-center justify-between gap-3">
              <h2 className="text-2xl font-bold text-blue-950">All Incident &amp; Dispatch Logs</h2>
              <button
                type="button"
                onClick={startNewEntry}
                className="flex items-center gap-2 rounded-lg bg-orange-500 px-4 py-2 text-xs font-semibold text-white hover:bg-orange-600"
              >
                <PlusCircle size={16} /> Add Incident
              </button>
            </div>
            {renderSearchAndFilterBar()}
            {renderIncidentsTable(incidents, true)}
          </div>
        )}

        {/* 3. URGENT ALERTS */}
        {activePage === 'urgent-alerts' && isAdmin && (
          <div>
            <h2 className="mb-2 text-2xl font-bold text-blue-950">Urgent &amp; Active Alerts</h2>
            <p className="mb-5 text-sm text-slate-600">
              Incidents currently <span className="font-semibold text-orange-600">Pending</span> verification or <span className="font-semibold text-orange-600">Dispatched</span>.
            </p>
            {renderIncidentsTable(urgentIncidents, true)}
          </div>
        )}

        {/* 4. NEW ENTRY FORM */}
        {activePage === 'new-entry' && isAdmin && (
          <form onSubmit={createIncident} className="rounded-xl border border-blue-200 bg-white p-6 shadow-xs">
            <h2 className="mb-4 text-xl font-bold text-blue-950">New Incident &amp; Dispatch Entry</h2>

            <div className="grid gap-4 sm:grid-cols-2 lg:grid-cols-3">
              <label className="text-xs font-semibold text-slate-700">
                Incident Code *
                <input
                  required
                  placeholder="INC-183-005"
                  className="mt-1 w-full rounded-lg border border-slate-300 p-2.5 text-sm font-normal"
                  value={newForm.incident_code}
                  onChange={e => setNewForm({ ...newForm, incident_code: e.target.value })}
                />
              </label>

              <label className="text-xs font-semibold text-slate-700">
                Incident Type *
                <input
                  required
                  placeholder="Medical Emergency / Rescue"
                  className="mt-1 w-full rounded-lg border border-slate-300 p-2.5 text-sm font-normal"
                  value={newForm.incident_type}
                  onChange={e => setNewForm({ ...newForm, incident_type: e.target.value })}
                />
              </label>

              <label className="text-xs font-semibold text-slate-700">
                Location (Barangay 183) *
                <input
                  required
                  placeholder="Purok / Street / Landmark"
                  className="mt-1 w-full rounded-lg border border-slate-300 p-2.5 text-sm font-normal"
                  value={newForm.location}
                  onChange={e => setNewForm({ ...newForm, location: e.target.value })}
                />
              </label>

              <label className="text-xs font-semibold text-slate-700">
                Status
                <select
                  className="mt-1 w-full rounded-lg border border-slate-300 bg-white p-2.5 text-sm font-normal"
                  value={newForm.status}
                  onChange={e => setNewForm({ ...newForm, status: e.target.value })}
                >
                  {STATUS_OPTIONS.map(st => (
                    <option key={st} value={st}>{st}</option>
                  ))}
                </select>
              </label>

              <label className="text-xs font-semibold text-slate-700">
                Ambulance Unit
                <input
                  placeholder="Ambulance Unit 1"
                  className="mt-1 w-full rounded-lg border border-slate-300 p-2.5 text-sm font-normal"
                  value={newForm.ambulance_unit}
                  onChange={e => setNewForm({ ...newForm, ambulance_unit: e.target.value })}
                />
              </label>

              <label className="text-xs font-semibold text-slate-700">
                Reported By *
                <input
                  required
                  placeholder="Caller / BHERT / Official"
                  className="mt-1 w-full rounded-lg border border-slate-300 p-2.5 text-sm font-normal"
                  value={newForm.reported_by}
                  onChange={e => setNewForm({ ...newForm, reported_by: e.target.value })}
                />
              </label>

              <label className="text-xs font-semibold text-slate-700">
                Ambulance Trip / Utilization Notes
                <input
                  placeholder="Dispatch & return details"
                  className="mt-1 w-full rounded-lg border border-slate-300 p-2.5 text-sm font-normal"
                  value={newForm.trip_notes}
                  onChange={e => setNewForm({ ...newForm, trip_notes: e.target.value })}
                />
              </label>

              <label className="text-xs font-semibold text-slate-700 sm:col-span-2">
                Deployed Personnel
                <input
                  placeholder="Nurse Carla, BHERT Ana, Driver Marco"
                  className="mt-1 w-full rounded-lg border border-slate-300 p-2.5 text-sm font-normal"
                  value={newForm.deployed_personnel}
                  onChange={e => setNewForm({ ...newForm, deployed_personnel: e.target.value })}
                />
              </label>

              <label className="text-xs font-semibold text-slate-700 sm:col-span-2 lg:col-span-3">
                Post-Incident Action Taken
                <textarea
                  rows={3}
                  placeholder="Actions taken, patient handoff, or resolution notes..."
                  className="mt-1 w-full rounded-lg border border-slate-300 p-2.5 text-sm font-normal"
                  value={newForm.post_incident_action}
                  onChange={e => setNewForm({ ...newForm, post_incident_action: e.target.value })}
                />
              </label>
            </div>

            <div className="mt-5 flex gap-3">
              <button
                type="submit"
                className="rounded-lg bg-blue-700 px-5 py-2.5 text-sm font-semibold text-white hover:bg-blue-800"
              >
                Save Incident Log
              </button>
              <button
                type="button"
                onClick={() => {
                  setNewForm(emptyForm);
                  setActivePage('all-incidents');
                }}
                className="rounded-lg border border-slate-300 px-5 py-2.5 text-sm font-semibold text-slate-700 hover:bg-slate-50"
              >
                Cancel
              </button>
            </div>
          </form>
        )}

        {/* 5. RESPONDER & AMBULANCE LOAD */}
        {activePage === 'responder-load' && isAdmin && (
          <div>
            <h2 className="mb-4 text-2xl font-bold text-blue-950">Responder &amp; Personnel Workload</h2>
            <div className="grid gap-4 sm:grid-cols-2 lg:grid-cols-3">
              {responderWorkload.map(row => (
                <div key={row.person} className="rounded-xl border border-blue-100 bg-white p-4 shadow-xs">
                  <p className="font-bold text-blue-950">{row.person}</p>
                  <p className="mt-2 text-xs text-slate-600">
                    Total Assignments: <span className="font-bold text-blue-800">{row.total}</span>
                  </p>
                  <p className="text-xs text-slate-600">
                    Active / Unresolved: <span className="font-bold text-orange-600">{row.active}</span>
                  </p>
                </div>
              ))}
            </div>
          </div>
        )}

        {/* 6. BHERT & AMBULANCE ROSTER */}
        {activePage === 'roster' && isAdmin && (
          <div>
            <h2 className="mb-4 text-2xl font-bold text-blue-950">BHERT &amp; Ambulance Roster</h2>
            <div className="grid gap-4 md:grid-cols-2">
              <div className="rounded-xl border border-blue-100 bg-white p-5 shadow-xs">
                <h3 className="font-bold text-blue-900">BHERT Response Teams</h3>
                <ul className="mt-3 space-y-2 text-sm text-slate-700">
                  <li><span className="font-semibold">Team Alpha:</span> Nurse Carla, BHERT Ana, Driver Marco</li>
                  <li><span className="font-semibold">Team Bravo:</span> Nurse Leo, BHERT Mia, Driver Ben</li>
                </ul>
              </div>
              <div className="rounded-xl border border-orange-200 bg-white p-5 shadow-xs">
                <h3 className="font-bold text-orange-700">Ambulance Units</h3>
                <ul className="mt-3 space-y-2 text-sm text-slate-700">
                  <li><span className="font-semibold">Ambulance Unit 1:</span> Primary medical response &amp; hospital transfer</li>
                  <li><span className="font-semibold">Ambulance Unit 2:</span> Secondary / standby emergency unit</li>
                </ul>
              </div>
            </div>
          </div>
        )}

        {/* 7. NOTIFICATIONS */}
        {activePage === 'notifications' && isAdmin && (
          <div>
            <h2 className="mb-4 text-2xl font-bold text-blue-950">Dispatch &amp; Verification Notifications</h2>
            <div className="space-y-3">
              {urgentIncidents.length === 0 ? (
                <div className="rounded-xl border border-blue-100 bg-white p-5 text-sm text-slate-500">
                  No urgent pending or dispatched notifications right now.
                </div>
              ) : (
                urgentIncidents.map(item => (
                  <div
                    key={item.id}
                    className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-orange-200 bg-orange-50/50 p-4"
                  >
                    <div>
                      <span className="text-xs font-bold text-orange-700">{item.status.toUpperCase()} • {item.incident_code}</span>
                      <p className="font-semibold text-blue-950">{item.incident_type} — {item.location}</p>
                      <p className="text-xs text-slate-600">Ambulance: {item.ambulance_unit || 'Unassigned'}</p>
                    </div>
                    <button
                      type="button"
                      onClick={() => openEditModal(item)}
                      className="rounded-lg bg-blue-700 px-3 py-1.5 text-xs font-semibold text-white hover:bg-blue-800"
                    >
                      Update Status
                    </button>
                  </div>
                ))
              )}
            </div>
          </div>
        )}

        {/* 8. REPORTS & EXPORT */}
        {activePage === 'reports-export' && (
          <div>
            <div className="mb-5 flex flex-wrap items-center justify-between gap-3">
              <div>
                <h2 className="text-2xl font-bold text-blue-950">Reports &amp; Excel Export</h2>
                <p className="text-sm text-slate-600">
                  Search incident &amp; ambulance logs, print the formatted spreadsheet layout, or export to Excel (.xlsx).
                </p>
              </div>
              <div className="flex gap-2.5">
                <button
                  type="button"
                  onClick={handlePrintSheet}
                  className="flex items-center gap-2 rounded-lg border border-blue-700 bg-white px-4 py-2 text-xs font-semibold text-blue-800 hover:bg-blue-50"
                >
                  <Printer size={16} className="text-orange-500" />
                  Print Sheet View
                </button>
                <button
                  type="button"
                  onClick={handleExportExcel}
                  className="flex items-center gap-2 rounded-lg bg-orange-500 px-4 py-2 text-xs font-semibold text-white hover:bg-orange-600"
                >
                  <FileSpreadsheet size={16} />
                  Export to Excel (.xlsx)
                </button>
              </div>
            </div>

            {renderSearchAndFilterBar()}
            {renderIncidentsTable(incidents, false)}
          </div>
        )}

        {/* 9. ACTIVITY LOG */}
        {activePage === 'activity-log' && isAdmin && (
          <div>
            <h2 className="mb-4 text-2xl font-bold text-blue-950">System &amp; Dispatch Activity Log</h2>
            <div className="overflow-x-auto rounded-xl border border-blue-100 bg-white shadow-xs">
              <table className="w-full min-w-[680px] text-left text-sm">
                <thead className="bg-blue-900 text-white">
                  <tr>
                    <th className="p-3.5">Code</th>
                    <th className="p-3.5">Activity</th>
                    <th className="p-3.5">Personnel / Reporter</th>
                    <th className="p-3.5">Location</th>
                  </tr>
                </thead>
                <tbody>
                  {activities.length === 0 ? (
                    <tr>
                      <td colSpan="4" className="p-6 text-center text-slate-500">No activity recorded yet.</td>
                    </tr>
                  ) : (
                    activities.map(act => (
                      <tr key={act.id} className="border-t border-slate-100">
                        <td className="p-3.5 font-bold text-orange-600">{act.incident_code}</td>
                        <td className="p-3.5 font-medium text-blue-950">{act.action}</td>
                        <td className="p-3.5 text-slate-700">{act.actor}</td>
                        <td className="p-3.5 text-slate-600">{act.location}</td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </div>
        )}
      </main>

      {/* ==================== VIEW POP-UP MODAL ==================== */}
      {selectedIncident && (
        <div
          role="dialog"
          aria-modal="true"
          onClick={() => setSelectedIncident(null)}
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/50 p-4 backdrop-blur-[1px]"
        >
          <div
            onClick={e => e.stopPropagation()}
            className="max-h-[90vh] w-full max-w-2xl overflow-y-auto rounded-2xl border-2 border-blue-200 bg-white p-6 shadow-xl"
          >
            <div className="flex items-start justify-between gap-4 border-b border-blue-100 pb-4">
              <div>
                <div className="flex items-center gap-2.5">
                  <span className="text-xs font-bold text-orange-600">{selectedIncident.incident_code}</span>
                  <span
                    className={`inline-block rounded-full border px-2.5 py-0.5 text-xs font-semibold ${
                      statusBadgeStyles[selectedIncident.status] || 'bg-slate-100 text-slate-700'
                    }`}
                  >
                    {selectedIncident.status}
                  </span>
                </div>
                <h3 className="mt-1 text-xl font-bold text-blue-950">{selectedIncident.incident_type}</h3>
              </div>

              <button
                type="button"
                onClick={() => setSelectedIncident(null)}
                aria-label="Close details modal"
                className="rounded-lg border border-slate-200 p-1.5 text-slate-500 hover:bg-slate-100 hover:text-slate-800"
              >
                <X size={18} />
              </button>
            </div>

            <div className="mt-4 grid gap-3.5 text-sm sm:grid-cols-2">
              <div className="rounded-lg bg-blue-50/60 p-3">
                <p className="text-xs font-semibold text-blue-700">Location (Barangay 183)</p>
                <p className="mt-0.5 font-medium text-blue-950">{selectedIncident.location}</p>
              </div>
              <div className="rounded-lg bg-blue-50/60 p-3">
                <p className="text-xs font-semibold text-blue-700">Reported By</p>
                <p className="mt-0.5 font-medium text-blue-950">{selectedIncident.reported_by}</p>
              </div>
              <div className="rounded-lg bg-blue-50/60 p-3">
                <p className="text-xs font-semibold text-blue-700">Ambulance Unit</p>
                <p className="mt-0.5 font-medium text-blue-950">{selectedIncident.ambulance_unit || 'N/A'}</p>
              </div>
              <div className="rounded-lg bg-blue-50/60 p-3">
                <p className="text-xs font-semibold text-blue-700">Trip / Dispatch Notes</p>
                <p className="mt-0.5 font-medium text-blue-950">{selectedIncident.trip_notes || 'N/A'}</p>
              </div>
              <div className="rounded-lg bg-blue-50/60 p-3 sm:col-span-2">
                <p className="text-xs font-semibold text-blue-700">Deployed Personnel</p>
                <p className="mt-0.5 font-medium text-blue-950">{selectedIncident.deployed_personnel || 'N/A'}</p>
              </div>
              <div className="rounded-lg border border-orange-200 bg-orange-50/50 p-3 sm:col-span-2">
                <p className="text-xs font-semibold text-orange-700">Post-Incident Action</p>
                <p className="mt-0.5 font-medium text-slate-800">
                  {selectedIncident.post_incident_action || 'No action recorded yet.'}
                </p>
              </div>
            </div>

            <div className="mt-6 flex justify-end gap-2.5">
              {isAdmin && (
                <button
                  type="button"
                  onClick={() => {
                    const target = selectedIncident;
                    setSelectedIncident(null);
                    openEditModal(target);
                  }}
                  className="rounded-lg bg-blue-700 px-4 py-2 text-xs font-semibold text-white hover:bg-blue-800"
                >
                  Edit Record
                </button>
              )}
              <button
                type="button"
                onClick={() => setSelectedIncident(null)}
                className="rounded-lg bg-orange-500 px-4 py-2 text-xs font-semibold text-white hover:bg-orange-600"
              >
                Close Details
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ==================== EDIT POP-UP MODAL ==================== */}
      {isAdmin && editModalOpen && (
        <div
          role="dialog"
          aria-modal="true"
          onClick={closeEditModal}
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/50 p-4 backdrop-blur-[1px]"
        >
          <form
            onSubmit={updateIncident}
            onClick={e => e.stopPropagation()}
            className="max-h-[90vh] w-full max-w-2xl overflow-y-auto rounded-2xl border-2 border-blue-200 bg-white p-6 shadow-xl"
          >
            <div className="mb-4 flex items-center justify-between border-b border-blue-100 pb-3">
              <div>
                <span className="rounded bg-orange-100 px-2 py-0.5 text-xs font-semibold text-orange-700">
                  Nurse Admin Edit
                </span>
                <h3 className="mt-1 text-lg font-bold text-blue-950">
                  Edit Incident &amp; Dispatch Log
                </h3>
              </div>
              <button
                type="button"
                onClick={closeEditModal}
                aria-label="Close edit modal"
                className="rounded-lg border border-slate-200 p-1.5 text-slate-500 hover:bg-slate-100 hover:text-slate-800"
              >
                <X size={18} />
              </button>
            </div>

            <div className="grid gap-4 sm:grid-cols-2">
              <label className="text-xs font-semibold text-slate-700">
                Incident Code *
                <input
                  required
                  className="mt-1 w-full rounded-lg border border-slate-300 p-2.5 text-sm font-normal"
                  value={editForm.incident_code}
                  onChange={e => setEditForm({ ...editForm, incident_code: e.target.value })}
                />
              </label>

              <label className="text-xs font-semibold text-slate-700">
                Incident Type *
                <input
                  required
                  className="mt-1 w-full rounded-lg border border-slate-300 p-2.5 text-sm font-normal"
                  value={editForm.incident_type}
                  onChange={e => setEditForm({ ...editForm, incident_type: e.target.value })}
                />
              </label>

              <label className="text-xs font-semibold text-slate-700">
                Location (Barangay 183) *
                <input
                  required
                  className="mt-1 w-full rounded-lg border border-slate-300 p-2.5 text-sm font-normal"
                  value={editForm.location}
                  onChange={e => setEditForm({ ...editForm, location: e.target.value })}
                />
              </label>

              <label className="text-xs font-semibold text-slate-700">
                Status
                <select
                  className="mt-1 w-full rounded-lg border border-slate-300 bg-white p-2.5 text-sm font-normal"
                  value={editForm.status}
                  onChange={e => setEditForm({ ...editForm, status: e.target.value })}
                >
                  {STATUS_OPTIONS.map(st => (
                    <option key={st} value={st}>{st}</option>
                  ))}
                </select>
              </label>

              <label className="text-xs font-semibold text-slate-700">
                Ambulance Unit
                <input
                  className="mt-1 w-full rounded-lg border border-slate-300 p-2.5 text-sm font-normal"
                  value={editForm.ambulance_unit}
                  onChange={e => setEditForm({ ...editForm, ambulance_unit: e.target.value })}
                />
              </label>

              <label className="text-xs font-semibold text-slate-700">
                Reported By *
                <input
                  required
                  className="mt-1 w-full rounded-lg border border-slate-300 p-2.5 text-sm font-normal"
                  value={editForm.reported_by}
                  onChange={e => setEditForm({ ...editForm, reported_by: e.target.value })}
                />
              </label>

              <label className="text-xs font-semibold text-slate-700">
                Ambulance Trip / Utilization Notes
                <input
                  className="mt-1 w-full rounded-lg border border-slate-300 p-2.5 text-sm font-normal"
                  value={editForm.trip_notes}
                  onChange={e => setEditForm({ ...editForm, trip_notes: e.target.value })}
                />
              </label>

              <label className="text-xs font-semibold text-slate-700">
                Deployed Personnel
                <input
                  className="mt-1 w-full rounded-lg border border-slate-300 p-2.5 text-sm font-normal"
                  value={editForm.deployed_personnel}
                  onChange={e => setEditForm({ ...editForm, deployed_personnel: e.target.value })}
                />
              </label>

              <label className="text-xs font-semibold text-slate-700 sm:col-span-2">
                Post-Incident Action Taken
                <textarea
                  rows={3}
                  className="mt-1 w-full rounded-lg border border-slate-300 p-2.5 text-sm font-normal"
                  value={editForm.post_incident_action}
                  onChange={e => setEditForm({ ...editForm, post_incident_action: e.target.value })}
                />
              </label>
            </div>

            <div className="mt-5 flex justify-end gap-3">
              <button
                type="button"
                onClick={closeEditModal}
                className="rounded-lg border border-slate-300 bg-white px-4 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
              >
                Cancel
              </button>
              <button
                type="submit"
                className="rounded-lg bg-orange-500 px-5 py-2 text-xs font-semibold text-white hover:bg-orange-600"
              >
                Save Changes
              </button>
            </div>
          </form>
        </div>
      )}
    </div>
  );
}