import { useEffect, useMemo, useState, type FormEvent } from 'react';
import {
  BookOpen,
  CalendarCheck2,
  Download,
  Edit3,
  Eye,
  FolderPlus,
  History,
  Plus,
  Printer,
  Search,
  Trash2,
  Wallet,
} from 'lucide-react';
import { ConfirmDialog } from './ui/ConfirmDialog';
import { Dialog } from './ui/Dialog';
import { FullPageForm } from './ui/FullPageForm';
import { Pagination, usePagination } from './ui/Pagination';
import { SearchableSelect } from './ui/SearchableSelect';
import { StatusText } from './ui/StatusText';
import { TimePicker12Hour } from './ui/TimePicker12Hour';
import { BulkActionBar, BulkCheckbox } from './ui/BulkActionBar';
import { BulkEditModal, type BulkEditFieldConfig } from './ui/BulkEditModal';
import { BulkDeleteDialog } from './ui/BulkDeleteDialog';
import { useBulkSelection } from '../hooks/useBulkSelection';
import { exportRowsToExcel, summarizeBulkResult, type BulkActionResult } from '../lib/bulkExport';
import { apiFetch } from '../lib/api';
import {
  calculateAttendanceSalary,
  extractAttendanceSettings,
  formatAttendanceStatusLabel,
  formatMinutesDuration,
  formatTime12Hour,
  formatWorkDuration,
  monthKeyToLabel,
  monthLabelToKey,
  resolveEmployeeDutySchedule,
  toMonthKey,
} from '../lib/attendanceMath';
import { calculateSalaryTotals, formatCurrency, formatDisplayDate } from '../lib/erpMath';
import {
  calculatePurchaseItemTotal,
  calculatePurchaseTotals,
  normalizePurchaseItems,
} from '../lib/purchaseMath';
import {
  exportBusinessSummaryPDF,
  exportEmployeeAttendancePDF,
  exportEmployeeProfilePDF,
  exportExpensesPDF,
  exportPurchasesReportPDF,
  exportSalariesReportPDF,
  exportSalaryHistoryPDF,
  exportSalarySlipPDF,
  exportSupplierLedgerPDF,
  exportSuppliersReportPDF,
} from '../lib/exports';
import {
  EMPTY_FILTER_MESSAGE,
  PAYMENT_STATUS_FILTER_OPTIONS,
  SUPPLIER_LEDGER_TYPES,
  filterAndSummarizeLedger,
} from '../lib/reportFilters';
import { printDocument } from '../lib/print';
import type {
  AttendanceMonthSummary,
  AttendanceRecord,
  AttendanceSalaryPreview,
  CompanySettings,
  DashboardData,
  Employee,
  Expense,
  ExpenseCategory,
  MasterDataRecord,
  PaymentMethodConfig,
  Purchase,
  SalaryPayment,
  Supplier,
  SupplierLedgerEntry,
  SupplierPayment,
} from '../types/erp';

interface CommonProps {
  settings: Partial<CompanySettings>;
  onDataChanged: () => void;
  onToast: (msg: string, tone?: 'success' | 'error') => void;
  openAddTrigger?: number;
}

/* ==================== EXPENSES VIEW ==================== */
export function ExpensesView({ settings, onDataChanged, onToast, openAddTrigger = 0 }: CommonProps) {
  const currency = settings.currency || 'PKR';
  const dateFormat = settings.date_format || 'DD MMM YYYY';

  const [expenses, setExpenses] = useState<Expense[]>([]);
  const expensesPager = usePagination(expenses, 25);
  const allExpenseIds = useMemo(() => expenses.map((ex) => ex.id), [expenses]);
  const pageExpenseIds = useMemo(() => expensesPager.pageItems.map((ex) => ex.id), [expensesPager.pageItems]);
  const expSelection = useBulkSelection(allExpenseIds);
  const [bulkExpEditOpen, setBulkExpEditOpen] = useState(false);
  const [bulkExpDeleteOpen, setBulkExpDeleteOpen] = useState(false);
  const [bulkExpDeleting, setBulkExpDeleting] = useState(false);
  const [monthlySummary, setMonthlySummary] = useState<Array<{ month: string; count: number; total: number }>>([]);
  const [categories, setCategories] = useState<ExpenseCategory[]>([]);
  const [methods, setMethods] = useState<PaymentMethodConfig[]>([]);

  const expenseBulkFields = useMemo<BulkEditFieldConfig[]>(
    () => [
      {
        key: 'category',
        label: 'Category',
        type: 'select',
        options: (categories.length > 0 ? categories.map((c) => c.name) : ['Utilities', 'Rent', 'Paper & Ink', 'Maintenance', 'Transport', 'Other']).map(
          (name) => ({ value: name, label: name })
        ),
      },
      {
        key: 'payment_method',
        label: 'Payment Method',
        type: 'select',
        options: (methods.length > 0 ? methods.map((m) => m.name) : ['Cash', 'Bank Transfer', 'Cheque', 'Online']).map(
          (name) => ({ value: name, label: name })
        ),
      },
      {
        key: 'vendor',
        label: 'Vendor / Payee',
        type: 'text',
        placeholder: 'Enter vendor name',
        allowEmpty: true,
      },
      {
        key: 'expense_date',
        label: 'Expense Date',
        type: 'date',
      },
      {
        key: 'notes',
        label: 'Notes',
        type: 'textarea',
        placeholder: 'Enter note to append or replace',
        supportsAppendMode: true,
      },
    ],
    [categories, methods]
  );

  async function handleBulkEditExpenses(updates: Record<string, string | number | null>) {
    const res = await apiFetch<BulkActionResult>('/api/bulk/expenses/edit', {
      method: 'POST',
      body: JSON.stringify({ ids: expSelection.selectedIdList, updates }),
    });
    const summary = summarizeBulkResult('updated', res, 'expense voucher(s)');
    onToast(summary.message, 'success');
    expSelection.clear();
    await loadExpenses();
    onDataChanged();
  }

  async function handleBulkDeleteExpenses() {
    setBulkExpDeleting(true);
    try {
      const res = await apiFetch<BulkActionResult>('/api/bulk/expenses/delete', {
        method: 'POST',
        body: JSON.stringify({ ids: expSelection.selectedIdList }),
      });
      const summary = summarizeBulkResult('deleted', res, 'expense voucher(s)');
      onToast(summary.message, (res.deleted ?? 0) > 0 ? 'success' : 'error');
      setBulkExpDeleteOpen(false);
      expSelection.clear();
      await loadExpenses();
      onDataChanged();
    } catch (err) {
      onToast(err instanceof Error ? err.message : 'Bulk delete failed.', 'error');
    } finally {
      setBulkExpDeleting(false);
    }
  }

  function handleExportSelectedExpenses() {
    const rows = expenses
      .filter((ex) => expSelection.isSelected(ex.id))
      .map((ex) => ({
        'Voucher #': ex.expense_number,
        Category: ex.category,
        Title: ex.title,
        Vendor: ex.vendor || '',
        Method: ex.payment_method,
        Date: ex.expense_date,
        Amount: ex.amount,
        Notes: ex.notes || '',
      }));
    if (rows.length === 0) return;
    exportRowsToExcel(rows, 'Selected Expenses', 'USPrintings_Selected_Expenses');
    onToast(`Exported ${rows.length} selected expense(s) to Excel.`, 'success');
  }

  const [search, setSearch] = useState('');
  const [catFilter, setCatFilter] = useState('all');
  const [methodFilter, setMethodFilter] = useState('all');
  const [fromDate, setFromDate] = useState('');
  const [toDate, setToDate] = useState('');

  const [open, setOpen] = useState(false);
  const [editing, setEditing] = useState<Expense | null>(null);
  const [form, setForm] = useState({
    category: 'Raw Materials', title: '', vendor: '', amount: '',
    payment_method: 'Cash', expense_date: new Date().toISOString().slice(0, 10), notes: '',
  });

  const [catModalOpen, setCatModalOpen] = useState(false);
  const [newCat, setNewCat] = useState({ name: '', description: '' });
  const [saving, setSaving] = useState(false);
  const [deleteTarget, setDeleteTarget] = useState<Expense | null>(null);
  const [deleting, setDeleting] = useState(false);

  async function loadLookups() {
    const [cRes, mRes] = await Promise.all([
      apiFetch<{ categories: ExpenseCategory[] }>('/api/expense-categories'),
      apiFetch<{ methods: PaymentMethodConfig[] }>('/api/payment-methods'),
    ]);
    setCategories(cRes.categories);
    setMethods(mRes.methods.filter((m) => m.is_active !== 0));
  }

  async function loadExpenses() {
    const params = new URLSearchParams();
    if (search.trim()) params.set('search', search.trim());
    if (catFilter !== 'all') params.set('category', catFilter);
    if (methodFilter !== 'all') params.set('method', methodFilter);
    if (fromDate) params.set('from', fromDate);
    if (toDate) params.set('to', toDate);
    const res = await apiFetch<{
      expenses: Expense[];
      monthly_summary: Array<{ month: string; count: number; total: number }>;
    }>(`/api/expenses?${params.toString()}`);
    setExpenses(res.expenses);
    setMonthlySummary(res.monthly_summary || []);
  }

  useEffect(() => { void loadLookups(); }, []);
  useEffect(() => {
    const t = setTimeout(() => void loadExpenses(), 160);
    return () => clearTimeout(t);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [search, catFilter, methodFilter, fromDate, toDate]);

  useEffect(() => {
    if (openAddTrigger > 0) openAdd();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [openAddTrigger]);

  function openAdd() {
    setEditing(null);
    setForm({
      category: categories[0]?.name || 'Raw Materials',
      title: '', vendor: '', amount: '',
      payment_method: methods[0]?.name || 'Cash',
      expense_date: new Date().toISOString().slice(0, 10),
      notes: '',
    });
    setOpen(true);
  }

  function openEdit(ex: Expense) {
    setEditing(ex);
    setForm({
      category: ex.category,
      title: ex.title,
      vendor: ex.vendor || '',
      amount: String(ex.amount),
      payment_method: ex.payment_method || 'Cash',
      expense_date: ex.expense_date,
      notes: ex.notes || '',
    });
    setOpen(true);
  }

  async function handleSave(e: FormEvent) {
    e.preventDefault();
    if (saving) return;
    setSaving(true);
    try {
      const payload = { ...form, amount: Number(form.amount) };
      if (editing) {
        await apiFetch(`/api/expenses/${editing.id}`, { method: 'PUT', body: JSON.stringify(payload) });
        onToast('Expense updated.', 'success');
      } else {
        await apiFetch('/api/expenses', { method: 'POST', body: JSON.stringify(payload) });
        onToast('Expense recorded.', 'success');
      }
      setOpen(false);
      await loadExpenses();
      onDataChanged();
    } catch (err) {
      onToast(err instanceof Error ? err.message : 'Failed to save expense', 'error');
    } finally {
      setSaving(false);
    }
  }

  async function handleDeleteExpense() {
    if (!deleteTarget || deleting) return;
    setDeleting(true);
    try {
      await apiFetch(`/api/expenses/${deleteTarget.id}`, { method: 'DELETE' });
      onToast(`Expense ${deleteTarget.expense_number} deleted.`, 'success');
      setDeleteTarget(null);
      await loadExpenses();
      onDataChanged();
    } catch (err) {
      onToast(err instanceof Error ? err.message : 'Failed to delete expense', 'error');
    } finally {
      setDeleting(false);
    }
  }

  async function handleAddCategory(e: FormEvent) {
    e.preventDefault();
    try {
      await apiFetch('/api/expense-categories', { method: 'POST', body: JSON.stringify(newCat) });
      setNewCat({ name: '', description: '' });
      setCatModalOpen(false);
      await loadLookups();
      onToast('Expense category added.', 'success');
    } catch (err) {
      onToast(err instanceof Error ? err.message : 'Failed to add category', 'error');
    }
  }

  const totalFiltered = expenses.reduce((s, e) => s + Number(e.amount || 0), 0);
  const catNames = categories.length > 0 ? categories.map((c) => c.name) : ['Raw Materials', 'Utilities', 'Maintenance', 'Salaries', 'Rent', 'Delivery', 'Office Supplies'];
  const editCatOptions = form.category && !catNames.includes(form.category) ? [form.category, ...catNames] : catNames;
  const methodNames = methods.length > 0 ? methods.map((m) => m.name) : ['Cash', 'Bank Transfer', 'JazzCash', 'Easypaisa', 'Cheque', 'Online'];
  const editMethodOptions = form.payment_method && !methodNames.includes(form.payment_method) ? [form.payment_method, ...methodNames] : methodNames;

  return (
    <div className="space-y-5 max-w-[1440px] mx-auto">
      <div className={open || catModalOpen ? 'hidden' : 'space-y-5'}>
      <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-4">
        <div>
          <h2 className="text-[22px] font-bold text-[#1E293B] tracking-tight">Expenses</h2>
          <p className="text-[13.5px] text-slate-500 mt-0.5">
            {expenses.length} vouchers · Filtered Total: <span className="font-mono font-semibold text-rose-700">{formatCurrency(totalFiltered, currency)}</span>
          </p>
        </div>
        <div className="flex flex-wrap gap-2">
          <button type="button" onClick={() => setCatModalOpen(true)} className="inline-flex items-center gap-1.5 px-3 py-2 border border-slate-300 bg-white hover:bg-slate-50 text-slate-800 text-[13px] font-medium rounded-lg cursor-pointer">
            <FolderPlus className="w-4 h-4" /> Categories
          </button>
          <button
            type="button"
            onClick={() => {
              if (expenses.length === 0) {
                onToast(EMPTY_FILTER_MESSAGE, 'error');
                return;
              }
              printDocument({
                kind: 'expenses',
                expenses,
                settings,
                categoryFilter: catFilter,
                methodFilter,
                fromDate,
                toDate,
              });
            }}
            className="inline-flex items-center gap-1.5 px-3 py-2 border border-slate-300 bg-white hover:bg-slate-50 text-slate-800 text-[13px] font-medium rounded-lg cursor-pointer"
          >
            <Printer className="w-4 h-4" /> Print
          </button>
          <button
            type="button"
            onClick={() => {
              if (expenses.length === 0) {
                onToast(EMPTY_FILTER_MESSAGE, 'error');
                return;
              }
              exportExpensesPDF(expenses, settings, 'download', {
                categoryFilter: catFilter,
                methodFilter,
                fromDate,
                toDate,
              });
            }}
            className="inline-flex items-center gap-1.5 px-3 py-2 border border-slate-300 bg-white hover:bg-slate-50 text-slate-800 text-[13px] font-medium rounded-lg cursor-pointer"
          >
            <Download className="w-4 h-4" /> PDF Report
          </button>
          <button type="button" onClick={openAdd} className="inline-flex items-center gap-1.5 px-4 py-2 bg-[#1D4ED8] hover:bg-[#1E40AF] text-white text-[13px] font-semibold rounded-lg cursor-pointer">
            <Plus className="w-4 h-4" /> Add Expense
          </button>
        </div>
      </div>

      {/* Filters */}
      <div className="bg-white border border-slate-200 rounded-xl p-3.5 flex flex-col xl:flex-row gap-3">
        <div className="relative flex-1">
          <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
          <input
            type="search"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Search voucher #, description, vendor, or category..."
            className="w-full pl-9 pr-3 py-2 text-[13.5px] bg-slate-50 border border-slate-200 rounded-lg focus:outline-none focus:bg-white focus:border-[#1D4ED8]"
          />
        </div>
        <div className="flex flex-wrap items-center gap-2">
          <SearchableSelect
            value={catFilter}
            onChange={setCatFilter}
            ariaLabel="Filter expenses by category"
            placeholder="All Categories"
            searchPlaceholder="Search categories..."
            clearable
            clearValue="all"
            className="w-44 shrink-0"
            options={[
              { value: 'all', label: 'All Categories' },
              ...catNames.map((c) => ({ value: c, label: c })),
            ]}
          />
          <SearchableSelect
            value={methodFilter}
            onChange={setMethodFilter}
            ariaLabel="Filter expenses by payment method"
            placeholder="All Methods"
            searchPlaceholder="Search methods..."
            clearable
            clearValue="all"
            className="w-40 shrink-0"
            options={[
              { value: 'all', label: 'All Methods' },
              ...methodNames.map((m) => ({ value: m, label: m })),
            ]}
          />
          <input type="date" aria-label="From date" value={fromDate} onChange={(e) => setFromDate(e.target.value)} className="px-2.5 py-2 text-[13px] border border-slate-200 rounded-lg" />
          <input type="date" aria-label="To date" value={toDate} onChange={(e) => setToDate(e.target.value)} className="px-2.5 py-2 text-[13px] border border-slate-200 rounded-lg" />
          {(search || catFilter !== 'all' || methodFilter !== 'all' || fromDate || toDate) && (
            <button
              type="button"
              onClick={() => {
                setSearch('');
                setCatFilter('all');
                setMethodFilter('all');
                setFromDate('');
                setToDate('');
              }}
              className="px-2.5 py-2 text-[12.5px] font-medium text-slate-600 hover:text-slate-900 hover:bg-slate-100 rounded-lg cursor-pointer"
            >
              Clear
            </button>
          )}
        </div>
      </div>

      {/* Monthly Summary Strip */}
      {monthlySummary.length > 0 && (
        <div className="grid grid-cols-2 sm:grid-cols-4 lg:grid-cols-6 gap-3">
          {monthlySummary.slice(0, 6).map((m) => (
            <div key={m.month} className="bg-white border border-slate-200 rounded-xl p-3.5">
              <div className="text-[11.5px] text-slate-500 font-mono">{m.month}</div>
              <div className="text-[15px] font-bold font-mono tabular-nums text-slate-900 mt-0.5">{formatCurrency(m.total, currency)}</div>
              <div className="text-[11px] text-slate-400">{m.count} voucher{m.count === 1 ? '' : 's'}</div>
            </div>
          ))}
        </div>
      )}

      <BulkActionBar
        selectedCount={expSelection.selectedCount}
        totalFilteredCount={expenses.length}
        itemLabel="expense voucher(s)"
        onSelectAllFiltered={() => expSelection.selectAll(allExpenseIds)}
        onClear={expSelection.clear}
        onBulkEdit={() => setBulkExpEditOpen(true)}
        onExportSelected={handleExportSelectedExpenses}
        onBulkDelete={() => setBulkExpDeleteOpen(true)}
      />

      <div className="bg-white border border-slate-200 rounded-xl overflow-hidden overflow-x-auto">
        <table className="w-full text-left border-collapse">
          <thead>
            <tr className="bg-slate-50 border-b border-slate-200 text-[12px] font-semibold text-slate-600">
              <th className="py-2.5 pl-4 pr-2 w-10">
                <BulkCheckbox
                  checked={expSelection.pageAllSelected(pageExpenseIds)}
                  indeterminate={expSelection.pageSomeSelected(pageExpenseIds)}
                  onChange={() => expSelection.togglePage(pageExpenseIds)}
                  ariaLabel="Select all expenses on this page"
                />
              </th>
              <th className="py-2.5 px-3">Voucher #</th>
              <th className="py-2.5 px-4">Category</th>
              <th className="py-2.5 px-4">Description</th>
              <th className="py-2.5 px-4">Vendor</th>
              <th className="py-2.5 px-4">Method</th>
              <th className="py-2.5 px-4">Date</th>
              <th className="py-2.5 px-4 text-right">Amount</th>
              <th className="py-2.5 px-5 text-right">Actions</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-100 text-[13px]">
            {expenses.length === 0 ? (
              <tr>
                <td colSpan={9} className="py-10 px-5 text-center text-slate-500">
                  {EMPTY_FILTER_MESSAGE}
                </td>
              </tr>
            ) : expensesPager.pageItems.map((ex) => (
              <tr
                key={ex.id}
                className={`hover:bg-slate-50 ${expSelection.isSelected(ex.id) ? 'bg-blue-50/60 dark:bg-blue-500/10' : ''}`}
              >
                <td className="py-3 pl-4 pr-2 w-10">
                  <BulkCheckbox
                    checked={expSelection.isSelected(ex.id)}
                    onChange={() => expSelection.toggleOne(ex.id)}
                    ariaLabel={`Select expense ${ex.expense_number}`}
                  />
                </td>
                <td className="py-3 px-3 font-mono text-[#1D4ED8] whitespace-nowrap">{ex.expense_number}</td>
                <td className="py-3 px-4 text-slate-600 whitespace-nowrap">{ex.category}</td>
                <td className="py-3 px-4 font-medium text-slate-900">{ex.title}</td>
                <td className="py-3 px-4 text-slate-600">{ex.vendor || '—'}</td>
                <td className="py-3 px-4 text-slate-600">{ex.payment_method}</td>
                <td className="py-3 px-4 font-mono text-[12px] whitespace-nowrap">{formatDisplayDate(ex.expense_date, dateFormat)}</td>
                <td className="py-3 px-4 text-right font-mono tabular-nums font-semibold text-rose-700 whitespace-nowrap">{formatCurrency(ex.amount, currency)}</td>
                <td className="py-3 px-5 text-right whitespace-nowrap">
                  <div className="inline-flex items-center gap-1">
                    <button
                      type="button"
                      onClick={() => openEdit(ex)}
                      title="Edit expense voucher"
                      aria-label={`Edit expense ${ex.expense_number}`}
                      className="p-1.5 rounded-lg text-slate-500 hover:text-[#1D4ED8] hover:bg-blue-50 cursor-pointer"
                    >
                      <Edit3 className="w-4 h-4" />
                    </button>
                    <button
                      type="button"
                      onClick={() => setDeleteTarget(ex)}
                      title="Delete expense voucher"
                      aria-label={`Delete expense ${ex.expense_number}`}
                      className="p-1.5 rounded-lg text-slate-500 hover:text-rose-700 hover:bg-rose-50 cursor-pointer"
                    >
                      <Trash2 className="w-4 h-4" />
                    </button>
                  </div>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
        {expenses.length > 0 && (
          <Pagination
            page={expensesPager.page}
            pageSize={expensesPager.pageSize}
            totalItems={expensesPager.totalItems}
            totalPages={expensesPager.totalPages}
            onPageChange={expensesPager.setPage}
            onPageSizeChange={expensesPager.setPageSize}
            itemLabel="expenses"
          />
        )}
      </div>

      </div>

      <FullPageForm
        open={open}
        onClose={() => setOpen(false)}
        title={editing ? `Edit Expense ${editing.expense_number}` : 'Record Expense Voucher'}
        description="Log operating costs and update expense reports automatically."
        backLabel="Back to Expenses"
        submitLabel={editing ? 'Update Expense' : 'Save Expense'}
        saving={saving}
        onSubmit={handleSave}
        maxWidthClass="max-w-3xl"
      >
        <div className="space-y-4">
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <div>
              <label className="block text-[13px] font-medium text-slate-700 mb-1">Category</label>
              <SearchableSelect
                value={form.category}
                onChange={(val) => setForm({ ...form, category: val })}
                ariaLabel="Expense category"
                placeholder="Select category"
                searchPlaceholder="Search categories..."
                options={editCatOptions.map((c) => ({ value: c, label: c }))}
              />
            </div>
            <div>
              <label className="block text-[13px] font-medium text-slate-700 mb-1">Amount ({currency}) *</label>
              <input required type="number" min={0.01} step="0.01" value={form.amount} onChange={(e) => setForm({ ...form, amount: e.target.value })} className="w-full px-3 py-2 text-[13.5px] font-mono border border-slate-300 rounded-lg" />
            </div>
          </div>
          <div>
            <label className="block text-[13px] font-medium text-slate-700 mb-1">Title / Description *</label>
            <input required type="text" value={form.title} onChange={(e) => setForm({ ...form, title: e.target.value })} className="w-full px-3 py-2 text-[13.5px] border border-slate-300 rounded-lg" />
          </div>
          <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
            <div>
              <label className="block text-[13px] font-medium text-slate-700 mb-1">Vendor</label>
              <input type="text" value={form.vendor} onChange={(e) => setForm({ ...form, vendor: e.target.value })} className="w-full px-3 py-2 text-[13.5px] border border-slate-300 rounded-lg" />
            </div>
            <div>
              <label className="block text-[13px] font-medium text-slate-700 mb-1">Method</label>
              <SearchableSelect
                value={form.payment_method}
                onChange={(val) => setForm({ ...form, payment_method: val })}
                ariaLabel="Expense payment method"
                placeholder="Select method"
                searchPlaceholder="Search methods..."
                options={editMethodOptions.map((m) => ({ value: m, label: m }))}
              />
            </div>
            <div>
              <label className="block text-[13px] font-medium text-slate-700 mb-1">Expense Date *</label>
              <input required type="date" value={form.expense_date} onChange={(e) => setForm({ ...form, expense_date: e.target.value })} className="w-full px-3 py-2 text-[13.5px] border border-slate-300 rounded-lg" />
            </div>
          </div>
          <div>
            <label className="block text-[13px] font-medium text-slate-700 mb-1">Notes</label>
            <input type="text" value={form.notes} onChange={(e) => setForm({ ...form, notes: e.target.value })} className="w-full px-3 py-2 text-[13.5px] border border-slate-300 rounded-lg" />
          </div>
        </div>
      </FullPageForm>

      <ConfirmDialog
        open={Boolean(deleteTarget)}
        onClose={() => setDeleteTarget(null)}
        onConfirm={() => void handleDeleteExpense()}
        title="Delete Expense Voucher"
        description={deleteTarget ? `${deleteTarget.expense_number} · ${deleteTarget.category}` : undefined}
        message={
          deleteTarget
            ? `Delete expense "${deleteTarget.title}" (${formatCurrency(deleteTarget.amount, currency)})? Expense totals and monthly summaries will update immediately. This action cannot be undone.`
            : ''
        }
        confirmLabel="Delete Expense"
        tone="danger"
        loading={deleting}
      />

      <FullPageForm
        open={catModalOpen}
        onClose={() => setCatModalOpen(false)}
        title="Expense Categories"
        description="View existing expense categories and add new ones."
        backLabel="Back to Expenses"
        submitLabel="Add Category"
        onSubmit={handleAddCategory}
        maxWidthClass="max-w-2xl"
      >
        <div className="space-y-4">
          <div className="divide-y divide-slate-100 border border-slate-200 rounded-lg max-h-[260px] overflow-y-auto text-[13px]">
            {categories.map((c) => (
              <div key={c.id} className="px-3.5 py-2.5">
                <div className="font-medium text-slate-900">{c.name}</div>
                {c.description && <div className="text-[11.5px] text-slate-500">{c.description}</div>}
              </div>
            ))}
          </div>
          <div className="space-y-3 pt-3 border-t border-slate-200">
            <div>
              <label className="block text-[13px] font-medium text-slate-700 mb-1">New Category Name *</label>
              <input required type="text" placeholder="e.g. Packaging Materials" value={newCat.name} onChange={(e) => setNewCat({ ...newCat, name: e.target.value })} className="w-full px-3 py-2 text-[13px] border border-slate-300 rounded-lg" />
            </div>
            <div>
              <label className="block text-[13px] font-medium text-slate-700 mb-1">Description (optional)</label>
              <input type="text" placeholder="Optional notes about this expense category" value={newCat.description} onChange={(e) => setNewCat({ ...newCat, description: e.target.value })} className="w-full px-3 py-2 text-[13px] border border-slate-300 rounded-lg" />
            </div>
          </div>
        </div>
      </FullPageForm>

      <BulkEditModal
        open={bulkExpEditOpen}
        onClose={() => setBulkExpEditOpen(false)}
        title="Bulk Edit Expenses"
        selectedCount={expSelection.selectedCount}
        itemLabel="expense voucher(s)"
        fields={expenseBulkFields}
        warningNote="Voucher numbers and amounts are never altered by bulk edits."
        onApply={handleBulkEditExpenses}
      />

      <BulkDeleteDialog
        open={bulkExpDeleteOpen}
        onClose={() => setBulkExpDeleteOpen(false)}
        onConfirm={() => void handleBulkDeleteExpenses()}
        title="Delete Selected Expenses"
        selectedCount={expSelection.selectedCount}
        itemLabel="expense voucher(s)"
        sampleLabels={expenses.filter((ex) => expSelection.isSelected(ex.id)).map((ex) => `${ex.expense_number} — ${ex.title}`)}
        protectionNote="All selected expense deletions execute atomically inside one database transaction with audit logging."
        loading={bulkExpDeleting}
      />
    </div>
  );
}

/* ==================== SUPPLIERS & PURCHASES VIEW ==================== */
export function SuppliersAndPurchasesView({
  mode,
  settings,
  onToast,
  onDataChanged,
}: {
  mode: 'suppliers' | 'purchases';
  settings: Partial<CompanySettings>;
  onToast: (m: string, t?: 'success' | 'error') => void;
  onDataChanged?: () => void;
}) {
  const currency = settings.currency || 'PKR';
  const dateFormat = settings.date_format || 'DD MMM YYYY';
  const [allSuppliers, setAllSuppliers] = useState<Supplier[]>([]);
  const [suppliers, setSuppliers] = useState<Supplier[]>([]);
  const [purchases, setPurchases] = useState<Purchase[]>([]);
  const suppliersPager = usePagination(suppliers, 25);
  const purchasesPager = usePagination(purchases, 25);
  const allSupplierIds = useMemo(() => suppliers.map((s) => s.id), [suppliers]);
  const pageSupplierIds = useMemo(() => suppliersPager.pageItems.map((s) => s.id), [suppliersPager.pageItems]);
  const supSelection = useBulkSelection(allSupplierIds);
  const [bulkSupEditOpen, setBulkSupEditOpen] = useState(false);
  const [bulkSupDeleteOpen, setBulkSupDeleteOpen] = useState(false);
  const [bulkSupDeleting, setBulkSupDeleting] = useState(false);
  const [methods, setMethods] = useState<PaymentMethodConfig[]>([]);

  const supplierBulkFields = useMemo<BulkEditFieldConfig[]>(
    () => [
      {
        key: 'category',
        label: 'Category',
        type: 'select',
        options: [
          { value: 'Paper & Board', label: 'Paper & Board' },
          { value: 'Inks & Plates', label: 'Inks & Plates' },
          { value: 'Packaging', label: 'Packaging' },
          { value: 'Binding & Finishing', label: 'Binding & Finishing' },
          { value: 'Maintenance & Spares', label: 'Maintenance & Spares' },
          { value: 'General', label: 'General' },
        ],
      },
      {
        key: 'is_active',
        label: 'Account Status',
        type: 'status-toggle',
      },
      {
        key: 'address',
        label: 'Address',
        type: 'text',
        placeholder: 'Enter supplier address',
        allowEmpty: true,
      },
      {
        key: 'notes',
        label: 'Notes',
        type: 'textarea',
        placeholder: 'Enter note to append or replace',
        supportsAppendMode: true,
      },
    ],
    []
  );

  async function handleBulkEditSuppliers(updates: Record<string, string | number | null>) {
    const res = await apiFetch<BulkActionResult>('/api/bulk/suppliers/edit', {
      method: 'POST',
      body: JSON.stringify({ ids: supSelection.selectedIdList, updates }),
    });
    const summary = summarizeBulkResult('updated', res, 'supplier(s)');
    onToast(summary.message, 'success');
    supSelection.clear();
    await loadAll();
    onDataChanged?.();
  }

  async function handleBulkDeleteSuppliers() {
    setBulkSupDeleting(true);
    try {
      const res = await apiFetch<BulkActionResult>('/api/bulk/suppliers/delete', {
        method: 'POST',
        body: JSON.stringify({ ids: supSelection.selectedIdList }),
      });
      const summary = summarizeBulkResult('deleted', res, 'supplier(s)');
      onToast(summary.message, (res.deleted ?? 0) > 0 ? 'success' : 'error');
      setBulkSupDeleteOpen(false);
      supSelection.clear();
      await loadAll();
      onDataChanged?.();
    } catch (err) {
      onToast(err instanceof Error ? err.message : 'Bulk delete failed.', 'error');
    } finally {
      setBulkSupDeleting(false);
    }
  }

  function handleExportSelectedSuppliers() {
    const rows = suppliers
      .filter((s) => supSelection.isSelected(s.id))
      .map((s) => ({
        Code: s.supplier_code,
        Company: s.company_name || s.name,
        Contact: s.name,
        Category: s.category,
        Phone: s.phone || '',
        Purchased: s.total_purchased ?? 0,
        Paid: s.total_paid ?? 0,
        'Pending Payable': s.pending_payable ?? s.opening_balance,
        Status: s.is_active === 0 ? 'Inactive' : 'Active',
      }));
    if (rows.length === 0) return;
    exportRowsToExcel(rows, 'Selected Suppliers', 'USPrintings_Selected_Suppliers');
    onToast(`Exported ${rows.length} selected supplier(s) to Excel.`, 'success');
  }
  const [units, setUnits] = useState<MasterDataRecord[]>([]);
  const activeUnitNames = useMemo(
    () => units.filter((u) => u.is_active !== 0).map((u) => u.name),
    [units]
  );
  const defaultUnitName = useMemo(() => {
    const pcsMatch = activeUnitNames.find((u) => u.toLowerCase() === 'pcs');
    return pcsMatch || activeUnitNames[0] || 'Pcs';
  }, [activeUnitNames]);

  const [supSearch, setSupSearch] = useState('');
  const [supPayStatus, setSupPayStatus] = useState('all');
  const [supFromDate, setSupFromDate] = useState('');
  const [supToDate, setSupToDate] = useState('');

  const [poSearch, setPoSearch] = useState('');
  const [poPayStatus, setPoPayStatus] = useState('all');
  const [poFromDate, setPoFromDate] = useState('');
  const [poToDate, setPoToDate] = useState('');

  const [ledgerFromDate, setLedgerFromDate] = useState('');
  const [ledgerToDate, setLedgerToDate] = useState('');
  const [ledgerTypeFilter, setLedgerTypeFilter] = useState('all');

  const [supModal, setSupModal] = useState(false);
  const [editingSupplier, setEditingSupplier] = useState<Supplier | null>(null);
  const [savingSup, setSavingSup] = useState(false);
  const [deleteSupTarget, setDeleteSupTarget] = useState<Supplier | null>(null);
  const [deletingSup, setDeletingSup] = useState(false);
  const [supForm, setSupForm] = useState({
    name: '', company_name: '', phone: '', category: 'Paper & Board',
    address: '', opening_balance: '0', notes: '', is_active: 1,
  });

  const [poModal, setPoModal] = useState(false);
  const [editingPurchase, setEditingPurchase] = useState<Purchase | null>(null);
  const [viewingPurchase, setViewingPurchase] = useState<Purchase | null>(null);
  const [savingPo, setSavingPo] = useState(false);
  const [deletePoTarget, setDeletePoTarget] = useState<Purchase | null>(null);
  const [deletingPo, setDeletingPo] = useState(false);

  const createBlankPurchaseRow = (defaultUnit = defaultUnitName) => ({
    rowKey: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
    item_name: '',
    quantity: '1',
    unit: defaultUnit,
    unit_cost: '',
  });

  const [poForm, setPoForm] = useState({
    supplier_id: '',
    items: [createBlankPurchaseRow()],
    additional_charges: '0',
    discount_amount: '0',
    paid_amount: '0',
    payment_method: 'Bank Transfer',
    purchase_date: new Date().toISOString().slice(0, 10),
    status: 'Received' as Purchase['status'],
    notes: '',
  });

  const [ledgerOpen, setLedgerOpen] = useState(false);
  const [ledgerData, setLedgerData] = useState<{
    supplier: Supplier;
    purchases: Purchase[];
    payments: SupplierPayment[];
    ledger: SupplierLedgerEntry[];
    summary: { opening_balance: number; total_purchased: number; total_paid: number; pending_payable: number };
  } | null>(null);
  const [payForm, setPayForm] = useState({
    amount: '', method: 'Bank Transfer', payment_date: new Date().toISOString().slice(0, 10), reference_no: '', notes: '',
  });

  async function loadAll() {
    const supParams = new URLSearchParams();
    if (supSearch.trim()) supParams.set('search', supSearch.trim());
    if (supPayStatus !== 'all') supParams.set('payment_status', supPayStatus);
    if (supFromDate) supParams.set('from', supFromDate);
    if (supToDate) supParams.set('to', supToDate);

    const poParams = new URLSearchParams();
    if (poSearch.trim()) poParams.set('search', poSearch.trim());
    if (poPayStatus !== 'all') poParams.set('payment_status', poPayStatus);
    if (poFromDate) poParams.set('from', poFromDate);
    if (poToDate) poParams.set('to', poToDate);

    const [allSRes, sRes, pRes, mRes, uRes] = await Promise.all([
      apiFetch<{ suppliers: Supplier[] }>('/api/suppliers'),
      apiFetch<{ suppliers: Supplier[] }>(`/api/suppliers?${supParams.toString()}`),
      apiFetch<{ purchases: Purchase[] }>(`/api/purchases?${poParams.toString()}`),
      apiFetch<{ methods: PaymentMethodConfig[] }>('/api/payment-methods'),
      apiFetch<{ items: MasterDataRecord[] }>('/api/master-data/units'),
    ]);
    setAllSuppliers(allSRes.suppliers);
    setSuppliers(sRes.suppliers);
    setPurchases(pRes.purchases);
    setMethods(mRes.methods.filter((m) => m.is_active !== 0));
    setUnits(uRes.items || []);
    if (allSRes.suppliers.length > 0 && !poForm.supplier_id) {
      setPoForm((p) => ({ ...p, supplier_id: String(allSRes.suppliers[0].id) }));
    }
  }

  useEffect(() => {
    const t = setTimeout(() => void loadAll(), 150);
    return () => clearTimeout(t);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [supSearch, supPayStatus, supFromDate, supToDate, poSearch, poPayStatus, poFromDate, poToDate]);

  function openAddSupplier() {
    setEditingSupplier(null);
    setSupForm({ name: '', company_name: '', phone: '', category: 'Paper & Board', address: '', opening_balance: '0', notes: '', is_active: 1 });
    setSupModal(true);
  }

  function openEditSupplier(s: Supplier) {
    setEditingSupplier(s);
    setSupForm({
      name: s.name,
      company_name: s.company_name || '',
      phone: s.phone || '',
      category: s.category || 'Paper & Board',
      address: s.address || '',
      opening_balance: String(s.opening_balance ?? 0),
      notes: s.notes || '',
      is_active: s.is_active !== undefined ? Number(s.is_active) : 1,
    });
    setSupModal(true);
  }

  function openAddPurchase() {
    setEditingPurchase(null);
    void apiFetch<{ items: MasterDataRecord[] }>('/api/master-data/units')
      .then((res) => setUnits(res.items || []))
      .catch(() => {});
    const defaultSup = suppliers.find((s) => s.is_active !== 0) || suppliers[0];
    setPoForm({
      supplier_id: defaultSup ? String(defaultSup.id) : '',
      items: [createBlankPurchaseRow(defaultUnitName)],
      additional_charges: '0',
      discount_amount: '0',
      paid_amount: '0',
      payment_method: methods[0]?.name || 'Bank Transfer',
      purchase_date: new Date().toISOString().slice(0, 10),
      status: 'Received',
      notes: '',
    });
    setPoModal(true);
  }

  function openEditPurchase(pu: Purchase) {
    setEditingPurchase(pu);
    void apiFetch<{ items: MasterDataRecord[] }>('/api/master-data/units')
      .then((res) => setUnits(res.items || []))
      .catch(() => {});
    const items = normalizePurchaseItems(pu);
    setPoForm({
      supplier_id: String(pu.supplier_id),
      items: items.map((it, idx) => ({
        rowKey: `${pu.id}-${it.id ?? idx}-${Math.random().toString(36).slice(2, 6)}`,
        item_name: it.item_name,
        quantity: String(it.quantity),
        unit: it.unit || 'pcs',
        unit_cost: String(it.unit_cost),
      })),
      additional_charges: String(pu.additional_charges ?? 0),
      discount_amount: String(pu.discount_amount ?? 0),
      paid_amount: String(pu.paid_amount ?? 0),
      payment_method: methods[0]?.name || 'Bank Transfer',
      purchase_date: pu.purchase_date,
      status: pu.status,
      notes: pu.notes || '',
    });
    setPoModal(true);
  }

  function addPurchaseItemRow() {
    setPoForm((prev) => ({ ...prev, items: [...prev.items, createBlankPurchaseRow()] }));
  }

  function updatePurchaseItemRow(
    rowKey: string,
    field: 'item_name' | 'quantity' | 'unit' | 'unit_cost',
    value: string
  ) {
    setPoForm((prev) => ({
      ...prev,
      items: prev.items.map((row) => (row.rowKey === rowKey ? { ...row, [field]: value } : row)),
    }));
  }

  function removePurchaseItemRow(rowKey: string) {
    setPoForm((prev) => {
      if (prev.items.length <= 1) return prev;
      return { ...prev, items: prev.items.filter((row) => row.rowKey !== rowKey) };
    });
  }

  async function openSupplierLedger(supplierId: number) {
    try {
      const res = await apiFetch<{
        supplier: Supplier;
        purchases: Purchase[];
        payments: SupplierPayment[];
        ledger: SupplierLedgerEntry[];
        summary: { opening_balance: number; total_purchased: number; total_paid: number; pending_payable: number };
      }>(`/api/suppliers/${supplierId}/ledger`);
      setLedgerData(res);
      setPayForm({ amount: '', method: methods[0]?.name || 'Bank Transfer', payment_date: new Date().toISOString().slice(0, 10), reference_no: '', notes: '' });
      setLedgerOpen(true);
    } catch (err) {
      onToast(err instanceof Error ? err.message : 'Failed to load supplier ledger', 'error');
    }
  }

  async function handleSaveSupplier(e: FormEvent) {
    e.preventDefault();
    if (savingSup) return;
    setSavingSup(true);
    try {
      const payload = {
        ...supForm,
        opening_balance: Number(supForm.opening_balance) || 0,
        is_active: Number(supForm.is_active),
      };
      if (editingSupplier) {
        await apiFetch(`/api/suppliers/${editingSupplier.id}`, {
          method: 'PUT',
          body: JSON.stringify(payload),
        });
        onToast('Supplier updated.', 'success');
      } else {
        await apiFetch('/api/suppliers', {
          method: 'POST',
          body: JSON.stringify(payload),
        });
        onToast('Supplier added.', 'success');
      }
      setSupModal(false);
      setEditingSupplier(null);
      setSupForm({ name: '', company_name: '', phone: '', category: 'Paper & Board', address: '', opening_balance: '0', notes: '', is_active: 1 });
      await loadAll();
      onDataChanged?.();
    } catch (err) {
      onToast(err instanceof Error ? err.message : 'Failed to save supplier', 'error');
    } finally {
      setSavingSup(false);
    }
  }

  async function handleDeleteSupplier() {
    if (!deleteSupTarget || deletingSup) return;
    setDeletingSup(true);
    try {
      await apiFetch(`/api/suppliers/${deleteSupTarget.id}`, { method: 'DELETE' });
      onToast(`Supplier ${deleteSupTarget.supplier_code} deleted.`, 'success');
      setDeleteSupTarget(null);
      await loadAll();
      onDataChanged?.();
    } catch (err) {
      onToast(err instanceof Error ? err.message : 'Failed to delete supplier', 'error');
    } finally {
      setDeletingSup(false);
    }
  }

  async function handleSavePurchase(e: FormEvent) {
    e.preventDefault();
    if (savingPo) return;

    const cleanedItems = poForm.items.map((row) => ({
      item_name: row.item_name.trim(),
      quantity: Number(row.quantity),
      unit: row.unit.trim() || 'pcs',
      unit_cost: Number(row.unit_cost === '' ? 0 : row.unit_cost),
    }));

    if (cleanedItems.length === 0) {
      onToast('Add at least one item row.', 'error');
      return;
    }
    const invalidRowIdx = cleanedItems.findIndex(
      (it) => !it.item_name || !Number.isFinite(it.quantity) || it.quantity <= 0 || !Number.isFinite(it.unit_cost) || it.unit_cost < 0
    );
    if (invalidRowIdx !== -1) {
      onToast(`Please complete item name, valid quantity, and unit price for row #${invalidRowIdx + 1}.`, 'error');
      return;
    }

    const additionalCharges = Math.max(0, Number(poForm.additional_charges) || 0);
    const discountAmount = Math.max(0, Number(poForm.discount_amount) || 0);

    setSavingPo(true);
    try {
      if (editingPurchase) {
        await apiFetch(`/api/purchases/${editingPurchase.id}`, {
          method: 'PUT',
          body: JSON.stringify({
            supplier_id: Number(poForm.supplier_id),
            items: cleanedItems,
            additional_charges: additionalCharges,
            discount_amount: discountAmount,
            purchase_date: poForm.purchase_date,
            status: poForm.status,
            notes: poForm.notes,
          }),
        });
        onToast(`Purchase ${editingPurchase.purchase_number} updated.`, 'success');
      } else {
        await apiFetch('/api/purchases', {
          method: 'POST',
          body: JSON.stringify({
            supplier_id: Number(poForm.supplier_id),
            items: cleanedItems,
            additional_charges: additionalCharges,
            discount_amount: discountAmount,
            paid_amount: Number(poForm.paid_amount) || 0,
            payment_method: poForm.payment_method,
            purchase_date: poForm.purchase_date,
            status: poForm.status,
            notes: poForm.notes,
          }),
        });
        onToast('Purchase recorded and supplier ledger updated.', 'success');
      }
      setPoModal(false);
      setEditingPurchase(null);
      setPoForm((p) => ({
        ...p,
        items: [createBlankPurchaseRow()],
        additional_charges: '0',
        discount_amount: '0',
        paid_amount: '0',
        notes: '',
      }));
      await loadAll();
      onDataChanged?.();
    } catch (err) {
      onToast(err instanceof Error ? err.message : 'Failed to save purchase', 'error');
    } finally {
      setSavingPo(false);
    }
  }

  async function handleDeletePurchase() {
    if (!deletePoTarget || deletingPo) return;
    setDeletingPo(true);
    try {
      await apiFetch(`/api/purchases/${deletePoTarget.id}`, { method: 'DELETE' });
      onToast(`Purchase ${deletePoTarget.purchase_number} deleted.`, 'success');
      setDeletePoTarget(null);
      await loadAll();
      onDataChanged?.();
    } catch (err) {
      onToast(err instanceof Error ? err.message : 'Failed to delete purchase', 'error');
    } finally {
      setDeletingPo(false);
    }
  }

  async function handleSupplierPayment(e: FormEvent) {
    e.preventDefault();
    if (!ledgerData) return;
    try {
      await apiFetch('/api/supplier-payments', {
        method: 'POST',
        body: JSON.stringify({
          supplier_id: ledgerData.supplier.id,
          amount: Number(payForm.amount),
          method: payForm.method,
          payment_date: payForm.payment_date,
          reference_no: payForm.reference_no,
          notes: payForm.notes,
        }),
      });
      onToast('Supplier payment recorded.', 'success');
      await loadAll();
      onDataChanged?.();
      await openSupplierLedger(ledgerData.supplier.id);
    } catch (err) {
      onToast(err instanceof Error ? err.message : 'Failed to post supplier payment', 'error');
    }
  }

  const methodNames = methods.length > 0 ? methods.map((m) => m.name) : ['Cash', 'Bank Transfer', 'JazzCash', 'Easypaisa', 'Cheque'];
  const editPoHasLinkedPayments = Boolean(
    editingPurchase && ((editingPurchase.linked_payments_count ?? 0) > 0 || (editingPurchase.paid_amount ?? 0) > 0)
  );
  const editPoTotals = calculatePurchaseTotals(
    poForm.items.map((row) => ({
      quantity: Number(row.quantity) || 0,
      unit_cost: Number(row.unit_cost) || 0,
    })),
    Number(poForm.additional_charges) || 0,
    Number(poForm.discount_amount) || 0
  );
  const editPoTotal = editPoTotals.grandTotal;
  const editPoPaid = editingPurchase ? Number(editingPurchase.paid_amount ?? 0) : 0;
  const editPoRemaining = poForm.status === 'Cancelled' ? 0 : Math.max(0, editPoTotal - editPoPaid);

  const deleteSupHasLinks = Boolean(
    deleteSupTarget && ((deleteSupTarget.purchases_count ?? 0) > 0 || (deleteSupTarget.payments_count ?? 0) > 0)
  );
  const deletePoHasLinks = Boolean(
    deletePoTarget && ((deletePoTarget.linked_payments_count ?? 0) > 0 || (deletePoTarget.paid_amount ?? 0) > 0)
  );

  const filteredSupplierLedger = useMemo(() => {
    if (!ledgerData) {
      return {
        entries: [] as SupplierLedgerEntry[],
        openingBalance: 0,
        totalDebit: 0,
        totalCredit: 0,
        closingBalance: 0,
      };
    }
    return filterAndSummarizeLedger(ledgerData.ledger, {
      fromDate: ledgerFromDate,
      toDate: ledgerToDate,
      entryType: ledgerTypeFilter,
      defaultOpeningBalance: ledgerData.summary.opening_balance,
      defaultClosingBalance: ledgerData.summary.pending_payable,
    });
  }, [ledgerData, ledgerFromDate, ledgerToDate, ledgerTypeFilter]);

  const supTotals = useMemo(
    () => ({
      purchased: suppliers.reduce((s, sp) => s + Number(sp.total_purchased || 0), 0),
      paid: suppliers.reduce((s, sp) => s + Number(sp.total_paid || 0), 0),
      payable: suppliers.reduce((s, sp) => s + Number(sp.pending_payable || 0), 0),
    }),
    [suppliers]
  );

  const poTotals = useMemo(() => {
    const active = purchases.filter((p) => p.status !== 'Cancelled');
    return {
      total: active.reduce((s, p) => s + Number(p.total_amount || 0), 0),
      paid: active.reduce((s, p) => s + Number(p.paid_amount || 0), 0),
      remaining: active.reduce((s, p) => s + Number(p.remaining_amount ?? Math.max(0, p.total_amount - (p.paid_amount || 0))), 0),
    };
  }, [purchases]);

  if (mode === 'suppliers') {
    return (
      <div className="space-y-5 max-w-[1440px] mx-auto">
        <div className={supModal || (ledgerOpen && Boolean(ledgerData)) ? 'hidden' : 'space-y-5'}>
        <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-4">
          <div>
            <h2 className="text-[22px] font-bold text-[#1E293B] tracking-tight">Suppliers</h2>
            <p className="text-[13.5px] text-slate-500 mt-0.5">
              {suppliers.length} suppliers · Purchased: <span className="font-mono font-semibold text-slate-800">{formatCurrency(supTotals.purchased, currency)}</span> · Paid: <span className="font-mono font-semibold text-emerald-700">{formatCurrency(supTotals.paid, currency)}</span> · Payable: <span className="font-mono font-semibold text-amber-700">{formatCurrency(supTotals.payable, currency)}</span>
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => {
                if (suppliers.length === 0) {
                  onToast(EMPTY_FILTER_MESSAGE, 'error');
                  return;
                }
                printDocument({
                  kind: 'suppliers-report',
                  suppliers,
                  settings,
                  statusFilter: supPayStatus,
                  fromDate: supFromDate,
                  toDate: supToDate,
                });
              }}
              className="inline-flex items-center gap-1.5 px-3 py-2 border border-slate-300 bg-white hover:bg-slate-50 text-slate-800 text-[13px] font-medium rounded-lg cursor-pointer"
            >
              <Printer className="w-4 h-4" /> Print
            </button>
            <button
              type="button"
              onClick={() => {
                if (suppliers.length === 0) {
                  onToast(EMPTY_FILTER_MESSAGE, 'error');
                  return;
                }
                exportSuppliersReportPDF(suppliers, settings, {
                  statusFilter: supPayStatus,
                  fromDate: supFromDate,
                  toDate: supToDate,
                });
              }}
              className="inline-flex items-center gap-1.5 px-3 py-2 border border-slate-300 bg-white hover:bg-slate-50 text-slate-800 text-[13px] font-medium rounded-lg cursor-pointer"
            >
              <Download className="w-4 h-4" /> PDF Report
            </button>
            <button type="button" onClick={openAddSupplier} className="inline-flex items-center gap-1.5 px-4 py-2 bg-[#1D4ED8] text-white text-[13px] font-semibold rounded-lg cursor-pointer w-fit">
              <Plus className="w-4 h-4" /> Add Supplier
            </button>
          </div>
        </div>

        <div className="bg-white border border-slate-200 rounded-xl p-3.5 flex flex-col xl:flex-row gap-3">
          <div className="relative flex-1">
            <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="search"
              value={supSearch}
              onChange={(e) => setSupSearch(e.target.value)}
              placeholder="Search supplier code, company, contact, category, or phone..."
              className="w-full pl-9 pr-3 py-2 text-[13.5px] bg-slate-50 border border-slate-200 rounded-lg focus:outline-none focus:bg-white focus:border-[#1D4ED8]"
            />
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <select
              aria-label="Filter suppliers by payment status"
              value={supPayStatus}
              onChange={(e) => setSupPayStatus(e.target.value)}
              className="px-3 py-2 text-[13px] bg-white border border-slate-200 rounded-lg"
            >
              {PAYMENT_STATUS_FILTER_OPTIONS.map((opt) => (
                <option key={opt.value} value={opt.value}>{opt.label}</option>
              ))}
            </select>
            <input type="date" aria-label="From date" value={supFromDate} onChange={(e) => setSupFromDate(e.target.value)} className="px-2.5 py-2 text-[13px] border border-slate-200 rounded-lg" />
            <input type="date" aria-label="To date" value={supToDate} onChange={(e) => setSupToDate(e.target.value)} className="px-2.5 py-2 text-[13px] border border-slate-200 rounded-lg" />
            {(supSearch || supPayStatus !== 'all' || supFromDate || supToDate) && (
              <button
                type="button"
                onClick={() => {
                  setSupSearch('');
                  setSupPayStatus('all');
                  setSupFromDate('');
                  setSupToDate('');
                }}
                className="px-2.5 py-2 text-[12.5px] font-medium text-slate-600 hover:text-slate-900 hover:bg-slate-100 rounded-lg cursor-pointer"
              >
                Clear
              </button>
            )}
          </div>
        </div>

        <BulkActionBar
          selectedCount={supSelection.selectedCount}
          totalFilteredCount={suppliers.length}
          itemLabel="supplier account(s)"
          onSelectAllFiltered={() => supSelection.selectAll(allSupplierIds)}
          onClear={supSelection.clear}
          onBulkEdit={() => setBulkSupEditOpen(true)}
          onExportSelected={handleExportSelectedSuppliers}
          onBulkDelete={() => setBulkSupDeleteOpen(true)}
        />

        <div className="bg-white border border-slate-200 rounded-xl overflow-hidden overflow-x-auto">
          <table className="w-full text-left border-collapse">
            <thead>
              <tr className="bg-slate-50 border-b border-slate-200 text-[12px] font-semibold text-slate-600">
                <th className="py-2.5 pl-4 pr-2 w-10">
                  <BulkCheckbox
                    checked={supSelection.pageAllSelected(pageSupplierIds)}
                    indeterminate={supSelection.pageSomeSelected(pageSupplierIds)}
                    onChange={() => supSelection.togglePage(pageSupplierIds)}
                    ariaLabel="Select all suppliers on this page"
                  />
                </th>
                <th className="py-2.5 px-3">Code</th>
                <th className="py-2.5 px-4">Supplier / Company</th>
                <th className="py-2.5 px-4">Category</th>
                <th className="py-2.5 px-4">Phone</th>
                <th className="py-2.5 px-4 text-right">Purchased</th>
                <th className="py-2.5 px-4 text-right">Paid</th>
                <th className="py-2.5 px-4 text-right">Pending Payable</th>
                <th className="py-2.5 px-5 text-right">Actions</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-[13px]">
              {suppliers.length === 0 ? (
                <tr>
                  <td colSpan={9} className="py-10 px-5 text-center text-slate-500">
                    {EMPTY_FILTER_MESSAGE}
                  </td>
                </tr>
              ) : suppliersPager.pageItems.map((s) => (
                <tr
                  key={s.id}
                  className={`hover:bg-slate-50 ${supSelection.isSelected(s.id) ? 'bg-blue-50/60 dark:bg-blue-500/10' : ''}`}
                >
                  <td className="py-3 pl-4 pr-2 w-10">
                    <BulkCheckbox
                      checked={supSelection.isSelected(s.id)}
                      onChange={() => supSelection.toggleOne(s.id)}
                      ariaLabel={`Select supplier ${s.company_name || s.name}`}
                    />
                  </td>
                  <td className="py-3 px-3 font-mono text-[#1D4ED8] whitespace-nowrap">{s.supplier_code}</td>
                  <td className="py-3 px-4">
                    <div className="font-medium text-slate-900 flex items-center gap-2">
                      <span>{s.company_name || s.name}</span>
                      {s.is_active === 0 && (
                        <span className="text-[11px] font-medium text-slate-500">(Inactive)</span>
                      )}
                    </div>
                    <div className="text-[11.5px] text-slate-500">{s.name}</div>
                  </td>
                  <td className="py-3 px-4 text-slate-600">{s.category}</td>
                  <td className="py-3 px-4 font-mono text-[12px]">{s.phone}</td>
                  <td className="py-3 px-4 text-right font-mono tabular-nums">{formatCurrency(s.total_purchased ?? 0, currency)}</td>
                  <td className="py-3 px-4 text-right font-mono tabular-nums text-emerald-700">{formatCurrency(s.total_paid ?? 0, currency)}</td>
                  <td className="py-3 px-4 text-right font-mono tabular-nums font-semibold text-amber-700">{formatCurrency(s.pending_payable ?? s.opening_balance, currency)}</td>
                  <td className="py-3 px-5 text-right whitespace-nowrap">
                    <div className="inline-flex items-center gap-1">
                      <button
                        type="button"
                        onClick={() => void openSupplierLedger(s.id)}
                        className="inline-flex items-center gap-1 px-2.5 py-1 text-[12px] font-medium border border-slate-200 hover:bg-slate-100 rounded-md cursor-pointer"
                      >
                        <BookOpen className="w-3.5 h-3.5" /> Ledger
                      </button>
                      <button
                        type="button"
                        onClick={() => openEditSupplier(s)}
                        title="Edit supplier"
                        aria-label={`Edit supplier ${s.supplier_code}`}
                        className="p-1.5 rounded-lg text-slate-500 hover:text-[#1D4ED8] hover:bg-blue-50 cursor-pointer"
                      >
                        <Edit3 className="w-4 h-4" />
                      </button>
                      <button
                        type="button"
                        onClick={() => setDeleteSupTarget(s)}
                        title="Delete supplier"
                        aria-label={`Delete supplier ${s.supplier_code}`}
                        className="p-1.5 rounded-lg text-slate-500 hover:text-rose-700 hover:bg-rose-50 cursor-pointer"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </div>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
          {suppliers.length > 0 && (
            <Pagination
              page={suppliersPager.page}
              pageSize={suppliersPager.pageSize}
              totalItems={suppliersPager.totalItems}
              totalPages={suppliersPager.totalPages}
              onPageChange={suppliersPager.setPage}
              onPageSizeChange={suppliersPager.setPageSize}
              itemLabel="suppliers"
            />
          )}
        </div>

        </div>

        <FullPageForm
          open={supModal}
          onClose={() => { setSupModal(false); setEditingSupplier(null); }}
          title={editingSupplier ? `Edit Supplier ${editingSupplier.supplier_code}` : 'Add Supplier'}
          description="Manage supplier contact details, category, and opening payable balance."
          backLabel="Back to Suppliers"
          submitLabel={editingSupplier ? 'Update Supplier' : 'Save Supplier'}
          saving={savingSup}
          onSubmit={handleSaveSupplier}
          maxWidthClass="max-w-3xl"
        >
          <div className="space-y-3.5">
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
              <div>
                <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Contact Name *</label>
                <input required type="text" value={supForm.name} onChange={(e) => setSupForm({ ...supForm, name: e.target.value })} className="w-full px-3 py-2 text-[13px] border border-slate-300 rounded-lg" />
              </div>
              <div>
                <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Company Name</label>
                <input type="text" value={supForm.company_name} onChange={(e) => setSupForm({ ...supForm, company_name: e.target.value })} className="w-full px-3 py-2 text-[13px] border border-slate-300 rounded-lg" />
              </div>
              <div>
                <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Phone</label>
                <input type="text" value={supForm.phone} onChange={(e) => setSupForm({ ...supForm, phone: e.target.value })} className="w-full px-3 py-2 text-[13px] font-mono border border-slate-300 rounded-lg" />
              </div>
              <div>
                <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Category</label>
                <input type="text" value={supForm.category} onChange={(e) => setSupForm({ ...supForm, category: e.target.value })} className="w-full px-3 py-2 text-[13px] border border-slate-300 rounded-lg" />
              </div>
              <div>
                <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Opening Balance ({currency})</label>
                <input type="number" step="0.01" value={supForm.opening_balance} onChange={(e) => setSupForm({ ...supForm, opening_balance: e.target.value })} className="w-full px-3 py-2 text-[13px] font-mono border border-slate-300 rounded-lg" />
              </div>
              <div>
                <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Address</label>
                <input type="text" value={supForm.address} onChange={(e) => setSupForm({ ...supForm, address: e.target.value })} className="w-full px-3 py-2 text-[13px] border border-slate-300 rounded-lg" />
              </div>
            </div>
            <div>
              <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Notes</label>
              <input type="text" value={supForm.notes} onChange={(e) => setSupForm({ ...supForm, notes: e.target.value })} className="w-full px-3 py-2 text-[13px] border border-slate-300 rounded-lg" />
            </div>
            {editingSupplier && (
              <div className="flex items-center justify-between pt-1">
                <label className="inline-flex items-center gap-2 text-[13px] text-slate-700 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={supForm.is_active === 1}
                    onChange={(e) => setSupForm({ ...supForm, is_active: e.target.checked ? 1 : 0 })}
                    className="rounded border-slate-300"
                  />
                  <span>Active supplier</span>
                </label>
                <span className="text-[11.5px] text-slate-500">Existing purchases &amp; payments remain linked.</span>
              </div>
            )}
          </div>
        </FullPageForm>

        <ConfirmDialog
          open={Boolean(deleteSupTarget)}
          onClose={() => setDeleteSupTarget(null)}
          onConfirm={() => {
            if (deleteSupHasLinks) {
              setDeleteSupTarget(null);
              return;
            }
            void handleDeleteSupplier();
          }}
          title={deleteSupHasLinks ? 'Cannot Delete Supplier' : 'Delete Supplier'}
          description={deleteSupTarget ? `${deleteSupTarget.supplier_code} · ${deleteSupTarget.company_name || deleteSupTarget.name}` : undefined}
          message={
            deleteSupTarget
              ? deleteSupHasLinks
                ? `This supplier has ${deleteSupTarget.purchases_count ?? 0} purchase order(s) and ${deleteSupTarget.payments_count ?? 0} supplier payment(s). To protect financial history and ledger integrity, suppliers with linked transactions cannot be deleted. Use Edit to mark this supplier Inactive instead.`
                : `Delete supplier "${deleteSupTarget.company_name || deleteSupTarget.name}"? This supplier has no linked purchases or payments. This action cannot be undone.`
              : ''
          }
          confirmLabel={deleteSupHasLinks ? 'Got It' : 'Delete Supplier'}
          tone={deleteSupHasLinks ? 'warning' : 'danger'}
          loading={deletingSup}
        />

        <FullPageForm
          open={ledgerOpen && Boolean(ledgerData)}
          onClose={() => setLedgerOpen(false)}
          title={ledgerData ? `${ledgerData.supplier.company_name || ledgerData.supplier.name} — Supplier Ledger` : 'Supplier Ledger'}
          description="View supplier purchase/payment history and record supplier payments."
          backLabel="Back to Suppliers"
          hideFooter
          maxWidthClass="max-w-[1360px]"
        >
          {ledgerData && (
            <div className="space-y-4">
              <div className="flex flex-wrap items-end gap-2 p-3 rounded-lg bg-slate-50 border border-slate-200">
                <div className="min-w-[200px] flex-1">
                  <label className="block text-[11px] font-medium text-slate-600 mb-1">Supplier</label>
                  <SearchableSelect
                    compact
                    value={String(ledgerData.supplier.id)}
                    onChange={(val) => {
                      const nextId = Number(val);
                      if (nextId && nextId !== ledgerData.supplier.id) {
                        void openSupplierLedger(nextId);
                      }
                    }}
                    ariaLabel="Select supplier ledger"
                    placeholder="Select supplier"
                    searchPlaceholder="Search supplier..."
                    options={allSuppliers.map((sp) => ({
                      value: String(sp.id),
                      label: `${sp.supplier_code} — ${sp.company_name || sp.name}`,
                    }))}
                  />
                </div>
                <div>
                  <label className="block text-[11px] font-medium text-slate-600 mb-1">Type</label>
                  <select
                    aria-label="Filter supplier ledger by transaction type"
                    value={ledgerTypeFilter}
                    onChange={(e) => setLedgerTypeFilter(e.target.value)}
                    className="px-2.5 py-1.5 text-[12.5px] bg-white border border-slate-300 rounded-lg"
                  >
                    <option value="all">All Types</option>
                    {SUPPLIER_LEDGER_TYPES.map((t) => (
                      <option key={t} value={t}>{t}</option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className="block text-[11px] font-medium text-slate-600 mb-1">From Date</label>
                  <input type="date" aria-label="Ledger from date" value={ledgerFromDate} onChange={(e) => setLedgerFromDate(e.target.value)} className="px-2.5 py-1.5 text-[12.5px] bg-white border border-slate-300 rounded-lg" />
                </div>
                <div>
                  <label className="block text-[11px] font-medium text-slate-600 mb-1">To Date</label>
                  <input type="date" aria-label="Ledger to date" value={ledgerToDate} onChange={(e) => setLedgerToDate(e.target.value)} className="px-2.5 py-1.5 text-[12.5px] bg-white border border-slate-300 rounded-lg" />
                </div>
                {(ledgerTypeFilter !== 'all' || ledgerFromDate || ledgerToDate) && (
                  <button
                    type="button"
                    onClick={() => {
                      setLedgerTypeFilter('all');
                      setLedgerFromDate('');
                      setLedgerToDate('');
                    }}
                    className="px-2.5 py-1.5 text-[12px] font-medium text-slate-600 hover:bg-slate-200 rounded-lg cursor-pointer"
                  >
                    Clear
                  </button>
                )}
              </div>

              <div className="flex flex-wrap items-center justify-between gap-3">
                <div className="flex flex-wrap gap-4 text-[12.5px]">
                  <div>Opening: <span className="font-mono font-semibold">{formatCurrency(filteredSupplierLedger.openingBalance, currency)}</span></div>
                  <div>Purchases: <span className="font-mono font-semibold">{formatCurrency(filteredSupplierLedger.totalDebit, currency)}</span></div>
                  <div>Paid: <span className="font-mono font-semibold text-emerald-700">{formatCurrency(filteredSupplierLedger.totalCredit, currency)}</span></div>
                  <div>Closing: <span className="font-mono font-bold text-amber-700">{formatCurrency(filteredSupplierLedger.closingBalance, currency)}</span></div>
                </div>
                <div className="flex flex-wrap items-center gap-2">
                  <button
                    type="button"
                    onClick={() => {
                      if (filteredSupplierLedger.entries.length === 0) {
                        onToast(EMPTY_FILTER_MESSAGE, 'error');
                        return;
                      }
                      printDocument({
                        kind: 'supplier-ledger',
                        supplier: ledgerData.supplier,
                        ledger: filteredSupplierLedger.entries,
                        pendingPayable: filteredSupplierLedger.closingBalance,
                        settings,
                        entryTypeFilter: ledgerTypeFilter,
                        fromDate: ledgerFromDate,
                        toDate: ledgerToDate,
                        openingBalance: filteredSupplierLedger.openingBalance,
                        totalDebit: filteredSupplierLedger.totalDebit,
                        totalCredit: filteredSupplierLedger.totalCredit,
                        closingBalance: filteredSupplierLedger.closingBalance,
                      });
                    }}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 border border-slate-300 bg-white hover:bg-slate-50 text-slate-800 text-[12.5px] font-medium rounded-lg cursor-pointer"
                  >
                    <Printer className="w-3.5 h-3.5" /> Print
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      if (filteredSupplierLedger.entries.length === 0) {
                        onToast(EMPTY_FILTER_MESSAGE, 'error');
                        return;
                      }
                      exportSupplierLedgerPDF(
                        ledgerData.supplier,
                        filteredSupplierLedger.entries,
                        filteredSupplierLedger.closingBalance,
                        settings,
                        'download',
                        {
                          entryTypeFilter: ledgerTypeFilter,
                          fromDate: ledgerFromDate,
                          toDate: ledgerToDate,
                          openingBalance: filteredSupplierLedger.openingBalance,
                          totalDebit: filteredSupplierLedger.totalDebit,
                          totalCredit: filteredSupplierLedger.totalCredit,
                          closingBalance: filteredSupplierLedger.closingBalance,
                        }
                      );
                    }}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 bg-[#172554] text-white text-[12.5px] font-semibold rounded-lg cursor-pointer"
                  >
                    <Download className="w-3.5 h-3.5" /> Export PDF
                  </button>
                </div>
              </div>

              <form onSubmit={handleSupplierPayment} className="p-3.5 rounded-lg bg-slate-50 border border-slate-200 grid grid-cols-1 sm:grid-cols-5 gap-2 items-end">
                <div>
                  <label className="block text-[11px] font-medium text-slate-600 mb-1">Pay Amount *</label>
                  <input required type="number" min={1} step="0.01" value={payForm.amount} onChange={(e) => setPayForm({ ...payForm, amount: e.target.value })} className="w-full px-2.5 py-1.5 text-[12.5px] font-mono bg-white border border-slate-300 rounded-lg" />
                </div>
                <div>
                  <label className="block text-[11px] font-medium text-slate-600 mb-1">Method</label>
                  <SearchableSelect
                    compact
                    value={payForm.method}
                    onChange={(val) => setPayForm({ ...payForm, method: val })}
                    ariaLabel="Supplier payment method"
                    placeholder="Select method"
                    searchPlaceholder="Search methods..."
                    options={methodNames.map((m) => ({ value: m, label: m }))}
                  />
                </div>
                <div>
                  <label className="block text-[11px] font-medium text-slate-600 mb-1">Date</label>
                  <input type="date" value={payForm.payment_date} onChange={(e) => setPayForm({ ...payForm, payment_date: e.target.value })} className="w-full px-2.5 py-1.5 text-[12.5px] bg-white border border-slate-300 rounded-lg" />
                </div>
                <div>
                  <label className="block text-[11px] font-medium text-slate-600 mb-1">Ref #</label>
                  <input type="text" value={payForm.reference_no} onChange={(e) => setPayForm({ ...payForm, reference_no: e.target.value })} className="w-full px-2.5 py-1.5 text-[12.5px] font-mono bg-white border border-slate-300 rounded-lg" />
                </div>
                <button type="submit" className="px-3 py-1.5 bg-emerald-700 hover:bg-emerald-800 text-white text-[12.5px] font-semibold rounded-lg cursor-pointer">
                  Record Payment
                </button>
              </form>

              <div className="overflow-x-auto border border-slate-200 rounded-lg">
                <table className="w-full text-left border-collapse text-[12.5px]">
                  <thead>
                    <tr className="bg-slate-50 border-b border-slate-200 font-semibold text-slate-600">
                      <th className="py-2 px-3">Date</th>
                      <th className="py-2 px-3">Ref #</th>
                      <th className="py-2 px-3">Type</th>
                      <th className="py-2 px-3">Description</th>
                      <th className="py-2 px-3 text-right">Purchase (Dr)</th>
                      <th className="py-2 px-3 text-right">Paid (Cr)</th>
                      <th className="py-2 px-3 text-right">Balance</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {filteredSupplierLedger.entries.length === 0 ? (
                      <tr>
                        <td colSpan={7} className="py-8 px-4 text-center text-slate-500">
                          {EMPTY_FILTER_MESSAGE}
                        </td>
                      </tr>
                    ) : filteredSupplierLedger.entries.map((row, idx) => (
                      <tr key={row.id || `${row.date}-${row.entry_type}-${row.ref_number}-${idx}`}>
                        <td className="py-2 px-3 font-mono whitespace-nowrap">{formatDisplayDate(row.date, dateFormat)}</td>
                        <td className="py-2 px-3 font-mono text-[#1D4ED8]">{row.ref_number}</td>
                        <td className="py-2 px-3">{row.entry_type}</td>
                        <td className="py-2 px-3">{row.description}</td>
                        <td className="py-2 px-3 text-right font-mono">{row.debit > 0 ? formatCurrency(row.debit, currency) : '—'}</td>
                        <td className="py-2 px-3 text-right font-mono text-emerald-700">{row.credit > 0 ? formatCurrency(row.credit, currency) : '—'}</td>
                        <td className="py-2 px-3 text-right font-mono font-semibold">{formatCurrency(row.balance, currency)}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </FullPageForm>
      </div>
    );
  }

  return (
    <div className="space-y-5 max-w-[1440px] mx-auto">
      <div className={poModal ? 'hidden' : 'space-y-5'}>
      <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-4">
        <div>
          <h2 className="text-[22px] font-bold text-[#1E293B] tracking-tight">Purchases</h2>
          <p className="text-[13.5px] text-slate-500 mt-0.5">
            {purchases.length} orders · Total: <span className="font-mono font-semibold text-slate-800">{formatCurrency(poTotals.total, currency)}</span> · Paid: <span className="font-mono font-semibold text-emerald-700">{formatCurrency(poTotals.paid, currency)}</span> · Remaining: <span className="font-mono font-semibold text-amber-700">{formatCurrency(poTotals.remaining, currency)}</span>
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={() => {
              if (purchases.length === 0) {
                onToast(EMPTY_FILTER_MESSAGE, 'error');
                return;
              }
              printDocument({
                kind: 'purchases',
                purchases,
                settings,
                statusFilter: poPayStatus,
                fromDate: poFromDate,
                toDate: poToDate,
              });
            }}
            className="inline-flex items-center gap-1.5 px-3 py-2 border border-slate-300 bg-white hover:bg-slate-50 text-slate-800 text-[13px] font-medium rounded-lg cursor-pointer"
          >
            <Printer className="w-4 h-4" /> Print
          </button>
          <button
            type="button"
            onClick={() => {
              if (purchases.length === 0) {
                onToast(EMPTY_FILTER_MESSAGE, 'error');
                return;
              }
              exportPurchasesReportPDF(purchases, settings, 'download', {
                statusFilter: poPayStatus,
                fromDate: poFromDate,
                toDate: poToDate,
              });
            }}
            className="inline-flex items-center gap-1.5 px-3 py-2 border border-slate-300 bg-white hover:bg-slate-50 text-slate-800 text-[13px] font-medium rounded-lg cursor-pointer"
          >
            <Download className="w-4 h-4" /> PDF Report
          </button>
          <button type="button" onClick={openAddPurchase} className="inline-flex items-center gap-1.5 px-4 py-2 bg-[#1D4ED8] text-white text-[13px] font-semibold rounded-lg cursor-pointer w-fit">
            <Plus className="w-4 h-4" /> Record Purchase
          </button>
        </div>
      </div>

      <div className="bg-white border border-slate-200 rounded-xl p-3.5 flex flex-col xl:flex-row gap-3">
        <div className="relative flex-1">
          <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
          <input
            type="search"
            value={poSearch}
            onChange={(e) => setPoSearch(e.target.value)}
            placeholder="Search PO #, supplier, or item name..."
            className="w-full pl-9 pr-3 py-2 text-[13.5px] bg-slate-50 border border-slate-200 rounded-lg focus:outline-none focus:bg-white focus:border-[#1D4ED8]"
          />
        </div>
        <div className="flex flex-wrap items-center gap-2">
          <select
            aria-label="Filter purchases by payment status"
            value={poPayStatus}
            onChange={(e) => setPoPayStatus(e.target.value)}
            className="px-3 py-2 text-[13px] bg-white border border-slate-200 rounded-lg"
          >
            {PAYMENT_STATUS_FILTER_OPTIONS.map((opt) => (
              <option key={opt.value} value={opt.value}>{opt.label}</option>
            ))}
          </select>
          <input type="date" aria-label="From date" value={poFromDate} onChange={(e) => setPoFromDate(e.target.value)} className="px-2.5 py-2 text-[13px] border border-slate-200 rounded-lg" />
          <input type="date" aria-label="To date" value={poToDate} onChange={(e) => setPoToDate(e.target.value)} className="px-2.5 py-2 text-[13px] border border-slate-200 rounded-lg" />
          {(poSearch || poPayStatus !== 'all' || poFromDate || poToDate) && (
            <button
              type="button"
              onClick={() => {
                setPoSearch('');
                setPoPayStatus('all');
                setPoFromDate('');
                setPoToDate('');
              }}
              className="px-2.5 py-2 text-[12.5px] font-medium text-slate-600 hover:text-slate-900 hover:bg-slate-100 rounded-lg cursor-pointer"
            >
              Clear
            </button>
          )}
        </div>
      </div>

      <div className="bg-white border border-slate-200 rounded-xl overflow-hidden overflow-x-auto">
        <table className="w-full text-left border-collapse">
          <thead>
            <tr className="bg-slate-50 border-b border-slate-200 text-[12px] font-semibold text-slate-600">
              <th className="py-2.5 px-5">PO #</th>
              <th className="py-2.5 px-4">Supplier</th>
              <th className="py-2.5 px-4">Material</th>
              <th className="py-2.5 px-4 text-right">Qty × Rate</th>
              <th className="py-2.5 px-4 text-right">Total</th>
              <th className="py-2.5 px-4 text-right">Paid / Remaining</th>
              <th className="py-2.5 px-4">Date</th>
              <th className="py-2.5 px-4">Status</th>
              <th className="py-2.5 px-5 text-right">Actions</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-100 text-[13px]">
            {purchases.length === 0 ? (
              <tr>
                <td colSpan={9} className="py-10 px-5 text-center text-slate-500">
                  {EMPTY_FILTER_MESSAGE}
                </td>
              </tr>
            ) : purchasesPager.pageItems.map((pu) => {
              const puItems = normalizePurchaseItems(pu);
              const isMulti = puItems.length > 1;
              return (
                <tr key={pu.id} className="hover:bg-slate-50">
                  <td className="py-3 px-5 font-mono text-[#1D4ED8] whitespace-nowrap">{pu.purchase_number}</td>
                  <td className="py-3 px-4 font-medium text-slate-900">{pu.supplier_name}</td>
                  <td className="py-3 px-4 text-slate-700">
                    <div className="font-medium text-slate-800">{pu.item_description}</div>
                    {isMulti && (
                      <div className="text-[11.5px] text-slate-500 mt-0.5">{puItems.length} items in this purchase</div>
                    )}
                  </td>
                  <td className="py-3 px-4 text-right font-mono tabular-nums whitespace-nowrap text-[12.5px]">
                    {isMulti
                      ? `${puItems.length} items`
                      : `${puItems[0].quantity} ${puItems[0].unit} × ${formatCurrency(puItems[0].unit_cost, currency)}`}
                  </td>
                  <td className="py-3 px-4 text-right font-mono tabular-nums whitespace-nowrap font-medium">{formatCurrency(pu.total_amount, currency)}</td>
                  <td className="py-3 px-4 text-right font-mono tabular-nums whitespace-nowrap text-[12px]">
                    <div className="text-emerald-700">{formatCurrency(pu.paid_amount ?? 0, currency)}</div>
                    <div className="text-amber-700">Bal: {formatCurrency(pu.remaining_amount ?? Math.max(0, pu.total_amount - (pu.paid_amount ?? 0)), currency)}</div>
                  </td>
                  <td className="py-3 px-4 font-mono text-[12px] whitespace-nowrap">{formatDisplayDate(pu.purchase_date, dateFormat)}</td>
                  <td className="py-3 px-4"><StatusText status={pu.status} /></td>
                  <td className="py-3 px-5 text-right whitespace-nowrap">
                    <div className="inline-flex items-center gap-1">
                      <button
                        type="button"
                        onClick={() => setViewingPurchase(pu)}
                        title="View purchase details"
                        aria-label={`View purchase ${pu.purchase_number}`}
                        className="p-1.5 rounded-lg text-slate-500 hover:text-[#1D4ED8] hover:bg-blue-50 cursor-pointer"
                      >
                        <Eye className="w-4 h-4" />
                      </button>
                      <button
                        type="button"
                        onClick={() => openEditPurchase(pu)}
                        title="Edit purchase order"
                        aria-label={`Edit purchase ${pu.purchase_number}`}
                        className="p-1.5 rounded-lg text-slate-500 hover:text-[#1D4ED8] hover:bg-blue-50 cursor-pointer"
                      >
                        <Edit3 className="w-4 h-4" />
                      </button>
                      <button
                        type="button"
                        onClick={() => setDeletePoTarget(pu)}
                        title="Delete purchase order"
                        aria-label={`Delete purchase ${pu.purchase_number}`}
                        className="p-1.5 rounded-lg text-slate-500 hover:text-rose-700 hover:bg-rose-50 cursor-pointer"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </div>
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
        {purchases.length > 0 && (
          <Pagination
            page={purchasesPager.page}
            pageSize={purchasesPager.pageSize}
            totalItems={purchasesPager.totalItems}
            totalPages={purchasesPager.totalPages}
            onPageChange={purchasesPager.setPage}
            onPageSizeChange={purchasesPager.setPageSize}
            itemLabel="purchases"
          />
        )}
      </div>

      <Dialog
        open={Boolean(viewingPurchase)}
        onClose={() => setViewingPurchase(null)}
        title={viewingPurchase ? `Purchase Details — ${viewingPurchase.purchase_number}` : 'Purchase Details'}
        maxWidthClass="max-w-3xl"
      >
        {viewingPurchase && (() => {
          const items = normalizePurchaseItems(viewingPurchase);
          const subtotal = Number(
            viewingPurchase.subtotal && viewingPurchase.subtotal > 0
              ? viewingPurchase.subtotal
              : items.reduce((s, it) => s + it.line_total, 0)
          );
          const charges = Number(viewingPurchase.additional_charges ?? 0);
          const discount = Number(viewingPurchase.discount_amount ?? 0);
          const paid = Number(viewingPurchase.paid_amount ?? 0);
          const remaining = Number(
            viewingPurchase.remaining_amount ?? Math.max(0, viewingPurchase.total_amount - paid)
          );
          return (
            <div className="space-y-4">
              <div className="grid grid-cols-2 sm:grid-cols-4 gap-3 bg-slate-50 border border-slate-200 rounded-xl p-3.5 text-[12.5px]">
                <div>
                  <div className="text-slate-500">Supplier</div>
                  <div className="font-semibold text-slate-900 mt-0.5">{viewingPurchase.supplier_name || '—'}</div>
                </div>
                <div>
                  <div className="text-slate-500">Purchase Date</div>
                  <div className="font-mono font-medium text-slate-900 mt-0.5">{formatDisplayDate(viewingPurchase.purchase_date, dateFormat)}</div>
                </div>
                <div>
                  <div className="text-slate-500">Status</div>
                  <div className="mt-0.5"><StatusText status={viewingPurchase.status} /></div>
                </div>
                <div>
                  <div className="text-slate-500">Items</div>
                  <div className="font-mono font-medium text-slate-900 mt-0.5">{items.length} item(s)</div>
                </div>
              </div>

              <div className="border border-slate-200 rounded-xl overflow-hidden overflow-x-auto">
                <table className="w-full text-left border-collapse text-[13px]">
                  <thead>
                    <tr className="bg-slate-50 border-b border-slate-200 text-[12px] font-semibold text-slate-600">
                      <th className="py-2 px-3 w-10">#</th>
                      <th className="py-2 px-3">Item / Product</th>
                      <th className="py-2 px-3 text-right">Qty</th>
                      <th className="py-2 px-3">Unit</th>
                      <th className="py-2 px-3 text-right">Unit Price</th>
                      <th className="py-2 px-3 text-right">Total</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {items.map((it, idx) => (
                      <tr key={it.id ?? idx}>
                        <td className="py-2.5 px-3 text-slate-400 font-mono text-[12px]">{idx + 1}</td>
                        <td className="py-2.5 px-3 font-medium text-slate-900">{it.item_name}</td>
                        <td className="py-2.5 px-3 text-right font-mono tabular-nums">{it.quantity}</td>
                        <td className="py-2.5 px-3 text-slate-600">{it.unit}</td>
                        <td className="py-2.5 px-3 text-right font-mono tabular-nums">{formatCurrency(it.unit_cost, currency)}</td>
                        <td className="py-2.5 px-3 text-right font-mono tabular-nums font-medium text-slate-900">{formatCurrency(it.line_total, currency)}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>

              <div className="flex flex-col sm:flex-row sm:items-start justify-between gap-4">
                <div className="text-[12.5px] text-slate-600 max-w-sm">
                  {viewingPurchase.notes ? (
                    <>
                      <div className="font-semibold text-slate-700 mb-0.5">Notes</div>
                      <p>{viewingPurchase.notes}</p>
                    </>
                  ) : null}
                </div>
                <div className="w-full sm:w-72 bg-slate-50 border border-slate-200 rounded-xl p-3.5 space-y-1.5 text-[13px]">
                  <div className="flex justify-between">
                    <span className="text-slate-600">Subtotal</span>
                    <span className="font-mono tabular-nums">{formatCurrency(subtotal, currency)}</span>
                  </div>
                  {charges > 0 && (
                    <div className="flex justify-between">
                      <span className="text-slate-600">Additional Charges</span>
                      <span className="font-mono tabular-nums">+{formatCurrency(charges, currency)}</span>
                    </div>
                  )}
                  {discount > 0 && (
                    <div className="flex justify-between">
                      <span className="text-slate-600">Discount</span>
                      <span className="font-mono tabular-nums text-emerald-700">−{formatCurrency(discount, currency)}</span>
                    </div>
                  )}
                  <div className="flex justify-between pt-1.5 border-t border-slate-200 font-bold text-[#1E293B]">
                    <span>Grand Total</span>
                    <span className="font-mono tabular-nums text-[#1D4ED8]">{formatCurrency(viewingPurchase.total_amount, currency)}</span>
                  </div>
                  <div className="flex justify-between text-[12px] pt-1">
                    <span className="text-emerald-700">Paid</span>
                    <span className="font-mono tabular-nums text-emerald-700">{formatCurrency(paid, currency)}</span>
                  </div>
                  <div className="flex justify-between text-[12px]">
                    <span className="text-amber-700">Remaining</span>
                    <span className="font-mono tabular-nums text-amber-700 font-semibold">{formatCurrency(remaining, currency)}</span>
                  </div>
                </div>
              </div>

              <div className="flex justify-end gap-2 pt-3 border-t border-slate-200">
                <button
                  type="button"
                  onClick={() => {
                    const target = viewingPurchase;
                    setViewingPurchase(null);
                    openEditPurchase(target);
                  }}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 text-[13px] font-medium border border-slate-300 bg-white hover:bg-slate-50 text-slate-800 rounded-lg cursor-pointer"
                >
                  <Edit3 className="w-3.5 h-3.5" /> Edit Purchase
                </button>
                <button
                  type="button"
                  onClick={() => setViewingPurchase(null)}
                  className="px-4 py-2 text-[13px] font-semibold bg-[#1D4ED8] hover:bg-[#1E40AF] text-white rounded-lg cursor-pointer"
                >
                  Close
                </button>
              </div>
            </div>
          );
        })()}
      </Dialog>

      </div>

      <FullPageForm
        open={poModal}
        onClose={() => { setPoModal(false); setEditingPurchase(null); }}
        title={editingPurchase ? `Edit Purchase ${editingPurchase.purchase_number}` : 'Record Material Purchase'}
        description="Record multi-item supplier purchases, charges, discounts, and payments."
        backLabel="Back to Purchases"
        submitLabel={editingPurchase ? 'Update Purchase' : 'Save Purchase'}
        saving={savingPo}
        onSubmit={handleSavePurchase}
        maxWidthClass="max-w-[1280px]"
      >
        <div className="space-y-4">
          <datalist id="purchase-unit-suggestions">
            {activeUnitNames.map((u) => (
              <option key={u} value={u} />
            ))}
          </datalist>

          <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
            <div className="sm:col-span-1">
              <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Supplier *</label>
              <SearchableSelect
                required
                disabled={editPoHasLinkedPayments}
                value={poForm.supplier_id}
                onChange={(val) => setPoForm({ ...poForm, supplier_id: val })}
                ariaLabel="Supplier"
                placeholder={suppliers.length === 0 ? 'No suppliers yet' : 'Select supplier'}
                searchPlaceholder="Search supplier name, code, phone..."
                emptyMessage="No suppliers found"
                options={suppliers.map((s) => ({
                  value: String(s.id),
                  label: `${s.supplier_code} — ${s.company_name || s.name}`,
                  sublabel: [s.name && s.company_name ? s.name : '', s.phone].filter(Boolean).join(' · ') || undefined,
                  keywords: `${s.supplier_code} ${s.company_name || ''} ${s.name || ''} ${s.phone || ''}`,
                }))}
              />
              {suppliers.length === 0 && (
                <p className="text-[11.5px] text-amber-700 mt-1">Add a supplier first in the <strong>Suppliers</strong> tab.</p>
              )}
              {editPoHasLinkedPayments && (
                <p className="text-[11.5px] text-slate-500 mt-1">Supplier is locked because payment record(s) are linked to this purchase order.</p>
              )}
            </div>
            <div>
              <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Date *</label>
              <input required type="date" value={poForm.purchase_date} onChange={(e) => setPoForm({ ...poForm, purchase_date: e.target.value })} className="w-full px-3 py-2 text-[13px] border border-slate-300 rounded-lg" />
            </div>
            <div>
              <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Status</label>
              <SearchableSelect
                value={poForm.status}
                onChange={(val) => setPoForm({ ...poForm, status: val as Purchase['status'] })}
                ariaLabel="Purchase status"
                placeholder="Select status"
                searchPlaceholder="Search status..."
                options={[
                  { value: 'Received', label: 'Received' },
                  { value: 'Ordered', label: 'Ordered' },
                  { value: 'Pending', label: 'Pending' },
                  ...(editingPurchase && !editPoHasLinkedPayments
                    ? [{ value: 'Cancelled', label: 'Cancelled' }]
                    : []),
                ]}
              />
            </div>
          </div>

          <div className="border border-slate-200 rounded-xl overflow-hidden">
            <div className="flex items-center justify-between px-3.5 py-2.5 bg-slate-50 border-b border-slate-200">
              <div className="text-[12.5px] font-semibold text-slate-800">
                Purchase Items <span className="text-slate-500 font-normal">({poForm.items.length})</span>
              </div>
              <button
                type="button"
                onClick={addPurchaseItemRow}
                className="inline-flex items-center gap-1 px-2.5 py-1.5 text-[12px] font-semibold text-[#1D4ED8] bg-white border border-blue-200 hover:bg-blue-50 rounded-lg cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" /> Add Item
              </button>
            </div>
            <div className="hidden md:grid md:grid-cols-[minmax(0,1fr)_88px_88px_124px_120px_40px] gap-2 items-center px-3 py-2 border-b border-slate-200 bg-white text-[11.5px] font-semibold text-slate-600">
              <div>Item / Product Name *</div>
              <div>Quantity *</div>
              <div>Unit</div>
              <div>Purchase Price *</div>
              <div className="text-right">Total Price</div>
              <div />
            </div>
            <div className="divide-y divide-slate-100 bg-white">
              {poForm.items.map((row, idx) => {
                const lineTotal = calculatePurchaseItemTotal(
                  Number(row.quantity) || 0,
                  Number(row.unit_cost) || 0
                );
                return (
                  <div
                    key={row.rowKey}
                    className="grid grid-cols-2 md:grid-cols-[minmax(0,1fr)_88px_88px_124px_120px_40px] gap-2 items-center px-3 py-2.5"
                  >
                    <div className="col-span-2 md:col-span-1">
                      <label className="md:hidden block text-[11px] font-medium text-slate-500 mb-1">
                        Item #{idx + 1} Name *
                      </label>
                      <input
                        required
                        type="text"
                        aria-label={`Item name row ${idx + 1}`}
                        value={row.item_name}
                        onChange={(e) => updatePurchaseItemRow(row.rowKey, 'item_name', e.target.value)}
                        placeholder="e.g. Paper, Ink, Plates..."
                        className="w-full px-2.5 py-1.5 text-[13px] border border-slate-300 rounded-lg"
                      />
                    </div>
                    <div>
                      <label className="md:hidden block text-[11px] font-medium text-slate-500 mb-1">Quantity *</label>
                      <input
                        required
                        type="number"
                        min={0.01}
                        step="any"
                        aria-label={`Quantity row ${idx + 1}`}
                        value={row.quantity}
                        onChange={(e) => updatePurchaseItemRow(row.rowKey, 'quantity', e.target.value)}
                        className="w-full px-2.5 py-1.5 text-[13px] font-mono border border-slate-300 rounded-lg"
                      />
                    </div>
                    <div>
                      <label className="md:hidden block text-[11px] font-medium text-slate-500 mb-1">Unit</label>
                      <input
                        type="text"
                        list="purchase-unit-suggestions"
                        aria-label={`Unit row ${idx + 1}`}
                        value={row.unit}
                        onChange={(e) => updatePurchaseItemRow(row.rowKey, 'unit', e.target.value)}
                        placeholder="pcs"
                        className="w-full px-2.5 py-1.5 text-[13px] border border-slate-300 rounded-lg"
                      />
                    </div>
                    <div>
                      <label className="md:hidden block text-[11px] font-medium text-slate-500 mb-1">Purchase Price *</label>
                      <input
                        required
                        type="number"
                        min={0}
                        step="0.01"
                        aria-label={`Purchase price row ${idx + 1}`}
                        value={row.unit_cost}
                        onChange={(e) => updatePurchaseItemRow(row.rowKey, 'unit_cost', e.target.value)}
                        placeholder="0.00"
                        className="w-full px-2.5 py-1.5 text-[13px] font-mono border border-slate-300 rounded-lg"
                      />
                    </div>
                    <div className="flex flex-col md:items-end justify-center">
                      <span className="md:hidden text-[11px] font-medium text-slate-500 mb-1">Total Price</span>
                      <div className="font-mono tabular-nums text-[13px] font-semibold text-slate-800 whitespace-nowrap py-1.5 md:py-0">
                        {formatCurrency(lineTotal, currency)}
                      </div>
                    </div>
                    <div className="col-span-2 md:col-span-1 flex justify-end md:justify-center">
                      <button
                        type="button"
                        onClick={() => removePurchaseItemRow(row.rowKey)}
                        disabled={poForm.items.length <= 1}
                        title={poForm.items.length <= 1 ? 'At least one item is required' : 'Remove item row'}
                        aria-label={`Remove item row ${idx + 1}`}
                        className="inline-flex items-center gap-1 p-1.5 rounded-lg text-[12px] text-slate-400 hover:text-rose-700 hover:bg-rose-50 disabled:opacity-30 disabled:hover:bg-transparent disabled:hover:text-slate-400 cursor-pointer disabled:cursor-not-allowed"
                      >
                        <Trash2 className="w-4 h-4" />
                        <span className="md:hidden">Remove</span>
                      </button>
                    </div>
                  </div>
                );
              })}
            </div>
          </div>

          <div className="grid grid-cols-1 lg:grid-cols-12 gap-4 items-start">
            <div className="lg:col-span-7 space-y-3">
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Additional Charges ({currency})</label>
                  <input
                    type="number"
                    min={0}
                    step="0.01"
                    value={poForm.additional_charges}
                    onChange={(e) => setPoForm({ ...poForm, additional_charges: e.target.value })}
                    className="w-full px-3 py-2 text-[13px] font-mono border border-slate-300 rounded-lg"
                  />
                </div>
                <div>
                  <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Discount ({currency})</label>
                  <input
                    type="number"
                    min={0}
                    step="0.01"
                    value={poForm.discount_amount}
                    onChange={(e) => setPoForm({ ...poForm, discount_amount: e.target.value })}
                    className="w-full px-3 py-2 text-[13px] font-mono border border-slate-300 rounded-lg"
                  />
                </div>
                {editingPurchase ? (
                  <div className="sm:col-span-2">
                    <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Already Paid</label>
                    <div className="w-full px-3 py-2 text-[13px] font-mono bg-slate-100 border border-slate-200 rounded-lg text-emerald-700 font-semibold">
                      {formatCurrency(editPoPaid, currency)}
                    </div>
                  </div>
                ) : (
                  <>
                    <div>
                      <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Initial Paid ({currency})</label>
                      <input type="number" min={0} step="0.01" value={poForm.paid_amount} onChange={(e) => setPoForm({ ...poForm, paid_amount: e.target.value })} className="w-full px-3 py-2 text-[13px] font-mono border border-slate-300 rounded-lg" />
                    </div>
                    <div>
                      <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Payment Method</label>
                      <SearchableSelect
                        value={poForm.payment_method}
                        onChange={(val) => setPoForm({ ...poForm, payment_method: val })}
                        ariaLabel="Purchase payment method"
                        placeholder="Select method"
                        searchPlaceholder="Search methods..."
                        options={methodNames.map((m) => ({ value: m, label: m }))}
                      />
                    </div>
                  </>
                )}
              </div>
              <div>
                <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Notes</label>
                <input type="text" value={poForm.notes} onChange={(e) => setPoForm({ ...poForm, notes: e.target.value })} placeholder="Optional delivery, bill #, or reference notes" className="w-full px-3 py-2 text-[13px] border border-slate-300 rounded-lg" />
              </div>
              {editingPurchase && (
                <p className="text-[11.5px] text-slate-500">
                  Supplier payments are managed separately from the supplier ledger to prevent duplicate transactions. Remaining balance updates automatically on save.
                </p>
              )}
            </div>

            <div className="lg:col-span-5 bg-slate-50 border border-slate-200 rounded-xl p-4 space-y-2 text-[13px]">
              <div className="flex justify-between">
                <span className="text-slate-600">Subtotal</span>
                <span className="font-mono tabular-nums font-medium">{formatCurrency(editPoTotals.subtotal, currency)}</span>
              </div>
              <div className="flex justify-between">
                <span className="text-slate-600">Additional Charges</span>
                <span className="font-mono tabular-nums">{formatCurrency(editPoTotals.additionalCharges, currency)}</span>
              </div>
              <div className="flex justify-between">
                <span className="text-slate-600">Discount</span>
                <span className="font-mono tabular-nums text-emerald-700">
                  {editPoTotals.discountAmount > 0 ? '−' : ''}{formatCurrency(editPoTotals.discountAmount, currency)}
                </span>
              </div>
              <div className="flex justify-between pt-2 border-t border-slate-200 text-[14.5px] font-bold text-[#1E293B]">
                <span>Grand Total</span>
                <span className="font-mono tabular-nums text-[#1D4ED8]">{formatCurrency(editPoTotal, currency)}</span>
              </div>
              {editingPurchase && (
                <div className="flex justify-between text-[12.5px] pt-1">
                  <span className="text-amber-700">Remaining Balance</span>
                  <span className="font-mono tabular-nums font-semibold text-amber-700">{formatCurrency(editPoRemaining, currency)}</span>
                </div>
              )}
            </div>
          </div>

        </div>
      </FullPageForm>

      <ConfirmDialog
        open={Boolean(deletePoTarget)}
        onClose={() => setDeletePoTarget(null)}
        onConfirm={() => {
          if (deletePoHasLinks) {
            setDeletePoTarget(null);
            return;
          }
          void handleDeletePurchase();
        }}
        title={deletePoHasLinks ? 'Cannot Delete Purchase' : 'Delete Purchase Order'}
        description={deletePoTarget ? `${deletePoTarget.purchase_number} · ${deletePoTarget.supplier_name || ''}` : undefined}
        message={
          deletePoTarget
            ? deletePoHasLinks
              ? `Purchase ${deletePoTarget.purchase_number} has ${deletePoTarget.linked_payments_count ?? 0} linked supplier payment(s) totaling ${formatCurrency(deletePoTarget.paid_amount ?? 0, currency)}. Linked payment history must be preserved to keep supplier balances accurate.`
              : `Delete purchase order "${deletePoTarget.item_description}" (${formatCurrency(deletePoTarget.total_amount, currency)})? The supplier's pending balance will recalculate immediately. This action cannot be undone.`
            : ''
        }
        confirmLabel={deletePoHasLinks ? 'Got It' : 'Delete Purchase'}
        tone={deletePoHasLinks ? 'warning' : 'danger'}
        loading={deletingPo}
      />

      <BulkEditModal
        open={bulkSupEditOpen}
        onClose={() => setBulkSupEditOpen(false)}
        title="Bulk Edit Supplier Accounts"
        selectedCount={supSelection.selectedCount}
        itemLabel="supplier account(s)"
        fields={supplierBulkFields}
        onApply={handleBulkEditSuppliers}
      />

      <BulkDeleteDialog
        open={bulkSupDeleteOpen}
        onClose={() => setBulkSupDeleteOpen(false)}
        onConfirm={() => void handleBulkDeleteSuppliers()}
        title="Delete Selected Suppliers"
        selectedCount={supSelection.selectedCount}
        itemLabel="supplier account(s)"
        sampleLabels={suppliers.filter((s) => supSelection.isSelected(s.id)).map((s) => `${s.supplier_code} — ${s.company_name || s.name}`)}
        protectionNote="Suppliers with linked purchase orders or supplier payments are automatically protected and skipped."
        loading={bulkSupDeleting}
      />
    </div>
  );
}

/* ==================== EMPLOYEES & SALARIES VIEW ==================== */
export function EmployeesView({
  mode,
  settings,
  onToast,
  openAddTrigger = 0,
  canViewSalaries = true,
  canManageAttendance = false,
}: {
  mode: 'employees' | 'salaries';
  settings: Partial<CompanySettings>;
  onToast: (m: string, t?: 'success' | 'error') => void;
  openAddTrigger?: number;
  canViewSalaries?: boolean;
  canManageAttendance?: boolean;
}) {
  const currency = settings.currency || 'PKR';
  const dateFormat = settings.date_format || 'DD MMM YYYY';
  const defaultSchedule = useMemo(
    () => extractAttendanceSettings(settings as Record<string, string | undefined>),
    [settings]
  );
  const canOpenHistory = canViewSalaries || canManageAttendance;
  const [employees, setEmployees] = useState<Employee[]>([]);
  const [salaries, setSalaries] = useState<SalaryPayment[]>([]);
  const salariesPager = usePagination(salaries, 25);
  const [methods, setMethods] = useState<PaymentMethodConfig[]>([]);
  const [search, setSearch] = useState('');
  const [salSearch, setSalSearch] = useState('');
  const [salPayStatus, setSalPayStatus] = useState('all');
  const [salFromDate, setSalFromDate] = useState('');
  const [salToDate, setSalToDate] = useState('');

  const [empOpen, setEmpOpen] = useState(false);
  const [editingEmp, setEditingEmp] = useState<Employee | null>(null);
  const [form, setForm] = useState({
    full_name: '', designation: '', department: 'Production', phone: '', address: '',
    monthly_salary: '50000', salary_type: 'Monthly' as 'Monthly' | 'Daily' | 'Contract',
    emergency_contact: '', notes: '', joining_date: new Date().toISOString().slice(0, 10), is_active: 1,
    custom_schedule_enabled: false,
    shift_start_time: defaultSchedule.officeStart,
    shift_end_time: defaultSchedule.officeEnd,
    break_duration_minutes: String(defaultSchedule.breakMinutes),
    grace_period_minutes: String(defaultSchedule.graceMinutes),
    standard_working_hours: String(defaultSchedule.standardHours),
  });

  const currentMonthKey = toMonthKey();
  const [histOpen, setHistOpen] = useState(false);
  const [histTab, setHistTab] = useState<'attendance' | 'payroll'>('attendance');
  const [histMonth, setHistMonth] = useState(currentMonthKey);
  const [histLoading, setHistLoading] = useState(false);
  const [histData, setHistData] = useState<{
    employee: Employee;
    salaries: SalaryPayment[];
    attendance_month?: string;
    attendance_summary?: AttendanceMonthSummary;
    attendance_records?: AttendanceRecord[];
  } | null>(null);

  const currentMonthLabel = monthKeyToLabel(currentMonthKey);
  const [salOpen, setSalOpen] = useState(false);
  const [editingSal, setEditingSal] = useState<SalaryPayment | null>(null);
  const [salPreview, setSalPreview] = useState<AttendanceSalaryPreview | null>(null);
  const [loadingSalPreview, setLoadingSalPreview] = useState(false);
  const [savingSal, setSavingSal] = useState(false);
  const [salForm, setSalForm] = useState({
    employee_id: '',
    month_key: currentMonthKey,
    month_label: currentMonthLabel,
    salary_type: 'Monthly' as 'Monthly' | 'Daily' | 'Contract',
    working_days: '30',
    base_salary: '50000',
    advance_amount: '0',
    deductions: '0',
    bonus: '0',
    manual_adjustment: '0',
    adjustment_reason: '',
    amount: '50000',
    payment_date: new Date().toISOString().slice(0, 10),
    payment_method: 'Bank Transfer',
    notes: '',
  });

  async function loadSalaries() {
    if (!canViewSalaries) return;
    const params = new URLSearchParams();
    if (salSearch.trim()) params.set('search', salSearch.trim());
    if (salPayStatus !== 'all') params.set('payment_status', salPayStatus);
    if (salFromDate) params.set('from', salFromDate);
    if (salToDate) params.set('to', salToDate);
    const sRes = await apiFetch<{ salaries: SalaryPayment[] }>(`/api/salaries?${params.toString()}`);
    setSalaries(sRes.salaries);
  }

  async function load() {
    const [eRes, mRes] = await Promise.all([
      apiFetch<{ employees: Employee[] }>('/api/employees'),
      apiFetch<{ methods: PaymentMethodConfig[] }>('/api/payment-methods'),
    ]);
    setEmployees(eRes.employees);
    setMethods(mRes.methods.filter((m) => m.is_active !== 0));
    if (eRes.employees.length > 0 && !salForm.employee_id) {
      const first = eRes.employees[0];
      setSalForm((p) => ({
        ...p,
        employee_id: String(first.id),
        salary_type: (first.salary_type || 'Monthly') as 'Monthly' | 'Daily' | 'Contract',
        base_salary: String(first.monthly_salary),
        amount: String(first.monthly_salary),
      }));
    }
    await loadSalaries();
  }

  useEffect(() => { void load(); /* eslint-disable-next-line react-hooks/exhaustive-deps */ }, [canViewSalaries]);
  useEffect(() => {
    if (!canViewSalaries) return;
    const t = setTimeout(() => void loadSalaries(), 150);
    return () => clearTimeout(t);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [salSearch, salPayStatus, salFromDate, salToDate]);
  useEffect(() => { if (openAddTrigger > 0 && mode === 'employees') openAddEmp(); }, [openAddTrigger, mode]);

  // Fetch live attendance-based payroll preview whenever salary form inputs change
  useEffect(() => {
    if (!salOpen || !canViewSalaries || !salForm.employee_id || !salForm.month_key) {
      return;
    }
    let cancelled = false;
    const wd = Math.max(1, Math.min(31, Math.floor(Number(salForm.working_days) || 30)));
    setLoadingSalPreview(true);
    const t = setTimeout(() => {
      apiFetch<AttendanceSalaryPreview>(
        `/api/attendance/salary-preview?employee_id=${encodeURIComponent(salForm.employee_id)}&month=${encodeURIComponent(salForm.month_key)}&working_days=${wd}`
      )
        .then((res) => {
          if (!cancelled) setSalPreview(res);
        })
        .catch(() => {
          if (!cancelled) setSalPreview(null);
        })
        .finally(() => {
          if (!cancelled) setLoadingSalPreview(false);
        });
    }, 150);
    return () => {
      cancelled = true;
      clearTimeout(t);
    };
  }, [salOpen, canViewSalaries, salForm.employee_id, salForm.month_key, salForm.working_days]);

  const filteredEmployees = useMemo(() => {
    const q = search.trim().toLowerCase();
    if (!q) return employees;
    return employees.filter(
      (e) =>
        e.full_name.toLowerCase().includes(q) ||
        e.employee_code.toLowerCase().includes(q) ||
        e.designation.toLowerCase().includes(q) ||
        e.department.toLowerCase().includes(q) ||
        (e.phone || '').toLowerCase().includes(q)
    );
  }, [employees, search]);

  const allEmployeeIds = useMemo(() => filteredEmployees.map((e) => e.id), [filteredEmployees]);
  const empSelection = useBulkSelection(allEmployeeIds);
  const [bulkEmpEditOpen, setBulkEmpEditOpen] = useState(false);
  const [bulkEmpDeleteOpen, setBulkEmpDeleteOpen] = useState(false);
  const [bulkEmpDeleting, setBulkEmpDeleting] = useState(false);

  const allSalaryIds = useMemo(() => salaries.map((s) => s.id), [salaries]);
  const pageSalaryIds = useMemo(() => salariesPager.pageItems.map((s) => s.id), [salariesPager.pageItems]);
  const salSelection = useBulkSelection(allSalaryIds);
  const [bulkSalEditOpen, setBulkSalEditOpen] = useState(false);
  const [bulkSalDeleteOpen, setBulkSalDeleteOpen] = useState(false);
  const [bulkSalDeleting, setBulkSalDeleting] = useState(false);

  const employeeBulkFields = useMemo<BulkEditFieldConfig[]>(
    () => [
      {
        key: 'department',
        label: 'Department',
        type: 'text',
        placeholder: 'e.g. Production, Design, Accounts',
      },
      {
        key: 'designation',
        label: 'Designation',
        type: 'text',
        placeholder: 'e.g. Press Operator, Helper',
      },
      {
        key: 'salary_type',
        label: 'Salary Type',
        type: 'select',
        options: [
          { value: 'Monthly', label: 'Monthly' },
          { value: 'Daily', label: 'Daily' },
          { value: 'Contract', label: 'Contract' },
        ],
      },
      {
        key: 'is_active',
        label: 'Employment Status',
        type: 'status-toggle',
      },
      {
        key: 'notes',
        label: 'Notes',
        type: 'textarea',
        placeholder: 'Enter note to append or replace',
        supportsAppendMode: true,
      },
    ],
    []
  );

  const salaryBulkFields = useMemo<BulkEditFieldConfig[]>(
    () => [
      {
        key: 'payment_method',
        label: 'Payment Method',
        type: 'select',
        options: (methods.length > 0 ? methods.map((m) => m.name) : ['Bank Transfer', 'Cash', 'Cheque', 'Online']).map(
          (name) => ({ value: name, label: name })
        ),
      },
      {
        key: 'payment_date',
        label: 'Payment Date',
        type: 'date',
      },
      {
        key: 'notes',
        label: 'Payroll Notes',
        type: 'textarea',
        placeholder: 'Enter note to append or replace',
        supportsAppendMode: true,
      },
    ],
    [methods]
  );

  async function handleBulkEditEmployees(updates: Record<string, string | number | null>) {
    const res = await apiFetch<BulkActionResult>('/api/bulk/employees/edit', {
      method: 'POST',
      body: JSON.stringify({ ids: empSelection.selectedIdList, updates }),
    });
    const summary = summarizeBulkResult('updated', res, 'employee(s)');
    onToast(summary.message, 'success');
    empSelection.clear();
    await load();
  }

  async function handleBulkDeleteEmployees() {
    setBulkEmpDeleting(true);
    try {
      const res = await apiFetch<BulkActionResult>('/api/bulk/employees/delete', {
        method: 'POST',
        body: JSON.stringify({ ids: empSelection.selectedIdList }),
      });
      const summary = summarizeBulkResult('deleted', res, 'employee(s)');
      onToast(summary.message, (res.deleted ?? 0) > 0 ? 'success' : 'error');
      setBulkEmpDeleteOpen(false);
      empSelection.clear();
      await load();
    } catch (err) {
      onToast(err instanceof Error ? err.message : 'Bulk delete failed.', 'error');
    } finally {
      setBulkEmpDeleting(false);
    }
  }

  function handleExportSelectedEmployees() {
    const rows = filteredEmployees
      .filter((e) => empSelection.isSelected(e.id))
      .map((e) => ({
        Code: e.employee_code,
        Name: e.full_name,
        Designation: e.designation,
        Department: e.department,
        Phone: e.phone || '',
        'Salary Type': e.salary_type,
        Salary: e.monthly_salary,
        'Joining Date': e.joining_date,
        Status: e.is_active === 1 ? 'Active' : 'Inactive',
      }));
    if (rows.length === 0) return;
    exportRowsToExcel(rows, 'Selected Employees', 'USPrintings_Selected_Employees');
    onToast(`Exported ${rows.length} selected employee(s) to Excel.`, 'success');
  }

  async function handleBulkEditSalaries(updates: Record<string, string | number | null>) {
    const res = await apiFetch<BulkActionResult>('/api/bulk/salaries/edit', {
      method: 'POST',
      body: JSON.stringify({ ids: salSelection.selectedIdList, updates }),
    });
    const summary = summarizeBulkResult('updated', res, 'salary record(s)');
    onToast(summary.message, 'success');
    salSelection.clear();
    await loadSalaries();
  }

  async function handleBulkDeleteSalaries() {
    setBulkSalDeleting(true);
    try {
      const res = await apiFetch<BulkActionResult>('/api/bulk/salaries/delete', {
        method: 'POST',
        body: JSON.stringify({ ids: salSelection.selectedIdList }),
      });
      const summary = summarizeBulkResult('deleted', res, 'salary record(s)');
      onToast(summary.message, (res.deleted ?? 0) > 0 ? 'success' : 'error');
      setBulkSalDeleteOpen(false);
      salSelection.clear();
      await loadSalaries();
    } catch (err) {
      onToast(err instanceof Error ? err.message : 'Bulk delete failed.', 'error');
    } finally {
      setBulkSalDeleting(false);
    }
  }

  function handleExportSelectedSalaries() {
    const rows = salaries
      .filter((s) => salSelection.isSelected(s.id))
      .map((s) => ({
        Employee: s.employee_name || '',
        Designation: s.designation || '',
        Month: s.month_label,
        Type: s.salary_type || 'Monthly',
        'Base Salary': s.base_salary,
        'Att. Deduction': s.attendance_deduction ?? 0,
        Bonus: s.bonus ?? 0,
        Paid: s.amount,
        Remaining: s.remaining_salary ?? 0,
        Method: s.payment_method,
        Status: s.status || 'Paid',
        'Payment Date': s.payment_date,
      }));
    if (rows.length === 0) return;
    exportRowsToExcel(rows, 'Selected Salaries', 'USPrintings_Selected_Salaries');
    onToast(`Exported ${rows.length} selected salary record(s) to Excel.`, 'success');
  }

  function openAddEmp() {
    setEditingEmp(null);
    setForm({
      full_name: '', designation: '', department: 'Production', phone: '', address: '',
      monthly_salary: '50000', salary_type: 'Monthly', emergency_contact: '', notes: '',
      joining_date: new Date().toISOString().slice(0, 10), is_active: 1,
      custom_schedule_enabled: false,
      shift_start_time: defaultSchedule.officeStart,
      shift_end_time: defaultSchedule.officeEnd,
      break_duration_minutes: String(defaultSchedule.breakMinutes),
      grace_period_minutes: String(defaultSchedule.graceMinutes),
      standard_working_hours: String(defaultSchedule.standardHours),
    });
    setEmpOpen(true);
  }

  function openEditEmp(emp: Employee) {
    setEditingEmp(emp);
    const resolved = resolveEmployeeDutySchedule(emp, defaultSchedule);
    setForm({
      full_name: emp.full_name,
      designation: emp.designation,
      department: emp.department,
      phone: emp.phone || '',
      address: emp.address || '',
      monthly_salary: String(emp.monthly_salary),
      salary_type: emp.salary_type || 'Monthly',
      emergency_contact: emp.emergency_contact || '',
      notes: emp.notes || '',
      joining_date: emp.joining_date,
      is_active: emp.is_active,
      custom_schedule_enabled: resolved.isCustom,
      shift_start_time: resolved.officeStart,
      shift_end_time: resolved.officeEnd,
      break_duration_minutes: String(resolved.breakMinutes),
      grace_period_minutes: String(resolved.graceMinutes),
      standard_working_hours: String(resolved.standardHours),
    });
    setEmpOpen(true);
  }

  async function handleSaveEmp(e: FormEvent) {
    e.preventDefault();
    try {
      const payload = {
        ...form,
        monthly_salary: Number(form.monthly_salary),
        custom_schedule_enabled: form.custom_schedule_enabled,
        shift_start_time: form.custom_schedule_enabled ? form.shift_start_time : '',
        shift_end_time: form.custom_schedule_enabled ? form.shift_end_time : '',
        break_duration_minutes: form.custom_schedule_enabled ? Math.max(0, Number(form.break_duration_minutes) || 0) : null,
        grace_period_minutes: form.custom_schedule_enabled ? Math.max(0, Number(form.grace_period_minutes) || 0) : null,
        standard_working_hours: form.custom_schedule_enabled ? Math.max(1, Number(form.standard_working_hours) || 8) : null,
      };
      if (editingEmp) {
        await apiFetch(`/api/employees/${editingEmp.id}`, { method: 'PUT', body: JSON.stringify(payload) });
        onToast('Employee updated.', 'success');
      } else {
        await apiFetch('/api/employees', { method: 'POST', body: JSON.stringify(payload) });
        onToast('Employee added.', 'success');
      }
      setEmpOpen(false);
      await load();
    } catch (err) {
      onToast(err instanceof Error ? err.message : 'Failed to save employee', 'error');
    }
  }

  async function fetchEmployeeHistory(empId: number, monthKey: string) {
    setHistLoading(true);
    try {
      const res = await apiFetch<{
        employee: Employee;
        salaries: SalaryPayment[];
        attendance_month?: string;
        attendance_summary?: AttendanceMonthSummary;
        attendance_records?: AttendanceRecord[];
      }>(`/api/employees/${empId}/history?month=${encodeURIComponent(monthKey)}`);
      setHistData(res);
    } catch (err) {
      onToast(err instanceof Error ? err.message : 'Unable to load employee history', 'error');
    } finally {
      setHistLoading(false);
    }
  }

  async function openHistory(emp: Employee) {
    if (!canOpenHistory) {
      onToast('History requires attendance or payroll permission.', 'error');
      return;
    }
    setHistTab('attendance');
    setHistMonth(currentMonthKey);
    setHistOpen(true);
    await fetchEmployeeHistory(emp.id, currentMonthKey);
  }

  function openNewSalary() {
    setEditingSal(null);
    const emp = employees[0];
    setSalPreview(null);
    setSalForm({
      employee_id: emp ? String(emp.id) : '',
      month_key: currentMonthKey,
      month_label: currentMonthLabel,
      salary_type: (emp?.salary_type || 'Monthly') as 'Monthly' | 'Daily' | 'Contract',
      working_days: '30',
      base_salary: String(emp?.monthly_salary || 0),
      advance_amount: '0',
      deductions: '0',
      bonus: '0',
      manual_adjustment: '0',
      adjustment_reason: '',
      amount: String(emp?.monthly_salary || 0),
      payment_date: new Date().toISOString().slice(0, 10),
      payment_method: methodNames[0] || 'Bank Transfer',
      notes: '',
    });
    setSalOpen(true);
  }

  function openEditSalary(s: SalaryPayment) {
    setEditingSal(s);
    const mk = s.month_key || monthLabelToKey(s.month_label) || currentMonthKey;
    setSalPreview(null);
    setSalForm({
      employee_id: String(s.employee_id),
      month_key: mk,
      month_label: s.month_label || monthKeyToLabel(mk),
      salary_type: (s.salary_type || 'Monthly') as 'Monthly' | 'Daily' | 'Contract',
      working_days: String(s.working_days || 30),
      base_salary: String(s.base_salary || s.amount || 0),
      advance_amount: String(s.advance_amount || 0),
      deductions: String(s.deductions || 0),
      bonus: String(s.bonus || 0),
      manual_adjustment: String(s.manual_adjustment || 0),
      adjustment_reason: s.adjustment_reason || '',
      amount: String(s.amount || 0),
      payment_date: s.payment_date || new Date().toISOString().slice(0, 10),
      payment_method: s.payment_method || methodNames[0] || 'Bank Transfer',
      notes: s.notes || '',
    });
    setSalOpen(true);
  }

  const salaryCalc = useMemo(() => {
    const hasPreview = Boolean(salPreview && salPreview.employee_id === Number(salForm.employee_id));
    if (hasPreview && salPreview) {
      return calculateAttendanceSalary({
        salaryType: salForm.salary_type,
        baseRate: Number(salForm.base_salary) || 0,
        workingDays: Number(salForm.working_days) || 30,
        presentDays: salPreview.summary.presentDays,
        absentDays: salPreview.summary.absentDays,
        halfDays: salPreview.summary.halfDays,
        paidLeaveDays: salPreview.summary.paidLeaveDays,
        unpaidLeaveDays: salPreview.summary.unpaidLeaveDays,
        holidayDays: salPreview.summary.holidayDays,
        bonus: Number(salForm.bonus) || 0,
        advanceAmount: Number(salForm.advance_amount) || 0,
        deductions: Number(salForm.deductions) || 0,
        manualAdjustment: Number(salForm.manual_adjustment) || 0,
        paidAmount: Number(salForm.amount) || 0,
      });
    }
    const basic = calculateSalaryTotals({
      baseSalary: Number(salForm.base_salary) || 0,
      bonus: (Number(salForm.bonus) || 0) + (Number(salForm.manual_adjustment) || 0),
      advanceAmount: Number(salForm.advance_amount) || 0,
      deductions: Number(salForm.deductions) || 0,
      paidAmount: Number(salForm.amount) || 0,
    });
    return {
      salaryType: salForm.salary_type,
      dailyRate: salForm.salary_type === 'Daily' ? Number(salForm.base_salary) || 0 : (Number(salForm.base_salary) || 0) / Math.max(1, Number(salForm.working_days) || 30),
      effectivePaidDays: 0,
      unpaidDayUnits: 0,
      attendanceDeduction: 0,
      earnedPayable: Number(salForm.base_salary) || 0,
      netPayable: basic.netPayable,
      remainingSalary: basic.remainingSalary,
      status: basic.status,
    };
  }, [salPreview, salForm]);

  async function handleSaveSalary(e: FormEvent) {
    e.preventDefault();
    setSavingSal(true);
    try {
      const payload = {
        employee_id: Number(salForm.employee_id),
        month_key: salForm.month_key,
        month_label: salForm.month_label.trim() || monthKeyToLabel(salForm.month_key),
        salary_type: salForm.salary_type,
        working_days: Math.max(1, Math.min(31, Math.floor(Number(salForm.working_days) || 30))),
        base_salary: Number(salForm.base_salary) || 0,
        advance_amount: Number(salForm.advance_amount) || 0,
        deductions: Number(salForm.deductions) || 0,
        bonus: Number(salForm.bonus) || 0,
        manual_adjustment: Number(salForm.manual_adjustment) || 0,
        adjustment_reason: salForm.adjustment_reason.trim(),
        recalculate_from_attendance: true,
        amount: Number(salForm.amount) || 0,
        payment_date: salForm.payment_date,
        payment_method: salForm.payment_method,
        notes: salForm.notes.trim(),
      };
      if (editingSal) {
        await apiFetch(`/api/salaries/${editingSal.id}`, {
          method: 'PUT',
          body: JSON.stringify(payload),
        });
        onToast('Salary record updated with attendance & adjustments.', 'success');
      } else {
        await apiFetch('/api/salaries', {
          method: 'POST',
          body: JSON.stringify(payload),
        });
        onToast('Salary payment recorded.', 'success');
      }
      setSalOpen(false);
      setEditingSal(null);
      await load();
    } catch (err) {
      onToast(err instanceof Error ? err.message : 'Failed to save salary', 'error');
    } finally {
      setSavingSal(false);
    }
  }

  const methodNames = methods.length > 0 ? methods.map((m) => m.name) : ['Bank Transfer', 'Cash', 'JazzCash', 'Easypaisa', 'Cheque'];

  if (mode === 'salaries') {
    if (!canViewSalaries) {
      return (
        <div className="max-w-[1440px] mx-auto bg-white border border-slate-200 rounded-xl p-10 text-center">
          <Wallet className="w-8 h-8 text-slate-400 mx-auto mb-2" />
          <h2 className="text-[18px] font-semibold text-slate-900">Restricted Payroll Access</h2>
          <p className="text-[13.5px] text-slate-500 mt-1">Only authorized Administrators and Accountants can access Salary Management.</p>
        </div>
      );
    }
    const salPaidTotal = salaries.reduce((sum, r) => sum + Number(r.amount || 0), 0);
    const salRemTotal = salaries.reduce((sum, r) => sum + Number(r.remaining_salary || 0), 0);
    const salAttDedTotal = salaries.reduce((sum, r) => sum + Number(r.attendance_deduction || 0), 0);
    return (
      <div className="space-y-5 max-w-[1440px] mx-auto">
        <div className={salOpen ? 'hidden' : 'space-y-5'}>
        <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-4">
          <div>
            <h2 className="text-[22px] font-bold text-[#1E293B] tracking-tight">Salary Management</h2>
            <p className="text-[13.5px] text-slate-500 mt-0.5">
              {salaries.length} records · Att. Ded: <span className="font-mono font-semibold text-rose-700">{formatCurrency(salAttDedTotal, currency)}</span> · Paid: <span className="font-mono font-semibold text-emerald-700">{formatCurrency(salPaidTotal, currency)}</span> · Remaining: <span className="font-mono font-semibold text-amber-700">{formatCurrency(salRemTotal, currency)}</span>
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => {
                if (salaries.length === 0) {
                  onToast(EMPTY_FILTER_MESSAGE, 'error');
                  return;
                }
                printDocument({
                  kind: 'salaries-report',
                  salaries,
                  settings,
                  statusFilter: salPayStatus,
                  fromDate: salFromDate,
                  toDate: salToDate,
                });
              }}
              className="inline-flex items-center gap-1.5 px-3 py-2 border border-slate-300 bg-white hover:bg-slate-50 text-slate-800 text-[13px] font-medium rounded-lg cursor-pointer"
            >
              <Printer className="w-4 h-4" /> Print
            </button>
            <button
              type="button"
              onClick={() => {
                if (salaries.length === 0) {
                  onToast(EMPTY_FILTER_MESSAGE, 'error');
                  return;
                }
                exportSalariesReportPDF(salaries, settings, {
                  statusFilter: salPayStatus,
                  fromDate: salFromDate,
                  toDate: salToDate,
                });
              }}
              className="inline-flex items-center gap-1.5 px-3 py-2 border border-slate-300 bg-white hover:bg-slate-50 text-slate-800 text-[13px] font-medium rounded-lg cursor-pointer"
            >
              <Download className="w-4 h-4" /> PDF Report
            </button>
            <button type="button" onClick={openNewSalary} className="inline-flex items-center gap-1.5 px-4 py-2 bg-[#1D4ED8] hover:bg-[#1E40AF] text-white text-[13px] font-semibold rounded-lg cursor-pointer w-fit">
              <Plus className="w-4 h-4" /> Record Salary
            </button>
          </div>
        </div>

        <div className="bg-white border border-slate-200 rounded-xl p-3.5 flex flex-col xl:flex-row gap-3">
          <div className="relative flex-1">
            <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="search"
              value={salSearch}
              onChange={(e) => setSalSearch(e.target.value)}
              placeholder="Search employee name, code, designation, or month..."
              className="w-full pl-9 pr-3 py-2 text-[13.5px] bg-slate-50 border border-slate-200 rounded-lg focus:outline-none focus:bg-white focus:border-[#1D4ED8]"
            />
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <select
              aria-label="Filter salaries by payment status"
              value={salPayStatus}
              onChange={(e) => setSalPayStatus(e.target.value)}
              className="px-3 py-2 text-[13px] bg-white border border-slate-200 rounded-lg"
            >
              {PAYMENT_STATUS_FILTER_OPTIONS.map((opt) => (
                <option key={opt.value} value={opt.value}>{opt.label}</option>
              ))}
            </select>
            <input type="date" aria-label="From date" value={salFromDate} onChange={(e) => setSalFromDate(e.target.value)} className="px-2.5 py-2 text-[13px] border border-slate-200 rounded-lg" />
            <input type="date" aria-label="To date" value={salToDate} onChange={(e) => setSalToDate(e.target.value)} className="px-2.5 py-2 text-[13px] border border-slate-200 rounded-lg" />
            {(salSearch || salPayStatus !== 'all' || salFromDate || salToDate) && (
              <button
                type="button"
                onClick={() => {
                  setSalSearch('');
                  setSalPayStatus('all');
                  setSalFromDate('');
                  setSalToDate('');
                }}
                className="px-2.5 py-2 text-[12.5px] font-medium text-slate-600 hover:text-slate-900 hover:bg-slate-100 rounded-lg cursor-pointer"
              >
                Clear
              </button>
            )}
          </div>
        </div>

        <BulkActionBar
          selectedCount={salSelection.selectedCount}
          totalFilteredCount={salaries.length}
          itemLabel="salary record(s)"
          onSelectAllFiltered={() => salSelection.selectAll(allSalaryIds)}
          onClear={salSelection.clear}
          onBulkEdit={() => setBulkSalEditOpen(true)}
          onExportSelected={handleExportSelectedSalaries}
          onBulkDelete={() => setBulkSalDeleteOpen(true)}
        />

        <div className="bg-white border border-slate-200 rounded-xl overflow-hidden overflow-x-auto">
          <table className="w-full text-left border-collapse">
            <thead>
              <tr className="bg-slate-50 border-b border-slate-200 text-[12px] font-semibold text-slate-600">
                <th className="py-2.5 pl-4 pr-2 w-10">
                  <BulkCheckbox
                    checked={salSelection.pageAllSelected(pageSalaryIds)}
                    indeterminate={salSelection.pageSomeSelected(pageSalaryIds)}
                    onChange={() => salSelection.togglePage(pageSalaryIds)}
                    ariaLabel="Select all salary records on this page"
                  />
                </th>
                <th className="py-2.5 px-3">Employee</th>
                <th className="py-2.5 px-3">Month / Type</th>
                <th className="py-2.5 px-3">Attendance</th>
                <th className="py-2.5 px-3 text-right">Rate / Base</th>
                <th className="py-2.5 px-3 text-right">Att. Ded</th>
                <th className="py-2.5 px-3 text-right">Bonus</th>
                <th className="py-2.5 px-3 text-right">Manual Adj</th>
                <th className="py-2.5 px-3 text-right">Adv / Other</th>
                <th className="py-2.5 px-3 text-right">Paid</th>
                <th className="py-2.5 px-3 text-right">Remaining</th>
                <th className="py-2.5 px-3">Status</th>
                <th className="py-2.5 px-4 text-right">Actions</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-[12.5px]">
              {salaries.length === 0 ? (
                <tr>
                  <td colSpan={13} className="py-10 px-5 text-center text-slate-500">
                    {EMPTY_FILTER_MESSAGE}
                  </td>
                </tr>
              ) : salariesPager.pageItems.map((s) => {
                const hasAtt =
                  Number(s.present_days || 0) +
                    Number(s.absent_days || 0) +
                    Number(s.half_days || 0) +
                    Number(s.paid_leave_days || 0) +
                    Number(s.unpaid_leave_days || 0) +
                    Number(s.holiday_days || 0) >
                    0;
                const manualAdj = Number(s.manual_adjustment || 0);
                return (
                <tr
                  key={s.id}
                  className={`hover:bg-slate-50 ${salSelection.isSelected(s.id) ? 'bg-blue-50/60 dark:bg-blue-500/10' : ''}`}
                >
                  <td className="py-3 pl-4 pr-2 w-10">
                    <BulkCheckbox
                      checked={salSelection.isSelected(s.id)}
                      onChange={() => salSelection.toggleOne(s.id)}
                      ariaLabel={`Select salary record ${s.employee_name} ${s.month_label}`}
                    />
                  </td>
                  <td className="py-3 px-3">
                    <div className="font-medium text-slate-900">{s.employee_name}</div>
                    <div className="text-[11px] text-slate-500">{s.designation}</div>
                  </td>
                  <td className="py-3 px-3 whitespace-nowrap">
                    <div className="font-medium text-slate-800">{s.month_label}</div>
                    <div className="text-[11px] text-[#1D4ED8] font-medium">{s.salary_type || 'Monthly'}</div>
                  </td>
                  <td className="py-3 px-3 whitespace-nowrap font-mono text-[11.5px]">
                    {hasAtt ? (
                      <span title={`Present: ${s.present_days || 0}, Absent: ${s.absent_days || 0}, Half: ${s.half_days || 0}, Paid Leave: ${s.paid_leave_days || 0}, Unpaid: ${s.unpaid_leave_days || 0}, Holiday: ${s.holiday_days || 0}`}>
                        <span className="text-emerald-700 font-semibold">{s.present_days || 0}P</span>
                        {' · '}
                        <span className="text-rose-700 font-semibold">{s.absent_days || 0}A</span>
                        {' · '}
                        <span className="text-orange-600">{s.half_days || 0}H</span>
                        {Number(s.unpaid_leave_days || 0) > 0 && (
                          <span className="text-amber-700"> · {s.unpaid_leave_days}UL</span>
                        )}
                      </span>
                    ) : (
                      <span className="text-slate-400 font-sans">Not synced</span>
                    )}
                  </td>
                  <td className="py-3 px-3 text-right font-mono">{formatCurrency(s.base_salary || s.amount, currency)}</td>
                  <td className="py-3 px-3 text-right font-mono text-rose-700 font-medium">
                    {Number(s.attendance_deduction || 0) > 0 ? `−${formatCurrency(s.attendance_deduction || 0, currency)}` : '—'}
                  </td>
                  <td className="py-3 px-3 text-right font-mono text-emerald-700">{formatCurrency(s.bonus || 0, currency)}</td>
                  <td className={`py-3 px-3 text-right font-mono font-medium ${manualAdj > 0 ? 'text-emerald-700' : manualAdj < 0 ? 'text-rose-700' : 'text-slate-400'}`} title={s.adjustment_reason || undefined}>
                    {manualAdj === 0 ? '—' : `${manualAdj > 0 ? '+' : '−'}${formatCurrency(Math.abs(manualAdj), currency)}`}
                  </td>
                  <td className="py-3 px-3 text-right font-mono text-rose-700">{formatCurrency((s.advance_amount || 0) + (s.deductions || 0), currency)}</td>
                  <td className="py-3 px-3 text-right font-mono font-semibold">{formatCurrency(s.amount, currency)}</td>
                  <td className="py-3 px-3 text-right font-mono text-amber-700">{formatCurrency(s.remaining_salary || 0, currency)}</td>
                  <td className="py-3 px-3"><StatusText status={s.status} /></td>
                  <td className="py-3 px-4 text-right whitespace-nowrap">
                    <div className="inline-flex items-center gap-1">
                      <button
                        type="button"
                        onClick={() => openEditSalary(s)}
                        title="Edit / Manual Salary Adjustment"
                        aria-label={`Edit salary for ${s.employee_name}`}
                        className="p-1.5 rounded-lg text-slate-500 hover:text-[#1D4ED8] hover:bg-blue-50 cursor-pointer"
                      >
                        <Edit3 className="w-3.5 h-3.5" />
                      </button>
                      <button
                        type="button"
                        onClick={() => printDocument({ kind: 'salary-slip', salary: s, settings })}
                        className="inline-flex items-center gap-1 px-2 py-1 text-[11.5px] font-medium border border-slate-200 hover:bg-slate-100 rounded-md cursor-pointer"
                      >
                        <Printer className="w-3.5 h-3.5" /> Print
                      </button>
                      <button
                        type="button"
                        onClick={() => exportSalarySlipPDF(s, settings)}
                        className="inline-flex items-center gap-1 px-2 py-1 text-[11.5px] font-medium border border-slate-200 hover:bg-slate-100 rounded-md cursor-pointer"
                      >
                        <Download className="w-3.5 h-3.5" /> PDF
                      </button>
                    </div>
                  </td>
                </tr>
              );})}
            </tbody>
          </table>
          {salaries.length > 0 && (
            <Pagination
              page={salariesPager.page}
              pageSize={salariesPager.pageSize}
              totalItems={salariesPager.totalItems}
              totalPages={salariesPager.totalPages}
              onPageChange={salariesPager.setPage}
              onPageSizeChange={salariesPager.setPageSize}
              itemLabel="salary records"
            />
          )}
        </div>

        </div>

        <FullPageForm
          open={salOpen}
          onClose={() => { setSalOpen(false); setEditingSal(null); }}
          title={editingSal ? `Edit Salary & Adjustment — ${editingSal.employee_name || ''}` : 'Disburse Salary (Attendance Integrated)'}
          description="Automatically calculates attendance deductions, payable wages for monthly or daily-wage staff, and authorized manual adjustments."
          backLabel="Back to Salaries"
          submitLabel={editingSal ? 'Update Salary' : 'Record Salary'}
          saving={savingSal}
          onSubmit={handleSaveSalary}
          maxWidthClass="max-w-4xl"
        >
          <div className="space-y-4">
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
              <div className="sm:col-span-2">
                <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Employee *</label>
                <SearchableSelect
                  required
                  disabled={Boolean(editingSal)}
                  value={salForm.employee_id}
                  onChange={(id) => {
                    const emp = employees.find((x) => String(x.id) === id);
                    setSalForm({
                      ...salForm,
                      employee_id: id,
                      salary_type: (emp?.salary_type || 'Monthly') as 'Monthly' | 'Daily' | 'Contract',
                      base_salary: String(emp?.monthly_salary || 0),
                    });
                  }}
                  ariaLabel="Employee"
                  placeholder={employees.length === 0 ? 'No employees yet' : 'Select employee'}
                  searchPlaceholder="Search employee name, code, phone..."
                  emptyMessage="No employees found"
                  options={employees.map((e) => ({
                    value: String(e.id),
                    label: `${e.employee_code} — ${e.full_name}`,
                    sublabel: [e.designation, e.salary_type || 'Monthly', e.phone].filter(Boolean).join(' · ') || undefined,
                    keywords: `${e.employee_code} ${e.full_name} ${e.designation || ''} ${e.phone || ''}`,
                  }))}
                />
                {employees.length === 0 && (
                  <p className="text-[11.5px] text-amber-700 mt-1">Add an employee first in the <strong>Employees</strong> tab.</p>
                )}
              </div>
              <div>
                <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Salary Month *</label>
                <input
                  required
                  type="month"
                  value={salForm.month_key}
                  onChange={(e) => {
                    const mk = e.target.value;
                    if (!mk) return;
                    setSalForm({ ...salForm, month_key: mk, month_label: monthKeyToLabel(mk) });
                  }}
                  className="w-full px-3 py-2 text-[13px] border border-slate-300 rounded-lg"
                />
              </div>
            </div>

            {/* Live Attendance Integration Summary Banner */}
            <div className="p-3.5 rounded-xl bg-blue-50/70 border border-blue-200 space-y-2.5">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="flex items-center gap-2 text-[13px] font-semibold text-[#172554]">
                  <CalendarCheck2 className="w-4 h-4 text-[#1D4ED8]" />
                  Attendance Summary — {monthKeyToLabel(salForm.month_key)}
                </div>
                <span className="text-[11.5px] font-medium text-[#1D4ED8]">
                  {loadingSalPreview ? 'Syncing attendance...' : salPreview ? `${salPreview.summary.totalMarked} of ${salPreview.summary.daysInMonth} days marked` : 'No attendance data'}
                </span>
              </div>
              {salPreview && (
                <div className="space-y-2">
                  <div className="grid grid-cols-3 sm:grid-cols-7 gap-2 text-center text-[12px]">
                    <div className="bg-white rounded-lg border border-blue-100 py-1.5 px-2">
                      <div className="text-slate-500 text-[10.5px]">Present</div>
                      <div className="font-mono font-bold text-emerald-700">{salPreview.summary.presentDays}</div>
                    </div>
                    <div className="bg-white rounded-lg border border-blue-100 py-1.5 px-2">
                      <div className="text-slate-500 text-[10.5px]">Absent</div>
                      <div className="font-mono font-bold text-rose-700">{salPreview.summary.absentDays}</div>
                    </div>
                    <div className="bg-white rounded-lg border border-blue-100 py-1.5 px-2">
                      <div className="text-slate-500 text-[10.5px]">Half Day</div>
                      <div className="font-mono font-bold text-orange-600">{salPreview.summary.halfDays}</div>
                    </div>
                    <div className="bg-white rounded-lg border border-blue-100 py-1.5 px-2">
                      <div className="text-slate-500 text-[10.5px]">Paid Leave</div>
                      <div className="font-mono font-bold text-[#1D4ED8]">{salPreview.summary.paidLeaveDays}</div>
                    </div>
                    <div className="bg-white rounded-lg border border-blue-100 py-1.5 px-2">
                      <div className="text-slate-500 text-[10.5px]">Unpaid</div>
                      <div className="font-mono font-bold text-amber-700">{salPreview.summary.unpaidLeaveDays}</div>
                    </div>
                    <div className="bg-white rounded-lg border border-blue-100 py-1.5 px-2">
                      <div className="text-slate-500 text-[10.5px]">Holiday</div>
                      <div className="font-mono font-bold text-slate-600">{salPreview.summary.holidayDays}</div>
                    </div>
                    <div className="bg-white rounded-lg border border-blue-200 py-1.5 px-2">
                      <div className="text-slate-500 text-[10.5px]">Paid Days</div>
                      <div className="font-mono font-bold text-[#172554]">{salaryCalc.effectivePaidDays}</div>
                    </div>
                  </div>
                  <div className="flex flex-wrap items-center gap-x-4 gap-y-1 text-[11.5px] text-slate-600 px-1">
                    <span>Total Working Hours: <strong className="font-mono text-[#172554]">{formatMinutesDuration(salPreview.summary.totalWorkMinutes)}</strong></span>
                    <span>Late Days: <strong className="font-mono text-amber-700">{salPreview.summary.lateDays || 0}</strong></span>
                    <span>Overtime: <strong className="font-mono text-[#1D4ED8]">{formatMinutesDuration(salPreview.summary.totalOvertimeMinutes)}</strong></span>
                  </div>
                </div>
              )}
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
              <div>
                <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Salary Type</label>
                <select
                  value={salForm.salary_type}
                  onChange={(e) => setSalForm({ ...salForm, salary_type: e.target.value as 'Monthly' | 'Daily' | 'Contract' })}
                  className="w-full px-3 py-2 text-[13px] bg-white border border-slate-300 rounded-lg"
                >
                  <option value="Monthly">Monthly Salary</option>
                  <option value="Daily">Daily Wage</option>
                  <option value="Contract">Contract</option>
                </select>
              </div>
              <div>
                <label className="block text-[12.5px] font-medium text-slate-700 mb-1">
                  {salForm.salary_type === 'Daily' ? `Daily Wage Rate (${currency}) *` : `Monthly Base Salary (${currency}) *`}
                </label>
                <input required type="number" min={0} step="0.01" value={salForm.base_salary} onChange={(e) => setSalForm({ ...salForm, base_salary: e.target.value })} className="w-full px-3 py-2 text-[13px] font-mono border border-slate-300 rounded-lg" />
              </div>
              <div>
                <label className="block text-[12.5px] font-medium text-slate-700 mb-1">
                  {salForm.salary_type === 'Daily' ? 'Daily Rate Basis' : 'Working Days / Month'}
                </label>
                {salForm.salary_type === 'Daily' ? (
                  <div className="w-full px-3 py-2 text-[13px] font-mono bg-slate-100 border border-slate-200 rounded-lg text-slate-700">
                    {formatCurrency(salaryCalc.dailyRate, currency)} / day
                  </div>
                ) : (
                  <input type="number" min={1} max={31} value={salForm.working_days} onChange={(e) => setSalForm({ ...salForm, working_days: e.target.value })} className="w-full px-3 py-2 text-[13px] font-mono border border-slate-300 rounded-lg" />
                )}
              </div>

              <div>
                <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Attendance Deduction (Auto)</label>
                <div className="w-full px-3 py-2 text-[13px] font-mono font-semibold bg-rose-50 border border-rose-200 rounded-lg text-rose-700">
                  −{formatCurrency(salaryCalc.attendanceDeduction, currency)}
                </div>
                <p className="text-[11px] text-slate-500 mt-0.5">
                  {salForm.salary_type === 'Daily'
                    ? `${salaryCalc.unpaidDayUnits} unpaid day(s) unearned`
                    : `${salaryCalc.unpaidDayUnits} day(s) × ${formatCurrency(salaryCalc.dailyRate, currency)}`}
                </p>
              </div>
              <div>
                <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Bonus / Allowance</label>
                <input type="number" min={0} step="0.01" value={salForm.bonus} onChange={(e) => setSalForm({ ...salForm, bonus: e.target.value })} className="w-full px-3 py-2 text-[13px] font-mono border border-slate-300 rounded-lg" />
              </div>
              <div>
                <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Advance Adjusted</label>
                <input type="number" min={0} step="0.01" value={salForm.advance_amount} onChange={(e) => setSalForm({ ...salForm, advance_amount: e.target.value })} className="w-full px-3 py-2 text-[13px] font-mono border border-slate-300 rounded-lg" />
              </div>

              <div>
                <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Other Deductions</label>
                <input type="number" min={0} step="0.01" value={salForm.deductions} onChange={(e) => setSalForm({ ...salForm, deductions: e.target.value })} className="w-full px-3 py-2 text-[13px] font-mono border border-slate-300 rounded-lg" />
              </div>
              <div>
                <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Manual Adjustment (+/−)</label>
                <input type="number" step="0.01" value={salForm.manual_adjustment} onChange={(e) => setSalForm({ ...salForm, manual_adjustment: e.target.value })} placeholder="0 (use − for reduction)" className="w-full px-3 py-2 text-[13px] font-mono border border-slate-300 rounded-lg" />
              </div>
              <div>
                <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Adjustment Reason</label>
                <input type="text" value={salForm.adjustment_reason} onChange={(e) => setSalForm({ ...salForm, adjustment_reason: e.target.value })} placeholder="e.g. Overtime, fine waiver" className="w-full px-3 py-2 text-[13px] border border-slate-300 rounded-lg" />
              </div>

              <div>
                <div className="flex items-center justify-between mb-1">
                  <label className="block text-[12.5px] font-medium text-slate-700">Amount Paid Now *</label>
                  <button
                    type="button"
                    onClick={() => setSalForm({ ...salForm, amount: String(salaryCalc.netPayable) })}
                    className="text-[11px] font-semibold text-[#1D4ED8] hover:underline cursor-pointer"
                  >
                    Fill Net Payable
                  </button>
                </div>
                <input required type="number" min={0} step="0.01" value={salForm.amount} onChange={(e) => setSalForm({ ...salForm, amount: e.target.value })} className="w-full px-3 py-2 text-[13px] font-mono border border-slate-300 rounded-lg" />
              </div>
              <div>
                <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Payment Method</label>
                <SearchableSelect
                  value={salForm.payment_method}
                  onChange={(val) => setSalForm({ ...salForm, payment_method: val })}
                  ariaLabel="Salary payment method"
                  placeholder="Select method"
                  searchPlaceholder="Search methods..."
                  options={methodNames.map((m) => ({ value: m, label: m }))}
                />
              </div>
              <div>
                <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Payment Date</label>
                <input type="date" value={salForm.payment_date} onChange={(e) => setSalForm({ ...salForm, payment_date: e.target.value })} className="w-full px-3 py-2 text-[13px] border border-slate-300 rounded-lg" />
              </div>
              <div className="sm:col-span-3">
                <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Notes</label>
                <input type="text" value={salForm.notes} onChange={(e) => setSalForm({ ...salForm, notes: e.target.value })} className="w-full px-3 py-2 text-[13px] border border-slate-300 rounded-lg" />
              </div>
            </div>

            <div className="p-4 rounded-xl bg-slate-50 border border-slate-200 grid grid-cols-2 sm:grid-cols-5 gap-3 text-[12.5px]">
              <div>
                <div className="text-slate-500">Earned (After Att.)</div>
                <div className="font-mono font-semibold text-slate-900 mt-0.5">{formatCurrency(salaryCalc.earnedPayable, currency)}</div>
              </div>
              <div>
                <div className="text-slate-500">Attendance Ded.</div>
                <div className="font-mono font-semibold text-rose-700 mt-0.5">−{formatCurrency(salaryCalc.attendanceDeduction, currency)}</div>
              </div>
              <div>
                <div className="text-slate-500">Bonus / Manual Adj</div>
                <div className="font-mono font-semibold text-emerald-700 mt-0.5">
                  {formatCurrency((Number(salForm.bonus) || 0) + (Number(salForm.manual_adjustment) || 0), currency)}
                </div>
              </div>
              <div>
                <div className="text-slate-500">Net Payable</div>
                <div className="font-mono font-bold text-[#1D4ED8] text-[14px] mt-0.5">{formatCurrency(salaryCalc.netPayable, currency)}</div>
              </div>
              <div>
                <div className="text-slate-500">Remaining</div>
                <div className="font-mono font-bold text-amber-700 text-[14px] mt-0.5">{formatCurrency(salaryCalc.remainingSalary, currency)}</div>
              </div>
            </div>
          </div>
        </FullPageForm>
      </div>
    );
  }

  return (
    <div className="space-y-5 max-w-[1440px] mx-auto">
      <div className={empOpen ? 'hidden' : 'space-y-5'}>
      <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-4">
        <div>
          <h2 className="text-[22px] font-bold text-[#1E293B] tracking-tight">Employees</h2>
          <p className="text-[13.5px] text-slate-500 mt-0.5">{employees.length} press operators, designers &amp; office staff</p>
        </div>
        <button type="button" onClick={openAddEmp} className="inline-flex items-center gap-1.5 px-4 py-2 bg-[#1D4ED8] text-white text-[13px] font-semibold rounded-lg cursor-pointer w-fit">
          <Plus className="w-4 h-4" /> Add Employee
        </button>
      </div>

      <div className="bg-white border border-slate-200 rounded-xl p-3.5">
        <div className="relative">
          <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
          <input
            type="search"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Search employees by ID, name, designation, department, or phone..."
            className="w-full pl-9 pr-3 py-2 text-[13.5px] bg-slate-50 border border-slate-200 rounded-lg focus:outline-none focus:bg-white focus:border-[#1D4ED8]"
          />
        </div>
      </div>

      <BulkActionBar
        selectedCount={empSelection.selectedCount}
        totalFilteredCount={filteredEmployees.length}
        itemLabel="employee(s)"
        onSelectAllFiltered={() => empSelection.selectAll(allEmployeeIds)}
        onClear={empSelection.clear}
        onBulkEdit={() => setBulkEmpEditOpen(true)}
        onExportSelected={handleExportSelectedEmployees}
        onBulkDelete={() => setBulkEmpDeleteOpen(true)}
      />

      <div className="bg-white border border-slate-200 rounded-xl overflow-hidden overflow-x-auto">
        <table className="w-full text-left border-collapse">
          <thead>
            <tr className="bg-slate-50 border-b border-slate-200 text-[12px] font-semibold text-slate-600">
              <th className="py-2.5 pl-4 pr-2 w-10">
                <BulkCheckbox
                  checked={empSelection.pageAllSelected(allEmployeeIds)}
                  indeterminate={empSelection.pageSomeSelected(allEmployeeIds)}
                  onChange={() => empSelection.togglePage(allEmployeeIds)}
                  ariaLabel="Select all employees"
                />
              </th>
              <th className="py-2.5 px-3">Code</th>
              <th className="py-2.5 px-4">Full Name</th>
              <th className="py-2.5 px-4">Designation</th>
              <th className="py-2.5 px-4">Department</th>
              <th className="py-2.5 px-4">Phone</th>
              <th className="py-2.5 px-4 text-right">Salary ({currency})</th>
              <th className="py-2.5 px-4">Status</th>
              <th className="py-2.5 px-5 text-right">Actions</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-100 text-[13px]">
            {filteredEmployees.length === 0 ? (
              <tr>
                <td colSpan={9} className="py-10 px-5 text-center text-slate-500">
                  No employees found. Click <strong>Add Employee</strong> above to add your press staff.
                </td>
              </tr>
            ) : filteredEmployees.map((emp) => (
              <tr
                key={emp.id}
                className={`hover:bg-slate-50 ${empSelection.isSelected(emp.id) ? 'bg-blue-50/60 dark:bg-blue-500/10' : ''}`}
              >
                <td className="py-3 pl-4 pr-2 w-10">
                  <BulkCheckbox
                    checked={empSelection.isSelected(emp.id)}
                    onChange={() => empSelection.toggleOne(emp.id)}
                    ariaLabel={`Select employee ${emp.full_name}`}
                  />
                </td>
                <td className="py-3 px-3 font-mono text-[#1D4ED8] whitespace-nowrap">{emp.employee_code}</td>
                <td className="py-3 px-4 font-medium text-slate-900">{emp.full_name}</td>
                <td className="py-3 px-4 text-slate-700">{emp.designation}</td>
                <td className="py-3 px-4 text-slate-600">{emp.department}</td>
                <td className="py-3 px-4 font-mono text-[12px]">{emp.phone || '—'}</td>
                <td className="py-3 px-4 text-right font-mono tabular-nums font-medium">
                  {formatCurrency(emp.monthly_salary, currency)}
                  <span className="ml-1 text-[11px] font-sans text-slate-500">
                    /{emp.salary_type === 'Daily' ? 'day' : emp.salary_type === 'Contract' ? 'contract' : 'mo'}
                  </span>
                </td>
                <td className="py-3 px-4"><StatusText status={emp.is_active === 1 ? 'Active' : 'Inactive'} /></td>
                <td className="py-3 px-5 text-right whitespace-nowrap">
                  <div className="inline-flex items-center gap-1">
                    {canOpenHistory && (
                      <button type="button" onClick={() => void openHistory(emp)} title="Profile & Attendance History" aria-label={`Profile and attendance history for ${emp.full_name}`} className="p-1.5 rounded-lg text-slate-500 hover:text-[#1D4ED8] hover:bg-blue-50 cursor-pointer">
                        <History className="w-4 h-4" />
                      </button>
                    )}
                    <button type="button" onClick={() => openEditEmp(emp)} title="Edit Employee" aria-label={`Edit employee ${emp.full_name}`} className="p-1.5 rounded-lg text-slate-500 hover:text-[#1D4ED8] hover:bg-blue-50 cursor-pointer">
                      <Edit3 className="w-4 h-4" />
                    </button>
                  </div>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      </div>

      <FullPageForm
        open={empOpen}
        onClose={() => setEmpOpen(false)}
        title={editingEmp ? `Edit ${editingEmp.full_name}` : 'Add Employee'}
        description="Manage employee profile, salary terms, contact info, and active status."
        backLabel="Back to Employees"
        submitLabel="Save Employee"
        onSubmit={handleSaveEmp}
        maxWidthClass="max-w-3xl"
      >
        <div className="space-y-3.5">
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <div className="sm:col-span-2">
              <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Full Name *</label>
              <input required type="text" value={form.full_name} onChange={(e) => setForm({ ...form, full_name: e.target.value })} className="w-full px-3 py-2 text-[13px] border border-slate-300 rounded-lg" />
            </div>
            <div>
              <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Designation *</label>
              <input required type="text" value={form.designation} onChange={(e) => setForm({ ...form, designation: e.target.value })} className="w-full px-3 py-2 text-[13px] border border-slate-300 rounded-lg" />
            </div>
            <div>
              <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Department</label>
              <input type="text" value={form.department} onChange={(e) => setForm({ ...form, department: e.target.value })} className="w-full px-3 py-2 text-[13px] border border-slate-300 rounded-lg" />
            </div>
            <div>
              <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Phone</label>
              <input type="text" value={form.phone} onChange={(e) => setForm({ ...form, phone: e.target.value })} className="w-full px-3 py-2 text-[13px] font-mono border border-slate-300 rounded-lg" />
            </div>
            <div>
              <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Emergency Contact</label>
              <input type="text" value={form.emergency_contact} onChange={(e) => setForm({ ...form, emergency_contact: e.target.value })} className="w-full px-3 py-2 text-[13px] font-mono border border-slate-300 rounded-lg" />
            </div>
            <div>
              <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Salary ({currency}) *</label>
              <input required type="number" min={0} value={form.monthly_salary} onChange={(e) => setForm({ ...form, monthly_salary: e.target.value })} className="w-full px-3 py-2 text-[13px] font-mono border border-slate-300 rounded-lg" />
            </div>
            <div>
              <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Salary Type</label>
              <SearchableSelect
                value={form.salary_type}
                onChange={(val) => setForm({ ...form, salary_type: val as 'Monthly' | 'Daily' | 'Contract' })}
                ariaLabel="Salary type"
                placeholder="Select salary type"
                searchPlaceholder="Search salary type..."
                options={[
                  { value: 'Monthly', label: 'Monthly' },
                  { value: 'Daily', label: 'Daily' },
                  { value: 'Contract', label: 'Contract' },
                ]}
              />
            </div>
            <div>
              <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Joining Date</label>
              <input type="date" value={form.joining_date} onChange={(e) => setForm({ ...form, joining_date: e.target.value })} className="w-full px-3 py-2 text-[13px] border border-slate-300 rounded-lg" />
            </div>
            <div>
              <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Status</label>
              <SearchableSelect
                value={String(form.is_active)}
                onChange={(val) => setForm({ ...form, is_active: Number(val) })}
                ariaLabel="Employee status"
                placeholder="Select status"
                searchPlaceholder="Search status..."
                options={[
                  { value: '1', label: 'Active' },
                  { value: '0', label: 'Inactive' },
                ]}
              />
            </div>
            <div className="col-span-2">
              <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Address</label>
              <input type="text" value={form.address} onChange={(e) => setForm({ ...form, address: e.target.value })} className="w-full px-3 py-2 text-[13px] border border-slate-300 rounded-lg" />
            </div>
            <div className="col-span-2">
              <label className="block text-[12.5px] font-medium text-slate-700 mb-1">Notes</label>
              <input type="text" value={form.notes} onChange={(e) => setForm({ ...form, notes: e.target.value })} className="w-full px-3 py-2 text-[13px] border border-slate-300 rounded-lg" />
            </div>

            {/* Optional Custom Duty Schedule */}
            <div className="col-span-2 pt-3 mt-1 border-t border-slate-200 space-y-3">
              <label className="flex items-start gap-2.5 cursor-pointer">
                <input
                  type="checkbox"
                  checked={form.custom_schedule_enabled}
                  onChange={(e) => setForm({ ...form, custom_schedule_enabled: e.target.checked })}
                  className="mt-0.5 w-4 h-4 accent-[#1D4ED8]"
                />
                <div className="text-[12.5px]">
                  <span className="font-semibold text-slate-900 block">Override Duty Timings for this Employee</span>
                  <span className="text-slate-500">
                    Leave unchecked to use company defaults ({formatTime12Hour(defaultSchedule.officeStart)} – {formatTime12Hour(defaultSchedule.officeEnd)}, {defaultSchedule.graceMinutes}m grace, {defaultSchedule.standardHours}h).
                  </span>
                </div>
              </label>

              {form.custom_schedule_enabled && (
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 p-3.5 rounded-lg bg-slate-50 border border-slate-200">
                  <div>
                    <label className="block text-[12px] font-medium text-slate-700 mb-1">Shift Start Time (AM/PM)</label>
                    <TimePicker12Hour
                      value={form.shift_start_time}
                      onChange={(val) => setForm({ ...form, shift_start_time: val || defaultSchedule.officeStart })}
                      ariaLabel="Employee custom start time"
                      defaultHour="09"
                      defaultMinute="00"
                      defaultPeriod="AM"
                    />
                  </div>
                  <div>
                    <label className="block text-[12px] font-medium text-slate-700 mb-1">Shift End Time (AM/PM)</label>
                    <TimePicker12Hour
                      value={form.shift_end_time}
                      onChange={(val) => setForm({ ...form, shift_end_time: val || defaultSchedule.officeEnd })}
                      ariaLabel="Employee custom end time"
                      defaultHour="05"
                      defaultMinute="00"
                      defaultPeriod="PM"
                    />
                  </div>
                  <div className="grid grid-cols-3 gap-2 sm:col-span-2">
                    <div>
                      <label className="block text-[12px] font-medium text-slate-700 mb-1">Break (min)</label>
                      <input type="number" min={0} max={480} value={form.break_duration_minutes} onChange={(e) => setForm({ ...form, break_duration_minutes: e.target.value })} className="w-full px-2.5 py-1.5 text-[13px] font-mono border border-slate-300 rounded-lg bg-white" />
                    </div>
                    <div>
                      <label className="block text-[12px] font-medium text-slate-700 mb-1">Grace (min)</label>
                      <input type="number" min={0} max={240} value={form.grace_period_minutes} onChange={(e) => setForm({ ...form, grace_period_minutes: e.target.value })} className="w-full px-2.5 py-1.5 text-[13px] font-mono border border-slate-300 rounded-lg bg-white" />
                    </div>
                    <div>
                      <label className="block text-[12px] font-medium text-slate-700 mb-1">Std Hours</label>
                      <input type="number" min={1} max={24} step={0.5} value={form.standard_working_hours} onChange={(e) => setForm({ ...form, standard_working_hours: e.target.value })} className="w-full px-2.5 py-1.5 text-[13px] font-mono border border-slate-300 rounded-lg bg-white" />
                    </div>
                  </div>
                </div>
              )}
            </div>
          </div>
        </div>
      </FullPageForm>

      <Dialog open={histOpen && Boolean(histData)} onClose={() => setHistOpen(false)} title={histData ? `${histData.employee.full_name} — Attendance & Profile History` : 'History'} maxWidthClass="max-w-3xl">
        {histData && (
          <div className="space-y-4">
            <div className="grid grid-cols-2 sm:grid-cols-5 gap-3 text-[12.5px] p-3 rounded-lg bg-slate-50 border border-slate-200">
              <div><span className="text-slate-500 block">Designation</span><strong>{histData.employee.designation}</strong></div>
              <div><span className="text-slate-500 block">Department</span><strong>{histData.employee.department}</strong></div>
              <div><span className="text-slate-500 block">Joined</span><strong className="font-mono">{formatDisplayDate(histData.employee.joining_date, dateFormat)}</strong></div>
              <div>
                <span className="text-slate-500 block">Duty Schedule</span>
                {(() => {
                  const s = resolveEmployeeDutySchedule(histData.employee, defaultSchedule);
                  return (
                    <strong className="font-mono text-[11.5px] text-[#172554]">
                      {formatTime12Hour(s.officeStart)}–{formatTime12Hour(s.officeEnd)}
                      {s.isCustom && <span className="ml-1 text-[10px] font-sans text-[#1D4ED8]">(Custom)</span>}
                    </strong>
                  );
                })()}
              </div>
              <div>
                <span className="text-slate-500 block">{histData.employee.salary_type === 'Daily' ? 'Daily Wage' : 'Base Salary'}</span>
                <strong className="font-mono">{canViewSalaries ? formatCurrency(histData.employee.monthly_salary, currency) : 'Restricted'}</strong>
              </div>
            </div>

            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="inline-flex items-center p-1 bg-slate-100 rounded-lg border border-slate-200">
                <button
                  type="button"
                  onClick={() => setHistTab('attendance')}
                  className={`px-3 py-1.5 text-[12.5px] font-semibold rounded-md cursor-pointer ${
                    histTab === 'attendance' ? 'bg-white text-[#1D4ED8] shadow-xs' : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Attendance History
                </button>
                {canViewSalaries && (
                  <button
                    type="button"
                    onClick={() => setHistTab('payroll')}
                    className={`px-3 py-1.5 text-[12.5px] font-semibold rounded-md cursor-pointer ${
                      histTab === 'payroll' ? 'bg-white text-[#1D4ED8] shadow-xs' : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Payroll History ({histData.salaries.length})
                  </button>
                )}
              </div>

              {histTab === 'attendance' && (
                <div className="flex items-center gap-2">
                  <input
                    type="month"
                    aria-label="History month"
                    value={histMonth}
                    onChange={(e) => {
                      const next = e.target.value;
                      if (!next) return;
                      setHistMonth(next);
                      void fetchEmployeeHistory(histData.employee.id, next);
                    }}
                    className="px-2.5 py-1.5 text-[12.5px] border border-slate-300 rounded-lg"
                  />
                </div>
              )}
            </div>

            {histTab === 'attendance' && (
              <div className="space-y-3">
                {histLoading ? (
                  <div className="py-8 text-center text-[13px] text-slate-500">Loading monthly attendance...</div>
                ) : (
                  <>
                    {histData.attendance_summary && (
                      <div className="space-y-2">
                        <div className="grid grid-cols-3 sm:grid-cols-7 gap-2 text-center text-[12px]">
                          <div className="p-2 rounded-lg border border-emerald-200 bg-emerald-50">
                            <div className="text-[10.5px] text-emerald-700">Present</div>
                            <div className="font-mono font-bold text-emerald-800">{histData.attendance_summary.presentDays}</div>
                          </div>
                          <div className="p-2 rounded-lg border border-rose-200 bg-rose-50">
                            <div className="text-[10.5px] text-rose-700">Absent</div>
                            <div className="font-mono font-bold text-rose-800">{histData.attendance_summary.absentDays}</div>
                          </div>
                          <div className="p-2 rounded-lg border border-orange-200 bg-orange-50">
                            <div className="text-[10.5px] text-orange-700">Half Day</div>
                            <div className="font-mono font-bold text-orange-800">{histData.attendance_summary.halfDays}</div>
                          </div>
                          <div className="p-2 rounded-lg border border-blue-200 bg-blue-50">
                            <div className="text-[10.5px] text-[#1D4ED8]">Paid Leave</div>
                            <div className="font-mono font-bold text-[#172554]">{histData.attendance_summary.paidLeaveDays}</div>
                          </div>
                          <div className="p-2 rounded-lg border border-amber-200 bg-amber-50">
                            <div className="text-[10.5px] text-amber-800">Unpaid</div>
                            <div className="font-mono font-bold text-amber-900">{histData.attendance_summary.unpaidLeaveDays}</div>
                          </div>
                          <div className="p-2 rounded-lg border border-slate-200 bg-slate-50">
                            <div className="text-[10.5px] text-slate-600">Holiday</div>
                            <div className="font-mono font-bold text-slate-800">{histData.attendance_summary.holidayDays}</div>
                          </div>
                          <div className="p-2 rounded-lg border border-blue-200 bg-white">
                            <div className="text-[10.5px] text-slate-500">Rate</div>
                            <div className="font-mono font-bold text-[#172554]">{histData.attendance_summary.attendanceRate.toFixed(1)}%</div>
                          </div>
                        </div>
                        <div className="flex flex-wrap items-center gap-x-4 gap-y-1 text-[11.5px] text-slate-600 px-1">
                          <span>Total Work Hours: <strong className="font-mono text-[#172554]">{formatMinutesDuration(histData.attendance_summary.totalWorkMinutes)}</strong></span>
                          <span>Late Days: <strong className="font-mono text-amber-700">{histData.attendance_summary.lateDays || 0}</strong></span>
                          <span>Overtime: <strong className="font-mono text-[#1D4ED8]">{formatMinutesDuration(histData.attendance_summary.totalOvertimeMinutes)}</strong></span>
                        </div>
                      </div>
                    )}
                    <div className="max-h-[280px] overflow-y-auto border border-slate-200 rounded-lg">
                      <table className="w-full text-left border-collapse text-[12.5px]">
                        <thead className="sticky top-0 bg-slate-50 border-b border-slate-200 text-[11.5px] font-semibold text-slate-600">
                          <tr>
                            <th className="py-2 px-3">Date</th>
                            <th className="py-2 px-3">Status</th>
                            <th className="py-2 px-3">Check-In</th>
                            <th className="py-2 px-3">Check-Out</th>
                            <th className="py-2 px-3">Hours</th>
                            <th className="py-2 px-3">Late / OT</th>
                            <th className="py-2 px-3">Notes</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100">
                          {!histData.attendance_records || histData.attendance_records.length === 0 ? (
                            <tr>
                              <td colSpan={7} className="py-6 text-center text-slate-500">
                                No attendance records found for {monthKeyToLabel(histMonth)}.
                              </td>
                            </tr>
                          ) : (
                            histData.attendance_records.map((rec) => (
                              <tr key={rec.id} className="hover:bg-slate-50">
                                <td className="py-2 px-3 font-mono whitespace-nowrap">{formatDisplayDate(rec.attendance_date, dateFormat)}</td>
                                <td className="py-2 px-3 whitespace-nowrap">
                                  <StatusText status={formatAttendanceStatusLabel(rec.status, rec.leave_type)} />
                                  {Number(rec.is_manual_edit) === 1 && (
                                    <span className="ml-1 px-1 py-0.5 text-[9.5px] font-semibold rounded bg-amber-50 text-amber-800 border border-amber-200">Edited</span>
                                  )}
                                </td>
                                <td className="py-2 px-3 font-mono whitespace-nowrap">{formatTime12Hour(rec.check_in)}</td>
                                <td className="py-2 px-3 font-mono whitespace-nowrap">{formatTime12Hour(rec.check_out)}</td>
                                <td className="py-2 px-3 font-mono whitespace-nowrap">
                                  {Number(rec.work_minutes || 0) > 0 ? formatMinutesDuration(rec.work_minutes) : formatWorkDuration(rec.check_in, rec.check_out)}
                                </td>
                                <td className="py-2 px-3 text-[11px] whitespace-nowrap">
                                  {Number(rec.late_minutes || 0) > 0 && <span className="text-amber-700 font-semibold mr-1.5">Late {formatMinutesDuration(rec.late_minutes)}</span>}
                                  {Number(rec.overtime_minutes || 0) > 0 && <span className="text-[#1D4ED8] font-semibold">OT {formatMinutesDuration(rec.overtime_minutes)}</span>}
                                  {!(Number(rec.late_minutes || 0) > 0 || Number(rec.overtime_minutes || 0) > 0) && '—'}
                                </td>
                                <td className="py-2 px-3 text-slate-600">{rec.notes || '—'}</td>
                              </tr>
                            ))
                          )}
                        </tbody>
                      </table>
                    </div>
                  </>
                )}
              </div>
            )}

            {histTab === 'payroll' && canViewSalaries && (
              <div className="divide-y divide-slate-100 border border-slate-200 rounded-lg text-[13px] max-h-[300px] overflow-y-auto">
                {histData.salaries.length === 0 ? (
                  <div className="py-6 text-center text-slate-500">No salary payments recorded yet.</div>
                ) : (
                  histData.salaries.map((s) => (
                    <div key={s.id} className="px-4 py-2.5 flex items-center justify-between gap-2">
                      <div>
                        <div className="font-medium text-slate-900">{s.month_label}</div>
                        <div className="text-[11.5px] text-slate-500">
                          {formatDisplayDate(s.payment_date, dateFormat)} · {s.payment_method}
                          {Number(s.attendance_deduction || 0) > 0 && (
                            <span className="ml-1.5 text-rose-700 font-mono">
                              (Att. Ded: −{formatCurrency(s.attendance_deduction || 0, currency)})
                            </span>
                          )}
                        </div>
                      </div>
                      <div className="flex items-center gap-3">
                        <StatusText status={s.status} />
                        <span className="font-mono font-semibold">{formatCurrency(s.amount, currency)}</span>
                      </div>
                    </div>
                  ))
                )}
              </div>
            )}

            <div className="flex flex-wrap justify-end gap-2 pt-3 border-t border-slate-200">
              {histTab === 'attendance' && histData.attendance_summary && (
                <>
                  <button
                    type="button"
                    onClick={() =>
                      printDocument({
                        kind: 'attendance-employee-report',
                        employee: histData.employee,
                        monthLabel: monthKeyToLabel(histMonth),
                        summary: histData.attendance_summary!,
                        records: histData.attendance_records || [],
                        settings,
                      })
                    }
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-[12.5px] font-medium border border-slate-300 bg-white hover:bg-slate-50 text-slate-800 rounded-lg cursor-pointer"
                  >
                    <Printer className="w-3.5 h-3.5" /> Print Attendance
                  </button>
                  <button
                    type="button"
                    onClick={() =>
                      exportEmployeeAttendancePDF(
                        histData.employee,
                        monthKeyToLabel(histMonth),
                        histData.attendance_summary!,
                        histData.attendance_records || [],
                        settings
                      )
                    }
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-[12.5px] font-semibold bg-[#1D4ED8] hover:bg-[#1E40AF] text-white rounded-lg cursor-pointer"
                  >
                    <Download className="w-3.5 h-3.5" /> Attendance PDF
                  </button>
                </>
              )}
              {histTab === 'payroll' && (
                <>
                  <button
                    type="button"
                    onClick={() => exportEmployeeProfilePDF(histData.employee, histData.salaries, settings, canViewSalaries, 'download')}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-[12.5px] font-medium border border-slate-300 bg-white hover:bg-slate-50 text-slate-800 rounded-lg cursor-pointer"
                  >
                    <Download className="w-3.5 h-3.5" /> Employee Profile PDF
                  </button>
                  {canViewSalaries && (
                    <button
                      type="button"
                      onClick={() => exportSalaryHistoryPDF(histData.employee, histData.salaries, settings, 'download')}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 text-[12.5px] font-semibold bg-[#1D4ED8] hover:bg-[#1E40AF] text-white rounded-lg cursor-pointer"
                    >
                      <Download className="w-3.5 h-3.5" /> Salary History PDF
                    </button>
                  )}
                </>
              )}
            </div>
          </div>
        )}
      </Dialog>

      <BulkEditModal
        open={bulkEmpEditOpen}
        onClose={() => setBulkEmpEditOpen(false)}
        title="Bulk Edit Employees"
        selectedCount={empSelection.selectedCount}
        itemLabel="employee(s)"
        fields={employeeBulkFields}
        onApply={handleBulkEditEmployees}
      />

      <BulkDeleteDialog
        open={bulkEmpDeleteOpen}
        onClose={() => setBulkEmpDeleteOpen(false)}
        onConfirm={() => void handleBulkDeleteEmployees()}
        title="Delete Selected Employees"
        selectedCount={empSelection.selectedCount}
        itemLabel="employee(s)"
        sampleLabels={filteredEmployees.filter((e) => empSelection.isSelected(e.id)).map((e) => `${e.employee_code} — ${e.full_name}`)}
        protectionNote="Employees with linked salary or attendance history are automatically protected and skipped. Mark them Inactive instead."
        loading={bulkEmpDeleting}
      />

      <BulkEditModal
        open={bulkSalEditOpen}
        onClose={() => setBulkSalEditOpen(false)}
        title="Bulk Edit Salary Records"
        selectedCount={salSelection.selectedCount}
        itemLabel="salary record(s)"
        fields={salaryBulkFields}
        warningNote="Salary amounts, attendance deductions, bonuses, and net payable calculations are never altered by bulk edits."
        onApply={handleBulkEditSalaries}
      />

      <BulkDeleteDialog
        open={bulkSalDeleteOpen}
        onClose={() => setBulkSalDeleteOpen(false)}
        onConfirm={() => void handleBulkDeleteSalaries()}
        title="Delete Selected Salary Records"
        selectedCount={salSelection.selectedCount}
        itemLabel="salary record(s)"
        sampleLabels={salaries.filter((s) => salSelection.isSelected(s.id)).map((s) => `${s.employee_name || ''} (${s.month_label})`)}
        protectionNote="Paid or disbursed salary records are strictly protected and automatically skipped."
        loading={bulkSalDeleting}
      />
    </div>
  );
}

/* ==================== REPORTS VIEW ==================== */
export function ReportsView({ dashboard, settings }: { dashboard: DashboardData | null; settings: Partial<CompanySettings> }) {
  const currency = settings.currency || 'PKR';

  return (
    <div className="space-y-5 max-w-[1440px] mx-auto">
      <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-4">
        <div>
          <h2 className="text-[22px] font-bold text-[#1E293B] tracking-tight">Reports &amp; Exports</h2>
          <p className="text-[13.5px] text-slate-500 mt-0.5">Executive financial summaries generated from live SQLite records (Part 3 expands advanced analytics)</p>
        </div>
        {dashboard && (
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => printDocument({ kind: 'business-summary', dashboard, settings })}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 border border-slate-300 bg-white hover:bg-slate-50 text-slate-800 text-[13px] font-medium rounded-lg cursor-pointer whitespace-nowrap w-fit"
            >
              <Printer className="w-4 h-4" /> Print Summary
            </button>
            <button
              type="button"
              onClick={() => exportBusinessSummaryPDF(dashboard, settings)}
              className="inline-flex items-center gap-2 px-4 py-2 bg-[#1D4ED8] hover:bg-[#1E40AF] text-white text-[13px] font-semibold rounded-lg cursor-pointer whitespace-nowrap w-fit"
            >
              <Download className="w-4 h-4" /> Export Executive PDF
            </button>
          </div>
        )}
      </div>

      {dashboard && (
        <div className="bg-white border border-slate-200 rounded-xl overflow-hidden overflow-x-auto">
          <table className="w-full text-left border-collapse">
            <thead>
              <tr className="bg-slate-50 border-b border-slate-200 text-[12px] font-semibold text-slate-600">
                <th className="py-2.5 px-5">Month</th>
                <th className="py-2.5 px-4 text-right">Invoiced Sales</th>
                <th className="py-2.5 px-4 text-right">Payments Received</th>
                <th className="py-2.5 px-4 text-right">Expenses</th>
                <th className="py-2.5 px-5 text-right">Net Profit</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-[13.5px]">
              {dashboard.monthly_overview.map((m) => (
                <tr key={m.month} className="hover:bg-slate-50">
                  <td className="py-3 px-5 font-medium text-slate-900">{m.month}</td>
                  <td className="py-3 px-4 text-right font-mono tabular-nums">{formatCurrency(m.sales, currency)}</td>
                  <td className="py-3 px-4 text-right font-mono tabular-nums text-emerald-700">{formatCurrency(m.payments, currency)}</td>
                  <td className="py-3 px-4 text-right font-mono tabular-nums text-rose-700">{formatCurrency(m.expenses, currency)}</td>
                  <td className={`py-3 px-5 text-right font-mono tabular-nums font-semibold ${m.profit >= 0 ? 'text-slate-900' : 'text-rose-700'}`}>
                    {formatCurrency(m.profit, currency)}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
}
