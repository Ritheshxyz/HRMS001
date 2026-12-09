// Modified by Antigravity for debugging
import React, { useEffect, useRef, useState } from 'react';
import {
  AccessibilityInfo,
  Animated,
  Easing,
  Image,
  ImageBackground,
  Modal,
  Platform,
  Pressable,
  ScrollView,
  StatusBar,
  StyleSheet,
  Text,
  TextInput,
  useWindowDimensions,
  View,
} from 'react-native';
import * as Print from 'expo-print';
import * as Sharing from 'expo-sharing';
import { readSheet } from 'read-excel-file/universal';
import writeXlsxFile from 'write-excel-file/universal';

const LIGHT_COLORS = {
  ink: '#0F172A',
  muted: '#475569',
  line: '#D7E2F0',
  canvas: '#EEF4FB',
  white: '#FFFFFF',
  surfaceAlt: '#F4F8FE',
  blue: '#4F46E5',
  accent: '#7C3AED',
  paleBlue: '#EBF2FF',
  yellow: '#6366F1',
  paleYellow: '#EEF2FF',
  green: '#10B981',
  greenText: '#047857',
  orange: '#F28C28',
  paleGreen: '#ECFDF5',
  amber: '#B45309',
  paleAmber: '#FFFBEB',
  red: '#B42318',
  paleRed: '#FEF3F2',
  navy: '#08142B',
};

const DARK_COLORS = {
  ink: '#F8FAFC',
  muted: '#94A3B8',
  line: '#1E3254',
  canvas: '#030A18',
  white: '#0B152E',
  surfaceAlt: '#111E3A',
  blue: '#60A5FA',
  accent: '#818CF8',
  paleBlue: 'rgba(59, 130, 246, 0.16)',
  yellow: '#818CF8',
  paleYellow: 'rgba(99, 102, 241, 0.18)',
  green: '#34D399',
  greenText: '#6EE7B7',
  orange: '#FBBF24',
  paleGreen: 'rgba(16, 185, 129, 0.16)',
  amber: '#FCD34D',
  paleAmber: 'rgba(245, 158, 11, 0.16)',
  red: '#FCA5A5',
  paleRed: 'rgba(239, 68, 68, 0.18)',
  navy: '#050D1F',
};

const COLORS = LIGHT_COLORS;

const MONTH = 'November 2026';
const WORKSPACE_STORAGE_KEY = 'hrms-organisation-workspace-v1';
const ACCOUNT_RESET_MARKER_KEY = 'hrms-organisation-account-reset-v1';
const HOLIDAY_CATEGORIES = ['Government', 'Public', 'Company', 'Festival'];
const ADMIN_MODULE_PERMISSIONS = [
  { key: 'payroll', label: 'Payroll (includes Loans)', description: 'Assigned payroll details, payslips, reports, loan balances, and changes for Super Admin approval.' },
  { key: 'attendance', label: 'Attendance (includes Overtime)', description: 'Assigned employee attendance, punches, breaks, overtime, leave records, and reports.' },
];
const MotionContext = React.createContext(false);
const ThemeContext = React.createContext({ colors: LIGHT_COLORS, styles: {}, isDark: false });
const MAX_EMPLOYEE_IMPORT_FILE_SIZE = 10 * 1024 * 1024;
const MAX_EMPLOYEE_IMPORT_ROWS = 5000;
const EMPLOYEE_IMPORT_FIELDS = [
  { key: 'name', label: 'Employee Name', aliases: ['employee name', 'name', 'full name', 'emp name'] },
  { key: 'email', label: 'Email', aliases: ['email', 'email id', 'email address', 'work email'] },
  { key: 'phone', label: 'Phone', aliases: ['phone', 'phone number', 'mobile', 'mobile number', 'contact number'] },
  { key: 'dob', label: 'Date of Birth', aliases: ['date of birth', 'dob', 'birth date'] },
  { key: 'gender', label: 'Gender', aliases: ['gender', 'sex'] },
  { key: 'residentialAddress', label: 'Address', aliases: ['address', 'residential address', 'home address'] },
  { key: 'emergencyContact', label: 'Emergency Contact', aliases: ['emergency contact', 'emergency contact details'] },
  { key: 'aadhaarNumber', label: 'Aadhaar Number', aliases: ['aadhaar', 'aadhaar number', 'aadhar', 'aadhar number'] },
  { key: 'panNumber', label: 'PAN Number', aliases: ['pan', 'pan number'] },
  { key: 'title', label: 'Job Title', aliases: ['job title', 'designation', 'position', 'title'] },
  { key: 'department', label: 'Department', aliases: ['department', 'team'] },
  { key: 'shift', label: 'Shift', aliases: ['shift', 'working hours'] },
  { key: 'base', label: 'Base Salary', aliases: ['base salary', 'monthly salary', 'salary'] },
  { key: 'esi', label: 'ESI', aliases: ['esi', 'esi deduction'] },
  { key: 'pf', label: 'PF', aliases: ['pf', 'pf deduction'] },
  { key: 'accountHolderName', label: 'Account Holder', aliases: ['account holder', 'account holder name', 'beneficiary name'] },
  { key: 'bankName', label: 'Bank Name', aliases: ['bank', 'bank name'] },
  { key: 'accountNumber', label: 'Account Number', aliases: ['account number', 'bank account number'] },
  { key: 'ifscCode', label: 'IFSC Code', aliases: ['ifsc', 'ifsc code'] },
  { key: 'branchName', label: 'Branch Name', aliases: ['branch', 'branch name'] },
  { key: 'accountType', label: 'Account Type', aliases: ['account type', 'bank account type'] },
];
const EMPLOYEE_EXPORT_COLUMNS = [
  ['Employee ID', (employee) => displayEmployeeId(employee)],
  ['Employee Name', (employee) => employee.name],
  ['Email', (employee) => employee.email],
  ['Phone', (employee) => employee.phone],
  ['Date of Birth', (employee) => employee.dob],
  ['Gender', (employee) => employee.gender],
  ['Address', (employee) => employee.residentialAddress],
  ['Emergency Contact', (employee) => employee.emergencyContact],
  ['Aadhaar Number', (employee) => employee.aadhaarNumber],
  ['PAN Number', (employee) => employee.panNumber],
  ['Job Title', (employee) => employee.title],
  ['Department', (employee) => employee.department],
  ['Shift', (employee) => employee.shift],
  ['Base Salary', (employee) => Number(employee.base) || 0],
  ['ESI', (employee) => Number(employee.esi) || 0],
  ['PF', (employee) => Number(employee.pf) || 0],
  ['Account Holder', (employee) => employee.bankDetails?.accountHolderName],
  ['Bank Name', (employee) => employee.bankDetails?.bankName],
  ['Account Number', (employee) => employee.bankDetails?.accountNumber],
  ['IFSC Code', (employee) => employee.bankDetails?.ifscCode],
  ['Branch Name', (employee) => employee.bankDetails?.branchName],
  ['Account Type', (employee) => employee.bankDetails?.accountType],
  ['Account Status', (employee) => accountStatus(employee)],
];
const nextPayrollMonth = (month) => {
  const [monthName, year] = month.split(' ');
  const monthIndex = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'].indexOf(monthName);
  const next = new Date(Number(year), monthIndex + 1, 1);
  return `${next.toLocaleString('en-US', { month: 'long' })} ${next.getFullYear()}`;
};
const PAYROLL_DEMO_DEFAULTS_VERSION = 1;
const demoPayrollDeductions = (salary) => {
  const amount = Math.max(0, Number(salary) || 0);
  return { esi: Math.round(amount * 0.004), pf: Math.round(amount * 0.02) };
};
const withDemoPayrollDeductions = (person) => {
  const defaults = demoPayrollDeductions(person.base ?? person.salary);
  return {
    ...person,
    esi: Number(person.esi) || defaults.esi,
    pf: Number(person.pf) || defaults.pf,
  };
};
const SUPER_ADMIN = { email: 'rahul@gmail.com', password: 'rahul123!', name: 'Rahul' };
const initialSuperAdmins = [{ id: 'sa1', ...SUPER_ADMIN }];

const formatEmployeeCode = (num) => `EMP${String(num).padStart(3, '0')}`;
const employeeCodeNumber = (code) => {
  const match = String(code || '').trim().match(/^EMP(\d+)$/i);
  return match ? Number(match[1]) : 0;
};
const displayEmployeeId = (employee) => employee?.employeeCode || employee?.id || '—';
const nextAvailableEmployeeCode = (employeeList = []) => {
  const usedCodes = new Set(employeeList.map((employee) => String(employee.employeeCode || '').trim().toUpperCase()).filter(Boolean));
  let seq = 1;
  while (usedCodes.has(formatEmployeeCode(seq))) seq += 1;
  return formatEmployeeCode(seq);
};
const assignMissingEmployeeCodes = (employeeList = [], minNextSeq = 1) => {
  const used = new Set();
  let maxNum = Math.max(0, Number(minNextSeq) - 1);
  employeeList.forEach((employee) => {
    const code = String(employee?.employeeCode || '').trim().toUpperCase();
    const num = employeeCodeNumber(code);
    if (num > 0 && !used.has(code)) {
      used.add(code);
      if (num > maxNum) maxNum = num;
    }
  });
  const normalized = employeeList.map((employee) => {
    const existingCode = String(employee?.employeeCode || '').trim().toUpperCase();
    const existingNum = employeeCodeNumber(existingCode);
    if (existingNum > 0 && used.has(existingCode)) {
      return employee.employeeCode === existingCode ? employee : { ...employee, employeeCode: existingCode };
    }
    let nextNum = maxNum + 1;
    while (used.has(formatEmployeeCode(nextNum))) nextNum += 1;
    const assigned = formatEmployeeCode(nextNum);
    used.add(assigned);
    maxNum = nextNum;
    return { ...employee, employeeCode: assigned };
  });
  return { employees: normalized, nextSeq: maxNum + 1 };
};

const formatAdminCode = (num) => `ADM${String(num).padStart(3, '0')}`;
const adminCodeNumber = (code) => {
  const match = String(code || '').trim().match(/^ADM(\d+)$/i);
  return match ? Number(match[1]) : 0;
};
const displayAdminId = (admin) => admin?.adminCode || admin?.id || '—';
const assignMissingAdminCodes = (adminList = [], minNextSeq = 1) => {
  const used = new Set();
  let maxNum = Math.max(0, Number(minNextSeq) - 1);
  adminList.forEach((admin) => {
    const code = String(admin?.adminCode || '').trim().toUpperCase();
    const num = adminCodeNumber(code);
    if (num > 0 && !used.has(code)) {
      used.add(code);
      if (num > maxNum) maxNum = num;
    }
  });
  const normalized = adminList.map((admin) => {
    const existingCode = String(admin?.adminCode || '').trim().toUpperCase();
    const existingNum = adminCodeNumber(existingCode);
    if (existingNum > 0 && used.has(existingCode)) {
      return admin.adminCode === existingCode ? admin : { ...admin, adminCode: existingCode };
    }
    let nextNum = maxNum + 1;
    while (used.has(formatAdminCode(nextNum))) nextNum += 1;
    const assigned = formatAdminCode(nextNum);
    used.add(assigned);
    maxNum = nextNum;
    return { ...admin, adminCode: assigned };
  });
  return { admins: normalized, nextSeq: maxNum + 1 };
};

const initialEmployees = [];

const initialAdmins = [];


const loadWorkspaceData = () => {
  if (Platform.OS !== 'web' || typeof window === 'undefined') {
    return null;
  }

  const saved = window.localStorage.getItem(WORKSPACE_STORAGE_KEY);

  // No saved workspace means there are no old accounts to migrate.
  if (!saved) {
    window.localStorage.setItem(ACCOUNT_RESET_MARKER_KEY, 'done');
    return null;
  }

  const workspace = JSON.parse(saved);

  if (
    !workspace ||
    !Array.isArray(workspace.admins) ||
    !Array.isArray(workspace.employees) ||
    !Array.isArray(workspace.audit) ||
    (workspace.publicEvents !== undefined &&
      !Array.isArray(workspace.publicEvents)) ||
    (workspace.holidays !== undefined &&
      !Array.isArray(workspace.holidays))
  ) {
    throw new Error('Saved workspace data is invalid.');
  }

  // Run this cleanup only once in each browser.
  const resetAlreadyDone =
    window.localStorage.getItem(ACCOUNT_RESET_MARKER_KEY) === 'done';

  if (!resetAlreadyDone) {
    const freshWorkspace = {
      ...workspace,
      admins: [],
      employees: [],
      audit: [
        {
          id: 'account-reset-2026-12-03',
          message: 'Previous employee and admin accounts cleared. Fresh setup required.',
          actor: 'System',
          time: 'Today',
        },
      ],
      nextEmployeeSeq: 1,
      nextAdminSeq: 1,
    };

    window.localStorage.setItem(
      WORKSPACE_STORAGE_KEY,
      JSON.stringify(freshWorkspace)
    );

    window.localStorage.setItem(
      ACCOUNT_RESET_MARKER_KEY,
      'done'
    );

    return freshWorkspace;
  }

  return workspace;
};


const money = (value) => new Intl.NumberFormat('en-IN', { style: 'currency', currency: 'INR', maximumFractionDigits: 0 }).format(Math.round(Number(value) || 0));
const extraLeaveDays = (leaves = []) => leaves.reduce((sum, leave) => sum + (
  leave.type !== 'Casual' ? Number(leave.extraDays ?? (leave.type === 'Unpaid' ? leave.days : 0)) || 0 : 0
), 0);
const calculateExtraLeaveDeduction = (base, days) => Math.max(0, (Number(base) || 0) / 30 * (Number(days) || 0));
const employeeExtraLeaveDays = (employee) => {
  const leaves = employee.leaves || [];
  const savedDays = extraLeaveDays(leaves);
  if (savedDays > 0 || leaves.some((leave) => leave.type === 'Unpaid')) return savedDays;
  const history = Array.isArray(employee.attendanceHistory) ? employee.attendanceHistory.filter(Boolean) : [];
  const adminRecords = history.filter((record) => !record.demo && typeof record.date === 'string');
  if (adminRecords.length) {
    const latestRecord = adminRecords.reduce((latest, record) => (
      String(record.updatedAt || record.date) > String(latest.updatedAt || latest.date) ? record : latest
    ));
    return Math.max(0, Number(latestRecord.extraLeaveDays) || 0);
  }
  return history.reduce((sum, record) => sum + Math.max(0, Number(record.extraLeaveDays) || 0), 0);
};
const extraLeaveDeduction = (person) => {
  const savedDays = extraLeaveDays(person.leaves || []);
  const days = employeeExtraLeaveDays(person);
  if (!days) return 0;
  if (!savedDays) return calculateExtraLeaveDeduction(person.base, days);
  const savedDeduction = Number(person.extraLeaveDeduction);
  return Math.max(0, savedDeduction > 0 ? savedDeduction : calculateExtraLeaveDeduction(person.base, days));
};
const loanBalance = (person) => Math.max(0, Number(person.loanBalance) || 0);
const loanTermMonths = (person) => Number.isSafeInteger(Number(person.loanTermMonths)) && Number(person.loanTermMonths) > 0
  ? Number(person.loanTermMonths)
  : 10;
const payrollMonthPosition = (month) => {
  const parts = String(month || '').trim().split(/\s+/);
  if (parts.length !== 2 || !/^\d{4}$/.test(parts[1])) return null;
  const [monthName, year] = parts;
  const monthIndex = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'].indexOf(monthName);
  return monthIndex < 0 || Number(year) < 1 ? null : Number(year) * 12 + monthIndex;
};
const payrollMonthFromDate = (date) => {
  if (!isValidLocalDateKey(date)) return null;
  const [year, month] = date.split('-').map(Number);
  return `${new Date(year, month - 1, 1).toLocaleString('en-US', { month: 'long' })} ${year}`;
};
const scheduledLoanDeduction = (person, payrollMonth = MONTH) => {
  const principal = Math.max(0, Number(person.loanPrincipal) || 0);
  const balance = loanBalance(person);
  const termMonths = loanTermMonths(person);
  const monthsRemaining = Math.max(0, termMonths - (Number(person.loanMonthsPaid) || 0));
  const monthlyRepayment = Math.max(0, Number(person.loanMonthlyRepayment) || 0);
  const startMonth = payrollMonthPosition(person.loanStartMonth);
  const currentMonth = payrollMonthPosition(payrollMonth);
  if (!principal || !balance || (!monthlyRepayment && !monthsRemaining)) return 0;
  if (startMonth !== null && currentMonth !== null && currentMonth < startMonth) return 0;
  return Math.min(balance, monthlyRepayment || Math.ceil(balance / monthsRemaining));
};
const loanDeduction = (person, payrollMonth = MONTH) => person.loanLastPaidMonth === payrollMonth
  ? Math.max(0, Number(person.loanLastDeduction) || 0)
  : scheduledLoanDeduction(person, payrollMonth);
const loanMonthsRemaining = (person) => {
  const balance = loanBalance(person);
  if (!balance) return 0;
  const monthlyRepayment = Math.max(0, Number(person.loanMonthlyRepayment) || 0);
  if (monthlyRepayment) return Math.ceil(balance / monthlyRepayment);
  const termMonths = loanTermMonths(person);
  const monthsRemaining = Math.max(0, termMonths - (Number(person.loanMonthsPaid) || 0));
  const installment = monthsRemaining ? Math.ceil(balance / monthsRemaining) : 0;
  return installment ? Math.min(monthsRemaining, Math.ceil(balance / installment)) : 0;
};
const netSalary = (person, payrollMonth = MONTH) => {
  const overtime = Object.prototype.hasOwnProperty.call(person, 'punchIn') ? employeeOvertimeBonus(person) : Number(person.overtime || 0);
  return Math.max(0, Number(person.base || person.salary || 0) + overtime - Number(person.esi || 0) - Number(person.pf || 0) - extraLeaveDeduction(person) - loanDeduction(person, payrollMonth));
};
const adminExtraLeaveDays = (admin = {}) => {
  if (admin.extraLeaveDays !== undefined && admin.extraLeaveDays !== null) {
    return Math.max(0, Number(admin.extraLeaveDays) || 0);
  }
  return (admin.leaves || [])
    .reduce((sum, leave) => sum + (leave.type === 'Casual' ? 0 : Number(leave.extraDays ?? leave.days ?? 0)), 0);
};
const adminExtraLeaveDeduction = (admin = {}) => {
  const base = Number(admin.salary) || 0;
  const days = adminExtraLeaveDays(admin);
  return days ? calculateExtraLeaveDeduction(base, days) : 0;
};
const adminNetSalary = (admin, payrollMonth = MONTH) => Math.max(0,
  (Number(admin.salary) || 0)
  + overtimeBonus(admin)
  - (Number(admin.esi) || 0)
  - (Number(admin.pf) || 0)
  - adminExtraLeaveDeduction(admin)
  - loanDeduction(admin, payrollMonth)
);
const payrollDraftNetSalary = (draft, payrollMonth = MONTH) => {
  const extra = Number(draft.extraLeaves) || 0;
  const leaves = (draft.leaves || []).filter((leave) => leave.type !== 'Unpaid');
  if (extra > 0) leaves.push({ type: 'Unpaid', extraDays: extra });
  return netSalary({ ...draft, leaves, extraLeaveDeduction: extra > 0 ? Number(draft.extraLeaveDeduction) || 0 : 0 }, payrollMonth);
};
const payrollDraftLoanDeduction = (draft, payrollMonth = MONTH) => loanDeduction(draft, payrollMonth);
const payrollDraftAdminNetSalary = (draft, payrollMonth = MONTH) => {
  return adminNetSalary({
    ...draft,
    salary: Number(draft.salaryText) || 0,
    esi: Number(draft.esiText) || 0,
    pf: Number(draft.pfText) || 0,
  }, payrollMonth);
};
const currentDate = () => new Date().toISOString().slice(0, 10);
const localDateKey = (date = new Date()) => {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  return `${year}-${month}-${day}`;
};
const isValidLocalDateKey = (value) => {
  if (typeof value !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(value)) return false;
  const [year, month, day] = value.split('-').map(Number);
  return localDateKey(new Date(year, month - 1, day)) === value;
};
const calendarWeeks = (date) => {
  const year = date.getFullYear();
  const month = date.getMonth();
  const cells = Array(new Date(year, month, 1).getDay()).fill(null)
    .concat(Array.from({ length: new Date(year, month + 1, 0).getDate() }, (_, index) => index + 1));
  while (cells.length % 7) cells.push(null);
  return Array.from({ length: cells.length / 7 }, (_, index) => cells.slice(index * 7, index * 7 + 7));
};
const replaceAttendanceRecord = (history, record) => [
  ...(Array.isArray(history) ? history : []).filter((item) => item.date !== record.date),
  record,
];
const collapseSpaces = (value) => String(value || '').trim().replace(/\s+/g, ' ');
const hasRepeatedConsecutiveLetters = (value) => /([A-Za-z])\1{3,}/i.test(String(value || ''));
const sanitizeLettersAndSpacesInput = (value) => {
  let sanitized = '';
  for (const character of String(value || '').replace(/[^A-Za-z\s]/g, '')) {
    if (/[A-Za-z]/.test(character) && /([A-Za-z])\1{3}$/i.test(sanitized + character)) continue;
    sanitized += character;
  }
  return sanitized;
};
const sanitizePatternInput = (value, pattern) => {
  let sanitized = '';
  for (const character of String(value || '').toUpperCase().replace(/[^A-Z0-9]/g, '')) {
    const expected = pattern[sanitized.length];
    if (!expected) break;
    if ((expected === 'L' && /^[A-Z]$/.test(character)) || (expected === 'D' && /^\d$/.test(character))) {
      sanitized += character;
    }
  }
  return sanitized;
};
const sanitizeIndianPhoneInput = (value) => {
  const digits = String(value || '').replace(/\D/g, '');
  if (!digits || !/^[6-9]/.test(digits)) return '';
  return digits.slice(0, 10);
};
const sanitizePinCodeInput = (value) => {
  const digits = String(value || '').replace(/\D/g, '');
  if (!digits || !/^[1-9]/.test(digits)) return '';
  return digits.slice(0, 6);
};
const sanitizeAadhaarInput = (value) => {
  const digits = String(value || '').replace(/\D/g, '');
  if (!digits || !/^[2-9]/.test(digits)) return '';
  const candidate = digits.slice(0, 12);
  return /^(\d)\1{11}$/.test(candidate) ? candidate.slice(0, -1) : candidate;
};
const sanitizeBankAccountNumberInput = (value) => {
  let sanitized = '';
  for (const digit of String(value || '').replace(/\D/g, '')) {
    if (sanitized.length >= 18) break;
    const candidate = sanitized + digit;
    if (candidate.length >= 9 && /^(\d)\1+$/.test(candidate)) continue;
    sanitized = candidate;
  }
  return sanitized;
};
const sanitizeTransactionReferenceInput = (value) => String(value || '').replace(/[^A-Z0-9-]/gi, '').slice(0, 30);
const sanitizeEmailInput = (value, gmailOnly = false) => {
  let sanitized = '';
  let hasAt = false;
  for (const character of String(value || '').toLowerCase()) {
    if (character === '@') {
      if (!hasAt) {
        sanitized += character;
        hasAt = true;
      }
      continue;
    }
    const allowed = hasAt ? /^[a-z0-9.-]$/ : /^[a-z0-9._+-]$/;
    if (!allowed.test(character) || (character === '.' && sanitized.endsWith('.'))) continue;
    sanitized += character;
  }
  if (gmailOnly) {
    const gmailIndex = sanitized.indexOf('@gmail.com');
    if (gmailIndex >= 0) sanitized = sanitized.slice(0, gmailIndex + 10);
  }
  return sanitized;
};
const sanitizeUpiIdInput = (value) => {
  let sanitized = '';
  for (const character of String(value || '').replace(/\s/g, '').toLowerCase()) {
    if (!/^[\w.@-]$/.test(character) || (character === '@' && sanitized.includes('@'))) continue;
    sanitized += character;
  }
  return sanitized;
};
const isValidPersonName = (value, minLength = 3) => {
  const trimmed = collapseSpaces(value);
  return trimmed.length >= minLength && /^[A-Za-z]+(?:\s+[A-Za-z]+)*$/.test(trimmed) && !hasRepeatedConsecutiveLetters(trimmed);
};
const isValidIndianPhone = (value) => /^[6-9]\d{9}$/.test(String(value || '').trim());
const normalizeAadhaar = (value) => String(value || '').replace(/\s+/g, '');
const isValidAadhaar = (value) => {
  const digits = normalizeAadhaar(value);
  return /^[2-9]\d{11}$/.test(digits) && !/^(\d)\1{11}$/.test(digits);
};
const isValidPan = (value) => /^[A-Z]{5}\d{4}[A-Z]$/.test(String(value || '').trim().toUpperCase());
const isValidPinCode = (value) => /^[1-9]\d{5}$/.test(String(value || '').trim());
const isValidAddressArea = (value) => {
  const trimmed = collapseSpaces(value);
  return trimmed.length >= 5 && /^[A-Za-z0-9\s#-]+$/.test(trimmed) && (trimmed.match(/[A-Za-z]/g) || []).length >= 3;
};
const isValidAddressPlace = (value) => {
  const trimmed = collapseSpaces(value);
  return trimmed.length >= 2 && /^[A-Za-z\s]+$/.test(trimmed) && !hasRepeatedConsecutiveLetters(trimmed);
};
const isValidResidentialAddress = (value) => {
  const trimmed = collapseSpaces(value);
  return trimmed.length >= 5 && /^[A-Za-z0-9\s,#-]+$/.test(trimmed) && (trimmed.match(/[A-Za-z]/g) || []).length >= 3;
};
const isValidBankAccountNumber = (value) => {
  const trimmed = String(value || '').trim();
  return /^\d{9,18}$/.test(trimmed) && !/^(\d)\1+$/.test(trimmed);
};
const isValidIfscCode = (value) => /^[A-Z]{4}\d{7}$/.test(String(value || '').trim().toUpperCase());
const isValidBankName = (value) => {
  const trimmed = collapseSpaces(value);
  return trimmed.length >= 2 && /^[A-Za-z\s]+$/.test(trimmed) && !hasRepeatedConsecutiveLetters(trimmed);
};
const isValidBranchName = (value) => {
  const trimmed = collapseSpaces(value);
  return trimmed.length >= 2 && /^[A-Za-z\s]+$/.test(trimmed) && !hasRepeatedConsecutiveLetters(trimmed);
};
const isValidStrongPassword = (value) => {
  const pwd = String(value || '');
  return pwd.length >= 8 && /[A-Z]/.test(pwd) && /\d/.test(pwd) && /[^A-Za-z0-9]/.test(pwd);
};
const dobBounds = (refDate) => {
  const base = isValidLocalDateKey(refDate) ? refDate : localDateKey();
  const [y, m, d] = base.split('-').map(Number);
  const pad = (n) => String(n).padStart(2, '0');
  return {
    maxDobDate: `${y - 18}-${pad(m)}-${pad(d)}`,
    minDobDate: `${y - 75}-${pad(m)}-${pad(d)}`,
  };
};

const paymentValidationError = (method, details = {}) => {
  if (!['NEFT', 'UPI', 'Cash'].includes(method)) return 'Select a salary payment method.';
  const paymentDate = String(details.paymentDate || '');
  const dateParts = /^\d{4}-\d{2}-\d{2}$/.test(paymentDate) ? paymentDate.split('-').map(Number) : [];
  const parsedDate = dateParts.length === 3 ? new Date(dateParts[0], dateParts[1] - 1, dateParts[2]) : null;
  if (!parsedDate || parsedDate.getFullYear() !== dateParts[0] || parsedDate.getMonth() !== dateParts[1] - 1 || parsedDate.getDate() !== dateParts[2]) return 'Enter a valid payment date in YYYY-MM-DD format.';
  if (method === 'NEFT') {
    if (!isValidPersonName(details.accountHolder) || !isValidBankName(details.bankName)) return 'Enter a valid NEFT account holder name (letters and spaces only) and bank name.';
    if (!isValidBankAccountNumber(details.accountNumber)) return 'Enter a valid NEFT account number (9–18 digits).';
    if (!isValidIfscCode(details.ifsc)) return 'Enter a valid 11-character IFSC code (e.g. HDFC0001234).';
    if (!/^[A-Z0-9-]{6,30}$/i.test(String(details.transactionReference || '').trim())) return 'Enter the NEFT UTR / transaction reference.';
  }
  if (method === 'UPI') {
    if (!['Google Pay', 'PhonePe', 'Paytm', 'BHIM', 'Other'].includes(details.upiProvider)) return 'Select the UPI app used for payment.';
    if (!/^[\w.-]+@[\w.-]+$/.test(String(details.upiId || '').trim())) return 'Enter a valid beneficiary UPI ID.';
    if (!/^[A-Z0-9-]{6,30}$/i.test(String(details.transactionReference || '').trim())) return 'Enter the UPI transaction reference.';
  }
  if (method === 'Cash' && (!details.receivedBy?.trim() || !details.receiptNumber?.trim())) return 'Enter who received the cash and the receipt / voucher number.';
  return '';
};
const timeToMinutes = (value) => {
  const match = String(value || '').match(/^([01]?\d|2[0-3]):([0-5]\d)$/);
  return match ? Number(match[1]) * 60 + Number(match[2]) : null;
};
const biometricRecordValue = (record, names) => {
  for (const name of names) {
    if (record?.[name] !== undefined && record?.[name] !== null && String(record[name]).trim()) return String(record[name]).trim();
  }
  return '';
};
const biometricEventDirection = (record) => {
  const raw = biometricRecordValue(record, ['direction', 'punchType', 'punch', 'eventType', 'event', 'type', 'status', 'checkType', 'state']);
  const normalized = raw.toLowerCase().replace(/[_-]/g, ' ');
  const numeric = Number(raw);
  if (raw && Number.isFinite(numeric)) return numeric === 0 ? 'in' : 'out';
  if (/(check\s*out|punch\s*out|clock\s*out|out\b|exit)/.test(normalized)) return 'out';
  if (/(check\s*in|punch\s*in|clock\s*in|\bin\b|entry)/.test(normalized)) return 'in';
  return '';
};
const biometricEventDateAndTime = (record, fallbackDate) => {
  const rawDate = biometricRecordValue(record, ['timestamp', 'dateTime', 'datetime', 'time', 'date']);
  const timeOnly = biometricRecordValue(record, ['punchTime', 'punch_time', 'clockTime', 'clock_time']);
  let date = fallbackDate;
  let time = '';
  if (rawDate) {
    const iso = new Date(rawDate);
    if (!Number.isNaN(iso.getTime())) {
      date = localDateKey(iso);
      time = `${String(iso.getHours()).padStart(2, '0')}:${String(iso.getMinutes()).padStart(2, '0')}`;
    } else {
      const dateTimeMatch = rawDate.match(/(\d{4}-\d{2}-\d{2})[T\s]+(\d{1,2}:\d{2})/);
      if (dateTimeMatch) {
        date = dateTimeMatch[1];
        time = dateTimeMatch[2].padStart(5, '0');
      } else if (/^\d{4}-\d{2}-\d{2}$/.test(rawDate)) date = rawDate;
    }
  }
  if (!time && timeOnly) {
    const timeMatch = timeOnly.match(/(\d{1,2}:\d{2})/);
    if (timeMatch) time = timeMatch[1].padStart(5, '0');
  }
  if (!time) {
    const separateTime = biometricRecordValue(record, ['time', 'punchTime', 'punch_time', 'clockTime', 'clock_time']);
    const timeMatch = separateTime.match(/(\d{1,2}:\d{2})/);
    if (timeMatch) time = timeMatch[1].padStart(5, '0');
  }
  return { date, time };
};
const parseShiftTimes = (shift) => {
  const match = String(shift || '').trim().match(/^(\d{1,2}(?::[0-5]\d)?\s*(?:am|pm)?)\s*(?:to|[-–—])\s*(\d{1,2}(?::[0-5]\d)?\s*(?:am|pm)?)$/i);
  if (!match) return null;

  const parseTime = (value) => {
    const time = value.trim().match(/^(\d{1,2})(?::([0-5]\d))?\s*(am|pm)?$/i);
    if (!time) return null;
    const hour = Number(time[1]);
    const minutes = Number(time[2] || 0);
    const meridiem = (time[3] || '').toLowerCase();
    if (meridiem) {
      if (hour < 1 || hour > 12) return null;
      return (hour % 12 + (meridiem === 'pm' ? 12 : 0)) * 60 + minutes;
    }
    if (hour > 23 || (!time[2] && hour > 12)) return null;
    return hour * 60 + minutes;
  };

  const start = parseTime(match[1]);
  let end = parseTime(match[2]);
  if (start === null || end === null) return null;
  const twelveHourShift = !match[1].includes(':') && !/(am|pm)/i.test(match[1])
    && !match[2].includes(':') && !/(am|pm)/i.test(match[2]);
  if (twelveHourShift && end <= start && end < 12 * 60) end += 12 * 60;
  return { start, end, twelveHourShift };
};
const punchMinutesNearShift = (value, target, twelveHourShift) => {
  const minutes = timeToMinutes(value);
  if (minutes === null || !twelveHourShift) return minutes;
  return [minutes - 720, minutes, minutes + 720, minutes + 1440]
    .reduce((closest, candidate) => Math.abs(candidate - target) < Math.abs(closest - target) ? candidate : closest);
};
const nextAttendanceDate = (dateKey) => {
  const [year, month, day] = dateKey.split('-').map(Number);
  return localDateKey(new Date(year, month - 1, day + 1));
};
const punchedOutAfterShift = (record, fallbackShift) => {
  const shift = parseShiftTimes(record.shift || fallbackShift);
  if (!shift) return false;
  const scheduledEnd = shift.end >= shift.start ? shift.end : shift.end + 1440;
  const punchOut = punchMinutesNearShift(record.punchOut, scheduledEnd, shift.twelveHourShift);
  if (punchOut === null) return false;
  const normalizedPunchOut = shift.end < shift.start && punchOut < shift.start ? punchOut + 1440 : punchOut;
  return normalizedPunchOut >= scheduledEnd;
};
const attendanceDayComplete = (employees, admins, attendanceDate) => {
  const assignedEmployees = employees.filter((employee) => admins.some((admin) => admin.employeeIds.includes(employee.id)));
  const records = [
    ...assignedEmployees.map((employee) => ({
      person: employee,
      record: (Array.isArray(employee.attendanceHistory) ? employee.attendanceHistory : []).find((item) => item.date === attendanceDate && !item.demo),
    })),
    ...admins.map((admin) => ({
      person: admin,
      record: (Array.isArray(admin.attendanceHistory) ? admin.attendanceHistory : []).find((item) => item.date === attendanceDate),
    })),
  ];
  return records.length > 0 && records.every(({ person, record }) => {
    if (!record) return false;
    if (record.attendance === 'Absent' || record.attendance === 'On leave') return true;
    return ['Present', 'Late'].includes(record.attendance) && punchedOutAfterShift(record, person.shift);
  });
};
const attendanceTone = (status) => status === 'Present' ? 'green' : status === 'Late' ? 'amber' : status === 'Not recorded' ? 'blue' : 'red';
const currentTime = () => {
  const now = new Date();
  return `${String(now.getHours()).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}`;
};
const lunchBreakMinutes = (employee) => {
  const lunchOut = timeToMinutes(employee.lunchOut);
  const lunchIn = timeToMinutes(employee.lunchIn);
  return lunchOut === null || lunchIn === null || lunchIn < lunchOut ? null : lunchIn - lunchOut;
};
const formatDuration = (minutes) => {
  if (minutes === null) return '—';
  const hours = Math.floor(minutes / 60);
  const remainingMinutes = minutes % 60;
  if (hours && remainingMinutes) return `${hours} hr ${remainingMinutes} min`;
  if (hours) return `${hours} hr`;
  return `${remainingMinutes} min`;
};
const workingMinutesForRecord = (record) => {
  const start = timeToMinutes(record?.punchIn);
  const end = timeToMinutes(record?.punchOut);
  if (start === null || end === null) return null;
  const elapsed = end >= start ? end - start : end + 1440 - start;
  const breakPairs = [[record.breakIn, record.breakOut], [record.lunchOut, record.lunchIn]];
  const breakMinutes = breakPairs.reduce((total, [breakStart, breakEnd]) => {
    const from = timeToMinutes(breakStart);
    const to = timeToMinutes(breakEnd);
    if (from === null || to === null) return total;
    return total + Math.max(0, to >= from ? to - from : to + 1440 - from);
  }, 0);
  return Math.max(0, elapsed - breakMinutes);
};
const buildAttendanceReportHtml = ({ employee, monthLabel, filename, rows, summary }) => {
  const summaryHtml = summary.map(([label, count]) => `<div class="summary-item"><span>${escapeHtml(label)}</span><strong>${count}</strong></div>`).join('');
  const rowHtml = rows.map((row) => `<tr><td>${escapeHtml(row.date)}</td><td>${escapeHtml(row.day)}</td><td>${escapeHtml(row.status)}</td><td>${escapeHtml(row.checkIn)}</td><td>${escapeHtml(row.checkOut)}</td><td>${escapeHtml(row.workingHours)}</td></tr>`).join('');
  return `<!doctype html><html><head><meta charset="utf-8"/><title>${escapeHtml(filename)}</title><style>
    @page{size:A4 landscape;margin:12mm}*{box-sizing:border-box}
    body{margin:0;color:${COLORS.ink};font-family:Arial,Helvetica,sans-serif;font-size:10px}
    header{display:flex;align-items:center;justify-content:space-between;border-bottom:2px solid ${COLORS.blue};padding:0 0 12px}
    .brand{display:flex;align-items:center;gap:9px;color:${COLORS.blue};font-size:16px;font-weight:700}
    .period{color:${COLORS.muted};font-size:12px;font-weight:700}
    h1{font-size:19px;margin:17px 0 5px}
    .meta{color:${COLORS.muted};margin:0 0 14px}
    .summary{display:flex;flex-wrap:wrap;gap:7px;margin:0 0 15px}
    .summary-item{min-width:80px;padding:7px 9px;border:1px solid #E4E7EC;border-radius:5px;background:#F8FAFC}
    .summary-item span{display:block;color:${COLORS.muted};font-size:8px;text-transform:uppercase}
    .summary-item strong{display:block;margin-top:3px;font-size:13px}
    table{width:100%;border-collapse:collapse;font-size:9px}
    thead{display:table-header-group}
    th{background:#F2F4F7;color:${COLORS.ink};text-align:left;font-size:8px;text-transform:uppercase;letter-spacing:.3px}
    th,td{padding:7px 8px;border:1px solid #E4E7EC}
    tr{break-inside:avoid}
    footer{margin-top:12px;color:${COLORS.muted};font-size:8px}
    @media print{body{-webkit-print-color-adjust:exact;print-color-adjust:exact}}
  </style></head><body>
    <header><div class="brand">Guptha Offset Printers</div><div class="period">${escapeHtml(monthLabel)}</div></header>
    <h1>Monthly attendance report</h1>
    <p class="meta"><strong>${escapeHtml(employee.name)}</strong> · Employee ID: ${escapeHtml(displayEmployeeId(employee))} · ${escapeHtml(employee.department || 'Department not recorded')} · ${escapeHtml(employee.title || 'Designation not recorded')}</p>
    <section class="summary">${summaryHtml}</section>
    <table><thead><tr><th>Date</th><th>Day</th><th>Attendance status</th><th>Check-in</th><th>Check-out</th><th>Working hours</th></tr></thead><tbody>${rowHtml}</tbody></table>
  </body></html>`;
};

const pdfAscii = (value) => String(value ?? '')
  .replace(/₹/g, 'INR ')
  .replace(/[–—]/g, '-')
  .replace(/·/g, '|')
  .replace(/[^\x20-\x7E]/g, ' ');

const pdfEscape = (value) => pdfAscii(value)
  .replace(/\\/g, '\\\\')
  .replace(/\(/g, '\\(')
  .replace(/\)/g, '\\)');

const pdfClip = (value, maxChars) => {
  const clean = pdfAscii(value).trim();
  return clean.length > maxChars ? `${clean.slice(0, Math.max(1, maxChars - 3))}...` : clean;
};

const buildPayrollReportPdfBytes = ({ orgName, title, metaLines, columns, rows, summaryLines }) => {
  const pageWidth = 842;
  const pageHeight = 595;
  const marginX = 28;
  const bottomLimit = 44;
  const tableWidth = columns.reduce((sum, col) => sum + col.width, 0);
  const headerHeight = 24;
  const rowHeight = 20;

  const pages = [];
  let cmds = [];
  let y = 560;

  const drawText = (x, yPos, text, font = 'F1', size = 9, rgb = '0.09 0.17 0.30') => {
    cmds.push(`BT /${font} ${size} Tf ${rgb} rg 1 0 0 1 ${x.toFixed(1)} ${yPos.toFixed(1)} Tm (${pdfEscape(text)}) Tj ET`);
  };
  const drawRect = (x, yBottom, w, h, fillRgb, strokeRgb = '0.85 0.88 0.92') => {
    cmds.push(`q ${fillRgb} rg ${strokeRgb} RG 0.6 w ${x.toFixed(1)} ${yBottom.toFixed(1)} ${w.toFixed(1)} ${h.toFixed(1)} re B Q`);
  };
  const drawTableHeader = () => {
    drawRect(marginX, y - headerHeight, tableWidth, headerHeight, '0.94 0.96 0.99');
    let cx = marginX;
    columns.forEach((col) => {
      cmds.push(`q 0.85 0.88 0.92 RG 0.6 w ${cx.toFixed(1)} ${(y - headerHeight).toFixed(1)} m ${cx.toFixed(1)} ${y.toFixed(1)} l S Q`);
      drawText(cx + 4, y - 15, pdfClip(col.label, col.maxChars), 'F2', 8, '0.25 0.31 0.43');
      cx += col.width;
    });
    y -= headerHeight;
  };
  const startNewPage = (continued = false) => {
    if (cmds.length) pages.push(cmds.join('\n'));
    cmds = [];
    y = 560;
    drawText(marginX, y, orgName, 'F2', 14, '0.15 0.39 0.92');
    y -= 18;
    drawText(marginX, y, continued ? `${title} (Continued)` : title, 'F2', 12, '0.09 0.17 0.30');
    y -= 15;
    if (!continued) {
      metaLines.forEach((line) => {
        drawText(marginX, y, line, 'F1', 8.5, '0.35 0.41 0.52');
        y -= 12;
      });
      y -= 6;
    } else {
      y -= 4;
    }
    drawTableHeader();
  };

  startNewPage(false);
  rows.forEach((row, rowIndex) => {
    if (y - rowHeight < bottomLimit + 28) startNewPage(true);
    const fill = rowIndex % 2 === 1 ? '0.98 0.99 1.00' : '1.00 1.00 1.00';
    drawRect(marginX, y - rowHeight, tableWidth, rowHeight, fill);
    let cx = marginX;
    columns.forEach((col, colIndex) => {
      cmds.push(`q 0.89 0.91 0.94 RG 0.5 w ${cx.toFixed(1)} ${(y - rowHeight).toFixed(1)} m ${cx.toFixed(1)} ${y.toFixed(1)} l S Q`);
      drawText(cx + 4, y - 13.5, pdfClip(row[colIndex], col.maxChars), col.bold ? 'F2' : 'F1', 8, '0.09 0.17 0.30');
      cx += col.width;
    });
    y -= rowHeight;
  });

  if (summaryLines.length) {
    const summaryHeight = 14 + summaryLines.length * 14;
    if (y - summaryHeight < bottomLimit) {
      pages.push(cmds.join('\n'));
      cmds = [];
      y = 560;
    } else {
      y -= 12;
    }
    drawRect(marginX, y - summaryHeight, tableWidth, summaryHeight, '0.94 0.96 1.00', '0.78 0.85 0.96');
    let sy = y - 15;
    summaryLines.forEach((line, idx) => {
      drawText(marginX + 10, sy, line, idx === summaryLines.length - 1 ? 'F2' : 'F1', 9, idx === summaryLines.length - 1 ? '0.15 0.39 0.92' : '0.09 0.17 0.30');
      sy -= 14;
    });
  }

  drawText(marginX, 24, `${orgName} | Generated on ${localDateKey()}`, 'F1', 7.5, '0.45 0.50 0.60');
  pages.push(cmds.join('\n'));

  const objects = [];
  const addObj = (body) => {
    objects.push(body);
    return objects.length;
  };
  const catalogId = addObj('');
  const pagesId = addObj('');
  const fontRegularId = addObj('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>');
  const fontBoldId = addObj('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>');

  const pageIds = pages.map((streamContent) => {
    const contentId = addObj(`<< /Length ${streamContent.length} >>\nstream\n${streamContent}\nendstream`);
    return addObj(`<< /Type /Page /Parent ${pagesId} 0 R /MediaBox [0 0 ${pageWidth} ${pageHeight}] /Resources << /Font << /F1 ${fontRegularId} 0 R /F2 ${fontBoldId} 0 R >> >> /Contents ${contentId} 0 R >>`);
  });

  objects[catalogId - 1] = `<< /Type /Catalog /Pages ${pagesId} 0 R >>`;
  objects[pagesId - 1] = `<< /Type /Pages /Kids [${pageIds.map((pid) => `${pid} 0 R`).join(' ')}] /Count ${pageIds.length} >>`;

  const encoder = new TextEncoder();
  const chunks = ['%PDF-1.4\n'];
  const offsets = [0];
  let byteOffset = encoder.encode(chunks[0]).length;

  objects.forEach((body, idx) => {
    offsets.push(byteOffset);
    const objStr = `${idx + 1} 0 obj\n${body}\nendobj\n`;
    chunks.push(objStr);
    byteOffset += encoder.encode(objStr).length;
  });

  const xrefOffset = byteOffset;
  chunks.push(`xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`);
  for (let i = 1; i <= objects.length; i += 1) {
    chunks.push(`${String(offsets[i]).padStart(10, '0')} 00000 n \n`);
  }
  chunks.push(`trailer\n<< /Size ${objects.length + 1} /Root ${catalogId} 0 R >>\nstartxref\n${xrefOffset}\n%%EOF`);
  return encoder.encode(chunks.join(''));
};
const lateByMinutes = (punchIn, shift) => {
  const shiftStart = String(shift || '').match(/\b([01]?\d|2[0-3]):[0-5]\d\b/);
  const actual = timeToMinutes(punchIn);
  const scheduled = shiftStart ? timeToMinutes(shiftStart[0]) : null;
  return actual === null || scheduled === null ? null : Math.max(0, actual - scheduled);
};
const employeeOvertimeMinutes = (employee) => {
  const difference = overTimingMinutes(employee);
  if (difference !== null) return difference;
  const lateMinutes = lateByMinutes(employee.punchIn, employee.shift);
  return lateMinutes === null ? null : lateMinutes === 0 ? 0 : -lateMinutes;
};
const employeeOvertimeBonus = (employee) => {
  const difference = employeeOvertimeMinutes(employee);
  return difference === null ? 0 : difference * 5;
};
const overTiming = (employee) => {
  const difference = overTimingMinutes(employee);
  if (difference === null) return null;
  if (difference === 0) return '—';

  const sign = difference > 0 ? '+' : '-';
  return `${sign}${formatDuration(Math.abs(difference))}`;
};
const overTimingMinutes = (employee) => {
  const shiftTimes = parseShiftTimes(employee.shift);
  if (!shiftTimes) return null;
  const { start: shiftStart, end: shiftEnd, twelveHourShift } = shiftTimes;
  const scheduledEnd = shiftEnd >= shiftStart ? shiftEnd : shiftEnd + 24 * 60;
  const punchIn = punchMinutesNearShift(employee.punchIn, shiftStart, twelveHourShift);
  const punchOut = punchMinutesNearShift(employee.punchOut, scheduledEnd, twelveHourShift);
  if (punchIn === null || punchOut === null) return null;

  const scheduledMinutes = shiftEnd >= shiftStart ? shiftEnd - shiftStart : (24 * 60 - shiftStart) + shiftEnd;
  const normalizedPunchOut = punchOut >= punchIn ? punchOut : punchOut + 24 * 60;
  const workedMinutes = normalizedPunchOut - punchIn;
  return workedMinutes - scheduledMinutes;
};
const overtimeBonus = (employee) => {
  const difference = overTimingMinutes(employee);
  return difference === null ? 0 : difference * 5;
};
const formatOvertimeMinutes = (minutes) => minutes === null || minutes === 0
  ? '—'
  : `${minutes > 0 ? '+' : '-'}${formatDuration(Math.abs(minutes))}`;
const overtimeMinutesForRecord = (record, employee) => Number.isFinite(record.overtimeMinutes)
  ? record.overtimeMinutes
  : overTimingMinutes({ ...employee, ...record, shift: record.shift || employee.shift });
const lateMinutesForRecord = (record, employee) => lateByMinutes(record.punchIn, record.shift || employee.shift);
const formatDemoClockTime = (minutes) => {
  const normalized = ((minutes % 1440) + 1440) % 1440;
  return `${String(Math.floor(normalized / 60)).padStart(2, '0')}:${String(normalized % 60).padStart(2, '0')}`;
};
const demoAttendanceOverrides = {
  e1: { 6: { attendance: 'On leave', leaveType: 'Annual', leaveDays: 1 }, 19: { attendance: 'On leave', extraLeaveDays: 1 } },
  e2: { 10: { attendance: 'On leave', leaveType: 'Sick', leaveDays: 1 }, 24: { attendance: 'Absent' } },
  e3: { 11: { attendance: 'On leave', leaveType: 'Emergency', leaveDays: 1, extraLeaveDays: 1 }, 17: { attendance: 'Absent' } },
  e4: { 13: { attendance: 'On leave', leaveType: 'Annual', leaveDays: 1 }, 26: { attendance: 'On leave', extraLeaveDays: 1 } },
  e5: { 12: { attendance: 'On leave', leaveType: 'Sick', leaveDays: 1 }, 20: { attendance: 'On leave', extraLeaveDays: 1 } },
  e6: { 9: { attendance: 'On leave', leaveType: 'Casual', leaveDays: 1 }, 18: { attendance: 'Absent' } },
  e7: { 5: { attendance: 'On leave', leaveType: 'Annual', leaveDays: 1 }, 20: { attendance: 'On leave', extraLeaveDays: 2 } },
  e8: { 16: { attendance: 'On leave', leaveType: 'Casual', leaveDays: 1 }, 23: { attendance: 'Absent' } },
};
const createDemoAttendanceHistory = (employee) => {
  const monthNames = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  const [monthName, yearValue] = MONTH.split(' ');
  const year = Number(yearValue);
  const month = monthNames.indexOf(monthName);
  const shift = parseShiftTimes(employee.shift);
  const assignedAdmin = initialAdmins.find((admin) => admin.id === employee.adminId);
  if (month < 0 || !shift || !assignedAdmin) return [];

  const punchInOffsets = [-5, 0, 4, 8, -2, 2, 0, -6, 5, -3];
  const punchOutOffsets = [12, -4, 0, 8, 15, -8, 4, 1, -2, 10];
  const daysInMonth = new Date(year, month + 1, 0).getDate();
  return Array.from({ length: daysInMonth }, (_, index) => {
    const day = index + 1;
    const date = `${year}-${String(month + 1).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
    if (new Date(year, month, day).getDay() === 0) return null;

    const override = demoAttendanceOverrides[employee.id]?.[day];
    let record;
    if (override) {
      record = {
        date,
        attendance: override.attendance,
        punchIn: '—',
        punchOut: '—',
        breakIn: '—',
        breakOut: '—',
        lunchOut: '—',
        lunchIn: '—',
        leaveType: override.leaveType || null,
        leaveDays: override.leaveDays || 0,
        extraLeaveDays: override.extraLeaveDays || 0,
        shift: employee.shift,
      };
    } else {
      const employeeIndex = Number(employee.id.slice(1)) - 1;
      const punchInOffset = punchInOffsets[(day + employeeIndex) % punchInOffsets.length];
      const punchOutOffset = punchOutOffsets[(day * 3 + employeeIndex) % punchOutOffsets.length];
      const punchIn = formatDemoClockTime(shift.start + punchInOffset);
      const punchOut = formatDemoClockTime(shift.end + punchOutOffset);
      const breakStart = shift.start + 210;
      record = {
        date,
        attendance: punchInOffset > 0 ? 'Late' : 'Present',
        punchIn,
        punchOut,
        breakIn: formatDemoClockTime(breakStart),
        breakOut: formatDemoClockTime(breakStart + 30),
        lunchOut: '—',
        lunchIn: '—',
        leaveType: null,
        leaveDays: 0,
        extraLeaveDays: 0,
        shift: employee.shift,
      };
    }

    return {
      ...record,
      overtimeMinutes: overTimingMinutes({ ...employee, ...record }),
      updatedBy: assignedAdmin.name,
      adminId: assignedAdmin.id,
      updatedAt: new Date(year, month, day, 17).toISOString(),
      demo: true,
    };
  }).filter(Boolean);
};
const initialEmployeesWithDemoHistory = initialEmployees.map((employee) => ({
  ...employee,
  attendanceHistory: createDemoAttendanceHistory(employee),
}));
const addMissingDemoPersonalAndBank = (person, demoList) => {
  const demo = demoList.find((item) => item.id === person.id);
  if (!demo) return person;
  return {
    ...person,
    dob: person.dob || demo.dob,
    gender: person.gender || demo.gender,
    residentialAddress: person.residentialAddress || demo.residentialAddress,
    emergencyContact: person.emergencyContact || demo.emergencyContact,
    aadhaarNumber: person.aadhaarNumber || demo.aadhaarNumber,
    panNumber: person.panNumber || demo.panNumber,
    bankDetails: {
      ...demo.bankDetails,
      ...(person.bankDetails || {}),
    },
  };
};

const addMissingDemoHistory = (employee, workspaceAdmins = initialAdmins) => {
  const withDemoProfile = addMissingDemoPersonalAndBank(employee, initialEmployees);
  const demoEmployee = initialEmployeesWithDemoHistory.find((item) => item.id === withDemoProfile.id);
  if (!demoEmployee) return withDemoProfile;
  const assignedAdmin = workspaceAdmins.find((admin) => admin.id === withDemoProfile.adminId);
  const records = new Map(demoEmployee.attendanceHistory.map((record) => [
    record.date,
    assignedAdmin ? { ...record, adminId: assignedAdmin.id, updatedBy: assignedAdmin.name } : record,
  ]));
  (Array.isArray(withDemoProfile.attendanceHistory) ? withDemoProfile.attendanceHistory : []).forEach((record) => {
    if (record && record.date) records.set(record.date, record);
  });
  return { ...withDemoProfile, attendanceHistory: [...records.values()].sort((first, second) => first.date.localeCompare(second.date)) };
};
const countedLeaveDays = (leaves = []) => leaves.reduce((sum, leave) => sum + (leave.type === 'Casual' ? 0 : Number(leave.days || 0)), 0);
const emergencyDays = (leaves = []) => leaves.filter((leave) => leave.type === 'Emergency').reduce((sum, leave) => sum + Number(leave.days || 0), 0);
const isNonNegativeNumber = (value) => value !== '' && Number.isFinite(Number(value)) && Number(value) >= 0;
const isPositiveInteger = (value) => value !== '' && Number.isSafeInteger(Number(value)) && Number(value) > 0;
const escapeHtml = (value) => String(value ?? '').replace(/[&<>"']/g, (character) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[character]);
const receiptTableRows = (rows) => rows.map(([label, value]) => `<tr><td>${escapeHtml(label)}</td><td>${escapeHtml(value)}</td></tr>`).join('');
const paymentReceiptRows = (record) => {
  if (!record.paid) return [['Payment method', 'Not recorded']];
  const details = record.paymentDetails || {};
  const rows = [
    ['Payment method', record.paymentMethod || 'Not recorded'],
    ['Payment date', details.paymentDate || 'Not recorded'],
  ];
  if (record.paymentMethod === 'NEFT') {
    rows.push(
      ['Bank', details.bankName || 'Not recorded'],
      ['Account ending', details.accountNumber ? `•••• ${String(details.accountNumber).slice(-4)}` : 'Not recorded'],
      ['UTR / transaction reference', details.transactionReference || 'Not recorded'],
    );
  } else if (record.paymentMethod === 'UPI') {
    rows.push(
      ['UPI app', details.upiProvider || 'Not recorded'],
      ['Transaction reference', details.transactionReference || 'Not recorded'],
    );
  } else if (record.paymentMethod === 'Cash') {
    rows.push(
      ['Received by', details.receivedBy || 'Not recorded'],
      ['Receipt / voucher number', details.receiptNumber || 'Not recorded'],
    );
  }
  return rows;
};
const buildSalaryReceiptHtml = ({ period, recipientName, recipientSubtitle, paid, netPay, sections }) => {
  const sectionHtml = sections.map(({ title, rows }) => `<section class="${title === 'Payment record' ? 'payment' : ''}"><h2>${escapeHtml(title)}</h2><table>${receiptTableRows(rows)}</table></section>`).join('');
  const documentTitle = `${paid ? 'Salary payment receipt' : 'Salary statement'} - ${recipientName} - ${period}`;
  return `<!doctype html><html><head><meta charset="utf-8"/><title>${escapeHtml(documentTitle)}</title><style>
    @page{size:A4 portrait;margin:0}
    *{box-sizing:border-box}
    html,body{width:210mm;min-height:0;margin:0}
    body{color:${COLORS.ink};font-family:Arial,Helvetica,sans-serif;font-size:9px;line-height:1.3}
    .receipt{width:210mm;margin:0 auto;padding:10mm;background:${COLORS.white}}
    header{display:flex;justify-content:space-between;align-items:center;padding:7mm 9mm;background:${COLORS.blue};color:${COLORS.white}}
    .brand{display:flex;align-items:center;font-size:15px;font-weight:700}
    .status{border-radius:20px;padding:5px 10px;font-size:8px;font-weight:700;letter-spacing:.5px;background:${paid ? COLORS.paleGreen : COLORS.paleYellow};color:${paid ? COLORS.greenText : COLORS.amber}}
    main{padding:8mm 9mm}
    .heading{display:flex;justify-content:space-between;align-items:flex-end;margin-bottom:10px}
    .eyebrow{color:${COLORS.blue};font-size:8px;font-weight:800;letter-spacing:1px}
    h1{font-size:18px;line-height:1.2;margin:3px 0 0;color:${COLORS.ink}}
    .recipient{padding:9px 11px;margin-bottom:12px;border:1px solid #e2e8f0;border-radius:7px;background:#f8fafc}
    .recipient strong{display:block;font-size:12px;color:${COLORS.ink}}
    .recipient span{display:block;color:${COLORS.muted};font-size:8px;margin-top:3px}
    .sections{display:grid;grid-template-columns:1fr 1fr;gap:10px 14px}
    section{min-width:0;page-break-inside:avoid;break-inside:avoid}
    section.payment{grid-column:1/-1}
    h2{font-size:10px;color:${COLORS.ink};margin:0 0 4px;padding-bottom:4px;border-bottom:1px solid #dce3ed}
    table{width:100%;border-collapse:collapse}
    td{padding:4px 5px;border-bottom:1px solid #edf1f5;vertical-align:top}
    td:first-child{width:65%;color:${COLORS.muted}}
    td:last-child{text-align:right;font-weight:600;color:${COLORS.ink};white-space:nowrap}
    .amount{display:flex;justify-content:space-between;align-items:center;padding:10px 12px;margin-top:12px;border-radius:7px;background:${COLORS.paleBlue};border:1px solid #D4EAF8}
    .amount span{color:${COLORS.muted};font-size:8px;font-weight:800;letter-spacing:.7px}
    .amount strong{color:${COLORS.blue};font-size:20px}
    header,.amount,.status{print-color-adjust:exact;-webkit-print-color-adjust:exact}
    @media print{html,body{width:210mm} .receipt{margin:0}}
  </style></head><body><div class="receipt"><header><div class="brand">Guptha Offset Printers</div><div class="status">${paid ? 'PAID' : 'PAYMENT PENDING'}</div></header><main><div class="heading"><div><div class="eyebrow">PAYSLIP · ${escapeHtml(period)}</div><h1>${escapeHtml(paid ? 'Salary payment receipt' : 'Salary statement')}</h1></div></div><div class="recipient"><strong>${escapeHtml(recipientName)}</strong><span>${escapeHtml(recipientSubtitle)}</span></div><div class="sections">${sectionHtml}</div><div class="amount"><span>FINAL NET SALARY PAYOUT</span><strong>${escapeHtml(netPay)}</strong></div></main></div></body></html>`;
};
const id = () => `${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
const buildLoanSchedule = (amount, monthlyRepayment, startMonth) => {
  const installments = Math.ceil(amount / monthlyRepayment);
  return {
    startMonth,
    monthlyRepayment,
    installments,
    finalInstallment: Number((amount - monthlyRepayment * (installments - 1)).toFixed(2)),
  };
};
const withLoanHistory = (person) => {
  const loanRequests = Array.isArray(person.loanRequests) ? person.loanRequests : [];
  const existingLoan = Number(person.loanPrincipal) > 0
    && !loanRequests.some((request) => request.id === person.loanRequestId);
  if (!existingLoan) return { ...person, loanRequests };
  const requestId = person.loanRequestId || id();
  const principal = Number(person.loanPrincipal);
  const monthlyRepayment = Number(person.loanMonthlyRepayment) || Math.ceil(principal / loanTermMonths(person));
  const outstandingBalance = loanBalance(person);
  const loanDate = person.loanDate || currentDate();
  const repaymentStartMonth = person.loanStartMonth || MONTH;
  return {
    ...person,
    loanRequestId: requestId,
    loanMonthlyRepayment: monthlyRepayment,
    loanStartMonth: repaymentStartMonth,
    loanRequests: [...loanRequests, {
      id: requestId,
      requestedAmount: principal,
      requestedRepaymentMonths: loanTermMonths(person),
      reason: 'Existing payroll loan',
      requestedAt: loanDate,
      submittedBy: 'Existing payroll record',
      status: outstandingBalance ? 'Active' : 'Completed',
      approvedAmount: principal,
      monthlyRepayment,
      loanDate,
      repaymentStartMonth,
      repaymentSchedule: buildLoanSchedule(principal, monthlyRepayment, repaymentStartMonth),
      outstandingBalance,
      repaymentHistory: [],
      history: [{ date: loanDate, event: 'Imported existing payroll loan record.' }],
    }],
  };
};
const normalizePayrollPerson = (person) => {
  const { ef, ...withoutLegacyEf } = person;
  return withLoanHistory(withoutLegacyEf);
};
const accountStatus = (person) => (
  person.accountStatus === 'archived' || person.archivedAt
    ? 'archived'
    : person.accountStatus === 'inactive' || person.active === false
      ? 'inactive'
      : 'active'
);
const accountStatusLabel = (status) => status.charAt(0).toUpperCase() + status.slice(1);
const normalizeAccountStatus = (person) => ({ ...person, accountStatus: accountStatus(person) });
const adminPermissions = (admin) => {
  const savedPermissions = Array.isArray(admin?.modulePermissions)
    ? admin.modulePermissions
    : admin?.accessModule === 'payroll' ? ['payroll'] : admin ? ['attendance'] : [];
  const mapped = savedPermissions.map((permission) => (permission === 'loans' ? 'payroll' : permission));
  return [...new Set(mapped.filter((permission) => ADMIN_MODULE_PERMISSIONS.some((module) => module.key === permission)))];
};
const normalizeAdminPermissions = (admin) => ({
  ...admin,
  employeeIds: Array.isArray(admin?.employeeIds) ? admin.employeeIds : [],
  modulePermissions: adminPermissions(admin),
});
const adminHasPermission = (admin, permission) => adminPermissions(admin).includes(permission);
const isGmailAddress = (email) => /^[^\s@]+@gmail\.com$/i.test(String(email || '').trim());
const normalizeSpreadsheetHeader = (header) => String(header ?? '').trim().toLowerCase().replace(/[^a-z0-9]/g, '');
const spreadsheetText = (value) => {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return `${value.getUTCFullYear()}-${String(value.getUTCMonth() + 1).padStart(2, '0')}-${String(value.getUTCDate()).padStart(2, '0')}`;
  }
  return String(value ?? '').trim();
};
const spreadsheetDate = (value) => {
  const toDateKey = (year, month, day) => {
    const date = new Date(Date.UTC(year, month - 1, day));
    if (date.getUTCFullYear() !== year || date.getUTCMonth() !== month - 1 || date.getUTCDate() !== day) return '';
    return `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
  };
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return toDateKey(value.getUTCFullYear(), value.getUTCMonth() + 1, value.getUTCDate());
  }
  if (typeof value === 'number' && Number.isFinite(value) && value > 0) {
    const date = new Date(Date.UTC(1899, 11, 30) + Math.round(value * 86400000));
    return toDateKey(date.getUTCFullYear(), date.getUTCMonth() + 1, date.getUTCDate());
  }
  const text = spreadsheetText(value);
  const yearFirst = text.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (yearFirst) return toDateKey(Number(yearFirst[1]), Number(yearFirst[2]), Number(yearFirst[3]));
  const dayFirst = text.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
  if (dayFirst) {
    let day = Number(dayFirst[1]);
    let month = Number(dayFirst[2]);
    if (month > 12 && day <= 12) [day, month] = [month, day];
    return toDateKey(Number(dayFirst[3]), month, day);
  }
  return '';
};
const parseSpreadsheetNumber = (value) => {
  if (value === null || value === undefined || String(value).trim() === '') return { value: 0, invalid: false };
  const number = typeof value === 'number' ? value : Number(String(value).replace(/[₹,\s]/g, ''));
  return Number.isFinite(number) && number >= 0
    ? { value: number, invalid: false }
    : { value: 0, invalid: true };
};
const updateLoanRepaymentHistory = (requests, requestId, payrollMonth, amount, outstandingBalance, paid) => {
  if (!requestId) return requests;
  return (Array.isArray(requests) ? requests : []).map((request) => {
    if (request.id !== requestId) return request;
    const repaymentHistory = Array.isArray(request.repaymentHistory) ? request.repaymentHistory : [];
    const existing = repaymentHistory.find((repayment) => repayment.month === payrollMonth);
    const nextRepaymentHistory = paid
      ? [...repaymentHistory.filter((repayment) => repayment.month !== payrollMonth), {
        month: payrollMonth,
        date: currentDate(),
        amount,
        outstandingBalance,
      }]
      : repaymentHistory.filter((repayment) => repayment.month !== payrollMonth);
    const history = [...(Array.isArray(request.history) ? request.history : [])];
    if (paid && !existing) history.push({ date: currentDate(), event: `${payrollMonth} repayment of ${money(amount)} recorded; outstanding balance ${money(outstandingBalance)}.` });
    if (!paid && existing) history.push({ date: currentDate(), event: `${payrollMonth} repayment reversed; outstanding balance ${money(outstandingBalance)}.` });
    return {
      ...request,
      status: outstandingBalance === 0 ? 'Completed' : 'Active',
      outstandingBalance,
      repaymentHistory: nextRepaymentHistory,
      history,
    };
  });
};

function Button({ title, onPress, variant = 'primary', small = false, disabled = false, loading = false, style, disableMotion = false }) {
  const { styles } = React.useContext(ThemeContext);
  const [hovered, setHovered] = useState(false);
  const reduceMotion = React.useContext(MotionContext);
  const isDisabled = disabled || loading;
  return (
    <Pressable
      disabled={isDisabled}
      onPress={onPress}
      onHoverIn={() => setHovered(true)}
      onHoverOut={() => setHovered(false)}
      style={({ pressed }) => [
        styles.button,
        styles[`button_${variant}`],
        style,
        small && styles.buttonSmall,
        !disableMotion && !reduceMotion && Platform.OS === 'web' && styles.motionTransition,
        hovered && !disableMotion && Platform.OS === 'web' && !reduceMotion && !isDisabled && styles.buttonHover,
        pressed && !disableMotion && !reduceMotion && !isDisabled && styles.buttonPressed,
        isDisabled && styles.buttonDisabled,
      ]}
    >
      <Text style={[styles.buttonText, styles[`buttonText_${variant}`], small && styles.buttonTextSmall]}>
        {loading ? `${title} ...` : title}
      </Text>
    </Pressable>
  );
}

function AnimatedModalCard({ style, children }) {
  const reduceMotion = React.useContext(MotionContext);
  const anim = useRef(new Animated.Value(reduceMotion ? 1 : 0)).current;

  useEffect(() => {
    if (reduceMotion) {
      anim.setValue(1);
      return;
    }
    anim.setValue(0);
    Animated.timing(anim, {
      toValue: 1,
      duration: 190,
      easing: Easing.out(Easing.cubic),
      useNativeDriver: true,
    }).start();
  }, [reduceMotion, anim]);

  const scale = anim.interpolate({ inputRange: [0, 1], outputRange: [0.95, 1] });
  return (
    <Animated.View style={[style, !reduceMotion && { opacity: anim, transform: [{ scale }] }]}>
      {children}
    </Animated.View>
  );
}

function AnimatedSection({ transitionKey, children }) {
  const reduceMotion = React.useContext(MotionContext);
  const anim = useRef(new Animated.Value(reduceMotion ? 1 : 0)).current;

  useEffect(() => {
    if (reduceMotion) {
      anim.setValue(1);
      return;
    }
    anim.setValue(0);
    Animated.timing(anim, {
      toValue: 1,
      duration: 220,
      easing: Easing.out(Easing.cubic),
      useNativeDriver: true,
    }).start();
  }, [transitionKey, reduceMotion, anim]);

  const translateY = anim.interpolate({ inputRange: [0, 1], outputRange: [8, 0] });
  return (
    <Animated.View style={!reduceMotion ? { opacity: anim, transform: [{ translateY }] } : undefined}>
      {children}
    </Animated.View>
  );
}

function HoverTableRow({ style, children }) {
  const { styles } = React.useContext(ThemeContext);
  const reduceMotion = React.useContext(MotionContext);
  const [hovered, setHovered] = useState(false);
  return (
    <View
      {...(Platform.OS === 'web' ? {
        onPointerEnter: () => setHovered(true),
        onPointerLeave: () => setHovered(false),
      } : {})}
      style={[
        styles.tableRow,
        style,
        !reduceMotion && Platform.OS === 'web' && styles.motionTransition,
        hovered && Platform.OS === 'web' && styles.tableRowHover,
      ]}
    >
      {children}
    </View>
  );
}

function DropdownArrow({ open }) {
  const { styles } = React.useContext(ThemeContext);
  const reduceMotion = React.useContext(MotionContext);
  const anim = useRef(new Animated.Value(open ? 1 : 0)).current;

  useEffect(() => {
    if (reduceMotion) {
      anim.setValue(open ? 1 : 0);
      return;
    }
    Animated.timing(anim, {
      toValue: open ? 1 : 0,
      duration: 160,
      easing: Easing.out(Easing.cubic),
      useNativeDriver: true,
    }).start();
  }, [open, reduceMotion, anim]);

  const rotate = anim.interpolate({ inputRange: [0, 1], outputRange: ['0deg', '180deg'] });
  return (
    <Animated.Text style={[styles.selectControlArrow, { transform: [{ rotate }] }]}>
      ⌄
    </Animated.Text>
  );
}

function AnimatedDropdown({ open, style, children }) {
  const reduceMotion = React.useContext(MotionContext);
  const [mounted, setMounted] = useState(open);
  const anim = useRef(new Animated.Value(open ? 1 : 0)).current;

  useEffect(() => {
    if (open) {
      setMounted(true);
      if (reduceMotion) {
        anim.setValue(1);
        return;
      }
      anim.setValue(0);
      Animated.timing(anim, {
        toValue: 1,
        duration: 170,
        easing: Easing.out(Easing.cubic),
        useNativeDriver: true,
      }).start();
    } else if (mounted) {
      if (reduceMotion) {
        anim.setValue(0);
        setMounted(false);
        return;
      }
      Animated.timing(anim, {
        toValue: 0,
        duration: 130,
        easing: Easing.in(Easing.cubic),
        useNativeDriver: true,
      }).start(({ finished }) => {
        if (finished) setMounted(false);
      });
    }
  }, [open, reduceMotion, anim, mounted]);

  if (!mounted) return null;
  const translateY = anim.interpolate({ inputRange: [0, 1], outputRange: [-6, 0] });
  return (
    <Animated.View style={[style, !reduceMotion && { opacity: anim, transform: [{ translateY }] }]}>
      {children}
    </Animated.View>
  );
}

function AnimatedProgressBar({ progress = 0, tone = 'blue', label }) {
  const { styles } = React.useContext(ThemeContext);
  const reduceMotion = React.useContext(MotionContext);
  const clamped = Math.max(0, Math.min(1, Number(progress) || 0));
  const anim = useRef(new Animated.Value(reduceMotion ? clamped : 0)).current;

  useEffect(() => {
    if (reduceMotion) {
      anim.setValue(clamped);
      return;
    }
    Animated.timing(anim, {
      toValue: clamped,
      duration: 420,
      easing: Easing.out(Easing.cubic),
      useNativeDriver: false,
    }).start();
  }, [clamped, reduceMotion, anim]);

  const widthPercent = anim.interpolate({ inputRange: [0, 1], outputRange: ['0%', '100%'] });
  return (
    <View style={styles.progressWrap}>
      {!!label && <View style={styles.progressHeader}><Text style={styles.progressLabel}>{label}</Text><Text style={styles.progressPercent}>{Math.round(clamped * 100)}%</Text></View>}
      <View style={styles.progressTrack}>
        <Animated.View style={[styles.progressFill, styles[`progressFill_${tone}`], { width: widthPercent }]} />
      </View>
    </View>
  );
}

function ToastBanner({ toast, onDismiss }) {
  const { styles } = React.useContext(ThemeContext);
  const reduceMotion = React.useContext(MotionContext);
  const anim = useRef(new Animated.Value(0)).current;

  useEffect(() => {
    if (!toast) return;
    if (reduceMotion) {
      anim.setValue(1);
      return;
    }
    anim.setValue(0);
    Animated.timing(anim, {
      toValue: 1,
      duration: 210,
      easing: Easing.out(Easing.cubic),
      useNativeDriver: true,
    }).start();
  }, [toast, reduceMotion, anim]);

  if (!toast) return null;
  const icons = { success: '✓', warning: '!', error: '!', information: 'i' };
  const translateY = anim.interpolate({ inputRange: [0, 1], outputRange: [-14, 0] });
  return (
    <View pointerEvents="box-none" style={styles.toastHost}>
      <Animated.View style={[styles.toastCard, styles[`toastCard_${toast.type}`], !reduceMotion && { opacity: anim, transform: [{ translateY }] }]}>
        <View style={[styles.toastBadge, styles[`toastBadge_${toast.type}`]]}>
          <Text style={[styles.toastBadgeText, styles[`toastBadgeText_${toast.type}`]]}>{icons[toast.type] || icons.information}</Text>
        </View>
        <View style={styles.toastBody}>
          <Text style={styles.toastTitle}>{toast.title}</Text>
          <Text numberOfLines={3} style={styles.toastMessage}>{toast.message}</Text>
        </View>
        <Pressable onPress={onDismiss} style={styles.toastClose} accessibilityRole="button" accessibilityLabel="Dismiss notification">
          <Text style={styles.toastCloseText}>✕</Text>
        </Pressable>
      </Animated.View>
    </View>
  );
}

function InAppDialog({ dialog, busy, onDismiss, onAction }) {
  const { styles } = React.useContext(ThemeContext);
  if (!dialog) return null;
  const isConfirmation = dialog.type === 'confirmation';
  const stylesByType = {
    success: [styles.feedbackIcon, styles.feedbackIcon_success],
    warning: [styles.feedbackIcon, styles.feedbackIcon_warning],
    error: [styles.feedbackIcon, styles.feedbackIcon_error],
    information: [styles.feedbackIcon, styles.feedbackIcon_information],
    confirmation: [styles.feedbackIcon, styles.feedbackIcon_confirmation],
  };
  const icons = { success: '✓', warning: '!', error: '!', information: 'i', confirmation: '?' };
  const destructive = /(delete|remove|deactivate)/i.test(dialog.actionLabel || '');
  return (
    <View style={styles.modalBackdrop}>
      <AnimatedModalCard style={styles.feedbackCard}>
        <View style={styles.feedbackHead}>
          <View style={stylesByType[dialog.type] || stylesByType.information}>
            <Text style={[styles.feedbackIconText, styles[`feedbackIconText_${dialog.type}`]]}>{icons[dialog.type] || icons.information}</Text>
          </View>
          <View style={styles.feedbackHeading}>
            <Text style={styles.feedbackTitle}>{dialog.title}</Text>
            <Text style={styles.feedbackType}>{isConfirmation ? 'CONFIRMATION' : String(dialog.type || 'information').toUpperCase()}</Text>
          </View>
        </View>
        <Text style={styles.feedbackMessage}>{dialog.message}</Text>
        <View style={styles.feedbackActions}>
          {isConfirmation && <Button title="Cancel" variant="outline" disabled={busy} onPress={onDismiss} />}
          <Button
            title={isConfirmation ? dialog.actionLabel || 'Confirm' : dialog.actionLabel || 'Close'}
            variant={isConfirmation && destructive ? 'danger' : 'primary'}
            loading={busy}
            onPress={onAction}
          />
        </View>
      </AnimatedModalCard>
    </View>
  );
}

function Badge({ children, tone = 'blue' }) {
  const { styles } = React.useContext(ThemeContext);
  const reduceMotion = React.useContext(MotionContext);
  return (
    <View style={[styles.badge, styles[`badge_${tone}`], !reduceMotion && Platform.OS === 'web' && styles.motionTransition]}>
      <Text style={[styles.badgeText, styles[`badgeText_${tone}`]]}>{children}</Text>
    </View>
  );
}

function Field({ label, value, onChangeText, placeholder, secureTextEntry, keyboardType, multiline, editable = true, inputType, min, trailingAction, error, leadingText, dark = false, compact = false, disableMotion = false }) {
  const { colors: COLORS, styles } = React.useContext(ThemeContext);
  const [focused, setFocused] = useState(false);
  const reduceMotion = React.useContext(MotionContext);
  return (
    <View style={[styles.field, compact && styles.fieldCompact]}>
      <Text style={[styles.fieldLabel, dark && styles.darkFieldLabel, compact && styles.fieldLabelCompact]}>{label}</Text>
      <View style={[trailingAction && styles.inputWithAction, leadingText && { flexDirection: 'row', alignItems: 'center' }]}>
        {leadingText ? (
          <View style={[styles.input, { width: 'auto', paddingHorizontal: 12, marginRight: 8, backgroundColor: COLORS.surfaceAlt, justifyContent: 'center' }]} pointerEvents="none">
            <Text style={{ color: COLORS.ink, fontWeight: '600' }}>{leadingText}</Text>
          </View>
        ) : null}
        <TextInput
          value={value}
          onChangeText={onChangeText}
          placeholder={placeholder || label}
          placeholderTextColor={COLORS.muted}
          secureTextEntry={secureTextEntry}
          keyboardType={keyboardType}
          multiline={multiline}
          editable={editable}
          selectTextOnFocus={editable}
          pointerEvents={editable ? 'auto' : 'none'}
          onFocus={() => setFocused(true)}
          onBlur={() => setFocused(false)}
          {...(Platform.OS === 'web' && inputType ? { type: inputType, min } : {})}
          style={[
            styles.input,
            dark && styles.darkInput,
            compact && styles.inputCompact,
            leadingText && { flex: 1 },
            multiline && styles.inputMultiline,
            trailingAction && styles.inputWithActionField,
            !disableMotion && !reduceMotion && Platform.OS === 'web' && styles.inputMotion,
            focused && editable && styles.inputFocused,
            Boolean(error) && { borderColor: COLORS.red },
          ]}
        />
        {trailingAction}
      </View>
      {error ? <Text style={{ color: COLORS.red, fontSize: 12, marginTop: 4 }}>{error}</Text> : null}
    </View>
  );
}

/**
 * Date input with an inline collapsible calendar & year picker
 * that works consistently across web, iOS, and Android.
 */
function DatePickerField({
  label,
  value,
  onChangeText,
  placeholder = 'YYYY-MM-DD',
  maxDate,
  minDate,
  defaultDate,
  minYear = 1940,
  maxYearOffset = 0,
  calendarLabel = 'date',
  error,
}) {
  const { colors: COLORS, styles } = React.useContext(ThemeContext);
  const [open, setOpen] = useState(false);
  const [pickingYear, setPickingYear] = useState(false);

  const parseDateOrDefault = (dateStr) => {
    if (isValidLocalDateKey(dateStr)) {
      const [y, m] = dateStr.split('-').map(Number);
      return new Date(y, m - 1, 1);
    }
    if (isValidLocalDateKey(defaultDate)) {
      const [y, m] = defaultDate.split('-').map(Number);
      return new Date(y, m - 1, 1);
    }
    return new Date(1995, 0, 1);
  };

  const [viewDate, setViewDate] = useState(() => parseDateOrDefault(value));

  const toggleCalendar = () => {
    if (!open) {
      setViewDate(parseDateOrDefault(value));
      setPickingYear(false);
    }
    setOpen((prev) => !prev);
  };

  const viewYear = viewDate.getFullYear();
  const viewMonth = viewDate.getMonth();
  const maxYear = isValidLocalDateKey(maxDate)
    ? Number(maxDate.slice(0, 4))
    : new Date().getFullYear() + maxYearOffset;
  const years = Array.from({ length: Math.max(1, maxYear - minYear + 1) }, (_, index) => maxYear - index);
  const weeks = calendarWeeks(viewDate);

  const shiftMonth = (offset) => {
    setViewDate(new Date(viewYear, viewMonth + offset, 1));
  };

  const selectYear = (year) => {
    setViewDate(new Date(year, viewMonth, 1));
    setPickingYear(false);
  };

  return (
    <View>
      <Field
        label={label}
        value={value}
        onChangeText={onChangeText}
        placeholder={placeholder}
        trailingAction={
          <Pressable
            onPress={toggleCalendar}
            style={styles.passwordVisibility}
            accessibilityRole="button"
            accessibilityLabel={open ? `Close ${calendarLabel} calendar` : `Open ${calendarLabel} calendar`}
          >
            <Text style={styles.passwordVisibilityText}>{open ? 'Close' : 'Calendar'}</Text>
          </Pressable>
        }
      />
      {open && (
        <View style={styles.dobCalendarCard}>
          <View style={styles.dobCalendarHeader}>
            <Button title="‹" variant="outline" small onPress={() => shiftMonth(-1)} />
            <Pressable
              onPress={() => setPickingYear((prev) => !prev)}
              style={styles.dobYearToggle}
              accessibilityRole="button"
              accessibilityLabel="Select birth year"
            >
              <Text style={styles.dobCalendarTitle}>
                {viewDate.toLocaleString('en-US', { month: 'long', year: 'numeric' })}
              </Text>
              <Text style={styles.dobYearToggleHint}>{pickingYear ? 'Days ▾' : 'Year ▾'}</Text>
            </Pressable>
            <Button title="›" variant="outline" small onPress={() => shiftMonth(1)} />
          </View>
          {pickingYear ? (
            <ScrollView style={styles.dobYearScroll} nestedScrollEnabled>
              <View style={styles.dobYearGrid}>
                {years.map((year) => {
                  const active = year === viewYear;
                  return (
                    <Pressable
                      key={year}
                      onPress={() => selectYear(year)}
                      style={[styles.dobYearCell, active && styles.dobYearCellActive]}
                    >
                      <Text style={[styles.dobYearText, active && styles.dobYearTextActive]}>{year}</Text>
                    </Pressable>
                  );
                })}
              </View>
            </ScrollView>
          ) : (
            <>
              <View style={styles.calendarWeek}>
                {['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'].map((day) => (
                  <Text key={day} style={styles.calendarWeekday}>{day}</Text>
                ))}
              </View>
              {weeks.map((week, weekIndex) => (
                <View key={`dob-week-${weekIndex}`} style={styles.calendarWeek}>
                  {week.map((day, dayIndex) => {
                    if (!day) return <View key={`dob-blank-${weekIndex}-${dayIndex}`} style={styles.dobDayBlank} />;
                    const dateKey = localDateKey(new Date(viewYear, viewMonth, day));
                    const isSelected = value === dateKey;
                    const isDisabled = Boolean((maxDate && dateKey > maxDate) || (minDate && dateKey < minDate));
                    return (
                      <Pressable
                        key={dateKey}
                        disabled={isDisabled}
                        onPress={() => {
                          onChangeText(dateKey);
                          setOpen(false);
                        }}
                        style={[
                          styles.dobDayCell,
                          isSelected && styles.dobDaySelected,
                          isDisabled && styles.dobDayDisabled,
                        ]}
                      >
                        <Text
                          style={[
                            styles.dobDayText,
                            isSelected && styles.dobDayTextSelected,
                            isDisabled && styles.dobDayTextDisabled,
                          ]}
                        >
                          {day}
                        </Text>
                      </Pressable>
                    );
                  })}
                </View>
              ))}
            </>
          )}
        </View>
      )}
      {error ? <Text style={{ color: COLORS.red, fontSize: 12, marginTop: 4 }}>{error}</Text> : null}
    </View>
  );
}

function DobPickerField({ label, value, onChangeText, maxDate, error }) {
  const { colors: COLORS } = React.useContext(ThemeContext);
  return (
    <View>
      <DatePickerField
        label={label}
        value={value}
        onChangeText={(text) => onChangeText(String(text || '').replace(/[^0-9-]/g, '').slice(0, 10))}
        maxDate={maxDate}
        calendarLabel="date of birth"
      />
      {error ? <Text style={{ color: COLORS.red, fontSize: 12, marginTop: -8, marginBottom: 8 }}>{error}</Text> : null}
    </View>
  );
}

function AttendanceReportPeriodPicker({ value, onChange }) {
  const { styles } = React.useContext(ThemeContext);
  const [openPicker, setOpenPicker] = useState('');
  const monthNames = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  const match = String(value || '').match(/^(\d{4})-(\d{2})$/);
  const year = match ? Number(match[1]) : new Date().getFullYear();
  const month = match ? Number(match[2]) : new Date().getMonth() + 1;
  const currentYear = new Date().getFullYear();
  const years = Array.from({ length: Math.max(1, currentYear - 1940 + 1) }, (_, index) => currentYear - index);
  const updatePeriod = (nextMonth, nextYear) => {
    onChange(`${nextYear}-${String(nextMonth).padStart(2, '0')}`);
  };

  return (
    <View style={styles.reportPeriodPicker}>
      <View style={styles.reportPeriodField}>
        <Text style={styles.fieldLabel}>Month</Text>
        <Pressable
          onPress={() => setOpenPicker((current) => current === 'month' ? '' : 'month')}
          style={styles.selectControl}
          accessibilityRole="button"
          accessibilityState={{ expanded: openPicker === 'month' }}
        >
          <Text style={styles.selectControlText}>{monthNames[month - 1] || monthNames[0]}</Text>
          <DropdownArrow open={openPicker === 'month'} />
        </Pressable>
        <AnimatedDropdown open={openPicker === 'month'}>
          <ScrollView style={styles.reportPeriodOptions} nestedScrollEnabled showsVerticalScrollIndicator>
            {monthNames.map((monthName, index) => {
              const isSelected = month === index + 1;
              return (
                <Pressable
                  key={monthName}
                  onPress={() => {
                    updatePeriod(index + 1, year);
                    setOpenPicker('');
                  }}
                  style={[styles.selectOption, isSelected && styles.selectOptionActive]}
                >
                  <Text style={[styles.selectOptionText, isSelected && styles.selectOptionTextActive]}>{monthName}</Text>
                </Pressable>
              );
            })}
          </ScrollView>
        </AnimatedDropdown>
      </View>
      <View style={styles.reportPeriodField}>
        <Text style={styles.fieldLabel}>Year</Text>
        <Pressable
          onPress={() => setOpenPicker((current) => current === 'year' ? '' : 'year')}
          style={styles.selectControl}
          accessibilityRole="button"
          accessibilityState={{ expanded: openPicker === 'year' }}
        >
          <Text style={styles.selectControlText}>{year}</Text>
          <DropdownArrow open={openPicker === 'year'} />
        </Pressable>
        <AnimatedDropdown open={openPicker === 'year'}>
          <ScrollView style={styles.reportPeriodOptions} nestedScrollEnabled showsVerticalScrollIndicator>
            {years.map((yearOption) => {
              const isSelected = year === yearOption;
              return (
                <Pressable
                  key={yearOption}
                  onPress={() => {
                    updatePeriod(month, yearOption);
                    setOpenPicker('');
                  }}
                  style={[styles.selectOption, isSelected && styles.selectOptionActive]}
                >
                  <Text style={[styles.selectOptionText, isSelected && styles.selectOptionTextActive]}>{yearOption}</Text>
                </Pressable>
              );
            })}
          </ScrollView>
        </AnimatedDropdown>
      </View>
    </View>
  );
}

/**
 * Searchable dropdown for selecting loan recipients:
 * multi-select with removable chips for Employees, single-select for Admins.
 */
function LoanRecipientPicker({ personType, people = [], selectedIds = [], onChangeSelectedIds, loanBalanceFn, error = '' }) {
  const { colors: COLORS, styles } = React.useContext(ThemeContext);
  const isEmployee = personType !== 'admin';
  const [open, setOpen] = useState(false);
  const [query, setQuery] = useState('');

  useEffect(() => {
    setOpen(false);
    setQuery('');
  }, [personType]);

  const normalizedQuery = query.trim().toLowerCase();
  const idLabel = (person) => (isEmployee ? displayEmployeeId(person) : displayAdminId(person));
  const filtered = people.filter((person) => {
    if (!normalizedQuery) return true;
    return `${person.name} ${idLabel(person)}`.toLowerCase().includes(normalizedQuery);
  });
  const selectedPeople = people.filter((person) => selectedIds.includes(person.id));

  const togglePerson = (person) => {
    if (isEmployee) {
      if (selectedIds.includes(person.id)) {
        onChangeSelectedIds(selectedIds.filter((selectedId) => selectedId !== person.id));
      } else {
        onChangeSelectedIds([...selectedIds, person.id]);
      }
    } else {
      onChangeSelectedIds([person.id]);
      setOpen(false);
    }
  };

  const removeSelected = (personId) => {
    onChangeSelectedIds(selectedIds.filter((selectedId) => selectedId !== personId));
  };

  return (
    <View style={styles.field}>
      <Text style={styles.fieldLabel}>{isEmployee ? 'Select Employee' : 'Select Admin'}</Text>
      {!!selectedPeople.length && (
        <View style={styles.selectedChipsWrap}>
          {selectedPeople.map((person) => (
            <View key={person.id} style={styles.selectedChip}>
              <Text style={styles.selectedChipText}>{person.name} · {idLabel(person)}</Text>
              <Pressable
                onPress={() => removeSelected(person.id)}
                style={styles.selectedChipRemove}
                accessibilityRole="button"
                accessibilityLabel={`Remove ${person.name}`}
              >
                <Text style={styles.selectedChipRemoveText}>✕</Text>
              </Pressable>
            </View>
          ))}
        </View>
      )}
      <Pressable
        onPress={() => setOpen((current) => !current)}
        style={styles.selectControl}
        accessibilityRole="button"
      >
        <Text numberOfLines={1} style={styles.selectControlText}>
          {selectedPeople.length
            ? isEmployee
              ? `${selectedPeople.length} employee(s) selected`
              : `${selectedPeople[0].name} · ${idLabel(selectedPeople[0])}`
            : isEmployee ? 'Select Employee...' : 'Select Admin...'}
        </Text>
        <DropdownArrow open={open} />
      </Pressable>
      <AnimatedDropdown open={open} style={styles.inlineDropdownPanel}>
        <TextInput
          value={query}
          onChangeText={setQuery}
          placeholder={isEmployee ? 'Search by employee name or ID (e.g. EMP001)' : 'Search by admin name or ID'}
          placeholderTextColor={COLORS.muted}
          style={styles.inlineDropdownSearch}
        />
        <ScrollView style={styles.inlineDropdownList} nestedScrollEnabled showsVerticalScrollIndicator>
          {filtered.map((person) => {
            const selected = selectedIds.includes(person.id);
            const hasActiveLoan = loanBalanceFn(person) > 0;
            return (
              <Pressable
                key={person.id}
                disabled={hasActiveLoan}
                onPress={() => togglePerson(person)}
                style={[
                  styles.selectOption,
                  selected && styles.selectOptionActive,
                  hasActiveLoan && styles.inlineDropdownOptionDisabled,
                ]}
              >
                <View style={{ flex: 1 }}>
                  <Text style={[styles.selectOptionText, selected && styles.selectOptionTextActive, hasActiveLoan && styles.disabledText]}>
                    {person.name} · {idLabel(person)}
                  </Text>
                </View>
                {hasActiveLoan ? (
                  <Badge tone="amber">Active loan</Badge>
                ) : (
                  <Text style={[styles.inlineDropdownCheck, selected && styles.inlineDropdownCheckActive]}>
                    {selected ? '✓' : ''}
                  </Text>
                )}
              </Pressable>
            );
          })}
          {!filtered.length && <Empty text={`No matching ${isEmployee ? 'employees' : 'admins'} found.`} />}
        </ScrollView>
      </AnimatedDropdown>
      {error ? <Text style={{ color: COLORS.red, fontSize: 12, marginTop: 4 }}>{error}</Text> : null}
    </View>
  );
}

function PaymentMethodFields({ method, details = {}, amount, onMethodChange, onDetailsChange, bankDetails, onBankDetailsUpdate }) {
  const { styles } = React.useContext(ThemeContext);
  const update = (field, value) => onDetailsChange({ ...details, [field]: value });
  const [neftEditing, setNeftEditing] = React.useState(false);

  React.useEffect(() => {
    if (method === 'NEFT' && bankDetails && !neftEditing) {
      const autofilled = {
        ...details,
        accountHolder: bankDetails.accountHolderName || '',
        bankName: bankDetails.bankName || '',
        accountNumber: bankDetails.accountNumber || '',
        ifsc: bankDetails.ifscCode || '',
        branchName: bankDetails.branchName || '',
      };
      onDetailsChange(autofilled);
    }
  }, [method, neftEditing, bankDetails]);

  const handleSaveNeftEdit = () => {
    if (onBankDetailsUpdate) {
      const saved = onBankDetailsUpdate({
        accountHolderName: details.accountHolder || '',
        bankName: details.bankName || '',
        accountNumber: details.accountNumber || '',
        ifscCode: details.ifsc || '',
        branchName: details.branchName || '',
      });
      if (saved === false) return;
    }
    setNeftEditing(false);
  };

  return (
    <View style={styles.paymentForm}>
      <Text style={styles.fieldLabel}>Payment method</Text>
      <View style={styles.choiceRow}>{['NEFT', 'UPI', 'Cash'].map((option) => <Pressable key={option} onPress={() => { onMethodChange(option); setNeftEditing(false); }} style={[styles.choice, method === option && styles.choiceActive]}><Text style={[styles.choiceText, method === option && styles.choiceTextActive]}>{option}</Text></Pressable>)}</View>
      {amount !== undefined && amount !== null && <Text style={styles.calculatedNet}>Payment amount: {money(amount)}</Text>}
      {!!method && (
        <DatePickerField
          label="Payment date · YYYY-MM-DD"
          value={details.paymentDate || ''}
          onChangeText={(value) => update('paymentDate', value)}
          placeholder={currentDate()}
          defaultDate={currentDate()}
          minYear={2020}
          maxYearOffset={2}
          calendarLabel="payment date"
        />
      )}
      {method === 'NEFT' && <>
        <View style={styles.neftAutofillBox}>
          <View style={styles.neftCardHeader}>
            <Text style={styles.neftAutofillLabel}>Bank Transfer Details</Text>
            {!neftEditing && bankDetails && (
              <Pressable onPress={() => setNeftEditing(true)} style={styles.neftEditBtn} accessibilityRole="button">
                <Text style={styles.neftEditBtnText}>✏ Edit bank details</Text>
              </Pressable>
            )}
          </View>
          {!neftEditing && bankDetails ? (
            <View style={styles.neftDetailsList}>
              {[
                ['Account Holder Name', bankDetails.accountHolderName || '—'],
                ['Bank Name', bankDetails.bankName || '—'],
                ['Account Number', bankDetails.accountNumber || '—'],
                ['IFSC Code', bankDetails.ifscCode || '—'],
                ['Branch Name', bankDetails.branchName || '—'],
              ].map(([rowLabel, rowValue], index, rows) => (
                <View key={rowLabel} style={[styles.neftDetailRow, index === rows.length - 1 && styles.neftDetailRowLast]}>
                  <Text style={styles.neftDetailLabel}>{rowLabel}</Text>
                  <Text style={styles.neftDetailValue}>{rowValue}</Text>
                </View>
              ))}
            </View>
          ) : (
            <View style={styles.neftEditFields}>
              <Field label="Account holder" value={details.accountHolder || ''} onChangeText={(value) => update('accountHolder', sanitizeLettersAndSpacesInput(value))} />
              <Field label="Bank name" value={details.bankName || ''} onChangeText={(value) => update('bankName', sanitizeLettersAndSpacesInput(value))} />
              <Field label="Account number" value={details.accountNumber || ''} onChangeText={(value) => update('accountNumber', sanitizeBankAccountNumberInput(value))} keyboardType="numeric" />
              <Field label="IFSC code" value={details.ifsc || ''} onChangeText={(value) => update('ifsc', sanitizePatternInput(value, 'LLLLDDDDDDD'))} />
              <Field label="Branch name" value={details.branchName || ''} onChangeText={(value) => update('branchName', sanitizeLettersAndSpacesInput(value))} />
              {neftEditing && onBankDetailsUpdate && (
                <View style={styles.rowActions}>
                  <Pressable onPress={handleSaveNeftEdit} style={[styles.button, styles.button_soft, styles.buttonSmall]}>
                    <Text style={[styles.buttonText, styles.buttonText_soft, styles.buttonTextSmall]}>Save & update profile bank</Text>
                  </Pressable>
                  <Pressable onPress={() => setNeftEditing(false)} style={[styles.button, styles.button_outline, styles.buttonSmall]}>
                    <Text style={[styles.buttonText, styles.buttonText_outline, styles.buttonTextSmall]}>Cancel</Text>
                  </Pressable>
                </View>
              )}
            </View>
          )}
        </View>
        <View style={styles.neftUtrWrap}>
          <Field label="UTR / transaction reference" value={details.transactionReference || ''} onChangeText={(value) => update('transactionReference', sanitizeTransactionReferenceInput(value))} />
        </View>
      </>}
      {method === 'UPI' && <>
        <Text style={styles.bodyText}>Complete the UPI transfer outside this demo, then record its transaction reference.</Text>
        <Text style={styles.fieldLabel}>UPI app</Text>
        <View style={styles.choiceRow}>{['Google Pay', 'PhonePe', 'Paytm', 'BHIM', 'Other'].map((provider) => <Pressable key={provider} onPress={() => update('upiProvider', provider)} style={[styles.choice, details.upiProvider === provider && styles.choiceActive]}><Text style={[styles.choiceText, details.upiProvider === provider && styles.choiceTextActive]}>{provider}</Text></Pressable>)}</View>
        <Field label="Beneficiary UPI ID" value={details.upiId || ''} onChangeText={(value) => update('upiId', sanitizeUpiIdInput(value))} keyboardType="email-address" placeholder="name@bank" />
        <Field label="UPI transaction reference" value={details.transactionReference || ''} onChangeText={(value) => update('transactionReference', sanitizeTransactionReferenceInput(value))} />
      </>}
      {method === 'Cash' && <>
        <Text style={styles.bodyText}>Record the cash handover manually. Mark as paid after handing over the amount.</Text>
        <Field label="Received by" value={details.receivedBy || ''} onChangeText={(value) => update('receivedBy', value)} />
        <Field label="Receipt / voucher number" value={details.receiptNumber || ''} onChangeText={(value) => update('receiptNumber', value)} />
        <Field label="Cash payment notes (optional)" value={details.notes || ''} onChangeText={(value) => update('notes', value)} />
      </>}
    </View>
  );
}

function SectionTitle({ title, subtitle, action }) {
  const { styles } = React.useContext(ThemeContext);
  return (
    <View style={styles.sectionHeading}>
      <View style={{ flex: 1 }}>
        <Text style={styles.sectionTitle}>{title}</Text>
        {!!subtitle && <Text style={styles.sectionSubtitle}>{subtitle}</Text>}
      </View>
      {action}
    </View>
  );
}

function Metric({ label, value, detail, tone = 'blue', index = 0 }) {
  const { styles } = React.useContext(ThemeContext);
  const [hovered, setHovered] = useState(false);
  const reduceMotion = React.useContext(MotionContext);
  const entrance = useRef(new Animated.Value(reduceMotion ? 1 : 0)).current;
  const [displayValue, setDisplayValue] = useState(value);

  useEffect(() => {
    if (reduceMotion) {
      entrance.setValue(1);
      return;
    }
    entrance.setValue(0);
    Animated.timing(entrance, {
      toValue: 1,
      duration: 240,
      delay: Math.min(index, 6) * 55,
      easing: Easing.out(Easing.cubic),
      useNativeDriver: true,
    }).start();
  }, [reduceMotion, index, entrance]);

  useEffect(() => {
    if (reduceMotion) {
      setDisplayValue(value);
      return;
    }
    const raw = typeof value === 'number' ? String(value) : String(value ?? '');
    const isCurrency = raw.trim().startsWith('₹');
    const numericMatch = raw.replace(/,/g, '').match(/^-?₹?\s*(-?\d+(?:\.\d+)?)$/);
    const target = typeof value === 'number' ? value : (numericMatch ? Number(numericMatch[1]) : NaN);
    if (!Number.isFinite(target) || target === 0) {
      setDisplayValue(value);
      return;
    }
    let frameId = null;
    const duration = 480;
    const start = Date.now();
    const tick = () => {
      const elapsed = Date.now() - start;
      const progress = Math.min(1, elapsed / duration);
      const eased = 1 - Math.pow(1 - progress, 3);
      const current = Math.round(target * eased);
      if (progress >= 1) {
        setDisplayValue(value);
        return;
      }
      setDisplayValue(isCurrency ? money(current) : current);
      if (typeof requestAnimationFrame === 'function') {
        frameId = requestAnimationFrame(tick);
      } else {
        frameId = setTimeout(tick, 16);
      }
    };
    tick();
    return () => {
      if (frameId !== null) {
        if (typeof cancelAnimationFrame === 'function') cancelAnimationFrame(frameId);
        else clearTimeout(frameId);
      }
    };
  }, [value, reduceMotion]);

  const translateY = entrance.interpolate({ inputRange: [0, 1], outputRange: [12, 0] });
  return (
    <Animated.View
      {...(Platform.OS === 'web' ? {
        onPointerEnter: () => setHovered(true),
        onPointerLeave: () => setHovered(false),
      } : {})}
      style={[
        styles.metric,
        styles[`metric_${tone}`],
        !reduceMotion && { opacity: entrance, transform: [{ translateY }] },
        !reduceMotion && Platform.OS === 'web' && styles.motionTransition,
        hovered && !reduceMotion && Platform.OS === 'web' && styles.metricHover,
      ]}
    >
      <View style={[styles.metricMark, styles[`mark_${tone}`]]} />
      <Text style={[styles.metricLabel, styles[`metricLabel_${tone}`]]}>{label}</Text>
      <Text style={[styles.metricValue, styles[`metricValue_${tone}`]]}>{displayValue}</Text>
      <Text style={[styles.metricDetail, styles[`metricDetail_${tone}`]]}>{detail}</Text>
    </Animated.View>
  );
}

function Empty({ text, icon = '◌' }) {
  const { styles } = React.useContext(ThemeContext);
  const reduceMotion = React.useContext(MotionContext);
  const anim = useRef(new Animated.Value(reduceMotion ? 1 : 0)).current;

  useEffect(() => {
    if (reduceMotion) {
      anim.setValue(1);
      return;
    }
    anim.setValue(0);
    Animated.timing(anim, {
      toValue: 1,
      duration: 210,
      easing: Easing.out(Easing.cubic),
      useNativeDriver: true,
    }).start();
  }, [text, reduceMotion, anim]);

  const translateY = anim.interpolate({ inputRange: [0, 1], outputRange: [6, 0] });
  return (
    <Animated.View style={[styles.empty, !reduceMotion && { opacity: anim, transform: [{ translateY }] }]}>
      <View style={styles.emptyIconWrap}><Text style={styles.emptyIcon}>{icon}</Text></View>
      <Text style={styles.emptyText}>{text}</Text>
    </Animated.View>
  );
}

function CinematicLoginBackdrop({ isDark }) {
  const { styles } = React.useContext(ThemeContext);
  const reduceMotion = React.useContext(MotionContext);
  const driftA = useRef(new Animated.Value(0)).current;
  const driftB = useRef(new Animated.Value(0)).current;
  const particleAnim = useRef(new Animated.Value(0)).current;

  useEffect(() => {
    if (reduceMotion) return;
    const loopA = Animated.loop(
      Animated.sequence([
        Animated.timing(driftA, { toValue: 1, duration: 7500, easing: Easing.inOut(Easing.sin), useNativeDriver: true }),
        Animated.timing(driftA, { toValue: 0, duration: 7500, easing: Easing.inOut(Easing.sin), useNativeDriver: true }),
      ]),
    );
    const loopB = Animated.loop(
      Animated.sequence([
        Animated.timing(driftB, { toValue: 1, duration: 9200, easing: Easing.inOut(Easing.sin), useNativeDriver: true }),
        Animated.timing(driftB, { toValue: 0, duration: 9200, easing: Easing.inOut(Easing.sin), useNativeDriver: true }),
      ]),
    );
    const loopP = Animated.loop(
      Animated.timing(particleAnim, { toValue: 1, duration: 8000, easing: Easing.linear, useNativeDriver: true }),
    );
    loopA.start();
    loopB.start();
    loopP.start();
    return () => {
      loopA.stop();
      loopB.stop();
      loopP.stop();
    };
  }, [reduceMotion, driftA, driftB, particleAnim]);

  if (reduceMotion) return null;

  const orbATranslateX = driftA.interpolate({ inputRange: [0, 1], outputRange: [-18, 22] });
  const orbATranslateY = driftA.interpolate({ inputRange: [0, 1], outputRange: [-12, 16] });
  const orbBTranslateX = driftB.interpolate({ inputRange: [0, 1], outputRange: [20, -24] });
  const orbBTranslateY = driftB.interpolate({ inputRange: [0, 1], outputRange: [14, -18] });
  const particles = [
    { left: '14%', top: '26%', size: 4, delay: 0 },
    { left: '32%', top: '62%', size: 3, delay: 0.2 },
    { left: '48%', top: '34%', size: 5, delay: 0.4 },
    { left: '61%', top: '72%', size: 3, delay: 0.6 },
    { left: '78%', top: '22%', size: 4, delay: 0.15 },
    { left: '88%', top: '58%', size: 3, delay: 0.5 },
  ];

  return (
    <View pointerEvents="none" style={styles.cinematicBackdrop}>
      <Animated.View
        style={[
          styles.auroraOrbCyan,
          !isDark && styles.auroraOrbCyanLight,
          { transform: [{ translateX: orbATranslateX }, { translateY: orbATranslateY }] },
        ]}
      />
      <Animated.View
        style={[
          styles.auroraOrbViolet,
          !isDark && styles.auroraOrbVioletLight,
          { transform: [{ translateX: orbBTranslateX }, { translateY: orbBTranslateY }] },
        ]}
      />
      {particles.map((p, idx) => {
        const y = particleAnim.interpolate({ inputRange: [0, 1], outputRange: [14, -26] });
        const op = particleAnim.interpolate({ inputRange: [0, 0.2, 0.8, 1], outputRange: [0, isDark ? 0.35 : 0.22, isDark ? 0.35 : 0.22, 0] });
        return (
          <Animated.View
            key={idx}
            style={[
              styles.floatingParticle,
              !isDark && styles.floatingParticleLight,
              { left: p.left, top: p.top, width: p.size, height: p.size, borderRadius: p.size / 2, opacity: op, transform: [{ translateY: y }] },
            ]}
          />
        );
      })}
    </View>
  );
}

function LoginPrinterUnit({ isDark }) {
  const { styles } = React.useContext(ThemeContext);
  const reduceMotion = React.useContext(MotionContext);
  const sheetAnim = useRef(new Animated.Value(reduceMotion ? 1 : 0)).current;
  const beamAnim = useRef(new Animated.Value(0)).current;

  useEffect(() => {
    if (reduceMotion) {
      sheetAnim.setValue(1);
      return;
    }
    sheetAnim.setValue(0);
    Animated.timing(sheetAnim, {
      toValue: 1,
      duration: 850,
      delay: 180,
      easing: Easing.out(Easing.cubic),
      useNativeDriver: true,
    }).start();
    const beamLoop = Animated.loop(
      Animated.sequence([
        Animated.timing(beamAnim, { toValue: 1, duration: 2200, easing: Easing.inOut(Easing.cubic), useNativeDriver: true }),
        Animated.timing(beamAnim, { toValue: 0, duration: 2200, easing: Easing.inOut(Easing.cubic), useNativeDriver: true }),
      ]),
    );
    beamLoop.start();
    return () => beamLoop.stop();
  }, [reduceMotion, sheetAnim, beamAnim]);

  const sheetTranslateY = sheetAnim.interpolate({ inputRange: [0, 1], outputRange: [-22, 0] });
  const beamTranslateX = beamAnim.interpolate({ inputRange: [0, 1], outputRange: [0, 210] });

  return (
    <View pointerEvents="none" style={[styles.miniPrinterWrap, !isDark && styles.miniPrinterWrapLight]}>
      <View style={[styles.miniPrinterSlot, !isDark && styles.miniPrinterSlotLight]}>
        <View style={styles.miniPrinterStatusDot} />
        <View style={styles.miniPrinterAperture} />
        {!reduceMotion && <Animated.View style={[styles.miniPrinterCyanBeam, { transform: [{ translateX: beamTranslateX }] }]} />}
      </View>
      <View style={styles.miniPrinterSheetMask}>
        <Animated.View
          style={[
            styles.miniPrinterSheet,
            !isDark && styles.miniPrinterSheetLight,
            !reduceMotion && { opacity: sheetAnim, transform: [{ translateY: sheetTranslateY }] },
          ]}
        >
          <View style={styles.miniSheetCmykRow}>
            <View style={[styles.miniCmykDot, { backgroundColor: '#00B8E8' }]} />
            <View style={[styles.miniCmykDot, { backgroundColor: '#E52A91' }]} />
            <View style={[styles.miniCmykDot, { backgroundColor: '#F6D72F' }]} />
            <View style={[styles.miniCmykDot, { backgroundColor: '#1E293B' }]} />
          </View>
          <Text style={styles.miniSheetBrand}>GUPTHA OFFSET PRINTERS</Text>
          <Text style={styles.miniSheetSub}>ENTERPRISE HRMS PORTAL</Text>
        </Animated.View>
      </View>
    </View>
  );
}

function AnimatedLoginCard({ isDark, wide, children }) {
  const { styles } = React.useContext(ThemeContext);
  const reduceMotion = React.useContext(MotionContext);
  const entrance = useRef(new Animated.Value(reduceMotion ? 1 : 0)).current;
  const glowAnim = useRef(new Animated.Value(0)).current;

  useEffect(() => {
    if (reduceMotion) {
      entrance.setValue(1);
      return;
    }
    entrance.setValue(0);
    Animated.timing(entrance, {
      toValue: 1,
      duration: 420,
      easing: Easing.out(Easing.cubic),
      useNativeDriver: true,
    }).start();
    const glowLoop = Animated.loop(
      Animated.sequence([
        Animated.timing(glowAnim, { toValue: 1, duration: 2200, easing: Easing.inOut(Easing.sin), useNativeDriver: true }),
        Animated.timing(glowAnim, { toValue: 0, duration: 2200, easing: Easing.inOut(Easing.sin), useNativeDriver: true }),
      ]),
    );
    glowLoop.start();
    return () => glowLoop.stop();
  }, [reduceMotion, entrance, glowAnim]);

  const translateY = entrance.interpolate({ inputRange: [0, 1], outputRange: [16, 0] });
  const scale = entrance.interpolate({ inputRange: [0, 1], outputRange: [0.97, 1] });
  const rotateX = entrance.interpolate({ inputRange: [0, 1], outputRange: ['4deg', '0deg'] });
  const glowOpacity = glowAnim.interpolate({ inputRange: [0, 1], outputRange: [0.28, 0.72] });

  return (
    <Animated.View
      style={[
        styles.animatedLoginCardShell,
        !reduceMotion && { opacity: entrance, transform: [{ perspective: 1000 }, { translateY }, { scale }, { rotateX }] },
      ]}
    >
      {!reduceMotion && (
        <Animated.View
          pointerEvents="none"
          style={[
            styles.animatedLoginBorderGlow,
            !isDark && styles.animatedLoginBorderGlowLight,
            { opacity: glowOpacity },
          ]}
        />
      )}
      <View
        style={[
          styles.animatedLoginCard,
          !isDark && styles.animatedLoginCardLight,
          wide ? styles.animatedLoginCardWide : styles.animatedLoginCardCompact,
          Platform.OS === 'web' && { backdropFilter: 'blur(22px)', WebkitBackdropFilter: 'blur(22px)' },
        ]}
      >
        {children}
      </View>
    </Animated.View>
  );
}

function ShimmerLoginButton({ title, onPress, disabled = false }) {
  const { styles } = React.useContext(ThemeContext);
  const reduceMotion = React.useContext(MotionContext);
  const [hovered, setHovered] = useState(false);
  const shimmerAnim = useRef(new Animated.Value(0)).current;

  useEffect(() => {
    if (reduceMotion || disabled) return;
    const loop = Animated.loop(
      Animated.sequence([
        Animated.timing(shimmerAnim, { toValue: 1, duration: 1300, easing: Easing.inOut(Easing.cubic), useNativeDriver: true }),
        Animated.delay(2400),
      ]),
    );
    loop.start();
    return () => loop.stop();
  }, [reduceMotion, disabled, shimmerAnim]);

  const shimmerX = shimmerAnim.interpolate({ inputRange: [0, 1], outputRange: [-160, 420] });

  return (
    <Pressable
      disabled={disabled}
      onPress={onPress}
      onHoverIn={() => setHovered(true)}
      onHoverOut={() => setHovered(false)}
      style={({ pressed }) => [
        styles.loginButton,
        Platform.OS === 'web' && styles.loginButtonGradientWeb,
        !reduceMotion && Platform.OS === 'web' && styles.motionTransition,
        hovered && !reduceMotion && Platform.OS === 'web' && !disabled && styles.loginButtonHover,
        pressed && !reduceMotion && !disabled && styles.buttonPressed,
        disabled && styles.buttonDisabled,
      ]}
      accessibilityRole="button"
      accessibilityLabel={title}
    >
      {!reduceMotion && !disabled && (
        <Animated.View
          pointerEvents="none"
          style={[styles.loginButtonShimmer, { transform: [{ translateX: shimmerX }, { skewX: '-22deg' }] }]}
        />
      )}
      <Text style={styles.loginButtonText}>{disabled ? 'Signing in...' : title}</Text>
    </Pressable>
  );
}

function App() {
  const { width, height } = useWindowDimensions();
  const wide = width >= 1024;
  const tablet = width >= 768 && width < 1024;
  const mobile = width < 768;
  const narrow = mobile;
  const veryNarrow = width < 400;
  const [reduceMotion, setReduceMotion] = useState(false);
  const [savedWorkspace] = useState(loadWorkspaceData);
  const migratePayrollDefaults = savedWorkspace?.payrollDemoDefaultsVersion !== PAYROLL_DEMO_DEFAULTS_VERSION;
  const savedAttendanceDate = savedWorkspace?.attendanceDate;
  const initialAttendanceDate = isValidLocalDateKey(savedAttendanceDate) ? savedAttendanceDate : localDateKey();
  const [liveDate, setLiveDate] = useState(localDateKey());
  const [superAdmins] = useState(initialSuperAdmins);
  const [initialAdminSetup] = useState(() => {
    const rawAdmins = savedWorkspace
      ? savedWorkspace.admins.map((admin) => normalizeAdminPermissions(normalizePayrollPerson(normalizeAccountStatus(
        migratePayrollDefaults ? withDemoPayrollDeductions(addMissingDemoPersonalAndBank(admin, initialAdmins)) : addMissingDemoPersonalAndBank(admin, initialAdmins),
      ))))
      : initialAdmins.map((admin) => normalizeAdminPermissions(normalizePayrollPerson(normalizeAccountStatus(admin))));
    return assignMissingAdminCodes(rawAdmins, Number(savedWorkspace?.nextAdminSeq) || 1);
  });
  const [admins, setAdmins] = useState(initialAdminSetup.admins);
  const [nextAdminSeq, setNextAdminSeq] = useState(initialAdminSetup.nextSeq);
  const [initialEmployeeSetup] = useState(() => {
    const rawEmployees = savedWorkspace
      ? savedWorkspace.employees.map((employee) => normalizePayrollPerson(normalizeAccountStatus(
        migratePayrollDefaults ? withDemoPayrollDeductions(addMissingDemoHistory(employee, savedWorkspace.admins)) : addMissingDemoHistory(employee, savedWorkspace.admins),
      )))
      : initialEmployeesWithDemoHistory.map((employee) => normalizePayrollPerson(normalizeAccountStatus(employee)));
    return assignMissingEmployeeCodes(rawEmployees, Number(savedWorkspace?.nextEmployeeSeq) || 1);
  });
  const [employees, setEmployees] = useState(initialEmployeeSetup.employees);
  const [nextEmployeeSeq, setNextEmployeeSeq] = useState(initialEmployeeSetup.nextSeq);
  const [departments, setDepartments] = useState(() => (
    Array.isArray(savedWorkspace?.departments) && savedWorkspace.departments.length
      ? savedWorkspace.departments
      : ['Engineering', 'Product', 'People', 'Finance', 'Operations', 'Marketing', 'Data', 'General']
  ));
  const [holidays, setHolidays] = useState(() => (savedWorkspace?.holidays || savedWorkspace?.publicEvents || []).map((holiday) => ({
    ...holiday,
    category: HOLIDAY_CATEGORIES.includes(holiday.category) ? holiday.category : 'Public',
    description: holiday.description || '',
  })));
  const [payrollMonth, setPayrollMonth] = useState(savedWorkspace?.payrollMonth || MONTH);
  const [attendanceDate, setAttendanceDate] = useState(initialAttendanceDate);
  const [biometricEndpoint, setBiometricEndpoint] = useState(savedWorkspace?.biometricEndpoint || '');
  const [biometricToken, setBiometricToken] = useState(savedWorkspace?.biometricToken || '');
  const rolledAttendanceDate = useRef(null);
  const [audit, setAudit] = useState(savedWorkspace ? savedWorkspace.audit : [{ id: id(), message: 'Workspace created with 0 admin teams and 0 employees.', actor: 'System', time: 'Today' }]);
  const [user, setUser] = useState(null);
  const [email, setEmail] = useState(() => (Platform.OS === 'web' && typeof window !== 'undefined' ? window.localStorage.getItem('hrms-login-remembered-email') || '' : ''));
  const [password, setPassword] = useState('');
  const [rememberLogin, setRememberLogin] = useState(() => (Platform.OS === 'web' && typeof window !== 'undefined' ? Boolean(window.localStorage.getItem('hrms-login-remembered-email')) : false));
  const [showLoginPassword, setShowLoginPassword] = useState(false);
  const [loginError, setLoginError] = useState('');
  const [focusedLoginField, setFocusedLoginField] = useState('');
  const [loginTheme, setLoginTheme] = useState(() => (Platform.OS === 'web' && typeof window !== 'undefined' ? window.localStorage.getItem('hrms-login-theme') || 'dark' : 'dark'));
  const isDark = loginTheme !== 'light';
  const COLORS = isDark ? DARK_COLORS : LIGHT_COLORS;
  const styles = React.useMemo(() => createStyles(COLORS, isDark, narrow, tablet), [isDark, narrow, tablet]);
  const toggleLoginTheme = () => {
    const next = isDark ? 'light' : 'dark';
    setLoginTheme(next);
    if (Platform.OS === 'web' && typeof window !== 'undefined') {
      window.localStorage.setItem('hrms-login-theme', next);
    }
  };
  const [tab, setTab] = useState('Admins');
  const [mobileDrawerOpen, setMobileDrawerOpen] = useState(false);
  const [modal, setModal] = useState(null);
  const [feedback, setFeedback] = useState(null);
  const [feedbackBusy, setFeedbackBusy] = useState(false);
  const feedbackActionLock = useRef(false);
  const [draft, setDraft] = useState({});
  const [selectedEmployee, setSelectedEmployee] = useState(null);
  const [selectedAdminHistoryId, setSelectedAdminHistoryId] = useState(null);
  const [attendanceCalendarMonth, setAttendanceCalendarMonth] = useState(() => {
    const date = new Date(`${initialAttendanceDate}T00:00:00`);
    return new Date(date.getFullYear(), date.getMonth(), 1);
  });
  const [selectedAttendanceDate, setSelectedAttendanceDate] = useState(initialAttendanceDate);
  const [holidayCalendarMonth, setHolidayCalendarMonth] = useState(() => {
    const date = new Date(`${localDateKey()}T00:00:00`);
    return new Date(date.getFullYear(), date.getMonth(), 1);
  });
  const [selectedHolidayDate, setSelectedHolidayDate] = useState(localDateKey());
  const [holidayYearInput, setHolidayYearInput] = useState(String(new Date().getFullYear()));
  const [holidayDraft, setHolidayDraft] = useState({ name: '', category: 'Public', date: localDateKey(), description: '' });
  const [editingHolidayId, setEditingHolidayId] = useState(null);
  const [showHolidayForm, setShowHolidayForm] = useState(false);
  const [filter, setFilter] = useState('');
  const [employeeStatusFilter, setEmployeeStatusFilter] = useState('active');
  const [showAttendanceEmployeePicker, setShowAttendanceEmployeePicker] = useState(false);
  const [attendanceReportEmployeeId, setAttendanceReportEmployeeId] = useState('');
  const [attendanceReportMonth, setAttendanceReportMonth] = useState(localDateKey().slice(0, 7));
  const [employeeImportPreview, setEmployeeImportPreview] = useState(null);
  const employeeImportCommittedRef = useRef(false);
  const contentScrollRef = useRef(null);
  const [hoveredTab, setHoveredTab] = useState(null);
  const [toast, setToast] = useState(null);
  const toastTimerRef = useRef(null);

  useEffect(() => {
    if (Platform.OS === 'web' && typeof window !== 'undefined') {
      if (rememberLogin && email.trim()) window.localStorage.setItem('hrms-login-remembered-email', email.trim());
      else window.localStorage.removeItem('hrms-login-remembered-email');
    }
  }, [rememberLogin, email]);

  useEffect(() => {
    const timer = setInterval(() => setLiveDate(localDateKey()), 60000);
    return () => clearInterval(timer);
  }, []);

  useEffect(() => {
    if (Platform.OS === 'web' && typeof window !== 'undefined' && window.matchMedia) {
      const preference = window.matchMedia('(prefers-reduced-motion: reduce)');
      const updatePreference = (event) => setReduceMotion(event.matches);
      setReduceMotion(preference.matches);
      preference.addEventListener?.('change', updatePreference);
      return () => preference.removeEventListener?.('change', updatePreference);
    }
    let mounted = true;
    const subscription = AccessibilityInfo.addEventListener('reduceMotionChanged', setReduceMotion);
    AccessibilityInfo.isReduceMotionEnabled().then((enabled) => {
      if (mounted) setReduceMotion(enabled);
    });
    return () => {
      mounted = false;
      subscription.remove();
    };
  }, []);

  useEffect(() => {
    if (!editingHolidayId) setHolidayDraft((current) => ({ ...current, date: liveDate }));
  }, [liveDate, editingHolidayId]);

  useEffect(() => {
    if (Platform.OS !== 'web' || typeof window === 'undefined') return;
    window.localStorage.setItem(WORKSPACE_STORAGE_KEY, JSON.stringify({
      admins,
      employees,
      departments,
      holidays,
      payrollMonth,
      attendanceDate,
      audit,
      nextEmployeeSeq,
      nextAdminSeq,
      biometricEndpoint,
      biometricToken,
      payrollDemoDefaultsVersion: PAYROLL_DEMO_DEFAULTS_VERSION,
    }));
  }, [admins, employees, holidays, payrollMonth, attendanceDate, audit, nextEmployeeSeq, nextAdminSeq, biometricEndpoint, biometricToken]);

  const isSuper = user?.role === 'super';
  const isAdmin = user?.role === 'admin';
  const activeAdmins = admins.filter((admin) => accountStatus(admin) === 'active');
  const activeEmployees = employees.filter((employee) => accountStatus(employee) === 'active');
  const ownAdmin = activeAdmins.find((admin) => admin.id === (user && user.adminId));
  const hasAttendanceAccess = isAdmin && !!ownAdmin && adminHasPermission(ownAdmin, 'attendance');
  const hasPayrollAccess = isAdmin && !!ownAdmin && adminHasPermission(ownAdmin, 'payroll');
  const hasLoanAccess = isAdmin && !!ownAdmin && adminHasPermission(ownAdmin, 'payroll');
  const visibleEmployees = isSuper
    ? employees.filter((employee) => accountStatus(employee) === employeeStatusFilter)
    : activeEmployees.filter((employee) => ownAdmin && ownAdmin.employeeIds.includes(employee.id));
  const filteredEmployees = visibleEmployees.filter((employee) => `${employee.name} ${displayEmployeeId(employee)} ${employee.email} ${employee.department}`.toLowerCase().includes(filter.toLowerCase()));
  const attendanceReportEmployees = isSuper
    ? employees
    : hasAttendanceAccess
      ? activeEmployees.filter((employee) => ownAdmin.employeeIds.includes(employee.id))
      : [];
  const attendanceReportEmployee = attendanceReportEmployees.find((employee) => employee.id === attendanceReportEmployeeId)
    || attendanceReportEmployees[0]
    || null;
  useEffect(() => {
    if (attendanceReportEmployees.some((employee) => employee.id === attendanceReportEmployeeId)) return;
    setAttendanceReportEmployeeId(attendanceReportEmployees[0]?.id || '');
  }, [admins, employees, attendanceReportEmployeeId, user]);
  const superTabs = ['Admins', 'Admin payroll', 'Employees', 'Payroll', 'Loans', 'Holiday Management'];
  const adminTabs = [
    'Dashboard',
    ...(hasAttendanceAccess ? ['Attendance Management'] : []),
    ...(hasPayrollAccess ? ['Payroll Management'] : []),
    ...(hasLoanAccess ? ['Loan Management'] : []),
    'Holiday calendar',
  ];
  const tabs = isSuper ? superTabs : adminTabs;
  const tabIcons = {
    Dashboard: '◫',
    Overview: '◫',
    Admins: '♙',
    'Admin payroll': '₹',
    Employees: '♧',
    'My team': '♧',
    'Attendance Management': '♧',
    'Team payroll': '₹',
    'Payroll Management': '₹',
    Payroll: '₹',
    Loans: '↗',
    'Loan Management': '↗',
    'Holiday Management': '▦',
    'Holiday calendar': '▦',
  };
  const tabIcon = (item) => tabIcons[item] || '•';
  useEffect(() => {
    if (!user) return;
    if (!tabs.includes(tab)) setTab(tabs[0]);
  }, [user, tab, tabs.join('|')]);
  useEffect(() => {
    if (!mobile) setMobileDrawerOpen(false);
  }, [mobile]);
  const canManageEmployee = (employeeId) => {
    const employee = employees.find((item) => item.id === employeeId);
    if (!employee) return false;
    if (isSuper) return true;
    return accountStatus(employee) === 'active'
      && !!(hasAttendanceAccess && ownAdmin && ownAdmin.employeeIds.includes(employeeId));
  };

  const dismissToast = () => {
    if (toastTimerRef.current) {
      clearTimeout(toastTimerRef.current);
      toastTimerRef.current = null;
    }
    setToast(null);
  };

  useEffect(() => () => {
    if (toastTimerRef.current) clearTimeout(toastTimerRef.current);
  }, []);

  const notify = (message, requestedType) => {
    const text = String(message || 'The action could not be completed.');
    const type = requestedType || (
      /^(could not|unable to|error\b)|\bfailed(?:[:.]|$)/i.test(text)
        ? 'error'
        : /^(only |please |enter |select |choose |mark all |no new |one or more )|\b(invalid|already|cannot|can only|not found|not enabled|not allowed)\b/i.test(text)
          ? 'warning'
          : /\b(successfully|complete|completed|created|updated|saved|downloaded|exported|imported|recorded|removed|generated|synced)\b/i.test(text)
            ? 'success'
            : 'information'
    );
    const titles = {
      success: 'Success',
      warning: 'Attention',
      error: 'Action failed',
      information: 'Information',
    };
    if (user) {
      if (toastTimerRef.current) clearTimeout(toastTimerRef.current);
      setToast({ id: id(), type, title: titles[type] || titles.information, message: text });
      toastTimerRef.current = setTimeout(() => {
        setToast(null);
        toastTimerRef.current = null;
      }, 3600);
      return;
    }
    setFeedback({ type, title: titles[type] || titles.information, message: text, actionLabel: 'Close' });
  };

  const log = (message, showSuccess = true) => {
    setAudit((current) => [{
      id: id(),
      message,
      actor: user ? user.name : 'System',
      actorId: user?.adminId || user?.superAdminId || null,
      time: new Date().toLocaleDateString(),
    }, ...current]);
    if (showSuccess) notify(message, 'success');
  };

  const dismissFeedback = () => {
    if (!feedbackActionLock.current) setFeedback(null);
  };

  const handleFeedbackAction = async () => {
    if (feedbackActionLock.current || !feedback) return;
    if (feedback.type !== 'confirmation') {
      setFeedback(null);
      return;
    }
    feedbackActionLock.current = true;
    setFeedbackBusy(true);
    try {
      await feedback.onConfirm();
      setFeedback((current) => current?.type === 'confirmation' ? null : current);
    } catch (error) {
      setFeedback({
        type: 'error',
        title: 'Action failed',
        message: error?.message || 'The requested action could not be completed.',
        actionLabel: 'Close',
      });
    } finally {
      setFeedbackBusy(false);
      feedbackActionLock.current = false;
    }
  };

  useEffect(() => {
    if (!attendanceDayComplete(activeEmployees, activeAdmins, attendanceDate)) return;
    if (rolledAttendanceDate.current === attendanceDate) return;
    rolledAttendanceDate.current = attendanceDate;
    const nextDate = nextAttendanceDate(attendanceDate);
    setEmployees((current) => current.map((employee) => accountStatus(employee) !== 'active' ? employee : ({
      ...employee,
      attendance: 'Not recorded',
      punchIn: '—',
      punchOut: '—',
      breakIn: '—',
      breakOut: '—',
      lunchOut: '—',
      lunchIn: '—',
      overtime: 0,
    })));
    setAdmins((current) => current.map((admin) => accountStatus(admin) !== 'active' ? admin : ({
      ...admin,
      attendance: 'Not recorded',
      punchIn: '—',
      punchOut: '—',
      breakIn: '—',
      breakOut: '—',
      lunchOut: '—',
      lunchIn: '—',
      overtime: 0,
    })));
    setAttendanceDate(nextDate);
    setAttendanceCalendarMonth(new Date(`${nextDate}T00:00:00`));
    setSelectedAttendanceDate(nextDate);
    log(`All required attendance records are complete for ${attendanceDate}; opened ${nextDate}.`, false);
  }, [admins, employees, attendanceDate]);

  const advancePayrollMonth = () => {
    if (!isSuper) return notify('Only the Super Admin can advance the payroll month.');
    if (activeEmployees.some((employee) => (employee.payrollSubmissions || []).some((submission) => submission.payrollMonth === payrollMonth && submission.status === 'Pending'))) {
      return notify('Review or reject all pending employee payroll changes before advancing the payroll month.');
    }
    if (activeEmployees.some((employee) => !employee.paid) || activeAdmins.some((admin) => !admin.paid)) {
      return notify('Mark all employee and admin salaries as paid before advancing the payroll month.');
    }
    const nextMonth = nextPayrollMonth(payrollMonth);
    setPayrollMonth(nextMonth);
    setEmployees((current) => current.map((employee) => ({ ...employee, paid: false, paymentMethod: '', paymentDetails: {} })));
    setAdmins((current) => current.map((admin) => ({ ...admin, paid: false, paymentMethod: '', paymentDetails: {} })));
    log(`Advanced payroll from ${payrollMonth} to ${nextMonth}.`);
  };

  const signIn = () => {
    const normalizedEmail = email.trim().toLowerCase();
    const superAdmin = superAdmins.find((item) => item.email.toLowerCase() === normalizedEmail && item.password === password);
    if (superAdmin) {
      setUser({ role: 'super', name: superAdmin.name, superAdminId: superAdmin.id });
      setTab('Admins');
      setLoginError('');
      return;
    }
    const admin = admins.find((item) => item.email.toLowerCase() === normalizedEmail && item.password === password);
    if (admin && accountStatus(admin) !== 'active') {
      setLoginError('This admin account is inactive or archived. Contact the Super Admin.');
      return;
    }
    if (admin) {
      setUser({ role: 'admin', name: admin.name, adminId: admin.id });
      setTab('Dashboard');
      setLoginError('');
      return;
    }
    setLoginError('Email or password is not valid. Employee accounts cannot sign in to this workspace.');
  };

  const updateEmployee = (employeeId, patch) => {
    setEmployees((current) => current.map((employee) => {
      if (employee.id !== employeeId) return employee;
      const updatedEmployee = { ...employee, ...patch };
      return { ...updatedEmployee, overtime: employeeOvertimeBonus(updatedEmployee) };
    }));
  };

  const updateAdmin = (adminId, patch) => {
    setAdmins((current) => current.map((admin) => {
      if (admin.id !== adminId) return admin;
      const updatedAdmin = { ...admin, ...patch };
      return { ...updatedAdmin, overtime: overtimeBonus(updatedAdmin) };
    }));
  };

  const savePayrollBankDetails = (personType, personId, bankDetails) => {
    if (!isSuper) {
      notify('Only the Super Admin can update bank details.');
      return false;
    }
    const person = personType === 'employee'
      ? employees.find((item) => item.id === personId)
      : admins.find((item) => item.id === personId);
    if (!person) {
      notify(`${personType === 'employee' ? 'Employee' : 'Admin'} record was not found.`);
      return false;
    }
    if ([
      bankDetails.accountHolderName,
      bankDetails.bankName,
      bankDetails.accountNumber,
      bankDetails.ifscCode,
      bankDetails.branchName,
    ].some((value) => !String(value || '').trim())) {
      notify('Please fill in all required bank details.');
      return false;
    }
    if (!isValidPersonName(bankDetails.accountHolderName)) {
      notify('Account holder name must contain only letters and spaces.');
      return false;
    }
    if (!isValidBankName(bankDetails.bankName)) {
      notify('Enter a valid bank name.');
      return false;
    }
    if (!isValidBankAccountNumber(bankDetails.accountNumber)) {
      notify('Bank account number must be 9 to 18 digits.');
      return false;
    }
    if (!isValidIfscCode(bankDetails.ifscCode)) {
      notify('IFSC code must be in the standard 11-character format (e.g. HDFC0001234).');
      return false;
    }
    if (!isValidBranchName(bankDetails.branchName)) {
      notify('Enter a valid branch name.');
      return false;
    }
    const updatedBankDetails = {
      ...(person.bankDetails || {}),
      accountHolderName: collapseSpaces(bankDetails.accountHolderName),
      bankName: collapseSpaces(bankDetails.bankName),
      accountNumber: bankDetails.accountNumber.trim(),
      ifscCode: bankDetails.ifscCode.trim().toUpperCase(),
      branchName: collapseSpaces(bankDetails.branchName),
    };
    if (personType === 'employee') updateEmployee(person.id, { bankDetails: updatedBankDetails });
    else updateAdmin(person.id, { bankDetails: updatedBankDetails });
    log(`Updated bank details for ${personType} ${person.name} from payroll.`);
    return true;
  };

  const updateAdminAttendance = (admin, patch) => {
    const updatedAdmin = { ...admin, ...patch };
    const record = {
      date: attendanceDate,
      attendance: updatedAdmin.attendance || 'Not recorded',
      punchIn: updatedAdmin.punchIn || '—',
      punchOut: updatedAdmin.punchOut || '—',
      breakIn: updatedAdmin.breakIn || '—',
      breakOut: updatedAdmin.breakOut || '—',
      lunchOut: updatedAdmin.lunchOut || '—',
      lunchIn: updatedAdmin.lunchIn || '—',
      shift: updatedAdmin.shift || '',
      leaves: updatedAdmin.leaves || [],
      extraLeaveDays: adminExtraLeaveDays(updatedAdmin),
      updatedBy: user?.name || 'Super Admin',
      updatedByRole: 'super',
      updatedAt: new Date().toISOString(),
    };
    updateAdmin(admin.id, { ...patch, attendanceHistory: replaceAttendanceRecord(admin.attendanceHistory, record) });
  };

  const updateEmployeeDailyRecord = (employee, patch) => {
    const history = Array.isArray(employee.attendanceHistory) ? employee.attendanceHistory : [];
    const currentRecord = history.find((record) => record.date === attendanceDate && !record.demo);
    if (!currentRecord) return false;
    const record = {
      ...currentRecord,
      ...patch,
      updatedBy: ownAdmin?.name || user?.name || 'Admin',
      updatedByRole: 'admin',
      updatedAt: new Date().toISOString(),
    };
    updateEmployee(employee.id, { ...patch, attendanceHistory: replaceAttendanceRecord(history, record) });
    return true;
  };

  const showModal = (kind, values = {}) => {
    if (!isSuper && kind === 'employeeBankDetail') {
      notify('Only the Super Admin can view employee bank details.');
      return;
    }
    if (!isSuper && kind === 'biometricSync') {
      notify('Only the Super Admin can configure organisation-wide biometric attendance sync.');
      return;
    }
    if (!isSuper && ['attendance', 'editEmployee', 'employeeDetail', 'employeeBankDetail'].includes(kind) && !hasAttendanceAccess) {
      notify('Attendance Management is not enabled for your admin account.');
      return;
    }
    if (!isSuper && ['newEmployee', 'newAdmin', 'editAdmin', 'team', 'replaceEmployee', 'adminAttendance', 'adminSalary', 'adminPersonalDetail', 'adminBankDetail'].includes(kind)) {
      notify('Only the Super Admin can manage admin-related data.');
      return;
    }
    if (!isSuper && kind === 'payroll' && (
      !hasPayrollAccess
      || !ownAdmin?.employeeIds.includes(values.id)
    )) {
      notify('Payroll updates are limited to employees assigned to your payroll-enabled admin account.');
      return;
    }
    if (!isSuper && kind === 'loanEdit') {
      notify('Only the Super Admin can manage loans.');
      return;
    }
    if (!isSuper && values.id && ['attendance', 'editEmployee', 'employeeDetail', 'employeeBankDetail'].includes(kind) && !canManageEmployee(values.id)) {
      notify('Attendance access is not enabled for your admin account.');
      return;
    }
    const bank = values.bankDetails || {};
    const inferredPin = String(values.residentialAddress || '').match(/\b(\d{6})\b/)?.[1] || '';
    const addrParts = String(values.residentialAddress || '').split(',').map((p) => p.trim()).filter(Boolean);
    setDraft({
      ...values,
      addressArea: values.addressArea ?? (addrParts.length >= 4 ? addrParts.slice(0, addrParts.length - 3).join(', ') : values.residentialAddress),
      addressCity: values.addressCity ?? (addrParts.length >= 3 ? addrParts[addrParts.length - 3] : undefined),
      addressState: values.addressState ?? (addrParts.length >= 2 ? addrParts[addrParts.length - 2] : 'Karnataka'),
      addressCountry: values.addressCountry ?? (addrParts.length >= 2 ? addrParts[addrParts.length - 1] : 'India'),
      pinCode: values.pinCode ?? inferredPin,
      bankAccountHolder: values.bankAccountHolder ?? bank.accountHolderName ?? '',
      bankName: values.bankName ?? bank.bankName ?? '',
      bankAccountNumber: values.bankAccountNumber ?? bank.accountNumber ?? '',
      bankIfscCode: values.bankIfscCode ?? bank.ifscCode ?? '',
      bankBranchName: values.bankBranchName ?? bank.branchName ?? '',
      bankAccountType: values.bankAccountType ?? bank.accountType ?? '',
    });
    setModal(kind);
  };

  const syncBiometricAttendance = async () => {
    if (!isSuper) return notify('Only the Super Admin can configure organisation-wide biometric attendance sync.');
    const endpoint = String(biometricEndpoint || '').trim();
    if (!/^https?:\/\//i.test(endpoint)) return notify('Enter a valid biometric device API URL starting with http:// or https://.');

    try {
      const headers = { Accept: 'application/json' };
      if (String(biometricToken || '').trim()) headers.Authorization = `Bearer ${biometricToken.trim()}`;
      const response = await fetch(endpoint, { headers });
      if (!response.ok) throw new Error(`Biometric API returned ${response.status}`);
      const payload = await response.json();
      const records = Array.isArray(payload)
        ? payload
        : payload.records || payload.events || payload.logs || payload.data || payload.attendance || [];
      if (!Array.isArray(records)) throw new Error('Biometric API response did not contain a records array.');

      const todayRecords = records.filter((record) => {
        const event = biometricEventDateAndTime(record, attendanceDate);
        return event.date === attendanceDate && /^([01]?\d|2[0-3]):[0-5]\d$/.test(event.time);
      });
      let employeeUpdates = 0;
      let adminUpdates = 0;

      const personMatches = (record, person) => {
        const recordIdentifiers = [
          biometricRecordValue(record, ['employeeId', 'adminId', 'userId', 'personId', 'user_id', 'pin', 'enrollmentId', 'employeeCode', 'email']),
          biometricRecordValue(record, ['name']),
        ].filter(Boolean).map((value) => value.toLowerCase());
        const personIdentifiers = [
          String(person.id || ''),
          person.name || '',
          person.email || '',
          person.pin || '',
          person.employeeCode || '',
        ].filter(Boolean).map((value) => value.toLowerCase());
        return recordIdentifiers.some((value) => personIdentifiers.includes(value));
      };

      setEmployees((current) => current.map((employee) => {
        if (accountStatus(employee) !== 'active' || (!isSuper && !ownAdmin?.employeeIds.includes(employee.id))) return employee;
        const events = todayRecords.filter((record) => personMatches(record, employee));
        if (!events.length) return employee;
        const punchesIn = events
          .filter((record) => biometricEventDirection(record) === 'in')
          .map((record) => biometricEventDateAndTime(record, attendanceDate).time)
          .sort();
        const punchesOut = events
          .filter((record) => biometricEventDirection(record) === 'out')
          .map((record) => biometricEventDateAndTime(record, attendanceDate).time)
          .sort();
        if (!punchesIn.length && !punchesOut.length) return employee;

        const punchIn = punchesIn[0] || employee.punchIn || '—';
        const punchOut = punchesOut.length ? punchesOut[punchesOut.length - 1] : '—';
        const attendance = punchIn !== '—' && lateByMinutes(punchIn, employee.shift) > 0 ? 'Late' : 'Present';
        const patch = { attendance, punchIn, punchOut };
        const history = Array.isArray(employee.attendanceHistory) ? employee.attendanceHistory : [];
        const currentRecord = history.find((record) => record.date === attendanceDate && !record.demo);
        const record = {
          ...(currentRecord || {}),
          date: attendanceDate,
          attendance,
          punchIn,
          punchOut,
          breakIn: employee.breakIn || '—',
          breakOut: employee.breakOut || '—',
          lunchOut: employee.lunchOut || '—',
          lunchIn: employee.lunchIn || '—',
          shift: employee.shift,
          updatedBy: ownAdmin?.name || user?.name || 'Biometric device',
          adminId: employee.adminId,
          source: 'Biometric',
          updatedAt: new Date().toISOString(),
        };
        record.overtimeMinutes = overTimingMinutes({ ...employee, ...record });
        employeeUpdates += 1;
        return { ...employee, ...patch, overtime: employeeOvertimeBonus({ ...employee, ...patch }), attendanceHistory: replaceAttendanceRecord(history, record) };
      }));

      if (isSuper) {
        setAdmins((current) => current.map((admin) => {
          if (accountStatus(admin) !== 'active') return admin;
          const events = todayRecords.filter((record) => personMatches(record, admin));
          if (!events.length) return admin;
          const punchesIn = events
            .filter((record) => biometricEventDirection(record) === 'in')
            .map((record) => biometricEventDateAndTime(record, attendanceDate).time)
            .sort();
          const punchesOut = events
            .filter((record) => biometricEventDirection(record) === 'out')
            .map((record) => biometricEventDateAndTime(record, attendanceDate).time)
            .sort();
          if (!punchesIn.length && !punchesOut.length) return admin;

          const punchIn = punchesIn[0] || admin.punchIn || '—';
          const punchOut = punchesOut.length ? punchesOut[punchesOut.length - 1] : '—';
          const attendance = punchIn !== '—' && lateByMinutes(punchIn, admin.shift) > 0 ? 'Late' : 'Present';
          const patch = { attendance, punchIn, punchOut };
          const record = {
            date: attendanceDate,
            attendance,
            punchIn,
            punchOut,
            breakIn: admin.breakIn || '—',
            breakOut: admin.breakOut || '—',
            lunchOut: admin.lunchOut || '—',
            lunchIn: admin.lunchIn || '—',
            shift: admin.shift || '',
            leaves: admin.leaves || [],
            updatedBy: user?.name || 'Biometric device',
            source: 'Biometric',
            updatedAt: new Date().toISOString(),
          };
          adminUpdates += 1;
          return { ...admin, ...patch, overtime: overtimeBonus({ ...admin, ...patch }), attendanceHistory: replaceAttendanceRecord(admin.attendanceHistory, record) };
        }));
      }

      log(`Synced biometric attendance for ${attendanceDate}: ${employeeUpdates} employee${employeeUpdates === 1 ? '' : 's'}${isSuper ? ` and ${adminUpdates} admin${adminUpdates === 1 ? '' : 's'}` : ''} updated.`);
      notify(`Biometric sync complete. Updated ${employeeUpdates} employee${employeeUpdates === 1 ? '' : 's'}${isSuper ? ` and ${adminUpdates} admin${adminUpdates === 1 ? '' : 's'}` : ''}.`);
      setModal(null);
    } catch (error) {
      notify(`Biometric sync failed: ${error.message}`);
    }
  };

  const saveEmployee = () => {
    if (!isSuper && !canManageEmployee(draft.id)) return notify('You can only manage employees assigned to your admin account.');
    const employee = employees.find((item) => item.id === draft.id);
    if (!employee) return notify('Employee record was not found.');
    const info = extractPersonalAndBankInfo();
    if (!info) return;
    const emailChanged = String(draft.email || '') !== employee.email;
    if (!isSuper && emailChanged) return notify('Only the Super Admin can change an employee email address.');
    if (emailChanged && !isGmailAddress(info.email)) return notify('Employee email addresses must end with @gmail.com.');
    if (emailChanged && (
      employees.some((item) => item.id !== employee.id && item.email.toLowerCase() === info.email.toLowerCase())
      || admins.some((admin) => admin.email.toLowerCase() === info.email.toLowerCase())
      || superAdmins.some((superAdmin) => superAdmin.email.toLowerCase() === info.email.toLowerCase())
    )) return notify('That email address is already in use.');
    if (!emailChanged) info.email = employee.email;
    updateEmployee(draft.id, { ...info, title: draft.title || '', department: draft.department || '', shift: draft.shift || '09:00 – 17:00' });
    log(`Updated personal information for ${info.name}.`);
    setModal(null);
  };

  const saveAttendance = () => {
    if (!isSuper && !hasAttendanceAccess) return notify('Attendance Management is not enabled for your admin account.');
    const employee = employees.find((item) => item.id === draft.id);
    if (!employee) return setModal(null);
    if (!canManageEmployee(employee.id)) return notify('You can only manage employees assigned to your admin account.');
    if (!['Present', 'Late', 'On leave', 'Absent'].includes(draft.attendance)) return notify('Select a valid attendance status.');
    const leaveType = draft.leaveType || 'None';
    const leaveDays = Number(draft.leaveDays);
    const extraLeaves = Number(draft.extraLeaves);
    if (leaveType !== 'None' && (!Number.isFinite(leaveDays) || leaveDays < 0)) return notify('Enter a valid leave duration.');
    if (!Number.isFinite(extraLeaves) || extraLeaves < 0) return notify('Enter a valid extra-leave duration.');

    let leaves = (employee.leaves || [])
      .map((leave) => ({ ...leave }))
      .filter((leave) => leave.type !== 'Unpaid');
    leaves = leaves.filter((leave) => leave.type !== leaveType);
    if (leaveType !== 'None' && leaveDays > 0) leaves.push({ type: leaveType, days: leaveDays });
    if (extraLeaves > 0) leaves.push({ type: 'Unpaid', days: extraLeaves, extraDays: extraLeaves });

    const recordForToday = (times) => {
      const record = {
        date: attendanceDate,
        attendance: draft.attendance,
        punchIn: times.punchIn || '—',
        punchOut: times.punchOut || '—',
        breakIn: times.breakIn || '—',
        breakOut: times.breakOut || '—',
        lunchOut: times.lunchOut || employee.lunchOut || '—',
        lunchIn: times.lunchIn || employee.lunchIn || '—',
        leaveType: leaveType !== 'None' && leaveDays > 0 ? leaveType : null,
        leaveDays: leaveType !== 'None' && leaveDays > 0 ? leaveDays : 0,
        extraLeaveDays: extraLeaves,
        shift: employee.shift,
        updatedBy: user?.name || 'Admin',
        updatedByRole: isSuper ? 'super' : 'admin',
        adminId: ownAdmin?.id || null,
        updatedAt: new Date().toISOString(),
      };
      record.overtimeMinutes = overTimingMinutes({ ...employee, ...record });
      return replaceAttendanceRecord(employee.attendanceHistory, record);
    };

    if (draft.attendance === 'On leave' || draft.attendance === 'Absent') {
      const emptyTimes = { punchIn: '—', punchOut: '—', breakIn: '—', breakOut: '—', lunchOut: '—', lunchIn: '—' };
      updateEmployee(employee.id, {
        attendance: draft.attendance,
        ...emptyTimes,
        leaves,
        extraLeaveDeduction: calculateExtraLeaveDeduction(employee.base, extraLeaves),
        attendanceHistory: recordForToday(emptyTimes),
      });
      log(`Marked ${employee.name} ${draft.attendance === 'On leave' ? 'on leave' : 'absent'}; cleared punch and break times and updated leave records.`);
      setModal(null);
      return;
    }
    const fields = ['punchIn', 'punchOut', 'breakIn', 'breakOut', 'lunchOut', 'lunchIn'];
    const attendance = {};
    for (const field of fields) {
      const value = (draft[field] || '').trim() || '—';
      if (value !== '—' && !/^([01]?\d|2[0-3]):[0-5]\d$/.test(value)) {
        return notify('Enter times in 24-hour HH:MM format, or leave the field blank.');
      }
      attendance[field] = value;
    }
    if (draft.attendance === 'Late') {
      if (attendance.punchIn === '—') return notify('Enter a punch-in time for a Late status.');
      const minutesLate = lateByMinutes(attendance.punchIn, employee.shift);
      if (minutesLate === null) return notify('Cannot calculate lateness. Check that the shift includes a start time such as 09:00.');
      if (minutesLate === 0) return notify('The punch-in is not later than the scheduled shift start. Select Present or correct the time.');
    }
    updateEmployee(employee.id, {
      ...attendance,
      attendance: draft.attendance,
      leaves,
      extraLeaveDeduction: calculateExtraLeaveDeduction(employee.base, extraLeaves),
      attendanceHistory: recordForToday(attendance),
    });
    log(draft.attendance === 'Late'
      ? `Marked ${employee.name} late by ${lateByMinutes(attendance.punchIn, employee.shift)} minutes and updated punch/break times.`
      : `Marked ${employee.name} present and updated punch/break times.`);
    setModal(null);
  };

  const saveAdminAttendance = () => {
    if (!isSuper) return notify('Only the Super Admin can manage admin attendance.');
    const admin = admins.find((item) => item.id === draft.id);
    if (!admin) return setModal(null);
    if (!['Present', 'Late', 'On leave', 'Absent'].includes(draft.attendance)) return notify('Select a valid attendance status.');

    const leaveType = draft.leaveType || 'None';
    const leaveDays = Number(draft.leaveDays);
    const extraLeaves = Number(draft.extraLeaves);
    if (leaveType !== 'None' && (!Number.isFinite(leaveDays) || leaveDays < 0)) return notify('Enter a valid leave duration.');
    if (!Number.isFinite(extraLeaves) || extraLeaves < 0) return notify('Enter a valid extra-leave duration.');

    let leaves = (admin.leaves || []).map((leave) => ({ ...leave })).filter((leave) => leave.type !== leaveType);
    if (leaveType !== 'None' && leaveDays > 0) leaves.push({ type: leaveType, days: leaveDays, extraDays: leaveDays });
    const attendancePatch = { leaves, extraLeaveDays: extraLeaves };

    if (draft.attendance === 'On leave' || draft.attendance === 'Absent') {
      updateAdminAttendance(admin, { ...attendancePatch, attendance: draft.attendance, punchIn: '—', punchOut: '—', breakIn: '—', breakOut: '—', lunchOut: '—', lunchIn: '—' });
      log(`Updated ${admin.name}'s attendance status and leave record.`);
      setModal(null);
      return;
    }

    const fields = ['punchIn', 'punchOut', 'breakIn', 'breakOut', 'lunchOut', 'lunchIn'];
    const attendance = {};
    for (const field of fields) {
      const value = (draft[field] || '').trim() || '—';
      if (value !== '—' && !/^([01]?\d|2[0-3]):[0-5]\d$/.test(value)) {
        return notify('Enter times in 24-hour HH:MM format, or leave the field blank.');
      }
      attendance[field] = value;
    }
    if (!draft.shift || !String(draft.shift).match(/\b([01]?\d|2[0-3]):[0-5]\d\s*[–-]\s*([01]?\d|2[0-3]):[0-5]\d\b/)) {
      return notify('Enter a valid shift such as 09:00 – 17:00.');
    }
    if (draft.attendance === 'Late') {
      const minutesLate = lateByMinutes(attendance.punchIn, draft.shift);
      if (minutesLate === null) return notify('Cannot calculate lateness. Check the punch-in time and shift.');
      if (minutesLate === 0) return notify('The punch-in is not later than the scheduled shift start.');
    }
    updateAdminAttendance(admin, { ...attendancePatch, ...attendance, attendance: draft.attendance, shift: draft.shift.trim() });
    log(`Updated ${admin.name}'s admin attendance and allocated shift.`);
    setModal(null);
  };

  const recordAdminLunchPunch = (adminId, punchType) => {
    if (!isSuper) return notify('Only the Super Admin can record admin lunch punches.');
    const admin = admins.find((item) => item.id === adminId);
    if (!admin) return notify('Admin record was not found.');
    if (!['Present', 'Late'].includes(admin.attendance)) return notify('Lunch punches can only be recorded for admins marked Present or Late.');
    if (!(Array.isArray(admin.attendanceHistory) ? admin.attendanceHistory : []).some((record) => record.date === attendanceDate)) return notify('Save today’s admin attendance before recording lunch punches.');

    if (punchType === 'out') {
      const lunchOut = currentTime();
      updateAdminAttendance(admin, { lunchOut, lunchIn: '—' });
      log(`Recorded ${admin.name}'s lunch break out punch at ${lunchOut}.`);
      return;
    }

    if (!admin.lunchOut || admin.lunchOut === '—') return notify('Record the lunch out punch before the return punch.');
    const lunchIn = currentTime();
    const lunchOutMinutes = timeToMinutes(admin.lunchOut);
    const lunchInMinutes = timeToMinutes(lunchIn);
    if (lunchOutMinutes === null || lunchInMinutes === null || lunchInMinutes < lunchOutMinutes) {
      return notify('The lunch return punch cannot be earlier than the lunch out punch.');
    }
    updateAdminAttendance(admin, { lunchIn });
    log(`Recorded ${admin.name}'s lunch return punch at ${lunchIn} after ${lunchInMinutes - lunchOutMinutes} minutes.`);
  };

  const recordLunchPunch = (employeeId, punchType) => {
    if (isSuper) return notify('Employee lunch punches are read-only for the Super Admin.');
    const employee = employees.find((item) => item.id === employeeId);
    if (!employee) return notify('Employee record was not found.');
    if (!canManageEmployee(employee.id)) return notify('You can only manage lunch punches for employees assigned to your admin account.');
    if (!['Present', 'Late'].includes(employee.attendance)) return notify('Lunch punches can only be recorded for employees marked Present or Late.');
    if (!(Array.isArray(employee.attendanceHistory) ? employee.attendanceHistory : []).some((record) => record.date === attendanceDate && !record.demo)) return notify('Save today’s employee attendance before recording lunch punches.');

    if (punchType === 'out') {
      if (employee.lunchOut && employee.lunchOut !== '—') return notify('A lunch break has already been started for this employee today.');
      const lunchOut = currentTime();
      if (!updateEmployeeDailyRecord(employee, { lunchOut, lunchIn: '—' })) return notify('Save today’s employee attendance before recording lunch punches.');
      log(`Recorded ${employee.name}'s lunch break out punch at ${lunchOut}.`);
      return;
    }

    if (!employee.lunchOut || employee.lunchOut === '—') return notify('Record the lunch out punch before the return punch.');
    if (employee.lunchIn && employee.lunchIn !== '—') return notify('The lunch return punch has already been recorded.');
    const lunchIn = currentTime();
    const duration = timeToMinutes(lunchIn) - timeToMinutes(employee.lunchOut);
    if (duration < 0) return notify('The return punch time cannot be earlier than the lunch out punch.');
    if (!updateEmployeeDailyRecord(employee, { lunchIn })) return notify('Save today’s employee attendance before recording lunch punches.');
    log(`Recorded ${employee.name}'s lunch return punch at ${lunchIn} after ${duration} minutes.`);
  };

  const saveAdminProfile = () => {
    if (!isSuper) return notify('Only the Super Admin can manage admin profile data.');
    const admin = admins.find((item) => item.id === draft.id);
    if (!admin) return notify('Admin record was not found.');
    const info = extractPersonalAndBankInfo();
    if (!info) return;
    const normalizedEmail = info.email.toLowerCase();
    const emailChanged = String(draft.email || '') !== admin.email;
    if (emailChanged && !isGmailAddress(info.email)) return notify('Admin email addresses must end with @gmail.com.');
    if (emailChanged && (
      superAdmins.some((superAdmin) => superAdmin.email.toLowerCase() === normalizedEmail)
      || admins.some((item) => item.id !== draft.id && item.email.toLowerCase() === normalizedEmail)
      || employees.some((employee) => employee.email.toLowerCase() === normalizedEmail)
    )) return notify('That email address is already in use.');
    if (!emailChanged) info.email = admin.email;
    if (isSuper && draft.newPassword && !draft.newPassword.trim()) return notify('Enter a non-empty password.');
    const permissions = adminPermissions({ modulePermissions: draft.modulePermissions });
    const changes = {
      ...info,
      title: draft.title || '',
      modulePermissions: permissions,
      accessModule: permissions.includes('payroll') ? 'payroll' : 'attendance',
    };
    if (isSuper && draft.newPassword) changes.password = draft.newPassword.trim();
    updateAdmin(draft.id, changes);
    if (user && user.adminId === draft.id) setUser((current) => ({ ...current, name: info.name }));
    log(`Updated admin profile for ${info.name}.`);
    setModal(null);
  };

  const confirmAccountAction = (title, message, actionLabel, onConfirm) => {
    setFeedback({ type: 'confirmation', title, message, actionLabel, onConfirm });
  };

  const removeAccountAuditData = (person, accountType) => {
    const personName = String(person.name || '').trim().toLowerCase();
    const escapedName = personName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const namePattern = escapedName ? new RegExp(`(^|\\W)${escapedName}(\\W|$)`, 'i') : null;
    const personEmail = String(person.email || '').trim().toLowerCase();
    const personId = String(person.id || '').trim().toLowerCase();
    setAudit((current) => [
      {
        id: id(),
        message: `Permanently deleted an ${accountType} account and removed its application records.`,
        actor: user?.name || 'Super Admin',
        actorId: user?.superAdminId || null,
        time: new Date().toLocaleDateString(),
      },
      ...current.filter((entry) => {
        if (entry.actorId === person.id || (personName && String(entry.actor || '').trim().toLowerCase() === personName)) return false;
        const content = String(entry.message || '').toLowerCase();
        return !(personEmail && content.includes(personEmail))
          && !(personId && content.includes(personId))
          && !(namePattern && namePattern.test(content));
      }),
    ]);
  };

  const deactivateAdminAccount = (admin) => {
    if (!isSuper) return notify('Only the Super Admin can deactivate admin accounts.');
    if (accountStatus(admin) !== 'active') return notify('Only active admin accounts can be deactivated.');
    confirmAccountAction(
      'Deactivate admin account?',
      `${admin.name} will no longer be able to sign in. Salary, attendance, leave, loan, and team records will be retained.`,
      'Deactivate',
      () => {
        setAdmins((current) => current.map((item) => item.id === admin.id
          ? { ...item, accountStatus: 'inactive', deactivatedAt: new Date().toISOString() }
          : item));
        log(`Deactivated admin account for ${admin.name}.`);
      },
    );
  };

  const reactivateAdminAccount = (admin) => {
    if (!isSuper) return notify('Only the Super Admin can reactivate admin accounts.');
    if (accountStatus(admin) !== 'inactive') return notify('Only inactive admin accounts can be reactivated.');
    setAdmins((current) => current.map((item) => item.id === admin.id
      ? { ...item, accountStatus: 'active', deactivatedAt: null }
      : item));
    log(`Reactivated admin account for ${admin.name}.`);
  };

  const deleteAdminAccount = (admin) => {
    if (!isSuper) return notify('Only the Super Admin can delete admin accounts.');
    confirmAccountAction(
      'Delete admin and all records?',
      `This permanently deletes ${admin.name}'s profile, salary, attendance, leave, loan, and audit data. Employees remain in the system and keep any assignments to other admins. This cannot be undone.`,
      'Delete permanently',
      () => {
        setAdmins((current) => current.filter((item) => item.id !== admin.id));
        setEmployees((current) => current.map((employee) => ({
          ...employee,
          ...(employee.adminId === admin.id
            ? { adminId: admins.find((item) => item.id !== admin.id && item.employeeIds.includes(employee.id) && accountStatus(item) === 'active')?.id || null }
            : {}),
          ...(Array.isArray(employee.attendanceHistory) ? {
            attendanceHistory: employee.attendanceHistory.map((record) => {
              if (record.adminId !== admin.id && (record.adminId || record.updatedBy !== admin.name)) return record;
              const sanitizedRecord = { ...record };
              if (sanitizedRecord.adminId === admin.id) delete sanitizedRecord.adminId;
              if (sanitizedRecord.updatedBy === admin.name) delete sanitizedRecord.updatedBy;
              return sanitizedRecord;
            }),
          } : {}),
        })));
        if (selectedAdminHistoryId === admin.id) {
          setSelectedAdminHistoryId(null);
          setModal(null);
        }
        if (draft.id === admin.id || (draft.personType === 'admin' && draft.personId === admin.id)) {
          setDraft({});
          setModal(null);
        }
        removeAccountAuditData(admin, 'admin');
        notify('Admin account and its associated records were permanently deleted.', 'success');
      },
    );
  };

  const deactivateEmployeeRecord = (employee) => {
    if (!isSuper) return notify('Only the Super Admin can deactivate employee accounts.');
    if (accountStatus(employee) !== 'active') return notify('Only active employee accounts can be deactivated.');
    confirmAccountAction(
      'Deactivate employee account?',
      `${employee.name} will be removed from active employee and payroll lists. Attendance, leave, salary, payment, and loan records will be retained.`,
      'Deactivate',
      () => {
        setEmployees((current) => current.map((item) => item.id === employee.id
          ? { ...item, accountStatus: 'inactive', deactivatedAt: new Date().toISOString() }
          : item));
        log(`Deactivated employee account for ${employee.name}.`);
      },
    );
  };

  const reactivateEmployeeRecord = (employee) => {
    if (!isSuper) return notify('Only the Super Admin can reactivate employee accounts.');
    if (accountStatus(employee) !== 'inactive') return notify('Only inactive employee accounts can be reactivated.');
    setEmployees((current) => current.map((item) => item.id === employee.id
      ? { ...item, accountStatus: 'active', deactivatedAt: null }
      : item));
    log(`Reactivated employee account for ${employee.name}.`);
  };

  const deleteEmployeeRecord = (employee) => {
    if (!isSuper) return notify('Only the Super Admin can delete employee accounts.');
    confirmAccountAction(
      'Delete employee and all records?',
      `This permanently deletes ${employee.name}'s profile, attendance, leave, salary, payment, loan, and audit data. This cannot be undone.`,
      'Delete permanently',
      () => {
        const remainingEmployees = employees.filter((item) => item.id !== employee.id);
        setEmployees(remainingEmployees);
        if (remainingEmployees.length === 0) setNextEmployeeSeq(1);
        setAdmins((current) => current.map((admin) => ({
          ...admin,
          employeeIds: (Array.isArray(admin.employeeIds) ? admin.employeeIds : []).filter((employeeId) => employeeId !== employee.id),
        })));
        if (attendanceReportEmployeeId === employee.id) setAttendanceReportEmployeeId('');
        if (draft.id === employee.id || (draft.personType === 'employee' && draft.personId === employee.id)) {
          setDraft({});
          setModal(null);
        }
        if (selectedEmployee?.id === employee.id) {
          setSelectedEmployee(null);
          setModal(null);
        }
        removeAccountAuditData(employee, 'employee');
        notify('Employee account and its associated records were permanently deleted.', 'success');
      },
    );
  };

  const modalScrollRef = useRef(null);
  const failValidation = (message) => {
    notify(message);
    modalScrollRef.current?.scrollTo({ y: 0, animated: true });
    return null;
  };

  const extractPersonalAndBankInfo = () => {
    const required = [
      ['Name', draft.name],
      ['Date of birth', draft.dob],
      ['Gender', draft.gender],
      ['Contact number', draft.phone],
      ['Email address', draft.email],
      ['Area / Street', draft.addressArea],
      ['City', draft.addressCity],
      ['State', draft.addressState ?? 'Karnataka'],
      ['Country', draft.addressCountry ?? 'India'],
      ['PIN code', draft.pinCode],
      ['Emergency contact', draft.emergencyContact],
      ['Aadhaar number', draft.aadhaarNumber],
      ['PAN number', draft.panNumber],
      ['Account holder name', draft.bankAccountHolder],
      ['Bank name', draft.bankName],
      ['Account number', draft.bankAccountNumber],
      ['IFSC code', draft.bankIfscCode],
      ['Branch name', draft.bankBranchName],
      ['Account type', draft.bankAccountType],
    ];
    const missing = required.filter(([, value]) => !String(value || '').trim()).map(([label]) => label);
    if (missing.length) {
      return failValidation(`Please fill in all required fields: ${missing.join(', ')}.`);
    }
    const name = collapseSpaces(draft.name);
    const dob = draft.dob.trim();
    const phone = draft.phone.trim();
    const email = draft.email.trim();
    const addressArea = collapseSpaces(draft.addressArea);
    const addressCity = collapseSpaces(draft.addressCity);
    const addressState = collapseSpaces(draft.addressState ?? 'Karnataka');
    const addressCountry = collapseSpaces(draft.addressCountry ?? 'India');
    const residentialAddress = `${addressArea}, ${addressCity}, ${addressState}, ${addressCountry}`;
    const pinCode = draft.pinCode.trim();
    const emergencyContact = draft.emergencyContact.trim();
    const aadhaarNumber = normalizeAadhaar(draft.aadhaarNumber);
    const panNumber = draft.panNumber.trim().toUpperCase();
    const bankAccountHolder = collapseSpaces(draft.bankAccountHolder);
    const bankName = collapseSpaces(draft.bankName);
    const bankAccountNumber = draft.bankAccountNumber.trim();
    const bankIfscCode = draft.bankIfscCode.trim().toUpperCase();
    const bankBranchName = collapseSpaces(draft.bankBranchName);
    const { minDobDate, maxDobDate } = dobBounds(liveDate);

    if (!isValidPersonName(name, 3)) {
      return failValidation('Name must be at least 3 characters, letters and spaces only, with no more than 3 identical consecutive letters.');
    }
    if (!isValidLocalDateKey(dob) || dob > maxDobDate || dob < minDobDate) {
      return failValidation(`Enter a valid Date of birth (age must be between 18 and 75 years).`);
    }
    if (!['Male', 'Female', 'Other'].includes(draft.gender.trim())) {
      return failValidation('Gender must be Male, Female, or Other.');
    }
    if (!isValidIndianPhone(phone)) {
      return failValidation('Contact number must be a valid 10-digit Indian mobile number starting with 6, 7, 8, or 9.');
    }
    if (/\s/.test(email) || !isGmailAddress(email)) {
      return failValidation('Email address must be a valid @gmail.com address with no spaces.');
    }
    if (!isValidAddressArea(addressArea)) {
      return failValidation('Area / Street must be at least 5 characters, contain at least 3 letters, and use only letters, numbers, spaces, #, and -.');
    }
    if (!isValidAddressPlace(addressCity) || !isValidAddressPlace(addressState) || !isValidAddressPlace(addressCountry)) {
      return failValidation('City, State, and Country must contain at least 2 characters (letters and spaces only).');
    }
    if (!isValidPinCode(pinCode)) {
      return failValidation('PIN code must be 6 digits and cannot start with 0.');
    }
    if (!isValidIndianPhone(emergencyContact)) {
      return failValidation('Emergency contact must be a valid 10-digit Indian mobile number starting with 6, 7, 8, or 9.');
    }
    if (emergencyContact === phone) {
      return failValidation('Emergency contact number cannot be the same as the primary contact number.');
    }
    if (!isValidAadhaar(aadhaarNumber)) {
      return failValidation('Aadhaar number must be 12 digits, cannot start with 0 or 1, and cannot be all identical digits.');
    }
    if (!isValidPan(panNumber)) {
      return failValidation('PAN number must follow the standard format (e.g. ABCDE1234F).');
    }
    if (!isValidPersonName(bankAccountHolder, 2)) {
      return failValidation('Account holder name must be at least 2 characters, letters and spaces only, with no more than 3 identical consecutive letters.');
    }
    if (!isValidBankName(bankName)) {
      return failValidation('Bank name must be at least 2 characters, letters and spaces only, with no more than 3 identical consecutive letters.');
    }
    if (!isValidBankAccountNumber(bankAccountNumber)) {
      return failValidation('Bank account number must be 9 to 18 digits and cannot be all identical digits.');
    }
    if (!isValidIfscCode(bankIfscCode)) {
      return failValidation('IFSC code must be 4 uppercase letters followed by 7 digits (e.g. SBIN0001234).');
    }
    if (!isValidBranchName(bankBranchName)) {
      return failValidation('Branch name must be at least 2 characters (letters and spaces only).');
    }
    if (!['Savings', 'Current'].includes(draft.bankAccountType.trim())) {
      return failValidation('Account type must be Savings or Current.');
    }

    const allPeople = [...employees, ...admins].filter((person) => person.id !== draft.id);
    if (allPeople.some((person) => String(person.phone || '').trim() === phone)) {
      return failValidation('This contact number is already registered to another employee or admin.');
    }
    if (allPeople.some((person) => String(person.email || '').trim().toLowerCase() === email.toLowerCase()) || superAdmins.some((s) => s.email.toLowerCase() === email.toLowerCase())) {
      return failValidation('This email address is already registered.');
    }
    if (allPeople.some((person) => normalizeAadhaar(person.aadhaarNumber) === aadhaarNumber)) {
      return failValidation('This Aadhaar number is already registered to another user.');
    }
    if (allPeople.some((person) => String(person.panNumber || '').trim().toUpperCase() === panNumber)) {
      return failValidation('This PAN number is already registered to another user.');
    }
    if (allPeople.some((person) => String(person.bankDetails?.accountNumber || '').trim() === bankAccountNumber)) {
      return failValidation('This bank account number is already assigned to another user.');
    }

    return {
      name,
      email,
      phone,
      dob,
      gender: draft.gender.trim(),
      addressArea,
      addressCity,
      addressState,
      addressCountry,
      residentialAddress,
      pinCode,
      emergencyContact,
      aadhaarNumber,
      panNumber,
      bankDetails: {
        accountHolderName: bankAccountHolder,
        bankName,
        accountNumber: bankAccountNumber,
        ifscCode: bankIfscCode,
        branchName: bankBranchName,
        accountType: draft.bankAccountType.trim(),
      },
    };
  };

  const savingEmployeeRef = useRef(false);
  const saveNewEmployee = () => {
    if (savingEmployeeRef.current) return;
    if (!isSuper) return notify('Only the Super Admin can create employee accounts.');
    const info = extractPersonalAndBankInfo();
    if (!info) return;
    if (!isGmailAddress(info.email)) return notify('Employee email addresses must end with @gmail.com.');
    const jobTitle = String(draft.title || '').trim();
    const department = String(draft.department || '').trim();
    const shift = String(draft.shift || '').trim();
    if (!jobTitle) return notify('Job title is required and cannot be empty.');
    if (!department) return notify('Department is required and cannot be empty.');
    if (!shift) return notify('Please select a shift.');
    if (
      employees.some((employee) => employee.email.toLowerCase() === info.email.toLowerCase())
      || admins.some((admin) => admin.email.toLowerCase() === info.email.toLowerCase())
      || superAdmins.some((superAdmin) => superAdmin.email.toLowerCase() === info.email.toLowerCase())
    ) return notify('That email address is already in use.');
    savingEmployeeRef.current = true;
    try {
      const deductions = demoPayrollDeductions(15000);
      const employeeCode = nextAvailableEmployeeCode(employees);
      const seq = employeeCodeNumber(employeeCode);
      const employee = {
        id: id(), employeeCode, ...info, accountStatus: 'active',
        title: jobTitle, department, adminId: activeAdmins[0]?.id || null,
        shift, attendance: 'Not recorded', punchIn: '—', punchOut: '—',
        breakIn: '—', breakOut: '—', lunchOut: '—', lunchIn: '—', leaves: [], base: 15000, overtime: 0, ...deductions, paid: false, loanRequests: [],
      };
      setEmployees((current) => [...current, employee]);
      setAdmins((current) => current.map((admin) => (
        accountStatus(admin) === 'active'
          ? { ...admin, employeeIds: [...new Set([...(Array.isArray(admin.employeeIds) ? admin.employeeIds : []), employee.id])] }
          : admin
      )));
      setNextEmployeeSeq(seq + 1);
      log(`Added employee ${employee.name} (${employeeCode}).`);
      setModal(null);
    } finally {
      savingEmployeeRef.current = false;
    }
  };

  const prepareEmployeeImport = async (file) => {
    if (!isSuper) return notify('Only the Super Admin can import employees.');
    if (!file) return;
    if (file.size > MAX_EMPLOYEE_IMPORT_FILE_SIZE) return notify('Choose an Excel file smaller than 10 MB.');
    try {
      const sheetRows = await readSheet(file);
      if (!Array.isArray(sheetRows) || sheetRows.length < 2) return notify('The first worksheet must contain a header row and at least one employee row.');
      const headers = sheetRows[0].map(spreadsheetText);
      const columnIndexes = {};
      EMPLOYEE_IMPORT_FIELDS.forEach((field) => {
        const index = headers.findIndex((header) => field.aliases.some((alias) => normalizeSpreadsheetHeader(alias) === normalizeSpreadsheetHeader(header)));
        if (index >= 0) columnIndexes[field.key] = index;
      });
      if (columnIndexes.name === undefined || columnIndexes.email === undefined) {
        return notify('The first worksheet must include recognizable Employee Name and Email columns.');
      }
      if (sheetRows.length - 1 > MAX_EMPLOYEE_IMPORT_ROWS) return notify(`Import up to ${MAX_EMPLOYEE_IMPORT_ROWS} employee rows at a time.`);

      const knownEmails = new Set([...employees, ...admins, ...superAdmins]
        .map((person) => String(person.email || '').trim().toLowerCase())
        .filter(Boolean));
      const importedEmployees = [];
      const issues = [];
      let dataRowCount = 0;
      sheetRows.slice(1).forEach((row, index) => {
        if (!Array.isArray(row) || row.every((cell) => cell === null || cell === undefined || String(cell).trim() === '')) return;
        dataRowCount += 1;
        const rowNumber = index + 2;
        const value = (key) => columnIndexes[key] === undefined ? '' : row[columnIndexes[key]];
        const name = spreadsheetText(value('name'));
        const emailValue = spreadsheetText(value('email'));
        const phoneValue = spreadsheetText(value('phone'));
        const dobValue = spreadsheetDate(value('dob'));
        const addressValue = spreadsheetText(value('residentialAddress'));
        const emergencyValue = spreadsheetText(value('emergencyContact'));
        const aadhaarValue = normalizeAadhaar(spreadsheetText(value('aadhaarNumber')));
        const panValue = spreadsheetText(value('panNumber')).toUpperCase();
        const accountHolderValue = spreadsheetText(value('accountHolderName'));
        const bankNameValue = spreadsheetText(value('bankName'));
        const accountNumberValue = spreadsheetText(value('accountNumber'));
        const ifscValue = spreadsheetText(value('ifscCode')).toUpperCase();
        const branchNameValue = spreadsheetText(value('branchName'));
        const normalizedEmail = emailValue.toLowerCase();
        const rowIssues = [];
        if (!name) rowIssues.push('employee name is required');
        else if (!isValidPersonName(name)) rowIssues.push('employee name must contain only letters and spaces');
        if (!emailValue) rowIssues.push('email is required');
        else if (!isGmailAddress(emailValue)) rowIssues.push('email must end with @gmail.com');
        else if (knownEmails.has(normalizedEmail)) rowIssues.push('email is already in use');
        if (phoneValue && !isValidIndianPhone(phoneValue)) rowIssues.push('phone must be 10 digits');
        if (dobValue && (!isValidLocalDateKey(dobValue) || dobValue > liveDate)) rowIssues.push('date of birth must be a valid past date (YYYY-MM-DD)');
        if (addressValue && !isValidResidentialAddress(addressValue)) rowIssues.push('residential address contains invalid characters');
        if (emergencyValue && !isValidIndianPhone(emergencyValue)) rowIssues.push('emergency contact must be 10 digits');
        if (aadhaarValue && !isValidAadhaar(aadhaarValue)) rowIssues.push('Aadhaar number must be 12 digits');
        if (panValue && !isValidPan(panValue)) rowIssues.push('PAN number must match ABCDE1234F');
        if (accountHolderValue && !isValidPersonName(accountHolderValue)) rowIssues.push('account holder name must contain only letters and spaces');
        if (bankNameValue && !isValidBankName(bankNameValue)) rowIssues.push('bank name contains invalid characters');
        if (accountNumberValue && !isValidBankAccountNumber(accountNumberValue)) rowIssues.push('bank account number must be 9–18 digits');
        if (ifscValue && !isValidIfscCode(ifscValue)) rowIssues.push('IFSC code must be 11 characters (e.g. HDFC0001234)');
        if (branchNameValue && !isValidBranchName(branchNameValue)) rowIssues.push('branch name contains invalid characters');

        const numericFields = ['base', 'esi', 'pf'].reduce((result, key) => {
          result[key] = parseSpreadsheetNumber(value(key));
          if (result[key].invalid) rowIssues.push(`${EMPLOYEE_IMPORT_FIELDS.find((field) => field.key === key).label} must be a non-negative number`);
          return result;
        }, {});
        const defaultDeductions = demoPayrollDeductions(numericFields.base.value);
        if (rowIssues.length) {
          issues.push({ rowNumber, reason: rowIssues.join('; ') });
          return;
        }
        knownEmails.add(normalizedEmail);
        importedEmployees.push({
          id: id(),
          name,
          email: emailValue,
          phone: spreadsheetText(value('phone')),
          dob: spreadsheetDate(value('dob')),
          gender: spreadsheetText(value('gender')),
          residentialAddress: spreadsheetText(value('residentialAddress')),
          emergencyContact: spreadsheetText(value('emergencyContact')),
          aadhaarNumber: spreadsheetText(value('aadhaarNumber')),
          panNumber: spreadsheetText(value('panNumber')),
          title: spreadsheetText(value('title')) || 'Employee',
          department: spreadsheetText(value('department')) || 'General',
          adminId: null,
          shift: spreadsheetText(value('shift')) || '09:00 – 17:00',
          attendance: 'Not recorded',
          punchIn: '—',
          punchOut: '—',
          breakIn: '—',
          breakOut: '—',
          lunchOut: '—',
          lunchIn: '—',
          leaves: [],
          base: numericFields.base.value,
          overtime: 0,
          esi: columnIndexes.esi === undefined ? defaultDeductions.esi : numericFields.esi.value,
          pf: columnIndexes.pf === undefined ? defaultDeductions.pf : numericFields.pf.value,
          paid: false,
          loanRequests: [],
          accountStatus: 'active',
          bankDetails: {
            accountHolderName: spreadsheetText(value('accountHolderName')),
            bankName: spreadsheetText(value('bankName')),
            accountNumber: spreadsheetText(value('accountNumber')),
            ifscCode: spreadsheetText(value('ifscCode')).toUpperCase(),
            branchName: spreadsheetText(value('branchName')),
            accountType: spreadsheetText(value('accountType')),
          },
        });
      });
      if (dataRowCount === 0) return notify('The first worksheet does not contain any employee rows.');
      const recognizedColumns = EMPLOYEE_IMPORT_FIELDS
        .filter((field) => columnIndexes[field.key] !== undefined)
        .map((field) => ({ label: field.label, header: headers[columnIndexes[field.key]] }));
      const unrecognizedHeaders = headers.filter((header) => !EMPLOYEE_IMPORT_FIELDS.some((field) => field.aliases.some((alias) => normalizeSpreadsheetHeader(alias) === normalizeSpreadsheetHeader(header))));
      employeeImportCommittedRef.current = false;
      setEmployeeImportPreview({
        fileName: file.name || 'Employee workbook',
        headers,
        recognizedColumns,
        unrecognizedHeaders,
        dataRowCount,
        employees: importedEmployees,
        issues,
      });
      setModal('employeeImportPreview');
    } catch (error) {
      notify(`Could not read the Excel file: ${error?.message || 'check that it is a valid .xlsx workbook.'}`);
    }
  };

  const chooseEmployeeImportFile = () => {
    if (!isSuper) return notify('Only the Super Admin can import employees.');
    if (Platform.OS !== 'web' || typeof document === 'undefined') {
      return notify('Employee Excel import and export are currently available in the web app.');
    }
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = '.xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    input.onchange = (event) => {
      const file = event.target.files?.[0];
      if (file) prepareEmployeeImport(file);
    };
    input.click();
  };

  const exportEmployeesWorkbook = async (templateOnly = false) => {
    if (!isSuper) return notify('Only the Super Admin can export employee details.');
    if (Platform.OS !== 'web' || typeof document === 'undefined' || typeof URL === 'undefined') {
      return notify('Employee Excel import and export are currently available in the web app.');
    }
    try {
      const rows = [
        EMPLOYEE_EXPORT_COLUMNS.map(([header]) => header),
        ...(templateOnly ? [] : employees.map((employee) => EMPLOYEE_EXPORT_COLUMNS.map(([, getValue]) => getValue(employee) ?? ''))),
      ];
      const filename = templateOnly ? 'Employee_Import_Template.xlsx' : 'Employees_Export.xlsx';
      const workbook = await writeXlsxFile(rows).toBlob();
      const downloadUrl = URL.createObjectURL(workbook);
      const link = document.createElement('a');
      link.href = downloadUrl;
      link.download = filename;
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      window.setTimeout(() => URL.revokeObjectURL(downloadUrl), 1000);
      if (!templateOnly) log(`Exported ${employees.length} employee records to Excel.`);
      notify(templateOnly ? 'Employee import template downloaded.' : `${employees.length} employee records exported.`);
    } catch (error) {
      notify(`Could not create the Excel file: ${error?.message || 'please try again.'}`);
    }
  };

  const commitEmployeeImport = () => {
    if (!isSuper) return notify('Only the Super Admin can import employees.');
    if (!employeeImportPreview) return;
    if (employeeImportCommittedRef.current) return;
    const currentEmails = new Set([...employees, ...admins, ...superAdmins]
      .map((person) => String(person.email || '').trim().toLowerCase())
      .filter(Boolean));
    const employeesToAdd = employeeImportPreview.employees.filter((employee) => !currentEmails.has(employee.email.toLowerCase()));
    const newlyDuplicated = employeeImportPreview.employees.length - employeesToAdd.length;
    if (!employeesToAdd.length) return notify('No new employee records are available to import.');
    employeeImportCommittedRef.current = true;
    const usedCodes = new Set(employees.map((item) => String(item.employeeCode || '').trim().toUpperCase()).filter(Boolean));
    let seq = 1;
    const codedEmployees = employeesToAdd.map((employee) => {
      while (usedCodes.has(formatEmployeeCode(seq))) seq += 1;
      const employeeCode = formatEmployeeCode(seq);
      usedCodes.add(employeeCode);
      seq += 1;
      return { ...employee, employeeCode };
    });
    setEmployees((current) => [...current, ...codedEmployees]);
    setNextEmployeeSeq(seq);
    setEmployeeStatusFilter('active');
    log(`Imported ${employeesToAdd.length} employee records${newlyDuplicated ? `; skipped ${newlyDuplicated} duplicate email${newlyDuplicated === 1 ? '' : 's'}` : ''}.`);
    setEmployeeImportPreview(null);
    setModal(null);
  };

  const saveTeamAssignment = () => {
    const selected = [...new Set(draft.employeeIds || [])];
    if (!isSuper) return notify('Only the Super Admin can manage team assignments.');
    const admin = admins.find((item) => item.id === draft.id);
    if (!admin || accountStatus(admin) === 'archived') return setModal(null);
    if (selected.some((employeeId) => accountStatus(employees.find((employee) => employee.id === employeeId) || {}) !== 'active')) {
      return notify('Only active employees can be assigned to an admin.');
    }
    const released = admin.employeeIds.filter((employeeId) => !selected.includes(employeeId));
    setAdmins((current) => current.map((item) => item.id === admin.id
      ? { ...item, employeeIds: selected }
      : item));
    setEmployees((current) => current.map((employee) => {
      if (selected.includes(employee.id) && !employee.adminId) return { ...employee, adminId: admin.id };
      if (released.includes(employee.id) && employee.adminId === admin.id) {
        const remainingAdmin = activeAdmins.find((item) => item.id !== admin.id && item.employeeIds.includes(employee.id));
        return { ...employee, adminId: remainingAdmin?.id || null };
      }
      return employee;
    }));
    log(`Updated ${admin.name}'s team assignment.`);
    setModal(null);
  };

  const saveEmployeeReplacement = () => {
    if (!isSuper) return notify('Only the Super Admin can replace employee assignments.');
    if (!draft.outgoingId || !draft.incomingId) return notify('Select an employee to replace and a replacement employee.');
    if (draft.outgoingId === draft.incomingId) return notify('Choose two different employees.');
    const targetAdmin = admins.find((admin) => admin.id === draft.id);
    if (!targetAdmin || accountStatus(targetAdmin) !== 'active' || !targetAdmin.employeeIds.includes(draft.outgoingId)) return setModal(null);
    if (targetAdmin.employeeIds.includes(draft.incomingId)) return notify('The replacement employee is already assigned to this admin.');

    const outgoing = employees.find((employee) => employee.id === draft.outgoingId);
    const incoming = employees.find((employee) => employee.id === draft.incomingId);
    if (!outgoing || !incoming || accountStatus(outgoing) !== 'active' || accountStatus(incoming) !== 'active') return setModal(null);

    setAdmins((current) => current.map((admin) => {
      if (admin.id === targetAdmin.id) {
        return { ...admin, employeeIds: [...admin.employeeIds.filter((employeeId) => employeeId !== draft.outgoingId), draft.incomingId] };
      }
      return admin;
    }));
    setEmployees((current) => current.map((employee) => {
      if (employee.id === draft.outgoingId && employee.adminId === targetAdmin.id) {
        const remainingAdmin = activeAdmins.find((admin) => admin.id !== targetAdmin.id && admin.employeeIds.includes(employee.id));
        return { ...employee, adminId: remainingAdmin?.id || null };
      }
      if (employee.id === draft.incomingId && !employee.adminId) return { ...employee, adminId: targetAdmin.id };
      return employee;
    }));
    log(`Replaced ${outgoing.name} with ${incoming.name} in ${targetAdmin.name}'s team.`);
    setModal(null);
  };

  const savingAdminRef = useRef(false);
  const saveNewAdmin = () => {
    if (savingAdminRef.current) return;
    if (!isSuper) return notify('Only the Super Admin can create admin accounts.');
    const selected = activeEmployees.map((employee) => employee.id);
    const info = extractPersonalAndBankInfo();
    if (!info) return;
    if (!isValidStrongPassword(draft.password)) return failValidation('Password must be at least 8 characters and include 1 uppercase letter, 1 number, and 1 special character.');
    if (!collapseSpaces(draft.title)) return failValidation('Job title is required.');
    if (!(Number(draft.salary) > 0)) return failValidation('Monthly salary must be greater than 0.');
    const modulePermissions = adminPermissions({ modulePermissions: draft.modulePermissions });
    if (!modulePermissions.length) return failValidation('Select at least one module permission (Attendance or Payroll).');
    savingAdminRef.current = true;
    try {
      const newId = id();
      const usedAdminCodes = new Set(admins.map((item) => String(item.adminCode || '').trim().toUpperCase()).filter(Boolean));
      let adminSeq = Math.max(nextAdminSeq, ...admins.map((item) => adminCodeNumber(item.adminCode) + 1));
      while (usedAdminCodes.has(formatAdminCode(adminSeq))) adminSeq += 1;
      const adminCode = formatAdminCode(adminSeq);
      const deductions = demoPayrollDeductions(Number(draft.salary) || 0);
      const newAdmin = {
        id: newId,
        adminCode,
        ...info,
        accountStatus: 'active',
        password: draft.password.trim(),
        title: collapseSpaces(draft.title),
        salary: Number(draft.salary),
        ...deductions,
        paid: false,
        leaves: [],
        employeeIds: selected,
        modulePermissions,
        accessModule: modulePermissions.includes('payroll') ? 'payroll' : 'attendance',
        loanRequests: [],
      };
      setAdmins((current) => [...current, newAdmin]);
      setNextAdminSeq(adminSeq + 1);
      setEmployees((current) => current.map((employee) => selected.includes(employee.id) && !employee.adminId ? { ...employee, adminId: newId } : employee));
      log(`Created admin account for ${newAdmin.name} and assigned ${selected.length} employee${selected.length === 1 ? '' : 's'}.`);
      setModal(null);
    } finally {
      savingAdminRef.current = false;
    }
  };

  const savePayroll = (confirmed = false) => {
    const person = employees.find((employee) => employee.id === draft.id);
    if (!person) return setModal(null);
    const adminSubmission = !isSuper;
    if (adminSubmission && (!hasPayrollAccess || !ownAdmin?.employeeIds.includes(person.id))) {
      return notify('Payroll updates are limited to employees assigned to your payroll-enabled admin account.');
    }
    if (accountStatus(person) !== 'active') return notify('Payroll can only be updated for active employees.');
    if (![draft.base, draft.esi, draft.pf, draft.extraLeaves, draft.extraLeaveDeduction].every(isNonNegativeNumber)) return notify('Enter a valid non-negative number for each payroll field.');
    const extra = Number(draft.extraLeaves);
    const deduction = extra === 0 ? 0 : Number(draft.extraLeaveDeduction);
    if (adminSubmission) {
      if (person.paid) return notify('Payroll changes cannot be submitted after this salary has been processed.');
      if ((person.payrollSubmissions || []).some((submission) => submission.payrollMonth === payrollMonth && submission.status === 'Pending')) {
        return notify('A payroll change request is already awaiting Super Admin review.');
      }
      const submission = {
        id: id(),
        payrollMonth,
        status: 'Pending',
        submittedBy: ownAdmin.id,
        submittedByName: ownAdmin.name,
        submittedAt: new Date().toISOString(),
        changes: {
          base: Number(draft.base),
          esi: Number(draft.esi),
          pf: Number(draft.pf),
          extraLeaveDays: extra,
          extraLeaveDeduction: deduction,
        },
      };
      setEmployees((current) => current.map((employee) => employee.id === person.id
        ? { ...employee, payrollSubmissions: [...(employee.payrollSubmissions || []), submission] }
        : employee));
      log(`Submitted a ${payrollMonth} payroll change request for ${person.name} for Super Admin review.`);
      setModal(null);
      return;
    }
    const next = {
      ...person,
      base: Number(draft.base),
      overtime: employeeOvertimeBonus(person),
      esi: Number(draft.esi),
      pf: Number(draft.pf),
      extraLeaveDeduction: deduction,
      leaves: (person.leaves || []).map((leave) => ({ ...leave })),
      paid: !!draft.paid,
    };
    const existing = next.leaves.find((leave) => leave.type === 'Unpaid');
    if (existing) { existing.days = extra; existing.extraDays = extra; }
    else if (extra > 0 || employeeExtraLeaveDays(person) > 0) next.leaves.push({ type: 'Unpaid', days: extra, extraDays: extra });
    const paymentDetails = draft.paymentDetails || {};
    const paymentChanged = (draft.paymentMethod || '') !== (person.paymentMethod || '')
      || JSON.stringify(paymentDetails) !== JSON.stringify(person.paymentDetails || {});
    if (next.paid && (!person.paid || paymentChanged)) {
      const error = paymentValidationError(draft.paymentMethod, paymentDetails);
      if (error) return notify(error);
      next.paymentMethod = draft.paymentMethod;
      next.paymentDetails = { ...paymentDetails };
    }
    if (next.paid && !person.paid) {
      const installment = scheduledLoanDeduction(next, payrollMonth);
      next.loanBalance = Math.max(0, loanBalance(next) - installment);
      next.loanMonthsPaid = Math.min(loanTermMonths(next), (Number(next.loanMonthsPaid) || 0) + (installment > 0 ? 1 : 0));
      next.loanLastPaidMonth = installment > 0 ? payrollMonth : null;
      next.loanLastDeduction = installment;
      if (installment > 0) next.loanRequests = updateLoanRepaymentHistory(person.loanRequests, person.loanRequestId, payrollMonth, installment, next.loanBalance, true);
    } else if (!next.paid && person.paid && person.loanLastPaidMonth === payrollMonth) {
      next.loanBalance = Math.min(Number(person.loanPrincipal) || 0, loanBalance(person) + (Number(person.loanLastDeduction) || 0));
      next.loanMonthsPaid = Math.max(0, (Number(person.loanMonthsPaid) || 0) - 1);
      next.loanLastPaidMonth = null;
      next.loanLastDeduction = 0;
      next.loanRequests = updateLoanRepaymentHistory(person.loanRequests, person.loanRequestId, payrollMonth, Number(person.loanLastDeduction) || 0, next.loanBalance, false);
    }
    if (next.paid && !person.paid && (person.payrollSubmissions || []).some((submission) => submission.payrollMonth === payrollMonth && submission.status === 'Pending')) {
      return notify('Review or reject pending payroll changes before processing this salary.');
    }
    if (next.paid && !person.paid && !confirmed) {
      return confirmAccountAction(
        'Confirm salary payment?',
        `Mark ${person.name}'s ${payrollMonth} salary of ${money(netSalary(next, payrollMonth))} as paid? This also records the scheduled loan deduction, if any.`,
        'Process payment',
        () => savePayroll(true),
      );
    }
    updateEmployee(person.id, next);
    log(`Updated ${payrollMonth} salary for ${person.name}; loan deduction ${money(loanDeduction(next, payrollMonth))}, payment ${next.paid ? 'paid' : 'pending'}, net ${money(netSalary(next, payrollMonth))}.`);
    setModal(null);
  };

  const openPayrollEditor = (employee) => {
    showModal('payroll', {
      ...employee,
      overtime: employeeOvertimeBonus(employee),
      extraLeaves: String(employeeExtraLeaveDays(employee)),
      extraLeaveDeduction: String(extraLeaveDeduction(employee)),
      paymentMethod: employee.paymentMethod || (employee.paid ? '' : 'NEFT'),
      paymentDetails: { ...(employee.paymentDetails || {}) },
    });
  };

  const reviewPayrollSubmission = (employeeId, submissionId, decision, confirmed = false) => {
    if (!isSuper) return notify('Only the Super Admin can review payroll changes.');
    const employee = employees.find((item) => item.id === employeeId);
    const submission = employee?.payrollSubmissions?.find((item) => item.id === submissionId);
    if (!employee || !submission || submission.status !== 'Pending') return notify('This payroll request is no longer awaiting review.');
    if (submission.payrollMonth !== payrollMonth) return notify('Advance or return to the payroll month for this request before reviewing it.');
    if (decision === 'reject' && !confirmed) {
      return confirmAccountAction(
        'Reject payroll changes?',
        `Reject the ${submission.payrollMonth} payroll changes submitted for ${employee.name}?`,
        'Reject request',
        () => reviewPayrollSubmission(employeeId, submissionId, 'reject', true),
      );
    }

    const reviewedAt = new Date().toISOString();
    const status = decision === 'approve' ? 'Approved' : 'Rejected';
    const changes = submission.changes || {};
    if (decision === 'approve') {
      if (employee.paid) return notify('This salary has already been processed and cannot be changed by this request.');
      if (![changes.base, changes.esi, changes.pf, changes.extraLeaveDays, changes.extraLeaveDeduction].every(isNonNegativeNumber)) {
        return notify('This payroll request contains invalid values and cannot be approved.');
      }
    }

    setEmployees((current) => current.map((item) => {
      if (item.id !== employeeId) return item;
      const payrollSubmissions = (item.payrollSubmissions || []).map((request) => request.id === submissionId
        ? { ...request, status, reviewedBy: user?.name || 'Super Admin', reviewedAt }
        : request);
      if (decision !== 'approve') return { ...item, payrollSubmissions };

      const leaves = (item.leaves || []).filter((leave) => leave.type !== 'Unpaid').map((leave) => ({ ...leave }));
      if (Number(changes.extraLeaveDays) > 0) {
        leaves.push({ type: 'Unpaid', days: Number(changes.extraLeaveDays), extraDays: Number(changes.extraLeaveDays) });
      }
      const updatedEmployee = {
        ...item,
        base: Number(changes.base),
        esi: Number(changes.esi),
        pf: Number(changes.pf),
        extraLeaveDeduction: Number(changes.extraLeaveDeduction),
        leaves,
        payrollSubmissions,
        paid: false,
      };
      return { ...updatedEmployee, overtime: employeeOvertimeBonus(updatedEmployee) };
    }));
    log(`${status} the ${submission.payrollMonth} payroll changes for ${employee.name}.`);
  };

  const openAdminSalaryEditor = (admin) => {
    showModal('adminSalary', {
      ...admin,
      salaryText: String(admin.salary),
      esiText: String(admin.esi || 0),
      pfText: String(admin.pf || 0),
      extraLeaveText: String(adminExtraLeaveDays(admin)),
      extraLeaveDeductionText: String(adminExtraLeaveDeduction(admin)),
      paymentMethod: admin.paymentMethod || (admin.paid ? '' : 'NEFT'),
      paymentDetails: { ...(admin.paymentDetails || {}) },
    });
  };

  const saveAdminSalary = (confirmed = false) => {
    if (!isSuper) return notify('Only the Super Admin can update admin salaries.');
    const admin = admins.find((item) => item.id === draft.id);
    if (!admin) return setModal(null);
    if (accountStatus(admin) !== 'active') return notify('Payroll can only be updated for active admins.');
    if (![draft.salaryText, draft.esiText, draft.pfText, draft.extraLeaveText, draft.extraLeaveDeductionText].every(isNonNegativeNumber)) {
      return notify('Enter valid non-negative amounts for every admin payroll field.');
    }
    const paymentDetails = draft.paymentDetails || {};
    const paymentChanged = (draft.paymentMethod || '') !== (admin.paymentMethod || '')
      || JSON.stringify(paymentDetails) !== JSON.stringify(admin.paymentDetails || {});
    if (draft.paid && (!admin.paid || paymentChanged)) {
      const error = paymentValidationError(draft.paymentMethod, paymentDetails);
      if (error) return notify(error);
    }
    const extraLeaveDaysCount = Number(draft.extraLeaveText);
    const changes = {
      salary: Number(draft.salaryText),
      esi: Number(draft.esiText),
      pf: Number(draft.pfText),
      extraLeaveDeduction: calculateExtraLeaveDeduction(Number(draft.salaryText), extraLeaveDaysCount),
      paid: !!draft.paid,
    };
    if (draft.paid && (!admin.paid || paymentChanged)) {
      changes.paymentMethod = draft.paymentMethod;
      changes.paymentDetails = { ...paymentDetails };
    }
    if (draft.paid && !admin.paid) {
      const installment = scheduledLoanDeduction({ ...admin, ...changes }, payrollMonth);
      changes.loanBalance = Math.max(0, loanBalance({ ...admin, ...changes }) - installment);
      changes.loanMonthsPaid = Math.min(loanTermMonths({ ...admin, ...changes }), (Number(changes.loanMonthsPaid ?? admin.loanMonthsPaid) || 0) + (installment > 0 ? 1 : 0));
      changes.loanLastPaidMonth = installment > 0 ? payrollMonth : null;
      changes.loanLastDeduction = installment;
      if (installment > 0) changes.loanRequests = updateLoanRepaymentHistory(admin.loanRequests, admin.loanRequestId, payrollMonth, installment, changes.loanBalance, true);
    } else if (!draft.paid && admin.paid && admin.loanLastPaidMonth === payrollMonth) {
      changes.loanBalance = Math.min(Number(admin.loanPrincipal) || 0, loanBalance(admin) + (Number(admin.loanLastDeduction) || 0));
      changes.loanMonthsPaid = Math.max(0, (Number(admin.loanMonthsPaid) || 0) - 1);
      changes.loanRequests = updateLoanRepaymentHistory(admin.loanRequests, admin.loanRequestId, payrollMonth, Number(admin.loanLastDeduction) || 0, changes.loanBalance, false);
      changes.loanLastPaidMonth = null;
      changes.loanLastDeduction = 0;
    }
    if (draft.paid && !admin.paid && !confirmed) {
      return confirmAccountAction(
        'Confirm salary payment?',
        `Mark ${admin.name}'s ${payrollMonth} salary of ${money(payrollDraftAdminNetSalary(draft, payrollMonth))} as paid? This also records the scheduled loan deduction, if any.`,
        'Process payment',
        () => saveAdminSalary(true),
      );
    }
    updateAdmin(admin.id, changes);
    log(`Updated ${payrollMonth} salary for admin ${admin.name}; payment ${draft.paid ? 'paid' : 'pending'}.`);
    setModal(null);
  };

  const openLoanEditor = (personType, person = null, loan = null) => {
    if (!isSuper) return notify('Only the Super Admin can manage loans.');
    if (loan && (!person || person.loanRequestId !== loan.id)) return notify('Only the current loan can be edited.');
    showModal('loanEdit', loan ? {
      personType,
      personId: person.id,
      personIds: [person.id],
      loanId: loan.id,
      loanAmount: String(loan.approvedAmount || loan.requestedAmount || person.loanPrincipal || ''),
      loanIssueDate: loan.loanDate || loan.requestedAt || currentDate(),
      repaymentMonths: String(loan.repaymentMonths || loan.requestedRepaymentMonths || loanTermMonths(person)),
      monthlyRepayment: String(loan.monthlyRepayment || person.loanMonthlyRepayment || ''),
      loanReason: loan.reason || '',
    } : {
      personType,
      personId: person?.id || '',
      personIds: person ? [person.id] : [],
      loanId: '',
      loanAmount: '',
      loanIssueDate: localDateKey(),
      repaymentMonths: '',
      monthlyRepayment: '',
      loanReason: '',
    });
  };

  const saveLoanRecord = () => {
    if (!isSuper) return notify('Only the Super Admin can create or update loans.');
    const personType = draft.personType;
    const editing = !!draft.loanId;
    const targetIds = editing
      ? (draft.personId ? [draft.personId] : [])
      : [...new Set((Array.isArray(draft.personIds) && draft.personIds.length ? draft.personIds : (draft.personId ? [draft.personId] : [])).filter(Boolean))];
    const targets = targetIds
      .map((targetId) => (personType === 'employee'
        ? employees.find((employee) => employee.id === targetId)
        : personType === 'admin' ? admins.find((admin) => admin.id === targetId) : null))
      .filter(Boolean);
    if (!targets.length) return notify(personType === 'admin' ? 'Select an admin receiving the loan.' : 'Select at least one employee receiving the loan.');
    for (const person of targets) {
      if (!editing && accountStatus(person) !== 'active') return notify('New loans can only be recorded for active accounts.');
      if (editing && person.loanRequestId !== draft.loanId) return notify('This loan is no longer the current loan for the selected person.');
      if (!editing && loanBalance(person) > 0) return notify(`${person.name} already has an active loan balance.`);
    }
    if (!isPositiveInteger(draft.loanAmount)) return notify('Enter a valid positive whole-number loan amount.');
    if (!isValidLocalDateKey(draft.loanIssueDate)) return notify('Enter a valid loan issue date.');
    if (!isPositiveInteger(draft.repaymentMonths) || Number(draft.repaymentMonths) > 60) return notify('Enter a valid repayment duration between 1 and 60 months.');
    const computedMonthlyRepayment = Number((Number(draft.loanAmount) / Number(draft.repaymentMonths)).toFixed(2));
    if (!(computedMonthlyRepayment > 0)) return notify('Monthly repayment amount must be greater than 0.');
    if (!String(draft.loanReason || '').trim()) return notify('Enter a reason or remarks for the loan.');

    const amount = Number(draft.loanAmount);
    const duration = Number(draft.repaymentMonths);
    const monthlyRepayment = computedMonthlyRepayment;
    const issueDate = draft.loanIssueDate.trim();
    const repaymentStartMonth = payrollMonthFromDate(issueDate);
    if (!repaymentStartMonth) return notify('Enter a valid loan issue date.');
    const schedule = buildLoanSchedule(amount, monthlyRepayment, repaymentStartMonth);

    const updatedById = new Map();
    for (const person of targets) {
      const requests = Array.isArray(person.loanRequests) ? person.loanRequests : [];
      const existing = editing ? requests.find((request) => request.id === draft.loanId) : null;
      if (editing && !existing) return notify('The loan record was not found.');
      const previouslyRepaid = editing
        ? Math.max(0, (Number(person.loanPrincipal) || 0) - loanBalance(person))
        : 0;
      const outstandingBalance = Math.max(0, amount - previouslyRepaid);
      const loanId = existing?.id || id();
      const history = [...(Array.isArray(existing?.history) ? existing.history : [])];
      history.push({
        date: currentDate(),
        event: editing
          ? `Loan details updated by the Super Admin; principal ${money(amount)}, monthly repayment ${money(monthlyRepayment)}, outstanding balance ${money(outstandingBalance)}.`
          : `Loan of ${money(amount)} issued by the Super Admin; repayment of ${money(monthlyRepayment)} for ${duration} months starts ${repaymentStartMonth}.`,
      });
      const loanRecord = {
        ...(existing || {}),
        id: loanId,
        requestedAmount: amount,
        requestedRepaymentMonths: duration,
        reason: draft.loanReason.trim(),
        requestedAt: existing?.requestedAt || issueDate,
        status: outstandingBalance > 0 ? 'Active' : 'Completed',
        approvedAmount: amount,
        monthlyRepayment,
        loanDate: issueDate,
        repaymentStartMonth,
        repaymentMonths: duration,
        repaymentSchedule: schedule,
        outstandingBalance,
        repaymentHistory: Array.isArray(existing?.repaymentHistory) ? existing.repaymentHistory : [],
        history,
      };
      updatedById.set(person.id, {
        ...person,
        loanRequestId: loanId,
        loanPrincipal: amount,
        loanBalance: outstandingBalance,
        loanTermMonths: duration,
        loanMonthsPaid: Number(person.loanMonthsPaid) || 0,
        loanMonthlyRepayment: monthlyRepayment,
        loanDate: issueDate,
        loanReason: draft.loanReason.trim(),
        loanStartMonth: repaymentStartMonth,
        ...(editing ? {} : { loanLastPaidMonth: null, loanLastDeduction: 0, loanMonthsPaid: 0 }),
        loanRequests: existing
          ? requests.map((request) => request.id === loanId ? loanRecord : request)
          : [...requests, loanRecord],
      });
    }

    if (personType === 'employee') {
      setEmployees((current) => current.map((item) => updatedById.get(item.id) || item));
    } else {
      setAdmins((current) => current.map((item) => updatedById.get(item.id) || item));
    }
    targets.forEach((person) => {
      const updated = updatedById.get(person.id);
      const personIdLabel = personType === 'employee' ? displayEmployeeId(person) : displayAdminId(person);
      log(`${editing ? 'Updated' : 'Issued'} a ${money(amount)} loan for ${person.name} (${personIdLabel}); outstanding balance ${money(updated.loanBalance)}.`);
    });
    setModal(null);
  };

  const deleteLoanRecord = (personType, person, request) => {
    if (!isSuper) return notify('Only the Super Admin can delete loan records.');
    const currentPerson = personType === 'employee'
      ? employees.find((employee) => employee.id === person.id)
      : admins.find((admin) => admin.id === person.id);
    if (!currentPerson || !(currentPerson.loanRequests || []).some((loan) => loan.id === request.id)) {
      return notify('The loan record was not found.', 'error');
    }
    confirmAccountAction(
      'Delete loan record?',
      `Permanently delete this ${money(request.approvedAmount || request.requestedAmount)} loan for ${currentPerson.name}, including its repayment history? Salary records will remain, but this loan and its deductions will be removed. This cannot be undone.`,
      'Delete loan',
      () => {
        const removeLoan = (item) => {
          if (item.id !== currentPerson.id) return item;
          const updated = {
            ...item,
            loanRequests: (item.loanRequests || []).filter((loan) => loan.id !== request.id),
          };
          if (item.loanRequestId === request.id) {
            [
              'loanRequestId',
              'loanPrincipal',
              'loanBalance',
              'loanTermMonths',
              'loanMonthsPaid',
              'loanMonthlyRepayment',
              'loanDate',
              'loanReason',
              'loanStartMonth',
              'loanLastPaidMonth',
              'loanLastDeduction',
            ].forEach((field) => delete updated[field]);
          }
          return updated;
        };
        if (personType === 'employee') {
          setEmployees((current) => current.map((item) => {
            const updated = removeLoan(item);
            return updated === item ? item : { ...updated, overtime: employeeOvertimeBonus(updated) };
          }));
        } else {
          setAdmins((current) => current.map((item) => {
            const updated = removeLoan(item);
            return updated === item ? item : { ...updated, overtime: overtimeBonus(updated) };
          }));
        }
        log(`Deleted a ${money(request.approvedAmount || request.requestedAmount)} loan record for ${currentPerson.name}.`);
      },
    );
  };

  const exportSalaryReceipt = async (html, recipientName, recordType, dialogTitle = `${recipientName} ${payrollMonth} salary receipt`, period = payrollMonth) => {
    try {
      if (Platform.OS === 'web') {
        const receiptFrame = document.createElement('iframe');
        receiptFrame.setAttribute('title', dialogTitle);
        receiptFrame.setAttribute('aria-hidden', 'true');
        receiptFrame.style.cssText = 'position:fixed;inset:0;width:100%;height:100%;border:0;z-index:2147483647;background:#fff;';
        document.body.appendChild(receiptFrame);
        const receiptWindow = receiptFrame.contentWindow;
        if (!receiptWindow) {
          receiptFrame.remove();
          throw new Error('Could not prepare the PDF for printing.');
        }
        receiptWindow.document.open();
        receiptWindow.document.write(html);
        receiptWindow.document.close();
        receiptWindow.onafterprint = () => receiptFrame.remove();
        setTimeout(() => {
          try {
            receiptWindow.focus();
            receiptWindow.print();
          } catch (error) {
            receiptFrame.remove();
            notify(`Could not open the print dialog: ${error.message}`);
          }
        }, 300);
      } else {
        const file = await Print.printToFileAsync({ html });
        if (await Sharing.isAvailableAsync()) {
          await Sharing.shareAsync(file.uri, { mimeType: 'application/pdf', dialogTitle });
        } else {
          notify(`PDF saved to ${file.uri}`);
        }
      }
      log(`Opened ${period} ${recordType} PDF for ${recipientName}.`);
    } catch (error) {
      notify(`Could not export the PDF: ${error.message}`);
    }
  };

  const generatePayslip = async (employee) => {
    if (!isSuper && !(hasPayrollAccess && ownAdmin?.employeeIds.includes(employee.id))) {
      return notify('You do not have payroll access to this employee.');
    }
    const principal = Number(employee.loanPrincipal) || 0;
    const loanRows = (isSuper || hasLoanAccess) && principal > 0 ? [
      ['Original loan principal', money(principal)],
      ['Monthly repayment', money(employee.loanMonthlyRepayment || loanDeduction(employee, payrollMonth))],
      ['Repayment schedule', `${loanTermMonths(employee)} months from ${employee.loanStartMonth || 'not recorded'}`],
      [`Outstanding loan balance ${employee.paid ? 'after' : 'before'} payout`, money(loanBalance(employee))],
    ] : null;
    const base = Number(employee.base) || 0;
    const overtime = employeeOvertimeBonus(employee);
    const totalDeductions = Number(employee.esi || 0) + Number(employee.pf || 0)
      + extraLeaveDeduction(employee) + loanDeduction(employee, payrollMonth);
    const payout = netSalary(employee, payrollMonth);
    const paymentRows = paymentReceiptRows(employee);
    const html = buildSalaryReceiptHtml({
      period: payrollMonth,
      recipientName: employee.name,
      recipientSubtitle: `${displayEmployeeId(employee)} · ${employee.title || 'Employee'} · ${employee.department || 'Department not recorded'} · ${employee.email || 'Email not recorded'}`,
      paid: employee.paid,
      netPay: money(payout),
      sections: [
        {
          title: 'Earnings', rows: [
            ['Base salary', money(base)],
            ['Overtime earnings', money(overtime)],
            ['Gross earnings', money(base + overtime)],
          ]
        },
        {
          title: 'Deductions', rows: [
            ['ESI contribution', `−${money(employee.esi)}`],
            ['PF contribution', `−${money(employee.pf)}`],
            [`Extra-leave deduction (${employeeExtraLeaveDays(employee)} day(s); CL excluded)`, `−${money(extraLeaveDeduction(employee))}`],
            ['Loan installment', `−${money(loanDeduction(employee, payrollMonth))}`],
            ['Total deductions', `−${money(totalDeductions)}`],
          ]
        },
        ...(loanRows ? [{ title: 'Loan summary', rows: loanRows }] : []),
        { title: 'Payment record', rows: paymentRows },
      ],
    });
    await exportSalaryReceipt(html, employee.name, 'employee salary');
  };

  const downloadAttendanceReport = async () => {
    if (!isSuper && !hasAttendanceAccess) return notify('Attendance Reports are not enabled for your admin account.');
    const employee = attendanceReportEmployees.find((item) => item.id === attendanceReportEmployeeId)
      || attendanceReportEmployees[0];
    if (!employee) return notify('Select an employee for the attendance report.');
    if (!isSuper && !ownAdmin?.employeeIds.includes(employee.id)) return notify('You can only download reports for employees assigned to your admin account.');
    const match = String(attendanceReportMonth || '').match(/^(\d{4})-(\d{2})$/);
    const year = match ? Number(match[1]) : 0;
    const month = match ? Number(match[2]) : 0;
    if (year < 1 || month < 1 || month > 12) return notify('Select a valid report month.');

    const daysInMonth = new Date(year, month, 0).getDate();
    const monthLabel = new Date(year, month - 1, 1).toLocaleDateString('en-US', { month: 'long', year: 'numeric' });
    const recordForDate = (date) => (Array.isArray(employee.attendanceHistory) ? employee.attendanceHistory : [])
      .filter((record) => record.date === date && !record.demo)
      .sort((first, second) => String(second.updatedAt || '').localeCompare(String(first.updatedAt || '')))[0] || null;
    const reportRows = Array.from({ length: daysInMonth }, (_, index) => {
      const day = index + 1;
      const dateKey = `${match[1]}-${match[2]}-${String(day).padStart(2, '0')}`;
      const date = new Date(year, month - 1, day);
      const record = recordForDate(dateKey);
      const holiday = holidays.find((item) => item.date === dateKey);
      const attendance = String(record?.attendance || '').trim().toLowerCase();
      let statusKey = 'No record';
      if (attendance === 'present') statusKey = 'Present';
      else if (attendance === 'late') statusKey = 'Late';
      else if (attendance === 'absent') statusKey = 'Absent';
      else if (attendance === 'half day') statusKey = 'Half Day';
      else if (attendance === 'on leave' || attendance === 'leave') statusKey = 'Leave';
      else if (record?.leaveType && Number(record.leaveDays) > 0) statusKey = 'Leave';
      else if (holiday) statusKey = 'Holiday';
      else if (date.getDay() === 0) statusKey = 'Weekly Off';
      return {
        date: date.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }),
        day: date.toLocaleDateString('en-US', { weekday: 'short' }),
        status: statusKey === 'Holiday' && holiday ? `Holiday · ${holiday.name}` : statusKey,
        statusKey,
        checkIn: record?.punchIn && record.punchIn !== '—' ? record.punchIn : '—',
        checkOut: record?.punchOut && record.punchOut !== '—' ? record.punchOut : '—',
        workingHours: formatDuration(workingMinutesForRecord(record)),
      };
    });
    const statuses = ['Present', 'Late', 'Absent', 'Half Day', 'Leave', 'Holiday', 'Weekly Off', 'No record'];
    const summary = statuses.map((status) => [status, reportRows.filter((row) => row.statusKey === status).length]);
    const safeName = employee.name.trim().replace(/[<>:"/\\|?*]+/g, '_').replace(/\s+/g, '_');
    const filename = `${safeName}_Attendance_${monthLabel.replace(/\s+/g, '_')}.pdf`;
    const html = buildAttendanceReportHtml({ employee, monthLabel, filename, rows: reportRows, summary });
    await exportSalaryReceipt(html, employee.name, 'monthly attendance report', filename, monthLabel);
  };

  const generateAdminPayslip = async (admin) => {
    if (!isSuper && (!hasPayrollAccess || ownAdmin?.id !== admin.id)) return notify('Payroll access is not enabled for this admin account.');
    const overtime = overtimeBonus(admin);
    const extraLeaveDaysCount = adminExtraLeaveDays(admin);
    const extraLeaveDeductionAmount = adminExtraLeaveDeduction(admin);
    const loanInstallment = loanDeduction(admin, payrollMonth);
    const principal = Number(admin.loanPrincipal) || 0;
    const balance = loanBalance(admin);
    const totalDeductions = (Number(admin.esi) || 0) + (Number(admin.pf) || 0) + extraLeaveDeductionAmount + loanInstallment;
    const netPay = adminNetSalary(admin, payrollMonth);
    const paymentRows = paymentReceiptRows(admin);
    const loanRows = (isSuper || hasLoanAccess) && principal > 0 ? [
      ['Original loan principal', money(principal)],
      ['Monthly repayment', money(admin.loanMonthlyRepayment || loanInstallment)],
      ['Repayment schedule', `${loanTermMonths(admin)} months from ${admin.loanStartMonth || 'not recorded'}`],
      [`Outstanding loan balance ${admin.paid ? 'after' : 'before'} payout`, money(balance)],
    ] : null;
    const html = buildSalaryReceiptHtml({
      period: payrollMonth,
      recipientName: admin.name,
      recipientSubtitle: `Admin · ${admin.title || 'Role not recorded'} · ${admin.email || 'Email not recorded'}`,
      paid: admin.paid,
      netPay: money(netPay),
      sections: [
        {
          title: 'Recorded salary', rows: [
            ['Monthly base salary', money(admin.salary)],
            ['Overtime earnings', overtime < 0 ? `−${money(Math.abs(overtime))}` : money(overtime)],
            ['Gross earnings', money((Number(admin.salary) || 0) + overtime)],
          ]
        },
        {
          title: 'Deductions', rows: [
            ['ESI contribution', `−${money(admin.esi)}`],
            ['PF contribution', `−${money(admin.pf)}`],
            [`Extra-leave deduction (${extraLeaveDaysCount} day(s); CL excluded)`, `−${money(extraLeaveDeductionAmount)}`],
            ['Loan installment', `−${money(loanInstallment)}`],
            ['Total deductions', `−${money(totalDeductions)}`],
          ]
        },
        ...(loanRows ? [{ title: 'Loan summary', rows: loanRows }] : []),
        { title: 'Payment record', rows: paymentRows },
      ],
    });
    await exportSalaryReceipt(html, admin.name, 'admin salary');
  };

  const generatePayrollReport = async () => {
    if (!isSuper && !hasPayrollAccess) return notify('Assigned payroll reports are not enabled for your admin account.');
    const reportEmployees = isSuper
      ? activeEmployees
      : activeEmployees.filter((employee) => ownAdmin && ownAdmin.employeeIds.includes(employee.id));
    if (!reportEmployees.length) return notify('No assigned employees are available for the payroll report.');
    const pdfMoney = (value) => `INR ${Math.round(Number(value) || 0).toLocaleString('en-IN')}`;
    const reportTitle = isSuper ? 'Employee Payroll Report' : 'Assigned Employee Payroll Report';
    const generatedOn = localDateKey();
    const totalNetPayroll = reportEmployees.reduce((sum, employee) => sum + netSalary(employee, payrollMonth), 0);
    const totalDeductions = reportEmployees.reduce(
      (sum, employee) => sum + (Number(employee.esi) || 0) + (Number(employee.pf) || 0) + extraLeaveDeduction(employee) + loanDeduction(employee, payrollMonth),
      0,
    );
    const paidCount = reportEmployees.filter((employee) => employee.paid).length;
    const pendingCount = reportEmployees.length - paidCount;

    try {
      if (Platform.OS === 'web' && typeof document !== 'undefined' && typeof URL !== 'undefined') {
        const columns = [
          { label: 'Employee Name', width: 98, maxChars: 18, bold: true },
          { label: 'Emp ID', width: 56, maxChars: 9 },
          { label: 'Department', width: 74, maxChars: 13 },
          { label: 'Job Title', width: 86, maxChars: 15 },
          { label: 'Basic Salary', width: 64, maxChars: 12 },
          { label: 'OT', width: 52, maxChars: 10 },
          { label: 'PF', width: 48, maxChars: 9 },
          { label: 'ESI', width: 48, maxChars: 9 },
          { label: 'Other Ded.', width: 66, maxChars: 12 },
          { label: 'Loan Ded.', width: 62, maxChars: 11 },
          { label: 'Net Salary', width: 74, maxChars: 13, bold: true },
          { label: 'Status', width: 58, maxChars: 10 },
        ];
        const pdfRows = reportEmployees.map((employee) => [
          employee.name || '-',
          displayEmployeeId(employee),
          employee.department || '-',
          employee.title || '-',
          pdfMoney(employee.base),
          pdfMoney(employeeOvertimeBonus(employee)),
          pdfMoney(employee.pf),
          pdfMoney(employee.esi),
          pdfMoney(extraLeaveDeduction(employee)),
          pdfMoney(loanDeduction(employee, payrollMonth)),
          pdfMoney(netSalary(employee, payrollMonth)),
          employee.paid ? 'Paid' : 'Pending',
        ]);
        const metaLines = [
          isSuper
            ? `Generated By: ${user?.name || 'Super Admin'} (Super Admin) | Payroll Period: ${payrollMonth}`
            : `Admin: ${ownAdmin?.name || user?.name || 'Admin'} (Admin ID: ${displayAdminId(ownAdmin)}) | Payroll Period: ${payrollMonth}`,
          `Report Date: ${generatedOn} | Employees Included: ${reportEmployees.length}`,
        ];
        const summaryLines = [
          `Summary: ${reportEmployees.length} Employee(s) | Paid: ${paidCount} | Pending: ${pendingCount} | Total Deductions: ${pdfMoney(totalDeductions)}`,
          `Total Net Payroll (${payrollMonth}): ${pdfMoney(totalNetPayroll)}`,
        ];
        const pdfBytes = buildPayrollReportPdfBytes({
          orgName: 'Guptha Offset Printers',
          title: reportTitle,
          metaLines,
          columns,
          rows: pdfRows,
          summaryLines,
        });
        const blob = new Blob([pdfBytes], { type: 'application/pdf' });
        const downloadUrl = URL.createObjectURL(blob);
        const safeMonth = String(payrollMonth || generatedOn).trim().replace(/\s+/g, '_');
        const filename = isSuper ? `Payroll_Report_${safeMonth}.pdf` : `Assigned_Payroll_Report_${safeMonth}.pdf`;
        const link = document.createElement('a');
        link.href = downloadUrl;
        link.download = filename;
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
        window.setTimeout(() => URL.revokeObjectURL(downloadUrl), 1000);
        notify(`${filename} downloaded.`, 'success');
      } else {
        const rows = reportEmployees.map((employee) => `<tr><td>${escapeHtml(employee.name)}</td><td>${escapeHtml(displayEmployeeId(employee))}</td><td>${escapeHtml(employee.department || '—')}</td><td>${escapeHtml(employee.title || '—')}</td><td>${money(employee.base)}</td><td>${money(employeeOvertimeBonus(employee))}</td><td>${money(employee.pf)}</td><td>${money(employee.esi)}</td><td>${money(extraLeaveDeduction(employee))}</td><td>${money(loanDeduction(employee, payrollMonth))}</td><td><strong>${money(netSalary(employee, payrollMonth))}</strong></td><td>${employee.paid ? 'Paid' : 'Pending'}</td></tr>`).join('');
        const adminLine = isSuper
          ? `Super Admin: ${escapeHtml(user?.name || 'Super Admin')}`
          : `Admin: ${escapeHtml(ownAdmin?.name || user?.name || 'Admin')} (Admin ID: ${escapeHtml(ownAdmin?.id || user?.adminId || '—')})`;
        const html = `<html><head><style>@page{size:landscape;margin:14mm}body{font-family:Arial,sans-serif;color:#1F2937;padding:16px}h1{margin:0;color:#0866B5;font-size:18px}h2{margin:6px 0 8px;font-size:15px}p.meta{margin:2px 0;font-size:11px;color:#667085}table{width:100%;border-collapse:collapse;font-size:11px;margin-top:12px}th,td{text-align:left;padding:7px;border:1px solid #D0D5DD}th{background:#F2F4F7;color:#1F2937}.summary{margin-top:14px;padding:10px 12px;background:#EAF4FB;border:1px solid #D4EAF8;font-size:12px}</style></head><body><h1>Guptha Offset Printers</h1><h2>${escapeHtml(reportTitle)}</h2><p class="meta">${adminLine} · Payroll Month: ${escapeHtml(payrollMonth)} · Generated: ${escapeHtml(generatedOn)}</p><table><thead><tr><th>Employee Name</th><th>Employee ID</th><th>Department</th><th>Job Title</th><th>Basic Salary</th><th>OT Earnings</th><th>PF</th><th>ESI</th><th>Other Deductions</th><th>Loan Deduction</th><th>Net Salary</th><th>Status</th></tr></thead><tbody>${rows}</tbody></table><div class="summary"><strong>Total Employees:</strong> ${reportEmployees.length} · <strong>Paid:</strong> ${paidCount} · <strong>Pending:</strong> ${pendingCount} · <strong>Total Net Payroll:</strong> ${money(totalNetPayroll)}</div></body></html>`;
        const file = await Print.printToFileAsync({ html });
        if (await Sharing.isAvailableAsync()) await Sharing.shareAsync(file.uri, { mimeType: 'application/pdf', dialogTitle: reportTitle });
        else notify(`Payroll report saved to ${file.uri}`);
      }
      log(`Generated the ${payrollMonth} ${isSuper ? 'organisation' : 'assigned team'} payroll report.`);
    } catch (error) {
      notify(`Could not generate the payroll report: ${error.message}`);
    }
  };

  if (!user) {
    const loginFeatures = [
      { key: 'speed', icon: '◷', iconColor: isDark ? '#67E8F9' : '#0891B2', title: 'Fast & Reliable' },
      { key: 'eco', icon: '🌿', iconColor: isDark ? '#6EE7B7' : '#059669', title: 'Eco-Friendly' },
    ];
    return (
      <ThemeContext.Provider value={{ colors: COLORS, styles, isDark }}>
        <MotionContext.Provider value={reduceMotion}>
          <ImageBackground
            source={isDark ? require('./assets/login-bg.jpg') : require('./assets/login-bg-light.jpg')}
            resizeMode="cover"
            style={[styles.animatedLoginPage, { minHeight: height }, !isDark && styles.animatedLoginPageLight]}
            imageStyle={[styles.animatedLoginBgImage, !isDark && styles.animatedLoginBgImageLight]}
          >
            <StatusBar barStyle={isDark ? 'light-content' : 'dark-content'} />
            <View pointerEvents="none" style={[styles.loginBgOverlay, !isDark && styles.loginBgOverlayLight]} />
            <CinematicLoginBackdrop isDark={isDark} />
            <ScrollView
              style={styles.loginPageScroll}
              contentContainerStyle={[styles.animatedLoginScrollContent, !wide && styles.animatedLoginScrollContentCompact]}
              keyboardShouldPersistTaps="handled"
            >
              {/* Top Header */}
              <View style={[styles.loginHeaderBar, !wide && styles.loginHeaderBarCompact]}>
                <View style={{ flex: 1 }} />
                <Pressable
                  onPress={toggleLoginTheme}
                  style={({ pressed }) => [
                    styles.loginNavMoonWrap,
                    !isDark && styles.loginNavMoonWrapLight,
                    !reduceMotion && Platform.OS === 'web' && styles.motionTransition,
                    pressed && styles.buttonPressed,
                  ]}
                  accessibilityRole="button"
                  accessibilityLabel={isDark ? 'Switch to light mode' : 'Switch to dark mode'}
                >
                  <Text style={[styles.loginNavMoon, !isDark && styles.loginNavMoonLight]}>{isDark ? '☾' : '☀'}</Text>
                </Pressable>
              </View>

              {/* Main Split Content */}
              <View style={[styles.loginMainGrid, wide ? styles.loginMainGridWide : styles.loginMainGridCompact]}>
                {/* Left Logo & Feature Cards */}
                <View style={[styles.printerShowcase, wide ? styles.printerShowcaseWide : styles.printerShowcaseCompact]}>
                  <View style={[styles.loginLogoWrap, !isDark && styles.loginLogoWrapLight, !wide && styles.loginLogoWrapCompact]}>
                    <Image
                      source={require('./assets/guptha-logo.png')}
                      resizeMode="contain"
                      style={[styles.loginBrandLogoImg, !wide && styles.loginBrandLogoImgCompact]}
                      accessibilityLabel="Guptha Offset Printers"
                    />
                  </View>

                  <LoginPrinterUnit isDark={isDark} />

                  <View style={[styles.printerFeatureRow, !wide && styles.printerFeatureRowCompact]}>
                    {loginFeatures.map((item) => (
                      <View
                        key={item.key}
                        style={[
                          styles.printerFeatureCard,
                          !isDark && styles.printerFeatureCardLight,
                          !wide && styles.printerFeatureCardCompact,
                        ]}
                      >
                        <View style={[styles.printerFeatureIconWrap, !isDark && styles.printerFeatureIconWrapLight]}>
                          <Text style={[styles.printerFeatureIcon, { color: item.iconColor }]}>{item.icon}</Text>
                        </View>
                        <Text style={[styles.printerFeatureLabel, !isDark && styles.printerFeatureLabelLight]}>{item.title}</Text>
                      </View>
                    ))}
                  </View>
                </View>

                {/* Right Column: HRMS Log In Banner + Glassmorphic Login Card */}
                <View style={[styles.loginRightColumn, wide ? styles.loginRightColumnWide : styles.loginRightColumnCompact]}>
                  <View style={styles.hrmsLoginBanner}>
                    <View style={styles.hrmsLoginTitleRow}>
                      <Text style={[styles.hrmsLoginTitlePrimary, !isDark && styles.hrmsLoginTitlePrimaryLight]}>HRMS </Text>
                      <Text style={[styles.hrmsLoginTitleAccent, !isDark && styles.hrmsLoginTitleAccentLight]}>LOG IN</Text>
                    </View>
                    <View style={[styles.hrmsLoginAccentBar, Platform.OS === 'web' && styles.hrmsLoginAccentBarWeb]} />
                  </View>

                  <AnimatedLoginCard isDark={isDark} wide={wide}>
                    <Text style={[styles.animatedLoginTitle, !isDark && styles.animatedLoginTitleLight]}>Welcome Back</Text>
                    <Text style={[styles.animatedLoginLead, !isDark && styles.animatedLoginLeadLight]}>Sign in to your account</Text>

                    <View
                      style={[
                        styles.darkInputGroup,
                        !isDark && styles.lightInputGroup,
                        !reduceMotion && Platform.OS === 'web' && styles.motionTransition,
                        focusedLoginField === 'email' && (isDark ? styles.loginInputFocusedDark : styles.loginInputFocusedLight),
                      ]}
                    >
                      <Text style={[styles.darkInputLeadingIcon, !isDark && styles.lightInputIcon]}>✉</Text>
                      <TextInput
                        value={email}
                        onChangeText={(value) => setEmail(sanitizeEmailInput(value))}
                        onFocus={() => setFocusedLoginField('email')}
                        onBlur={() => setFocusedLoginField((current) => current === 'email' ? '' : current)}
                        placeholder="Email Address"
                        placeholderTextColor={isDark ? '#8EA3C3' : '#64748B'}
                        keyboardType="email-address"
                        autoCapitalize="none"
                        autoCorrect={false}
                        style={[styles.darkGlassInput, !isDark && styles.lightGlassInput]}
                        returnKeyType="next"
                      />
                    </View>

                    <View
                      style={[
                        styles.darkInputGroup,
                        !isDark && styles.lightInputGroup,
                        !reduceMotion && Platform.OS === 'web' && styles.motionTransition,
                        focusedLoginField === 'password' && (isDark ? styles.loginInputFocusedDark : styles.loginInputFocusedLight),
                      ]}
                    >
                      <Text style={[styles.darkInputLeadingIcon, !isDark && styles.lightInputIcon]}>🔒</Text>
                      <TextInput
                        value={password}
                        onChangeText={setPassword}
                        onFocus={() => setFocusedLoginField('password')}
                        onBlur={() => setFocusedLoginField((current) => current === 'password' ? '' : current)}
                        placeholder="Password"
                        placeholderTextColor={isDark ? '#8EA3C3' : '#64748B'}
                        secureTextEntry={!showLoginPassword}
                        style={[styles.darkGlassInput, !isDark && styles.lightGlassInput]}
                        returnKeyType="done"
                        onSubmitEditing={signIn}
                      />
                      <Pressable
                        onPress={() => setShowLoginPassword((current) => !current)}
                        style={styles.darkInputTrailingBtn}
                        accessibilityRole="button"
                        accessibilityLabel={showLoginPassword ? 'Hide password' : 'Show password'}
                      >
                        <Text style={[styles.darkInputTrailingIcon, !isDark && styles.lightInputIcon]}>{showLoginPassword ? '🙈' : '👁'}</Text>
                      </Pressable>
                    </View>

                    <View style={styles.loginOptionsRow}>
                      <Pressable
                        onPress={() => setRememberLogin((current) => !current)}
                        style={styles.rememberOption}
                        accessibilityRole="checkbox"
                        accessibilityState={{ checked: rememberLogin }}
                      >
                        <View style={[styles.rememberBox, !isDark && styles.rememberBoxLight, rememberLogin && styles.rememberBoxChecked]}>
                          {rememberLogin && <Text style={styles.rememberTick}>✓</Text>}
                        </View>
                        <Text style={[styles.rememberLabel, !isDark && styles.rememberLabelLight]}>Remember me</Text>
                      </Pressable>
                      <Pressable onPress={() => notify('Please contact your Super Admin to reset your password.')} accessibilityRole="button">
                        <Text style={[styles.forgotPasswordText, !isDark && styles.forgotPasswordTextLight]}>Forgot Password?</Text>
                      </Pressable>
                    </View>

                    {!!loginError && <Text style={[styles.darkLoginError, !isDark && styles.lightLoginError]}>{loginError}</Text>}

                    <ShimmerLoginButton title="Login  →" onPress={signIn} />
                  </AnimatedLoginCard>
                </View>
              </View>
            </ScrollView>
            <Modal visible={!!feedback} transparent animationType={reduceMotion ? 'none' : 'fade'} onRequestClose={dismissFeedback}>
              <InAppDialog dialog={feedback} busy={feedbackBusy} onDismiss={dismissFeedback} onAction={handleFeedbackAction} />
            </Modal>
          </ImageBackground>
        </MotionContext.Provider>
      </ThemeContext.Provider>
    );
  }

  const attendanceDateLabel = new Date(`${attendanceDate}T00:00:00`).toLocaleDateString('en-US', { weekday: 'short', month: 'short', day: 'numeric', year: 'numeric' });
  const liveDateLabel = new Date(`${liveDate}T00:00:00`).toLocaleDateString('en-US', { weekday: 'short', month: 'short', day: 'numeric', year: 'numeric' });

  const renderOverview = () => {
    const loanBalanceTotal = visibleEmployees.reduce((sum, employee) => sum + loanBalance(employee), 0)
      + (ownAdmin ? loanBalance(ownAdmin) : 0);
    return <>
      <SectionTitle title={`Good ${new Date().getHours() < 12 ? 'morning' : 'afternoon'}, ${user.name.split(' ')[0]}`} subtitle={isSuper ? 'Here is what is happening across your organisation.' : 'Your team and priorities at a glance.'} />
      <View style={styles.metrics}>
        {hasAttendanceAccess && <>
          <Metric index={0} label="ASSIGNED TEAM" value={visibleEmployees.length} detail="attendance access" />
          <Metric index={1} label="PRESENT TODAY" value={visibleEmployees.filter((employee) => employee.attendance === 'Present').length} detail={attendanceDateLabel} tone="green" />
          <Metric index={2} label="NEEDS ATTENTION" value={visibleEmployees.filter((employee) => employee.attendance !== 'Present').length} detail="attendance status" tone="amber" />
        </>}
        {hasPayrollAccess && <>
          {!hasAttendanceAccess && <Metric index={0} label="ASSIGNED TEAM" value={visibleEmployees.length} detail="payroll access" />}
          <Metric index={3} label="PAYMENTS PENDING" value={visibleEmployees.filter((employee) => !employee.paid).length} detail={payrollMonth} tone="amber" />
          <Metric index={4} label="TEAM NET PAYROLL" value={money(visibleEmployees.reduce((sum, employee) => sum + netSalary(employee, payrollMonth), 0))} detail="assigned employees" tone="blue" />
        </>}
        {hasLoanAccess && <Metric index={5} label="TEAM LOAN BALANCE" value={money(loanBalanceTotal)} detail="assigned employees and your account" tone="amber" />}
      </View>
      {hasAttendanceAccess && <View style={styles.dashboardColumns}>
        <View style={[styles.panel, styles.growPanel]}>
          <SectionTitle title="My team attendance" subtitle={`Daily attendance status · ${attendanceDateLabel}`} />
          {visibleEmployees.length > 0 && (
            <AnimatedProgressBar
              label="Attendance completion"
              progress={visibleEmployees.filter((employee) => employee.attendance === 'Present').length / visibleEmployees.length}
              tone="green"
            />
          )}
          <ScrollView horizontal showsHorizontalScrollIndicator={false}>
            <View style={[styles.dataTable, { minWidth: 420 }]}>
              <View style={styles.tableHeader}><Text style={[styles.th, { flex: 2 }]}>EMPLOYEE</Text><Text style={styles.th}>STATUS</Text><Text style={styles.th}>PUNCH IN</Text></View>
              {visibleEmployees.slice(0, 5).map((employee) => <HoverTableRow key={employee.id}><Text style={[styles.tdStrong, { flex: 2 }]}>{employee.name} · {displayEmployeeId(employee)}</Text><View style={styles.tableCell}><Badge tone={attendanceTone(employee.attendance)}>{employee.attendance}</Badge></View><Text style={styles.td}>{employee.punchIn}</Text></HoverTableRow>)}
            </View>
          </ScrollView>
          <Button title="View team attendance" variant="soft" small onPress={() => setTab('Attendance Management')} />
        </View>
      </View>}
      {hasPayrollAccess && <View style={styles.panel}>
        <SectionTitle title="Assigned team payroll" subtitle="Payroll status for your assigned employees." />
        {visibleEmployees.length > 0 && (
          <AnimatedProgressBar
            label="Payroll paid progress"
            progress={visibleEmployees.filter((employee) => employee.paid).length / visibleEmployees.length}
            tone="blue"
          />
        )}
        <ScrollView horizontal showsHorizontalScrollIndicator={false}>
          <View style={[styles.dataTable, { minWidth: 420 }]}>
            <View style={styles.tableHeader}><Text style={[styles.th, { flex: 2 }]}>EMPLOYEE</Text><Text style={styles.th}>NET PAY</Text><Text style={styles.th}>PAYMENT</Text></View>
            {visibleEmployees.slice(0, 5).map((employee) => <HoverTableRow key={employee.id}><Text style={[styles.tdStrong, { flex: 2 }]}>{employee.name} · {displayEmployeeId(employee)}</Text><Text style={styles.tdStrong}>{money(netSalary(employee, payrollMonth))}</Text><View style={styles.tableCell}><Badge tone={employee.paid ? 'green' : 'amber'}>{employee.paid ? 'Paid' : 'Pending'}</Badge></View></HoverTableRow>)}
          </View>
        </ScrollView>
        <View style={styles.rowActions}>
          <Button title="View payroll management" variant="soft" small onPress={() => setTab('Payroll Management')} />
          {hasLoanAccess && <Button title="View loan management" variant="outline" small onPress={() => setTab('Loan Management')} />}
        </View>
      </View>}
      {!hasAttendanceAccess && !hasPayrollAccess && !hasLoanAccess && <View style={styles.notice}>
        <Text style={styles.noticeTitle}>No management modules assigned</Text>
        <Text style={styles.noticeText}>Contact the Super Admin to request Attendance or Payroll access.</Text>
      </View>}
    </>;
  };

  const renderAdmins = () => {
    if (!isSuper) return null;
    return <>
      <SectionTitle title="Admin accounts" subtitle="Assign modules and employees. Employees can be assigned to multiple admins." action={<View style={styles.rowActions}><Button title="+ Create departments" variant="outline" small onPress={() => showModal('departments', { newDepartment: '' })} /><Button title="+ Add employee" variant="outline" small onPress={() => showModal('newEmployee', {})} /><Button title="+ Add admin" small onPress={() => showModal('newAdmin', { employeeIds: [], salary: '20000', accessModule: 'attendance', modulePermissions: ['attendance'] })} /></View>} />
      {isSuper && <View style={styles.panel}>
        <SectionTitle title="Super Admin account" subtitle="Organisation-wide access." />
        {superAdmins.map((superAdmin) => <View key={superAdmin.id} style={styles.adminSalaryRow}>
          <View style={{ flex: 1 }}><Text style={styles.tdStrong}>{superAdmin.name}</Text><Text style={styles.tdSmall}>{superAdmin.email}</Text></View>
          <Badge tone="blue">Super Admin</Badge>
        </View>)}
      </View>}
      {isSuper && <View style={styles.panel}>
        <SectionTitle title="Admin access" subtitle="Credentials are not displayed in the dashboard." />
        {activeAdmins.map((admin) => <View key={`credentials-${admin.id}`} style={styles.auditLine}>
          <View style={{ flex: 1 }}>
            <Text style={styles.auditMessage}>{admin.name}</Text>
            <Text style={styles.auditMeta}>Email: {admin.email}</Text>
            <Text style={styles.auditMeta}>Status: Active</Text>
          </View>
        </View>)}
      </View>}
      <View style={styles.metrics}>
        <Metric index={0} label="ACTIVE ADMINS" value={activeAdmins.length} detail="Super Admin managed" />
        <Metric index={1} label="TEAM ASSIGNMENTS" value={activeAdmins.reduce((sum, admin) => sum + admin.employeeIds.filter((employeeId) => activeEmployees.some((employee) => employee.id === employeeId)).length, 0)} detail="active employee assignments" tone="green" />
        <Metric index={2} label="ADMIN PAYMENTS PENDING" value={activeAdmins.filter((admin) => !admin.paid).length} detail={payrollMonth} tone="amber" />
      </View>
      {isSuper && <View style={styles.panel}>
        <SectionTitle title="Admin attendance" action={<Button title="Sync biometric" variant="outline" small onPress={() => showModal('biometricSync', { endpoint: biometricEndpoint, token: biometricToken })} />} />
        <ScrollView horizontal showsHorizontalScrollIndicator>
          <View style={{ minWidth: 2500 }}>
            <View style={styles.dataTable}>
              <View style={styles.tableHeader}>
                <Text style={[styles.th, { flex: 1.4 }]}>ADMIN</Text>
                <Text style={[styles.th, { flex: 1.1 }]}>STATUS</Text>
                <Text style={styles.th}>PUNCH IN</Text>
                <Text style={styles.th}>PUNCH OUT</Text>
                <Text style={styles.th}>BREAK OUT</Text>
                <Text style={styles.th}>BREAK IN</Text>
                <Text style={[styles.th, { flex: 1.7 }]}>LUNCH BREAK</Text>
                <Text style={styles.th}>TAKEN DURATION</Text>
                <Text style={[styles.th, { flex: 1.2 }]}>SHIFT</Text>
                <Text style={[styles.th, { flex: 1.1 }]}>OVER TIMING</Text>
                <Text style={styles.th}>LEAVES*</Text>
                <Text style={[styles.th, { flex: 4 }]}>ACTIONS</Text>
              </View>
              {activeAdmins.map((admin) => <HoverTableRow key={`attendance-${admin.id}`}>
                <View style={{ flex: 1.4 }}><Text style={styles.tdStrong}>{admin.name}</Text><Text style={styles.tdSmall}>{admin.title}</Text></View>
                <View style={[styles.tableCell, { flex: 1.1 }]}><Badge tone={attendanceTone(admin.attendance || 'Not recorded')}>{admin.attendance || 'Not recorded'}</Badge></View>
                <Text style={styles.td}>{admin.punchIn || '—'}</Text>
                <Text style={styles.td}>{admin.punchOut || '—'}</Text>
                <Text style={styles.td}>{admin.breakOut || '—'}</Text>
                <Text style={styles.td}>{admin.breakIn || '—'}</Text>
                <View style={{ flex: 1.7 }}><Text style={styles.tdSmall}>Out {admin.lunchOut || '—'} · In {admin.lunchIn || '—'}</Text></View>
                <Text style={styles.td}>{formatDuration(lunchBreakMinutes(admin))}</Text>
                <Text style={[styles.td, { flex: 1.2 }]}>{admin.shift || '—'}</Text>
                <Text style={[styles.td, { flex: 1.1 }]}>{overTiming(admin) || '—'}</Text>
                <Text style={styles.td}>{countedLeaveDays(admin.leaves)}</Text>
                <View style={[styles.tableCell, { flex: 4, flexWrap: 'nowrap', gap: 4 }]}>
                  <Button title="Edit attendance" variant="soft" small onPress={() => showModal('adminAttendance', { ...admin, leaveType: 'None', leaveDays: '0', extraLeaves: String(adminExtraLeaveDays(admin)) })} />
                  <Button title="Detail" variant="outline" small onPress={() => showModal('adminPersonalDetail', { ...admin })} />
                  <Button title="Month" variant="outline" small onPress={() => {
                    setSelectedAdminHistoryId(admin.id);
                    setSelectedAttendanceDate(attendanceDate);
                    setAttendanceCalendarMonth(new Date(`${attendanceDate}T00:00:00`));
                    setModal('adminAttendanceHistory');
                  }} />
                  {['Present', 'Late'].includes(admin.attendance) && <Button title="Lunch out" variant="outline" small onPress={() => recordAdminLunchPunch(admin.id, 'out')} />}
                  {['Present', 'Late'].includes(admin.attendance) && <Button title="Lunch in" variant="outline" small onPress={() => recordAdminLunchPunch(admin.id, 'in')} />}
                </View>
              </HoverTableRow>)}
            </View>
          </View>
        </ScrollView>
      </View>}
      <View style={styles.adminGrid}>
        {admins.map((admin) => {
          const team = employees.filter((employee) => accountStatus(employee) === 'active' && admin.employeeIds.includes(employee.id));
          const status = accountStatus(admin);
          return <View style={[styles.panel, styles.adminCard]} key={admin.id}>
            <View style={styles.adminCardHead}><View style={styles.avatar}><Text style={styles.avatarText}>{admin.name.split(' ').map((part) => part[0]).join('')}</Text></View><View style={{ flex: 1 }}><Text style={styles.cardTitle}>{admin.name}</Text><Text style={styles.cardSub}>{admin.title} · {adminPermissions(admin).map((permission) => ADMIN_MODULE_PERMISSIONS.find((module) => module.key === permission)?.label).join(', ') || 'Dashboard only'}</Text></View><View style={{ gap: 5 }}><Badge tone={status === 'active' ? 'green' : status === 'inactive' ? 'amber' : 'red'}>{accountStatusLabel(status)}</Badge><Badge tone="blue">{team.length} employees</Badge></View></View>
            <Text style={styles.contactText}>{admin.email}</Text><Text style={styles.contactText}>{admin.phone || 'Phone not provided'}</Text>
            <View style={styles.detailStrip}><Text style={styles.detailLabel}>Salary · {money(admin.salary)}</Text><Badge tone={admin.paid ? 'green' : 'amber'}>{admin.paid ? 'Paid' : 'Pending'}</Badge></View>
            <Text style={styles.teamLabel}>ASSIGNED EMPLOYEES</Text>
            <Text style={styles.teamNames}>{team.map((employee) => employee.name).join('  ·  ') || 'No employees assigned'}</Text>
            {isSuper && <View style={styles.rowActions}>
              {status !== 'archived' && <Button title="Edit" variant="soft" small onPress={() => showModal('editAdmin', { ...admin })} />}
              {status !== 'archived' && (status === 'active'
                ? <Button title="Deactivate" variant="outline" small onPress={() => deactivateAdminAccount(admin)} />
                : <Button title="Reactivate" variant="soft" small onPress={() => reactivateAdminAccount(admin)} />)}
              <Button title="Delete" variant="danger" small onPress={() => deleteAdminAccount(admin)} />
              {status === 'active' && <Button title="Admin salary" variant="outline" small onPress={() => openAdminSalaryEditor(admin)} />}
            </View>}
          </View>;
        })}
      </View>
    </>;
  };

  const openEmployee = (employee) => {
    setSelectedEmployee(employee);
    showModal('employeeDetail', { ...employee });
  };

  const changeAttendanceCalendarMonth = (offset) => {
    const nextMonth = new Date(attendanceCalendarMonth.getFullYear(), attendanceCalendarMonth.getMonth() + offset, 1);
    setAttendanceCalendarMonth(nextMonth);
    setSelectedAttendanceDate(localDateKey(nextMonth));
  };

  const saveHoliday = () => {
    if (!isSuper) return notify('Only the Super Admin can manage holidays.');
    const name = holidayDraft.name.trim();
    const date = holidayDraft.date.trim();
    const parts = /^\d{4}-\d{2}-\d{2}$/.test(date) ? date.split('-').map(Number) : [];
    const parsedDate = parts.length === 3 ? new Date(parts[0], parts[1] - 1, parts[2]) : null;
    if (!isValidPersonName(name, 2)) return notify('Holiday name must be at least 2 characters (letters and spaces only, no numbers).');
    if (!HOLIDAY_CATEGORIES.includes(holidayDraft.category)) return notify('Select a valid holiday category.');
    if (!parsedDate || localDateKey(parsedDate) !== date) return notify('Enter a valid holiday date in YYYY-MM-DD format.');
    if (date < liveDate) return notify('Holidays can only be scheduled for today or a future date.');
    if (parsedDate.getDay() === 0) return notify('Sunday is already a weekly holiday and cannot be added as a holiday.');
    if (holidays.some((holiday) => holiday.id !== editingHolidayId && holiday.date === date && holiday.name.toLowerCase() === name.toLowerCase())) {
      return notify('That holiday is already recorded for this date.');
    }

    const holiday = { id: editingHolidayId || id(), date, name, category: holidayDraft.category, description: holidayDraft.description.trim() };
    setHolidays((current) => [...current.filter((item) => item.id !== holiday.id), holiday].sort((first, second) => first.date.localeCompare(second.date) || first.name.localeCompare(second.name)));
    log(`${editingHolidayId ? 'Updated' : 'Added'} ${holiday.category.toLowerCase()} holiday "${name}" on ${date}.`);
    setHolidayDraft({ name: '', category: 'Public', date: liveDate, description: '' });
    setEditingHolidayId(null);
    setShowHolidayForm(false);
    setHolidayCalendarMonth(new Date(parsedDate.getFullYear(), parsedDate.getMonth(), 1));
    setSelectedHolidayDate(date);
    setHolidayYearInput(String(parsedDate.getFullYear()));
  };

  const editHoliday = (holiday) => {
    if (!isSuper) return notify('Only the Super Admin can manage holidays.');
    if (holiday.date < liveDate) return notify('Past holidays cannot be edited.');
    const date = new Date(`${holiday.date}T00:00:00`);
    setEditingHolidayId(holiday.id);
    setShowHolidayForm(true);
    setHolidayDraft({ name: holiday.name, category: holiday.category, date: holiday.date, description: holiday.description || '' });
    setHolidayCalendarMonth(new Date(date.getFullYear(), date.getMonth(), 1));
    setSelectedHolidayDate(holiday.date);
    setHolidayYearInput(String(date.getFullYear()));
    contentScrollRef.current?.scrollTo?.({ y: 0, animated: true });
  };

  const cancelHolidayEdit = () => {
    setEditingHolidayId(null);
    setShowHolidayForm(false);
    setHolidayDraft({ name: '', category: 'Public', date: liveDate, description: '' });
  };

  const removeHoliday = (holiday) => {
    if (!isSuper) return notify('Only the Super Admin can manage holidays.');
    if (holiday.date < liveDate) return notify('Past holidays cannot be deleted.');
    const confirmation = `Remove "${holiday.name}" from ${holiday.date}?`;
    const remove = () => {
      setHolidays((current) => current.filter((item) => item.id !== holiday.id));
      if (editingHolidayId === holiday.id) cancelHolidayEdit();
      log(`Removed ${holiday.category.toLowerCase()} holiday "${holiday.name}" on ${holiday.date}.`);
    };
    confirmAccountAction('Remove holiday?', confirmation, 'Remove', remove);
  };

  const changeHolidayCalendarMonth = (offset) => {
    const nextMonth = new Date(holidayCalendarMonth.getFullYear(), holidayCalendarMonth.getMonth() + offset, 1);
    setHolidayCalendarMonth(nextMonth);
    setSelectedHolidayDate(localDateKey(nextMonth));
    setHolidayYearInput(String(nextMonth.getFullYear()));
  };

  const goToHolidayYear = () => {
    const year = Number(holidayYearInput);
    if (!/^\d{4}$/.test(holidayYearInput) || year < 1900 || year > 9999) return notify('Enter a calendar year between 1900 and 9999.');
    const nextMonth = new Date(year, holidayCalendarMonth.getMonth(), 1);
    setHolidayCalendarMonth(nextMonth);
    setSelectedHolidayDate(localDateKey(nextMonth));
  };

  const renderAdminAttendanceHistory = (admin) => {
    const year = attendanceCalendarMonth.getFullYear();
    const month = attendanceCalendarMonth.getMonth();
    const monthKey = `${year}-${String(month + 1).padStart(2, '0')}`;
    const weeks = calendarWeeks(attendanceCalendarMonth);
    const history = Array.isArray(admin.attendanceHistory) ? admin.attendanceHistory : [];
    const recordForDate = (date) => history.find((record) => record.date === date) || null;
    const selectedRecord = recordForDate(selectedAttendanceDate);
    const selectedDate = new Date(`${selectedAttendanceDate}T00:00:00`);

    return <>
      <View style={styles.detailBlock}>
        <Text style={styles.detailLabel}>MONTHLY ADMIN ATTENDANCE HISTORY</Text>
        <View style={styles.calendarHeader}>
          <Button title="Previous" variant="outline" small onPress={() => changeAttendanceCalendarMonth(-1)} />
          <Text style={styles.calendarMonth}>{attendanceCalendarMonth.toLocaleString('en-US', { month: 'long', year: 'numeric' })}</Text>
          <Button title="Next" variant="outline" small onPress={() => changeAttendanceCalendarMonth(1)} />
        </View>
        <AnimatedSection transitionKey={`admin-cal-${year}-${month}`}>
          <View style={styles.calendarWeek}>
            {['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'].map((day) => <Text key={day} style={styles.calendarWeekday}>{day}</Text>)}
          </View>
          {weeks.map((week, weekIndex) => <View key={`admin-week-${weekIndex}`} style={styles.calendarWeek}>
            {week.map((day, dayIndex) => {
              if (!day) return <View key={`admin-blank-${weekIndex}-${dayIndex}`} style={[styles.calendarDay, styles.calendarBlank]} />;
              const date = `${monthKey}-${String(day).padStart(2, '0')}`;
              const isSunday = new Date(year, month, day).getDay() === 0;
              const dayEvents = holidays.filter((holiday) => holiday.date === date);
              const dayRecord = recordForDate(date);
              return <Pressable key={date} onPress={() => setSelectedAttendanceDate(date)} style={[styles.calendarDay, isSunday && styles.calendarHoliday, dayEvents.length > 0 && styles.calendarPublicEvent, date === selectedAttendanceDate && styles.calendarSelected]}>
                <Text style={styles.calendarDayNumber}>{day}</Text>
                {isSunday && <Text style={styles.calendarHolidayText}>Sunday holiday</Text>}
                {dayEvents.map((holiday) => <Text key={holiday.id} numberOfLines={1} style={styles.calendarEventText}>{holiday.category} · {holiday.name}</Text>)}
                {dayRecord && <Text numberOfLines={1} style={styles.calendarStatusText}>{dayRecord.attendance}</Text>}
                {!dayRecord && !isSunday && !dayEvents.length && <Text style={styles.calendarNoRecord}>No record</Text>}
                {!dayRecord && (isSunday || dayEvents.length > 0) && <Text style={styles.calendarNoRecord}>No attendance</Text>}
              </Pressable>;
            })}
          </View>)}
        </AnimatedSection>
      </View>
    </>;
  };

  const renderAttendanceCalendar = (employee) => {
    const today = attendanceDate;
    const year = attendanceCalendarMonth.getFullYear();
    const month = attendanceCalendarMonth.getMonth();
    const monthKey = `${year}-${String(month + 1).padStart(2, '0')}`;
    const history = Array.isArray(employee.attendanceHistory) ? employee.attendanceHistory : [];
    const currentRecord = {
      attendance: employee.attendance,
      punchIn: employee.punchIn,
      punchOut: employee.punchOut,
      breakIn: employee.breakIn,
      breakOut: employee.breakOut,
      extraLeaveDays: employeeExtraLeaveDays(employee),
      legacy: true,
    };
    const holidaysForDate = (date) => holidays.filter((holiday) => holiday.date === date);
    const recordForDate = (date) => {
      const savedRecord = history.find((record) => record.date === date && !record.demo);
      if (savedRecord) return savedRecord;
      if (date === today) return employee.attendance === 'Not recorded' ? null : currentRecord;
      return history.find((record) => record.date === date) || null;
    };
    const weeks = calendarWeeks(attendanceCalendarMonth);
    const selectedRecord = recordForDate(selectedAttendanceDate);
    const selectedHolidays = holidaysForDate(selectedAttendanceDate);
    const selectedLateMinutes = selectedRecord ? lateMinutesForRecord(selectedRecord, employee) : null;
    const selectedDate = new Date(`${selectedAttendanceDate}T00:00:00`);

    return <>
      <View style={styles.detailBlock}>
        <Text style={styles.detailLabel}>MONTHLY ATTENDANCE HISTORY</Text>
        <View style={styles.calendarHeader}>
          <Button title="Previous" variant="outline" small onPress={() => changeAttendanceCalendarMonth(-1)} />
          <Text style={styles.calendarMonth}>{attendanceCalendarMonth.toLocaleString('en-US', { month: 'long', year: 'numeric' })}</Text>
          <Button title="Next" variant="outline" small onPress={() => changeAttendanceCalendarMonth(1)} />
        </View>
        <AnimatedSection transitionKey={`emp-cal-${year}-${month}`}>
          <View style={styles.calendarWeek}>
            {['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'].map((day) => <Text key={day} style={styles.calendarWeekday}>{day}</Text>)}
          </View>
          {weeks.map((week, weekIndex) => <View key={`week-${weekIndex}`} style={styles.calendarWeek}>
            {week.map((day, dayIndex) => {
              if (!day) return <View key={`blank-${weekIndex}-${dayIndex}`} style={[styles.calendarDay, styles.calendarBlank]} />;
              const date = `${monthKey}-${String(day).padStart(2, '0')}`;
              const isSunday = new Date(year, month, day).getDay() === 0;
              const dayHolidays = holidaysForDate(date);
              const dayRecord = recordForDate(date);
              const displayedAttendance = dayRecord?.attendance === 'Late' || dayRecord?.attendance === 'Present'
                ? 'Present'
                : dayRecord?.attendance === 'Absent' ? 'Absent' : null;
              const selected = date === selectedAttendanceDate;
              return <Pressable key={date} onPress={() => setSelectedAttendanceDate(date)} style={[styles.calendarDay, isSunday && styles.calendarHoliday, dayHolidays.length > 0 && styles.calendarPublicEvent, selected && styles.calendarSelected]}>
                <Text style={styles.calendarDayNumber}>{day}</Text>
                {isSunday && <Text style={styles.calendarHolidayText}>Sunday holiday</Text>}
                {dayHolidays.map((holiday) => <Text key={holiday.id} numberOfLines={1} style={styles.calendarEventText}>{holiday.category} · {holiday.name}</Text>)}
                {displayedAttendance && <Text numberOfLines={1} style={styles.calendarStatusText}>{displayedAttendance}</Text>}
                {dayRecord?.leaveType && Number(dayRecord.leaveDays) > 0 && <Text numberOfLines={1} style={styles.calendarLeaveText}>{dayRecord.leaveType} leave</Text>}
                {Number(dayRecord?.extraLeaveDays) > 0 && <Text numberOfLines={1} style={styles.calendarLeaveText}>Extra leave · {dayRecord.extraLeaveDays}d</Text>}
                {!dayRecord && !isSunday && !dayHolidays.length && <Text style={styles.calendarNoRecord}>No record</Text>}
                {!dayRecord && (isSunday || dayHolidays.length > 0) && <Text style={styles.calendarNoRecord}>No attendance</Text>}
              </Pressable>;
            })}
          </View>)}
        </AnimatedSection>
      </View>
      <View style={styles.detailBlock}>
        <Text style={styles.detailLabel}>{selectedDate.toLocaleDateString('en-US', { weekday: 'long', month: 'long', day: 'numeric', year: 'numeric' })}</Text>
        {selectedDate.getDay() === 0 && <Text style={styles.bodyText}>Holiday · Sunday</Text>}
        {selectedHolidays.map((holiday) => <Text key={holiday.id} style={styles.bodyText}>{holiday.category} holiday · {holiday.name}{holiday.description ? ` · ${holiday.description}` : ''}</Text>)}
        {selectedRecord ? <>
          <Text style={styles.detailValue}>Attendance · {selectedRecord.attendance}</Text>
          <Text style={styles.bodyText}>Punch in {selectedRecord.punchIn || '—'} · Punch out {selectedRecord.punchOut || '—'}</Text>
          <Text style={styles.bodyText}>Break {selectedRecord.breakIn || '—'} – {selectedRecord.breakOut || '—'}</Text>
          <Text style={styles.bodyText}>Lunch out {selectedRecord.lunchOut || '—'} · Lunch in {selectedRecord.lunchIn || '—'}</Text>
          <Text style={styles.bodyText}>Shift {selectedRecord.shift || employee.shift} · Net punch adjustment {formatOvertimeMinutes(overtimeMinutesForRecord(selectedRecord, employee))}</Text>
          {selectedLateMinutes > 0 && <Text style={styles.bodyText}>Late punch-in · -{formatDuration(selectedLateMinutes)} · Deduction −{money(selectedLateMinutes * 5)} (₹5/min, included in the net adjustment)</Text>}
          {selectedRecord.leaveType && Number(selectedRecord.leaveDays) > 0 && <Text style={styles.bodyText}>Leave record updated · {selectedRecord.leaveType} · {selectedRecord.leaveDays} day(s)</Text>}
          {Number(selectedRecord.extraLeaveDays) > 0 && <Text style={styles.bodyText}>{selectedRecord.legacy ? 'Current extra leave total' : 'Extra leave total recorded'} · {selectedRecord.extraLeaveDays} day(s)</Text>}
          {selectedRecord.updatedBy && <Text style={styles.bodyText}>{selectedRecord.demo ? 'Demo attendance record' : selectedRecord.source === 'Biometric' ? 'Synced from biometric device' : selectedRecord.updatedByRole === 'super' ? 'Updated by Super Admin' : 'Updated by assigned admin'} · {selectedRecord.updatedBy}</Text>}
          {selectedRecord.legacy && <Text style={styles.caption}>This date uses the app’s current attendance fields. Date-stamped history starts when an admin saves a daily record.</Text>}
        </> : <Text style={styles.bodyText}>No daily attendance record is stored for this date.</Text>}
      </View>
    </>;
  };

  const renderMobileEmployeeCards = () => (
    <View style={styles.mobileEmployeeList}>
      {filteredEmployees.map((employee) => {
        const assignedAdminNames = activeAdmins
          .filter((admin) => admin.employeeIds.includes(employee.id))
          .map((admin) => admin.name)
          .join(', ');
        const status = accountStatus(employee);
        return <View key={employee.id} style={styles.mobileEmployeeCard}>
          <View style={styles.mobileEmployeeCardHeader}>
            <View style={{ flex: 1, minWidth: 0 }}>
              <Text style={styles.mobileEmployeeName}>{employee.name}</Text>
              <Text style={styles.mobileEmployeeIdentity}>{displayEmployeeId(employee)} · {employee.title || 'Employee'}</Text>
              <Text style={styles.mobileEmployeeIdentity}>{employee.department || 'Unassigned department'}</Text>
            </View>
            {isSuper && <Badge tone={status === 'active' ? 'green' : status === 'inactive' ? 'amber' : 'red'}>{accountStatusLabel(status)}</Badge>}
          </View>
          <View style={styles.mobileEmployeeDetailRow}>
            <View style={styles.mobileEmployeeDetail}>
              <Text style={styles.mobileEmployeeLabel}>ATTENDANCE</Text>
              <Badge tone={attendanceTone(employee.attendance)}>{employee.attendance}</Badge>
            </View>
            <View style={styles.mobileEmployeeDetail}>
              <Text style={styles.mobileEmployeeLabel}>SHIFT</Text>
              <Text style={styles.mobileEmployeeValue}>{employee.shift || '—'}</Text>
            </View>
            <View style={styles.mobileEmployeeDetail}>
              <Text style={styles.mobileEmployeeLabel}>PUNCHES</Text>
              <Text style={styles.mobileEmployeeValue}>{employee.punchIn || '—'} – {employee.punchOut || '—'}</Text>
            </View>
            <View style={styles.mobileEmployeeDetail}>
              <Text style={styles.mobileEmployeeLabel}>BREAK / LUNCH</Text>
              <Text style={styles.mobileEmployeeValue}>Break {employee.breakIn || '—'}–{employee.breakOut || '—'} · Lunch {employee.lunchOut || '—'}–{employee.lunchIn || '—'}</Text>
            </View>
            <View style={styles.mobileEmployeeDetail}>
              <Text style={styles.mobileEmployeeLabel}>DURATION / OVERTIME</Text>
              <Text style={styles.mobileEmployeeValue}>{formatDuration(lunchBreakMinutes(employee))} · {overTiming(employee) || '—'}</Text>
            </View>
          </View>
          <Text style={styles.mobileEmployeeFooter}>Leaves: {countedLeaveDays(employee.leaves)} · Admin: {assignedAdminNames || 'Unassigned'}</Text>
          <View style={styles.rowActions}>
            <Button title="Details" variant="soft" small onPress={() => openEmployee(employee)} />
            {isSuper && <>
              {status !== 'archived' && <>
                <Button title="Edit" variant="outline" small onPress={() => showModal('editEmployee', { ...employee })} />
                {status === 'active'
                  ? <Button title="Deactivate" variant="outline" small onPress={() => deactivateEmployeeRecord(employee)} />
                  : <Button title="Reactivate" variant="soft" small onPress={() => reactivateEmployeeRecord(employee)} />}
              </>}
              <Button title="Delete" variant="danger" small onPress={() => deleteEmployeeRecord(employee)} />
            </>}
            {!isSuper && <>
              <Button title="Edit daily record" variant="outline" small onPress={() => showModal('attendance', { ...employee, leaveType: 'None', leaveDays: '0', extraLeaves: String(employeeExtraLeaveDays(employee)) })} />
              {['Present', 'Late'].includes(employee.attendance) && (!employee.lunchOut || employee.lunchOut === '—')
                ? <Button title="Lunch out" variant="outline" small onPress={() => recordLunchPunch(employee.id, 'out')} />
                : ['Present', 'Late'].includes(employee.attendance) && (!employee.lunchIn || employee.lunchIn === '—')
                  ? <Button title="Lunch in" variant="outline" small onPress={() => recordLunchPunch(employee.id, 'in')} />
                  : null}
            </>}
          </View>
        </View>;
      })}
    </View>
  );

  const renderEmployees = () => {
    if (!isSuper && !hasAttendanceAccess) return null;
    return <>
      <SectionTitle title={isSuper ? 'Employee directory' : 'Attendance management'} action={isSuper ? <Button title="Sync biometric" variant="outline" small onPress={() => showModal('biometricSync', { endpoint: biometricEndpoint, token: biometricToken })} /> : null} />
      {isSuper && <View style={styles.choiceRow}>{[
        ['active', 'Active'],
        ['inactive', 'Inactive'],
        ['archived', 'Archived'],
      ].map(([status, label]) => <Pressable key={status} onPress={() => setEmployeeStatusFilter(status)} style={[styles.choice, employeeStatusFilter === status && styles.choiceActive]}>
        <Text style={[styles.choiceText, employeeStatusFilter === status && styles.choiceTextActive]}>{label} ({employees.filter((employee) => accountStatus(employee) === status).length})</Text>
      </Pressable>)}</View>}
      {isSuper && <TextInput value={filter} onChangeText={setFilter} placeholder="Search employees by name, email or department" placeholderTextColor={COLORS.muted} style={styles.searchInput} />}
      <View style={styles.metrics}>
        <Metric index={0} label="ASSIGNED TEAM" value={visibleEmployees.length} detail={isSuper ? 'across all admin groups' : 'assigned employees'} />
        <Metric index={1} label="PRESENT" value={visibleEmployees.filter((employee) => employee.attendance === 'Present').length} detail={attendanceDateLabel} tone="green" />
        <Metric index={2} label="LEAVES · CL EXCLUDED" value={visibleEmployees.reduce((sum, employee) => sum + countedLeaveDays(employee.leaves), 0)} detail={`${visibleEmployees.reduce((sum, employee) => sum + emergencyDays(employee.leaves), 0)} emergency days`} tone="amber" />
      </View>
      {(isSuper || hasAttendanceAccess) && <View style={[styles.panel, showAttendanceEmployeePicker && styles.panelRaised]}>
        <SectionTitle title="Attendance reports" />
        <View style={[styles.reportControls, showAttendanceEmployeePicker && styles.reportControlsRaised]}>
          <View style={[styles.field, styles.reportEmployeeField]}>
            <Text style={styles.fieldLabel}>Employee</Text>
            <Pressable onPress={() => setShowAttendanceEmployeePicker((current) => !current)} style={styles.selectControl} accessibilityRole="button">
              <Text numberOfLines={1} style={styles.selectControlText}>{attendanceReportEmployee ? `${attendanceReportEmployee.name} · ${displayEmployeeId(attendanceReportEmployee)} · ${accountStatusLabel(accountStatus(attendanceReportEmployee))}` : 'Select employee'}</Text>
              <DropdownArrow open={showAttendanceEmployeePicker} />
            </Pressable>
            <AnimatedDropdown open={showAttendanceEmployeePicker}>
              <ScrollView style={styles.selectOptions} nestedScrollEnabled showsVerticalScrollIndicator>
                {attendanceReportEmployees.map((employee) => {
                  const isSelected = attendanceReportEmployee?.id === employee.id;
                  return (
                    <Pressable key={employee.id} onPress={() => {
                      setAttendanceReportEmployeeId(employee.id);
                      setShowAttendanceEmployeePicker(false);
                    }} style={[styles.selectOption, isSelected && styles.selectOptionActive]}>
                      <Text style={[styles.selectOptionText, isSelected && styles.selectOptionTextActive]}>{employee.name} · {displayEmployeeId(employee)}</Text>
                      <Badge tone={accountStatus(employee) === 'active' ? 'green' : accountStatus(employee) === 'inactive' ? 'amber' : 'red'}>{accountStatusLabel(accountStatus(employee))}</Badge>
                    </Pressable>
                  );
                })}
                {!attendanceReportEmployees.length && <Empty text="No assigned employees are available." />}
              </ScrollView>
            </AnimatedDropdown>
          </View>
          <AttendanceReportPeriodPicker value={attendanceReportMonth} onChange={setAttendanceReportMonth} />
          <Button title="Download attendance report PDF" onPress={downloadAttendanceReport} disabled={!attendanceReportEmployee || !/^\d{4}-\d{2}$/.test(attendanceReportMonth)} />
        </View>
      </View>}
      {isSuper && <View style={styles.panel}>
        <SectionTitle title="Employee Excel" subtitle="Import new employee records or export the current directory." />
        <View style={styles.reportControls}>
          <Button title="Import employees" onPress={chooseEmployeeImportFile} />
          <Button title="Export employees" variant="outline" onPress={() => exportEmployeesWorkbook(false)} />
          <Button title="Download import template" variant="outline" onPress={() => exportEmployeesWorkbook(true)} />
        </View>
      </View>}
      <View style={styles.panel}>
        {visibleEmployees.length > 0 && (
          <AnimatedProgressBar
            label="Attendance rate"
            progress={visibleEmployees.filter((employee) => employee.attendance === 'Present').length / visibleEmployees.length}
            tone="green"
          />
        )}
        {mobile ? renderMobileEmployeeCards() : <ScrollView horizontal showsHorizontalScrollIndicator>
          <View style={{ minWidth: 1780 }}>
            <View style={styles.dataTable}>
              <View style={styles.tableHeader}>
                <Text style={[styles.th, { flex: 1.6 }]}>EMPLOYEE</Text>
                <Text style={[styles.th, { flex: 1.1 }]}>STATUS</Text>
                <Text style={styles.th}>PUNCH IN</Text>
                <Text style={styles.th}>PUNCH OUT</Text>
                <Text style={styles.th}>BREAK IN</Text>
                <Text style={styles.th}>BREAK OUT</Text>
                <Text style={[styles.th, { flex: 1.7 }]}>LUNCH BREAK</Text>
                <Text style={styles.th}>TAKEN DURATION</Text>
                <Text style={[styles.th, { flex: 1.2 }]}>SHIFT</Text>
                <Text style={[styles.th, { flex: 1.1 }]}>OVER TIMING</Text>
                <Text style={styles.th}>LEAVES*</Text>
                <Text style={[styles.th, { flex: 1.1 }]}>ADMIN</Text>
                <Text style={[styles.th, { flex: 4.5 }]}>ACTIONS</Text>
              </View>
              {filteredEmployees.map((employee) => {
                const assignedAdminNames = activeAdmins
                  .filter((admin) => admin.employeeIds.includes(employee.id))
                  .map((admin) => admin.name)
                  .join(', ');
                const status = accountStatus(employee);
                return <HoverTableRow key={employee.id}>
                  <View style={{ flex: 1.6 }}><Text style={styles.tdStrong}>{employee.name} · {displayEmployeeId(employee)}</Text><Text style={styles.tdSmall}>{employee.title} · {employee.department}</Text>{isSuper && <Badge tone={status === 'active' ? 'green' : status === 'inactive' ? 'amber' : 'red'}>{accountStatusLabel(status)}</Badge>}</View>
                  <View style={[styles.tableCell, { flex: 1.1 }]}><Badge tone={attendanceTone(employee.attendance)}>{employee.attendance}</Badge></View>
                  <Text style={styles.td}>{employee.punchIn}</Text>
                  <Text style={styles.td}>{employee.punchOut}</Text>
                  <Text style={styles.td}>{employee.breakIn}</Text>
                  <Text style={styles.td}>{employee.breakOut}</Text>
                  <View style={{ flex: 1.7 }}>
                    <Text style={styles.tdSmall}>Out {employee.lunchOut && employee.lunchOut !== '—' ? employee.lunchOut : '—'} · In {employee.lunchIn && employee.lunchIn !== '—' ? employee.lunchIn : '—'}</Text>
                  </View>
                  <Text style={styles.td}>{formatDuration(lunchBreakMinutes(employee))}</Text>
                  <Text style={[styles.td, { flex: 1.2 }]}>{employee.shift}</Text>
                  <Text style={[styles.td, { flex: 1.1 }]}>{overTiming(employee) || '—'}</Text>
                  <Text style={styles.td}>{countedLeaveDays(employee.leaves)}</Text>
                  <Text style={[styles.td, { flex: 1.1 }]}>{assignedAdminNames || 'Unassigned'}</Text>
                  <View style={[styles.tableCell, styles.employeeActionsCell]}>
                    <Button title="Details" variant="soft" small onPress={() => openEmployee(employee)} />
                    {isSuper && <>
                      {status !== 'archived' && <>
                        <Button title="Edit" variant="outline" small onPress={() => showModal('editEmployee', { ...employee })} />
                        {status === 'active'
                          ? <Button title="Deactivate" variant="outline" small onPress={() => deactivateEmployeeRecord(employee)} />
                          : <Button title="Reactivate" variant="soft" small onPress={() => reactivateEmployeeRecord(employee)} />}
                      </>}
                      <Button title="Delete" variant="danger" small onPress={() => deleteEmployeeRecord(employee)} />
                    </>}
                    {!isSuper && <>
                      <Button title="Edit daily record" variant="outline" small onPress={() => showModal('attendance', { ...employee, leaveType: 'None', leaveDays: '0', extraLeaves: String(employeeExtraLeaveDays(employee)) })} />
                      {['Present', 'Late'].includes(employee.attendance) && (!employee.lunchOut || employee.lunchOut === '—')
                        ? <Button title="Lunch out" variant="outline" small onPress={() => recordLunchPunch(employee.id, 'out')} />
                        : ['Present', 'Late'].includes(employee.attendance) && (!employee.lunchIn || employee.lunchIn === '—')
                          ? <Button title="Lunch in" variant="outline" small onPress={() => recordLunchPunch(employee.id, 'in')} />
                          : null}
                    </>}
                  </View>
                </HoverTableRow>;
              })}
            </View>
          </View>
        </ScrollView>}
        {!filteredEmployees.length && <Empty text="No matching employees." />}
      </View>
    </>;
  };

  const renderPayroll = () => {
    if (!isSuper) return null;
    const total = activeEmployees.reduce((sum, employee) => sum + netSalary(employee, payrollMonth), 0);
    const pendingPayrollSubmissions = activeEmployees.flatMap((employee) => (employee.payrollSubmissions || [])
      .filter((submission) => submission.status === 'Pending' && submission.payrollMonth === payrollMonth)
      .map((submission) => ({ employee, submission })));
    return <>
      <SectionTitle title="Payroll & payslips" subtitle={`Salary calculations for ${payrollMonth}.`} action={<Button title="Next payroll month" variant="outline" small onPress={advancePayrollMonth} />} />
      <View style={styles.metrics}>
        <Metric label="TOTAL NET PAYROLL" value={money(total)} detail="employees · after deductions" />
        <Metric label="PAYMENTS PENDING" value={activeEmployees.filter((employee) => !employee.paid).length} detail="update after review" tone="amber" />
      </View>
      {!!pendingPayrollSubmissions.length && <View style={styles.panel}>
        <SectionTitle title={`Payroll changes awaiting review · ${pendingPayrollSubmissions.length}`} subtitle="Verify Admin-submitted salary changes before approving or processing payment." />
        {pendingPayrollSubmissions.map(({ employee, submission }) => {
          const changes = submission.changes || {};
          return <View key={`${employee.id}-${submission.id}`} style={[styles.adminSalaryRow, { alignItems: 'flex-start' }]}>
            <View style={{ flex: 1 }}>
              <Text style={styles.tdStrong}>{employee.name} · {submission.submittedByName || 'Admin'}</Text>
              <Text style={styles.tdSmall}>Submitted {new Date(submission.submittedAt).toLocaleString()} · {submission.payrollMonth}</Text>
              <Text style={styles.bodyText}>Base: {money(employee.base)} → {money(changes.base)} · ESI: {money(employee.esi)} → {money(changes.esi)} · PF: {money(employee.pf)} → {money(changes.pf)}</Text>
              <Text style={styles.bodyText}>Extra leave: {employeeExtraLeaveDays(employee)} → {changes.extraLeaveDays} day(s) · deduction: {money(extraLeaveDeduction(employee))} → {money(changes.extraLeaveDeduction)}</Text>
            </View>
            <View style={styles.rowActions}>
              <Button title="Approve changes" small onPress={() => reviewPayrollSubmission(employee.id, submission.id, 'approve')} />
              <Button title="Reject" variant="danger" small onPress={() => reviewPayrollSubmission(employee.id, submission.id, 'reject')} />
            </View>
          </View>;
        })}
      </View>}
      <View style={styles.panel}>
        {activeEmployees.length > 0 && (
          <AnimatedProgressBar
            label="Employee payroll completion"
            progress={activeEmployees.filter((employee) => employee.paid).length / activeEmployees.length}
            tone="blue"
          />
        )}
        <ScrollView horizontal showsHorizontalScrollIndicator>
          <View style={{ minWidth: 1900 }}>
            <View style={styles.tableHeader}>
              <Text style={[styles.th, { flex: 1.4 }]}>EMPLOYEE</Text><Text style={styles.th}>BASE SALARY</Text><Text style={styles.th}>OT</Text><Text style={styles.th}>ESI</Text><Text style={styles.th}>PF</Text><Text style={styles.th}>EXTRA LEAVE</Text><Text style={[styles.th, { flex: 1.3 }]}>EXTRA LEAVE DEDUCTION</Text><Text style={styles.th}>LOAN</Text><Text style={[styles.th, { flex: 1.1 }]}>LOAN DEDUCTION</Text><Text style={[styles.th, { flex: 1.2 }]}>LOAN BALANCE</Text><Text style={[styles.th, { flex: 0.8 }]}>MONTHS LEFT</Text><Text style={styles.th}>NET SALARY</Text><Text style={styles.th}>PAYMENT</Text><Text style={[styles.th, { flex: 2.4 }]}>ACTIONS</Text>
            </View>
            {activeEmployees.map((employee) => <HoverTableRow key={employee.id}>
              <View style={{ flex: 1.4 }}><Text style={styles.tdStrong}>{employee.name} · {displayEmployeeId(employee)}</Text><Text style={styles.tdSmall}>{activeAdmins.filter((admin) => admin.employeeIds.includes(employee.id)).map((admin) => admin.name).join(', ') || 'Unassigned'}</Text></View>
              <Text style={styles.td}>{money(employee.base)}</Text><Text style={styles.td}>{money(employeeOvertimeBonus(employee))}</Text><Text style={styles.td}>{money(employee.esi)}</Text><Text style={styles.td}>{money(employee.pf)}</Text>
              <Text style={styles.td}>{employeeExtraLeaveDays(employee)} days</Text><Text style={[styles.td, { flex: 1.3 }]}>{money(extraLeaveDeduction(employee))}</Text>
              <Text style={styles.td}>{money(Number(employee.loanPrincipal) || 0)}</Text><Text style={[styles.td, { flex: 1.1 }]}>{money(loanDeduction(employee, payrollMonth))}</Text><Text style={[styles.td, { flex: 1.2 }]}>{money(loanBalance(employee))}</Text><Text style={[styles.td, { flex: 0.8 }]}>{loanMonthsRemaining(employee)}</Text>
              <Text style={styles.tdStrong}>{money(netSalary(employee, payrollMonth))}</Text>
              <View style={styles.tableCell}><View><Badge tone={employee.paid ? 'green' : 'amber'}>{employee.paid ? 'Paid' : 'Pending'}</Badge>{employee.paymentMethod && <Text style={styles.tdSmall}>{employee.paymentMethod}</Text>}</View></View>
              <View style={[styles.tableCell, { flex: 2.4 }]}><Button title="Edit" variant="soft" small onPress={() => openPayrollEditor(employee)} /><Button title="Loan" variant="outline" small onPress={() => openLoanEditor('employee', employee, employee.loanRequests?.find((request) => request.id === employee.loanRequestId && Number(request.approvedAmount) > 0) || null)} /><Button title="Detail" variant="outline" small onPress={() => showModal('employeeBankDetail', { ...employee })} /><Button title="Download PDF" variant="outline" small onPress={() => generatePayslip(employee)} /></View>
            </HoverTableRow>)}
          </View>
        </ScrollView>
      </View>
    </>;
  };

  const renderTeamPayroll = () => {
    if (!isAdmin || !hasPayrollAccess) return null;
    return <>
      <SectionTitle title="Payroll management" action={<Button title="Download assigned payroll report" variant="outline" small onPress={generatePayrollReport} />} />
      <View style={styles.metrics}>
        <Metric index={0} label="TEAM NET PAYROLL" value={money(visibleEmployees.reduce((sum, employee) => sum + netSalary(employee, payrollMonth), 0))} detail="after deductions" />
        <Metric index={1} label="PAYMENTS PENDING" value={visibleEmployees.filter((employee) => !employee.paid).length} detail={payrollMonth} tone="amber" />
        <Metric index={2} label="PAYMENTS COMPLETE" value={visibleEmployees.filter((employee) => employee.paid).length} detail="assigned employees" tone="green" />
      </View>
      <View style={styles.panel}>
        {visibleEmployees.length > 0 && (
          <AnimatedProgressBar
            label="Team payroll completion"
            progress={visibleEmployees.filter((employee) => employee.paid).length / visibleEmployees.length}
            tone="green"
          />
        )}
        <ScrollView horizontal showsHorizontalScrollIndicator>
          <View style={{ minWidth: hasLoanAccess ? 2150 : 1850 }}>
            <View style={styles.tableHeader}><Text style={[styles.th, { flex: 1.5 }]}>EMPLOYEE</Text><Text style={styles.th}>BASE SALARY</Text><Text style={styles.th}>OT</Text><Text style={styles.th}>ESI</Text><Text style={styles.th}>PF</Text><Text style={styles.th}>EXTRA LEAVE</Text><Text style={[styles.th, { flex: 1.2 }]}>EXTRA LEAVE DEDUCTION</Text>{hasLoanAccess && <Text style={styles.th}>LOAN</Text>}<Text style={[styles.th, { flex: 1.1 }]}>LOAN DEDUCTION</Text>{hasLoanAccess && <><Text style={[styles.th, { flex: 1.2 }]}>LOAN BALANCE</Text><Text style={[styles.th, { flex: 0.8 }]}>MONTHS LEFT</Text></>}<Text style={styles.th}>NET SALARY</Text><Text style={styles.th}>PAYMENT</Text><Text style={[styles.th, { flex: 2.6 }]}>ACTIONS</Text></View>
            {visibleEmployees.map((employee) => {
              const hasPendingChange = (employee.payrollSubmissions || []).some((submission) => submission.payrollMonth === payrollMonth && submission.status === 'Pending');
              return <HoverTableRow key={employee.id}>
                <View style={{ flex: 1.5 }}><Text style={styles.tdStrong}>{employee.name} · {displayEmployeeId(employee)}</Text><Text style={styles.tdSmall}>{employee.title} · {employee.department}</Text></View>
                <Text style={styles.td}>{money(employee.base)}</Text><Text style={styles.td}>{money(employeeOvertimeBonus(employee))}</Text><Text style={styles.td}>{money(employee.esi)}</Text><Text style={styles.td}>{money(employee.pf)}</Text>
                <Text style={styles.td}>{employeeExtraLeaveDays(employee)} days</Text><Text style={[styles.td, { flex: 1.2 }]}>{money(extraLeaveDeduction(employee))}</Text>
                {hasLoanAccess && <Text style={styles.td}>{money(Number(employee.loanPrincipal) || 0)}</Text>}<Text style={[styles.td, { flex: 1.1 }]}>{money(loanDeduction(employee, payrollMonth))}</Text>{hasLoanAccess && <><Text style={[styles.td, { flex: 1.2 }]}>{money(loanBalance(employee))}</Text><Text style={[styles.td, { flex: 0.8 }]}>{loanMonthsRemaining(employee)}</Text></>}
                <Text style={styles.tdStrong}>{money(netSalary(employee, payrollMonth))}</Text>
                <View style={styles.tableCell}><View><Badge tone={employee.paid ? 'green' : 'amber'}>{employee.paid ? 'Paid' : 'Pending'}</Badge>{hasPendingChange && <Badge tone="blue">Review pending</Badge>}{employee.paymentMethod && <Text style={styles.tdSmall}>{employee.paymentMethod}</Text>}</View></View>
                <View style={[styles.tableCell, { flex: 2.6, flexDirection: 'row', alignItems: 'center', flexWrap: 'nowrap', gap: 6 }]}>
                  <Button title={hasPendingChange ? 'Awaiting review' : 'Request update'} variant="outline" small disabled={hasPendingChange || employee.paid} onPress={() => openPayrollEditor(employee)} />
                  <Button title="Download PDF" variant="outline" small onPress={() => generatePayslip(employee)} />
                </View>
              </HoverTableRow>;
            })}
          </View>
        </ScrollView>
      </View>
    </>;
  };

  const renderAdminPayroll = () => {
    if (!isSuper) return null;
    const total = activeAdmins.reduce((sum, admin) => sum + adminNetSalary(admin, payrollMonth), 0);
    return <>
      <SectionTitle title="Admin payroll" subtitle={`Admin salary calculations and payment status for ${payrollMonth}.`} />
      <View style={styles.metrics}>
        <Metric index={0} label="TOTAL ADMIN NET PAYROLL" value={money(total)} detail="admins · after deductions" />
        <Metric index={1} label="PAYMENTS PENDING" value={activeAdmins.filter((admin) => !admin.paid).length} detail={payrollMonth} tone="amber" />
      </View>
      <View style={styles.panel}>
        {activeAdmins.length > 0 && (
          <AnimatedProgressBar
            label="Admin payroll completion"
            progress={activeAdmins.filter((admin) => admin.paid).length / activeAdmins.length}
            tone="blue"
          />
        )}
        <ScrollView horizontal showsHorizontalScrollIndicator>
          <View style={{ minWidth: 2200 }}>
            <View style={styles.tableHeader}>
              <Text style={[styles.th, { flex: 1.5 }]}>ADMIN</Text>
              <Text style={styles.th}>BASE SALARY</Text>
              <Text style={styles.th}>OT</Text>
              <Text style={styles.th}>ESI</Text>
              <Text style={styles.th}>PF</Text>
              <Text style={styles.th}>EXTRA LEAVE</Text>
              <Text style={[styles.th, { flex: 1.3 }]}>EXTRA LEAVE DEDUCTION</Text>
              <Text style={styles.th}>LOAN</Text>
              <Text style={[styles.th, { flex: 1.1 }]}>LOAN DEDUCTION</Text>
              <Text style={[styles.th, { flex: 1.2 }]}>LOAN BALANCE</Text>
              <Text style={[styles.th, { flex: 0.8 }]}>MONTHS LEFT</Text>
              <Text style={styles.th}>NET SALARY</Text>
              <Text style={styles.th}>PAYMENT</Text>
              <Text style={[styles.th, { flex: 2.4 }]}>ACTIONS</Text>
            </View>
            {activeAdmins.map((admin) => <View key={`payroll-${admin.id}`} style={styles.tableRow}>
              <View style={{ flex: 1.5 }}><Text style={styles.tdStrong}>{admin.name}</Text><Text style={styles.tdSmall}>{admin.title}</Text></View>
              <Text style={styles.td}>{money(admin.salary)}</Text>
              <Text style={styles.td}>{money(overtimeBonus(admin))}</Text>
              <Text style={styles.td}>{money(admin.esi)}</Text>
              <Text style={styles.td}>{money(admin.pf)}</Text>
              <Text style={styles.td}>{adminExtraLeaveDays(admin)} days</Text>
              <Text style={[styles.td, { flex: 1.3 }]}>{money(adminExtraLeaveDeduction(admin))}</Text>
              <Text style={styles.td}>{money(Number(admin.loanPrincipal) || 0)}</Text>
              <Text style={[styles.td, { flex: 1.1 }]}>{money(loanDeduction(admin, payrollMonth))}</Text>
              <Text style={[styles.td, { flex: 1.2 }]}>{money(loanBalance(admin))}</Text>
              <Text style={[styles.td, { flex: 0.8 }]}>{loanMonthsRemaining(admin)}</Text>
              <Text style={styles.tdStrong}>{money(adminNetSalary(admin, payrollMonth))}</Text>
              <View style={styles.tableCell}><View><Badge tone={admin.paid ? 'green' : 'amber'}>{admin.paid ? 'Paid' : 'Pending'}</Badge>{admin.paymentMethod && <Text style={styles.tdSmall}>{admin.paymentMethod}</Text>}</View></View>
              <View style={[styles.tableCell, { flex: 2.4 }]}>
                <Button title="Edit" variant="soft" small onPress={() => openAdminSalaryEditor(admin)} />
                <Button title="Loan" variant="outline" small onPress={() => openLoanEditor('admin', admin, admin.loanRequests?.find((request) => request.id === admin.loanRequestId && Number(request.approvedAmount) > 0) || null)} />
                <Button title="Detail" variant="outline" small onPress={() => showModal('adminBankDetail', { ...admin })} />
                <Button title="Download PDF" variant="outline" small onPress={() => generateAdminPayslip(admin)} />
              </View>
            </View>)}
          </View>
        </ScrollView>
      </View>
    </>;
  };

  const renderLoans = () => {
    if (!isSuper && !hasLoanAccess) return null;
    const loanPeople = isSuper
      ? [
        ...employees.map((person) => ({ person, personType: 'employee' })),
        ...admins.map((person) => ({ person, personType: 'admin' })),
      ]
      : [
        ...visibleEmployees.map((person) => ({ person, personType: 'employee' })),
        ...(ownAdmin ? [{ person: ownAdmin, personType: 'admin' }] : []),
      ];
    const loanEntries = loanPeople.flatMap(({ person, personType }) => (person.loanRequests || []).map((request) => ({ person, personType, request })))
      .sort((first, second) => String(second.request.loanDate || second.request.requestedAt || '').localeCompare(String(first.request.loanDate || first.request.requestedAt || '')));
    const issuedLoans = loanEntries.filter(({ request }) => Number(request.approvedAmount) > 0);
    const currentBalance = ({ person, request }) => person.loanRequestId === request.id
      ? loanBalance(person)
      : Math.max(0, Number(request.outstandingBalance) || 0);
    const activeLoans = issuedLoans.filter((entry) => currentBalance(entry) > 0);
    const outstandingTotal = activeLoans.reduce((sum, entry) => sum + currentBalance(entry), 0);
    const issuedTotal = issuedLoans.reduce((sum, { request }) => sum + (Number(request.approvedAmount) || 0), 0);
    const statusTone = { Pending: 'amber', Approved: 'blue', Active: 'green', Completed: 'green', Rejected: 'red' };

    return <>
      <SectionTitle
        title="Loan management"
        subtitle={isSuper ? undefined : 'View loan balances and repayment history for your assigned team. Only the Super Admin can record or edit loans.'}
        action={isSuper ? <Button title="Record loan" small onPress={() => openLoanEditor('employee')} /> : null}
      />
      <View style={styles.metrics}>
        <Metric index={0} label="TOTAL LOANS ISSUED" value={money(issuedTotal)} detail={`${issuedLoans.length} recorded loan(s)`} />
        <Metric index={1} label="ACTIVE LOANS" value={activeLoans.length} detail="payroll repayment in progress" tone="blue" />
        <Metric index={2} label="TOTAL OUTSTANDING" value={money(outstandingTotal)} detail="current balance" tone="amber" />
        <Metric index={3} label="COMPLETED LOANS" value={issuedLoans.filter((entry) => currentBalance(entry) === 0).length} detail="history retained" tone="green" />
      </View>
      {loanEntries.map(({ person, personType, request }) => {
        const isCurrentLoan = person.loanRequestId === request.id && Number(request.approvedAmount) > 0;
        const outstandingBalance = currentBalance({ person, request });
        const status = Number(request.approvedAmount) > 0
          ? outstandingBalance > 0 ? 'Active' : 'Completed'
          : request.status || 'Pending';
        const repaymentHistory = Array.isArray(request.repaymentHistory) ? request.repaymentHistory : [];
        const history = Array.isArray(request.history) ? request.history : [];
        return <View style={styles.panel} key={`${personType}-${person.id}-${request.id}`}>
          <View style={[styles.adminCardHead, { marginBottom: 10 }]}>
            <View style={{ flex: 1 }}>
              <Text style={styles.cardTitle}>{person.name} · {personType === 'employee' ? displayEmployeeId(person) : displayAdminId(person)} · {personType === 'employee' ? 'Employee' : 'Admin'}</Text>
              <Text style={styles.cardSub}>{person.email}</Text>
            </View>
            <Badge tone={statusTone[status] || 'blue'}>{status}</Badge>
          </View>
          {Number(request.approvedAmount) > 0 ? <>
            <Text style={styles.bodyText}>Loan amount: {money(request.approvedAmount)} · Issue date: {request.loanDate || '—'}</Text>
            <Text style={styles.bodyText}>Reason / remarks: {request.reason || '—'}</Text>
            <Text style={styles.bodyText}>Repayment term: {request.repaymentMonths || request.requestedRepaymentMonths || '—'} months · Monthly repayment: {money(request.monthlyRepayment || 0)}</Text>
            <Text style={styles.bodyText}>Outstanding balance: {money(outstandingBalance)} · Status: {status}</Text>
            <Text style={styles.bodyText}>Repayment starts: {request.repaymentStartMonth || '—'} · Final installment: {money(request.repaymentSchedule?.finalInstallment || request.monthlyRepayment || 0)}</Text>
            <AnimatedProgressBar
              label="Repayment progress"
              progress={Math.max(0, Number(request.approvedAmount) - outstandingBalance) / Number(request.approvedAmount)}
              tone={outstandingBalance === 0 ? 'green' : 'blue'}
            />
          </> : <>
            <Text style={styles.bodyText}>Legacy online request only · Requested amount: {money(request.requestedAmount || 0)} · Request date: {request.requestedAt || '—'}</Text>
            <Text style={styles.bodyText}>Reason: {request.reason || '—'} · Requested term: {request.requestedRepaymentMonths || '—'} months</Text>
            <Text style={styles.caption}>No loan was issued for this request. New loans must be recorded directly by the Super Admin.</Text>
          </>}
          {!!repaymentHistory.length && <View style={styles.detailBlock}>
            <Text style={styles.detailLabel}>REPAYMENTS</Text>
            {repaymentHistory.map((repayment, index) => <Text style={styles.bodyText} key={`${repayment.month}-${index}`}>{repayment.month}: {money(repayment.amount)} · balance {money(repayment.outstandingBalance)} · {repayment.date}</Text>)}
          </View>}
          {!!history.length && <View style={styles.detailBlock}>
            <Text style={styles.detailLabel}>LOAN HISTORY</Text>
            {history.map((event, index) => <Text style={styles.bodyText} key={`${event.date}-${index}`}>{event.date}: {event.event}</Text>)}
          </View>}
          {isSuper && <View style={styles.rowActions}>
            {isCurrentLoan && <Button title="Edit loan" variant="soft" small onPress={() => openLoanEditor(personType, person, request)} />}
            <Button title="Delete loan" variant="danger" small onPress={() => deleteLoanRecord(personType, person, request)} />
          </View>}
        </View>;
      })}
      {!loanEntries.length && <View style={styles.panel}><Empty text="No loans have been recorded yet." /></View>}
    </>;
  };

  const renderHolidayCalendar = () => {
    const year = holidayCalendarMonth.getFullYear();
    const month = holidayCalendarMonth.getMonth();
    const monthKey = `${year}-${String(month + 1).padStart(2, '0')}`;
    const weeks = calendarWeeks(holidayCalendarMonth);
    const yearHolidays = holidays.filter((holiday) => holiday.date.startsWith(`${year}-`));
    const selectedHolidays = holidays.filter((holiday) => holiday.date === selectedHolidayDate);

    return <>
      <SectionTitle
        title={isSuper ? 'Holiday management' : 'Holiday calendar'}
        subtitle={isSuper ? undefined : 'View holidays assigned by the Super Admin for your team and attendance calendar.'}
        action={isSuper ? (
          <Button
            title={showHolidayForm ? 'Close' : '+ Add holiday'}
            variant={showHolidayForm ? 'outline' : 'primary'}
            small
            onPress={() => {
              if (showHolidayForm) {
                cancelHolidayEdit();
              } else {
                setEditingHolidayId(null);
                setHolidayDraft({ name: '', category: 'Public', date: liveDate, description: '' });
                setShowHolidayForm(true);
              }
            }}
          />
        ) : null}
      />
      {isSuper && showHolidayForm && <View style={styles.panel}>
        <SectionTitle
          title={editingHolidayId ? 'Edit holiday' : 'Add holiday'}
        />
        <Field
          label="Holiday name *"
          value={holidayDraft.name}
          onChangeText={(value) => setHolidayDraft({ ...holidayDraft, name: sanitizeLettersAndSpacesInput(value) })}
          placeholder="Holiday name"
          error={holidayDraft.name !== undefined && holidayDraft.name !== '' && !isValidPersonName(holidayDraft.name, 2) ? 'Holiday name must be at least 2 characters, use letters and spaces only, and have no more than 3 identical consecutive letters.' : ''}
        />
        <Text style={styles.fieldLabel}>Holiday category *</Text>
        <View style={styles.choiceRow}>{HOLIDAY_CATEGORIES.map((category) => <Pressable key={category} onPress={() => setHolidayDraft({ ...holidayDraft, category })} style={[styles.choice, holidayDraft.category === category && styles.choiceActive]}><Text style={[styles.choiceText, holidayDraft.category === category && styles.choiceTextActive]}>{category}</Text></Pressable>)}</View>
        <DatePickerField
          label="Holiday date *"
          value={holidayDraft.date}
          onChangeText={(value) => setHolidayDraft({ ...holidayDraft, date: String(value || '').replace(/[^0-9-]/g, '').slice(0, 10) })}
          minDate={liveDate}
          defaultDate={liveDate}
          maxYearOffset={5}
          calendarLabel="holiday date"
          error={(() => {
            const d = String(holidayDraft.date || '').trim();
            if (!isValidLocalDateKey(d)) return 'Enter a valid holiday date in YYYY-MM-DD format.';
            if (d < liveDate) return 'Holidays can only be scheduled for today or a future date.';
            const [y, m, day] = d.split('-').map(Number);
            if (new Date(y, m - 1, day).getDay() === 0) return 'Sunday is already a weekly holiday and cannot be added as a holiday.';
            return '';
          })()}
        />
        <Field label="Description (optional)" value={holidayDraft.description} onChangeText={(value) => setHolidayDraft({ ...holidayDraft, description: value })} placeholder="Additional holiday details" multiline />
        <View style={styles.rowActions}>
          <Button title={editingHolidayId ? 'Save holiday changes' : 'Add Holiday'} small onPress={saveHoliday} />
          <Button title="Cancel" variant="outline" small onPress={cancelHolidayEdit} />
        </View>
      </View>}
      {!isSuper && <View style={styles.notice}>
        <Text style={styles.noticeTitle}>View-only holiday calendar</Text>
      </View>}
      <View style={styles.metrics}>
        {HOLIDAY_CATEGORIES.map((category, index) => <Metric key={category} label={`${category.toUpperCase()} HOLIDAYS`} value={yearHolidays.filter((holiday) => holiday.category === category).length} detail={`calendar year ${year}`} tone={['blue', 'green', 'amber', 'blue'][index]} />)}
      </View>
      <View style={styles.panel}>
        <SectionTitle title="Monthly calendar" subtitle="Select a date to view its assigned holidays." />
        <View style={styles.calendarHeader}>
          <Button title="Previous" variant="outline" small onPress={() => changeHolidayCalendarMonth(-1)} />
          <Text style={styles.calendarMonth}>{holidayCalendarMonth.toLocaleString('en-US', { month: 'long', year: 'numeric' })}</Text>
          <Button title="Next" variant="outline" small onPress={() => changeHolidayCalendarMonth(1)} />
        </View>
        <Field label="Calendar year" value={holidayYearInput} onChangeText={setHolidayYearInput} keyboardType="numeric" placeholder="YYYY" />
        <Button title="View year" variant="outline" small onPress={goToHolidayYear} />
        <AnimatedSection transitionKey={`hol-cal-${year}-${month}`}>
          <View style={styles.calendarWeek}>
            {['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'].map((day) => <Text key={day} style={styles.calendarWeekday}>{day}</Text>)}
          </View>
          {weeks.map((week, weekIndex) => <View key={`holiday-week-${weekIndex}`} style={styles.calendarWeek}>
            {week.map((day, dayIndex) => {
              if (!day) return <View key={`holiday-blank-${weekIndex}-${dayIndex}`} style={[styles.calendarDay, styles.calendarBlank]} />;
              const date = `${monthKey}-${String(day).padStart(2, '0')}`;
              const dayHolidays = holidays.filter((holiday) => holiday.date === date);
              return <Pressable key={date} onPress={() => setSelectedHolidayDate(date)} style={[styles.calendarDay, dayHolidays.length > 0 && styles.calendarPublicEvent, date === selectedHolidayDate && styles.calendarSelected]}>
                <Text style={styles.calendarDayNumber}>{day}</Text>
                {dayHolidays.map((holiday) => <Text key={holiday.id} numberOfLines={1} style={styles.calendarEventText}>{holiday.name}</Text>)}
              </Pressable>;
            })}
          </View>)}
        </AnimatedSection>
        <View style={styles.detailBlock}>
          <Text style={styles.detailLabel}>{new Date(`${selectedHolidayDate}T00:00:00`).toLocaleDateString('en-US', { weekday: 'long', month: 'long', day: 'numeric', year: 'numeric' })}</Text>
          {selectedHolidays.length
            ? selectedHolidays.map((holiday) => <Text key={holiday.id} style={styles.bodyText}>{holiday.category} holiday · {holiday.name}{holiday.description ? ` · ${holiday.description}` : ''}</Text>)
            : <Text style={styles.bodyText}>No assigned holidays for this date.</Text>}
        </View>
      </View>
      {!isSuper && hasAttendanceAccess && ownAdmin && <View style={styles.panel}>
        <SectionTitle title="My attendance calendar" />
        {renderAdminAttendanceHistory(ownAdmin)}
      </View>}
      <View style={styles.panel}>
        <SectionTitle title={`Assigned holidays · ${year}`} />
        {yearHolidays.map((holiday) => {
          const isPastHoliday = holiday.date < liveDate;
          return <View key={holiday.id} style={styles.holidayRow}>
            <View style={{ flex: 1 }}>
              <Text style={[styles.detailValue, isDark && styles.holidayTextDark]}>{holiday.date} · {holiday.name}</Text>
              <Text style={styles.bodyText}>{holiday.category}{holiday.description ? ` · ${holiday.description}` : ''}</Text>
            </View>
            {isSuper && (isPastHoliday ? (
              <Badge tone="amber">Past</Badge>
            ) : (
              <View style={styles.rowActions}>
                <Button title="Edit" variant="soft" small onPress={() => editHoliday(holiday)} />
                <Button title="Delete" variant="danger" small onPress={() => removeHoliday(holiday)} />
              </View>
            ))}
          </View>;
        })}
        {!yearHolidays.length && <Empty text={`No holidays are assigned for ${year}.`} />}
      </View>
    </>;
  };

  const content = tab === 'Admins' && isSuper ? renderAdmins()
    : tab === 'Admin payroll' && isSuper ? renderAdminPayroll()
      : tab === 'Employees' && isSuper ? renderEmployees()
        : tab === 'Attendance Management' && hasAttendanceAccess ? renderEmployees()
          : tab === 'Payroll Management' && hasPayrollAccess ? renderTeamPayroll()
            : tab === 'Payroll' && isSuper ? renderPayroll()
              : (tab === 'Loans' && isSuper) || (tab === 'Loan Management' && (isSuper || hasLoanAccess)) ? renderLoans()
                : tab === 'Holiday Management' && isSuper ? renderHolidayCalendar()
                  : tab === 'Holiday calendar' && !isSuper ? renderHolidayCalendar()
                    : tab === 'Dashboard' && !isSuper ? renderOverview()
                      : isSuper ? renderAdmins() : renderOverview();
  const renderAdminPermissionFields = () => {
    const selectedPermissions = adminPermissions({ modulePermissions: draft.modulePermissions });
    const togglePermission = (permission) => setDraft((current) => {
      const currentPermissions = adminPermissions({ modulePermissions: current.modulePermissions });
      return {
        ...current,
        modulePermissions: currentPermissions.includes(permission)
          ? currentPermissions.filter((item) => item !== permission)
          : [...currentPermissions, permission],
      };
    });
    return <View style={styles.detailBlock}>
      <Text style={[styles.detailLabel, { marginBottom: 8 }]}>ADMIN MODULE ACCESS</Text>
      {ADMIN_MODULE_PERMISSIONS.map((module) => {
        const checked = selectedPermissions.includes(module.key);
        return <Pressable key={module.key} onPress={() => togglePermission(module.key)} style={styles.checkRow} accessibilityRole="checkbox" accessibilityState={{ checked }}>
          <Text style={[styles.checkBox, checked && styles.checkBoxOn]}>{checked ? '✓' : ''}</Text>
          <Text style={styles.checkLabel}>{module.label}</Text>
        </Pressable>;
      })}
    </View>;
  };

  const renderPersonalInfoFields = (emailLabel, extraFields = null, emailEditable = true) => {
    const nameVal = String(draft.name || '');
    const dobVal = String(draft.dob || '').trim();
    const phoneVal = String(draft.phone || '').trim();
    const emailVal = String(draft.email || '');
    const areaVal = String(draft.addressArea || '');
    const cityVal = String(draft.addressCity || '');
    const stateVal = String(draft.addressState ?? 'Karnataka');
    const countryVal = String(draft.addressCountry ?? 'India');
    const pinVal = String(draft.pinCode || '').trim();
    const emergencyVal = String(draft.emergencyContact || '').trim();
    const aadhaarVal = normalizeAadhaar(draft.aadhaarNumber || '');
    const panVal = String(draft.panNumber || '').trim().toUpperCase();
    const { minDobDate, maxDobDate } = dobBounds(liveDate);

    const nameError = draft.name !== undefined && !isValidPersonName(nameVal, 3)
      ? 'Name must be at least 3 characters (letters and spaces only; max 3 consecutive identical letters).' : '';
    const dobError = draft.dob !== undefined && (!isValidLocalDateKey(dobVal) || dobVal > maxDobDate || dobVal < minDobDate)
      ? 'Enter a valid date of birth (age must be between 18 and 75 years).' : '';
    const phoneError = draft.phone !== undefined && !isValidIndianPhone(phoneVal)
      ? 'Enter a valid 10-digit Indian mobile number starting with 6, 7, 8, or 9.' : '';
    const emailError = draft.email !== undefined && (/\s/.test(emailVal) || !isGmailAddress(emailVal.trim()))
      ? 'Enter a valid @gmail.com email address with no spaces.' : '';
    const areaError = draft.addressArea !== undefined && !isValidAddressArea(areaVal)
      ? 'Minimum 5 characters, at least 3 letters, and only letters, numbers, spaces, #, and -.' : '';
    const cityError = draft.addressCity !== undefined && !isValidAddressPlace(cityVal)
      ? 'Enter a valid city (letters and spaces only, min 2 chars).' : '';
    const stateError = draft.addressState !== undefined && !isValidAddressPlace(stateVal)
      ? 'Enter a valid state (letters and spaces only, min 2 chars).' : '';
    const countryError = draft.addressCountry !== undefined && !isValidAddressPlace(countryVal)
      ? 'Enter a valid country (letters and spaces only, min 2 chars).' : '';
    const pinError = draft.pinCode !== undefined && !isValidPinCode(pinVal)
      ? 'PIN code must be 6 digits and cannot start with 0.' : '';
    const emergencyError = draft.emergencyContact !== undefined
      ? (!isValidIndianPhone(emergencyVal)
        ? 'Enter a valid 10-digit Indian mobile number starting with 6, 7, 8, or 9.'
        : (emergencyVal === phoneVal && phoneVal ? 'Emergency contact cannot be the same as contact number.' : ''))
      : '';
    const aadhaarError = draft.aadhaarNumber !== undefined && !isValidAadhaar(aadhaarVal)
      ? 'Aadhaar must be 12 digits, cannot start with 0 or 1, and cannot be all identical digits.' : '';
    const panError = draft.panNumber !== undefined && !isValidPan(panVal)
      ? 'Enter a valid PAN number (e.g. ABCDE1234F).' : '';

    return (
      <>
        <Text style={[styles.cardTitle, { marginBottom: 10 }]}>Personal Information</Text>
        <Field label="Name *" value={draft.name || ''} onChangeText={(value) => setDraft({ ...draft, name: sanitizeLettersAndSpacesInput(value) })} placeholder="Full name" error={nameError} />
        <DobPickerField label="Date of birth *" value={draft.dob || ''} onChangeText={(value) => setDraft({ ...draft, dob: value })} maxDate={maxDobDate} error={dobError} />
        <Text style={styles.fieldLabel}>Gender *</Text>
        <View style={styles.choiceRow}>{['Male', 'Female', 'Other'].map((option) => <Pressable key={option} onPress={() => setDraft({ ...draft, gender: option })} style={[styles.choice, draft.gender === option && styles.choiceActive]}><Text style={[styles.choiceText, draft.gender === option && styles.choiceTextActive]}>{option}</Text></Pressable>)}</View>
        <Field label="Contact number *" leadingText="+91" value={draft.phone || ''} onChangeText={(value) => setDraft({ ...draft, phone: sanitizeIndianPhoneInput(value) })} keyboardType="phone-pad" placeholder="10-digit mobile number" error={phoneError} />
        <Field
          label={`${emailLabel} *`}
          value={draft.email || ''}
          onChangeText={(value) => setDraft({ ...draft, email: sanitizeEmailInput(value, true) })}
          keyboardType="email-address"
          placeholder="name@gmail.com"
          editable={emailEditable}
          error={emailError}
        />
        {!emailEditable && <Text style={styles.caption}>Only the Super Admin can change an employee email address.</Text>}
        {extraFields}
        <Field label="Area / Street *" value={draft.addressArea || ''} onChangeText={(value) => setDraft({ ...draft, addressArea: value.replace(/[^A-Za-z0-9\s#-]/g, '') })} placeholder="House/Flat #, Street, Area" error={areaError} />
        <Field label="City *" value={draft.addressCity || ''} onChangeText={(value) => setDraft({ ...draft, addressCity: sanitizeLettersAndSpacesInput(value) })} placeholder="City" error={cityError} />
        <Field label="State *" value={draft.addressState ?? 'Karnataka'} onChangeText={(value) => setDraft({ ...draft, addressState: sanitizeLettersAndSpacesInput(value) })} placeholder="Karnataka" error={stateError} />
        <Field label="Country *" value={draft.addressCountry ?? 'India'} onChangeText={(value) => setDraft({ ...draft, addressCountry: sanitizeLettersAndSpacesInput(value) })} placeholder="India" error={countryError} />
        <Field label="PIN code *" value={draft.pinCode || ''} onChangeText={(value) => setDraft({ ...draft, pinCode: sanitizePinCodeInput(value) })} keyboardType="numeric" placeholder="6-digit PIN code" error={pinError} />
        <Field label="Emergency contact *" leadingText="+91" value={draft.emergencyContact || ''} onChangeText={(value) => setDraft({ ...draft, emergencyContact: sanitizeIndianPhoneInput(value) })} keyboardType="phone-pad" placeholder="10-digit mobile number" error={emergencyError} />
        <Field label="Aadhaar number *" value={draft.aadhaarNumber || ''} onChangeText={(value) => setDraft({ ...draft, aadhaarNumber: sanitizeAadhaarInput(value) })} keyboardType="numeric" placeholder="12-digit Aadhaar number" error={aadhaarError} />
        <Field label="PAN number *" value={draft.panNumber || ''} onChangeText={(value) => setDraft({ ...draft, panNumber: sanitizePatternInput(value, 'LLLLLDDDDL') })} placeholder="e.g. ABCDE1234F" error={panError} />
      </>
    );
  };

  const renderBankInfoFields = () => {
    const holderVal = String(draft.bankAccountHolder || '');
    const bankVal = String(draft.bankName || '');
    const accountVal = String(draft.bankAccountNumber || '').trim();
    const ifscVal = String(draft.bankIfscCode || '').trim().toUpperCase();
    const branchVal = String(draft.bankBranchName || '');

    const holderError = draft.bankAccountHolder !== undefined && !isValidPersonName(holderVal, 2)
      ? 'Account holder name must be at least 2 characters (letters and spaces only; max 3 consecutive identical letters).' : '';
    const bankError = draft.bankName !== undefined && !isValidBankName(bankVal)
      ? 'Bank name must be at least 2 characters (letters and spaces only; max 3 consecutive identical letters).' : '';
    const accountError = draft.bankAccountNumber !== undefined && !isValidBankAccountNumber(accountVal)
      ? 'Account number must be 9 to 18 digits and cannot be all identical digits.' : '';
    const ifscError = draft.bankIfscCode !== undefined && !isValidIfscCode(ifscVal)
      ? 'IFSC code must be 4 uppercase letters followed by 7 digits (e.g. SBIN0001234).' : '';
    const branchError = draft.bankBranchName !== undefined && !isValidBranchName(branchVal)
      ? 'Branch name must be at least 2 characters (letters and spaces only).' : '';

    return (
      <>
        <Text style={[styles.cardTitle, { marginTop: 8, marginBottom: 10 }]}>Bank Information</Text>
        <Field label="Account holder name *" value={draft.bankAccountHolder || ''} onChangeText={(value) => setDraft({ ...draft, bankAccountHolder: sanitizeLettersAndSpacesInput(value) })} error={holderError} />
        <Field label="Bank name *" value={draft.bankName || ''} onChangeText={(value) => setDraft({ ...draft, bankName: sanitizeLettersAndSpacesInput(value) })} error={bankError} />
        <Field label="Account number *" value={draft.bankAccountNumber || ''} onChangeText={(value) => setDraft({ ...draft, bankAccountNumber: sanitizeBankAccountNumberInput(value) })} keyboardType="numeric" placeholder="9 to 18 digits" error={accountError} />
        <Field label="IFSC code *" value={draft.bankIfscCode || ''} onChangeText={(value) => setDraft({ ...draft, bankIfscCode: sanitizePatternInput(value, 'LLLLDDDDDDD') })} placeholder="e.g. SBIN0001234" error={ifscError} />
        <Field label="Branch name *" value={draft.bankBranchName || ''} onChangeText={(value) => setDraft({ ...draft, bankBranchName: sanitizeLettersAndSpacesInput(value) })} error={branchError} />
        <Text style={styles.fieldLabel}>Account type *</Text>
        <View style={styles.choiceRow}>{['Savings', 'Current'].map((option) => <Pressable key={option} onPress={() => setDraft({ ...draft, bankAccountType: option })} style={[styles.choice, draft.bankAccountType === option && styles.choiceActive]}><Text style={[styles.choiceText, draft.bankAccountType === option && styles.choiceTextActive]}>{option}</Text></Pressable>)}</View>
      </>
    );
  };

  const selectedAdminHistory = admins.find((admin) => admin.id === selectedAdminHistoryId);
  const loanEditPerson = draft.personType === 'employee'
    ? employees.find((employee) => employee.id === draft.personId)
    : admins.find((admin) => admin.id === draft.personId);

  return (
    <ThemeContext.Provider value={{ colors: COLORS, styles, isDark }}>
      <MotionContext.Provider value={reduceMotion}>
        <View style={styles.app}>
          <StatusBar barStyle={isDark ? 'light-content' : 'dark-content'} />
          {wide && <View style={styles.sidebar}>
            <View style={styles.brandRow}><View style={styles.dashboardBrandMark}><Text style={styles.dashboardBrandMarkText}>G</Text></View><Text style={styles.dashboardBrandName}>GUPTHA OFFSET PRINTERS</Text></View>
            <Text style={styles.navLabel}>WORKSPACE</Text>
            {tabs.map((item) => <Pressable
              key={item}
              onPress={() => { setTab(item); setFilter(''); }}
              onHoverIn={() => setHoveredTab(item)}
              onHoverOut={() => setHoveredTab(null)}
              style={[
                styles.navItem,
                Platform.OS === 'web' && !reduceMotion && styles.motionTransition,
                hoveredTab === item && Platform.OS === 'web' && !reduceMotion && styles.navItemHover,
                tab === item && styles.navItemActive,
              ]}
            >
              <View style={[styles.navActiveIndicator, tab === item && styles.navActiveIndicatorOn, Platform.OS === 'web' && !reduceMotion && styles.motionTransition]} />
              <Text style={[styles.navIcon, tab === item && styles.navIconActive, Platform.OS === 'web' && !reduceMotion && styles.motionTransition]}>{({ Dashboard: '◫', Overview: '◫', Admins: '♙', 'Admin payroll': '₹', Employees: '♧', 'My team': '♧', 'Attendance Management': '♧', 'Team payroll': '₹', 'Payroll Management': '₹', Payroll: '₹', Loans: '↗', 'Loan Management': '↗', 'Holiday Management': '▦', 'Holiday calendar': '▦' })[item]}</Text>
              <Text style={[styles.navText, tab === item && styles.navTextActive, Platform.OS === 'web' && !reduceMotion && styles.motionTransition]}>{item}</Text>
            </Pressable>)}
            <View style={styles.sidebarFoot}><View style={styles.signedAvatar}><Text style={styles.signedAvatarText}>{user.name.split(' ').map((part) => part[0]).join('')}</Text></View><View style={{ flex: 1 }}><Text style={[styles.signedName, styles.sidebarSignedName]}>{user.name}</Text><Text style={styles.signedRole}>{isSuper ? 'Super Admin' : 'Admin'}</Text></View><Pressable onPress={() => setUser(null)}><Text style={styles.signOut}>↗</Text></Pressable></View>
          </View>}
          {tablet && <View style={[styles.sidebar, styles.tabletSidebar]}>
            <View style={styles.dashboardBrandMark}><Text style={styles.dashboardBrandMarkText}>G</Text></View>
            <View style={styles.tabletNavList}>
              {tabs.map((item) => <Pressable
                key={item}
                onPress={() => { setTab(item); setFilter(''); }}
                onHoverIn={() => setHoveredTab(item)}
                onHoverOut={() => setHoveredTab(null)}
                style={[
                  styles.navItem,
                  styles.tabletNavItem,
                  Platform.OS === 'web' && !reduceMotion && styles.motionTransition,
                  hoveredTab === item && Platform.OS === 'web' && !reduceMotion && styles.navItemHover,
                  tab === item && styles.navItemActive,
                ]}
                accessibilityRole="button"
                accessibilityLabel={item}
                accessibilityState={{ selected: tab === item }}
              >
                <View style={[styles.navActiveIndicator, styles.tabletNavIndicator, tab === item && styles.navActiveIndicatorOn]} />
                <Text style={[styles.navIcon, styles.tabletNavIcon, tab === item && styles.navIconActive]}>{tabIcon(item)}</Text>
              </Pressable>)}
            </View>
            <View style={[styles.sidebarFoot, styles.tabletSidebarFoot]}>
              <View style={styles.signedAvatar}><Text style={styles.signedAvatarText}>{user.name.split(' ').map((part) => part[0]).join('')}</Text></View>
              <Pressable onPress={() => setUser(null)} accessibilityRole="button" accessibilityLabel="Sign out"><Text style={styles.signOut}>↗</Text></Pressable>
            </View>
          </View>}
          <View style={styles.main}>
            <View style={[styles.topbar, !wide && styles.topbarCompact, mobile && styles.mobileHeader]}>
              {mobile ? <>
                <Pressable onPress={() => setMobileDrawerOpen(true)} style={styles.mobileMenuButton} accessibilityRole="button" accessibilityLabel="Open navigation menu">
                  <Text style={styles.mobileMenuIcon}>☰</Text>
                </Pressable>
                <View style={styles.brandRow}>
                  <View style={styles.dashboardBrandMark}><Text style={styles.dashboardBrandMarkText}>G</Text></View>
                  <Text style={styles.mobileBrandName}>{veryNarrow ? 'HRMS' : 'GUPTHA HRMS'}</Text>
                </View>
                <View style={{ flex: 1 }} />
                {!veryNarrow && <Text style={[styles.topbarDate, styles.topbarDateNarrow]}>{liveDateLabel}</Text>}
                <Pressable
                  onPress={toggleLoginTheme}
                  style={({ pressed }) => [
                    styles.loginNavMoonWrap,
                    !isDark && styles.loginNavMoonWrapLight,
                    pressed && styles.buttonPressed,
                  ]}
                  accessibilityRole="button"
                  accessibilityLabel={isDark ? 'Switch to light mode' : 'Switch to dark mode'}
                >
                  <Text style={[styles.loginNavMoon, !isDark && styles.loginNavMoonLight]}>{isDark ? '☾' : '☀'}</Text>
                </Pressable>
              </> : <>
                <View style={{ flex: 1 }} />
                <Text style={[styles.topbarDate, !wide && styles.topbarCompactDate]}>{liveDateLabel}</Text>
                <Pressable
                  onPress={toggleLoginTheme}
                  style={({ pressed }) => [
                    styles.loginNavMoonWrap,
                    !isDark && styles.loginNavMoonWrapLight,
                    pressed && styles.buttonPressed,
                  ]}
                  accessibilityRole="button"
                  accessibilityLabel={isDark ? 'Switch to light mode' : 'Switch to dark mode'}
                >
                  <Text style={[styles.loginNavMoon, !isDark && styles.loginNavMoonLight]}>{isDark ? '☾' : '☀'}</Text>
                </Pressable>
                <View style={styles.topbarDivider} />
                <View style={[styles.userChip, !wide && styles.userChipCompact]}><View style={styles.signedAvatar}><Text style={styles.signedAvatarText}>{user.name.split(' ').map((part) => part[0]).join('')}</Text></View><View style={!wide && styles.topbarUserDetailsCompact}><Text numberOfLines={1} style={[styles.signedName, !wide && styles.signedNameCompact]}>{user.name}</Text><Text style={styles.signedRole}>{isSuper ? 'Super Admin' : 'Admin'}</Text></View></View>
                <Pressable style={[styles.logoutButton, !wide && styles.logoutButtonCompact]} onPress={() => setUser(null)}><Text style={styles.logoutText}>Sign out</Text></Pressable>
              </>}
            </View>
            <ScrollView ref={contentScrollRef} style={styles.contentScroll} contentContainerStyle={[styles.content, !wide && styles.contentCompact]}>
              <View style={styles.pageHeading}><Text style={styles.pageKicker}>{isSuper ? 'SUPER ADMIN CONSOLE' : 'ADMIN WORKSPACE'}</Text><Text style={styles.pageTitle}>{tab}</Text></View>
              <AnimatedSection transitionKey={tab}>
                {content}
              </AnimatedSection>
            </ScrollView>
            {mobile && <View style={styles.bottomNav}>
              {tabs.slice(0, 3).map((item) => <Pressable
                key={item}
                onPress={() => { setTab(item); setFilter(''); }}
                style={[styles.bottomNavItem, tab === item && styles.bottomNavItemActive]}
                accessibilityRole="button"
                accessibilityLabel={item}
                accessibilityState={{ selected: tab === item }}
              >
                <Text style={[styles.bottomNavIcon, tab === item && styles.bottomNavTextActive]}>{tabIcon(item)}</Text>
                <Text numberOfLines={1} style={[styles.bottomNavText, tab === item && styles.bottomNavTextActive]}>{item}</Text>
              </Pressable>)}
              <Pressable
                onPress={() => setMobileDrawerOpen(true)}
                style={[styles.bottomNavItem, !tabs.slice(0, 3).includes(tab) && styles.bottomNavItemActive]}
                accessibilityRole="button"
                accessibilityLabel="More navigation options"
                accessibilityState={{ selected: !tabs.slice(0, 3).includes(tab) }}
              >
                <Text style={[styles.bottomNavIcon, !tabs.slice(0, 3).includes(tab) && styles.bottomNavTextActive]}>☰</Text>
                <Text style={[styles.bottomNavText, !tabs.slice(0, 3).includes(tab) && styles.bottomNavTextActive]}>More</Text>
              </Pressable>
            </View>}
          </View>
          {mobile && <Modal
            visible={mobileDrawerOpen}
            transparent
            animationType={reduceMotion ? 'none' : 'slide'}
            onRequestClose={() => setMobileDrawerOpen(false)}
          >
            <View style={styles.drawerBackdrop}>
              <Pressable
                style={StyleSheet.absoluteFillObject}
                onPress={() => setMobileDrawerOpen(false)}
                accessibilityRole="button"
                accessibilityLabel="Close navigation menu"
              />
              <View style={styles.mobileDrawer}>
                <View style={styles.drawerHeader}>
                  <View style={styles.brandRow}>
                    <View style={styles.dashboardBrandMark}><Text style={styles.dashboardBrandMarkText}>G</Text></View>
                    <View><Text style={styles.drawerBrandName}>GUPTHA OFFSET PRINTERS</Text><Text style={styles.drawerBrandSubtitle}>HRMS WORKSPACE</Text></View>
                  </View>
                  <Pressable onPress={() => setMobileDrawerOpen(false)} style={styles.drawerCloseButton} accessibilityRole="button" accessibilityLabel="Close navigation menu">
                    <Text style={styles.closeText}>✕</Text>
                  </Pressable>
                </View>
                <View style={styles.drawerUser}>
                  <View style={styles.signedAvatar}><Text style={styles.signedAvatarText}>{user.name.split(' ').map((part) => part[0]).join('')}</Text></View>
                  <View style={{ flex: 1, minWidth: 0 }}>
                    <Text numberOfLines={1} style={styles.drawerUserName}>{user.name}</Text>
                    <Text style={styles.drawerUserRole}>{isSuper ? 'Super Admin' : 'Admin'}</Text>
                  </View>
                </View>
                <Text style={styles.drawerSectionLabel}>WORKSPACE</Text>
                <ScrollView style={styles.drawerNavList} showsVerticalScrollIndicator={false}>
                  {tabs.map((item) => <Pressable
                    key={item}
                    onPress={() => {
                      setTab(item);
                      setFilter('');
                      setMobileDrawerOpen(false);
                    }}
                    style={[styles.drawerNavItem, tab === item && styles.drawerNavItemActive]}
                    accessibilityRole="button"
                    accessibilityLabel={item}
                    accessibilityState={{ selected: tab === item }}
                  >
                    <Text style={[styles.drawerNavIcon, tab === item && styles.drawerNavTextActive]}>{tabIcon(item)}</Text>
                    <Text style={[styles.drawerNavText, tab === item && styles.drawerNavTextActive]}>{item}</Text>
                    {tab === item && <View style={styles.drawerActiveIndicator} />}
                  </Pressable>)}
                </ScrollView>
                <Pressable onPress={() => setUser(null)} style={styles.drawerSignOut} accessibilityRole="button">
                  <Text style={styles.drawerSignOutText}>↗  Sign out</Text>
                </Pressable>
              </View>
            </View>
          </Modal>}
          <ToastBanner toast={toast} onDismiss={dismissToast} />
          <Modal visible={!!modal || !!feedback} transparent animationType={reduceMotion ? 'none' : 'fade'} onRequestClose={() => {
            if (feedback) {
              dismissFeedback();
              return;
            }
            if (modal === 'employeeImportPreview') {
              setEmployeeImportPreview(null);
              employeeImportCommittedRef.current = false;
            }
            setModal(null);
          }}>
            {feedback
              ? <InAppDialog dialog={feedback} busy={feedbackBusy} onDismiss={dismissFeedback} onAction={handleFeedbackAction} />
              : <>
                <View style={styles.modalBackdrop}><AnimatedModalCard style={styles.modalCard}>
                  <View style={styles.modalHead}><Text style={styles.modalTitle}>{modal === 'newAdmin' ? 'Create admin account' : modal === 'departments' ? 'Create departments' : modal === 'newEmployee' ? 'Add employee' : modal === 'team' ? 'Manage team assignment' : modal === 'replaceEmployee' ? 'Replace employee' : modal === 'adminAttendance' ? 'Edit admin attendance' : modal === 'adminAttendanceHistory' ? 'Monthly admin attendance' : modal === 'biometricSync' ? 'Biometric attendance sync' : modal === 'employeeImportPreview' ? 'Review employee import' : modal === 'attendance' ? 'Edit attendance and times' : modal === 'payroll' ? 'Edit employee payroll' : modal === 'adminSalary' ? 'Admin salary' : modal === 'loanEdit' ? (draft.loanId ? 'Edit loan details' : 'Record loan issued in person') : modal === 'employeeDetail' ? 'Employee details' : modal === 'adminPersonalDetail' ? 'Admin personal details' : modal === 'adminBankDetail' ? 'Admin bank details' : modal === 'employeeBankDetail' ? 'Employee bank details' : modal === 'editAdmin' ? 'Edit admin' : 'Edit employee information'}</Text><Pressable onPress={() => {
                    if (modal === 'employeeImportPreview') {
                      setEmployeeImportPreview(null);
                      employeeImportCommittedRef.current = false;
                    }
                    setModal(null);
                  }}><Text style={styles.closeText}>✕</Text></Pressable></View>
                  <ScrollView ref={modalScrollRef} keyboardShouldPersistTaps="handled">
                    {modal === 'adminPersonalDetail' && <>
                      <View style={styles.detailBlock}>
                        <Text style={styles.detailLabel}>PERSONAL INFORMATION</Text>
                        <Text style={styles.detailValue}>{draft.name}</Text>
                        <Text style={styles.bodyText}>Date of birth: {draft.dob || '—'}</Text>
                        <Text style={styles.bodyText}>Gender: {draft.gender || '—'}</Text>
                        <Text style={styles.bodyText}>Contact number: {draft.phone || '—'}</Text>
                        <Text style={styles.bodyText}>Email address: {draft.email || '—'}</Text>
                        <Text style={styles.bodyText}>Residential address: {draft.residentialAddress || '—'}</Text>
                        <Text style={styles.bodyText}>PIN code: {draft.pinCode || '—'}</Text>
                        <Text style={styles.bodyText}>Emergency contact: {draft.emergencyContact || '—'}</Text>
                        <Text style={styles.bodyText}>Aadhaar number: {draft.aadhaarNumber || '—'}</Text>
                        <Text style={styles.bodyText}>PAN number: {draft.panNumber || '—'}</Text>
                      </View>
                    </>}
                    {(modal === 'adminBankDetail' || modal === 'employeeBankDetail') && <>
                      <View style={styles.detailBlock}>
                        <Text style={styles.detailLabel}>BANK INFORMATION</Text>
                        <Text style={styles.detailValue}>{draft.bankAccountHolder || draft.name}</Text>
                        <Text style={styles.bodyText}>Bank name: {draft.bankName || '—'}</Text>
                        <Text style={styles.bodyText}>Account number: {draft.bankAccountNumber || '—'}</Text>
                        <Text style={styles.bodyText}>IFSC code: {draft.bankIfscCode || '—'}</Text>
                        <Text style={styles.bodyText}>Branch name: {draft.bankBranchName || '—'}</Text>
                        <Text style={styles.bodyText}>Account type: {draft.bankAccountType || '—'}</Text>
                      </View>
                    </>}
                    {modal === 'adminAttendanceHistory' && selectedAdminHistory && renderAdminAttendanceHistory(selectedAdminHistory)}
                    {modal === 'biometricSync' && <>
                      <Field label="Biometric API URL" value={biometricEndpoint} onChangeText={setBiometricEndpoint} placeholder="http://office-device-ip/api/attendance" />
                      <Field label="Bearer token (optional)" value={biometricToken} onChangeText={setBiometricToken} secureTextEntry />
                      <Button title="Sync now" onPress={syncBiometricAttendance} />
                    </>}
                    {modal === 'employeeImportPreview' && isSuper && employeeImportPreview && <>
                      <View style={styles.detailBlock}>
                        <Text style={styles.detailLabel}>WORKBOOK</Text>
                        <Text style={styles.detailValue}>{employeeImportPreview.fileName}</Text>
                        <Text style={styles.bodyText}>{employeeImportPreview.dataRowCount} source rows · {employeeImportPreview.employees.length} ready to import · {employeeImportPreview.issues.length} skipped</Text>
                      </View>
                      <Text style={styles.fieldLabel}>Detected columns</Text>
                      {employeeImportPreview.recognizedColumns.map((column) => <Text key={`${column.label}-${column.header}`} style={styles.bodyText}>{column.label} ← {column.header}</Text>)}
                      {employeeImportPreview.unrecognizedHeaders.length > 0 && <Text style={styles.caption}>Ignored columns: {employeeImportPreview.unrecognizedHeaders.join(', ')}</Text>}
                      {employeeImportPreview.employees.length > 0 && <View style={styles.detailBlock}>
                        <Text style={styles.detailLabel}>NEW EMPLOYEES</Text>
                        {employeeImportPreview.employees.slice(0, 8).map((employee) => <Text key={employee.id} style={styles.bodyText}>{employee.name} · {employee.email}</Text>)}
                        {employeeImportPreview.employees.length > 8 && <Text style={styles.caption}>And {employeeImportPreview.employees.length - 8} more.</Text>}
                      </View>}
                      {employeeImportPreview.issues.length > 0 && <View style={styles.notice}>
                        <Text style={styles.noticeTitle}>Rows to skip</Text>
                        {employeeImportPreview.issues.slice(0, 12).map((issue) => <Text key={`${issue.rowNumber}-${issue.reason}`} style={styles.noticeText}>Row {issue.rowNumber}: {issue.reason}</Text>)}
                        {employeeImportPreview.issues.length > 12 && <Text style={styles.noticeText}>And {employeeImportPreview.issues.length - 12} more skipped rows.</Text>}
                      </View>}
                      <Text style={styles.caption}>Only the listed new employees will be added. Existing employee and admin records will not be changed. Missing optional fields remain blank; missing salary amounts are 0.</Text>
                      <View style={styles.rowActions}>
                        <Button title={`Import ${employeeImportPreview.employees.length} employees`} small onPress={commitEmployeeImport} disabled={!employeeImportPreview.employees.length} />
                        <Button title="Cancel" variant="outline" small onPress={() => {
                          setEmployeeImportPreview(null);
                          employeeImportCommittedRef.current = false;
                          setModal(null);
                        }} />
                      </View>
                    </>}
                    {modal === 'departments' && <>
                      <Text style={styles.bodyText}>Manage the master list of departments available when adding employees.</Text>
                      <Field
                        label="New department name *"
                        value={draft.newDepartment || ''}
                        onChangeText={(value) => setDraft({ ...draft, newDepartment: sanitizeLettersAndSpacesInput(value) })}
                        placeholder="e.g. Human Resources"
                        error={(() => {
                          const val = collapseSpaces(draft.newDepartment || '');
                          if (draft.newDepartment === undefined || draft.newDepartment === '') return '';
                          if (!isValidPersonName(val, 2)) return 'Department name must be at least 2 characters (letters and spaces only; max 3 consecutive identical letters).';
                          if (departments.some((d) => d.toLowerCase() === val.toLowerCase())) return 'Department already exists.';
                          return '';
                        })()}
                      />
                      <Button
                        title="Add Department"
                        onPress={() => {
                          const name = collapseSpaces(draft.newDepartment || '');
                          if (!isValidPersonName(name, 2)) return notify('Department name must be at least 2 characters (letters and spaces only).');
                          if (departments.some((d) => d.toLowerCase() === name.toLowerCase())) return notify('Department already exists.');
                          setDepartments((current) => [...current, name]);
                          setDraft({ ...draft, newDepartment: '' });
                          log(`Added department ${name}.`);
                        }}
                      />
                      <View style={{ marginTop: 12 }}>
                        {departments.map((dept) => (
                          <View key={dept} style={[styles.checkRow, { justifyContent: 'space-between' }]}>
                            <Text style={styles.checkLabel}>{dept}</Text>
                            <Pressable onPress={() => setDepartments((current) => current.filter((d) => d !== dept))}>
                              <Text style={{ color: COLORS.red, fontWeight: '600' }}>Remove</Text>
                            </Pressable>
                          </View>
                        ))}
                      </View>
                    </>}
                    {modal === 'newEmployee' && <>
                      <Field label="Employee ID (auto-generated)" value={nextAvailableEmployeeCode(employees)} editable={false} />
                      {renderPersonalInfoFields('Email address', null, isSuper)}
                      <Field label="Job title *" value={draft.title || ''} onChangeText={(value) => setDraft({ ...draft, title: value })} error={draft.title !== undefined && !String(draft.title || '').trim() ? 'Job title is required.' : ''} />
                      <Text style={styles.fieldLabel}>Department *</Text>
                      <View style={styles.choiceRow}>
                        {departments.map((option) => (
                          <Pressable key={option} onPress={() => setDraft({ ...draft, department: option })} style={[styles.choice, draft.department === option && styles.choiceActive]}>
                            <Text style={[styles.choiceText, draft.department === option && styles.choiceTextActive]}>{option}</Text>
                          </Pressable>
                        ))}
                      </View>
                      <Text style={styles.fieldLabel}>Shift *</Text>
                      <View style={styles.choiceRow}>
                        {['08:00 – 16:00', '09:00 – 17:00', '10:00 – 18:00', '14:00 – 22:00', '22:00 – 06:00'].map((option) => (
                          <Pressable key={option} onPress={() => setDraft({ ...draft, shift: option })} style={[styles.choice, draft.shift === option && styles.choiceActive]}>
                            <Text style={[styles.choiceText, draft.shift === option && styles.choiceTextActive]}>{option}</Text>
                          </Pressable>
                        ))}
                      </View>
                      {renderBankInfoFields()}
                      <Button title="Add Employee" onPress={saveNewEmployee} />
                    </>}
                    {modal === 'team' && <>
                      <Text style={styles.bodyText}>Select employees for {admins.find((admin) => admin.id === draft.id)?.name}. Employees can be assigned to multiple admins.</Text>
                      {employees.map((employee) => {
                        const otherAssignments = activeAdmins.filter((admin) => admin.id !== draft.id && admin.employeeIds.includes(employee.id));
                        const checked = (draft.employeeIds || []).includes(employee.id);
                        const inactive = accountStatus(employee) !== 'active';
                        return <Pressable key={employee.id} style={styles.checkRow} disabled={inactive} onPress={() => setDraft({ ...draft, employeeIds: checked ? draft.employeeIds.filter((item) => item !== employee.id) : [...(draft.employeeIds || []), employee.id] })}><Text style={[styles.checkBox, checked && styles.checkBoxOn]}>{checked ? '✓' : ''}</Text><Text style={[styles.checkLabel, inactive && styles.disabledText]}>{employee.name}{inactive ? ` · ${accountStatus(employee)}` : otherAssignments.length ? ` · also assigned to ${otherAssignments.map((admin) => admin.name).join(', ')}` : !checked ? ' · unassigned' : ''}</Text></Pressable>;
                      })}
                      <Text style={styles.caption}>Removing an employee here only removes this admin’s assignment. Access is limited to modules granted to each admin.</Text>
                      <Button title="Save team assignment" onPress={saveTeamAssignment} />
                    </>}
                    {modal === 'replaceEmployee' && <>
                      <Text style={styles.bodyText}>Replace one employee in {admins.find((admin) => admin.id === draft.id)?.name}'s assignment. Other admin assignments are not changed.</Text>
                      <Text style={styles.fieldLabel}>Employee to replace</Text>
                      {employees.filter((employee) => accountStatus(employee) === 'active' && admins.find((admin) => admin.id === draft.id)?.employeeIds.includes(employee.id)).map((employee) => <Pressable key={`out-${employee.id}`} style={styles.checkRow} onPress={() => setDraft({ ...draft, outgoingId: employee.id })}><Text style={[styles.checkBox, draft.outgoingId === employee.id && styles.checkBoxOn]}>{draft.outgoingId === employee.id ? '✓' : ''}</Text><Text style={styles.checkLabel}>{employee.name}</Text></Pressable>)}
                      <Text style={styles.fieldLabel}>Replacement employee</Text>
                      {employees.map((employee) => {
                        const otherAssignments = activeAdmins.filter((admin) => admin.id !== draft.id && admin.employeeIds.includes(employee.id));
                        if (accountStatus(employee) !== 'active') return null;
                        if (admins.find((admin) => admin.id === draft.id)?.employeeIds.includes(employee.id)) return null;
                        return <Pressable key={`in-${employee.id}`} style={styles.checkRow} onPress={() => setDraft({ ...draft, incomingId: employee.id })}><Text style={[styles.checkBox, draft.incomingId === employee.id && styles.checkBoxOn]}>{draft.incomingId === employee.id ? '✓' : ''}</Text><Text style={styles.checkLabel}>{employee.name}{otherAssignments.length ? ` · also assigned to ${otherAssignments.map((admin) => admin.name).join(', ')}` : ' · unassigned'}</Text></Pressable>;
                      })}
                      <Text style={styles.caption}>The incoming employee keeps any existing admin assignments; the outgoing employee keeps assignments to other admins.</Text>
                      <Button title="Replace employee" onPress={saveEmployeeReplacement} />
                    </>}
                    {modal === 'newAdmin' && <>
                      {renderPersonalInfoFields('Email address', <Field label="Password assigned by Super Admin *" value={draft.password || ''} onChangeText={(value) => setDraft({ ...draft, password: value })} secureTextEntry error={draft.password !== undefined && !isValidStrongPassword(draft.password) ? 'Min 8 chars, 1 uppercase, 1 number, and 1 special character.' : ''} />)}
                      <Field label="Job title *" value={draft.title || ''} onChangeText={(value) => setDraft({ ...draft, title: value })} error={draft.title !== undefined && !collapseSpaces(draft.title) ? 'Job title is required.' : ''} />
                      <Field label="Monthly salary *" value={String(draft.salary ?? '')} onChangeText={(value) => setDraft({ ...draft, salary: value.replace(/\D/g, '') })} keyboardType="numeric" error={draft.salary !== undefined && !(Number(draft.salary) > 0) ? 'Monthly salary must be greater than 0.' : ''} />
                      {renderAdminPermissionFields()}
                      {!adminPermissions({ modulePermissions: draft.modulePermissions }).length ? <Text style={{ color: COLORS.red, fontSize: 12, marginTop: -4, marginBottom: 8 }}>Select at least one module permission.</Text> : null}
                      {renderBankInfoFields()}
                      <Button title="Create admin account" onPress={saveNewAdmin} />
                    </>}
                    {modal === 'editAdmin' && <>
                      {renderPersonalInfoFields('Email address', isSuper ? <Field label="Set / reset password" value={draft.newPassword || ''} onChangeText={(value) => setDraft({ ...draft, newPassword: value })} secureTextEntry /> : null)}
                      <Field label="Job title" value={draft.title || ''} onChangeText={(value) => setDraft({ ...draft, title: value })} />
                      {isSuper && renderAdminPermissionFields()}
                      {renderBankInfoFields()}
                      <Button title="Save changes" onPress={saveAdminProfile} />
                    </>}
                    {modal === 'adminAttendance' && <>
                      <Text style={styles.bodyText}>Manually manage today’s attendance and allocated shift for {draft.name}. Use 24-hour HH:MM times.</Text>
                      <Text style={styles.fieldLabel}>Attendance status</Text>
                      <View style={styles.choiceRow}>{['Present', 'Late', 'On leave', 'Absent'].map((status) => <Pressable key={status} onPress={() => setDraft({ ...draft, attendance: status, ...(status === 'On leave' || status === 'Absent' ? { punchIn: '—', punchOut: '—', breakIn: '—', breakOut: '—', lunchOut: '—', lunchIn: '—' } : {}) })} style={[styles.choice, draft.attendance === status && styles.choiceActive]}><Text style={[styles.choiceText, draft.attendance === status && styles.choiceTextActive]}>{status}</Text></Pressable>)}</View>
                      {(draft.attendance === 'Present' || draft.attendance === 'Late') && <>
                        <Field label="Allocated shift" value={draft.shift || ''} onChangeText={(value) => setDraft({ ...draft, shift: value })} placeholder="09:00 – 17:00" />
                        <Field label="Punch in · HH:MM" value={draft.punchIn || ''} onChangeText={(value) => setDraft({ ...draft, punchIn: value })} placeholder="09:00" />
                        <Field label="Punch out · HH:MM" value={draft.punchOut || ''} onChangeText={(value) => setDraft({ ...draft, punchOut: value })} placeholder="17:00" />
                        <Field label="Break in · HH:MM" value={draft.breakIn || ''} onChangeText={(value) => setDraft({ ...draft, breakIn: value })} placeholder="12:30" />
                        <Field label="Break out · HH:MM" value={draft.breakOut || ''} onChangeText={(value) => setDraft({ ...draft, breakOut: value })} placeholder="13:00" />
                        <Field label="Lunch break out · HH:MM" value={draft.lunchOut || ''} onChangeText={(value) => setDraft({ ...draft, lunchOut: value })} placeholder="13:10" />
                        <Field label="Lunch break in · HH:MM" value={draft.lunchIn || ''} onChangeText={(value) => setDraft({ ...draft, lunchIn: value })} placeholder="13:40" />
                      </>}
                      <Text style={styles.fieldLabel}>Leave record · Casual Leave excluded</Text>
                      <View style={styles.choiceRow}>{['None', 'Annual', 'Sick', 'Emergency', 'Casual'].map((type) => <Pressable key={type} onPress={() => setDraft({ ...draft, leaveType: type })} style={[styles.choice, (draft.leaveType || 'None') === type && styles.choiceActive]}><Text style={[styles.choiceText, (draft.leaveType || 'None') === type && styles.choiceTextActive]}>{type}</Text></Pressable>)}</View>
                      {(draft.leaveType || 'None') !== 'None' && <Field label="Leave days" value={draft.leaveDays || '0'} onChangeText={(value) => setDraft({ ...draft, leaveDays: value })} keyboardType="numeric" />}
                      <Field label="Extra leave days · Casual Leave excluded" value={String(draft.extraLeaves ?? '0')} onChangeText={(value) => setDraft({ ...draft, extraLeaves: value })} keyboardType="numeric" />
                      <Text style={styles.caption}>Extra leave days feed the admin salary deduction. Casual Leave is not included.</Text>
                      <Button title="Save admin attendance" onPress={saveAdminAttendance} />
                    </>}
                    {modal === 'editEmployee' && <>
                      <Field label="Employee ID" value={displayEmployeeId(draft)} editable={false} />
                      {renderPersonalInfoFields('Email address', null, isSuper)}
                      <Field label="Job title" value={draft.title || ''} onChangeText={(value) => setDraft({ ...draft, title: value })} />
                      <Field label="Department" value={draft.department || ''} onChangeText={(value) => setDraft({ ...draft, department: value })} />
                      <Field label="Shift" value={draft.shift || ''} onChangeText={(value) => setDraft({ ...draft, shift: value })} />
                      {renderBankInfoFields()}
                      <Button title="Save employee information" onPress={saveEmployee} />
                    </>}
                    {modal === 'attendance' && <>
                      <Text style={styles.fieldLabel}>Attendance status</Text>
                      <View style={styles.choiceRow}>{['Present', 'Late', 'On leave', 'Absent'].map((status) => <Pressable key={status} onPress={() => setDraft({ ...draft, attendance: status, ...(status === 'On leave' || status === 'Absent' ? { punchIn: '—', punchOut: '—', breakIn: '—', breakOut: '—', lunchOut: '—', lunchIn: '—' } : {}) })} style={[styles.choice, draft.attendance === status && styles.choiceActive]}><Text style={[styles.choiceText, draft.attendance === status && styles.choiceTextActive]}>{status}</Text></Pressable>)}</View>
                      {(draft.attendance === 'Present' || draft.attendance === 'Late') && <>
                        <Field label="Punch in · HH:MM" value={draft.punchIn || ''} onChangeText={(value) => setDraft({ ...draft, punchIn: value })} placeholder="09:00" />
                        <Field label="Punch out · HH:MM" value={draft.punchOut || ''} onChangeText={(value) => setDraft({ ...draft, punchOut: value })} placeholder="17:00" />
                        <Field label="Break in · HH:MM" value={draft.breakIn || ''} onChangeText={(value) => setDraft({ ...draft, breakIn: value })} placeholder="12:30" />
                        <Field label="Break out · HH:MM" value={draft.breakOut || ''} onChangeText={(value) => setDraft({ ...draft, breakOut: value })} placeholder="13:00" />
                        <Field label="Lunch out · HH:MM" value={draft.lunchOut || ''} onChangeText={(value) => setDraft({ ...draft, lunchOut: value })} placeholder="13:10" />
                        <Field label="Lunch in · HH:MM" value={draft.lunchIn || ''} onChangeText={(value) => setDraft({ ...draft, lunchIn: value })} placeholder="13:40" />
                      </>}
                      {draft.attendance === 'Present' && <Text style={styles.bodyText}>Record the employee’s available punch and break times.</Text>}
                      {draft.attendance === 'Late' && <Text style={styles.bodyText}>{lateByMinutes(draft.punchIn, draft.shift) === null ? `Enter a punch-in time to compare with the ${draft.shift} shift.` : `Late by ${lateByMinutes(draft.punchIn, draft.shift)} minutes from the scheduled shift start.`}</Text>}
                      <Text style={styles.fieldLabel}>Leave record</Text>
                      <View style={styles.choiceRow}>{['None', 'Annual', 'Sick', 'Emergency', 'Casual'].map((type) => <Pressable key={type} onPress={() => setDraft({ ...draft, leaveType: type })} style={[styles.choice, (draft.leaveType || 'None') === type && styles.choiceActive]}><Text style={[styles.choiceText, (draft.leaveType || 'None') === type && styles.choiceTextActive]}>{type}</Text></Pressable>)}</View>
                      {(draft.leaveType || 'None') !== 'None' && <Field label="Leave days" value={String(draft.leaveDays || '0')} onChangeText={(value) => setDraft({ ...draft, leaveDays: value })} keyboardType="numeric" />}
                      <Field label="Extra leave days" value={String(draft.extraLeaves || '0')} onChangeText={(value) => setDraft({ ...draft, extraLeaves: value })} keyboardType="numeric" />
                      {draft.attendance === 'On leave' && <View style={styles.notice}><Text style={styles.noticeTitle}>On leave</Text><Text style={styles.noticeText}>Punch and break times will be cleared. Recorded non-casual leave: {(draft.leaves || []).filter((leave) => leave.type !== 'Casual').map((leave) => `${leave.type} (${leave.days} day${leave.days === 1 ? '' : 's'})`).join(', ') || 'none'} · {countedLeaveDays(draft.leaves || [])} total days.</Text></View>}
                      {draft.attendance === 'Absent' && <View style={styles.notice}><Text style={styles.noticeTitle}>Absent</Text><Text style={styles.noticeText}>No punch or break times apply. Existing times will be cleared when you save.</Text></View>}
                      <Button title="Save attendance and times" onPress={saveAttendance} />
                    </>}
                    {modal === 'employeeDetail' && selectedEmployee && <>
                      <View style={styles.detailBlock}><Text style={styles.detailLabel}>EMPLOYEE</Text><Text style={styles.detailValue}>{selectedEmployee.name} · {displayEmployeeId(selectedEmployee)} · {selectedEmployee.title}</Text><Text style={styles.bodyText}>{selectedEmployee.email} · {selectedEmployee.phone}</Text><Text style={styles.bodyText}>{selectedEmployee.department} · Shift {selectedEmployee.shift}</Text>{isSuper && <><Text style={styles.bodyText}>DOB {selectedEmployee.dob || '—'} · Gender {selectedEmployee.gender || '—'}</Text><Text style={styles.bodyText}>Address: {selectedEmployee.residentialAddress || '—'}</Text><Text style={styles.bodyText}>Emergency: {selectedEmployee.emergencyContact || '—'}</Text><Text style={styles.bodyText}>Aadhaar: {selectedEmployee.aadhaarNumber || '—'} · PAN: {selectedEmployee.panNumber || '—'}</Text></>}</View>
                      {isSuper && <View style={styles.detailBlock}><Text style={styles.detailLabel}>BANK INFORMATION</Text><Text style={styles.detailValue}>{selectedEmployee.bankDetails?.accountHolderName || selectedEmployee.name} · {selectedEmployee.bankDetails?.bankName || '—'}</Text><Text style={styles.bodyText}>A/C {selectedEmployee.bankDetails?.accountNumber || '—'} ({selectedEmployee.bankDetails?.accountType || '—'})</Text><Text style={styles.bodyText}>IFSC {selectedEmployee.bankDetails?.ifscCode || '—'} · Branch {selectedEmployee.bankDetails?.branchName || '—'}</Text></View>}
                      <View style={styles.detailBlock}><Text style={styles.detailLabel}>LEAVES · CL EXCLUDED</Text><Text style={styles.detailValue}>{countedLeaveDays(selectedEmployee.leaves)} days · {emergencyDays(selectedEmployee.leaves)} emergency</Text><Text style={styles.bodyText}>Casual leave is excluded from the total.</Text></View>
                      {renderAttendanceCalendar(selectedEmployee)}
                      {isSuper && <Button title="Edit personal information" variant="soft" onPress={() => showModal('editEmployee', { ...selectedEmployee })} />}
                      <Button title={isSuper ? 'Edit daily attendance' : 'Edit daily attendance, leave and extra leave'} variant="outline" onPress={() => showModal('attendance', { ...selectedEmployee, leaveType: 'None', leaveDays: '0', extraLeaves: String(employeeExtraLeaveDays(selectedEmployee)) })} />
                    </>}
                    {modal === 'loanEdit' && isSuper && <>
                      {!draft.loanId ? <>
                        <Text style={styles.fieldLabel}>Loan recipient type</Text>
                        <View style={styles.choiceRow}>{[
                          { value: 'employee', label: 'Employee' },
                          { value: 'admin', label: 'Admin' },
                        ].map((option) => <Pressable key={option.value} onPress={() => setDraft({ ...draft, personType: option.value, personId: '', personIds: [] })} style={[styles.choice, draft.personType === option.value && styles.choiceActive]}>
                          <Text style={[styles.choiceText, draft.personType === option.value && styles.choiceTextActive]}>{option.label}</Text>
                        </Pressable>)}</View>
                        <LoanRecipientPicker
                          personType={draft.personType || 'employee'}
                          people={draft.personType === 'admin' ? activeAdmins : activeEmployees}
                          selectedIds={Array.isArray(draft.personIds) ? draft.personIds : (draft.personId ? [draft.personId] : [])}
                          onChangeSelectedIds={(personIds) => setDraft({ ...draft, personIds, personId: personIds[0] || '' })}
                          loanBalanceFn={loanBalance}
                        />
                      </> : <View style={styles.notice}>
                        <Text style={styles.noticeTitle}>{loanEditPerson?.name || 'Loan recipient'} · {draft.personType === 'employee' ? displayEmployeeId(loanEditPerson) : displayAdminId(loanEditPerson)} · {draft.personType === 'employee' ? 'Employee' : 'Admin'}</Text>
                        <Text style={styles.noticeText}>Update the existing loan record. Payroll repayment history is retained.</Text>
                      </View>}
                      <Field
                        label="Loan amount (INR) *"
                        value={String(draft.loanAmount || '')}
                        onChangeText={(value) => {
                          const cleanAmount = value.replace(/\D/g, '');
                          const monthly = Number(cleanAmount) > 0 && Number(draft.repaymentMonths) > 0
                            ? (Number(cleanAmount) / Number(draft.repaymentMonths)).toFixed(2)
                            : '';
                          setDraft({ ...draft, loanAmount: cleanAmount, monthlyRepayment: monthly });
                        }}
                        keyboardType="numeric"
                        error={draft.loanAmount !== undefined && !(Number(draft.loanAmount) > 0) ? 'Enter a valid loan amount (numbers only, greater than 0).' : ''}
                      />
                      <DatePickerField
                        label="Loan issue date *"
                        value={String(draft.loanIssueDate || '')}
                        onChangeText={(value) => setDraft({ ...draft, loanIssueDate: String(value || '').replace(/[^0-9-]/g, '').slice(0, 10) })}
                        maxDate={liveDate}
                        defaultDate={liveDate}
                        calendarLabel="loan issue date"
                        error={draft.loanIssueDate !== undefined && (!isValidLocalDateKey(String(draft.loanIssueDate || '').trim()) || String(draft.loanIssueDate || '').trim() > liveDate) ? 'Enter a valid issue date in YYYY-MM-DD format (future dates not allowed).' : ''}
                      />
                      <Field
                        label="Repayment duration (months, max 60) *"
                        value={String(draft.repaymentMonths || '')}
                        onChangeText={(value) => {
                          const cleanMonths = value.replace(/\D/g, '');
                          const monthly = Number(draft.loanAmount) > 0 && Number(cleanMonths) > 0
                            ? (Number(draft.loanAmount) / Number(cleanMonths)).toFixed(2)
                            : '';
                          setDraft({ ...draft, repaymentMonths: cleanMonths, monthlyRepayment: monthly });
                        }}
                        keyboardType="numeric"
                        error={draft.repaymentMonths !== undefined && (!(Number(draft.repaymentMonths) > 0) || Number(draft.repaymentMonths) > 60) ? 'Enter a valid duration between 1 and 60 months.' : ''}
                      />
                      <Field
                        label="Monthly repayment amount (INR)"
                        value={Number(draft.loanAmount) > 0 && Number(draft.repaymentMonths) > 0 ? (Number(draft.loanAmount) / Number(draft.repaymentMonths)).toFixed(2) : ''}
                        editable={false}
                        placeholder="Auto-calculated (Loan Amount ÷ Duration)"
                      />
                      <Field
                        label="Reason / remarks *"
                        value={draft.loanReason || ''}
                        onChangeText={(value) => setDraft({ ...draft, loanReason: value })}
                        multiline
                        error={draft.loanReason !== undefined && !String(draft.loanReason || '').trim() ? 'Reason / remarks is required.' : ''}
                      />
                      {Number(draft.loanAmount) > 0 && Number(draft.monthlyRepayment) > 0 && Number(draft.repaymentMonths) > 0 && <Text style={styles.caption}>Scheduled installments: {Math.ceil(Number(draft.loanAmount) / Number(draft.monthlyRepayment))}; final installment is capped at the remaining balance.</Text>}
                      <View style={styles.rowActions}>
                        <Button title={draft.loanId ? 'Save loan changes' : 'Record loan'} small onPress={saveLoanRecord} />
                        <Button title="Cancel" variant="outline" small onPress={() => setModal(null)} />
                      </View>
                    </>}
                    {modal === 'payroll' && <>
                      <Text style={styles.bodyText}>For {draft.name}. Amounts are monthly INR values.</Text>
                      {!isSuper && <View style={styles.notice}><Text style={styles.noticeTitle}>Super Admin review required</Text><Text style={styles.noticeText}>Your changes are submitted for approval. Payroll records and payment status remain unchanged until approved.</Text></View>}
                      <Field label="Base salary" value={String(draft.base ?? '')} onChangeText={(value) => { const clean = value.replace(/\D/g, ''); setDraft({ ...draft, base: clean, extraLeaveDeduction: String(calculateExtraLeaveDeduction(clean, draft.extraLeaves)) }); }} keyboardType="numeric" error={draft.base !== undefined && !String(draft.base).trim() ? 'Enter a valid base salary (numbers only).' : ''} />
                      <Field label="Overtime earnings" value={String(draft.overtime ?? '')} onChangeText={(value) => setDraft({ ...draft, overtime: value.replace(/\D/g, '') })} keyboardType="numeric" editable={false} />
                      <Field label="ESI deduction" value={String(draft.esi ?? '')} onChangeText={(value) => setDraft({ ...draft, esi: value.replace(/\D/g, '') })} keyboardType="numeric" error={draft.esi !== undefined && !String(draft.esi).trim() ? 'Enter a valid ESI deduction (numbers only).' : ''} />
                      <Field label="PF deduction" value={String(draft.pf ?? '')} onChangeText={(value) => setDraft({ ...draft, pf: value.replace(/\D/g, '') })} keyboardType="numeric" error={draft.pf !== undefined && !String(draft.pf).trim() ? 'Enter a valid PF deduction (numbers only).' : ''} />
                      <Field label="Extra leave days" value={String(draft.extraLeaves ?? '0')} onChangeText={(value) => { const clean = value.replace(/\D/g, ''); setDraft({ ...draft, extraLeaves: clean, extraLeaveDeduction: String(calculateExtraLeaveDeduction(draft.base, clean)) }); }} keyboardType="numeric" />
                      <Field label="Extra leave deduction" value={Number(draft.extraLeaves) > 0 ? String(draft.extraLeaveDeduction ?? '0') : '0'} onChangeText={(value) => setDraft({ ...draft, extraLeaveDeduction: Number(draft.extraLeaves) > 0 ? value.replace(/\D/g, '') : '0' })} keyboardType="numeric" />
                      {(isSuper || hasLoanAccess) && loanBalance(draft) > 0 && <View style={styles.loanSummary}>
                        <Text style={styles.fieldLabel}>Employee loan</Text>
                        <Text style={styles.bodyText}>Original loan: {money(draft.loanPrincipal)} · Remaining balance: {money(loanBalance(draft))}</Text>
                        <Text style={styles.bodyText}>Monthly repayment: {money(draft.loanMonthlyRepayment || payrollDraftLoanDeduction(draft, payrollMonth))} · starts {draft.loanStartMonth || payrollMonth} · {loanMonthsRemaining(draft)} months remaining</Text>
                        <Text style={styles.bodyText}>This month’s salary deduction: {money(payrollDraftLoanDeduction(draft, payrollMonth))}</Text>
                      </View>}
                      {isSuper && <>
                        <Text style={styles.fieldLabel}>Payment status</Text>
                        <View style={styles.choiceRow}>{['Pending', 'Paid'].map((status) => <Pressable key={status} onPress={() => setDraft({ ...draft, paid: status === 'Paid' })} style={[styles.choice, (!!draft.paid) === (status === 'Paid') && styles.choiceActive]}><Text style={[styles.choiceText, (!!draft.paid) === (status === 'Paid') && styles.choiceTextActive]}>{status}</Text></Pressable>)}</View>
                        <PaymentMethodFields
                          method={draft.paymentMethod || ''}
                          details={draft.paymentDetails || {}}
                          amount={payrollDraftNetSalary(draft, payrollMonth)}
                          bankDetails={employees.find((employee) => employee.id === draft.id)?.bankDetails}
                          onBankDetailsUpdate={(bankDetails) => savePayrollBankDetails('employee', draft.id, bankDetails)}
                          onMethodChange={(paymentMethod) => setDraft({ ...draft, paymentMethod, paymentDetails: { ...(draft.paymentDetails || {}), paymentDate: draft.paymentDetails?.paymentDate || currentDate() } })}
                          onDetailsChange={(paymentDetails) => setDraft({ ...draft, paymentDetails })}
                        />
                      </>}
                      <Text style={styles.calculatedNet}>Calculated net salary: {money(payrollDraftNetSalary(draft, payrollMonth))}</Text>
                      <View style={styles.rowActions}>
                        <Button title="Save" small onPress={() => savePayroll()} />
                        <Button title="Cancel" variant="outline" small onPress={() => setModal(null)} />
                      </View>
                    </>}
                    {modal === 'adminSalary' && <>
                      <Field label="Monthly salary" value={String(draft.salaryText || '')} onChangeText={(value) => setDraft({ ...draft, salaryText: value.replace(/\D/g, '') })} keyboardType="numeric" error={draft.salaryText !== undefined && !String(draft.salaryText).trim() ? 'Enter a valid monthly salary (numbers only).' : ''} />
                      <Field label="Overtime earnings (calculated automatically)" value={money(overtimeBonus(draft))} editable={false} />
                      <Field label="ESI deduction" value={String(draft.esiText ?? '0')} onChangeText={(value) => setDraft({ ...draft, esiText: value.replace(/\D/g, '') })} keyboardType="numeric" error={draft.esiText !== undefined && !String(draft.esiText).trim() ? 'Enter a valid ESI deduction (numbers only).' : ''} />
                      <Field label="PF deduction" value={String(draft.pfText ?? '0')} onChangeText={(value) => setDraft({ ...draft, pfText: value.replace(/\D/g, '') })} keyboardType="numeric" error={draft.pfText !== undefined && !String(draft.pfText).trim() ? 'Enter a valid PF deduction (numbers only).' : ''} />
                      <Field label="Extra leave days (from admin attendance; Casual Leave excluded)" value={String(draft.extraLeaveText ?? '0')} editable={false} />
                      <Field label="Extra leave deduction" value={Number(draft.extraLeaveText) > 0 ? String(calculateExtraLeaveDeduction(draft.salaryText, draft.extraLeaveText)) : '0'} editable={false} />
                      {loanBalance(draft) > 0 && <View style={styles.loanSummary}>
                        <Text style={styles.fieldLabel}>Admin loan</Text>
                        <Text style={styles.bodyText}>Original loan: {money(draft.loanPrincipal)} · Remaining balance: {money(loanBalance(draft))}</Text>
                        <Text style={styles.bodyText}>Monthly repayment: {money(draft.loanMonthlyRepayment || payrollDraftLoanDeduction(draft, payrollMonth))} · starts {draft.loanStartMonth || payrollMonth} · {loanMonthsRemaining(draft)} months remaining</Text>
                        <Text style={styles.bodyText}>This month’s salary deduction: {money(payrollDraftLoanDeduction(draft, payrollMonth))}</Text>
                      </View>}
                      <Text style={styles.fieldLabel}>Payment status</Text><View style={styles.choiceRow}>{['Pending', 'Paid'].map((status) => <Pressable key={status} onPress={() => setDraft({ ...draft, paid: status === 'Paid' })} style={[styles.choice, (!!draft.paid) === (status === 'Paid') && styles.choiceActive]}><Text style={[styles.choiceText, (!!draft.paid) === (status === 'Paid') && styles.choiceTextActive]}>{status}</Text></Pressable>)}</View>
                      <PaymentMethodFields
                        method={draft.paymentMethod || ''}
                        details={draft.paymentDetails || {}}
                        amount={payrollDraftAdminNetSalary(draft, payrollMonth)}
                        bankDetails={admins.find((admin) => admin.id === draft.id)?.bankDetails}
                        onBankDetailsUpdate={(bankDetails) => savePayrollBankDetails('admin', draft.id, bankDetails)}
                        onMethodChange={(paymentMethod) => setDraft({ ...draft, paymentMethod, paymentDetails: { ...(draft.paymentDetails || {}), paymentDate: draft.paymentDetails?.paymentDate || currentDate() } })}
                        onDetailsChange={(paymentDetails) => setDraft({ ...draft, paymentDetails })}
                      />
                      <View style={styles.rowActions}>
                        <Button title="Save" small onPress={() => saveAdminSalary()} />
                        <Button title="Cancel" variant="outline" small onPress={() => setModal(null)} />
                      </View>
                    </>}
                  </ScrollView>
                </AnimatedModalCard></View>
              </>}
          </Modal>
        </View>
      </MotionContext.Provider>
    </ThemeContext.Provider>
  );
}

const createStyles = (COLORS, isDark, narrow, tablet) => StyleSheet.create({
  app: { flex: 1, flexDirection: 'row', backgroundColor: COLORS.canvas },
  welcomePage: { flex: 1, position: 'relative', overflow: 'hidden', backgroundColor: '#030610' },
  welcomeVideo: { width: '100%', height: '100%', display: 'block', objectFit: 'contain', backgroundColor: '#030610' },
  introVideoError: { flex: 1, alignItems: 'center', justifyContent: 'center', padding: 24 },
  introVideoErrorText: { color: COLORS.white, fontSize: 18, textAlign: 'center', marginBottom: 18 },
  introVideoContinueButton: { paddingVertical: 12, paddingHorizontal: 20, borderRadius: 10, backgroundColor: COLORS.blue },
  introVideoContinueText: { color: COLORS.white, fontSize: 15, fontWeight: '700' },
  nativeIntroFallback: { flex: 1, width: '100%', alignItems: 'center', justifyContent: 'center', padding: 24 },
  nativeIntroLogo: { width: '100%', maxWidth: 500, height: 300 },
  loginPage: { flex: 1, backgroundColor: COLORS.canvas },
  loginPageScroll: { flex: 1, width: '100%' },
  loginPageContent: { flexGrow: 1, alignItems: 'center', justifyContent: 'center', padding: 24 },
  loginShell: { width: '100%', maxWidth: 480, backgroundColor: COLORS.white, borderRadius: 20, borderWidth: 1, borderColor: COLORS.line, overflow: 'hidden', shadowColor: '#172B4D', shadowOpacity: 0.14, shadowRadius: 32, shadowOffset: { width: 0, height: 14 }, elevation: 7 },
  loginShellWide: { maxWidth: 1080, flexDirection: 'row' },
  loginShowcase: { minHeight: 205, padding: 24, backgroundColor: COLORS.navy, justifyContent: 'space-between', position: 'relative', overflow: 'hidden' },
  loginShowcaseWide: { flex: 0.92, minHeight: 570, padding: 46 },
  loginBrandRow: { flexDirection: 'row', alignItems: 'center', gap: 11, zIndex: 1 },
  loginBrandLogo: { width: 250, height: 167 },
  loginBrandLogoCompact: { width: 170, height: 113 },
  loginShowcaseCopyBlock: { maxWidth: 390, zIndex: 1 },
  loginShowcaseTitle: { color: COLORS.white, fontSize: 36, lineHeight: 43, fontWeight: '800', letterSpacing: -1 },
  loginShowcaseTitleCompact: { color: COLORS.white, fontSize: 22, fontWeight: '800', letterSpacing: -0.4 },
  loginShowcaseCopy: { color: '#FFFFFF', fontSize: 13, lineHeight: 20, marginTop: 11, maxWidth: 330 },
  loginShowcaseFoot: { flexDirection: 'row', alignItems: 'center', gap: 8, zIndex: 1 },
  loginShowcaseDot: { width: 7, height: 7, borderRadius: 4, backgroundColor: '#59B52D' },
  loginShowcaseFootText: { color: '#FFFFFF', fontSize: 10, fontWeight: '600' },
  loginShowcaseOrbLarge: { position: 'absolute', width: 250, height: 250, borderRadius: 125, borderWidth: 1, borderColor: 'rgba(245,233,0,0.24)', right: -80, top: -70 },
  loginShowcaseOrbSmall: { position: 'absolute', width: 165, height: 165, borderRadius: 83, backgroundColor: 'rgba(89,181,45,0.22)', right: -50, bottom: -75 },
  loginCard: { width: '100%', padding: 30, backgroundColor: COLORS.white },
  loginCardWide: { flex: 1, padding: 48, justifyContent: 'center' },
  brandRow: { flexDirection: 'row', alignItems: 'center', gap: 10 },
  loginEyebrow: { color: COLORS.blue, fontSize: 9, fontWeight: '800', letterSpacing: 1.2 },
  loginTitle: { color: COLORS.ink, fontSize: 31, fontWeight: '800', marginTop: 10, letterSpacing: -0.9 },
  loginLead: { color: COLORS.muted, fontSize: 14, marginTop: 8, marginBottom: 22 },
  field: { marginBottom: 14 },
  fieldCompact: { marginBottom: 9 },
  fieldLabel: { color: COLORS.ink, fontWeight: '700', fontSize: 12, marginBottom: 7 },
  fieldLabelCompact: { fontSize: 10, marginBottom: 5 },
  input: { height: 46, borderWidth: 1, borderColor: COLORS.line, borderRadius: 8, paddingHorizontal: 13, color: COLORS.ink, fontSize: 14, backgroundColor: COLORS.white },
  inputCompact: { height: 36, fontSize: 12 },
  inputMotion: { transitionProperty: 'border-color, box-shadow', transitionDuration: '150ms', transitionTimingFunction: 'ease-out' },
  inputFocused: { borderColor: COLORS.blue, shadowColor: COLORS.blue, shadowOpacity: 0.12, shadowRadius: 4, shadowOffset: { width: 0, height: 0 } },
  inputWithAction: { position: 'relative' },
  inputWithActionField: { paddingRight: 70 },
  passwordVisibility: { position: 'absolute', right: 4, top: 0, height: 46, justifyContent: 'center', paddingHorizontal: 12 },
  passwordVisibilityCompact: { position: 'absolute', right: 4, top: 0, height: 36, justifyContent: 'center', paddingHorizontal: 12 },
  passwordVisibilityText: { color: COLORS.blue, fontSize: 12, fontWeight: '700' },
  inputMultiline: { height: 88, paddingTop: 11, textAlignVertical: 'top' },
  button: { minHeight: 42, paddingHorizontal: 17, borderRadius: 9, backgroundColor: COLORS.blue, alignItems: 'center', justifyContent: 'center', marginTop: 9, flexDirection: 'row' },
  motionTransition: { transitionProperty: 'transform, opacity, background-color, border-color, box-shadow', transitionDuration: '160ms', transitionTimingFunction: 'cubic-bezier(0.2, 0, 0, 1)' },
  buttonSmall: { minHeight: 34, paddingHorizontal: 12, marginTop: 0, marginRight: 7 },
  button_primary: { backgroundColor: '#4F46E5', ...(Platform.OS === 'web' ? { backgroundImage: 'linear-gradient(90deg, #3B82F6 0%, #6366F1 55%, #7C3AED 100%)' } : {}), shadowColor: '#4F46E5', shadowOpacity: 0.24, shadowRadius: 8, shadowOffset: { width: 0, height: 3 }, elevation: 3 },
  button_soft: { backgroundColor: COLORS.paleBlue },
  button_outline: { backgroundColor: COLORS.white, borderWidth: 1, borderColor: COLORS.blue },
  button_danger: { backgroundColor: COLORS.paleRed },
  buttonDisabled: { opacity: 0.5 },
  buttonHover: { opacity: 0.94, transform: [{ translateY: -1 }] },
  buttonPressed: { opacity: 0.82, transform: [{ scale: 0.98 }] },
  buttonText: { fontWeight: '700', fontSize: 13, color: '#FFFFFF', letterSpacing: 0.1 },
  buttonTextSmall: { fontSize: 11 },
  buttonText_primary: { color: '#FFFFFF' },
  buttonText_soft: { color: COLORS.blue },
  buttonText_outline: { color: COLORS.blue },
  buttonText_danger: { color: COLORS.red },
  loginError: { color: COLORS.red, fontSize: 12, marginBottom: 5, backgroundColor: COLORS.paleRed, padding: 10, borderRadius: 8 },
  loginSecurity: { color: COLORS.muted, fontSize: 11, lineHeight: 17, marginTop: 17, textAlign: 'center' },
  prototypeNote: { color: COLORS.muted, fontSize: 10, lineHeight: 15, marginTop: 14, textAlign: 'center' },
  animatedLoginPage: { flex: 1, minHeight: '100%', backgroundColor: '#030A18', position: 'relative' },
  animatedLoginPageLight: { backgroundColor: '#EEF4FB' },
  animatedLoginBgImage: { opacity: 0.96 },
  animatedLoginBgImageLight: { opacity: 1 },
  loginBgOverlay: { ...StyleSheet.absoluteFillObject, backgroundColor: 'rgba(3, 9, 24, 0.24)' },
  loginBgOverlayLight: { backgroundColor: 'rgba(241, 246, 255, 0.05)' },
  animatedLoginScrollContent: { flexGrow: 1, justifyContent: 'space-between', paddingHorizontal: 40, paddingTop: 22, paddingBottom: 18 },
  animatedLoginScrollContentCompact: { paddingHorizontal: 18, paddingTop: 16, paddingBottom: 16 },
  loginHeaderBar: { flexDirection: 'row', alignItems: 'center', justifyContent: 'space-between', marginBottom: 12 },
  loginHeaderBarCompact: { marginBottom: 18 },
  animatedLoginBrand: { flexDirection: 'row', alignItems: 'center', gap: 11 },
  loginBrandRingOuter: { width: 34, height: 34, borderRadius: 17, borderWidth: 3, borderColor: '#38BDF8', alignItems: 'center', justifyContent: 'center', shadowColor: '#38BDF8', shadowOpacity: 0.55, shadowRadius: 8, shadowOffset: { width: 0, height: 0 } },
  loginBrandRingInner: { width: 16, height: 16, borderRadius: 8, borderWidth: 2, borderColor: '#818CF8' },
  loginBrandName: { color: '#F8FAFC', fontSize: 17, fontWeight: '800', letterSpacing: -0.2 },
  loginBrandTagline: { color: '#94A3B8', fontSize: 9, fontWeight: '600', letterSpacing: 0.2, marginTop: 1 },
  loginTopNavigation: { flexDirection: 'row', alignItems: 'center', gap: 26 },
  loginTopNavigationCompact: { gap: 14 },
  loginNavItem: { color: '#CBD5E1', fontSize: 12, fontWeight: '600' },
  loginNavItemActive: { color: '#FFFFFF', fontWeight: '700' },
  loginNavMoonWrap: { width: 34, height: 34, borderRadius: 17, backgroundColor: 'rgba(148, 163, 184, 0.16)', borderWidth: 1, borderColor: 'rgba(148, 163, 184, 0.28)', alignItems: 'center', justifyContent: 'center' },
  loginNavMoonWrapLight: { backgroundColor: 'rgba(255, 255, 255, 0.88)', borderColor: 'rgba(59, 130, 246, 0.25)', shadowColor: '#1E293B', shadowOpacity: 0.08, shadowRadius: 8, shadowOffset: { width: 0, height: 2 } },
  loginNavMoon: { color: '#E2E8F0', fontSize: 15 },
  loginNavMoonLight: { color: '#F59E0B', fontSize: 16 },
  loginMainGrid: { flex: 1, width: '100%', maxWidth: 1240, alignSelf: 'center', alignItems: 'center' },
  loginMainGridWide: { flexDirection: 'row', justifyContent: 'space-between', gap: 36, paddingVertical: 12 },
  loginMainGridCompact: { flexDirection: 'column', justifyContent: 'center', gap: 24, paddingVertical: 8 },
  printerShowcase: { justifyContent: 'space-between' },
  printerShowcaseWide: { flex: 1, minHeight: 520, paddingTop: 8, paddingBottom: 28 },
  printerShowcaseCompact: { width: '100%', gap: 18 },
  printerHeadlineWrap: { maxWidth: 460 },
  printerHeadline: { color: '#F8FAFC', fontSize: 44, lineHeight: 50, fontWeight: '800', letterSpacing: -1.1 },
  printerHeadlineCompact: { fontSize: 32, lineHeight: 38 },
  printerHeadlineAccent: { color: '#9D8CFF' },
  printerSubheading: { color: '#CBD5E1', fontSize: 15, lineHeight: 22, marginTop: 14 },
  printerHeroSpacer: { minHeight: 12 },
  printerHeroSpacerCompact: { minHeight: 16 },
  loginLogoWrap: { alignSelf: 'flex-start', marginLeft: 44, width: '78%', maxWidth: 560, paddingVertical: 16, paddingHorizontal: 22, borderRadius: 18, alignItems: 'center', justifyContent: 'center', backgroundColor: 'rgba(8, 17, 38, 0.45)', borderWidth: 1, borderColor: 'rgba(125, 165, 225, 0.16)', ...(Platform.OS === 'web' ? { backdropFilter: 'blur(10px)', WebkitBackdropFilter: 'blur(10px)' } : {}) },
  loginLogoWrapLight: { backgroundColor: 'rgba(15, 23, 42, 0.88)', borderColor: 'rgba(59, 130, 246, 0.25)', shadowColor: '#0F172A', shadowOpacity: 0.14, shadowRadius: 14, shadowOffset: { width: 0, height: 6 } },
  loginLogoWrapCompact: { alignSelf: 'center', marginLeft: 0, width: '100%', maxWidth: 340, paddingVertical: 8, paddingHorizontal: 14 },
  loginBrandLogoImg: { width: '100%', height: 270 },
  loginBrandLogoImgCompact: { width: '100%', height: 150 },
  printerFeatureRow: { flexDirection: 'row', gap: 18, marginLeft: 44, width: '78%', maxWidth: 560, marginBottom: 14 },
  printerFeatureRowCompact: { flexWrap: 'wrap', marginLeft: 0, width: '100%', maxWidth: '100%' },
  printerFeatureCard: { flex: 1, minWidth: 140, minHeight: 118, backgroundColor: 'rgba(10, 20, 44, 0.62)', borderWidth: 1, borderColor: 'rgba(125, 165, 225, 0.2)', borderRadius: 14, paddingVertical: 20, paddingHorizontal: 14, alignItems: 'center', justifyContent: 'center', gap: 10 },
  printerFeatureCardLight: { backgroundColor: 'rgba(255, 255, 255, 0.84)', borderColor: 'rgba(59, 130, 246, 0.18)', shadowColor: '#1E293B', shadowOpacity: 0.06, shadowRadius: 12, shadowOffset: { width: 0, height: 4 } },
  printerFeatureCardCompact: { minWidth: '45%', minHeight: 88, paddingVertical: 12, paddingHorizontal: 10 },
  printerFeatureIconWrap: { width: 34, height: 34, borderRadius: 17, backgroundColor: 'rgba(59, 130, 246, 0.14)', alignItems: 'center', justifyContent: 'center' },
  printerFeatureIconWrapLight: { backgroundColor: 'rgba(59, 130, 246, 0.12)' },
  printerFeatureIcon: { fontSize: 16, fontWeight: '700' },
  printerFeatureLabel: { color: '#E2E8F0', fontSize: 12, lineHeight: 17, fontWeight: '600', textAlign: 'center' },
  printerFeatureLabelLight: { color: '#1E293B' },
  loginRightColumn: { alignItems: 'center' },
  loginRightColumnWide: { width: 410 },
  loginRightColumnCompact: { width: '100%', maxWidth: 430 },
  hrmsLoginBanner: { width: '100%', alignItems: 'center', marginBottom: 16 },
  hrmsLoginTitleRow: { flexDirection: 'row', alignItems: 'center', justifyContent: 'center' },
  hrmsLoginTitlePrimary: { color: '#F8FAFC', fontSize: 30, fontWeight: '900', letterSpacing: 3.5 },
  hrmsLoginTitlePrimaryLight: { color: '#0F172A' },
  hrmsLoginTitleAccent: { color: '#818CF8', fontSize: 30, fontWeight: '900', letterSpacing: 3.5 },
  hrmsLoginTitleAccentLight: { color: '#4F46E5' },
  hrmsLoginAccentBar: { width: 96, height: 4, borderRadius: 2, backgroundColor: '#6366F1', marginTop: 8 },
  hrmsLoginAccentBarWeb: { backgroundImage: 'linear-gradient(90deg, #38BDF8 0%, #6366F1 55%, #A855F7 100%)' },
  animatedLoginCard: { backgroundColor: 'rgba(11, 21, 46, 0.78)', borderRadius: 20, borderWidth: 1, borderColor: 'rgba(133, 169, 225, 0.24)', shadowColor: '#000', shadowOpacity: 0.45, shadowRadius: 32, shadowOffset: { width: 0, height: 18 }, elevation: 14 },
  animatedLoginCardLight: { backgroundColor: 'rgba(255, 255, 255, 0.88)', borderColor: 'rgba(59, 130, 246, 0.22)', shadowColor: '#1E293B', shadowOpacity: 0.14, shadowRadius: 28, shadowOffset: { width: 0, height: 14 } },
  animatedLoginCardWide: { width: 410, paddingHorizontal: 34, paddingVertical: 34 },
  animatedLoginCardCompact: { width: '100%', maxWidth: 430, padding: 24 },
  animatedLoginTitle: { color: '#F8FAFC', fontSize: 27, lineHeight: 33, fontWeight: '800', letterSpacing: -0.5 },
  animatedLoginTitleLight: { color: '#0F172A' },
  animatedLoginLead: { color: '#9FB3D1', fontSize: 13, lineHeight: 18, marginTop: 4, marginBottom: 22 },
  animatedLoginLeadLight: { color: '#475569' },
  darkInputGroup: { flexDirection: 'row', alignItems: 'center', height: 46, borderRadius: 10, borderWidth: 1, borderColor: 'rgba(95, 130, 185, 0.34)', backgroundColor: 'rgba(17, 30, 58, 0.86)', paddingHorizontal: 13, marginBottom: 14 },
  lightInputGroup: { borderColor: '#CBD5E1', backgroundColor: 'rgba(241, 245, 249, 0.92)' },
  darkInputLeadingIcon: { color: '#94A3B8', fontSize: 14, marginRight: 10 },
  lightInputIcon: { color: '#475569' },
  darkGlassInput: { flex: 1, color: '#F8FAFC', fontSize: 14, height: '100%', ...(Platform.OS === 'web' ? { outlineStyle: 'none' } : {}) },
  lightGlassInput: { color: '#0F172A' },
  darkInputTrailingBtn: { paddingLeft: 10, paddingVertical: 6, justifyContent: 'center', alignItems: 'center' },
  darkInputTrailingIcon: { color: '#94A3B8', fontSize: 14 },
  loginOptionsRow: { flexDirection: 'row', alignItems: 'center', justifyContent: 'space-between', marginTop: 2, marginBottom: 16 },
  rememberOption: { flexDirection: 'row', alignItems: 'center', gap: 8, paddingVertical: 4 },
  rememberBox: { width: 16, height: 16, borderRadius: 4, borderWidth: 1, borderColor: '#64748B', alignItems: 'center', justifyContent: 'center' },
  rememberBoxLight: { borderColor: '#94A3B8', backgroundColor: '#FFFFFF' },
  rememberBoxChecked: { backgroundColor: '#2563EB', borderColor: '#2563EB' },
  rememberTick: { color: '#FFFFFF', fontSize: 11, fontWeight: '800', lineHeight: 13 },
  rememberLabel: { color: '#CBD5E1', fontSize: 12 },
  rememberLabelLight: { color: '#334155' },
  forgotPasswordText: { color: '#60A5FA', fontSize: 12, fontWeight: '600' },
  forgotPasswordTextLight: { color: '#2563EB' },
  darkLoginError: { color: '#FCA5A5', fontSize: 12, marginBottom: 12, backgroundColor: 'rgba(180, 35, 24, 0.25)', borderWidth: 1, borderColor: 'rgba(248, 113, 113, 0.35)', padding: 10, borderRadius: 8 },
  lightLoginError: { color: '#B42318', backgroundColor: '#FEF3F2', borderColor: '#FECACA' },
  loginButton: { height: 46, borderRadius: 10, backgroundColor: '#3B82F6', alignItems: 'center', justifyContent: 'center', overflow: 'hidden', position: 'relative', shadowColor: '#4F46E5', shadowOpacity: 0.38, shadowRadius: 14, shadowOffset: { width: 0, height: 6 }, elevation: 6 },
  loginButtonGradientWeb: { backgroundImage: 'linear-gradient(90deg, #3B82F6 0%, #6366F1 55%, #7C3AED 100%)' },
  loginButtonHover: { transform: [{ translateY: -2 }], shadowOpacity: 0.55, shadowRadius: 18 },
  loginButtonShimmer: { position: 'absolute', top: -10, bottom: -10, left: 0, width: 64, backgroundColor: 'rgba(255, 255, 255, 0.22)' },
  loginButtonText: { color: '#FFFFFF', fontSize: 14, fontWeight: '700', letterSpacing: 0.2 },
  cinematicBackdrop: { ...StyleSheet.absoluteFillObject, overflow: 'hidden' },
  auroraOrbCyan: { position: 'absolute', width: 420, height: 420, borderRadius: 210, backgroundColor: 'rgba(56, 189, 248, 0.11)', top: '-10%', left: '18%' },
  auroraOrbCyanLight: { backgroundColor: 'rgba(59, 130, 246, 0.08)' },
  auroraOrbViolet: { position: 'absolute', width: 460, height: 460, borderRadius: 230, backgroundColor: 'rgba(124, 58, 237, 0.12)', bottom: '-12%', right: '14%' },
  auroraOrbVioletLight: { backgroundColor: 'rgba(99, 102, 241, 0.07)' },
  floatingParticle: { position: 'absolute', backgroundColor: '#67E8F9', shadowColor: '#38BDF8', shadowOpacity: 0.8, shadowRadius: 6 },
  floatingParticleLight: { backgroundColor: '#4F46E5' },
  miniPrinterWrap: { alignSelf: 'flex-start', marginLeft: 44, width: '78%', maxWidth: 320, marginVertical: 10 },
  miniPrinterWrapLight: {},
  miniPrinterSlot: { height: 14, borderRadius: 7, backgroundColor: '#0F1B35', borderWidth: 1, borderColor: 'rgba(103, 232, 249, 0.35)', flexDirection: 'row', alignItems: 'center', paddingHorizontal: 10, overflow: 'hidden', position: 'relative' },
  miniPrinterSlotLight: { backgroundColor: '#1E293B', borderColor: 'rgba(79, 70, 229, 0.35)' },
  miniPrinterStatusDot: { width: 5, height: 5, borderRadius: 3, backgroundColor: '#38BDF8', marginRight: 8 },
  miniPrinterAperture: { flex: 1, height: 3, borderRadius: 2, backgroundColor: '#040914' },
  miniPrinterCyanBeam: { position: 'absolute', left: 20, width: 34, height: 4, borderRadius: 2, backgroundColor: 'rgba(56, 189, 248, 0.75)' },
  miniPrinterSheetMask: { overflow: 'hidden', paddingHorizontal: 14, paddingBottom: 4 },
  miniPrinterSheet: { backgroundColor: 'rgba(248, 250, 252, 0.96)', borderBottomLeftRadius: 8, borderBottomRightRadius: 8, paddingVertical: 8, paddingHorizontal: 12, alignItems: 'center', shadowColor: '#38BDF8', shadowOpacity: 0.25, shadowRadius: 10, shadowOffset: { width: 0, height: 4 }, elevation: 4 },
  miniPrinterSheetLight: { backgroundColor: '#FFFFFF', borderWidth: 1, borderTopWidth: 0, borderColor: '#CBD5E1' },
  miniSheetCmykRow: { flexDirection: 'row', gap: 5, marginBottom: 4 },
  miniCmykDot: { width: 6, height: 6, borderRadius: 3 },
  miniSheetBrand: { color: '#0F172A', fontSize: 10, fontWeight: '800', letterSpacing: 0.5 },
  miniSheetSub: { color: '#4F46E5', fontSize: 8, fontWeight: '700', letterSpacing: 0.9, marginTop: 1 },
  animatedLoginCardShell: { width: '100%', position: 'relative' },
  animatedLoginBorderGlow: { ...StyleSheet.absoluteFillObject, borderRadius: 21, borderWidth: 1.5, borderColor: 'rgba(56, 189, 248, 0.48)', shadowColor: '#38BDF8', shadowOpacity: 0.3, shadowRadius: 18, shadowOffset: { width: 0, height: 0 } },
  animatedLoginBorderGlowLight: { borderColor: 'rgba(79, 70, 229, 0.35)', shadowColor: '#6366F1', shadowOpacity: 0.18 },
  loginInputFocusedDark: { borderColor: '#38BDF8', backgroundColor: 'rgba(20, 36, 70, 0.95)', transform: [{ translateY: -1 }], shadowColor: '#38BDF8', shadowOpacity: 0.28, shadowRadius: 10, shadowOffset: { width: 0, height: 0 } },
  loginInputFocusedLight: { borderColor: '#3B82F6', backgroundColor: '#FFFFFF', transform: [{ translateY: -1 }], shadowColor: '#3B82F6', shadowOpacity: 0.18, shadowRadius: 10, shadowOffset: { width: 0, height: 2 } },
  loginDivider: { flexDirection: 'row', alignItems: 'center', gap: 12, marginTop: 20, marginBottom: 16 },
  loginDividerLine: { flex: 1, height: 1, backgroundColor: 'rgba(148, 163, 184, 0.2)' },
  loginDividerText: { color: '#94A3B8', fontSize: 11, fontWeight: '600' },
  socialLoginRow: { flexDirection: 'row', alignItems: 'center', justifyContent: 'center', gap: 18, marginBottom: 18 },
  socialLoginBtn: { width: 42, height: 38, borderRadius: 9, backgroundColor: 'rgba(255, 255, 255, 0.06)', borderWidth: 1, borderColor: 'rgba(148, 163, 184, 0.18)', alignItems: 'center', justifyContent: 'center' },
  googleLoginMark: { color: '#EA4335', fontSize: 17, fontWeight: '800' },
  msGrid: { width: 14, height: 14, flexDirection: 'row', flexWrap: 'wrap', gap: 2 },
  msTile: { width: 6, height: 6 },
  appleLoginMark: { color: '#F8FAFC', fontSize: 18, lineHeight: 20 },
  loginSupportText: { color: '#94A3B8', fontSize: 12, textAlign: 'center' },
  loginSupportLink: { color: '#60A5FA', fontWeight: '700' },
  loginFooter: { flexDirection: 'row', justifyContent: 'space-between', alignItems: 'center', paddingTop: 12 },
  loginFooterCompact: { flexDirection: 'column', gap: 6, paddingTop: 20 },
  loginFooterText: { color: '#64748B', fontSize: 11, letterSpacing: 0.15 },
  sidebar: { width: 248, backgroundColor: COLORS.navy, borderRightWidth: 1, borderRightColor: isDark ? '#1E3254' : '#1E293B', paddingHorizontal: 18, paddingTop: 25, paddingBottom: 18 },
  tabletSidebar: { width: 72, paddingHorizontal: 10, paddingTop: 18, alignItems: 'center' },
  tabletNavList: { flex: 1, width: '100%', alignItems: 'center', marginTop: 28 },
  tabletNavItem: { width: 48, height: 48, paddingVertical: 0, paddingHorizontal: 0, justifyContent: 'center', marginBottom: 8 },
  tabletNavIndicator: { position: 'absolute', left: 0, top: 15, marginRight: 0 },
  tabletNavIcon: { textAlign: 'center' },
  tabletSidebarFoot: { flexDirection: 'column', alignItems: 'center', paddingTop: 12, gap: 10 },
  dashboardBrandMark: { width: 30, height: 30, borderRadius: 8, backgroundColor: '#FFFFFF', alignItems: 'center', justifyContent: 'center' },
  dashboardBrandMarkText: { color: '#4F46E5', fontSize: 18, fontWeight: '800' },
  dashboardBrandName: { color: '#F8FAFC', fontSize: 10, fontWeight: '800', letterSpacing: 0.45, flexShrink: 1 },
  navLabel: { color: '#94A3B8', letterSpacing: 1.3, fontSize: 9, fontWeight: '800', marginTop: 42, marginBottom: 13, paddingLeft: 10 },
  navItem: { flexDirection: 'row', alignItems: 'center', paddingVertical: 12, paddingHorizontal: 11, borderRadius: 9, marginBottom: 5, position: 'relative' },
  navItemHover: { backgroundColor: 'rgba(255,255,255,0.09)', transform: [{ translateX: 3 }] },
  navItemActive: { backgroundColor: '#4F46E5', ...(Platform.OS === 'web' ? { backgroundImage: 'linear-gradient(90deg, #3B82F6 0%, #6366F1 55%, #7C3AED 100%)' } : {}) },
  navActiveIndicator: { width: 3, height: 0, borderRadius: 2, backgroundColor: '#38BDF8', marginRight: 0, opacity: 0 },
  navActiveIndicatorOn: { height: 18, marginRight: 8, opacity: 1 },
  navIcon: { fontSize: 15, width: 25, color: '#CBD5E1', fontWeight: '700' },
  navIconActive: { color: '#FFFFFF' },
  navText: { fontSize: 13, color: '#E2E8F0', fontWeight: '600' },
  navTextActive: { color: '#FFFFFF', fontWeight: '700' },
  sidebarFoot: { marginTop: 'auto', borderTopWidth: 1, borderTopColor: isDark ? '#1E3254' : '#1E293B', paddingTop: 17, flexDirection: 'row', alignItems: 'center', gap: 8 },
  signedAvatar: { width: 34, height: 34, borderRadius: 12, backgroundColor: isDark ? 'rgba(59, 130, 246, 0.22)' : '#EBF2FF', alignItems: 'center', justifyContent: 'center' },
  signedAvatarText: { color: isDark ? '#60A5FA' : '#4F46E5', fontSize: 11, fontWeight: '800' },
  signedName: { color: COLORS.ink, fontSize: 11, fontWeight: '700' },
  sidebarSignedName: { color: '#F8FAFC' },
  signedNameCompact: { fontSize: 10 },
  signedRole: { color: COLORS.muted, fontSize: 10, marginTop: 2 },
  topbarUserDetailsCompact: { maxWidth: 72 },
  signOut: { color: '#E2E8F0', fontSize: 18, paddingHorizontal: 4 },
  main: { flex: 1, minWidth: 0 },
  topbar: { height: 72, paddingHorizontal: 30, backgroundColor: COLORS.white, borderBottomWidth: 1, borderBottomColor: COLORS.line, flexDirection: 'row', alignItems: 'center', gap: 14, shadowColor: '#000', shadowOpacity: isDark ? 0.25 : 0.04, shadowRadius: 8, shadowOffset: { width: 0, height: 2 }, elevation: 2, zIndex: 1 },
  topbarCompact: { height: 62, paddingHorizontal: 12, gap: 7 },
  mobileHeader: { height: 62, paddingHorizontal: 12, gap: 8 },
  mobileMenuButton: { width: 36, height: 36, borderRadius: 9, backgroundColor: COLORS.paleBlue, alignItems: 'center', justifyContent: 'center' },
  mobileMenuIcon: { color: COLORS.blue, fontSize: 18, fontWeight: '700' },
  mobileBrandName: { color: COLORS.ink, fontSize: 10, fontWeight: '800', letterSpacing: 0.35 },
  topbarDate: { fontSize: 11, color: COLORS.blue, fontWeight: '700', backgroundColor: COLORS.paleBlue, paddingVertical: 7, paddingHorizontal: 10, borderRadius: 7 },
  topbarCompactDate: { fontSize: 10 },
  topbarDateNarrow: { fontSize: 9, paddingVertical: 6, paddingHorizontal: 6 },
  topbarDivider: { height: 25, width: 1, backgroundColor: COLORS.line },
  userChip: { flexDirection: 'row', gap: 8, alignItems: 'center', minWidth: 0 },
  userChipCompact: { gap: 5 },
  logoutButton: { paddingVertical: 8, paddingHorizontal: 12, borderWidth: 1, borderColor: COLORS.line, borderRadius: 8, backgroundColor: COLORS.white },
  logoutButtonCompact: { paddingVertical: 7, paddingHorizontal: 8 },
  logoutText: { fontSize: 11, color: COLORS.ink, fontWeight: '700' },
  bottomNav: { minHeight: 64, flexDirection: 'row', alignItems: 'stretch', backgroundColor: COLORS.white, borderTopWidth: 1, borderTopColor: COLORS.line, paddingHorizontal: 4, paddingTop: 6, paddingBottom: Platform.OS === 'web' ? 6 : 12, elevation: 8, zIndex: 5 },
  bottomNavItem: { flex: 1, minWidth: 0, alignItems: 'center', justifyContent: 'center', gap: 2, paddingHorizontal: 3, borderRadius: 9 },
  bottomNavItemActive: { backgroundColor: COLORS.paleBlue },
  bottomNavIcon: { color: COLORS.muted, fontSize: 16, lineHeight: 20, fontWeight: '700' },
  bottomNavText: { color: COLORS.muted, fontSize: 9, lineHeight: 12, fontWeight: '600', maxWidth: '100%' },
  bottomNavTextActive: { color: COLORS.blue },
  drawerBackdrop: { flex: 1, flexDirection: 'row', backgroundColor: 'rgba(3, 10, 24, 0.62)' },
  mobileDrawer: { width: '86%', maxWidth: 360, height: '100%', paddingHorizontal: 18, paddingTop: Platform.OS === 'web' ? 18 : 32, paddingBottom: 16, backgroundColor: COLORS.white, borderRightWidth: 1, borderRightColor: COLORS.line, shadowColor: '#000', shadowOpacity: 0.24, shadowRadius: 22, shadowOffset: { width: 6, height: 0 }, elevation: 18 },
  drawerHeader: { flexDirection: 'row', alignItems: 'center', justifyContent: 'space-between', gap: 12, paddingBottom: 18 },
  drawerBrandName: { color: COLORS.ink, fontSize: 10, fontWeight: '800', letterSpacing: 0.35 },
  drawerBrandSubtitle: { color: COLORS.muted, fontSize: 8, fontWeight: '700', letterSpacing: 1.1, marginTop: 3 },
  drawerCloseButton: { width: 34, height: 34, borderRadius: 9, backgroundColor: COLORS.surfaceAlt, alignItems: 'center', justifyContent: 'center' },
  drawerUser: { flexDirection: 'row', alignItems: 'center', gap: 10, padding: 12, marginBottom: 20, borderRadius: 11, backgroundColor: COLORS.surfaceAlt, borderWidth: 1, borderColor: COLORS.line },
  drawerUserName: { color: COLORS.ink, fontSize: 12, fontWeight: '700' },
  drawerUserRole: { color: COLORS.muted, fontSize: 10, marginTop: 3 },
  drawerSectionLabel: { color: COLORS.muted, fontSize: 9, fontWeight: '800', letterSpacing: 1.2, marginBottom: 8, paddingHorizontal: 4 },
  drawerNavList: { flex: 1 },
  drawerNavItem: { minHeight: 48, flexDirection: 'row', alignItems: 'center', gap: 12, paddingHorizontal: 12, borderRadius: 9, marginBottom: 5, position: 'relative' },
  drawerNavItemActive: { backgroundColor: COLORS.paleBlue },
  drawerNavIcon: { width: 22, color: COLORS.muted, fontSize: 16, textAlign: 'center', fontWeight: '700' },
  drawerNavText: { flex: 1, color: COLORS.ink, fontSize: 13, fontWeight: '600' },
  drawerNavTextActive: { color: COLORS.blue, fontWeight: '700' },
  drawerActiveIndicator: { position: 'absolute', top: 10, bottom: 10, left: 0, width: 3, borderRadius: 2, backgroundColor: COLORS.blue },
  drawerSignOut: { minHeight: 46, justifyContent: 'center', paddingHorizontal: 12, borderTopWidth: 1, borderTopColor: COLORS.line, marginTop: 10 },
  drawerSignOutText: { color: COLORS.red, fontSize: 12, fontWeight: '700' },
  contentScroll: { flex: 1 },
  content: { padding: 30, maxWidth: 1540, width: '100%', alignSelf: 'center' },
  contentCompact: { paddingHorizontal: tablet ? 20 : 15, paddingVertical: tablet ? 26 : 21 },
  pageHeading: { backgroundColor: isDark ? '#0B1938' : '#4F46E5', ...(Platform.OS === 'web' ? { backgroundImage: isDark ? 'linear-gradient(110deg, #0B1938 0%, #1E295E 58%, #312E81 100%)' : 'linear-gradient(110deg, #2563EB 0%, #4F46E5 55%, #7C3AED 100%)' } : {}), borderWidth: isDark ? 1 : 0, borderColor: isDark ? '#1E3254' : 'transparent', borderRadius: 12, padding: 20, marginBottom: 22, minHeight: 104, justifyContent: 'center', shadowColor: '#4F46E5', shadowOpacity: isDark ? 0.25 : 0.16, shadowRadius: 14, shadowOffset: { width: 0, height: 5 }, elevation: 3 },
  pageKicker: { color: isDark ? '#38BDF8' : '#E0E7FF', fontWeight: '800', letterSpacing: 1.35, fontSize: 9, marginBottom: 8 },
  pageTitle: { color: '#FFFFFF', fontWeight: '800', fontSize: 26, letterSpacing: -0.7 },
  sectionHeading: { flexDirection: narrow ? 'column' : 'row', alignItems: narrow ? 'stretch' : 'center', justifyContent: 'space-between', marginBottom: 17, gap: 12 },
  sectionTitle: { color: COLORS.ink, fontSize: 17, fontWeight: '700' },
  sectionSubtitle: { color: COLORS.muted, fontSize: 12, marginTop: 5, lineHeight: 18 },
  metrics: { flexDirection: 'row', flexWrap: 'wrap', gap: 14, marginBottom: 22 },
  metric: { backgroundColor: COLORS.white, borderWidth: 1, borderColor: COLORS.line, borderRadius: 12, padding: 18, flexGrow: 1, flexBasis: tablet ? 280 : 170, minHeight: 126, shadowColor: '#000', shadowOpacity: isDark ? 0.22 : 0.06, shadowRadius: 10, shadowOffset: { width: 0, height: 3 }, elevation: 2 },
  metricHover: { transform: [{ translateY: -3 }], borderColor: isDark ? '#3B82F6' : '#A5B4FC', shadowOpacity: isDark ? 0.35 : 0.12, shadowRadius: 12, shadowOffset: { width: 0, height: 5 } },
  metric_blue: { backgroundColor: isDark ? '#0F2147' : '#4F46E5', borderColor: isDark ? '#2563EB' : '#4F46E5', ...(Platform.OS === 'web' ? { backgroundImage: isDark ? 'linear-gradient(135deg, #0F2147 0%, #1E2A5E 100%)' : 'linear-gradient(135deg, #3B82F6 0%, #6366F1 60%, #7C3AED 100%)' } : {}) },
  metric_green: { backgroundColor: COLORS.paleGreen, borderColor: isDark ? 'rgba(16, 185, 129, 0.35)' : '#A7F3D0' },
  metric_amber: { backgroundColor: COLORS.paleYellow, borderColor: isDark ? 'rgba(129, 140, 248, 0.38)' : '#C7D2FE' },
  metricMark: { width: 28, height: 4, borderRadius: 2, marginBottom: 13 },
  mark_blue: { backgroundColor: '#38BDF8' },
  mark_green: { backgroundColor: COLORS.green },
  mark_amber: { backgroundColor: COLORS.blue },
  metricLabel: { color: COLORS.muted, fontSize: 9, letterSpacing: 0.75, fontWeight: '800' },
  metricLabel_blue: { color: '#E0E7FF' },
  metricLabel_green: { color: COLORS.greenText },
  metricLabel_amber: { color: COLORS.blue },
  metricValue: { color: COLORS.ink, fontSize: 25, fontWeight: '800', marginTop: 7 },
  metricValue_blue: { color: '#FFFFFF' },
  metricValue_green: { color: COLORS.greenText },
  metricValue_amber: { color: COLORS.blue },
  metricDetail: { color: COLORS.muted, fontSize: 10, marginTop: 5 },
  metricDetail_blue: { color: '#CBD5E1' },
  metricDetail_green: { color: COLORS.greenText },
  metricDetail_amber: { color: COLORS.muted },
  dashboardColumns: { flexDirection: 'row', flexWrap: 'wrap', gap: 16, alignItems: 'flex-start' },
  panel: { backgroundColor: COLORS.white, borderWidth: 1, borderColor: COLORS.line, borderRadius: 12, padding: 20, marginBottom: 16, shadowColor: '#172B4D', shadowOpacity: 0.05, shadowRadius: 10, shadowOffset: { width: 0, height: 3 }, elevation: 2, overflow: 'visible' },
  panelRaised: { zIndex: 50, elevation: 12, overflow: 'visible' },
  growPanel: { flexGrow: 2, flexBasis: 440 },
  dataTable: { width: '100%' },
  tableHeader: { minHeight: 40, backgroundColor: COLORS.paleBlue, borderRadius: 8, flexDirection: 'row', alignItems: 'center', paddingHorizontal: 10, gap: 11 },
  th: { flex: 1, color: COLORS.blue, fontSize: 9, fontWeight: '800', letterSpacing: 0.6 },
  tableRow: { minHeight: 58, flexDirection: 'row', alignItems: 'center', borderBottomWidth: 1, borderBottomColor: COLORS.line, paddingHorizontal: 10, gap: 11 },
  tableRowHover: { backgroundColor: isDark ? 'rgba(96, 165, 250, 0.08)' : 'rgba(79, 70, 229, 0.045)' },
  td: { flex: 1, color: COLORS.ink, fontSize: 11 },
  tdStrong: { flex: 1, color: COLORS.ink, fontSize: 11, fontWeight: '700' },
  tdSmall: { color: COLORS.muted, fontSize: 9, marginTop: 4 },
  tableCell: { flex: 1, flexDirection: 'row', alignItems: 'center' },
  employeeActionsCell: { flex: 4.5, flexDirection: 'row', alignItems: 'center', flexWrap: 'nowrap', gap: 6 },
  mobileEmployeeList: { gap: 12 },
  mobileEmployeeCard: { padding: narrow ? 12 : 15, borderRadius: 12, borderWidth: 1, borderColor: COLORS.line, backgroundColor: COLORS.surfaceAlt },
  mobileEmployeeCardHeader: { flexDirection: 'row', alignItems: 'flex-start', justifyContent: 'space-between', gap: 10, paddingBottom: 11, borderBottomWidth: 1, borderBottomColor: COLORS.line },
  mobileEmployeeName: { color: COLORS.ink, fontSize: 15, fontWeight: '800' },
  mobileEmployeeIdentity: { color: COLORS.muted, fontSize: 10, lineHeight: 15, marginTop: 3 },
  mobileEmployeeDetailRow: { flexDirection: 'row', flexWrap: 'wrap', gap: 10, paddingTop: 11 },
  mobileEmployeeDetail: { flexGrow: 1, flexBasis: '45%', minWidth: 112 },
  mobileEmployeeLabel: { color: COLORS.muted, fontSize: 8, fontWeight: '800', letterSpacing: 0.6, marginBottom: 4 },
  mobileEmployeeValue: { color: COLORS.ink, fontSize: 10, lineHeight: 15 },
  mobileEmployeeFooter: { color: COLORS.muted, fontSize: 10, lineHeight: 15, borderTopWidth: 1, borderTopColor: COLORS.line, paddingTop: 9, marginTop: 10 },
  badge: { alignSelf: 'flex-start', borderRadius: 20, paddingHorizontal: 9, paddingVertical: 5 },
  badge_blue: { backgroundColor: COLORS.paleBlue },
  badge_green: { backgroundColor: COLORS.paleGreen },
  badge_amber: { backgroundColor: COLORS.paleAmber },
  badge_red: { backgroundColor: COLORS.paleRed },
  badgeText: { fontSize: 9, fontWeight: '700', letterSpacing: 0.1 },
  badgeText_blue: { color: COLORS.blue },
  badgeText_green: { color: COLORS.greenText },
  badgeText_amber: { color: COLORS.amber },
  badgeText_red: { color: COLORS.red },
  notice: { backgroundColor: COLORS.paleBlue, borderLeftWidth: 3, borderLeftColor: COLORS.blue, borderRadius: 10, padding: 16, marginTop: 16 },
  noticeTitle: { color: COLORS.blue, fontSize: 12, fontWeight: '800', marginBottom: 5 },
  noticeText: { color: COLORS.muted, fontSize: 11, lineHeight: 17 },
  adminGrid: { flexDirection: 'row', flexWrap: 'wrap', gap: 14 },
  adminCard: { flexGrow: 1, flexShrink: 1, flexBasis: tablet ? 280 : 340, maxWidth: 520 },
  adminCardHead: { flexDirection: 'row', alignItems: 'center', gap: 10, marginBottom: 14 },
  avatar: { width: 42, height: 42, borderRadius: 13, backgroundColor: COLORS.paleBlue, alignItems: 'center', justifyContent: 'center' },
  avatarLarge: { width: 68, height: 68, borderRadius: 21, backgroundColor: COLORS.paleBlue, alignItems: 'center', justifyContent: 'center', marginBottom: 12 },
  avatarText: { color: COLORS.blue, fontSize: 14, fontWeight: '800' },
  cardTitle: { color: COLORS.ink, fontSize: 14, fontWeight: '700' },
  cardSub: { color: COLORS.muted, fontSize: 10, marginTop: 4 },
  contactText: { color: COLORS.muted, fontSize: 11, marginBottom: 6 },
  detailStrip: { flexDirection: 'row', justifyContent: 'space-between', alignItems: 'center', borderTopWidth: 1, borderBottomWidth: 1, borderColor: COLORS.line, marginTop: 14, paddingVertical: 11 },
  detailLabel: { color: COLORS.muted, fontSize: 9, fontWeight: '800', letterSpacing: 0.6 },
  teamLabel: { color: COLORS.muted, fontSize: 8, fontWeight: '800', letterSpacing: 0.7, marginTop: 13, marginBottom: 5 },
  teamNames: { color: COLORS.ink, fontSize: 10, lineHeight: 16 },
  rowActions: { flexDirection: 'row', alignItems: 'center', flexWrap: 'wrap', marginTop: 15, gap: 6 },
  bodyText: { color: COLORS.ink, fontSize: 12, lineHeight: 18, marginTop: 6 },
  searchInput: { height: 44, backgroundColor: COLORS.white, borderWidth: 1, borderColor: COLORS.line, borderRadius: 10, paddingHorizontal: 14, marginBottom: 16, color: COLORS.ink, fontSize: 12 },
  reportControls: { flexDirection: 'row', flexWrap: 'wrap', alignItems: 'flex-end', gap: 12, overflow: 'visible' },
  reportControlsRaised: { zIndex: 50, overflow: 'visible' },
  reportEmployeeField: { flex: 1, minWidth: 240, position: 'relative', zIndex: 60, overflow: 'visible' },
  reportPeriodPicker: { flexDirection: 'row', flex: 1, minWidth: 240, gap: 10 },
  reportPeriodField: { flex: 1, minWidth: 110 },
  reportPeriodOptions: { maxHeight: 220, marginTop: 4, backgroundColor: COLORS.white, borderWidth: 1, borderColor: COLORS.line, borderRadius: 8, overflow: 'hidden' },
  selectControl: { minHeight: 46, flexDirection: 'row', alignItems: 'center', justifyContent: 'space-between', gap: 10, paddingHorizontal: 13, backgroundColor: COLORS.white, borderWidth: 1, borderColor: COLORS.line, borderRadius: 8 },
  selectControlText: { flex: 1, color: COLORS.ink, fontSize: 13 },
  selectControlArrow: { color: COLORS.muted, fontSize: 17 },
  selectOptions: { position: 'absolute', top: '100%', marginTop: 4, left: 0, right: 0, maxHeight: 280, backgroundColor: COLORS.white, borderWidth: 1, borderColor: COLORS.line, borderRadius: 8, zIndex: 100, shadowColor: '#172B4D', shadowOpacity: 0.16, shadowRadius: 14, shadowOffset: { width: 0, height: 6 }, elevation: 16 },
  selectOption: { minHeight: 46, flexDirection: 'row', alignItems: 'center', justifyContent: 'space-between', gap: 10, paddingVertical: 10, paddingHorizontal: 14, borderBottomWidth: 1, borderColor: COLORS.line, backgroundColor: COLORS.white },
  selectOptionActive: { backgroundColor: COLORS.paleYellow, borderLeftWidth: 3, borderLeftColor: COLORS.yellow },
  selectOptionText: { flex: 1, color: COLORS.ink, fontSize: 13, lineHeight: 18 },
  selectOptionTextActive: { color: COLORS.ink, fontWeight: '700' },
  caption: { color: COLORS.muted, fontSize: 10, lineHeight: 16, marginTop: 13 },
  empty: { padding: 28, alignItems: 'center', gap: 10 },
  emptyIconWrap: { width: 42, height: 42, borderRadius: 21, backgroundColor: COLORS.paleBlue, borderWidth: 1, borderColor: COLORS.line, alignItems: 'center', justifyContent: 'center' },
  emptyIcon: { color: COLORS.blue, fontSize: 18, fontWeight: '700' },
  emptyText: { color: COLORS.muted, fontSize: 12, fontWeight: '600', textAlign: 'center' },
  progressWrap: { marginBottom: 14 },
  progressHeader: { flexDirection: 'row', justifyContent: 'space-between', alignItems: 'center', marginBottom: 6 },
  progressLabel: { color: COLORS.muted, fontSize: 11, fontWeight: '700' },
  progressPercent: { color: COLORS.ink, fontSize: 11, fontWeight: '800' },
  progressTrack: { height: 7, borderRadius: 4, backgroundColor: isDark ? '#16284A' : '#E2E8F0', overflow: 'hidden' },
  progressFill: { height: '100%', borderRadius: 4 },
  progressFill_blue: { backgroundColor: COLORS.blue },
  progressFill_green: { backgroundColor: COLORS.green },
  progressFill_amber: { backgroundColor: COLORS.amber },
  toastHost: { position: 'absolute', top: 18, right: 20, left: 20, zIndex: 200, alignItems: 'flex-end' },
  toastCard: { width: '100%', maxWidth: 400, flexDirection: 'row', alignItems: 'center', gap: 11, padding: 13, borderRadius: 12, backgroundColor: COLORS.white, borderWidth: 1, borderColor: COLORS.line, shadowColor: '#000', shadowOpacity: isDark ? 0.4 : 0.14, shadowRadius: 18, shadowOffset: { width: 0, height: 8 }, elevation: 12 },
  toastCard_success: { borderLeftWidth: 4, borderLeftColor: COLORS.green },
  toastCard_warning: { borderLeftWidth: 4, borderLeftColor: COLORS.amber },
  toastCard_error: { borderLeftWidth: 4, borderLeftColor: COLORS.red },
  toastCard_information: { borderLeftWidth: 4, borderLeftColor: COLORS.blue },
  toastBadge: { width: 28, height: 28, borderRadius: 14, alignItems: 'center', justifyContent: 'center' },
  toastBadge_success: { backgroundColor: COLORS.paleGreen },
  toastBadge_warning: { backgroundColor: COLORS.paleAmber },
  toastBadge_error: { backgroundColor: COLORS.paleRed },
  toastBadge_information: { backgroundColor: COLORS.paleBlue },
  toastBadgeText: { fontSize: 13, fontWeight: '800' },
  toastBadgeText_success: { color: COLORS.greenText },
  toastBadgeText_warning: { color: COLORS.amber },
  toastBadgeText_error: { color: COLORS.red },
  toastBadgeText_information: { color: COLORS.blue },
  toastBody: { flex: 1 },
  toastTitle: { color: COLORS.ink, fontSize: 12, fontWeight: '800' },
  toastMessage: { color: COLORS.muted, fontSize: 11, lineHeight: 16, marginTop: 2 },
  toastClose: { padding: 4 },
  toastCloseText: { color: COLORS.muted, fontSize: 13, fontWeight: '700' },
  adminSalaryRow: { minHeight: 58, flexDirection: 'row', alignItems: 'center', borderBottomWidth: 1, borderColor: COLORS.line, gap: 14 },
  adminSalaryRowWrap: { flexWrap: 'wrap', paddingVertical: 8 },
  adminSalaryActions: { flexDirection: 'row', flexWrap: 'wrap', alignItems: 'center', gap: 5 },
  calculatedNet: { color: COLORS.blue, fontSize: 13, fontWeight: '800', marginVertical: 12, backgroundColor: COLORS.paleBlue, padding: 12, borderRadius: 9 },
  profileCard: { backgroundColor: COLORS.white, borderWidth: 1, borderColor: COLORS.line, borderRadius: 14, alignItems: 'center', padding: 32, maxWidth: 520, shadowColor: '#14233B', shadowOpacity: 0.04, shadowRadius: 12, shadowOffset: { width: 0, height: 4 }, elevation: 1 },
  profileName: { color: COLORS.ink, fontSize: 19, fontWeight: '800' },
  profileDetails: { borderTopWidth: 1, borderColor: COLORS.line, marginTop: 20, paddingTop: 15, width: '100%', gap: 6 },
  auditLine: { flexDirection: 'row', gap: 12, paddingVertical: 15, borderBottomWidth: 1, borderBottomColor: COLORS.line },
  auditDot: { width: 8, height: 8, borderRadius: 4, backgroundColor: COLORS.blue, marginTop: 4 },
  auditMessage: { color: COLORS.ink, fontSize: 11, fontWeight: '600', lineHeight: 16 },
  auditMeta: { color: COLORS.muted, fontSize: 9, marginTop: 4 },
  footerText: { color: COLORS.muted, fontSize: 8, letterSpacing: 1, marginTop: 24, marginBottom: 8 },
  modalBackdrop: { flex: 1, backgroundColor: 'rgba(17,29,49,0.54)', justifyContent: 'center', alignItems: 'center', padding: narrow ? 8 : 16 },
  modalCard: { width: '100%', maxWidth: 540, maxHeight: narrow ? '95%' : '91%', backgroundColor: COLORS.white, borderRadius: 16, padding: narrow ? 16 : 24, shadowColor: '#14233B', shadowOpacity: 0.18, shadowRadius: 26, shadowOffset: { width: 0, height: 12 }, elevation: 8 },
  modalHead: { flexDirection: 'row', justifyContent: 'space-between', alignItems: 'center', gap: 10, marginBottom: narrow ? 14 : 20, paddingBottom: 13, borderBottomWidth: 1, borderColor: COLORS.line },
  modalTitle: { flex: 1, color: COLORS.ink, fontSize: narrow ? 16 : 18, fontWeight: '800' },
  feedbackCard: { width: '100%', maxWidth: 460, backgroundColor: COLORS.white, borderRadius: 16, padding: narrow ? 16 : 24, shadowColor: '#14233B', shadowOpacity: 0.2, shadowRadius: 26, shadowOffset: { width: 0, height: 12 }, elevation: 9 },
  feedbackHead: { flexDirection: 'row', alignItems: 'center', gap: 13, marginBottom: 15 },
  feedbackHeading: { flex: 1 },
  feedbackIcon: { width: 40, height: 40, borderRadius: 14, alignItems: 'center', justifyContent: 'center' },
  feedbackIcon_success: { backgroundColor: COLORS.paleGreen },
  feedbackIcon_warning: { backgroundColor: COLORS.paleAmber },
  feedbackIcon_error: { backgroundColor: COLORS.paleRed },
  feedbackIcon_information: { backgroundColor: COLORS.paleBlue },
  feedbackIcon_confirmation: { backgroundColor: COLORS.paleYellow },
  feedbackIconText: { fontSize: 19, fontWeight: '800' },
  feedbackIconText_success: { color: COLORS.greenText },
  feedbackIconText_warning: { color: COLORS.amber },
  feedbackIconText_error: { color: COLORS.red },
  feedbackIconText_information: { color: COLORS.blue },
  feedbackIconText_confirmation: { color: COLORS.blue },
  feedbackTitle: { color: COLORS.ink, fontSize: 17, fontWeight: '800' },
  feedbackType: { color: COLORS.muted, fontSize: 8, fontWeight: '800', letterSpacing: 1, marginTop: 4 },
  feedbackMessage: { color: COLORS.ink, fontSize: 13, lineHeight: 20 },
  feedbackActions: { flexDirection: 'row', justifyContent: 'flex-end', flexWrap: 'wrap', gap: 8, marginTop: 21 },
  closeText: { color: COLORS.muted, fontSize: 18, paddingHorizontal: 5 },
  checkRow: { minHeight: 38, flexDirection: 'row', alignItems: 'center', gap: 9, borderBottomWidth: 1, borderColor: COLORS.line },
  checkBox: { width: 17, height: 17, borderWidth: 1, borderColor: isDark ? '#475569' : '#C7D0DE', borderRadius: 4, textAlign: 'center', color: '#FFFFFF', fontSize: 11, overflow: 'hidden' },
  checkBoxOn: { backgroundColor: COLORS.blue, borderColor: COLORS.blue },
  checkLabel: { color: COLORS.ink, fontSize: 11 },
  disabledText: { color: COLORS.muted },
  choiceRow: { flexDirection: 'row', flexWrap: 'wrap', gap: 8, marginVertical: 11 },
  choice: { paddingVertical: 9, paddingHorizontal: 12, borderRadius: 8, borderWidth: 1, borderColor: COLORS.line, backgroundColor: COLORS.white },
  choiceActive: { backgroundColor: COLORS.paleYellow, borderColor: COLORS.yellow },
  choiceText: { color: COLORS.muted, fontSize: 10, fontWeight: '600' },
  choiceTextActive: { color: COLORS.ink },
  calendarHeader: { flexDirection: 'row', alignItems: 'center', justifyContent: 'space-between', marginTop: 12, marginBottom: 8 },
  calendarMonth: { color: COLORS.ink, fontSize: 14, fontWeight: '700' },
  calendarWeek: { flexDirection: 'row' },
  calendarWeekday: { flex: 1, textAlign: 'center', color: COLORS.muted, fontSize: 9, fontWeight: '700', paddingVertical: 6 },
  calendarDay: { flex: 1, minHeight: 76, borderWidth: 1, borderColor: COLORS.line, padding: 3, backgroundColor: COLORS.white },
  calendarBlank: { backgroundColor: COLORS.surfaceAlt },
  calendarHoliday: { backgroundColor: COLORS.paleYellow },
  calendarPublicEvent: { backgroundColor: COLORS.paleBlue },
  calendarSelected: { backgroundColor: COLORS.paleYellow, borderColor: COLORS.yellow, borderWidth: 2 },
  calendarDayNumber: { color: COLORS.ink, fontSize: 10, fontWeight: '800', marginBottom: 2 },
  calendarHolidayText: { color: COLORS.amber, fontSize: 7, lineHeight: 9, fontWeight: '700' },
  calendarEventText: { color: COLORS.blue, fontSize: 7, lineHeight: 9, fontWeight: '700' },
  calendarStatusText: { color: COLORS.greenText, fontSize: 7, lineHeight: 9, fontWeight: '700' },
  calendarLeaveText: { color: COLORS.red, fontSize: 7, lineHeight: 9, fontWeight: '700' },
  calendarNoRecord: { color: COLORS.muted, fontSize: 7, lineHeight: 9 },
  calendarLegend: { flexDirection: 'row', flexWrap: 'wrap', gap: 10, marginTop: 9 },
  calendarLegendText: { color: COLORS.muted, fontSize: 9 },
  holidayRow: { flexDirection: 'row', alignItems: 'center', justifyContent: 'space-between', gap: 8, borderTopWidth: 1, borderColor: COLORS.line, paddingVertical: 6 },
  holidayTextDark: { color: COLORS.ink },
  detailBlock: { borderBottomWidth: 1, borderColor: COLORS.line, paddingBottom: 13, marginBottom: 13 },
  dobCalendarCard: { marginTop: -6, marginBottom: 14, padding: 12, borderRadius: 10, borderWidth: 1, borderColor: COLORS.line, backgroundColor: COLORS.surfaceAlt },
  dobCalendarHeader: { flexDirection: 'row', alignItems: 'center', justifyContent: 'space-between', marginBottom: 8 },
  dobYearToggle: { flexDirection: 'row', alignItems: 'center', gap: 6, paddingVertical: 4, paddingHorizontal: 10, borderRadius: 6, backgroundColor: COLORS.paleBlue },
  dobCalendarTitle: { color: COLORS.ink, fontSize: 13, fontWeight: '700' },
  dobYearToggleHint: { color: COLORS.blue, fontSize: 11, fontWeight: '700' },
  dobYearScroll: { maxHeight: 190 },
  dobYearGrid: { flexDirection: 'row', flexWrap: 'wrap', gap: 6, paddingVertical: 4 },
  dobYearCell: { width: '23%', paddingVertical: 8, borderRadius: 6, borderWidth: 1, borderColor: COLORS.line, backgroundColor: COLORS.white, alignItems: 'center' },
  dobYearCellActive: { backgroundColor: COLORS.blue, borderColor: COLORS.blue },
  dobYearText: { color: COLORS.ink, fontSize: 12, fontWeight: '600' },
  dobYearTextActive: { color: '#FFFFFF' },
  dobDayBlank: { flex: 1, height: 34 },
  dobDayCell: { flex: 1, height: 34, alignItems: 'center', justifyContent: 'center', borderRadius: 6, margin: 1 },
  dobDaySelected: { backgroundColor: COLORS.blue },
  dobDayDisabled: { opacity: 0.35 },
  dobDayText: { color: COLORS.ink, fontSize: 12, fontWeight: '600' },
  dobDayTextSelected: { color: '#FFFFFF', fontWeight: '700' },
  dobDayTextDisabled: { color: COLORS.muted },
  paymentForm: { marginTop: 4 },
  neftAutofillBox: { backgroundColor: COLORS.surfaceAlt, borderWidth: 1, borderColor: COLORS.line, borderRadius: 10, padding: 14, marginTop: 4, marginBottom: 14 },
  neftCardHeader: { flexDirection: 'row', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: 8, paddingBottom: 10, marginBottom: 6, borderBottomWidth: 1, borderColor: COLORS.line },
  neftAutofillLabel: { color: COLORS.ink, fontSize: 13, fontWeight: '800' },
  neftEditBtn: { paddingVertical: 5, paddingHorizontal: 10, borderRadius: 6, backgroundColor: COLORS.paleBlue, borderWidth: 1, borderColor: isDark ? 'rgba(59, 130, 246, 0.35)' : '#C7D2FE' },
  neftEditBtnText: { color: COLORS.blue, fontSize: 11, fontWeight: '700' },
  neftDetailsList: { marginTop: 2 },
  neftDetailRow: { flexDirection: 'row', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 8, paddingVertical: 8, borderBottomWidth: 1, borderColor: COLORS.line },
  neftDetailRowLast: { borderBottomWidth: 0, paddingBottom: 2 },
  neftDetailLabel: { color: COLORS.muted, fontSize: 12, fontWeight: '700' },
  neftDetailValue: { color: COLORS.ink, fontSize: 12, fontWeight: '600' },
  neftEditFields: { marginTop: 8 },
  neftUtrWrap: { marginTop: 2 },
  selectedChipsWrap: { flexDirection: 'row', flexWrap: 'wrap', gap: 6, marginBottom: 8 },
  selectedChip: { flexDirection: 'row', alignItems: 'center', gap: 6, paddingVertical: 5, paddingHorizontal: 10, borderRadius: 16, backgroundColor: COLORS.paleBlue, borderWidth: 1, borderColor: isDark ? 'rgba(59, 130, 246, 0.35)' : '#C7D2FE' },
  selectedChipText: { color: COLORS.blue, fontSize: 12, fontWeight: '700' },
  selectedChipRemove: { paddingHorizontal: 2 },
  selectedChipRemoveText: { color: COLORS.blue, fontSize: 12, fontWeight: '800' },
  inlineDropdownPanel: { marginTop: 6, borderWidth: 1, borderColor: COLORS.line, borderRadius: 8, backgroundColor: COLORS.white, shadowColor: '#172B4D', shadowOpacity: 0.12, shadowRadius: 10, shadowOffset: { width: 0, height: 4 }, elevation: 6 },
  inlineDropdownSearch: { height: 42, paddingHorizontal: 12, borderBottomWidth: 1, borderColor: COLORS.line, color: COLORS.ink, fontSize: 13, backgroundColor: COLORS.surfaceAlt },
  inlineDropdownList: { maxHeight: 220 },
  inlineDropdownOptionDisabled: { opacity: 0.55, backgroundColor: COLORS.surfaceAlt },
  inlineDropdownCheck: { color: COLORS.muted, fontSize: 14, fontWeight: '800', width: 20, textAlign: 'center' },
  inlineDropdownCheckActive: { color: COLORS.blue },
});

export default App;
