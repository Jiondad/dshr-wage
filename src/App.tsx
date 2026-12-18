import React, { useState, useEffect, useRef, useMemo } from 'react';
import * as XLSX from 'xlsx';
import {
  Database,
  Upload,
  Download,
  Lock,
  Unlock,
  Plus,
  Trash2,
  RotateCcw,
  FileCode,
  AlertTriangle,
  Check,
  Search,
  Copy,
  X,
  ArrowRight,
  Calendar,
  ChevronLeft,
  ChevronRight,
  ChevronDown,
  Info,
  Award
} from 'lucide-react';

export type GradeType = 'S' | 'A' | 'B' | 'C' | 'D';
export type JobType = '사무직' | '생산직';

export interface EmployeeRow {
  id: number;
  no: number;
  empNo?: string;
  jobType: JobType;
  dept: string;
  name: string;
  rank: string;
  hireDate: string;
  promoDate?: string;
  isPromoted?: boolean;
  prevPromoDate?: string;
  serviceYears: number;
  grade: GradeType;
  overtimeHours: number;
  baseSalary: number;
  qualAllowance: number;
  otherAllowance: number;
  rate: number;
  step1Salary: number;
  confirmedSalary: number;
  isManual: boolean;
  visaType?: string;
}

function isForeignWorkerVisa(visaType?: string): boolean {
  if (!visaType) return false;
  const normalized = String(visaType).trim().toUpperCase().replace(/[\s-]/g, '');
  return normalized === 'E7' || normalized === 'E9';
}

export interface CalculatedEmployeeRow extends EmployeeRow {
  currentHourlyWage: number;
  currentOvertimePay: number;
  currentMonthlyPay: number;
  currentAnnualPay: number;
  baseRaiseAmount: number;
  appliedRate: number;
  nextHourlyWage: number;
  nextOvertimePay: number;
  nextMonthlyPay: number;
  nextAnnualPay: number;
  annualRaiseAmount: number;
  totalRaiseRate: number;
}

export interface YearDataset {
  year: number;
  locked: boolean;
  minHourlyWage: number;
  note?: string;
  bulkRate: number;
  promotedBulkRate?: number;
  gradeRates: Record<GradeType, number>;
  employees: EmployeeRow[];
}

const STANDARD_RANKS = ['사원', '주임', '대리', '과장', '차장', '부장', '조장', '반장', '직장', '실장', '이사'];

const GRADE_TEXT_COLOR_CLASS: Record<GradeType, string> = {
  S: 'text-blue-600',
  A: 'text-green-600',
  B: 'text-gray-900',
  C: 'text-amber-600',
  D: 'text-red-600'
};

export interface DbYearMeta {
  year: number;
  minWage: number;
  locked: boolean;
  updatedAt?: string;
  note?: string;
}

export interface SimulatorState {
  currentYear: number;
  years: Record<number, YearDataset>;
}

// ============================================================================
// [기본 Google Apps Script 웹 앱 URL 설정 영역]
// 아래 상수에 배포된 Apps Script 웹 앱 URL("https://script.google.com/macros/s/.../exec")을 입력해두면,
// 다른 PC나 자리에서 접속하더라도 별도 [DB 설정] 입력 없이 즉시 'DB 설정 · 연결됨' 상태로 시작하고
// 비밀번호(PIN) 인증 직후 해당 연도 데이터를 자동으로 불러옵니다.
// (우선순위: 브라우저 localStorage에 사용자가 직접 저장한 URL → 없으면 아래 DEFAULT_*_URL 자동 적용)
// ============================================================================
const DEFAULT_WAGE_DB_URL = ""; // 임금인상 시뮬레이터 DB 웹 앱 URL
const DEFAULT_EVAL_DB_URL = ""; // 인사평가 시스템 DB 웹 앱 URL

const STORAGE_KEY = 'DAESUNG_WAGE_SIMULATOR_V1';
const GAS_URL_KEY = 'DAESUNG_WAGE_GAS_URL';
const EVAL_GAS_URL_KEY = 'DAESUNG_WAGE_EVAL_GAS_URL';
const PIN_VERIFIED_SESSION_KEY = 'DAESUNG_WAGE_PIN_VERIFIED';
const HIDE_REF_COLS_KEY = 'DAESUNG_WAGE_HIDE_REF_COLS';

function getEffectiveWageDbUrl(): string {
  const saved = (localStorage.getItem(GAS_URL_KEY) || '').trim();
  return saved || DEFAULT_WAGE_DB_URL.trim();
}

function getEffectiveEvalDbUrl(): string {
  const saved = (localStorage.getItem(EVAL_GAS_URL_KEY) || '').trim();
  return saved || DEFAULT_EVAL_DB_URL.trim();
}

function normalizeEmpNo(val: unknown): string {
  if (val === null || val === undefined) return '';
  const raw = String(val).trim();
  if (!raw) return '';
  const digitsOnly = raw.replace(/[^0-9]/g, '');
  if (digitsOnly && digitsOnly === raw) {
    return digitsOnly.padStart(6, '0');
  }
  return raw.padStart(6, '0');
}

function normalizeEvalGrade(val: unknown): GradeType | null {
  if (val === null || val === undefined) return null;
  const cleaned = String(val).trim().toUpperCase().replace(/등급|\s+/g, '');
  if (['S', 'A', 'B', 'C', 'D'].includes(cleaned)) {
    return cleaned as GradeType;
  }
  const firstChar = cleaned.charAt(0);
  if (['S', 'A', 'B', 'C', 'D'].includes(firstChar) && cleaned.length <= 2) {
    return firstChar as GradeType;
  }
  return null;
}

interface ParsedEvalPayload {
  isOk: boolean;
  annualEvaluations: Record<string, unknown>[];
  employeeSnapshots: Record<string, unknown>[];
}

function extractEvalPayload(json: unknown): ParsedEvalPayload {
  const obj = (json && typeof json === 'object' ? json : {}) as Record<string, unknown>;
  const root =
    obj.data && typeof obj.data === 'object' && !Array.isArray(obj.data)
      ? (obj.data as Record<string, unknown>)
      : obj;
  const tables =
    obj.tables && typeof obj.tables === 'object' ? (obj.tables as Record<string, unknown>) : {};
  const sheets =
    obj.sheets && typeof obj.sheets === 'object' ? (obj.sheets as Record<string, unknown>) : {};

  const annualEvaluations = (
    (Array.isArray(obj.annual_evaluations) && obj.annual_evaluations) ||
    (Array.isArray(root.annual_evaluations) && root.annual_evaluations) ||
    (Array.isArray(tables.annual_evaluations) && tables.annual_evaluations) ||
    (Array.isArray(sheets.annual_evaluations) && sheets.annual_evaluations) ||
    (Array.isArray(obj.annualEvaluations) && obj.annualEvaluations) ||
    (Array.isArray(root.annualEvaluations) && root.annualEvaluations) ||
    (Array.isArray(obj.evaluations) && obj.evaluations) ||
    (Array.isArray(root.evaluations) && root.evaluations) ||
    []
  ) as Record<string, unknown>[];

  const employeeSnapshots = (
    (Array.isArray(obj.employee_snapshots) && obj.employee_snapshots) ||
    (Array.isArray(root.employee_snapshots) && root.employee_snapshots) ||
    (Array.isArray(tables.employee_snapshots) && tables.employee_snapshots) ||
    (Array.isArray(sheets.employee_snapshots) && sheets.employee_snapshots) ||
    (Array.isArray(obj.employeeSnapshots) && obj.employeeSnapshots) ||
    (Array.isArray(root.employeeSnapshots) && root.employeeSnapshots) ||
    (Array.isArray(obj.employees) && obj.employees) ||
    (Array.isArray(root.employees) && root.employees) ||
    []
  ) as Record<string, unknown>[];

  const isOk = Boolean(
    obj.ok === true ||
      obj.status === 'success' ||
      root.ok === true ||
      Array.isArray(obj.annual_evaluations) ||
      Array.isArray(root.annual_evaluations) ||
      Array.isArray(tables.annual_evaluations) ||
      Array.isArray(sheets.annual_evaluations)
  );

  return { isOk, annualEvaluations, employeeSnapshots };
}

function getTodayDateString(): string {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

function formatDateToKstYmd(dt: Date): string {
  try {
    const parts = new Intl.DateTimeFormat('en-CA', {
      timeZone: 'Asia/Seoul',
      year: 'numeric',
      month: '2-digit',
      day: '2-digit'
    }).formatToParts(dt);
    const y = parts.find(p => p.type === 'year')?.value;
    const m = parts.find(p => p.type === 'month')?.value;
    const d = parts.find(p => p.type === 'day')?.value;
    if (y && m && d) return `${y}-${m}-${d}`;
  } catch {
    // Fallback to UTC+9 manual offset
  }
  const kst = new Date(dt.getTime() + 9 * 60 * 60 * 1000);
  const y = kst.getUTCFullYear();
  const m = String(kst.getUTCMonth() + 1).padStart(2, '0');
  const d = String(kst.getUTCDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

function normalizeDateString(val: unknown): string {
  if (val === null || val === undefined || val === '') return '';
  if (val instanceof Date) {
    return !isNaN(val.getTime()) ? formatDateToKstYmd(val) : '';
  }
  if (typeof val === 'number' && val > 10000 && val < 90000) {
    // Excel serial date -> YYYY-MM-DD
    const utcMs = Math.round((val - 25569) * 86400 * 1000);
    const dt = new Date(utcMs);
    const y = dt.getUTCFullYear();
    const m = String(dt.getUTCMonth() + 1).padStart(2, '0');
    const d = String(dt.getUTCDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }
  const str = String(val).trim();
  if (!str) return '';

  // 1. 이미 YYYY-MM-DD 형태인 경우 그대로 반환
  if (/^\d{4}-\d{2}-\d{2}$/.test(str)) {
    return str;
  }

  // 2. YYYY.M.D, YYYY/MM/DD, YYYY-M-D 등 단순 연월일 문자열
  const ymdMatch = str.match(/^(\d{4})\s*[./-]\s*(\d{1,2})\s*[./-]\s*(\d{1,2})\.?$/);
  if (ymdMatch) {
    const [, y, m, d] = ymdMatch;
    return `${y}-${m.padStart(2, '0')}-${d.padStart(2, '0')}`;
  }

  // 3. 8자리 숫자 (YYYYMMDD)
  if (/^\d{8}$/.test(str)) {
    return `${str.slice(0, 4)}-${str.slice(4, 6)}-${str.slice(6, 8)}`;
  }

  // 4. Google Sheets Date 문자열("Fri Feb 13 2026 00:00:00 GMT+0900...") 또는 ISO 문자열("2026-02-12T15:00:00.000Z")
  const cleanedForParse = str.replace(/\s*\([^)]*\)\s*$/, '');
  const parsed = new Date(cleanedForParse);
  if (!isNaN(parsed.getTime())) {
    return formatDateToKstYmd(parsed);
  }
  const parsedRaw = new Date(str);
  if (!isNaN(parsedRaw.getTime())) {
    return formatDateToKstYmd(parsedRaw);
  }

  return str.replace(/[./]/g, '-').slice(0, 10);
}

export function getInitialSampleEmployees(): EmployeeRow[] {
  const raw: Omit<EmployeeRow, 'step1Salary' | 'confirmedSalary' | 'isManual'>[] = [
    { id: 1, no: 1, jobType: '사무직', dept: '관리팀', name: '김태호', rank: '부장', hireDate: '2012-03-02', promoDate: '2023-01-01', serviceYears: 15, grade: 'A', overtimeHours: 40, baseSalary: 4250000, qualAllowance: 150000, otherAllowance: 200000, rate: 4.0 },
    { id: 2, no: 2, jobType: '사무직', dept: '관리팀', name: '박지연', rank: '과장', hireDate: '2017-05-15', promoDate: '2024-01-01', serviceYears: 10, grade: 'S', overtimeHours: 40, baseSalary: 3320000, qualAllowance: 100000, otherAllowance: 100000, rate: 5.0 },
    { id: 3, no: 3, jobType: '사무직', dept: '영업팀', name: '이승훈', rank: '차장', hireDate: '2014-09-01', promoDate: '2022-01-01', serviceYears: 13, grade: 'B', overtimeHours: 40, baseSalary: 3780000, qualAllowance: 100000, otherAllowance: 150000, rate: 3.0 },
    { id: 4, no: 4, jobType: '사무직', dept: '영업팀', name: '최수진', rank: '대리', hireDate: '2021-02-01', promoDate: '2024-03-01', serviceYears: 6, grade: 'A', overtimeHours: 40, baseSalary: 2680000, qualAllowance: 50000, otherAllowance: 80000, rate: 4.0 },
    { id: 5, no: 5, jobType: '사무직', dept: '구매팀', name: '정민규', rank: '사원', hireDate: '2024-01-10', promoDate: '2024-01-10', serviceYears: 3, grade: 'B', overtimeHours: 0, baseSalary: 2180000, qualAllowance: 0, otherAllowance: 50000, rate: 3.0 },
    { id: 6, no: 6, jobType: '생산직', dept: '생산1팀', name: '강동원', rank: '반장', hireDate: '2010-07-12', promoDate: '2021-01-01', serviceYears: 17, grade: 'S', overtimeHours: 52, baseSalary: 3560000, qualAllowance: 150000, otherAllowance: 150000, rate: 5.0 },
    { id: 7, no: 7, jobType: '생산직', dept: '생산1팀', name: '윤상현', rank: '조장', hireDate: '2016-11-20', promoDate: '2023-07-01', serviceYears: 11, grade: 'B', overtimeHours: 52, baseSalary: 2940000, qualAllowance: 100000, otherAllowance: 100000, rate: 3.0 },
    { id: 8, no: 8, jobType: '생산직', dept: '생산1팀', name: '장기용', rank: '사원', hireDate: '2023-04-03', promoDate: '2023-04-03', serviceYears: 4, grade: 'C', overtimeHours: 50, baseSalary: 2190000, qualAllowance: 0, otherAllowance: 50000, rate: 2.0 },
    { id: 9, no: 9, jobType: '생산직', dept: '생산2팀', name: '한석규', rank: '조장', hireDate: '2015-08-17', promoDate: '2022-07-01', serviceYears: 12, grade: 'A', overtimeHours: 50, baseSalary: 3120000, qualAllowance: 120000, otherAllowance: 100000, rate: 4.0 },
    { id: 10, no: 10, jobType: '생산직', dept: '품질관리팀', name: '오민석', rank: '대리', hireDate: '2019-06-01', promoDate: '2023-01-01', serviceYears: 8, grade: 'B', overtimeHours: 50, baseSalary: 2750000, qualAllowance: 100000, otherAllowance: 80000, rate: 3.0 }
  ];

  return raw.map(emp => {
    const raiseAmt = Math.floor(emp.baseSalary * (emp.rate / 100));
    const step1Salary = emp.baseSalary + raiseAmt;
    return {
      ...emp,
      hireDate: normalizeDateString(emp.hireDate),
      promoDate: normalizeDateString(emp.promoDate),
      step1Salary,
      confirmedSalary: step1Salary,
      isManual: false
    };
  });
}

export function calculateEmployeeRow(emp: EmployeeRow): CalculatedEmployeeRow {
  const baseSalary = Math.floor(Number(emp.baseSalary) || 0);
  const qualAllowance = Math.floor(Number(emp.qualAllowance) || 0);
  const otherAllowance = Math.floor(Number(emp.otherAllowance) || 0);
  const overtimeHours = Number(emp.overtimeHours) || 0;

  // 1. 현행(기초) 급여 계산 (원 단위 절사 Math.floor)
  const currentHourlyWage = Math.floor((baseSalary + qualAllowance) / 209);
  const currentOvertimePay = Math.floor(currentHourlyWage * 1.5 * overtimeHours);
  const currentMonthlyPay = baseSalary + qualAllowance + otherAllowance + currentOvertimePay;
  const currentAnnualPay = currentMonthlyPay * 12;

  // 2. 확정 기본급 및 양방향 역산
  const confirmedSalary = Math.floor(Number(emp.confirmedSalary) || baseSalary);
  const step1Salary = Math.floor(Number(emp.step1Salary) || confirmedSalary);
  const baseRaiseAmount = confirmedSalary - baseSalary;
  const appliedRate = baseSalary > 0 ? ((confirmedSalary - baseSalary) / baseSalary) * 100 : 0;

  // 3. 차기 급여 계산
  const nextHourlyWage = Math.floor((confirmedSalary + qualAllowance) / 209);
  const nextOvertimePay = Math.floor(nextHourlyWage * 1.5 * overtimeHours);
  const nextMonthlyPay = confirmedSalary + qualAllowance + otherAllowance + nextOvertimePay;
  const nextAnnualPay = nextMonthlyPay * 12;

  const annualRaiseAmount = nextAnnualPay - currentAnnualPay;
  const totalRaiseRate = currentAnnualPay > 0 ? ((nextAnnualPay - currentAnnualPay) / currentAnnualPay) * 100 : 0;

  return {
    ...emp,
    baseSalary,
    qualAllowance,
    otherAllowance,
    overtimeHours,
    currentHourlyWage,
    currentOvertimePay,
    currentMonthlyPay,
    currentAnnualPay,
    step1Salary,
    confirmedSalary,
    baseRaiseAmount,
    appliedRate,
    nextHourlyWage,
    nextOvertimePay,
    nextMonthlyPay,
    nextAnnualPay,
    annualRaiseAmount,
    totalRaiseRate
  };
}

const GAS_SCRIPT_SAMPLE = `// Google Apps Script (Code.gs) API 연동 규격 요약:
// 0. GET  ?action=verifyPin&pin=1234  -> { status: "success", verified: true } ('설정' 탭 또는 ScriptProperties PIN 대조)
// 1. GET  ?action=listYears           -> { status: "success", years: [{ year, minWage, locked, updatedAt, note }] }
// 2. GET  ?action=getYear&year=2027   -> { status: "success", config: { year, minWage, locked, note }, employees: [...] }
// 3. POST (Content-Type: text/plain;charset=utf-8)
//    Body: { action: "saveYear" | "confirmAndRollover" | "unlockYear", year, minWage, locked, note, employees: [...] }`;

function buildGasUrl(baseUrl: string, params: Record<string, string | number>): string {
  const sep = baseUrl.includes('?') ? '&' : '?';
  const query = Object.entries(params)
    .map(([k, v]) => `${encodeURIComponent(k)}=${encodeURIComponent(String(v))}`)
    .join('&');
  return `${baseUrl}${sep}${query}`;
}

function parseDbLockedFlag(obj: Record<string, unknown> | null | undefined): boolean {
  if (!obj) return false;
  const raw = obj.locked ?? obj.confirmed ?? obj.isConfirmed ?? obj['확정여부'];
  if (typeof raw === 'boolean') return raw;
  if (typeof raw === 'number') return raw === 1;
  if (typeof raw === 'string') {
    const upper = raw.trim().toUpperCase();
    return upper === 'Y' || upper === 'TRUE' || upper === 'LOCKED' || upper === '1';
  }
  return false;
}

function mapDbEmployeeToLocal(raw: Record<string, unknown>, idx: number, targetYear?: number): EmployeeRow {
  const baseSalary = Math.floor(Number(raw.baseSalary) || 0);
  const qualAllowance = Math.floor(Number(raw.certAllowance ?? raw.qualAllowance) || 0);
  const otherAllowance = Math.floor(Number(raw.otherAllowance) || 0);
  const overtimeHours = Number(raw.overtimeHours) || 0;

  const rawGrade = String(raw.grade || 'B').trim().toUpperCase();
  const grade: GradeType = (['S', 'A', 'B', 'C', 'D'].includes(rawGrade) ? rawGrade : 'B') as GradeType;

  const rate = Number(raw.raiseRate ?? raw.rate) || 0;
  const raiseAmount =
    raw.raiseAmount !== undefined && raw.raiseAmount !== null && raw.raiseAmount !== ''
      ? Math.floor(Number(raw.raiseAmount) || 0)
      : Math.floor(baseSalary * (rate / 100));

  const nextBaseSalary =
    raw.nextBaseSalary !== undefined && raw.nextBaseSalary !== null && raw.nextBaseSalary !== ''
      ? Math.floor(Number(raw.nextBaseSalary) || 0)
      : raw.confirmedSalary !== undefined && raw.confirmedSalary !== null && raw.confirmedSalary !== ''
      ? Math.floor(Number(raw.confirmedSalary) || 0)
      : baseSalary + raiseAmount;

  const isManual = raw.isManual === true || raw.isManual === 'true' || raw.isManual === 'Y';
  const step1Salary = isManual ? baseSalary + Math.floor(baseSalary * (rate / 100)) : nextBaseSalary;

  const rawJob = String(raw.jobType || '생산직').trim();
  const jobType: JobType = rawJob === '사무직' ? '사무직' : '생산직';

  const hireDate = normalizeDateString(raw.hireDate ?? raw.hire_date ?? raw['최초입사일'] ?? raw['입사일']);
  const promoDate = normalizeDateString(raw.promoDate ?? raw.promo_date ?? raw['최근승진일'] ?? raw['승진일']);
  const inferredPromoted =
    raw.isPromoted !== undefined
      ? Boolean(raw.isPromoted)
      : Boolean(targetYear && promoDate === `${targetYear}-01-01`);

  let serviceYears = Number(raw.serviceYears) || 0;
  if (!serviceYears && hireDate) {
    const parsedYear = parseInt(hireDate.slice(0, 4), 10);
    if (!isNaN(parsedYear)) {
      serviceYears = Math.max(1, new Date().getFullYear() - parsedYear);
    }
  }

  const rawEmpNo = raw.emp_no ?? raw.empNo ?? raw.employee_no ?? '';
  const empNo = rawEmpNo ? normalizeEmpNo(rawEmpNo) : undefined;
  const rawVisaType = raw.visaType ?? raw.visa_type ?? raw['비자'] ?? raw['체류자격'] ?? '';
  const visaType = String(rawVisaType).trim().toUpperCase();

  return {
    id: Date.now() + idx + 1,
    no: Number(raw.no) || idx + 1,
    ...(empNo ? { empNo } : {}),
    jobType,
    dept: String(raw.team ?? raw.dept ?? '').trim(),
    name: String(raw.name || '').trim(),
    rank: String(raw.position ?? raw.rank ?? '').trim(),
    hireDate,
    promoDate,
    isPromoted: inferredPromoted,
    serviceYears: serviceYears || 1,
    grade,
    overtimeHours,
    baseSalary,
    qualAllowance,
    otherAllowance,
    rate,
    step1Salary,
    confirmedSalary: nextBaseSalary,
    isManual,
    ...(visaType ? { visaType } : {})
  };
}

function mapLocalEmployeeToDb(emp: EmployeeRow, idx: number) {
  const calc = calculateEmployeeRow(emp);
  return {
    no: Number(emp.no) || idx + 1,
    name: emp.name || '',
    position: emp.rank || '',
    team: emp.dept || '',
    jobType: emp.jobType || '생산직',
    hireDate: normalizeDateString(emp.hireDate),
    promoDate: normalizeDateString(emp.promoDate),
    baseSalary: calc.baseSalary,
    certAllowance: calc.qualAllowance,
    otherAllowance: calc.otherAllowance,
    overtimeHours: calc.overtimeHours,
    grade: emp.grade || 'B',
    raiseRate: Number(calc.appliedRate.toFixed(2)),
    raiseAmount: calc.baseRaiseAmount,
    nextBaseSalary: calc.confirmedSalary,
    isManual: Boolean(emp.isManual),
    ...(emp.visaType ? { visaType: emp.visaType } : {})
  };
}

export default function App() {
  const [state, setState] = useState<SimulatorState>(() => {
    try {
      const saved = localStorage.getItem(STORAGE_KEY);
      if (saved) {
        const parsed = JSON.parse(saved);
        if (parsed && parsed.years && Object.keys(parsed.years).length > 0) {
          const normalizedYears: Record<number, YearDataset> = {};
          Object.entries(parsed.years).forEach(([yKey, dsVal]) => {
            const ds = dsVal as YearDataset & Record<string, unknown>;
            normalizedYears[Number(yKey)] = {
              ...ds,
              locked: parseDbLockedFlag(ds),
              employees: Array.isArray(ds.employees)
                ? ds.employees.map(emp => ({
                    ...emp,
                    hireDate: normalizeDateString(emp.hireDate),
                    promoDate: normalizeDateString(emp.promoDate),
                    ...(emp.prevPromoDate !== undefined
                      ? { prevPromoDate: normalizeDateString(emp.prevPromoDate) }
                      : {})
                  }))
                : []
            };
          });
          return {
            ...parsed,
            years: normalizedYears
          };
        }
      }
    } catch (e) {
      console.error(e);
    }
    return {
      currentYear: 2027,
      years: {
        2027: {
          year: 2027,
          locked: false,
          minHourlyWage: 10700,
          bulkRate: 3.0,
          promotedBulkRate: 5.0,
          gradeRates: { S: 5.0, A: 4.0, B: 3.0, C: 2.0, D: 0.0 },
          employees: getInitialSampleEmployees()
        }
      }
    };
  });

  const [gasUrl, setGasUrl] = useState<string>(() => getEffectiveWageDbUrl());
  const [gasUrlDraft, setGasUrlDraft] = useState<string>(() => getEffectiveWageDbUrl());
  const [evalGasUrl, setEvalGasUrl] = useState<string>(() => getEffectiveEvalDbUrl());
  const [evalGasUrlDraft, setEvalGasUrlDraft] = useState<string>(() => getEffectiveEvalDbUrl());
  const [isTestingEvalUrl, setIsTestingEvalUrl] = useState<boolean>(false);
  const [isLoadingEvalGrades, setIsLoadingEvalGrades] = useState<boolean>(false);
  const [dbYearsMeta, setDbYearsMeta] = useState<Record<number, DbYearMeta>>({});
  const [isDbModalOpen, setIsDbModalOpen] = useState(false);
  const [confirmModal, setConfirmModal] = useState<'lock' | 'unlock' | null>(null);
  const [copiedScript, setCopiedScript] = useState(false);

  // Admin PIN Lock Screen state (verified status cached in sessionStorage until tab closes)
  const [isPinVerified, setIsPinVerified] = useState<boolean>(() => {
    try {
      return sessionStorage.getItem(PIN_VERIFIED_SESSION_KEY) === 'true';
    } catch {
      return false;
    }
  });
  const [pinInput, setPinInput] = useState<string>('');
  const [pinError, setPinError] = useState<string>('');
  const [isVerifyingPin, setIsVerifyingPin] = useState<boolean>(false);
  const [showPinUrlInput, setShowPinUrlInput] = useState<boolean>(false);
  const hasAutoLoadedDbRef = useRef<boolean>(false);

  // Filters & Selection
  const [filterJobType, setFilterJobType] = useState<string>('ALL');
  const [filterDept, setFilterDept] = useState<string>('ALL');
  const [filterName, setFilterName] = useState<string>('');
  const [filterMinWageOnly, setFilterMinWageOnly] = useState<boolean>(false);
  const [filterPromotedOnly, setFilterPromotedOnly] = useState<boolean>(false);
  const [foreignFilter, setForeignFilter] = useState<'all' | 'only' | 'exclude'>('all');
  const [hideRefColumns, setHideRefColumns] = useState<boolean>(() => {
    try {
      return localStorage.getItem(HIDE_REF_COLS_KEY) === 'true';
    } catch {
      return false;
    }
  });
  const [selectedIds, setSelectedIds] = useState<Set<number>>(new Set());
  const [selectedRowId, setSelectedRowId] = useState<number | null>(null);

  // Editing buffers for confirmedSalary & baseRaiseAmount continuous typing
  const [editingCell, setEditingCell] = useState<{ id: number; value: string } | null>(null);
  const [editingRaiseCell, setEditingRaiseCell] = useState<{ id: number; value: string } | null>(null);

  // Floating Toast notice (auto-fades after 2.5s, zero layout shift)
  const [toast, setToast] = useState<{ message: string; type: 'info' | 'success' | 'error'; visible: boolean } | null>(null);
  const toastTimerRef = useRef<number | null>(null);
  const toastCleanupRef = useRef<number | null>(null);

  // Calendar-style Year Picker Popover state
  const [isYearPickerOpen, setIsYearPickerOpen] = useState<boolean>(false);
  const [yearGridStart, setYearGridStart] = useState<number>(2024);
  const [pendingCreateYear, setPendingCreateYear] = useState<number | null>(null);
  const yearPickerRef = useRef<HTMLDivElement | null>(null);

  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const confirmedInputRefs = useRef<(HTMLInputElement | null)[]>([]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
    } catch (e) {
      console.error(e);
    }
  }, [state]);

  useEffect(() => {
    try {
      localStorage.setItem(HIDE_REF_COLS_KEY, hideRefColumns ? 'true' : 'false');
    } catch (e) {
      console.error(e);
    }
  }, [hideRefColumns]);

  // Close Year Picker on outside click or Escape
  useEffect(() => {
    if (!isYearPickerOpen) return;
    const handleClickOutside = (e: MouseEvent) => {
      if (yearPickerRef.current && !yearPickerRef.current.contains(e.target as Node)) {
        setIsYearPickerOpen(false);
        setPendingCreateYear(null);
      }
    };
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setIsYearPickerOpen(false);
        setPendingCreateYear(null);
      }
    };
    document.addEventListener('mousedown', handleClickOutside);
    document.addEventListener('keydown', handleKeyDown);
    return () => {
      document.removeEventListener('mousedown', handleClickOutside);
      document.removeEventListener('keydown', handleKeyDown);
    };
  }, [isYearPickerOpen]);

  useEffect(() => {
    return () => {
      if (toastTimerRef.current) window.clearTimeout(toastTimerRef.current);
      if (toastCleanupRef.current) window.clearTimeout(toastCleanupRef.current);
    };
  }, []);

  const dismissToast = () => {
    if (toastTimerRef.current) window.clearTimeout(toastTimerRef.current);
    if (toastCleanupRef.current) window.clearTimeout(toastCleanupRef.current);
    setToast(prev => (prev ? { ...prev, visible: false } : null));
    toastCleanupRef.current = window.setTimeout(() => {
      setToast(null);
    }, 220);
  };

  const showNotice = (message: string, type: 'info' | 'success' | 'error' = 'info', durationMs = 2500) => {
    if (toastTimerRef.current) window.clearTimeout(toastTimerRef.current);
    if (toastCleanupRef.current) window.clearTimeout(toastCleanupRef.current);
    setToast({ message, type, visible: true });
    toastTimerRef.current = window.setTimeout(() => {
      setToast(prev => (prev ? { ...prev, visible: false } : null));
      toastCleanupRef.current = window.setTimeout(() => {
        setToast(null);
      }, 220);
    }, durationMs);
  };

  const currentYearData: YearDataset = state.years[state.currentYear] || Object.values(state.years)[0];
  const targetYear = currentYearData.year;
  const baseYear = targetYear - 1;
  const isLocked = currentYearData.locked;

  const allCalculated = useMemo(() => {
    return currentYearData.employees.map(calculateEmployeeRow);
  }, [currentYearData.employees]);

  const deptList = useMemo(() => {
    return Array.from(new Set(currentYearData.employees.map(e => e.dept).filter(Boolean)));
  }, [currentYearData.employees]);

  const rankOptions = useMemo(() => {
    const set = new Set<string>(STANDARD_RANKS);
    currentYearData.employees.forEach(e => {
      if (e.rank) set.add(e.rank);
    });
    return Array.from(set);
  }, [currentYearData.employees]);

  const promotedCount = useMemo(() => {
    return currentYearData.employees.filter(e => Boolean(e.isPromoted)).length;
  }, [currentYearData.employees]);

  const filteredEmployees = useMemo(() => {
    const q = filterName.trim().toLowerCase();
    return allCalculated.filter(emp => {
      if (filterJobType !== 'ALL' && emp.jobType !== filterJobType) return false;
      if (filterDept !== 'ALL' && emp.dept !== filterDept) return false;
      if (q && !emp.name.toLowerCase().includes(q) && !emp.rank.toLowerCase().includes(q)) return false;
      if (filterMinWageOnly && emp.nextHourlyWage >= currentYearData.minHourlyWage) return false;
      if (filterPromotedOnly && !emp.isPromoted) return false;
      if (foreignFilter !== 'all') {
        const isForeign = isForeignWorkerVisa(emp.visaType);
        if (foreignFilter === 'only' && !isForeign) return false;
        if (foreignFilter === 'exclude' && isForeign) return false;
      }
      return true;
    });
  }, [allCalculated, filterJobType, filterDept, filterName, filterMinWageOnly, filterPromotedOnly, foreignFilter, currentYearData.minHourlyWage]);

  // Summary aggregations
  const summary = useMemo(() => {
    const list = filteredEmployees;
    const count = list.length;
    const sumBaseSalary = list.reduce((a, e) => a + e.baseSalary, 0);
    const sumQual = list.reduce((a, e) => a + e.qualAllowance, 0);
    const sumOther = list.reduce((a, e) => a + e.otherAllowance, 0);
    const avgCurHourly = count > 0 ? Math.floor(list.reduce((a, e) => a + e.currentHourlyWage, 0) / count) : 0;
    const sumCurOvertime = list.reduce((a, e) => a + e.currentOvertimePay, 0);
    const sumCurMonthly = list.reduce((a, e) => a + e.currentMonthlyPay, 0);
    const sumCurAnnual = list.reduce((a, e) => a + e.currentAnnualPay, 0);

    const sumStep1 = list.reduce((a, e) => a + e.step1Salary, 0);
    const sumConfirmed = list.reduce((a, e) => a + e.confirmedSalary, 0);
    const sumBaseRaise = list.reduce((a, e) => a + e.baseRaiseAmount, 0);
    const avgBaseRate = sumBaseSalary > 0 ? ((sumConfirmed - sumBaseSalary) / sumBaseSalary) * 100 : 0;

    const avgNextHourly = count > 0 ? Math.floor(list.reduce((a, e) => a + e.nextHourlyWage, 0) / count) : 0;
    const sumNextOvertime = list.reduce((a, e) => a + e.nextOvertimePay, 0);
    const sumNextMonthly = list.reduce((a, e) => a + e.nextMonthlyPay, 0);
    const sumNextAnnual = list.reduce((a, e) => a + e.nextAnnualPay, 0);
    const sumAnnualRaise = list.reduce((a, e) => a + e.annualRaiseAmount, 0);
    const avgTotalRate = sumCurAnnual > 0 ? ((sumNextAnnual - sumCurAnnual) / sumCurAnnual) * 100 : 0;

    const underMinWageCount = allCalculated.filter(e => e.nextHourlyWage < currentYearData.minHourlyWage).length;

    return {
      count,
      totalCount: allCalculated.length,
      sumBaseSalary,
      sumQual,
      sumOther,
      avgCurHourly,
      sumCurOvertime,
      sumCurMonthly,
      sumCurAnnual,
      sumStep1,
      sumConfirmed,
      sumBaseRaise,
      avgBaseRate,
      avgNextHourly,
      sumNextOvertime,
      sumNextMonthly,
      sumNextAnnual,
      sumAnnualRaise,
      avgTotalRate,
      underMinWageCount
    };
  }, [filteredEmployees, allCalculated, currentYearData.minHourlyWage]);

  const formatNum = (n: number) => Math.floor(Number(n) || 0).toLocaleString('ko-KR');

  const updateCurrentYearDataset = (updater: (prev: YearDataset) => YearDataset) => {
    setState(prev => ({
      ...prev,
      years: {
        ...prev.years,
        [prev.currentYear]: updater(prev.years[prev.currentYear])
      }
    }));
  };

  // --- Step 1: Bulk & Grade Rate Application ---
  const handleApplyStep1Bulk = () => {
    if (isLocked) {
      return showNotice('확정된 연도는 수정할 수 없습니다. 우측 [확정 해제] 버튼을 눌러 잠금을 해제하세요.', 'error');
    }
    const targetIds = new Set(filteredEmployees.map(e => e.id));
    const rate = Number(currentYearData.bulkRate) || 0;

    updateCurrentYearDataset(ds => ({
      ...ds,
      employees: ds.employees.map(emp => {
        if (!targetIds.has(emp.id)) return emp;
        const raiseAmt = Math.floor(emp.baseSalary * (rate / 100));
        const step1Salary = emp.baseSalary + raiseAmt;
        return {
          ...emp,
          rate,
          step1Salary,
          confirmedSalary: step1Salary,
          isManual: false
        };
      })
    }));
    showNotice(`1단계: 대상 인원(${targetIds.size}명)에게 일괄 인상률 ${rate.toFixed(1)}%를 적용하여 1차 산정 기본급을 계산했습니다.`, 'success');
  };

  const handleApplyStep1Grade = () => {
    if (isLocked) {
      return showNotice('확정된 연도는 수정할 수 없습니다. 우측 [확정 해제] 버튼을 눌러 잠금을 해제하세요.', 'error');
    }
    const targetIds = new Set(filteredEmployees.map(e => e.id));
    const rates = currentYearData.gradeRates;

    updateCurrentYearDataset(ds => ({
      ...ds,
      employees: ds.employees.map(emp => {
        if (!targetIds.has(emp.id)) return emp;
        const r = rates[emp.grade] ?? rates.B;
        const raiseAmt = Math.floor(emp.baseSalary * (r / 100));
        const step1Salary = emp.baseSalary + raiseAmt;
        return {
          ...emp,
          rate: r,
          step1Salary,
          confirmedSalary: step1Salary,
          isManual: false
        };
      })
    }));
    showNotice(
      `1단계: 평가등급별 차등 인상률(S:${rates.S}%, A:${rates.A}%, B:${rates.B}%, C:${rates.C}%, D:${rates.D}%)을 일괄 반영했습니다.`,
      'success'
    );
  };

  const handleApplyStep1Promoted = () => {
    if (isLocked) {
      return showNotice('확정된 연도는 수정할 수 없습니다. 우측 [확정 해제] 버튼을 눌러 잠금을 해제하세요.', 'error');
    }
    const promotedTargets = filteredEmployees.filter(e => Boolean(e.isPromoted));
    if (promotedTargets.length === 0) {
      return showNotice(
        promotedCount === 0
          ? '지정된 승진 대상자가 없습니다. 먼저 테이블에서 승진자를 지정해주세요.'
          : '현재 필터 조건에 해당하는 승진 대상자가 없습니다.',
        'error'
      );
    }
    const targetIds = new Set(promotedTargets.map(e => e.id));
    const rate = Number(currentYearData.promotedBulkRate ?? 5.0) || 0;

    updateCurrentYearDataset(ds => ({
      ...ds,
      employees: ds.employees.map(emp => {
        if (!targetIds.has(emp.id)) return emp;
        const raiseAmt = Math.floor(emp.baseSalary * (rate / 100));
        const step1Salary = emp.baseSalary + raiseAmt;
        return {
          ...emp,
          rate,
          step1Salary,
          confirmedSalary: step1Salary,
          isManual: false
        };
      })
    }));
    showNotice(
      `1단계: 승진 대상자(${targetIds.size}명)에게 별도 일괄 인상률 ${rate.toFixed(1)}%를 적용했습니다.`,
      'success'
    );
  };

  // --- Promotion Toggle (Single & Bulk) ---
  const handleTogglePromotion = (empId: number) => {
    if (isLocked) {
      return showNotice('확정된 연도는 수정할 수 없습니다. 우측 [확정 해제] 버튼을 눌러 잠금을 해제하세요.', 'error');
    }
    const promoJan1 = `${targetYear}-01-01`;
    let toggledName = '';
    let nextPromoted = false;

    updateCurrentYearDataset(ds => ({
      ...ds,
      employees: ds.employees.map(emp => {
        if (emp.id !== empId) return emp;
        toggledName = emp.name;
        if (!emp.isPromoted) {
          nextPromoted = true;
          return {
            ...emp,
            isPromoted: true,
            prevPromoDate: emp.promoDate || '',
            promoDate: promoJan1
          };
        } else {
          nextPromoted = false;
          const restored = emp.prevPromoDate !== undefined ? emp.prevPromoDate : (emp.promoDate || '');
          const { prevPromoDate: _unused, ...rest } = emp;
          void _unused;
          return {
            ...rest,
            isPromoted: false,
            promoDate: restored
          };
        }
      })
    }));

    if (toggledName) {
      showNotice(
        nextPromoted
          ? `${toggledName} 님을 ${promoJan1} 승진 대상자로 지정했습니다. 직급을 변경해 새 직급을 반영하세요.`
          : `${toggledName} 님의 승진 지정을 해제하고 이전 승진일로 복구했습니다.`,
        nextPromoted ? 'success' : 'info'
      );
    }
  };

  const handleBulkTogglePromotion = () => {
    if (isLocked) {
      return showNotice('확정된 연도는 수정할 수 없습니다. 우측 [확정 해제] 버튼을 눌러 잠금을 해제하세요.', 'error');
    }
    if (selectedIds.size === 0) {
      return showNotice('승진 지정/해제할 직원을 먼저 체크박스로 선택해주세요.', 'error');
    }
    const promoJan1 = `${targetYear}-01-01`;
    const selectedEmps = currentYearData.employees.filter(e => selectedIds.has(e.id));
    if (selectedEmps.length === 0) return;

    const allAlreadyPromoted = selectedEmps.every(e => Boolean(e.isPromoted));

    updateCurrentYearDataset(ds => ({
      ...ds,
      employees: ds.employees.map(emp => {
        if (!selectedIds.has(emp.id)) return emp;
        if (allAlreadyPromoted) {
          const restored = emp.prevPromoDate !== undefined ? emp.prevPromoDate : (emp.promoDate || '');
          const { prevPromoDate: _unused, ...rest } = emp;
          void _unused;
          return {
            ...rest,
            isPromoted: false,
            promoDate: restored
          };
        } else {
          if (emp.isPromoted) return emp;
          return {
            ...emp,
            isPromoted: true,
            prevPromoDate: emp.promoDate || '',
            promoDate: promoJan1
          };
        }
      })
    }));

    showNotice(
      allAlreadyPromoted
        ? `선택한 ${selectedEmps.length}명의 승진 지정을 해제하고 기존 승진일로 복구했습니다.`
        : `선택한 ${selectedEmps.length}명을 ${promoJan1} 승진 대상자로 일괄 지정했습니다.`,
      allAlreadyPromoted ? 'info' : 'success'
    );
  };

  // --- Step 2: Unit Rounding / Truncation ---
  const handleApplyStep2Unit = (unit: 1000 | 10000, mode: 'round' | 'floor') => {
    if (isLocked) {
      return showNotice('확정된 연도는 수정할 수 없습니다. 우측 [확정 해제] 버튼을 눌러 잠금을 해제하세요.', 'error');
    }
    const targetIds = new Set(filteredEmployees.map(e => e.id));

    updateCurrentYearDataset(ds => ({
      ...ds,
      employees: ds.employees.map(emp => {
        if (!targetIds.has(emp.id)) return emp;
        const source = emp.step1Salary || emp.confirmedSalary;
        const adjusted = mode === 'round'
          ? Math.round(source / unit) * unit
          : Math.floor(source / unit) * unit;
        return {
          ...emp,
          confirmedSalary: adjusted,
          isManual: false
        };
      })
    }));

    const unitLabel = unit === 1000 ? '천원' : '만원';
    const modeLabel = mode === 'round' ? '반올림' : '절사';
    showNotice(`2단계: 1차 산정 기본급을 [${unitLabel} 단위 ${modeLabel}]하여 확정 기본급 및 역산 인상률을 갱신했습니다.`, 'success');
  };

  // --- Individual Cell Edits & Bidirectional Reverse Calculation ---
  const commitConfirmedSalary = (empId: number, rawString: string) => {
    if (isLocked) return;
    const numeric = Math.floor(Number(rawString.replace(/[^0-9]/g, '')) || 0);
    updateCurrentYearDataset(ds => ({
      ...ds,
      employees: ds.employees.map(emp => {
        if (emp.id !== empId) return emp;
        return {
          ...emp,
          confirmedSalary: numeric,
          isManual: numeric !== emp.step1Salary
        };
      })
    }));
  };

  const handleConfirmedKeyDown = (e: React.KeyboardEvent<HTMLInputElement>, rowIndex: number, empId: number) => {
    if (e.key === 'Enter' || e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      e.preventDefault();
      if (editingCell && editingCell.id === empId) {
        commitConfirmedSalary(empId, editingCell.value);
      }
      setEditingCell(null);

      const nextIndex = e.key === 'ArrowUp' ? rowIndex - 1 : rowIndex + 1;
      const nextEmp = filteredEmployees[nextIndex];
      if (nextEmp) {
        setSelectedRowId(nextEmp.id);
      }
      const nextInput = confirmedInputRefs.current[nextIndex];
      if (nextInput) {
        nextInput.focus();
        nextInput.select();
      }
    }
  };

  const commitBaseRaiseAmount = (empId: number, raiseAmount: number) => {
    if (isLocked) return;
    const normalizedRaise = Math.trunc(Number(raiseAmount) || 0);
    updateCurrentYearDataset(ds => ({
      ...ds,
      employees: ds.employees.map(emp => {
        if (emp.id !== empId) return emp;
        const base = Math.floor(Number(emp.baseSalary) || 0);
        const nextConfirmed = Math.max(0, base + normalizedRaise);
        return {
          ...emp,
          confirmedSalary: nextConfirmed,
          isManual: true
        };
      })
    }));
  };

  const handleStepBaseRaise = (empId: number, delta: number, keepEditingFocus = false) => {
    if (isLocked) return;
    let nextRaiseSnapshot: number | null = null;
    updateCurrentYearDataset(ds => ({
      ...ds,
      employees: ds.employees.map(emp => {
        if (emp.id !== empId) return emp;
        const base = Math.floor(Number(emp.baseSalary) || 0);
        const currentConfirmed = Math.floor(Number(emp.confirmedSalary) || base);
        const currentRaise = currentConfirmed - base;
        const nextRaise = currentRaise + delta;
        const nextConfirmed = Math.max(0, base + nextRaise);
        nextRaiseSnapshot = nextConfirmed - base;
        return {
          ...emp,
          confirmedSalary: nextConfirmed,
          isManual: true
        };
      })
    }));
    if (keepEditingFocus && nextRaiseSnapshot !== null) {
      setEditingRaiseCell({ id: empId, value: String(nextRaiseSnapshot) });
    } else if (editingRaiseCell?.id === empId) {
      setEditingRaiseCell(null);
    }
  };

  const handleBaseRaiseKeyDown = (
    e: React.KeyboardEvent<HTMLInputElement>,
    empId: number,
    currentBaseRaise: number
  ) => {
    if (e.key === 'ArrowUp' || e.key === 'ArrowDown') {
      e.preventDefault();
      const delta = e.key === 'ArrowUp' ? 1000 : -1000;
      const baseVal =
        editingRaiseCell && editingRaiseCell.id === empId
          ? (() => {
              const cleaned = editingRaiseCell.value.replace(/[^0-9-]/g, '');
              return cleaned === '' || cleaned === '-' ? currentBaseRaise : Math.trunc(Number(cleaned) || 0);
            })()
          : currentBaseRaise;
      const nextRaise = baseVal + delta;
      commitBaseRaiseAmount(empId, nextRaise);
      setEditingRaiseCell({ id: empId, value: String(nextRaise) });
    } else if (e.key === 'Enter') {
      e.preventDefault();
      if (editingRaiseCell && editingRaiseCell.id === empId) {
        const cleaned = editingRaiseCell.value.replace(/[^0-9-]/g, '');
        const parsed = cleaned === '' || cleaned === '-' ? 0 : Math.trunc(Number(cleaned) || 0);
        commitBaseRaiseAmount(empId, parsed);
      }
      setEditingRaiseCell(null);
      e.currentTarget.blur();
    } else if (e.key === 'Escape') {
      e.preventDefault();
      setEditingRaiseCell(null);
      e.currentTarget.blur();
    }
  };

  const handleUpdateEmpField = <K extends keyof EmployeeRow>(empId: number, field: K, value: EmployeeRow[K]) => {
    if (isLocked) return;
    updateCurrentYearDataset(ds => ({
      ...ds,
      employees: ds.employees.map(emp => {
        if (emp.id !== empId) return emp;
        const updated = { ...emp, [field]: value };
        if (field === 'baseSalary') {
          const base = Math.floor(Number(value) || 0);
          const raiseAmt = Math.floor(base * ((emp.rate || 0) / 100));
          updated.step1Salary = base + raiseAmt;
          if (!emp.isManual) {
            updated.confirmedSalary = updated.step1Salary;
          }
        }
        return updated;
      })
    }));
  };

  // --- Rollover & Year Lock ---
  const createRolloverDataset = (fromDataset: YearDataset, nextYear: number): YearDataset => {
    const rolledEmployees: EmployeeRow[] = fromDataset.employees.map((emp, idx) => {
      const calc = calculateEmployeeRow(emp);
      const nextBase = calc.confirmedSalary;
      const { prevPromoDate: _unused, ...restEmp } = emp;
      void _unused;
      return {
        ...restEmp,
        no: idx + 1,
        isPromoted: false,
        serviceYears: (Number(emp.serviceYears) || 0) + 1,
        grade: 'B',
        baseSalary: nextBase,
        rate: 0,
        step1Salary: nextBase,
        confirmedSalary: nextBase,
        isManual: false
      };
    });

    return {
      year: nextYear,
      locked: false,
      minHourlyWage: fromDataset.minHourlyWage,
      bulkRate: 3.0,
      promotedBulkRate: 5.0,
      gradeRates: { S: 5.0, A: 4.0, B: 3.0, C: 2.0, D: 0.0 },
      employees: rolledEmployees
    };
  };

  // --- Interim Save vs Final Lock & Next-Year Rollover ---
  const handleSaveCurrentYear = async () => {
    if (isLocked) {
      return showNotice(
        '현재 연도는 최종 확정(잠금) 상태입니다. 수정을 원하시면 우측 [확정 잠금 해제] 버튼을 먼저 클릭해주세요.',
        'error',
        3200
      );
    }

    const draftDataset: YearDataset = {
      ...currentYearData,
      locked: false
    };

    updateCurrentYearDataset(ds => ({
      ...ds,
      locked: false
    }));

    if (gasUrl) {
      await postToGoogleSheets('saveYear', draftDataset, false);
    } else {
      showNotice(`${targetYear}년 임금인상 작업 내용이 저장되었습니다. (미확정 상태 유지)`, 'success', 3000);
    }
  };

  const handleExecuteConfirmAndRollover = async () => {
    setConfirmModal(null);
    const curYear = state.currentYear;
    const nextYear = curYear + 1;
    const curDs = state.years[curYear];

    const lockedCurrent: YearDataset = { ...curDs, locked: true };
    const nextDataset = createRolloverDataset(lockedCurrent, nextYear);

    setState(prev => ({
      currentYear: curYear,
      years: {
        ...prev.years,
        [curYear]: lockedCurrent,
        [nextYear]: nextDataset
      }
    }));
    setSelectedIds(new Set());

    if (gasUrl) {
      await postToGoogleSheets('confirmAndRollover', lockedCurrent, true, nextDataset);
    }

    showNotice(
      `${curYear}년 임금 데이터가 최종 확정(잠금, 확정여부 'Y')되었으며, ${nextYear}년 기초 데이터가 자동 생성되었습니다.`,
      'success',
      3500
    );
  };

  const handleExecuteUnlockYear = async () => {
    setConfirmModal(null);
    const unlockedDs: YearDataset = { ...currentYearData, locked: false };
    updateCurrentYearDataset(() => unlockedDs);
    if (gasUrl) {
      await postToGoogleSheets('unlockYear', unlockedDs, false);
    }
    showNotice(`${targetYear}년 확정 잠금이 해제되었습니다. (확정여부 'N' · 재수정 및 저장 가능)`, 'info', 3000);
  };

  const findBestSourceYear = (newYear: number): number => {
    const existing = Object.keys(state.years).map(Number).sort((a, b) => a - b);
    const prior = existing.filter(y => y < newYear);
    if (prior.length > 0) return prior[prior.length - 1];
    return state.currentYear;
  };

  const handleToggleYearPicker = () => {
    if (!isYearPickerOpen) {
      const alignedStart = 2024 + Math.floor((targetYear - 2024) / 12) * 12;
      setYearGridStart(alignedStart);
      setPendingCreateYear(null);
      if (gasUrl) {
        fetchDbYearsList(gasUrl, true);
      }
    }
    setIsYearPickerOpen(prev => !prev);
  };

  const handleSelectYearCell = async (y: number) => {
    if (state.years[y]) {
      setState(prev => ({ ...prev, currentYear: y }));
      setSelectedIds(new Set());
      setIsYearPickerOpen(false);
      setPendingCreateYear(null);
      showNotice(`${y}년 임금 시뮬레이션 데이터로 전환했습니다.`, 'info');
    } else if (gasUrl && dbYearsMeta[y]) {
      setIsYearPickerOpen(false);
      setPendingCreateYear(null);
      await loadYearFromGoogleSheets(y);
    } else {
      setPendingCreateYear(y);
    }
  };

  const handleCreateYearFromPicker = (newYear: number, copyFromSource: boolean) => {
    const sourceYear = findBestSourceYear(newYear);
    const sourceDs = state.years[sourceYear];
    const newDs: YearDataset = copyFromSource
      ? createRolloverDataset(sourceDs, newYear)
      : {
          year: newYear,
          locked: false,
          minHourlyWage: sourceDs.minHourlyWage,
          bulkRate: 3.0,
          promotedBulkRate: 5.0,
          gradeRates: { S: 5.0, A: 4.0, B: 3.0, C: 2.0, D: 0.0 },
          employees: []
        };

    setState(prev => ({
      currentYear: newYear,
      years: {
        ...prev.years,
        [newYear]: newDs
      }
    }));
    setSelectedIds(new Set());
    setIsYearPickerOpen(false);
    setPendingCreateYear(null);
    showNotice(
      copyFromSource
        ? `${sourceYear}년 확정 기본급을 기초로 ${newYear}년 데이터셋을 생성했습니다.`
        : `${newYear}년 빈 데이터셋을 생성했습니다.`,
      'success'
    );
  };

  // --- Add / Delete / Reset Employees ---
  const handleAddEmployee = () => {
    if (isLocked) return showNotice('확정된 연도는 수정할 수 없습니다.', 'error');
    const today = getTodayDateString();
    updateCurrentYearDataset(ds => {
      const nextNo = ds.employees.length + 1;
      const base = 2400000;
      return {
        ...ds,
        employees: [
          ...ds.employees,
          {
            id: Date.now(),
            no: nextNo,
            jobType: '생산직',
            dept: '생산1팀',
            name: `신규직원${nextNo}`,
            rank: '사원',
            hireDate: today,
            promoDate: today,
            serviceYears: 1,
            grade: 'B',
            overtimeHours: 50,
            baseSalary: base,
            qualAllowance: 0,
            otherAllowance: 0,
            rate: 0,
            step1Salary: base,
            confirmedSalary: base,
            isManual: false
          }
        ]
      };
    });
  };

  const handleDeleteSelected = () => {
    if (isLocked) return showNotice('확정된 연도는 수정할 수 없습니다.', 'error');
    if (selectedIds.size === 0) return showNotice('삭제할 직원을 먼저 체크박스로 선택해주세요.', 'error');
    updateCurrentYearDataset(ds => ({
      ...ds,
      employees: ds.employees
        .filter(e => !selectedIds.has(e.id))
        .map((e, idx) => ({ ...e, no: idx + 1 }))
    }));
    setSelectedIds(new Set());
    showNotice('선택한 직원이 삭제되었습니다.', 'info');
  };

  const handleResetToSample = () => {
    setState({
      currentYear: 2027,
      years: {
        2027: {
          year: 2027,
          locked: false,
          minHourlyWage: 10700,
          bulkRate: 3.0,
          promotedBulkRate: 5.0,
          gradeRates: { S: 5.0, A: 4.0, B: 3.0, C: 2.0, D: 0.0 },
          employees: getInitialSampleEmployees()
        }
      }
    });
    setSelectedIds(new Set());
    showNotice('기본 내장 가상 샘플 데이터 10명으로 초기화되었습니다.', 'info');
  };

  // --- Excel Upload & Download (SheetJS) ---
  const parseNum = (v: unknown): number => {
    if (typeof v === 'number') return Math.floor(v);
    if (!v) return 0;
    const cleaned = String(v).replace(/[^0-9.-]/g, '');
    return Math.floor(Number(cleaned) || 0);
  };

  const handleExcelUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = evt => {
      try {
        const buffer = evt.target?.result;
        if (!buffer) return;
        const data = new Uint8Array(buffer as ArrayBuffer);
        const workbook = XLSX.read(data, { type: 'array' });
        const sheetName = workbook.SheetNames[0];
        const sheet = workbook.Sheets[sheetName];
        const rows = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: '' });

        if (rows.length < 4) {
          return showNotice('엑셀 시트에 3행 헤더 및 4행 이후 직원 데이터가 부족합니다.', 'error');
        }

        // 3행(index 2)을 헤더로 인식
        const headerRow = (rows[2] || []).map(h => String(h || '').replace(/\s+/g, ''));

        // 하단 최저임금 기준 행(D열에 '최저임금' 포함 행 및 바로 아래 행 시급 값) 추출
        let extractedMinWage: number | null = null;
        for (let r = 3; r < rows.length; r++) {
          const row = rows[r] || [];
          const colD = String(row[3] || '');
          const rowJoined = row.map(c => String(c || '')).join(' ');
          if (colD.includes('최저임금') || rowJoined.includes('최저임금')) {
            const nextRow = rows[r + 1] || [];
            const dVal = parseNum(nextRow[3]);
            if (dVal >= 5000 && dVal <= 50000) {
              extractedMinWage = dVal;
            } else {
              for (const cell of [...nextRow, ...row]) {
                const candidate = parseNum(cell);
                if (candidate >= 8000 && candidate <= 35000) {
                  extractedMinWage = candidate;
                  break;
                }
              }
            }
            break;
          }
        }

        const findCol = (keywords: string[], fallbackIdx: number) => {
          const idx = headerRow.findIndex(h => keywords.some(k => h.includes(k)));
          return idx !== -1 ? idx : fallbackIdx;
        };

        const colNo = findCol(['NO', '번호', '연번'], 0);
        const colEmpNo = headerRow.findIndex(
          h => h.includes('사번') || h.toLowerCase().includes('emp_no') || h.toLowerCase().includes('empno')
        );
        const colJob = findCol(['직종', '구분'], 1);
        const colDept = findCol(['부서', '팀명', '소속'], 2);
        const colName = findCol(['성명', '이름'], 3);
        const colRank = findCol(['직급', '직위'], 4);
        const colHire = findCol(['최초입사일', '입사일', '입사'], 5);
        const colPromo = headerRow.findIndex(h => h.includes('승진'));
        const colYears = headerRow.findIndex(h => h.includes('근속'));
        const colGrade = findCol(['등급', '평가'], 7);
        const colOtHours = findCol(['연장시간', '연장(h)'], 8);

        const baseSalaryCols: number[] = [];
        const hourlyCols: number[] = [];
        const overtimeCols: number[] = [];
        headerRow.forEach((h, i) => {
          if (h.includes('기본급')) baseSalaryCols.push(i);
          if (h.includes('시급')) hourlyCols.push(i);
          if (h.includes('연장수당') || h === '차기연장') overtimeCols.push(i);
        });

        const colBaseSalary = baseSalaryCols.length > 0 ? baseSalaryCols[0] : 9;
        const colQual = findCol(['자격수당', '자격'], 10);
        const colOther = findCol(['기타수당', '기타', '직책'], 11);
        const colCurHourly = hourlyCols.length > 0 ? hourlyCols[0] : 12;
        const colCurOtPay = overtimeCols.length > 0 ? overtimeCols[0] : 13;
        const colConfirmedSalary =
          baseSalaryCols.length >= 3
            ? baseSalaryCols[2]
            : baseSalaryCols.length === 2
            ? baseSalaryCols[1]
            : 18;

        const imported: EmployeeRow[] = [];
        for (let r = 3; r < rows.length; r++) {
          const row = rows[r] || [];
          const rawNo = row[colNo];
          const noVal = Number(String(rawNo).trim());
          if (rawNo === '' || rawNo === null || rawNo === undefined || isNaN(noVal) || noVal <= 0 || !Number.isInteger(noVal)) {
            continue;
          }
          const nameVal = String(row[colName] || '').trim();
          if (!nameVal || nameVal.includes('합계') || nameVal.includes('최저임금')) {
            continue;
          }

          const baseSalary = parseNum(row[colBaseSalary]);
          const qualAllowance = parseNum(row[colQual]);
          const otherAllowance = parseNum(row[colOther]);
          const curHourly = parseNum(row[colCurHourly]) || Math.floor((baseSalary + qualAllowance) / 209);
          const curOtPay = parseNum(row[colCurOtPay]);

          // 연장시간 자동 추출: Math.round(연장수당 / (통상시급 * 1.5))
          let overtimeHours = 0;
          if (curHourly > 0 && curOtPay > 0) {
            overtimeHours = Math.round(curOtPay / (curHourly * 1.5));
          } else if (row[colOtHours] !== undefined && row[colOtHours] !== '') {
            overtimeHours = parseNum(row[colOtHours]);
          }

          const confirmedSalary = parseNum(row[colConfirmedSalary]) || baseSalary;
          const rate = baseSalary > 0 ? Number((((confirmedSalary - baseSalary) / baseSalary) * 100).toFixed(2)) : 0;
          const rawGrade = String(row[colGrade] || 'B').trim().toUpperCase();
          const grade: GradeType = (['S', 'A', 'B', 'C', 'D'].includes(rawGrade) ? rawGrade : 'B') as GradeType;
          const rawJob = String(row[colJob] || '생산직').trim();
          const jobType: JobType = rawJob === '사무직' ? '사무직' : '생산직';

          const parsedHireDate = normalizeDateString(row[colHire]);
          const parsedPromoDate = colPromo !== -1 ? normalizeDateString(row[colPromo]) : '';
          const parsedEmpNo = colEmpNo !== -1 && row[colEmpNo] ? normalizeEmpNo(row[colEmpNo]) : undefined;

          imported.push({
            id: Date.now() + r,
            no: imported.length + 1,
            ...(parsedEmpNo ? { empNo: parsedEmpNo } : {}),
            jobType,
            dept: String(row[colDept] || '생산1팀').trim(),
            name: nameVal,
            rank: String(row[colRank] || '사원').trim(),
            hireDate: parsedHireDate,
            promoDate: parsedPromoDate,
            serviceYears: colYears !== -1 ? Number(row[colYears]) || 1 : 1,
            grade,
            overtimeHours,
            baseSalary,
            qualAllowance,
            otherAllowance,
            rate,
            step1Salary: confirmedSalary,
            confirmedSalary,
            isManual: false
          });
        }

        if (imported.length === 0) {
          return showNotice('4행부터 NO 컬럼이 숫자인 직원 데이터를 찾지 못했습니다.', 'error');
        }

        updateCurrentYearDataset(ds => ({
          ...ds,
          minHourlyWage: extractedMinWage ?? ds.minHourlyWage,
          employees: imported
        }));

        showNotice(
          `엑셀 파일에서 직원 ${imported.length}명 데이터를 불러왔습니다.${
            extractedMinWage ? ` (하단 최저시급 ${formatNum(extractedMinWage)}원 자동 반영)` : ''
          }`,
          'success'
        );
      } catch (err) {
        console.error(err);
        showNotice('엑셀 파일을 파싱하는 중 오류가 발생했습니다.', 'error');
      } finally {
        if (fileInputRef.current) fileInputRef.current.value = '';
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const handleExportExcel = () => {
    const calculated = allCalculated;
    // A~Y열 (25개 컬럼) 구조
    const row1 = [`${targetYear}년 대성스틸 임금인상 시뮬레이션 안`];
    const row2 = [
      '', '', '', '', '', '', '', '', '',
      `${baseYear}년 현행 급여 내역`, '', '', '', '', '', '',
      `${targetYear}년 기본급 인상 산정`, '', '', '',
      `${targetYear}년 적용 급여 및 연간 소요 예산`, '', '', '', ''
    ];
    const row3 = [
      'NO', '직종', '부서(팀명)', '성명', '직급', '최초입사일', '최근승진일', '평가등급', '연장시간',
      `${baseYear}년 기본급`, '자격수당', '기타수당', `${baseYear}년 통상시급`, `${baseYear}년 연장수당`, `${baseYear}년 월급여`, `${baseYear}년 연급여`,
      '기본급 인상률(%)', '1차 산정 기본급', `${targetYear}년 확정 기본급`, '기본급 인상액(월)',
      `${targetYear}년 통상시급`, `${targetYear}년 연장수당`, `${targetYear}년 월급여`, `${targetYear}년 연급여`, '급여인상액(연)'
    ];

    const dataRows = calculated.map(e => [
      e.no, e.jobType, e.dept, e.name, e.rank, e.hireDate || '', e.promoDate || '', e.grade, e.overtimeHours,
      e.baseSalary, e.qualAllowance, e.otherAllowance, e.currentHourlyWage, e.currentOvertimePay, e.currentMonthlyPay, e.currentAnnualPay,
      Number(e.appliedRate.toFixed(2)), e.step1Salary, e.confirmedSalary, e.baseRaiseAmount,
      e.nextHourlyWage, e.nextOvertimePay, e.nextMonthlyPay, e.nextAnnualPay, e.annualRaiseAmount
    ]);

    const count = calculated.length;
    const sumBase = calculated.reduce((a, e) => a + e.baseSalary, 0);
    const sumQual = calculated.reduce((a, e) => a + e.qualAllowance, 0);
    const sumOther = calculated.reduce((a, e) => a + e.otherAllowance, 0);
    const avgCurHourly = count > 0 ? Math.floor(calculated.reduce((a, e) => a + e.currentHourlyWage, 0) / count) : 0;
    const sumCurOt = calculated.reduce((a, e) => a + e.currentOvertimePay, 0);
    const sumCurMon = calculated.reduce((a, e) => a + e.currentMonthlyPay, 0);
    const sumCurAnn = calculated.reduce((a, e) => a + e.currentAnnualPay, 0);
    const sumStep1 = calculated.reduce((a, e) => a + e.step1Salary, 0);
    const sumConf = calculated.reduce((a, e) => a + e.confirmedSalary, 0);
    const sumBaseRaise = calculated.reduce((a, e) => a + e.baseRaiseAmount, 0);
    const avgBaseRate = sumBase > 0 ? Number((((sumConf - sumBase) / sumBase) * 100).toFixed(2)) : 0;
    const avgNextHourly = count > 0 ? Math.floor(calculated.reduce((a, e) => a + e.nextHourlyWage, 0) / count) : 0;
    const sumNextOt = calculated.reduce((a, e) => a + e.nextOvertimePay, 0);
    const sumNextMon = calculated.reduce((a, e) => a + e.nextMonthlyPay, 0);
    const sumNextAnn = calculated.reduce((a, e) => a + e.nextAnnualPay, 0);
    const sumAnnRaise = calculated.reduce((a, e) => a + e.annualRaiseAmount, 0);

    const totalRow = [
      '합계', '', '', `총 ${count}명`, '', '', '', '', '',
      sumBase, sumQual, sumOther, avgCurHourly, sumCurOt, sumCurMon, sumCurAnn,
      avgBaseRate, sumStep1, sumConf, sumBaseRaise,
      avgNextHourly, sumNextOt, sumNextMon, sumNextAnn, sumAnnRaise
    ];

    const minWageHeaderRow = ['', '', '', `${targetYear}년 최저임금 기준 (시급 / 월 209h 환산)`, '', '', '', '', ''];
    const minWageValueRow = ['', '', '', currentYearData.minHourlyWage, currentYearData.minHourlyWage * 209, '', '', '', ''];

    const sheetData = [row1, row2, row3, ...dataRows, totalRow, [], minWageHeaderRow, minWageValueRow];
    const ws = XLSX.utils.aoa_to_sheet(sheetData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, `${targetYear}년_임금인상안`);
    const fileName = `${targetYear}년_대성스틸_임금인상안.xlsx`;
    XLSX.writeFile(wb, fileName);
    showNotice(`${fileName} 파일이 다운로드되었습니다.`, 'success');
  };

  // --- Google Sheets DB Integration (Code.gs API Spec) ---
  const fetchDbYearsList = async (urlOverride?: string, silent = false) => {
    const targetUrl = (urlOverride ?? gasUrl).trim();
    if (!targetUrl) return;
    try {
      const res = await fetch(buildGasUrl(targetUrl, { action: 'listYears' }));
      const json = await res.json();
      if (json && json.status === 'success' && Array.isArray(json.years)) {
        const nextMeta: Record<number, DbYearMeta> = {};
        json.years.forEach((item: Record<string, unknown>) => {
          const y = Number(item.year);
          if (!isNaN(y) && y > 0) {
            nextMeta[y] = {
              year: y,
              minWage: Number(item.minWage) || 10700,
              locked: parseDbLockedFlag(item),
              updatedAt: item.updatedAt ? String(item.updatedAt) : undefined,
              note: item.note ? String(item.note) : ''
            };
          }
        });
        setDbYearsMeta(nextMeta);
        if (!silent) {
          showNotice(`Google Sheets DB에서 연도 목록(${Object.keys(nextMeta).length}개 연도)을 동기화했습니다.`, 'success');
        }
      }
    } catch (err) {
      console.error('listYears failed:', err);
      if (!silent) {
        showNotice('Google Sheets DB 연도 목록 조회에 실패했습니다.', 'error');
      }
    }
  };

  useEffect(() => {
    if (!isPinVerified || !gasUrl) return;
    fetchDbYearsList(gasUrl, true);
    if (!hasAutoLoadedDbRef.current) {
      hasAutoLoadedDbRef.current = true;
      loadYearFromGoogleSheets(state.currentYear, gasUrl);
    }
  }, [gasUrl, isPinVerified]);

  const handleVerifyPin = async (e?: React.FormEvent) => {
    if (e) e.preventDefault();
    const trimmedPin = pinInput.trim();
    if (!trimmedPin) {
      setPinError('관리자 비밀번호(PIN)를 입력해주세요.');
      return;
    }

    const candidateUrl = (showPinUrlInput ? gasUrlDraft.trim() : '') || gasUrl.trim() || DEFAULT_WAGE_DB_URL.trim();
    if (!candidateUrl) {
      setShowPinUrlInput(true);
      setPinError(
        '검증할 Google Apps Script 웹 앱 URL이 설정되어 있지 않습니다. 아래에 웹 앱 URL을 입력하거나 코드 상단 DEFAULT_WAGE_DB_URL에 URL을 설정해주세요.'
      );
      return;
    }

    setIsVerifyingPin(true);
    setPinError('');
    try {
      const res = await fetch(buildGasUrl(candidateUrl, { action: 'verifyPin', pin: trimmedPin }));
      const json = await res.json();

      const isMatched = Boolean(
        json &&
          (json.verified === true ||
            json.valid === true ||
            json.match === true ||
            json.ok === true ||
            (json.status === 'success' &&
              json.verified !== false &&
              json.valid !== false &&
              json.match !== false &&
              json.ok !== false))
      );

      if (!isMatched) {
        setPinError(
          (json && typeof json.message === 'string' && json.message) ||
            '비밀번호(PIN)가 일치하지 않습니다. 다시 확인해주세요.'
        );
        return;
      }

      if (showPinUrlInput && gasUrlDraft.trim()) {
        localStorage.setItem(GAS_URL_KEY, gasUrlDraft.trim());
        setGasUrl(gasUrlDraft.trim());
      }

      try {
        sessionStorage.setItem(PIN_VERIFIED_SESSION_KEY, 'true');
      } catch {
        // Ignore sessionStorage errors
      }
      hasAutoLoadedDbRef.current = false;
      setIsPinVerified(true);
      setPinInput('');
      setPinError('');
      showNotice('관리자 인증이 완료되었습니다. DB 데이터를 동기화합니다.', 'success');
    } catch (err) {
      console.error('PIN verification failed:', err);
      setPinError(
        'Apps Script 웹 앱 연결 또는 PIN 검증에 실패했습니다. 웹 앱 URL과 배포 권한(모든 사용자), verifyPin 액션을 확인해주세요.'
      );
    } finally {
      setIsVerifyingPin(false);
    }
  };

  const handleLockSession = () => {
    try {
      sessionStorage.removeItem(PIN_VERIFIED_SESSION_KEY);
    } catch {
      // Ignore
    }
    setPinInput('');
    setPinError('');
    setIsPinVerified(false);
  };

  const handleSaveGasUrl = () => {
    const trimmed = gasUrlDraft.trim();
    if (trimmed) {
      localStorage.setItem(GAS_URL_KEY, trimmed);
      setGasUrl(trimmed);
      if (isPinVerified) {
        fetchDbYearsList(trimmed, true);
      }
    } else {
      localStorage.removeItem(GAS_URL_KEY);
      const fallbackWageUrl = DEFAULT_WAGE_DB_URL.trim();
      setGasUrl(fallbackWageUrl);
      setGasUrlDraft(fallbackWageUrl);
      if (fallbackWageUrl && isPinVerified) {
        fetchDbYearsList(fallbackWageUrl, true);
      } else {
        setDbYearsMeta({});
      }
    }

    const trimmedEvalUrl = evalGasUrlDraft.trim();
    if (trimmedEvalUrl) {
      localStorage.setItem(EVAL_GAS_URL_KEY, trimmedEvalUrl);
      setEvalGasUrl(trimmedEvalUrl);
    } else {
      localStorage.removeItem(EVAL_GAS_URL_KEY);
      const fallbackEvalUrl = DEFAULT_EVAL_DB_URL.trim();
      setEvalGasUrl(fallbackEvalUrl);
      setEvalGasUrlDraft(fallbackEvalUrl);
    }

    showNotice('DB 연동 설정이 브라우저에 저장되었습니다.', 'success');
    setIsDbModalOpen(false);
  };

  // --- HR Evaluation System (dshr-evsystem) Integration ---
  const handleTestAndSaveEvalDb = async () => {
    const trimmedUrl = evalGasUrlDraft.trim();
    const parsedYear = baseYear; // targetYear - 1 자동 연동
    if (!trimmedUrl) {
      showNotice('인사평가 Apps Script 웹 앱 URL을 입력해주세요.', 'error');
      return;
    }

    localStorage.setItem(EVAL_GAS_URL_KEY, trimmedUrl);
    setEvalGasUrl(trimmedUrl);

    setIsTestingEvalUrl(true);
    try {
      showNotice('인사평가 DB 웹 앱 연결을 테스트하는 중...', 'info');
      const res = await fetch(trimmedUrl);
      const json = await res.json();
      const { isOk, annualEvaluations, employeeSnapshots } = extractEvalPayload(json);

      if (!isOk) {
        showNotice('인사평가 웹 앱 응답에서 ok: true 또는 annual_evaluations 데이터를 확인하지 못했습니다.', 'error', 3500);
        return;
      }

      const yearMatchedCount = annualEvaluations.filter(row => {
        const y = Number(String(row.eval_year ?? row.evalYear ?? row.year ?? row.snapshot_year ?? '').replace(/[^0-9]/g, ''));
        return y === parsedYear;
      }).length;

      showNotice(
        `인사평가 DB 연결 성공 및 저장 완료! (ok: true · annual_evaluations 전체 ${annualEvaluations.length}건 중 ${parsedYear}년 평가 ${yearMatchedCount}건, snapshots ${employeeSnapshots.length}건 수신)`,
        'success',
        3500
      );
    } catch (err) {
      console.error('Evaluation DB connection test failed:', err);
      showNotice(
        '인사평가 DB 연결 테스트에 실패했습니다. 웹 앱 URL과 배포 권한(모든 사용자)을 확인해주세요. (URL은 로컬에 저장됨)',
        'error',
        3500
      );
    } finally {
      setIsTestingEvalUrl(false);
    }
  };

  const handleImportEvaluationGrades = async () => {
    if (isLocked) {
      showNotice('확정된 연도는 수정할 수 없습니다. 우측 [확정 해제] 버튼을 눌러 잠금을 해제하세요.', 'error');
      return;
    }
    const targetEvalUrl = evalGasUrl.trim();
    if (!targetEvalUrl) {
      setGasUrlDraft(gasUrl);
      setEvalGasUrlDraft(evalGasUrl);
      setIsDbModalOpen(true);
      showNotice('먼저 [DB 설정] 모달 하단에서 인사평가 Apps Script 웹 앱 URL을 설정해주세요.', 'info');
      return;
    }

    const targetEvalYear = baseYear; // 직전 연도 (targetYear - 1) 자동 조회
    setIsLoadingEvalGrades(true);
    try {
      showNotice(`인사평가 시스템에서 ${targetEvalYear}년 평가등급 데이터를 불러오는 중...`, 'info');
      const res = await fetch(targetEvalUrl);
      const json = await res.json();
      const { isOk, annualEvaluations, employeeSnapshots } = extractEvalPayload(json);

      if (!isOk && annualEvaluations.length === 0) {
        showNotice('인사평가 시스템에서 유효한 annual_evaluations 데이터를 받지 못했습니다.', 'error');
        return;
      }

      // 1. Index employee_snapshots by normalized 6-digit emp_no (filtering by snapshot_year == targetEvalYear first, with fallback)
      const snapshotByYearEmpNo = new Map<string, Record<string, unknown>>();
      const snapshotFallbackByEmpNo = new Map<string, Record<string, unknown>>();

      employeeSnapshots.forEach(snap => {
        const normNo = normalizeEmpNo(
          snap.emp_no ?? snap.empNo ?? snap.employee_no ?? snap.employee_id ?? snap.emp_id
        );
        if (!normNo) return;
        snapshotFallbackByEmpNo.set(normNo, snap);
        const snapYear = Number(
          String(snap.snapshot_year ?? snap.snapshotYear ?? snap.eval_year ?? snap.evalYear ?? snap.year ?? '').replace(
            /[^0-9]/g,
            ''
          )
        );
        if (snapYear === targetEvalYear) {
          snapshotByYearEmpNo.set(normNo, snap);
        }
      });

      // 2. Filter annual_evaluations by eval_year (or snapshot_year) == targetEvalYear
      const hasYearField = annualEvaluations.some(
        r =>
          r.eval_year !== undefined ||
          r.evalYear !== undefined ||
          r.year !== undefined ||
          r.snapshot_year !== undefined
      );
      const filteredEvals = hasYearField
        ? annualEvaluations.filter(r => {
            const y = Number(
              String(r.eval_year ?? r.evalYear ?? r.year ?? r.snapshot_year ?? '').replace(/[^0-9]/g, '')
            );
            return y === targetEvalYear;
          })
        : annualEvaluations;

      if (filteredEvals.length === 0) {
        showNotice(`조회 평가연도(${targetEvalYear}년)에 해당하는 인사평가(annual_evaluations) 데이터가 없습니다.`, 'error', 3500);
        return;
      }

      interface EnrichedEvalRecord {
        empNo: string;
        name: string;
        dept: string;
        hireDate: string;
        grade: GradeType;
      }

      const evalByEmpNo = new Map<string, EnrichedEvalRecord>();
      const evalByName = new Map<string, EnrichedEvalRecord[]>();

      filteredEvals.forEach(row => {
        const normNo = normalizeEmpNo(
          row.emp_no ?? row.empNo ?? row.employee_no ?? row.employee_id ?? row.emp_id
        );
        const snap = (normNo && (snapshotByYearEmpNo.get(normNo) || snapshotFallbackByEmpNo.get(normNo))) || {};
        const rawGrade = row.final_grade ?? row.finalGrade ?? row.grade ?? snap.final_grade ?? snap.grade;
        const grade = normalizeEvalGrade(rawGrade);
        if (!grade) return;

        const name = String(
          row.name ??
            row.emp_name ??
            row.employee_name ??
            row.empName ??
            snap.name ??
            snap.emp_name ??
            snap.employee_name ??
            snap.empName ??
            ''
        ).trim();

        const dept = String(
          row.dept ??
            row.team ??
            row.department ??
            row.dept_name ??
            snap.dept ??
            snap.team ??
            snap.department ??
            snap.dept_name ??
            ''
        ).trim();

        const hireDate = normalizeDateString(
          row.hire_date ?? row.hireDate ?? snap.hire_date ?? snap.hireDate ?? ''
        );

        const record: EnrichedEvalRecord = {
          empNo: normNo,
          name,
          dept,
          hireDate,
          grade
        };

        if (normNo) {
          evalByEmpNo.set(normNo, record);
        }
        if (name) {
          const existing = evalByName.get(name) || [];
          existing.push(record);
          evalByName.set(name, existing);
        }
      });

      // 3. Match simulator employees (1순위: 6자리 사번 emp_no, 2순위: 성명 + 동명이인 부서/입사일 구분)
      const rates = currentYearData.gradeRates;
      let matchedCount = 0;
      const unmatchedNames: string[] = [];
      const updatedEmployees: EmployeeRow[] = currentYearData.employees.map(emp => {
        let matched: EnrichedEvalRecord | undefined;

        // 1순위: 사번(emp_no, 6자리 정규화) 매칭
        if (emp.empNo) {
          const normEmpNo = normalizeEmpNo(emp.empNo);
          if (normEmpNo && evalByEmpNo.has(normEmpNo)) {
            matched = evalByEmpNo.get(normEmpNo);
          }
        }

        // 2순위: 성명 매칭 (동명이인 시 팀명/최초입사일 일치 우선)
        if (!matched) {
          const cleanName = emp.name.trim();
          const candidates = evalByName.get(cleanName) || [];
          if (candidates.length === 1) {
            matched = candidates[0];
          } else if (candidates.length > 1) {
            const empHire = normalizeDateString(emp.hireDate);
            const empDept = (emp.dept || '').replace(/\s+/g, '');
            const scored = [...candidates].sort((a, b) => {
              const scoreCandidate = (c: EnrichedEvalRecord) => {
                let s = 0;
                if (empHire && c.hireDate && empHire === c.hireDate) s += 4;
                const cDept = (c.dept || '').replace(/\s+/g, '');
                if (empDept && cDept) {
                  if (empDept === cDept) s += 2;
                  else if (empDept.includes(cDept) || cDept.includes(empDept)) s += 1;
                }
                return s;
              };
              return scoreCandidate(b) - scoreCandidate(a);
            });
            matched = scored[0];
          }
        }

        if (!matched) {
          unmatchedNames.push(emp.name);
          return emp;
        }

        matchedCount++;
        const nextGrade = matched.grade;
        const r = rates[nextGrade] ?? rates.B;
        const raiseAmt = Math.floor(emp.baseSalary * (r / 100));
        const step1Salary = emp.baseSalary + raiseAmt;

        return {
          ...emp,
          ...(matched.empNo ? { empNo: matched.empNo } : {}),
          grade: nextGrade,
          rate: r,
          step1Salary,
          confirmedSalary: step1Salary,
          isManual: false
        };
      });

      updateCurrentYearDataset(ds => ({
        ...ds,
        employees: updatedEmployees
      }));

      const totalCount = currentYearData.employees.length;
      const unmatchedCount = unmatchedNames.length;
      if (unmatchedCount === 0) {
        showNotice(
          `${targetEvalYear}년 인사평가 등급 불러오기 완료: 총 ${totalCount}명 중 ${matchedCount}명 매칭됨 (미매칭 0명)`,
          'success',
          3500
        );
      } else {
        const preview =
          unmatchedNames.slice(0, 6).join(', ') +
          (unmatchedCount > 6 ? ` 외 ${unmatchedCount - 6}명` : '');
        showNotice(
          `${targetEvalYear}년 인사평가 등급 불러오기 완료: 총 ${totalCount}명 중 ${matchedCount}명 매칭됨 (미매칭 ${unmatchedCount}명: ${preview})`,
          matchedCount > 0 ? 'success' : 'error',
          4200
        );
      }
    } catch (err) {
      console.error('Failed to import evaluation grades:', err);
      showNotice('인사평가 등급 불러오기에 실패했습니다. [DB 설정]에서 인사평가 웹 앱 URL을 확인해주세요.', 'error', 3500);
    } finally {
      setIsLoadingEvalGrades(false);
    }
  };

  const loadYearFromGoogleSheets = async (yearToLoad?: number, urlOverride?: string) => {
    const targetUrl = (urlOverride ?? gasUrl).trim();
    if (!targetUrl) {
      setIsDbModalOpen(true);
      return;
    }
    const selectedYear = yearToLoad ?? targetYear;
    try {
      showNotice(`Google Sheets DB에서 ${selectedYear}년 데이터를 불러오는 중...`, 'info');
      const res = await fetch(buildGasUrl(targetUrl, { action: 'getYear', year: selectedYear }));
      const json = await res.json();

      if (json && json.status === 'error') {
        showNotice(json.message || `DB에서 ${selectedYear}년 데이터를 불러오지 못했습니다.`, 'error');
        return;
      }

      if (json && json.status === 'success' && Array.isArray(json.employees) && json.employees.length > 0) {
        const cfg = json.config || {};
        const parsedYear = Number(cfg.year) || selectedYear;
        const mappedEmployees = json.employees.map((emp: Record<string, unknown>, idx: number) =>
          mapDbEmployeeToLocal(emp, idx, parsedYear)
        );
        const parsedMinWage = Number(cfg.minWage) || currentYearData.minHourlyWage || 10700;
        const parsedLocked = parseDbLockedFlag(cfg);
        const parsedNote = cfg.note ? String(cfg.note) : '';

        setState(prev => {
          const existing = prev.years[parsedYear];
          return {
            currentYear: parsedYear,
            years: {
              ...prev.years,
              [parsedYear]: {
                year: parsedYear,
                locked: parsedLocked,
                minHourlyWage: parsedMinWage,
                note: parsedNote,
                bulkRate: existing?.bulkRate ?? 3.0,
                promotedBulkRate: existing?.promotedBulkRate ?? 5.0,
                gradeRates: existing?.gradeRates ?? { S: 5.0, A: 4.0, B: 3.0, C: 2.0, D: 0.0 },
                employees: mappedEmployees
              }
            }
          };
        });
        setSelectedIds(new Set());
        showNotice(`Google Sheets DB에서 ${parsedYear}년 직원 ${mappedEmployees.length}명 데이터를 불러왔습니다.`, 'success');
        fetchDbYearsList(targetUrl, true);
      } else {
        showNotice(`DB에 저장된 ${selectedYear}년 직원 데이터가 없습니다.`, 'error');
      }
    } catch (err) {
      console.error(err);
      showNotice('Google Sheets DB 불러오기에 실패했습니다. 웹 앱 URL과 배포 권한(모든 사용자)을 확인해주세요.', 'error');
    }
  };

  const postToGoogleSheets = async (
    action: 'saveYear' | 'confirmAndRollover' | 'unlockYear',
    datasetToSave: YearDataset = currentYearData,
    lockedOverride?: boolean,
    nextDatasetToSave?: YearDataset
  ) => {
    if (!gasUrl) {
      setIsDbModalOpen(true);
      return;
    }
    const isLockedFlag = action === 'saveYear' ? false : (lockedOverride !== undefined ? lockedOverride : datasetToSave.locked);
    const confirmedYn = isLockedFlag ? 'Y' : 'N';
    try {
      const actionLabel =
        action === 'confirmAndRollover'
          ? '최종 확정 잠금 및 차년도 세팅'
          : action === 'unlockYear'
          ? '확정 잠금 해제'
          : '임시 저장';
      showNotice(`Google Sheets DB에 ${datasetToSave.year}년 데이터 ${actionLabel} 처리 중...`, 'info');

      const payload: Record<string, unknown> = {
        action,
        year: datasetToSave.year,
        minWage: datasetToSave.minHourlyWage,
        locked: isLockedFlag,
        confirmed: confirmedYn,
        확정여부: confirmedYn,
        note: datasetToSave.note || '',
        employees: datasetToSave.employees.map(mapLocalEmployeeToDb)
      };

      if (action === 'confirmAndRollover' && nextDatasetToSave) {
        payload.nextYear = nextDatasetToSave.year;
        payload.nextMinWage = nextDatasetToSave.minHourlyWage;
        payload.nextEmployees = nextDatasetToSave.employees.map(mapLocalEmployeeToDb);
      }

      const res = await fetch(gasUrl, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify(payload)
      });

      try {
        const json = await res.json();
        if (json && json.status === 'error') {
          showNotice(json.message || `DB ${actionLabel} 처리 중 오류가 발생했습니다.`, 'error');
          return;
        }
      } catch {
        // Ignore if GAS redirect response body cannot be parsed
      }

      if (action === 'saveYear') {
        showNotice(`${datasetToSave.year}년 임금인상 작업 내용이 저장되었습니다. (미확정 상태 유지)`, 'success', 3000);
      }
      fetchDbYearsList(gasUrl, true);
    } catch (err) {
      console.error(err);
      showNotice('Google Sheets DB 저장 중 오류가 발생했습니다. 로컬 브라우저에는 자동 저장되었습니다.', 'error');
    }
  };

  const yearGridCells = Array.from({ length: 12 }, (_, idx) => yearGridStart + idx);

  return (
    <div className="min-h-screen flex flex-col bg-slate-50 text-slate-900">
      {/* Top Bar */}
      <header className="bg-slate-900 text-white px-5 py-3 border-b border-slate-800 flex items-center justify-between gap-4">
        <div className="flex items-center gap-3 shrink-0">
          <span className="text-base font-bold tracking-tight whitespace-nowrap">
            대성스틸 임금인상 시뮬레이터
          </span>
        </div>

        <div className="flex items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={handleImportEvaluationGrades}
            disabled={isLoadingEvalGrades}
            title={`인사평가 시스템에서 ${baseYear}년 최종 평가등급(S~D)을 불러옵니다`}
            className="px-3 py-1.5 text-xs font-medium bg-slate-800 hover:bg-slate-700 text-slate-100 border border-slate-700 rounded transition-colors whitespace-nowrap shrink-0 disabled:opacity-40 cursor-pointer"
          >
            {isLoadingEvalGrades ? `${baseYear}년 등급 조회 중...` : `${baseYear}년 인사평가 등급 불러오기`}
          </button>
          {isPinVerified && (
            <button
              type="button"
              onClick={handleLockSession}
              title="현재 탭의 PIN 인증을 해제하고 화면을 잠급니다"
              className="px-2.5 py-1.5 text-xs font-medium bg-slate-800 hover:bg-slate-700 text-slate-300 hover:text-white border border-slate-700 rounded transition-colors whitespace-nowrap shrink-0 cursor-pointer inline-flex items-center gap-1"
            >
              <Lock className="w-3 h-3" />
              <span>화면 잠금</span>
            </button>
          )}
          <button
            onClick={() => {
              setGasUrlDraft(gasUrl);
              setEvalGasUrlDraft(evalGasUrl);
              setIsDbModalOpen(true);
            }}
            className="px-3.5 py-1.5 text-xs font-medium bg-slate-800 hover:bg-slate-700 text-white border border-slate-700 rounded transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            DB 설정 {gasUrl || evalGasUrl ? '· 연결됨' : ''}
          </button>
        </div>
      </header>

      <input
        ref={fileInputRef}
        type="file"
        accept=".xlsx,.xls"
        className="hidden"
        onChange={handleExcelUpload}
      />

      {/* Main Content (Protected behind PIN Verification) */}
      <main
        className={`flex-1 px-4 py-3 max-w-[1920px] w-full mx-auto space-y-3 transition-all ${
          !isPinVerified ? 'pointer-events-none select-none blur-md opacity-20 overflow-hidden max-h-[80vh]' : ''
        }`}
      >
        {/* Top Summary KPI Cards (6 Columns) */}
        <section className="grid grid-cols-2 md:grid-cols-3 lg:grid-cols-6 gap-2.5">
          <div className="bg-white border border-slate-200 rounded px-3.5 py-2.5">
            <div className="text-[11px] text-slate-500 font-medium flex items-center justify-between">
              <span>시뮬레이션 대상 인원</span>
              {summary.underMinWageCount > 0 && (
                <span className="text-[11px] text-red-600 font-semibold">
                  최저시급 미달 {summary.underMinWageCount}명
                </span>
              )}
            </div>
            <div className="mt-1 flex items-baseline gap-1">
              <span className="text-xl font-bold text-slate-900 font-num">{summary.count}</span>
              <span className="text-xs text-slate-500">명</span>
              {summary.count !== summary.totalCount && (
                <span className="text-[11px] text-slate-400 ml-1">(전체 {summary.totalCount}명 중)</span>
              )}
            </div>
          </div>

          <div className="bg-white border border-slate-200 rounded px-3.5 py-2.5">
            <div className="text-[11px] text-slate-500 font-medium">{baseYear}년 총 연급여 (기준연도)</div>
            <div className="mt-1 flex items-baseline gap-1">
              <span className="text-lg font-bold text-slate-800 font-num">{formatNum(summary.sumCurAnnual)}</span>
              <span className="text-xs text-slate-500">원</span>
            </div>
          </div>

          <div className="bg-white border border-slate-200 rounded px-3.5 py-2.5">
            <div className="text-[11px] text-slate-500 font-medium">{targetYear}년 총 연급여 (적용연도)</div>
            <div className="mt-1 flex items-baseline gap-1">
              <span className="text-lg font-bold text-blue-700 font-num">{formatNum(summary.sumNextAnnual)}</span>
              <span className="text-xs text-slate-500">원</span>
            </div>
          </div>

          <div className="bg-slate-900 text-white border border-slate-800 rounded px-3.5 py-2.5">
            <div className="text-[11px] text-slate-300 font-medium">총 연간 추가 소요 예산 (증가액)</div>
            <div className="mt-1 flex items-baseline gap-1">
              <span className="text-lg font-bold text-amber-300 font-num">
                {summary.sumAnnualRaise >= 0 ? '+' : ''}
                {formatNum(summary.sumAnnualRaise)}
              </span>
              <span className="text-xs text-slate-300">원</span>
              <span className="text-[11px] text-slate-400 font-num ml-auto">
                월 +{formatNum(summary.sumNextMonthly - summary.sumCurMonthly)}원
              </span>
            </div>
          </div>

          <div className="bg-white border border-slate-200 rounded px-3.5 py-2.5">
            <div className="text-[11px] text-slate-500 font-medium">평균 기본급 인상률</div>
            <div className="mt-1 flex items-baseline gap-1">
              <span className="text-xl font-bold text-emerald-700 font-num">
                {summary.avgBaseRate.toFixed(2)}
              </span>
              <span className="text-xs text-slate-500">%</span>
              <span className="text-[11px] text-slate-400 font-num ml-auto">
                평균 월 +{formatNum(summary.count > 0 ? Math.floor(summary.sumBaseRaise / summary.count) : 0)}원
              </span>
            </div>
          </div>

          <div className="bg-white border border-slate-200 rounded px-3.5 py-2.5">
            <div className="text-[11px] text-slate-500 font-medium">평균 총급여 인상률 (실질)</div>
            <div className="mt-1 flex items-baseline gap-1">
              <span className="text-xl font-bold text-indigo-700 font-num">
                {summary.avgTotalRate.toFixed(2)}
              </span>
              <span className="text-xs text-slate-500">%</span>
            </div>
          </div>
        </section>

        {/* Control Panel */}
        <section className="bg-white border border-slate-200 rounded p-3 space-y-2.5">
          {/* Row 1: Target Year Selector, Minimum Hourly Wage, Excel IO, Confirm & Rollover */}
          <div className="flex flex-wrap items-center justify-between gap-3 pb-2.5 border-b border-slate-100">
            <div className="flex flex-wrap items-center gap-3">
              {/* Calendar-Style Year Picker Popover */}
              <div ref={yearPickerRef} className="relative flex items-center gap-2">
                <label className="text-xs font-semibold text-slate-700 whitespace-nowrap">적용 연도</label>
                <button
                  type="button"
                  onClick={handleToggleYearPicker}
                  className="inline-flex items-center gap-1.5 px-3 py-1 text-xs font-bold bg-slate-100 hover:bg-slate-200/80 border border-slate-300 rounded text-slate-900 transition-colors cursor-pointer whitespace-nowrap"
                >
                  <Calendar className="w-3.5 h-3.5 text-blue-700" />
                  <span className="font-num">{targetYear}년</span>
                  {isLocked && <Lock className="w-3 h-3 text-blue-700" />}
                  <ChevronDown className={`w-3.5 h-3.5 text-slate-500 transition-transform duration-150 ${isYearPickerOpen ? 'rotate-180' : ''}`} />
                </button>
                <span className="text-xs text-slate-500">
                  {isLocked
                    ? `· ${targetYear}년 확정완료 (읽기 전용)`
                    : `· ${baseYear}년 기본급 → ${targetYear}년 기본급 산정`}
                </span>

                {/* Year Picker Popover */}
                {isYearPickerOpen && (
                  <div className="absolute left-0 top-full mt-1.5 z-50 w-72 bg-white border border-slate-200 rounded-lg shadow-xl p-3 space-y-2.5">
                    {/* Header: 12-year range navigation */}
                    <div className="flex items-center justify-between pb-2 border-b border-slate-100">
                      <button
                        type="button"
                        onClick={() => {
                          setYearGridStart(prev => prev - 12);
                          setPendingCreateYear(null);
                        }}
                        className="p-1 rounded hover:bg-slate-100 text-slate-600 hover:text-slate-900 transition-colors cursor-pointer"
                        title="이전 12년"
                      >
                        <ChevronLeft className="w-4 h-4" />
                      </button>
                      <span className="text-xs font-bold text-slate-800 font-num">
                        {yearGridStart}년 ~ {yearGridStart + 11}년
                      </span>
                      <button
                        type="button"
                        onClick={() => {
                          setYearGridStart(prev => prev + 12);
                          setPendingCreateYear(null);
                        }}
                        className="p-1 rounded hover:bg-slate-100 text-slate-600 hover:text-slate-900 transition-colors cursor-pointer"
                        title="다음 12년"
                      >
                        <ChevronRight className="w-4 h-4" />
                      </button>
                    </div>

                    {/* 4x3 Year Grid */}
                    <div className="grid grid-cols-4 gap-1.5">
                      {yearGridCells.map(y => {
                        const ds = state.years[y];
                        const dbMeta = dbYearsMeta[y];
                        const exists = Boolean(ds || dbMeta);
                        const isSelected = y === targetYear;
                        const isPending = y === pendingCreateYear;
                        const isYearLocked = ds?.locked === true || (!ds && dbMeta?.locked === true);
                        const isYearDraft = exists && !isYearLocked;

                        return (
                          <button
                            key={y}
                            type="button"
                            onClick={() => handleSelectYearCell(y)}
                            title={
                              isYearLocked
                                ? `${y}년 · 확정됨 (LOCKED)`
                                : isYearDraft
                                ? `${y}년 · 작성중${!ds && dbMeta ? ' (DB 저장됨)' : ''}`
                                : `${y}년 · 데이터 없음 (클릭하여 생성)`
                            }
                            className={`relative h-9 rounded border text-xs font-num transition-colors cursor-pointer flex items-center justify-center ${
                              isSelected
                                ? 'bg-blue-700 text-white border-blue-700 font-bold shadow-sm'
                                : isPending
                                ? 'bg-amber-50 text-amber-900 border-amber-400 font-bold'
                                : isYearLocked
                                ? 'bg-blue-50/70 text-blue-900 border-blue-200 font-semibold hover:bg-blue-100/80'
                                : isYearDraft
                                ? 'bg-emerald-50/60 text-slate-900 border-emerald-200 font-semibold hover:bg-emerald-100/70'
                                : 'bg-white text-slate-500 border-slate-200/80 hover:bg-slate-50 hover:text-slate-900 hover:border-slate-300'
                            }`}
                          >
                            <span>{y}</span>
                            {isYearLocked && (
                              <Lock
                                className={`w-2.5 h-2.5 absolute top-1 right-1 ${
                                  isSelected ? 'text-blue-200' : 'text-blue-600'
                                }`}
                              />
                            )}
                            {isYearDraft && (
                              <span
                                className={`w-1.5 h-1.5 rounded-full absolute top-1.5 right-1.5 ${
                                  isSelected ? 'bg-emerald-300' : 'bg-emerald-500'
                                }`}
                              />
                            )}
                          </button>
                        );
                      })}
                    </div>

                    {/* Inline Creation Confirmation OR Legend */}
                    {pendingCreateYear !== null ? (
                      <div className="pt-2 border-t border-slate-100 space-y-2">
                        <div className="text-[11px] text-slate-700 leading-snug">
                          <span className="font-bold text-slate-900 font-num">{pendingCreateYear}년</span> 데이터가 아직 없습니다.{' '}
                          <span className="font-semibold text-blue-700 font-num">{findBestSourceYear(pendingCreateYear)}년</span> 기초 데이터를 복사하여 생성할까요?
                        </div>
                        <div className="flex items-center gap-1.5">
                          <button
                            type="button"
                            onClick={() => handleCreateYearFromPicker(pendingCreateYear, true)}
                            className="flex-1 px-2 py-1.5 text-[11px] font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded transition-colors cursor-pointer whitespace-nowrap"
                          >
                            기초 복사 생성
                          </button>
                          <button
                            type="button"
                            onClick={() => handleCreateYearFromPicker(pendingCreateYear, false)}
                            className="px-2 py-1.5 text-[11px] font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded transition-colors cursor-pointer whitespace-nowrap"
                          >
                            빈 시트
                          </button>
                          <button
                            type="button"
                            onClick={() => setPendingCreateYear(null)}
                            className="px-2 py-1.5 text-[11px] text-slate-500 hover:text-slate-800 rounded cursor-pointer whitespace-nowrap"
                          >
                            취소
                          </button>
                        </div>
                      </div>
                    ) : (
                      <div className="pt-2 border-t border-slate-100 flex items-center justify-between text-[10.5px] text-slate-500">
                        <div className="flex items-center gap-2.5">
                          <span className="inline-flex items-center gap-1">
                            <span className="w-1.5 h-1.5 rounded-full bg-emerald-500" />
                            작성중
                          </span>
                          <span className="inline-flex items-center gap-1">
                            <Lock className="w-2.5 h-2.5 text-blue-600" />
                            확정됨
                          </span>
                        </div>
                        <span>미생성 연도 클릭 시 생성</span>
                      </div>
                    )}
                  </div>
                )}
              </div>

              <span className="text-slate-300">|</span>

              {/* Minimum Hourly Wage */}
              <div className="flex items-center gap-1.5">
                <label className="text-xs font-semibold text-slate-700 whitespace-nowrap">
                  {targetYear}년 최저시급
                </label>
                <div className="flex items-center">
                  <input
                    type="text"
                    value={formatNum(currentYearData.minHourlyWage)}
                    disabled={isLocked}
                    onChange={e => {
                      const num = Math.floor(Number(e.target.value.replace(/[^0-9]/g, '')) || 0);
                      updateCurrentYearDataset(ds => ({ ...ds, minHourlyWage: num }));
                    }}
                    className="w-24 px-2 py-1 text-xs font-bold text-right font-num bg-amber-50/70 border border-amber-300 rounded text-slate-900 focus:outline-none focus:border-amber-600 disabled:opacity-60"
                  />
                  <span className="ml-1 text-xs text-slate-600">원</span>
                </div>
                <span className="text-[11px] text-slate-500 font-num whitespace-nowrap">
                  (월 209시간 환산: {formatNum(currentYearData.minHourlyWage * 209)}원)
                </span>
              </div>
            </div>

            {/* Right Controls */}
            <div className="flex flex-wrap items-center gap-1.5">
              <button
                onClick={() => fileInputRef.current?.click()}
                className="inline-flex items-center gap-1 px-2.5 py-1 text-xs font-medium text-slate-700 bg-white hover:bg-slate-50 border border-slate-300 rounded transition-colors whitespace-nowrap cursor-pointer"
              >
                <Upload className="w-3.5 h-3.5" />
                <span>엑셀 불러오기</span>
              </button>

              <button
                onClick={handleExportExcel}
                className="inline-flex items-center gap-1 px-2.5 py-1 text-xs font-medium text-slate-700 bg-white hover:bg-slate-50 border border-slate-300 rounded transition-colors whitespace-nowrap cursor-pointer"
              >
                <Download className="w-3.5 h-3.5" />
                <span>{targetYear}년_대성스틸_임금인상안.xlsx</span>
              </button>

              <button
                type="button"
                onClick={handleSaveCurrentYear}
                disabled={isLocked}
                title="현재 연도 작업 내역만 수시 저장합니다 (확정여부 'N' 미확정 상태 유지 · 차년도 생성 안 함)"
                className="inline-flex items-center gap-1 px-3 py-1 text-xs font-semibold text-emerald-900 bg-emerald-50 hover:bg-emerald-100 border border-emerald-300 rounded transition-colors whitespace-nowrap disabled:opacity-40 disabled:cursor-not-allowed cursor-pointer"
              >
                <Check className="w-3.5 h-3.5 text-emerald-700" />
                <span>저장</span>
              </button>

              {isLocked ? (
                <button
                  type="button"
                  onClick={() => setConfirmModal('unlock')}
                  title={`${targetYear}년 확정 잠금('Y')을 해제하여 다시 수정 가능한 상태('N')로 전환합니다`}
                  className="inline-flex items-center gap-1 px-3 py-1 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded transition-colors whitespace-nowrap cursor-pointer"
                >
                  <Unlock className="w-3.5 h-3.5" />
                  <span>확정 잠금 해제</span>
                </button>
              ) : (
                <button
                  type="button"
                  onClick={() => setConfirmModal('lock')}
                  title={`${targetYear}년 임금인상안을 최종 확정(잠금)하고 ${targetYear + 1}년 기초 데이터를 자동 생성합니다`}
                  className="inline-flex items-center gap-1 px-3 py-1 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded transition-colors whitespace-nowrap cursor-pointer"
                >
                  <Lock className="w-3.5 h-3.5" />
                  <span>데이터 잠금 및 차년도 세팅</span>
                </button>
              )}
            </div>
          </div>

          {/* Row 2: Step 1 & Step 2 Controls */}
          <div className="grid grid-cols-1 xl:grid-cols-12 gap-2.5 items-stretch">
            {/* Step 1 */}
            <div className="xl:col-span-8 flex flex-wrap xl:flex-nowrap items-center gap-x-2 gap-y-1.5 bg-slate-50 px-2.5 py-2 rounded border border-slate-200/80">
              <span className="text-xs font-bold text-slate-800 whitespace-nowrap shrink-0">Step 1. 1차 산정</span>
              <div className="flex items-center gap-1 shrink-0">
                <label className="text-xs text-slate-600 whitespace-nowrap">일괄 인상률</label>
                <input
                  type="number"
                  step="0.1"
                  disabled={isLocked}
                  value={currentYearData.bulkRate}
                  onChange={e => {
                    const val = Number(e.target.value);
                    updateCurrentYearDataset(ds => ({ ...ds, bulkRate: val }));
                  }}
                  className="w-14 px-1.5 py-1 text-xs font-bold text-right font-num bg-white border border-slate-300 rounded focus:outline-none focus:border-blue-600"
                />
                <span className="text-xs text-slate-600">%</span>
                <button
                  onClick={handleApplyStep1Bulk}
                  disabled={isLocked}
                  className="ml-0.5 px-2 py-1 text-xs font-semibold text-white bg-slate-800 hover:bg-slate-900 rounded transition-colors whitespace-nowrap disabled:opacity-40 cursor-pointer"
                >
                  일괄 적용
                </button>
              </div>

              <span className="text-slate-300 hidden sm:inline shrink-0">|</span>

              {/* Grade Differentiated Rates */}
              <div className="flex items-center gap-1 text-[11px] shrink-0">
                <span className="font-semibold text-slate-700 whitespace-nowrap">등급별:</span>
                {(['S', 'A', 'B', 'C', 'D'] as GradeType[]).map(g => (
                  <label key={g} className="flex items-center gap-0.5 font-medium text-slate-700">
                    <span className={`font-bold ${GRADE_TEXT_COLOR_CLASS[g]}`}>{g}</span>
                    <input
                      type="number"
                      step="0.5"
                      disabled={isLocked}
                      value={currentYearData.gradeRates[g]}
                      onChange={e => {
                        const v = Number(e.target.value);
                        updateCurrentYearDataset(ds => ({
                          ...ds,
                          gradeRates: { ...ds.gradeRates, [g]: v }
                        }));
                      }}
                      className="w-10 px-1 py-0.5 text-right font-num bg-white border border-slate-300 rounded text-slate-900"
                    />
                  </label>
                ))}
                <button
                  onClick={handleApplyStep1Grade}
                  disabled={isLocked}
                  className="px-2 py-1 text-xs font-medium text-slate-800 bg-white hover:bg-slate-100 border border-slate-300 rounded transition-colors whitespace-nowrap disabled:opacity-40 cursor-pointer"
                >
                  등급별 적용
                </button>
              </div>

              <span className="text-slate-300 hidden sm:inline shrink-0">|</span>

              {/* Promoted Differentiated Rate */}
              <div className="flex items-center gap-1 px-2 py-0.5 rounded bg-amber-50 border border-amber-300/80 shrink-0">
                <Award className="w-3.5 h-3.5 text-amber-700 shrink-0" />
                <label className="text-xs font-semibold text-amber-900 whitespace-nowrap">승진자 일괄</label>
                <input
                  type="number"
                  step="0.1"
                  disabled={isLocked}
                  value={currentYearData.promotedBulkRate ?? 5.0}
                  onChange={e => {
                    const val = Number(e.target.value);
                    updateCurrentYearDataset(ds => ({ ...ds, promotedBulkRate: val }));
                  }}
                  className="w-13 px-1.5 py-0.5 text-xs font-bold text-right font-num bg-white border border-amber-300 rounded text-amber-950 focus:outline-none focus:border-amber-600"
                />
                <span className="text-xs text-amber-800">%</span>
                <button
                  onClick={handleApplyStep1Promoted}
                  disabled={isLocked}
                  className="ml-0.5 px-2 py-0.5 text-xs font-semibold text-amber-950 bg-amber-300 hover:bg-amber-400 border border-amber-400 rounded transition-colors whitespace-nowrap disabled:opacity-40 cursor-pointer"
                >
                  승진자만 적용
                </button>
              </div>
            </div>

            {/* Step 2 */}
            <div className="xl:col-span-4 flex flex-wrap items-center justify-between gap-2 bg-blue-50/60 px-3 py-2 rounded border border-blue-200/80">
              <div className="flex items-center gap-1.5">
                <span className="text-xs font-bold text-blue-950 whitespace-nowrap">
                  Step 2. 단위 정리
                </span>
                <span className="text-[11px] text-blue-700 hidden 2xl:inline">(인상률 역산)</span>
              </div>
              <div className="flex flex-wrap items-center gap-1">
                <button
                  onClick={() => handleApplyStep2Unit(1000, 'round')}
                  disabled={isLocked}
                  className="px-2 py-1 text-xs font-medium text-blue-900 bg-white hover:bg-blue-50 border border-blue-300 rounded transition-colors whitespace-nowrap disabled:opacity-40 cursor-pointer"
                >
                  천원 반올림
                </button>
                <button
                  onClick={() => handleApplyStep2Unit(1000, 'floor')}
                  disabled={isLocked}
                  className="px-2 py-1 text-xs font-medium text-blue-900 bg-white hover:bg-blue-50 border border-blue-300 rounded transition-colors whitespace-nowrap disabled:opacity-40 cursor-pointer"
                >
                  천원 절사
                </button>
                <button
                  onClick={() => handleApplyStep2Unit(10000, 'round')}
                  disabled={isLocked}
                  className="px-2 py-1 text-xs font-medium text-blue-900 bg-white hover:bg-blue-50 border border-blue-300 rounded transition-colors whitespace-nowrap disabled:opacity-40 cursor-pointer"
                >
                  만원 반올림
                </button>
                <button
                  onClick={() => handleApplyStep2Unit(10000, 'floor')}
                  disabled={isLocked}
                  className="px-2 py-1 text-xs font-medium text-blue-900 bg-white hover:bg-blue-50 border border-blue-300 rounded transition-colors whitespace-nowrap disabled:opacity-40 cursor-pointer"
                >
                  만원 절사
                </button>
              </div>
            </div>
          </div>

          {/* Row 3: Filters & Employee Add/Delete/Promote */}
          <div className="flex flex-wrap items-center justify-between gap-2 pt-1">
            <div className="flex flex-wrap items-center gap-2">
              <select
                value={filterJobType}
                onChange={e => setFilterJobType(e.target.value)}
                className="px-2 py-1 text-xs bg-white border border-slate-300 rounded text-slate-700 cursor-pointer"
              >
                <option value="ALL">전체 직종</option>
                <option value="사무직">사무직</option>
                <option value="생산직">생산직</option>
              </select>

              <select
                value={filterDept}
                onChange={e => setFilterDept(e.target.value)}
                className="px-2 py-1 text-xs bg-white border border-slate-300 rounded text-slate-700 cursor-pointer"
              >
                <option value="ALL">전체 팀명</option>
                {deptList.map(d => (
                  <option key={d} value={d}>
                    {d}
                  </option>
                ))}
              </select>

              <div className="relative flex items-center">
                <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2 pointer-events-none" />
                <input
                  type="text"
                  value={filterName}
                  onChange={e => setFilterName(e.target.value)}
                  placeholder="성명 / 직급 검색..."
                  className="w-36 pl-7 pr-2.5 py-1 text-xs bg-white border border-slate-300 rounded text-slate-800 focus:outline-none focus:border-blue-600"
                />
              </div>

              <label className="flex items-center gap-1.5 text-xs text-slate-700 cursor-pointer select-none px-2 py-1 rounded hover:bg-slate-50">
                <input
                  type="checkbox"
                  checked={filterMinWageOnly}
                  onChange={e => setFilterMinWageOnly(e.target.checked)}
                  className="rounded border-slate-300 text-red-600"
                />
                <span>최저임금 미달자만 보기</span>
              </label>

              <label className="flex items-center gap-1.5 text-xs font-medium text-amber-900 cursor-pointer select-none px-2 py-1 rounded bg-amber-50/70 hover:bg-amber-100/80 border border-amber-200/80">
                <input
                  type="checkbox"
                  checked={filterPromotedOnly}
                  onChange={e => setFilterPromotedOnly(e.target.checked)}
                  className="rounded border-amber-400 text-amber-600"
                />
                <span>승진자만 보기</span>
              </label>

              <label
                title="테이블 화면에서 참고용 계산 열(통상시급, 연장수당, 차기 시급, 차기 연장)을 숨깁니다. 내부 계산과 엑셀/DB 저장에는 영향이 없습니다."
                className={`flex items-center gap-1.5 text-xs font-medium cursor-pointer select-none px-2 py-1 rounded border transition-colors ${
                  hideRefColumns
                    ? 'bg-blue-50 text-blue-900 border-blue-300'
                    : 'bg-slate-50 text-slate-700 border-slate-300/80 hover:bg-slate-100'
                }`}
              >
                <input
                  type="checkbox"
                  checked={hideRefColumns}
                  onChange={e => setHideRefColumns(e.target.checked)}
                  className="rounded border-slate-400 text-blue-600"
                />
                <span>참고열(시급·연장) 숨기기</span>
              </label>

              <select
                value={foreignFilter}
                onChange={e => setForeignFilter(e.target.value as 'all' | 'only' | 'exclude')}
                title="외국인근로자(E7 · E9 비자) 포함/전용/제외 필터"
                aria-label="외국인근로자 필터"
                className={`px-1.5 py-1 text-xs border rounded transition-colors cursor-pointer focus:outline-none focus:border-blue-600 ${
                  foreignFilter === 'only'
                    ? 'bg-blue-50 border-blue-400 text-blue-900 font-semibold'
                    : foreignFilter === 'exclude'
                    ? 'bg-orange-50 border-orange-400 text-orange-900 font-semibold'
                    : 'bg-white border-slate-300 text-slate-700'
                }`}
              >
                <option value="all" className="bg-white text-slate-800 font-normal">전체 (내+외)</option>
                <option value="only" className="bg-white text-slate-800 font-normal">외국인만</option>
                <option value="exclude" className="bg-white text-slate-800 font-normal">외국인 제외</option>
              </select>

              <span
                className={`inline-flex items-center gap-1 px-2 py-1 text-xs font-semibold rounded border font-num whitespace-nowrap ${
                  promotedCount > 0
                    ? 'bg-yellow-100/80 text-amber-950 border-amber-300'
                    : 'bg-slate-100 text-slate-600 border-slate-200'
                }`}
              >
                <Award className="w-3.5 h-3.5 text-amber-700" />
                <span>승진 대상: {promotedCount}명</span>
              </span>
            </div>

            <div className="flex flex-wrap items-center gap-1.5">
              <span className="text-[11px] text-slate-500 mr-1 hidden 2xl:inline">
                확정 기본급 칸에서 Enter 또는 ↑/↓ 키로 연속 이동
              </span>
              <button
                onClick={handleBulkTogglePromotion}
                disabled={isLocked}
                className="inline-flex items-center gap-1 px-2.5 py-1 text-xs font-semibold text-amber-950 bg-amber-100 hover:bg-amber-200 border border-amber-300 rounded transition-colors whitespace-nowrap disabled:opacity-40 cursor-pointer"
                title={`선택한 직원들을 ${targetYear}-01-01 승진 대상자로 일괄 지정하거나 해제합니다`}
              >
                <Award className="w-3.5 h-3.5 text-amber-700" />
                <span>선택 인원 승진 지정/해제</span>
              </button>
              <button
                onClick={handleAddEmployee}
                disabled={isLocked}
                className="inline-flex items-center gap-1 px-2.5 py-1 text-xs font-semibold text-slate-700 bg-slate-100 hover:bg-slate-200 border border-slate-300 rounded transition-colors whitespace-nowrap disabled:opacity-40 cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>직원 추가</span>
              </button>
              <button
                onClick={handleDeleteSelected}
                disabled={isLocked}
                className="inline-flex items-center gap-1 px-2.5 py-1 text-xs font-medium text-red-700 bg-red-50 hover:bg-red-100 border border-red-200 rounded transition-colors whitespace-nowrap disabled:opacity-40 cursor-pointer"
              >
                <Trash2 className="w-3.5 h-3.5" />
                <span>삭제</span>
              </button>
            </div>
          </div>
        </section>

        <datalist id="rankOptions">
          {rankOptions.map(r => (
            <option key={r} value={r} />
          ))}
        </datalist>

        {/* Compact Data Table (Zero Horizontal Scroll on Desktop) */}
        <section className="bg-white border border-slate-200 rounded overflow-hidden">
          <div className="w-full overflow-x-auto">
            <table className="w-full border-collapse table-fixed text-[11.5px] leading-tight">
              <colgroup>
                <col className="w-[22px]" />
                <col className="w-[24px]" />
                <col className="w-[42px]" />
                <col className="w-[44px]" />
                <col className="w-[46px]" />
                <col className="w-[56px]" />
                <col className="w-[42px]" />
                <col className="w-[72px]" />
                <col className="w-[72px]" />
                <col className="w-[42px]" />
                <col className="w-[78px]" />
                {!hideRefColumns && <col className="w-[56px]" />}
                {!hideRefColumns && <col className="w-[64px]" />}
                <col className="w-[76px]" />
                <col className="w-[79px]" />
                <col className="w-[34px]" />
                <col className="w-[52px]" />
                <col className="w-[76px]" />
                <col className="w-[106px]" />
                <col className="w-[96px]" />
                {!hideRefColumns && <col className="w-[58px]" />}
                {!hideRefColumns && <col className="w-[64px]" />}
                <col className="w-[76px]" />
                <col className="w-[79px]" />
                <col className="w-[80px]" />
                <col className="w-[50px]" />
              </colgroup>
              <thead>
                <tr className="bg-slate-100 text-slate-700 border-b border-slate-200">
                  <th rowSpan={2} className="border border-slate-200 px-0.5 py-1 text-center whitespace-nowrap">
                    <input
                      type="checkbox"
                      disabled={isLocked}
                      checked={
                        filteredEmployees.length > 0 &&
                        filteredEmployees.every(e => selectedIds.has(e.id))
                      }
                      onChange={e => {
                        const checked = e.target.checked;
                        const next = new Set(selectedIds);
                        filteredEmployees.forEach(emp => {
                          if (checked) next.add(emp.id);
                          else next.delete(emp.id);
                        });
                        setSelectedIds(next);
                      }}
                    />
                  </th>
                  <th rowSpan={2} className="border border-slate-200 px-1.5 py-1 text-center font-semibold whitespace-nowrap">NO</th>
                  <th rowSpan={2} className="border border-slate-200 px-1.5 py-1 text-center font-semibold whitespace-nowrap">직종</th>
                  <th rowSpan={2} className="border border-slate-200 px-1 py-1 min-w-[44px] text-center font-semibold whitespace-nowrap">팀명</th>
                  <th rowSpan={2} className="border border-slate-200 px-1.5 py-1 text-center font-semibold whitespace-nowrap">성명</th>
                  <th rowSpan={2} className="border border-slate-200 px-1 py-1 min-w-[56px] text-center font-semibold whitespace-nowrap">직급</th>
                  <th rowSpan={2} className="border border-slate-200 px-1 py-1 text-center font-semibold bg-amber-50/80 text-amber-900 whitespace-nowrap">승진</th>
                  <th rowSpan={2} className="border border-slate-200 px-1 py-1 text-center font-semibold whitespace-nowrap">최초입사일</th>
                  <th rowSpan={2} className="border border-slate-200 px-1 py-1 text-center font-semibold whitespace-nowrap">최근승진일</th>
                  <th rowSpan={2} className="border border-slate-200 px-1 py-1 text-center font-semibold whitespace-nowrap">
                    연장(h)
                  </th>
                  <th colSpan={hideRefColumns ? 3 : 5} className="border border-slate-200 py-1 px-1.5 text-center font-semibold bg-slate-100 text-slate-700 whitespace-nowrap">
                    {baseYear}년 현행(기초) 급여 내역
                  </th>
                  <th colSpan={5} className="border border-slate-200 py-1 px-1.5 text-center font-semibold bg-blue-50 text-blue-900 whitespace-nowrap">
                    {targetYear}년 기본급 인상 산정 및 확정 (Step 1 · 2)
                  </th>
                  <th colSpan={hideRefColumns ? 4 : 6} className="border border-slate-200 py-1 px-1.5 text-center font-semibold bg-emerald-50/70 text-emerald-950 whitespace-nowrap">
                    {targetYear}년 적용 급여 및 연간 추가 소요액
                  </th>
                </tr>
                <tr className="bg-slate-50 text-slate-700 border-b border-slate-200">
                  <th className="border border-slate-200 px-1.5 py-1 text-center font-semibold bg-slate-100 whitespace-nowrap">
                    {baseYear}년 기본급
                  </th>
                  {!hideRefColumns && (
                    <th className="border border-slate-200 px-1.5 py-1 text-center font-semibold bg-slate-100 whitespace-nowrap">통상시급</th>
                  )}
                  {!hideRefColumns && (
                    <th className="border border-slate-200 px-1.5 py-1 text-center font-semibold bg-slate-100 whitespace-nowrap">연장수당</th>
                  )}
                  <th className="border border-slate-200 px-1.5 py-1 text-center font-semibold bg-slate-100 whitespace-nowrap">현행 월급여</th>
                  <th className="border border-slate-200 px-1.5 py-1 text-center font-semibold bg-slate-100 whitespace-nowrap">현행 연급여</th>

                  <th className="border border-slate-200 px-1 py-1 text-center font-semibold bg-blue-50 text-blue-900 whitespace-nowrap">
                    등급
                  </th>
                  <th className="border border-slate-200 px-1 py-1 text-center font-semibold bg-blue-50 text-blue-900 whitespace-nowrap">
                    인상률(%)
                  </th>
                  <th className="border border-slate-200 px-1.5 py-1 text-center font-semibold bg-blue-50 text-blue-900 whitespace-nowrap">
                    1차 산정
                  </th>
                  <th className="border border-slate-200 px-1.5 py-1 text-center font-bold bg-blue-100/90 text-blue-950 whitespace-nowrap">
                    {targetYear}년 확정 기본급
                  </th>
                  <th className="border border-slate-200 px-1.5 py-1 text-center font-semibold bg-blue-50 text-blue-900 whitespace-nowrap">
                    기본급 인상액
                  </th>

                  {!hideRefColumns && (
                    <th className="border border-slate-200 px-1.5 py-1 text-center font-semibold bg-emerald-50/70 text-emerald-950 whitespace-nowrap">
                      차기 시급
                    </th>
                  )}
                  {!hideRefColumns && (
                    <th className="border border-slate-200 px-1.5 py-1 text-center font-semibold bg-emerald-50/70 text-emerald-950 whitespace-nowrap">
                      차기 연장
                    </th>
                  )}
                  <th className="border border-slate-200 px-1.5 py-1 text-center font-semibold bg-emerald-50/70 text-emerald-950 whitespace-nowrap">
                    차기 월급여
                  </th>
                  <th className="border border-slate-200 px-1.5 py-1 text-center font-semibold bg-emerald-50/70 text-emerald-950 whitespace-nowrap">
                    차기 연급여
                  </th>
                  <th className="border border-slate-200 px-1.5 py-1 text-center font-semibold bg-emerald-50/70 text-emerald-950 whitespace-nowrap">
                    급여인상액(연)
                  </th>
                  <th className="border border-slate-200 px-1.5 py-1 text-center font-semibold bg-emerald-50/70 text-emerald-950 whitespace-nowrap">
                    총인상률
                  </th>
                </tr>
              </thead>

              <tbody>
                {filteredEmployees.length === 0 ? (
                  <tr>
                    <td colSpan={hideRefColumns ? 22 : 26} className="py-8 text-center text-xs text-slate-500">
                      조건에 해당하는 직원이 없습니다. 필터를 초기화하거나 [+ 직원 추가]를 눌러주세요.
                    </td>
                  </tr>
                ) : (
                  filteredEmployees.map((emp, rowIdx) => {
                    const isUnderMinWage = emp.nextHourlyWage < currentYearData.minHourlyWage;
                    const isPromoted = Boolean(emp.isPromoted);
                    const isSelectedRow = selectedRowId === emp.id;
                    const isEditingThis = editingCell?.id === emp.id;
                    const displayConfirmedVal = isEditingThis
                      ? editingCell.value
                      : formatNum(emp.confirmedSalary);
                    const isEditingRaiseThis = editingRaiseCell?.id === emp.id;
                    const formattedBaseRaise = `${emp.baseRaiseAmount >= 0 ? '+' : ''}${formatNum(emp.baseRaiseAmount)}`;
                    const displayRaiseVal = isEditingRaiseThis
                      ? editingRaiseCell.value
                      : formattedBaseRaise;

                    return (
                      <tr
                        key={emp.id}
                        onClick={() => setSelectedRowId(emp.id)}
                        onFocus={() => setSelectedRowId(emp.id)}
                        style={
                          isSelectedRow
                            ? { backgroundColor: 'rgba(59, 130, 246, 0.14)' }
                            : isPromoted
                            ? { backgroundColor: 'rgba(254, 240, 138, 0.45)' }
                            : undefined
                        }
                        className={`transition-colors ${
                          isSelectedRow
                            ? 'border-y border-blue-300 [&>td]:border-t-blue-300 [&>td]:border-b-blue-300'
                            : isPromoted
                            ? `border-b border-slate-200 ${
                                isUnderMinWage ? 'ring-1 ring-inset ring-red-400' : ''
                              }`
                            : isUnderMinWage
                            ? 'border-b border-slate-200 bg-red-50/90 hover:bg-red-100/70'
                            : 'border-b border-slate-200 hover:bg-slate-50/90'
                        }`}
                      >
                        <td className="border border-slate-200 px-0.5 py-1 text-center">
                          <input
                            type="checkbox"
                            disabled={isLocked}
                            checked={selectedIds.has(emp.id)}
                            onChange={e => {
                              const next = new Set(selectedIds);
                              if (e.target.checked) next.add(emp.id);
                              else next.delete(emp.id);
                              setSelectedIds(next);
                            }}
                          />
                        </td>
                        <td className="border border-slate-200 px-1.5 py-1 text-center font-num text-slate-500 whitespace-nowrap">
                          {emp.no}
                        </td>
                        <td className="border border-slate-200 px-1 py-0.5">
                          <select
                            disabled={isLocked}
                            value={emp.jobType}
                            onChange={e =>
                              handleUpdateEmpField(emp.id, 'jobType', e.target.value as JobType)
                            }
                            className="w-full bg-transparent text-[11px] focus:outline-none cursor-pointer"
                          >
                            <option value="사무직">사무직</option>
                            <option value="생산직">생산직</option>
                          </select>
                        </td>
                        <td className="border border-slate-200 px-1 py-0.5 min-w-[44px]">
                          <input
                            type="text"
                            disabled={isLocked}
                            value={emp.dept}
                            onChange={e => handleUpdateEmpField(emp.id, 'dept', e.target.value)}
                            className="w-full bg-transparent px-0 py-0.5 text-[11px] focus:bg-white focus:outline-none focus:ring-1 focus:ring-blue-500 rounded"
                          />
                        </td>
                        <td
                          className="border border-slate-200 px-1.5 py-0.5"
                          title={emp.visaType ? `${emp.visaType} 비자` : undefined}
                        >
                          <input
                            type="text"
                            disabled={isLocked}
                            value={emp.name}
                            title={emp.visaType ? `${emp.visaType} 비자` : undefined}
                            onChange={e => handleUpdateEmpField(emp.id, 'name', e.target.value)}
                            className="w-full bg-transparent px-0 py-0.5 text-[11px] font-semibold text-slate-900 focus:bg-white focus:outline-none focus:ring-1 focus:ring-blue-500 rounded"
                          />
                        </td>
                        <td className="border border-slate-200 px-0.5 py-0.5 min-w-[56px]">
                          <input
                            type="text"
                            list="rankOptions"
                            disabled={isLocked}
                            value={emp.rank}
                            onChange={e => handleUpdateEmpField(emp.id, 'rank', e.target.value)}
                            title={isPromoted ? '승진 후 새 직급을 선택하거나 직접 입력하세요' : '직급 입력 또는 선택'}
                            className={`w-full px-0 py-0.5 text-[11.5px] text-center focus:bg-white focus:outline-none focus:ring-1 focus:ring-blue-500 rounded ${
                              isPromoted
                                ? 'bg-amber-100/90 border border-amber-400 font-bold text-amber-950'
                                : 'bg-transparent text-slate-800'
                            }`}
                          />
                        </td>
                        <td className="border border-slate-200 px-0.5 py-0.5 text-center">
                          <button
                            type="button"
                            disabled={isLocked}
                            onClick={() => handleTogglePromotion(emp.id)}
                            title={
                              isPromoted
                                ? `${targetYear}-01-01 승진 지정됨 (클릭 시 해제 및 기존 승진일 복구)`
                                : `${targetYear}-01-01 승진 대상자로 지정`
                            }
                            className={`inline-flex items-center justify-center py-0.5 rounded text-[10px] font-semibold transition-colors whitespace-nowrap disabled:opacity-50 cursor-pointer ${
                              isPromoted
                                ? 'px-1 bg-amber-400/90 text-amber-950 border border-amber-500 hover:bg-amber-400'
                                : 'px-1.5 bg-white/80 text-slate-600 border border-slate-300 hover:border-amber-400 hover:text-amber-800 hover:bg-amber-50'
                            }`}
                          >
                            {isPromoted ? '1/1승진' : '승진'}
                          </button>
                        </td>
                        <td className="border border-slate-200 px-0.5 py-0.5">
                          <input
                            type="text"
                            maxLength={10}
                            placeholder="YYYY-MM-DD"
                            disabled={isLocked}
                            value={emp.hireDate || ''}
                            onChange={e => handleUpdateEmpField(emp.id, 'hireDate', e.target.value)}
                            onBlur={e => handleUpdateEmpField(emp.id, 'hireDate', normalizeDateString(e.target.value))}
                            className="w-full bg-transparent px-0 py-0.5 text-[11.5px] text-center font-num text-slate-800 focus:bg-white focus:outline-none focus:ring-1 focus:ring-blue-500 rounded"
                          />
                        </td>
                        <td className="border border-slate-200 px-0.5 py-0.5">
                          <input
                            type="text"
                            maxLength={10}
                            placeholder="YYYY-MM-DD"
                            disabled={isLocked}
                            value={emp.promoDate || ''}
                            onChange={e => handleUpdateEmpField(emp.id, 'promoDate', e.target.value)}
                            onBlur={e => handleUpdateEmpField(emp.id, 'promoDate', normalizeDateString(e.target.value))}
                            className={`w-full bg-transparent px-0 py-0.5 text-[11.5px] text-center font-num focus:bg-white focus:outline-none focus:ring-1 focus:ring-blue-500 rounded ${
                              isPromoted ? 'font-bold text-amber-950' : 'text-slate-800'
                            }`}
                          />
                        </td>
                        <td className="border border-slate-200 px-1 py-0.5">
                          <input
                            type="number"
                            disabled={isLocked}
                            value={emp.overtimeHours}
                            onChange={e =>
                              handleUpdateEmpField(emp.id, 'overtimeHours', Number(e.target.value) || 0)
                            }
                            className="w-full bg-transparent px-0 py-0.5 text-[11.5px] text-right font-num focus:bg-white focus:outline-none focus:ring-1 focus:ring-blue-500 rounded"
                          />
                        </td>

                        {/* 현행 급여 5개 표시 (자격수당·기타수당은 내부 계산/DB/엑셀 유지, 화면 숨김) */}
                        <td className="border border-slate-200 px-1.5 py-0.5">
                          <input
                            type="text"
                            disabled={isLocked}
                            value={formatNum(emp.baseSalary)}
                            onChange={e => {
                              const num = Math.floor(Number(e.target.value.replace(/[^0-9]/g, '')) || 0);
                              handleUpdateEmpField(emp.id, 'baseSalary', num);
                            }}
                            className="w-full bg-transparent px-0 py-0.5 text-[11.5px] text-right font-num focus:bg-white focus:outline-none focus:ring-1 focus:ring-blue-500 rounded"
                          />
                        </td>
                        {!hideRefColumns && (
                          <td className="border border-slate-200 px-1.5 py-1 text-right font-num text-slate-600 whitespace-nowrap">
                            {formatNum(emp.currentHourlyWage)}
                          </td>
                        )}
                        {!hideRefColumns && (
                          <td className="border border-slate-200 px-1.5 py-1 text-right font-num text-slate-600 whitespace-nowrap">
                            {formatNum(emp.currentOvertimePay)}
                          </td>
                        )}
                        <td className="border border-slate-200 px-1.5 py-1 text-right font-num font-medium text-slate-800 whitespace-nowrap">
                          {formatNum(emp.currentMonthlyPay)}
                        </td>
                        <td className="border border-slate-200 px-1.5 py-1 text-right font-num text-slate-700 whitespace-nowrap">
                          {formatNum(emp.currentAnnualPay)}
                        </td>

                        {/* 등급 & 인상률 & 1차산정 & 확정 기본급(Input) & 기본급 인상액 */}
                        <td className={`border border-slate-200 px-0.5 py-0.5 ${isSelectedRow || isPromoted ? '' : 'bg-blue-50/30'}`}>
                          <select
                            disabled={isLocked}
                            value={emp.grade}
                            onFocus={() => setSelectedRowId(emp.id)}
                            onChange={e =>
                              handleUpdateEmpField(emp.id, 'grade', e.target.value as GradeType)
                            }
                            className={`w-full bg-transparent text-[11.5px] font-bold text-center focus:outline-none cursor-pointer disabled:opacity-100 ${
                              GRADE_TEXT_COLOR_CLASS[emp.grade] || 'text-gray-900'
                            }`}
                          >
                            {(['S', 'A', 'B', 'C', 'D'] as GradeType[]).map(g => (
                              <option
                                key={g}
                                value={g}
                                className={`font-bold bg-white ${GRADE_TEXT_COLOR_CLASS[g]}`}
                              >
                                {g}
                              </option>
                            ))}
                          </select>
                        </td>
                        <td className="border border-slate-200 px-1 py-1 text-right font-num font-semibold whitespace-nowrap">
                          <span className={emp.isManual ? 'text-amber-700' : 'text-blue-700'}>
                            {emp.appliedRate.toFixed(2)}%
                          </span>
                        </td>
                        <td className={`border border-slate-200 px-1.5 py-1 text-right text-[11.5px] font-bold font-num text-slate-900 whitespace-nowrap ${isSelectedRow || isPromoted ? '' : 'bg-blue-50/30'}`}>
                          {formatNum(emp.step1Salary)}
                        </td>
                        <td className={`border border-slate-200 px-1 py-0.5 ${isSelectedRow || isPromoted ? '' : 'bg-blue-50/80'}`}>
                          <input
                            ref={el => {
                              confirmedInputRefs.current[rowIdx] = el;
                            }}
                            type="text"
                            disabled={isLocked}
                            value={displayConfirmedVal}
                            onFocus={e => {
                              setSelectedRowId(emp.id);
                              setEditingCell({ id: emp.id, value: formatNum(emp.confirmedSalary) });
                              e.target.select();
                            }}
                            onChange={e => {
                              const rawDigits = e.target.value.replace(/[^0-9]/g, '');
                              const formatted = rawDigits ? Number(rawDigits).toLocaleString('ko-KR') : '';
                              setEditingCell({ id: emp.id, value: formatted });
                              commitConfirmedSalary(emp.id, formatted);
                            }}
                            onBlur={() => {
                              if (editingCell && editingCell.id === emp.id) {
                                commitConfirmedSalary(emp.id, editingCell.value);
                                setEditingCell(null);
                              }
                            }}
                            onKeyDown={e => handleConfirmedKeyDown(e, rowIdx, emp.id)}
                            className="w-full px-1.5 py-0.5 text-[11.5px] font-bold font-num text-right text-blue-900 bg-white border border-blue-300 rounded focus:outline-none focus:border-blue-700 focus:ring-2 focus:ring-blue-500/20 disabled:bg-transparent disabled:border-transparent"
                          />
                        </td>
                        <td className={`border border-slate-200 px-1 py-0.5 ${isSelectedRow || isPromoted ? '' : 'bg-blue-50/30'}`}>
                          <div className="flex items-center gap-0.5">
                            <input
                              type="text"
                              inputMode="numeric"
                              disabled={isLocked}
                              value={displayRaiseVal}
                              onFocus={e => {
                                setSelectedRowId(emp.id);
                                setEditingRaiseCell({ id: emp.id, value: String(emp.baseRaiseAmount) });
                                e.target.select();
                              }}
                              onChange={e => {
                                const cleaned = e.target.value.replace(/[^0-9,-]/g, '');
                                setEditingRaiseCell({ id: emp.id, value: cleaned });
                                const numericOnly = cleaned.replace(/,/g, '');
                                if (numericOnly !== '' && numericOnly !== '-') {
                                  const parsed = Math.trunc(Number(numericOnly));
                                  if (!isNaN(parsed)) {
                                    commitBaseRaiseAmount(emp.id, parsed);
                                  }
                                }
                              }}
                              onBlur={() => {
                                if (editingRaiseCell && editingRaiseCell.id === emp.id) {
                                  const cleaned = editingRaiseCell.value.replace(/[^0-9-]/g, '');
                                  const parsed =
                                    cleaned === '' || cleaned === '-' ? 0 : Math.trunc(Number(cleaned) || 0);
                                  commitBaseRaiseAmount(emp.id, parsed);
                                  setEditingRaiseCell(null);
                                }
                              }}
                              onKeyDown={e => handleBaseRaiseKeyDown(e, emp.id, emp.baseRaiseAmount)}
                              title={
                                isLocked
                                  ? '확정 잠금 상태입니다'
                                  : '기본급 인상액 수기 입력 또는 ↑/↓ 키·화살표 버튼으로 ±1,000원 조정'
                              }
                              className={`w-full min-w-0 px-1 py-0.5 text-[11.5px] font-semibold font-num text-right bg-white/90 border border-slate-300/90 rounded focus:outline-none focus:border-blue-600 focus:ring-2 focus:ring-blue-500/20 disabled:bg-transparent disabled:border-transparent ${
                                emp.baseRaiseAmount >= 0 ? 'text-blue-700' : 'text-red-600'
                              }`}
                            />
                            <div className="flex flex-col shrink-0">
                              <button
                                type="button"
                                tabIndex={-1}
                                disabled={isLocked}
                                onMouseDown={e => e.preventDefault()}
                                onClick={e => {
                                  e.stopPropagation();
                                  setSelectedRowId(emp.id);
                                  handleStepBaseRaise(emp.id, 1000, false);
                                }}
                                title="+1,000원 인상"
                                aria-label="기본급 인상액 1,000원 증가"
                                className="w-3.5 h-[11px] flex items-center justify-center text-[7px] leading-none text-slate-500 hover:text-blue-700 hover:bg-blue-100 bg-slate-100 border border-slate-300 rounded-t disabled:opacity-30 disabled:cursor-not-allowed cursor-pointer"
                              >
                                ▲
                              </button>
                              <button
                                type="button"
                                tabIndex={-1}
                                disabled={isLocked}
                                onMouseDown={e => e.preventDefault()}
                                onClick={e => {
                                  e.stopPropagation();
                                  setSelectedRowId(emp.id);
                                  handleStepBaseRaise(emp.id, -1000, false);
                                }}
                                title="-1,000원 감액"
                                aria-label="기본급 인상액 1,000원 감소"
                                className="w-3.5 h-[11px] flex items-center justify-center text-[7px] leading-none text-slate-500 hover:text-blue-700 hover:bg-blue-100 bg-slate-100 border border-t-0 border-slate-300 rounded-b disabled:opacity-30 disabled:cursor-not-allowed cursor-pointer"
                              >
                                ▼
                              </button>
                            </div>
                          </div>
                        </td>

                        {/* 차기 급여 6개 (참고열 숨김 시 4개) */}
                        {!hideRefColumns && (
                          <td
                            className={`border border-slate-200 px-1.5 py-1 text-right font-num font-semibold whitespace-nowrap ${
                              isUnderMinWage ? 'text-red-700' : 'text-slate-800'
                            }`}
                          >
                            {formatNum(emp.nextHourlyWage)}
                            {isUnderMinWage && (
                              <span className="text-[10px] font-bold text-red-600 ml-0.5" title="최저시급 미달">
                                !미달
                              </span>
                            )}
                          </td>
                        )}
                        {!hideRefColumns && (
                          <td className="border border-slate-200 px-1.5 py-1 text-right font-num text-slate-600 whitespace-nowrap">
                            {formatNum(emp.nextOvertimePay)}
                          </td>
                        )}
                        <td className="border border-slate-200 px-1.5 py-1 text-right font-num font-semibold text-emerald-900 whitespace-nowrap">
                          {formatNum(emp.nextMonthlyPay)}
                        </td>
                        <td className="border border-slate-200 px-1.5 py-1 text-right font-num font-semibold text-emerald-950 whitespace-nowrap">
                          {formatNum(emp.nextAnnualPay)}
                        </td>
                        <td className="border border-slate-200 px-1.5 py-1 text-right font-num font-bold text-indigo-700 whitespace-nowrap">
                          {emp.annualRaiseAmount >= 0 ? '+' : ''}
                          {formatNum(emp.annualRaiseAmount)}
                        </td>
                        <td className="border border-slate-200 px-1.5 py-1 text-right font-num font-semibold text-indigo-700 whitespace-nowrap">
                          {emp.totalRaiseRate.toFixed(2)}%
                        </td>
                      </tr>
                    );
                  })
                )}
              </tbody>

              {/* Table Footer Totals */}
              <tfoot className="bg-slate-100 font-bold text-slate-900 border-t-2 border-slate-300">
                <tr>
                  <td colSpan={10} className="border border-slate-200 py-1.5 px-2 text-center bg-slate-200/70 whitespace-nowrap">
                    합계 / 평균 ({summary.count}명)
                  </td>
                  <td className="border border-slate-200 px-1.5 py-1.5 text-right font-num whitespace-nowrap">
                    {formatNum(summary.sumBaseSalary)}
                  </td>
                  {!hideRefColumns && (
                    <td className="border border-slate-200 px-1.5 py-1.5 text-right font-num text-slate-600 whitespace-nowrap">
                      {formatNum(summary.avgCurHourly)}
                    </td>
                  )}
                  {!hideRefColumns && (
                    <td className="border border-slate-200 px-1.5 py-1.5 text-right font-num whitespace-nowrap">
                      {formatNum(summary.sumCurOvertime)}
                    </td>
                  )}
                  <td className="border border-slate-200 px-1.5 py-1.5 text-right font-num whitespace-nowrap">
                    {formatNum(summary.sumCurMonthly)}
                  </td>
                  <td className="border border-slate-200 px-1.5 py-1.5 text-right font-num whitespace-nowrap">
                    {formatNum(summary.sumCurAnnual)}
                  </td>
                  <td className="border border-slate-200 px-1 py-1.5 text-center"></td>
                  <td className="border border-slate-200 px-1.5 py-1.5 text-right font-num text-blue-800 whitespace-nowrap">
                    {summary.avgBaseRate.toFixed(2)}%
                  </td>
                  <td className="border border-slate-200 px-1.5 py-1.5 text-right font-bold font-num text-slate-900 whitespace-nowrap">
                    {formatNum(summary.sumStep1)}
                  </td>
                  <td className="border border-slate-200 px-1.5 py-1.5 text-right font-num text-blue-950 bg-blue-100/70 whitespace-nowrap">
                    {formatNum(summary.sumConfirmed)}
                  </td>
                  <td className="border border-slate-200 px-1.5 py-1.5 text-right font-num text-blue-800 whitespace-nowrap">
                    {summary.sumBaseRaise >= 0 ? '+' : ''}
                    {formatNum(summary.sumBaseRaise)}
                  </td>
                  {!hideRefColumns && (
                    <td className="border border-slate-200 px-1.5 py-1.5 text-right font-num whitespace-nowrap">
                      {formatNum(summary.avgNextHourly)}
                    </td>
                  )}
                  {!hideRefColumns && (
                    <td className="border border-slate-200 px-1.5 py-1.5 text-right font-num whitespace-nowrap">
                      {formatNum(summary.sumNextOvertime)}
                    </td>
                  )}
                  <td className="border border-slate-200 px-1.5 py-1.5 text-right font-num text-emerald-900 whitespace-nowrap">
                    {formatNum(summary.sumNextMonthly)}
                  </td>
                  <td className="border border-slate-200 px-1.5 py-1.5 text-right font-num text-emerald-950 whitespace-nowrap">
                    {formatNum(summary.sumNextAnnual)}
                  </td>
                  <td className="border border-slate-200 px-1.5 py-1.5 text-right font-num text-indigo-800 whitespace-nowrap">
                    {summary.sumAnnualRaise >= 0 ? '+' : ''}
                    {formatNum(summary.sumAnnualRaise)}
                  </td>
                  <td className="border border-slate-200 px-1.5 py-1.5 text-right font-num text-indigo-800 whitespace-nowrap">
                    {summary.avgTotalRate.toFixed(2)}%
                  </td>
                </tr>
              </tfoot>
            </table>
          </div>
        </section>
      </main>

      {/* Google Sheets DB Modal */}
      {isDbModalOpen && (
        <div className="fixed inset-0 bg-slate-900/50 flex items-center justify-center z-50 p-4">
          <div className="bg-white border border-slate-200 rounded-lg max-w-2xl w-full p-5 space-y-4 shadow-xl">
            <div className="flex items-center justify-between border-b border-slate-200 pb-3">
              <div className="flex items-center gap-2">
                <Database className="w-4 h-4 text-slate-700" />
                <h2 className="text-sm font-bold text-slate-900">
                  Google Sheets DB 연동 설정 (Google Apps Script API)
                </h2>
              </div>
              <button
                onClick={() => setIsDbModalOpen(false)}
                className="text-slate-400 hover:text-slate-700 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="space-y-3 text-xs text-slate-600">
              <div>
                <label className="block font-semibold text-slate-800 mb-1">
                  Google Apps Script 웹 앱 URL
                </label>
                <input
                  type="url"
                  value={gasUrlDraft}
                  onChange={e => setGasUrlDraft(e.target.value)}
                  placeholder="https://script.google.com/macros/s/.../exec"
                  className="w-full px-3 py-2 text-xs border border-slate-300 rounded focus:outline-none focus:border-blue-600 font-num"
                />
                <p className="mt-1 text-[11px] text-slate-500">
                  URL을 입력하고 저장하면 상단 [DB에서 연도 불러오기] 및 [DB에 저장 및 확정] 버튼이 활성화됩니다.
                  URL 미설정 시에도 모든 연도별 시뮬레이션 데이터는 로컬 브라우저(localStorage)에 자동 저장됩니다.
                </p>
              </div>

              <div className="bg-slate-50 border border-slate-200 rounded p-3 space-y-2">
                <div className="flex items-center justify-between">
                  <span className="font-semibold text-slate-800">
                    Google Sheets 연동용 Apps Script 코드 (복사하여 붙여넣기)
                  </span>
                  <button
                    onClick={() => {
                      navigator.clipboard.writeText(GAS_SCRIPT_SAMPLE);
                      setCopiedScript(true);
                      setTimeout(() => setCopiedScript(false), 2000);
                    }}
                    className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium bg-white border border-slate-300 rounded hover:bg-slate-100 cursor-pointer"
                  >
                    {copiedScript ? <Check className="w-3 h-3 text-emerald-600" /> : <Copy className="w-3 h-3" />}
                    <span>{copiedScript ? '복사됨' : '스크립트 복사'}</span>
                  </button>
                </div>
                <pre className="text-[10.5px] font-num bg-slate-900 text-slate-200 p-2.5 rounded overflow-x-auto max-h-36 leading-relaxed">
                  {GAS_SCRIPT_SAMPLE}
                </pre>
              </div>

              {/* HR Evaluation System (dshr-evsystem) Section */}
              <div className="pt-3 border-t border-slate-200 space-y-2.5">
                <div className="flex items-center justify-between">
                  <h3 className="text-xs font-bold text-indigo-950 flex items-center gap-1.5">
                    <Award className="w-3.5 h-3.5 text-indigo-700" />
                    <span>인사평가 DB 연동 (Google Sheets / Apps Script)</span>
                  </h3>
                  <span className="text-[11px] font-semibold text-indigo-800 bg-indigo-50 border border-indigo-200 px-2 py-0.5 rounded font-num">
                    현재 적용연도({targetYear}년) 기준 → {baseYear}년 인사평가 결과 자동 조회
                  </span>
                </div>

                <div>
                  <label className="block font-semibold text-slate-800 mb-1">
                    인사평가 Apps Script 웹 앱 URL
                  </label>
                  <input
                    type="url"
                    value={evalGasUrlDraft}
                    onChange={e => setEvalGasUrlDraft(e.target.value)}
                    placeholder="https://script.google.com/macros/s/.../exec"
                    className="w-full px-3 py-1.5 text-xs border border-slate-300 rounded focus:outline-none focus:border-indigo-600 font-num"
                  />
                </div>

                <div className="flex flex-wrap items-center justify-between gap-2 pt-0.5">
                  <p className="text-[11px] text-slate-500">
                    모든 웹 앱 URL은 코드에 하드코딩되지 않고 브라우저(<code className="font-num">localStorage</code>)에만 안전하게 저장됩니다.
                  </p>
                  <div className="flex items-center gap-1.5 shrink-0">
                    {evalGasUrl && (
                      <button
                        type="button"
                        onClick={() => {
                          localStorage.removeItem(EVAL_GAS_URL_KEY);
                          const fallbackEvalUrl = DEFAULT_EVAL_DB_URL.trim();
                          setEvalGasUrlDraft(fallbackEvalUrl);
                          setEvalGasUrl(fallbackEvalUrl);
                          showNotice(
                            fallbackEvalUrl
                              ? '브라우저 저장 URL을 초기화하고 코드 내장 기본 인사평가 DB URL로 복원했습니다.'
                              : '인사평가 DB 연동 URL이 해제되었습니다.',
                            'info'
                          );
                        }}
                        className="px-2.5 py-1 text-[11px] text-red-600 hover:bg-red-50 rounded cursor-pointer whitespace-nowrap"
                      >
                        평가 연동 해제
                      </button>
                    )}
                    <button
                      type="button"
                      disabled={isTestingEvalUrl}
                      onClick={handleTestAndSaveEvalDb}
                      className="px-3 py-1.5 text-xs font-semibold text-indigo-950 bg-indigo-100 hover:bg-indigo-200 border border-indigo-300 rounded transition-colors cursor-pointer whitespace-nowrap disabled:opacity-50"
                    >
                      {isTestingEvalUrl ? '연결 테스트 중...' : '연결 테스트 및 저장'}
                    </button>
                  </div>
                </div>
              </div>
            </div>

            <div className="flex items-center justify-end gap-2 pt-2 border-t border-slate-100">
              <button
                onClick={() => {
                  localStorage.removeItem(GAS_URL_KEY);
                  const fallbackWageUrl = DEFAULT_WAGE_DB_URL.trim();
                  setGasUrlDraft(fallbackWageUrl);
                  setGasUrl(fallbackWageUrl);
                  setIsDbModalOpen(false);
                  showNotice(
                    fallbackWageUrl
                      ? '브라우저 저장 URL을 초기화하고 코드 내장 기본 DB URL로 복원했습니다.'
                      : 'Google Sheets DB 연동이 해제되었습니다.',
                    'info'
                  );
                }}
                className="px-3 py-1.5 text-xs text-red-600 hover:bg-red-50 rounded cursor-pointer"
              >
                연동 해제
              </button>
              <button
                onClick={() => setIsDbModalOpen(false)}
                className="px-3 py-1.5 text-xs text-slate-600 bg-slate-100 hover:bg-slate-200 rounded cursor-pointer"
              >
                취소
              </button>
              <button
                onClick={handleSaveGasUrl}
                className="px-4 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded cursor-pointer"
              >
                URL 저장
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Admin PIN Verification Lock Modal */}
      {!isPinVerified && (
        <div className="fixed inset-0 bg-slate-900/75 backdrop-blur-sm flex items-center justify-center z-[100] p-4">
          <div className="bg-white border border-slate-200 rounded-lg max-w-md w-full p-6 space-y-4 shadow-2xl">
            <div className="flex items-center justify-between border-b border-slate-200 pb-3">
              <div className="flex items-center gap-2">
                <div className="w-7 h-7 rounded bg-slate-900 text-white flex items-center justify-center">
                  <Lock className="w-3.5 h-3.5" />
                </div>
                <div>
                  <h2 className="text-sm font-bold text-slate-900">
                    관리자 접근 비밀번호(PIN) 확인
                  </h2>
                  <p className="text-[11px] text-slate-500">
                    대성스틸 임금인상 시뮬레이터 보안 잠금
                  </p>
                </div>
              </div>
              <span
                className={`text-[11px] font-semibold px-2 py-0.5 rounded border ${
                  gasUrl
                    ? 'bg-emerald-50 text-emerald-800 border-emerald-200'
                    : 'bg-amber-50 text-amber-800 border-amber-200'
                }`}
              >
                {gasUrl ? 'DB 연결 준비됨' : 'DB URL 미설정'}
              </span>
            </div>

            <form onSubmit={handleVerifyPin} className="space-y-3.5">
              <p className="text-xs text-slate-600 leading-relaxed">
                급여 데이터 보호를 위해 Google Sheets(<code className="font-num">설정</code> 탭 또는 스크립트 속성)에 등록된 관리자 비밀번호(PIN)를 입력해주세요. 인증은 현재 브라우저 탭이 닫히기 전까지 유지됩니다.
              </p>

              <div>
                <label className="block text-xs font-semibold text-slate-800 mb-1">
                  관리자 비밀번호 (PIN)
                </label>
                <input
                  type="password"
                  autoFocus
                  value={pinInput}
                  onChange={e => {
                    setPinInput(e.target.value);
                    if (pinError) setPinError('');
                  }}
                  placeholder="비밀번호(PIN) 입력"
                  className="w-full px-3 py-2 text-sm font-bold tracking-widest text-center border border-slate-300 rounded focus:outline-none focus:border-blue-600 focus:ring-2 focus:ring-blue-500/20 font-num"
                />
              </div>

              {(!gasUrl || showPinUrlInput) && (
                <div className="bg-slate-50 border border-slate-200 rounded p-2.5 space-y-1.5">
                  <label className="block text-[11px] font-semibold text-slate-700">
                    임금 시뮬레이터 Apps Script 웹 앱 URL
                  </label>
                  <input
                    type="url"
                    value={gasUrlDraft}
                    onChange={e => setGasUrlDraft(e.target.value)}
                    placeholder="https://script.google.com/macros/s/.../exec"
                    className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded focus:outline-none focus:border-blue-600 font-num"
                  />
                  <p className="text-[10.5px] text-slate-500">
                    코드 상단 <code className="font-num">DEFAULT_WAGE_DB_URL</code>에 URL을 내장해두면 다른 PC에서도 이 입력란 없이 바로 PIN만 입력해 접속할 수 있습니다.
                  </p>
                </div>
              )}

              {pinError && (
                <div className="px-3 py-2 rounded bg-red-50 border border-red-200 text-xs text-red-700 flex items-start gap-2">
                  <AlertTriangle className="w-4 h-4 text-red-600 shrink-0 mt-0.5" />
                  <span className="leading-snug">{pinError}</span>
                </div>
              )}

              <div className="flex items-center justify-between pt-1">
                <button
                  type="button"
                  onClick={() => setShowPinUrlInput(prev => !prev)}
                  className="text-[11px] text-slate-500 hover:text-slate-800 underline cursor-pointer"
                >
                  {showPinUrlInput ? 'DB URL 입력란 닫기' : 'DB URL 직접 설정/변경'}
                </button>

                <div className="flex items-center gap-2">
                  {!gasUrl && !gasUrlDraft.trim() && (
                    <button
                      type="button"
                      onClick={() => {
                        try {
                          sessionStorage.setItem(PIN_VERIFIED_SESSION_KEY, 'true');
                        } catch {
                          // Ignore
                        }
                        setIsPinVerified(true);
                        setPinError('');
                        showNotice('DB 미연결 상태이므로 로컬 샘플 모드로 진입했습니다.', 'info');
                      }}
                      className="px-3 py-2 text-xs font-medium text-slate-600 bg-slate-100 hover:bg-slate-200 rounded transition-colors cursor-pointer"
                    >
                      로컬 샘플 모드로 열기
                    </button>
                  )}
                  <button
                    type="submit"
                    disabled={isVerifyingPin}
                    className="px-5 py-2 text-xs font-semibold text-white bg-slate-900 hover:bg-slate-800 rounded transition-colors disabled:opacity-50 cursor-pointer"
                  >
                    {isVerifyingPin ? 'PIN 확인 중...' : '확인 및 잠금 해제'}
                  </button>
                </div>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* Confirmation Modal for Final Lock & Next-Year Rollover / Emergency Unlock */}
      {confirmModal && (
        <div className="fixed inset-0 bg-slate-900/50 flex items-center justify-center z-50 p-4">
          <div className="bg-white border border-slate-200 rounded-lg max-w-md w-full p-5 space-y-4 shadow-xl">
            <div className="flex items-center justify-between border-b border-slate-200 pb-3">
              <div className="flex items-center gap-2">
                {confirmModal === 'lock' ? (
                  <Lock className="w-4 h-4 text-blue-700" />
                ) : (
                  <Unlock className="w-4 h-4 text-amber-700" />
                )}
                <h2 className="text-sm font-bold text-slate-900">
                  {confirmModal === 'lock'
                    ? `${targetYear}년 데이터 잠금 및 차년도 세팅 확인`
                    : `${targetYear}년 확정 잠금 해제 확인`}
                </h2>
              </div>
              <button
                type="button"
                onClick={() => setConfirmModal(null)}
                className="text-slate-400 hover:text-slate-700 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            {confirmModal === 'lock' ? (
              <div className="space-y-2.5 text-xs text-slate-700 leading-relaxed">
                <p className="font-semibold text-slate-900">
                  {targetYear}년 임금인상안을 최종 확정하고 데이터를 잠그시겠습니까?
                </p>
                <p>
                  확정 후에는 <span className="font-semibold text-blue-700">{targetYear}년 데이터가 잠금 처리(확정여부 &apos;Y&apos;)</span>되며,{' '}
                  <span className="font-semibold text-blue-700">{targetYear + 1}년 기초 데이터가 자동 생성</span>됩니다.
                </p>
                <ul className="bg-slate-50 border border-slate-200 rounded p-2.5 text-[11px] text-slate-600 space-y-1 list-disc list-inside">
                  <li>{targetYear}년 시트는 읽기 전용(잠금)으로 전환됩니다.</li>
                  <li>{targetYear}년 확정 기본급이 {targetYear + 1}년 기준 기본급으로 이월됩니다.</li>
                  <li>승진 체크는 해제되고, 변경된 직급과 최근승진일은 그대로 승계됩니다.</li>
                </ul>
              </div>
            ) : (
              <div className="space-y-2.5 text-xs text-slate-700 leading-relaxed">
                <p className="font-semibold text-slate-900">
                  {targetYear}년 확정 잠금을 해제하고 수정 가능한 상태로 전환하시겠습니까?
                </p>
                <p>
                  잠금을 해제하면 <span className="font-semibold text-amber-800">{targetYear}년 데이터의 확정여부가 &apos;N&apos;(미확정)</span>으로 변경되어 다시 편집 및 저장할 수 있습니다.
                </p>
              </div>
            )}

            <div className="flex items-center justify-end gap-2 pt-2 border-t border-slate-100">
              <button
                type="button"
                onClick={() => setConfirmModal(null)}
                className="px-3.5 py-1.5 text-xs font-medium text-slate-600 bg-slate-100 hover:bg-slate-200 rounded cursor-pointer"
              >
                취소
              </button>
              {confirmModal === 'lock' ? (
                <button
                  type="button"
                  onClick={handleExecuteConfirmAndRollover}
                  className="px-4 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded cursor-pointer"
                >
                  최종 확정 및 차년도 세팅
                </button>
              ) : (
                <button
                  type="button"
                  onClick={handleExecuteUnlockYear}
                  className="px-4 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded cursor-pointer"
                >
                  잠금 해제
                </button>
              )}
            </div>
          </div>
        </div>
      )}

      {/* Floating Toast Notification (Fixed bottom-right, zero layout shift, 2.5s auto fadeout) */}
      {toast && (
        <div
          role="status"
          aria-live="polite"
          style={{ position: 'fixed', bottom: '20px', right: '20px', zIndex: 9999 }}
          className={`max-w-md px-4 py-2.5 rounded-lg border shadow-xl flex items-center gap-2.5 text-xs font-medium transition-all duration-200 ease-out ${
            toast.visible ? 'opacity-100 translate-y-0' : 'opacity-0 translate-y-2 pointer-events-none'
          } ${
            toast.type === 'error'
              ? 'bg-red-950 text-red-50 border-red-700'
              : toast.type === 'success'
              ? 'bg-emerald-950 text-emerald-50 border-emerald-700'
              : 'bg-slate-900 text-slate-50 border-slate-700'
          }`}
        >
          {toast.type === 'error' ? (
            <AlertTriangle className="w-4 h-4 text-red-300 shrink-0" />
          ) : toast.type === 'success' ? (
            <Check className="w-4 h-4 text-emerald-300 shrink-0" />
          ) : (
            <Info className="w-4 h-4 text-blue-300 shrink-0" />
          )}
          <span className="leading-snug">{toast.message}</span>
          <button
            type="button"
            onClick={dismissToast}
            aria-label="알림 닫기"
            className="ml-2 p-0.5 rounded hover:bg-white/15 text-current opacity-80 hover:opacity-100 transition-opacity shrink-0 cursor-pointer"
          >
            <X className="w-3.5 h-3.5" />
          </button>
        </div>
      )}
    </div>
  );
}
