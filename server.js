/**
 * DataPulse SaaS v3.0 — Enhanced
 * Data Lifecycle Intelligence Platform
 * Arabic-First | Enterprise Grade
 */

'use strict';
const express  = require('express');
const multer   = require('multer');
const XLSX     = require('xlsx');
const sqlite3  = require('sqlite3').verbose();
const path     = require('path');
const fs       = require('fs');
const crypto   = require('crypto');

const app  = express();
const PORT = process.env.PORT || 3000;

// ═══════════════════════════════════════════════════════
//  SETUP DIRECTORIES
// ═══════════════════════════════════════════════════════
const UPLOADS_DIR = path.join(__dirname, 'uploads');
const LOGS_DIR    = path.join(__dirname, 'logs');
const DB_PATH     = path.join(__dirname, 'datapulse.db');
[UPLOADS_DIR, LOGS_DIR].forEach(d => fs.existsSync(d) || fs.mkdirSync(d, { recursive: true }));

// ═══════════════════════════════════════════════════════
//  LOGGER
// ═══════════════════════════════════════════════════════
const log = (level, msg, meta = {}) => {
  const entry = { ts: new Date().toISOString(), level, msg, ...meta };
  const line  = JSON.stringify(entry);
  const file  = path.join(LOGS_DIR, `${new Date().toISOString().slice(0,10)}.log`);
  try { fs.appendFileSync(file, line + '\n'); } catch (_) {}
  if (level !== 'debug') console.log(`[${level.toUpperCase()}] ${msg}`, meta.error || '');
};

// ═══════════════════════════════════════════════════════
//  DATABASE
// ═══════════════════════════════════════════════════════
const db    = new sqlite3.Database(DB_PATH);
const dbRun = (sql, p=[]) => new Promise((res,rej) => db.run(sql,p,function(e){ e?rej(e):res(this) }));
const dbAll = (sql, p=[]) => new Promise((res,rej) => db.all(sql,p,(e,r)=> e?rej(e):res(r)));
const dbGet = (sql, p=[]) => new Promise((res,rej) => db.get(sql,p,(e,r)=> e?rej(e):res(r)));

async function initDB() {
  await dbRun('PRAGMA journal_mode=WAL');
  await dbRun(`CREATE TABLE IF NOT EXISTS users (
    id TEXT PRIMARY KEY, name TEXT, email TEXT UNIQUE,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP
  )`);
  await dbRun(`CREATE TABLE IF NOT EXISTS uploads (
    id TEXT PRIMARY KEY, user_id TEXT, filename TEXT, original_name TEXT,
    row_count INTEGER DEFAULT 0, col_count INTEGER DEFAULT 0,
    detected_columns TEXT, status TEXT DEFAULT 'pending',
    quality_score REAL DEFAULT 0,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
    processed_at DATETIME, metadata TEXT
  )`);
  await dbRun(`CREATE TABLE IF NOT EXISTS records (
    id INTEGER PRIMARY KEY AUTOINCREMENT, upload_id TEXT, user_id TEXT,
    operation TEXT, row_index INTEGER,
    raw_data TEXT, cleaned_data TEXT,
    original_data TEXT,
    confidence REAL DEFAULT 0, issues TEXT,
    severity TEXT DEFAULT 'none',
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP
  )`);
  await dbRun(`CREATE TABLE IF NOT EXISTS events (
    id INTEGER PRIMARY KEY AUTOINCREMENT, user_id TEXT, upload_id TEXT,
    event_type TEXT, description TEXT, created_at DATETIME DEFAULT CURRENT_TIMESTAMP
  )`);
  await dbRun(`CREATE TABLE IF NOT EXISTS error_reports (
    id INTEGER PRIMARY KEY AUTOINCREMENT, upload_id TEXT,
    row_number INTEGER, column_name TEXT,
    issue_type TEXT, detected_value TEXT,
    corrected_value TEXT, fix_status TEXT,
    reason TEXT, severity TEXT,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP
  )`);
  await dbRun(`CREATE INDEX IF NOT EXISTS idx_records_upload ON records(upload_id)`);
  await dbRun(`CREATE INDEX IF NOT EXISTS idx_errors_upload  ON error_reports(upload_id)`);

  const u = await dbGet(`SELECT id FROM users WHERE id='demo'`);
  if (!u) await dbRun(`INSERT INTO users(id,name,email) VALUES('demo','مستخدم تجريبي','demo@datapulse.io')`);
  log('info','Database ready');
}

// ═══════════════════════════════════════════════════════
//  MULTER
// ═══════════════════════════════════════════════════════
const storage = multer.diskStorage({
  destination: UPLOADS_DIR,
  filename: (_, file, cb) => {
    const ext = path.extname(file.originalname) || '.xlsx';
    cb(null, `${crypto.randomUUID()}${ext}`);
  }
});
const upload = multer({
  storage,
  limits: { fileSize: 50 * 1024 * 1024 },
  fileFilter: (_, file, cb) => {
    const ok = ['.xlsx','.xls','.csv'].includes(path.extname(file.originalname).toLowerCase());
    cb(ok ? null : new Error('Only Excel/CSV files'), ok);
  }
});

// ═══════════════════════════════════════════════════════
//  ██████╗  SMART COLUMN DETECTION ENGINE
// ═══════════════════════════════════════════════════════
const COLUMN_PATTERNS = {
  id:          { patterns:[/^id$/i,/^_id$/i,/^record.?id$/i,/^رقم$/i,/^المعرف$/i,/^uid$/i,/^uuid$/i,/^key$/i,/^pk$/i,/^identifier$/i,/^customer.?id$/i,/^client.?id$/i,/^رقم.العميل/i], type:'id' },
  name:        { patterns:[/^name$/i,/^full.?name$/i,/^الاسم$/i,/^اسم/i,/^client.?name/i,/^customer.?name/i,/^emp.?name/i,/^staff/i,/^موظف/i,/^عميل$/i], type:'name' },
  email:       { patterns:[/^email$/i,/^e.?mail$/i,/^البريد/i,/^ايميل$/i,/^mail$/i,/^بريد/i], type:'email' },
  phone:       { patterns:[/^phone$/i,/^mobile$/i,/^هاتف$/i,/^جوال$/i,/^تلفون$/i,/^tel$/i,/^رقم.الجوال/i,/^رقم.الهاتف/i], type:'phone' },
  date:        { patterns:[/^date$/i,/^created/i,/^updated/i,/^تاريخ/i,/^وقت/i,/^timestamp/i,/^datetime/i,/^يوم$/i,/^شهر/i,/^سنة/i], type:'date' },
  action:      { patterns:[/^action$/i,/^operation$/i,/^type$/i,/^العملية$/i,/^الإجراء$/i,/^نوع/i,/^op$/i,/^event/i,/^cmd$/i], type:'action' },
  status:      { patterns:[/^status$/i,/^state$/i,/^حالة$/i,/^الوضع$/i,/^stat$/i,/^flag/i,/^active/i], type:'status' },
  amount:      { patterns:[/^amount$/i,/^price$/i,/^cost$/i,/^مبلغ$/i,/^سعر$/i,/^تكلفة$/i,/^total$/i,/^value$/i,/^قيمة$/i,/^salary$/i,/^راتب/i,/^revenue/i,/^profit/i,/^ربح/i], type:'amount' },
  description: { patterns:[/^desc/i,/^note/i,/^comment/i,/^وصف$/i,/^ملاحظ/i,/^تفاصيل/i,/^detail/i,/^remark/i], type:'description' },
  category:    { patterns:[/^cat/i,/^group$/i,/^class$/i,/^فئة$/i,/^تصنيف$/i,/^department$/i,/^قسم/i,/^section/i,/^type$/i], type:'category' },
  country:     { patterns:[/^country$/i,/^nation/i,/^دولة$/i,/^بلد$/i,/^city$/i,/^مدينة/i,/^region/i,/^منطقة/i,/^location/i,/^address/i,/^عنوان/i], type:'location' },
  quantity:    { patterns:[/^qty$/i,/^quantity$/i,/^count$/i,/^عدد$/i,/^كمية$/i,/^units$/i,/^num$/i,/^number$/i], type:'quantity' },
};

function detectColumnType(colName, sampleValues=[]) {
  const name = String(colName).trim();

  // Pattern-based detection (highest confidence)
  for (const [key,{patterns,type}] of Object.entries(COLUMN_PATTERNS)) {
    if (patterns.some(p=>p.test(name))) return { key, type, confidence:0.92 };
  }

  // Value-based detection (fallback)
  const nonEmpty = sampleValues.filter(v=>v!=null && String(v).trim()!=='');
  if (!nonEmpty.length) return { key:'unknown', type:'unknown', confidence:0 };

  const sample = nonEmpty.slice(0,15).map(v=>String(v).trim());
  const total  = sample.length;

  const emailPct   = sample.filter(v=>/^[\w.+%-]+@[\w.-]+\.\w{2,}$/.test(v)).length/total;
  const phonePct   = sample.filter(v=>/^\+?[\d\s\-().]{7,20}$/.test(v) && v.replace(/\D/g,'').length>=7).length/total;
  const datePct    = sample.filter(v=>!isNaN(Date.parse(v)) && v.length>4 && isNaN(Number(v))).length/total;
  const numPct     = sample.filter(v=>!isNaN(Number(v)) && v!=='').length/total;
  const actionKws  = ['create','add','insert','new','update','edit','modify','delete','remove','drop','انشاء','اضافة','تحديث','تعديل','حذف','مسح','جديد'];
  const actionPct  = sample.filter(v=>actionKws.some(k=>v.toLowerCase().includes(k))).length/total;

  if (emailPct>0.7)  return { key:'email',  type:'email',   confidence: 0.9+(emailPct*0.05) };
  if (phonePct>0.7)  return { key:'phone',  type:'phone',   confidence: 0.85 };
  if (datePct>0.6)   return { key:'date',   type:'date',    confidence: 0.8  };
  if (actionPct>0.5) return { key:'action', type:'action',  confidence: 0.85 };
  if (numPct>0.85)   return { key:'amount', type:'amount',  confidence: 0.75+(numPct*0.1) };

  return { key:'text', type:'text', confidence:0.5 };
}

function detectColumns(headers, rows) {
  // Auto-generate Arabic names for missing headers
  const arabicColNames = ['العمود_أ','العمود_ب','العمود_ج','العمود_د','العمود_هـ','العمود_و','العمود_ز'];
  return headers.map((h,i) => {
    const label = h && String(h).trim() !== '' ? String(h) : (arabicColNames[i] || `العمود_${i+1}`);
    const samples = rows.slice(0,20).map(r=>Array.isArray(r)?r[i]:r[h]);
    const det = detectColumnType(label, samples);
    return {
      index: i,
      original: label,
      normalized: label.trim().toLowerCase().replace(/\s+/g,'_').replace(/[^\w\u0600-\u06FF]/g,'_'),
      ...det
    };
  });
}

// ═══════════════════════════════════════════════════════
//  ██╗    OPERATION DETECTION
// ═══════════════════════════════════════════════════════
const OP_MAP = {
  create: ['create','add','insert','new','انشاء','اضافة','جديد','إنشاء','إضافة','ادراج','زيادة'],
  update: ['update','edit','modify','change','patch','تحديث','تعديل','تغيير','تصحيح','اصلاح'],
  delete: ['delete','remove','drop','del','archive','حذف','مسح','إزالة','ارشفة','اتلاف'],
};

function detectOperation(row, actionColIdx) {
  // Direct column
  if (actionColIdx >= 0) {
    const val = String(Array.isArray(row)?row[actionColIdx]:Object.values(row)[actionColIdx] || '').trim().toLowerCase();
    for (const [op,kws] of Object.entries(OP_MAP)) {
      if (kws.some(k=>val.includes(k))) return { op, confidence:0.97 };
    }
    // Exact match after normalize
    if (/^cre/i.test(val))    return { op:'create', confidence:0.9 };
    if (/^upd|^mod|^edi/i.test(val)) return { op:'update', confidence:0.9 };
    if (/^del|^rem|^dro/i.test(val)) return { op:'delete', confidence:0.9 };
  }
  // Heuristic full-row scan
  const rowStr = (Array.isArray(row)?row:Object.values(row)).map(v=>String(v||'').toLowerCase()).join(' ');
  for (const [op,kws] of Object.entries(OP_MAP)) {
    if (kws.some(k=>rowStr.includes(k))) return { op, confidence:0.72 };
  }
  return { op:'unknown', confidence:0.3 };
}

// ═══════════════════════════════════════════════════════
//  ███████╗ ADVANCED DATA CLEANING ENGINE
// ═══════════════════════════════════════════════════════
function normalizeArabic(str) {
  return str
    .replace(/[أإآ]/g,'ا')   // normalize alef
    .replace(/ة/g,'ه')       // ta marbuta → ha
    .replace(/ى/g,'ي')       // alef maqsura
    .replace(/\s+/g,' ')
    .trim();
}

function cleanValue(val, type) {
  if (val == null) return { cleaned:null, issue:null };
  let v = String(val).trim();
  if (v==='' || v==='null' || v==='undefined' || v==='N/A' || v==='-' || v==='—' || v==='.')
    return { cleaned:null, issue:'قيمة فارغة أو غير صالحة' };

  switch (type) {
    case 'email': {
      const lower = v.toLowerCase().replace(/\s/g,'');
      const valid = /^[\w.+%-]+@[\w.-]+\.\w{2,}$/.test(lower);
      return valid
        ? { cleaned:lower, issue:lower!==v?'تم تصحيح البريد الإلكتروني':null }
        : { cleaned:null, issue:'بريد إلكتروني غير صالح: '+v };
    }
    case 'phone': {
      const digits = v.replace(/[^\d+]/g,'');
      if (digits.length < 7) return { cleaned:null, issue:'رقم هاتف قصير جداً: '+v };
      return { cleaned:digits, issue:digits!==v?'تم تنظيف رقم الهاتف':null };
    }
    case 'amount': {
      const n = Number(v.replace(/,/g,'').replace(/[^\d.-]/g,''));
      return isNaN(n)
        ? { cleaned:null, issue:'قيمة رقمية غير صالحة: '+v }
        : { cleaned:n, issue:null };
    }
    case 'date': {
      const d = new Date(v);
      if (isNaN(d)) return { cleaned:v, issue:'تاريخ غير صالح: '+v };
      const iso = d.toISOString().split('T')[0];
      return { cleaned:iso, issue:iso!==v?'تم تحويل التاريخ':null };
    }
    case 'name': {
      const norm = normalizeArabic(v);
      return { cleaned:norm, issue:norm!==v?'تم تطبيع النص':null };
    }
    case 'action': {
      const up = v.toUpperCase().trim();
      for (const [op,kws] of Object.entries(OP_MAP)) {
        if (kws.some(k=>v.toLowerCase().includes(k))) {
          const normalized = op.toUpperCase();
          return { cleaned:normalized, issue:normalized!==up?`تم تطبيع العملية إلى ${normalized}`:null };
        }
      }
      return { cleaned:up, issue:null };
    }
    default:
      return { cleaned:v.replace(/\s+/g,' '), issue:null };
  }
}

function assessSeverity(issues) {
  if (!issues.length) return 'none';
  const critical = issues.filter(i=>i&&(i.includes('غير صالح')||i.includes('قصير'))).length;
  if (critical >= 2) return 'حرج';
  if (critical === 1) return 'مرتفع';
  if (issues.length >= 2) return 'متوسط';
  return 'منخفض';
}

function cleanRow(row, colMap, rowIndex) {
  const cleaned  = {};
  const original = {};
  const issues   = [];
  const errorReports = [];

  colMap.forEach(col => {
    const rawVal = Array.isArray(row) ? row[col.index] : row[col.original] ?? row[col.normalized];
    original[col.normalized] = rawVal;
    const { cleaned:cv, issue } = cleanValue(rawVal, col.type);
    cleaned[col.normalized] = cv;

    if (issue) {
      issues.push(issue);
      errorReports.push({
        row_number:  rowIndex+1,
        column_name: col.original,
        issue_type:  col.type === 'email' ? 'بريد_إلكتروني' :
                     col.type === 'phone' ? 'هاتف' :
                     col.type === 'date'  ? 'تاريخ' :
                     col.type === 'amount'? 'رقم' : 'نص',
        detected_value:  String(rawVal ?? ''),
        corrected_value: cv !== null ? String(cv) : 'تم_الحذف',
        fix_status:  cv !== null ? 'تم التصحيح' : 'تم الحذف',
        reason:      issue,
        severity:    cv === null ? 'مرتفع' : 'منخفض'
      });
    }
    // Missing check
    if (cv === null && (rawVal === null || rawVal === undefined || String(rawVal).trim()==='')) {
      errorReports.push({
        row_number: rowIndex+1, column_name: col.original,
        issue_type: 'قيمة_مفقودة', detected_value:'فارغ',
        corrected_value:'NULL', fix_status:'تم التعليم',
        reason:`قيمة مفقودة في عمود "${col.original}"`, severity:'متوسط'
      });
    }
  });

  return { cleaned, original, issues, errorReports, severity:assessSeverity(issues) };
}

// ═══════════════════════════════════════════════════════
//  📊 QUALITY SCORE ENGINE
// ═══════════════════════════════════════════════════════
function calcQualityScore(stats) {
  const total = stats.total || 1;
  const cleanRatio   = (total - stats.missingData - stats.duplicates) / total;
  const dupPenalty   = (stats.duplicates / total) * 30;
  const missPenalty  = (stats.missingData / total) * 25;
  const unknownPenalty = (stats.unknown / total) * 10;
  let score = (cleanRatio * 100) - dupPenalty - missPenalty - unknownPenalty;
  return Math.min(100, Math.max(0, +score.toFixed(1)));
}

// ═══════════════════════════════════════════════════════
//  💡 AI INSIGHTS (IMPROVED)
// ═══════════════════════════════════════════════════════
function generateInsights(stats, colMap, qualityScore) {
  const insights  = [];
  const total     = stats.total || 1;
  const deleteRatio  = (stats.delete  || 0) / total;
  const unknownRatio = (stats.unknown || 0) / total;
  const missingRatio = (stats.missingData || 0) / total;
  const dupRatio     = (stats.duplicates  || 0) / total;
  const createRatio  = (stats.create || 0) / total;

  // Quality summary
  const qualLabel = qualityScore>=85?'ممتازة':qualityScore>=65?'جيدة':qualityScore>=45?'مقبولة':'ضعيفة';
  insights.push({
    type: qualityScore>=65?'success':'warning',
    ar: `📊 درجة جودة البيانات: ${qualityScore}% — ${qualLabel}`,
    en:`Quality score: ${qualityScore}%`
  });

  if (deleteRatio > 0.3)
    insights.push({ type:'warning', ar:`⚠️ نسبة حذف مرتفعة ${(deleteRatio*100).toFixed(1)}% — يُنصح بمراجعة البيانات`, en:'High DELETE ratio' });

  if (unknownRatio > 0.4)
    insights.push({ type:'info', ar:`🔍 ${(unknownRatio*100).toFixed(1)}% من العمليات غير محددة — فعّل الكشف التلقائي`, en:'Unknown ops ratio high' });

  if (missingRatio > 0.15)
    insights.push({ type:'warning', ar:`📋 ${(missingRatio*100).toFixed(1)}% من الصفوف تحتوي بيانات ناقصة — يُنصح بالمعالجة`, en:'Missing data detected' });

  if (dupRatio > 0.08)
    insights.push({ type:'danger', ar:`🔁 اكتُشف ${stats.duplicates} صف مكرر (${(dupRatio*100).toFixed(1)}%) — يُنصح بالتنظيف`, en:'Duplicates detected' });

  if (createRatio > 0.7)
    insights.push({ type:'success', ar:`📈 النظام في وضع نمو — ${(createRatio*100).toFixed(0)}% من العمليات إنشاء جديد`, en:'Growth mode' });

  if (stats.total > 5000)
    insights.push({ type:'info', ar:`⚡ ملف ضخم — تمت معالجة ${stats.total.toLocaleString('ar')} صف بنجاح`, en:'Large file processed' });

  // Column-specific insights
  const emailCols = colMap.filter(c=>c.type==='email');
  const dateCols  = colMap.filter(c=>c.type==='date');
  const amtCols   = colMap.filter(c=>c.type==='amount');

  if (emailCols.length)
    insights.push({ type:'info', ar:`📧 تم كشف ${emailCols.length} عمود بريد إلكتروني — يتم التحقق من الصيغة تلقائياً`, en:'Email columns detected' });

  if (amtCols.length)
    insights.push({ type:'info', ar:`💰 تم كشف ${amtCols.length} عمود مالي — يتم التحقق من القيم الرقمية`, en:'Amount columns detected' });

  if (dateCols.length)
    insights.push({ type:'info', ar:`📅 تم كشف ${dateCols.length} عمود تاريخ — يتم تطبيع الصيغة تلقائياً`, en:'Date columns detected' });

  if (!insights.length)
    insights.push({ type:'success', ar:'✅ البيانات في حالة ممتازة — لا توجد مشكلات مكتشفة', en:'Data looks healthy' });

  return insights;
}

// ═══════════════════════════════════════════════════════
//  📄 REPORT GENERATOR (HTML → inline)
// ═══════════════════════════════════════════════════════
function buildReportHTML(upload, stats, insights, errorSummary, qualityScore, colMap) {
  const now  = new Date().toLocaleDateString('ar-SA', { year:'numeric', month:'long', day:'numeric' });
  const ops  = stats || {};
  const total = ops.total || 1;

  const qualColor = qualityScore>=85?'#10b981':qualityScore>=65?'#3b82f6':qualityScore>=45?'#f59e0b':'#ef4444';

  const insHTML = insights.map(i=>{
    const c = i.type==='success'?'#10b981':i.type==='warning'?'#f59e0b':i.type==='danger'?'#ef4444':'#3b82f6';
    return `<div style="background:${c}18;border-right:4px solid ${c};padding:10px 14px;margin-bottom:8px;border-radius:4px;font-size:13px">${i.ar}</div>`;
  }).join('');

  const errHTML = errorSummary.slice(0,20).map(e=>`
    <tr>
      <td style="padding:6px 10px;border-bottom:1px solid #e5e7eb">${e.row_number}</td>
      <td style="padding:6px 10px;border-bottom:1px solid #e5e7eb">${e.column_name}</td>
      <td style="padding:6px 10px;border-bottom:1px solid #e5e7eb">${e.issue_type}</td>
      <td style="padding:6px 10px;border-bottom:1px solid #e5e7eb;color:#6b7280">${e.detected_value}</td>
      <td style="padding:6px 10px;border-bottom:1px solid #e5e7eb;color:#10b981">${e.corrected_value}</td>
      <td style="padding:6px 10px;border-bottom:1px solid #e5e7eb">
        <span style="background:${e.severity==='مرتفع'?'#fee2e2':e.severity==='متوسط'?'#fef3c7':'#d1fae5'};color:${e.severity==='مرتفع'?'#dc2626':e.severity==='متوسط'?'#d97706':'#059669'};padding:2px 8px;border-radius:9999px;font-size:11px">${e.severity}</span>
      </td>
    </tr>`).join('');

  return `<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8">
<title>تقرير DataPulse — ${upload.original_name}</title>
<style>
  body { font-family: 'Segoe UI', Tahoma, Arial, sans-serif; margin:0; padding:0; background:#f9fafb; color:#111827; direction:rtl }
  .page { max-width:900px; margin:0 auto; padding:40px 30px; }
  h1 { font-size:28px; font-weight:800; color:#0f172a; margin:0 }
  h2 { font-size:18px; font-weight:700; color:#0f172a; margin:24px 0 12px; padding-bottom:6px; border-bottom:2px solid #e5e7eb }
  .header { display:flex; justify-content:space-between; align-items:center; margin-bottom:32px; padding-bottom:20px; border-bottom:3px solid #0f172a }
  .brand { font-size:22px; font-weight:900; letter-spacing:-1px }
  .brand span { color:#ff4d2e }
  .meta { font-size:12px; color:#6b7280; text-align:left }
  .kpi-grid { display:grid; grid-template-columns:repeat(4,1fr); gap:14px; margin-bottom:24px }
  .kpi { background:white; border:1px solid #e5e7eb; border-radius:12px; padding:16px; text-align:center }
  .kpi-val { font-size:26px; font-weight:800; }
  .kpi-lbl { font-size:11px; color:#6b7280; margin-top:4px }
  .quality-ring { text-align:center; margin:20px 0 }
  .quality-num { font-size:48px; font-weight:900; color:${qualColor} }
  .quality-lbl { font-size:14px; color:#6b7280 }
  table { width:100%; border-collapse:collapse; background:white; border-radius:8px; overflow:hidden; box-shadow:0 1px 3px rgba(0,0,0,.08) }
  thead { background:#0f172a; color:white }
  th { padding:10px 12px; font-size:12px; font-weight:600; text-align:right }
  .footer { margin-top:40px; text-align:center; font-size:12px; color:#9ca3af; border-top:1px solid #e5e7eb; padding-top:20px }
  @media print { body { background:white } .page { padding:20px } }
</style>
</head>
<body>
<div class="page">
  <div class="header">
    <div>
      <div class="brand">Data<span>Pulse</span></div>
      <div style="font-size:12px;color:#6b7280;margin-top:4px">Data Lifecycle Intelligence Platform</div>
    </div>
    <div class="meta">
      <div>📅 تاريخ التقرير: ${now}</div>
      <div>📄 الملف: ${upload.original_name}</div>
      <div>🆔 معرف الجلسة: ${upload.id?.slice(0,8)||'—'}</div>
    </div>
  </div>

  <h2>📊 ملخص البيانات</h2>
  <div class="kpi-grid">
    <div class="kpi"><div class="kpi-val" style="color:#ff4d2e">${(ops.total||0).toLocaleString('ar')}</div><div class="kpi-lbl">إجمالي الصفوف</div></div>
    <div class="kpi"><div class="kpi-val" style="color:#10b981">${(ops.create||0).toLocaleString('ar')}</div><div class="kpi-lbl">CREATE</div></div>
    <div class="kpi"><div class="kpi-val" style="color:#3b82f6">${(ops.update||0).toLocaleString('ar')}</div><div class="kpi-lbl">UPDATE</div></div>
    <div class="kpi"><div class="kpi-val" style="color:#ef4444">${(ops.delete||0).toLocaleString('ar')}</div><div class="kpi-lbl">DELETE</div></div>
  </div>

  <div style="display:grid;grid-template-columns:1fr 1fr;gap:14px;margin-bottom:24px">
    <div class="kpi"><div class="kpi-val" style="color:#f59e0b">${(ops.duplicates||0).toLocaleString('ar')}</div><div class="kpi-lbl">صفوف مكررة</div></div>
    <div class="kpi"><div class="kpi-val" style="color:#8b5cf6">${(ops.missingData||0).toLocaleString('ar')}</div><div class="kpi-lbl">قيم مفقودة</div></div>
  </div>

  <h2>🎯 درجة جودة البيانات</h2>
  <div class="quality-ring">
    <div class="quality-num">${qualityScore}%</div>
    <div class="quality-lbl">${qualityScore>=85?'ممتازة ✅':qualityScore>=65?'جيدة 👍':qualityScore>=45?'مقبولة ⚠️':'تحتاج تحسين ❌'}</div>
  </div>

  <h2>💡 الرؤى الذكية</h2>
  ${insHTML}

  <h2>🔍 تقرير الأخطاء والتصحيحات</h2>
  ${errHTML ? `<table><thead><tr><th>#</th><th>العمود</th><th>نوع المشكلة</th><th>القيمة الأصلية</th><th>القيمة المصححة</th><th>الخطورة</th></tr></thead><tbody>${errHTML}</tbody></table>` : '<p style="color:#10b981">✅ لم يتم اكتشاف أخطاء تحتاج إلى تقرير</p>'}
  ${errorSummary.length>20?`<p style="font-size:12px;color:#6b7280;margin-top:8px">* عرض أول 20 خطأ من أصل ${errorSummary.length}</p>`:''}

  <h2>📋 الأعمدة المكتشفة</h2>
  <table>
    <thead><tr><th>اسم العمود</th><th>النوع المكتشف</th><th>مستوى الثقة</th></tr></thead>
    <tbody>
      ${colMap.map(c=>`<tr><td style="padding:6px 10px;border-bottom:1px solid #e5e7eb">${c.original}</td><td style="padding:6px 10px;border-bottom:1px solid #e5e7eb">${c.type}</td><td style="padding:6px 10px;border-bottom:1px solid #e5e7eb">${(c.confidence*100).toFixed(0)}%</td></tr>`).join('')}
    </tbody>
  </table>

  <div class="footer">
    <strong>DataPulse AI</strong> — منصة ذكاء البيانات الاحترافية<br>
    تقرير مولَّد تلقائياً · ${now}
  </div>
</div>
</body>
</html>`;
}

// ═══════════════════════════════════════════════════════
//  ⚡ FILE PROCESSOR (FULL PIPELINE)
// ═══════════════════════════════════════════════════════
async function processFile(uploadId, filePath, userId) {
  const t0 = Date.now();
  try {
    await dbRun(`UPDATE uploads SET status='processing' WHERE id=?`, [uploadId]);
    log('info','Processing started',{uploadId});

    // ── Read workbook safely ──
    let workbook;
    try {
      workbook = XLSX.readFile(filePath, { cellDates:true, sheetStubs:true, WTF:false });
    } catch(e) {
      throw new Error(`تعذّر قراءة الملف: ${e.message}`);
    }

    const sheetName = workbook.SheetNames[0];
    if (!sheetName) throw new Error('لا توجد أوراق عمل في الملف');

    const sheet = workbook.Sheets[sheetName];
    const raw   = XLSX.utils.sheet_to_json(sheet, { header:1, defval:null, blankrows:false });
    if (!raw || raw.length===0) {
      await dbRun(`UPDATE uploads SET status='empty',row_count=0 WHERE id=?`,[uploadId]);
      return { status:'empty', message:'الملف فارغ' };
    }

    // ── Extract headers ──
    let headerIdx = 0;
    while (headerIdx < raw.length && raw[headerIdx].every(v=>v==null)) headerIdx++;
    if (headerIdx >= raw.length) {
      await dbRun(`UPDATE uploads SET status='empty' WHERE id=?`,[uploadId]);
      return { status:'empty', message:'لا توجد صفوف صالحة' };
    }

    const rawHeaders = raw[headerIdx];
    const headers    = rawHeaders.map((h,i)=>h!=null && String(h).trim()!=='' ? String(h).trim() : `العمود_${i+1}`);
    const dataRows   = raw.slice(headerIdx+1).filter(r=>r.some(v=>v!=null));

    if (!dataRows.length) {
      await dbRun(`UPDATE uploads SET status='empty',row_count=0 WHERE id=?`,[uploadId]);
      return { status:'empty', message:'لا توجد صفوف بيانات' };
    }

    // ── Detect columns ──
    const colMap      = detectColumns(headers, dataRows);
    const actionCol   = colMap.find(c=>c.key==='action');
    const actionColIdx= actionCol ? actionCol.index : -1;

    // ── Dedup set ──
    const seen  = new Set();
    const stats = { total:0, create:0, update:0, delete:0, unknown:0, duplicates:0, missingData:0 };
    const allErrors = [];

    // ── Handle merged cells (flatten them) ──
    const merges = sheet['!merges'] || [];
    if (merges.length) {
      merges.forEach(m => {
        try {
          const baseCell = XLSX.utils.encode_cell({ r:m.s.r, c:m.s.c });
          const baseVal  = sheet[baseCell] ? sheet[baseCell].v : null;
          for (let r=m.s.r; r<=m.e.r; r++) {
            for (let c=m.s.c; c<=m.e.c; c++) {
              if (r===m.s.r && c===m.s.c) continue;
              const addr = XLSX.utils.encode_cell({r,c});
              if (!sheet[addr]) sheet[addr] = { v:baseVal, t:'s' };
            }
          }
        } catch(_) {} // skip bad merge silently
      });
      log('info','Merged cells flattened', { uploadId, merges:merges.length });
    }

    // ── Batch processing with per-row safe skip ──
    const BATCH = 300;
    let skippedRows = 0;
    for (let i=0; i<dataRows.length; i+=BATCH) {
      const batch = dataRows.slice(i, i+BATCH);
      const inserts = [];

      for (const [bi, row] of batch.entries()) {
        const globalIdx = i + bi;

        // ✅ SAFE MODE: wrap each row in try/catch — never crash
        try {
          // Skip fully empty rows
          if (!Array.isArray(row) || row.every(v=>v==null||String(v).trim()==='')) {
            skippedRows++; continue;
          }

          stats.total++;

          // Duplicate detection (first 5 cols fingerprint)
          const fpKey = row.slice(0,5).map(v=>String(v??'')).join('‖');
          const isDup  = seen.has(fpKey);
          if (!isDup) seen.add(fpKey);
          else {
            stats.duplicates++;
            allErrors.push({ row_number:globalIdx+1, column_name:'الصف كامل', issue_type:'صف_مكرر',
              detected_value:fpKey.slice(0,40), corrected_value:'تم الإبقاء',
              fix_status:'تم التعليم', reason:'صف مكرر اكتُشف بالبصمة', severity:'متوسط' });
          }

          const { cleaned, original, issues, errorReports, severity } = cleanRow(row, colMap, globalIdx);
          if (issues.some(s=>s&&(s.includes('مفقودة')||s.includes('فارغة')))) stats.missingData++;

          allErrors.push(...errorReports);

          const { op, confidence } = detectOperation(row, actionColIdx);
          stats[op] = (stats[op]||0) + 1;

          inserts.push([uploadId, userId, op.toUpperCase(), globalIdx,
            JSON.stringify(Array.from({length:headers.length},(_,j)=>row[j]??null)),
            JSON.stringify(cleaned), JSON.stringify(original),
            confidence, JSON.stringify(issues), severity]);

        } catch(rowErr) {
          // ✅ SAFE: log corrupted row, continue processing
          skippedRows++;
          stats.total++;
          allErrors.push({ row_number:globalIdx+1, column_name:'الصف كامل', issue_type:'صف_تالف',
            detected_value:'بيانات غير قابلة للقراءة', corrected_value:'تم التخطي',
            fix_status:'تم التخطي', reason:`خطأ في معالجة الصف: ${rowErr.message}`, severity:'حرج' });
          log('debug','Skipped corrupted row',{uploadId,row:globalIdx+1,error:rowErr.message});
        }
      }

      // Bulk insert records
      if (inserts.length) {
        const ph  = inserts.map(()=>'(?,?,?,?,?,?,?,?,?,?)').join(',');
        await dbRun(`INSERT INTO records(upload_id,user_id,operation,row_index,raw_data,cleaned_data,original_data,confidence,issues,severity) VALUES ${ph}`, inserts.flat());
      }
    }
    if (skippedRows > 0) log('info',`Skipped ${skippedRows} corrupted/empty rows`,{uploadId});

    // ── Insert error reports ──
    if (allErrors.length) {
      const errStmt = db.prepare(`INSERT INTO error_reports(upload_id,row_number,column_name,issue_type,detected_value,corrected_value,fix_status,reason,severity) VALUES(?,?,?,?,?,?,?,?,?)`);
      allErrors.slice(0,2000).forEach(e => errStmt.run([uploadId,e.row_number,e.column_name,e.issue_type,e.detected_value,e.corrected_value,e.fix_status,e.reason,e.severity]));
      errStmt.finalize();
    }

    const qualityScore = calcQualityScore(stats);
    const insights     = generateInsights(stats, colMap, qualityScore);
    const ms           = Date.now() - t0;
    const metadata     = JSON.stringify({ stats, insights, qualityScore, sheetName, colMap, processingMs:ms });

    await dbRun(`UPDATE uploads SET status='done',row_count=?,col_count=?,detected_columns=?,processed_at=CURRENT_TIMESTAMP,metadata=?,quality_score=? WHERE id=?`,
      [stats.total, headers.length, JSON.stringify(colMap), metadata, qualityScore, uploadId]);

    await dbRun(`INSERT INTO events(user_id,upload_id,event_type,description) VALUES(?,?,?,?)`,
      [userId, uploadId, 'PROCESS_COMPLETE', `تمت معالجة ${stats.total} صف في ${ms}ms`]);

    // Clean up file
    try { fs.unlinkSync(filePath); } catch(_){}

    log('info','Processing complete',{uploadId,...stats,qualityScore});
    return { status:'done', colMap, stats, insights, qualityScore };

  } catch(err) {
    log('error','Processing failed',{uploadId,error:err.message});
    await dbRun(`UPDATE uploads SET status='error',metadata=? WHERE id=?`,
      [JSON.stringify({error:err.message}),uploadId]);
    try { fs.unlinkSync(filePath); } catch(_){}
    return { status:'error', error:err.message };
  }
}

// ═══════════════════════════════════════════════════════
//  MIDDLEWARE
// ═══════════════════════════════════════════════════════
app.use(express.json());
app.use(express.urlencoded({ extended:true }));
app.use(express.static(__dirname));
app.use((req,res,next) => {
  res.setHeader('X-Powered-By','DataPulse-v3');
  req.userId = req.headers['x-user-id'] || req.query.uid || 'demo';
  next();
});

// ═══════════════════════════════════════════════════════
//  ROUTES
// ═══════════════════════════════════════════════════════

app.get('/api/health', (_,res) => res.json({ ok:true, ts:Date.now(), version:'3.0.0' }));

// ── Dashboard (preserved API) ──
app.get('/api/dashboard', async (req,res) => {
  try {
    const uid = req.userId;
    const [uploads, totalRows, opStats, timeline, recentEvents] = await Promise.all([
      dbAll(`SELECT * FROM uploads WHERE user_id=? ORDER BY created_at DESC LIMIT 20`,[uid]),
      dbGet(`SELECT COALESCE(SUM(row_count),0) as n FROM uploads WHERE user_id=? AND status='done'`,[uid]),
      dbAll(`SELECT operation, COUNT(*) as cnt FROM records WHERE user_id=? GROUP BY operation`,[uid]),
      dbAll(`SELECT DATE(created_at) as day, COUNT(*) as cnt FROM uploads WHERE user_id=? GROUP BY day ORDER BY day DESC LIMIT 30`,[uid]),
      dbAll(`SELECT * FROM events WHERE user_id=? ORDER BY created_at DESC LIMIT 10`,[uid]),
    ]);
    // Aggregate quality score
    const avgQuality = await dbGet(`SELECT AVG(quality_score) as avg FROM uploads WHERE user_id=? AND status='done'`,[uid]);
    res.json({ uploads, totalRows:totalRows.n, opStats, timeline, recentEvents, avgQuality:+(avgQuality.avg||0).toFixed(1) });
  } catch(e) { log('error','Dashboard error',{error:e.message}); res.status(500).json({error:e.message}); }
});

// ── Upload (preserved API, now passes quality to response) ──
app.post('/api/upload', upload.array('files',10), async (req,res) => {
  if (!req.files?.length) return res.status(400).json({error:'لم يتم رفع أي ملف'});
  const uid     = req.userId;
  const results = [];
  for (const file of req.files) {
    const uploadId = crypto.randomUUID();
    try {
      await dbRun(`INSERT INTO uploads(id,user_id,filename,original_name) VALUES(?,?,?,?)`,
        [uploadId, uid, file.filename, file.originalname]);
      await dbRun(`INSERT INTO events(user_id,upload_id,event_type,description) VALUES(?,?,?,?)`,
        [uid, uploadId, 'UPLOAD', `رفع الملف: ${file.originalname}`]);
      const result = await processFile(uploadId, file.path, uid);
      results.push({ uploadId, filename:file.originalname, ...result });
    } catch(e) {
      results.push({ uploadId, filename:file.originalname, status:'error', error:e.message });
    }
  }
  res.json({ results });
});

// ── Preview (enhanced: quality estimate + suggested fixes + cleaned preview) ──
app.post('/api/preview', upload.single('file'), async (req,res) => {
  if (!req.file) return res.status(400).json({error:'لم يتم رفع أي ملف'});
  try {
    const wb      = XLSX.readFile(req.file.path, {cellDates:true,sheetStubs:true});
    const sheet   = wb.Sheets[wb.SheetNames[0]];
    const raw     = XLSX.utils.sheet_to_json(sheet, {header:1,defval:null,blankrows:false});
    fs.unlink(req.file.path,()=>{});

    if (!raw || raw.length < 2) return res.json({ headers:[], colMap:[], sample:[], totalRows:0, estimatedQuality:0, suggestedFixes:[], cleanedPreview:[] });

    const headers  = (raw[0]||[]).map((h,i)=>h!=null && String(h).trim()!=='' ? String(h).trim() : `العمود_${i+1}`);
    const dataRows = raw.slice(1);
    const colMap   = detectColumns(headers, dataRows);

    // ── Estimated quality on first 50 rows ──
    const sample50   = dataRows.slice(0,50);
    const seen50     = new Set();
    let missing50=0, dup50=0, corrupt50=0, total50=0;
    const cleanedPreview = [];
    const previewIssues  = [];

    sample50.forEach((row,i) => {
      if (!row.some(v=>v!=null)) return;
      total50++;
      const fp = row.slice(0,5).map(v=>String(v??'')).join('‖');
      if (seen50.has(fp)) dup50++;
      else seen50.add(fp);

      const { cleaned, issues, errorReports } = cleanRow(row, colMap, i);
      if (issues.some(s=>s&&(s.includes('مفقودة')||s.includes('فارغة')))) missing50++;
      if (issues.some(s=>s&&s.includes('غير صالح'))) corrupt50++;

      if (i < 5) {
        // Build side-by-side original vs cleaned
        const origObj = {}, cleanObj = {};
        colMap.forEach(c => { origObj[c.original]=row[c.index]; cleanObj[c.original]=cleaned[c.normalized]; });
        cleanedPreview.push({ original:origObj, cleaned:cleanObj, issues });
      }
      errorReports.forEach(e => previewIssues.push(e.reason));
    });

    const t50 = total50||1;
    const estQuality = Math.max(0, Math.min(100, Math.round(
      100 - (missing50/t50)*25 - (dup50/t50)*30 - (corrupt50/t50)*20
    )));

    // ── Suggested fixes ──
    const suggestedFixes = [];
    if (dup50 > 0)     suggestedFixes.push(`إزالة ${dup50} صف مكرر مكتشف`);
    if (missing50 > 0) suggestedFixes.push(`معالجة ${missing50} قيمة مفقودة في ${missing50} صف`);
    if (corrupt50 > 0) suggestedFixes.push(`تصحيح ${corrupt50} قيمة تالفة أو غير صالحة`);
    const emailCols = colMap.filter(c=>c.type==='email');
    const dateCols  = colMap.filter(c=>c.type==='date');
    const phoneCols = colMap.filter(c=>c.type==='phone');
    if (emailCols.length) suggestedFixes.push(`التحقق من صيغة البريد الإلكتروني في عمود "${emailCols[0].original}"`);
    if (dateCols.length)  suggestedFixes.push(`تطبيع صيغة التاريخ في عمود "${dateCols[0].original}"`);
    if (phoneCols.length) suggestedFixes.push(`تنظيف أرقام الهاتف في عمود "${phoneCols[0].original}"`);
    const unknownCols = colMap.filter(c=>c.type==='unknown');
    if (unknownCols.length) suggestedFixes.push(`${unknownCols.length} أعمدة لم يتم التعرف عليها — سيتم تحليلها تلقائياً`);
    if (!suggestedFixes.length) suggestedFixes.push('✅ البيانات تبدو نظيفة — لا إصلاحات مقترحة');

    res.json({
      headers, colMap, sample:dataRows.slice(0,5), totalRows:dataRows.length,
      estimatedQuality: estQuality,
      suggestedFixes,
      cleanedPreview,
      previewStats: { total:total50, duplicates:dup50, missing:missing50, corrupted:corrupt50 }
    });
  } catch(e) {
    try { fs.unlink(req.file?.path,()=>{}); } catch(_){}
    res.status(500).json({error:e.message});
  }
});

// ── Upload detail (enhanced with error reports) ──
app.get('/api/upload/:id', async (req,res) => {
  try {
    const up = await dbGet(`SELECT * FROM uploads WHERE id=? AND user_id=?`,[req.params.id,req.userId]);
    if (!up) return res.status(404).json({error:'غير موجود'});
    const [records, opCounts, errorReports] = await Promise.all([
      dbAll(`SELECT * FROM records WHERE upload_id=? ORDER BY row_index LIMIT 200`,[req.params.id]),
      dbAll(`SELECT operation, COUNT(*) as cnt FROM records WHERE upload_id=? GROUP BY operation`,[req.params.id]),
      dbAll(`SELECT * FROM error_reports WHERE upload_id=? ORDER BY severity DESC LIMIT 100`,[req.params.id]),
    ]);
    res.json({ upload:up, records, opCounts, errorReports, metadata:JSON.parse(up.metadata||'{}') });
  } catch(e) { res.status(500).json({error:e.message}); }
});

// ── List uploads (preserved) ──
app.get('/api/uploads', async (req,res) => {
  try {
    const rows = await dbAll(`SELECT * FROM uploads WHERE user_id=? ORDER BY created_at DESC`,[req.userId]);
    res.json(rows);
  } catch(e) { res.status(500).json({error:e.message}); }
});

// ── Timeline (preserved) ──
app.get('/api/timeline', async (req,res) => {
  try {
    const events = await dbAll(`SELECT * FROM events WHERE user_id=? ORDER BY created_at DESC LIMIT 50`,[req.userId]);
    res.json(events);
  } catch(e) { res.status(500).json({error:e.message}); }
});

// ── Logs (preserved) ──
app.get('/api/logs', async (req,res) => {
  try {
    const today = new Date().toISOString().slice(0,10);
    const file  = path.join(LOGS_DIR,`${today}.log`);
    if (!fs.existsSync(file)) return res.json([]);
    const lines = fs.readFileSync(file,'utf8').trim().split('\n').filter(Boolean).slice(-100);
    res.json(lines.map(l=>{ try{return JSON.parse(l);}catch{return{msg:l};}}).reverse());
  } catch(e) { res.status(500).json({error:e.message}); }
});

// ── Delete upload (preserved) ──
app.delete('/api/upload/:id', async (req,res) => {
  try {
    await dbRun(`DELETE FROM error_reports WHERE upload_id=?`,[req.params.id]);
    await dbRun(`DELETE FROM records WHERE upload_id=? AND user_id=?`,[req.params.id,req.userId]);
    await dbRun(`DELETE FROM uploads WHERE id=? AND user_id=?`,[req.params.id,req.userId]);
    res.json({ok:true});
  } catch(e) { res.status(500).json({error:e.message}); }
});

// ── Quality Center (new) ──
app.get('/api/quality/:id', async (req,res) => {
  try {
    const up = await dbGet(`SELECT * FROM uploads WHERE id=? AND user_id=?`,[req.params.id,req.userId]);
    if (!up) return res.status(404).json({error:'غير موجود'});
    const meta   = JSON.parse(up.metadata||'{}');
    const errors = await dbAll(`SELECT severity, COUNT(*) as cnt FROM error_reports WHERE upload_id=? GROUP BY severity`,[req.params.id]);
    const errByType = await dbAll(`SELECT issue_type, COUNT(*) as cnt FROM error_reports WHERE upload_id=? GROUP BY issue_type ORDER BY cnt DESC`,[req.params.id]);
    res.json({ upload:up, qualityScore:up.quality_score||0, stats:meta.stats||{}, insights:meta.insights||[], errors, errByType });
  } catch(e) { res.status(500).json({error:e.message}); }
});

// ── Export cleaned Excel (new) ──
app.get('/api/export/:id', async (req,res) => {
  try {
    const up = await dbGet(`SELECT * FROM uploads WHERE id=? AND user_id=?`,[req.params.id,req.userId]);
    if (!up) return res.status(404).json({error:'غير موجود'});
    const records = await dbAll(`SELECT cleaned_data FROM records WHERE upload_id=? ORDER BY row_index`,[req.params.id]);
    const data    = records.map(r=>{ try{return JSON.parse(r.cleaned_data);}catch{return {};} });
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(data), 'البيانات المنظفة');
    const buf = XLSX.write(wb,{type:'buffer',bookType:'xlsx'});
    res.setHeader('Content-Disposition',`attachment; filename="cleaned_${up.original_name}"`);
    res.setHeader('Content-Type','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.send(buf);
  } catch(e) { res.status(500).json({error:e.message}); }
});

// ── Export error report Excel (new) ──
app.get('/api/errors/:id/export', async (req,res) => {
  try {
    const up = await dbGet(`SELECT * FROM uploads WHERE id=? AND user_id=?`,[req.params.id,req.userId]);
    if (!up) return res.status(404).json({error:'غير موجود'});
    const errors = await dbAll(`SELECT * FROM error_reports WHERE upload_id=?`,[req.params.id]);
    const data = errors.map(e=>({
      'رقم الصف':e.row_number, 'العمود':e.column_name, 'نوع المشكلة':e.issue_type,
      'القيمة المكتشفة':e.detected_value,'القيمة المصححة':e.corrected_value,
      'حالة التصحيح':e.fix_status,'السبب':e.reason,'الخطورة':e.severity
    }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(data.length?data:[{'ملاحظة':'لا توجد أخطاء'}]), 'تقرير الأخطاء');
    const buf = XLSX.write(wb,{type:'buffer',bookType:'xlsx'});
    res.setHeader('Content-Disposition',`attachment; filename="errors_${up.original_name}"`);
    res.setHeader('Content-Type','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.send(buf);
  } catch(e) { res.status(500).json({error:e.message}); }
});

// ── PDF Report (print-triggered HTML — works without extra libs) ──
app.get('/api/report/pdf/:id', async (req,res) => {
  try {
    const up = await dbGet(`SELECT * FROM uploads WHERE id=? AND user_id=?`,[req.params.id,req.userId]);
    if (!up) return res.status(404).json({error:'غير موجود'});
    const meta   = JSON.parse(up.metadata||'{}');
    const errors = await dbAll(`SELECT * FROM error_reports WHERE upload_id=? ORDER BY severity DESC LIMIT 50`,[req.params.id]);
    const colMap = meta.colMap||[];
    const baseHtml = buildReportHTML(up, meta.stats||{}, meta.insights||[], errors, up.quality_score||0, colMap);
    // Inject auto-print script so browser prints immediately
    const pdfHtml = baseHtml.replace('</body>',`<script>window.onload=function(){window.print();}</script></body>`);
    res.setHeader('Content-Type','text/html; charset=utf-8');
    res.send(pdfHtml);
  } catch(e) { res.status(500).json({error:e.message}); }
});

// ── Cleaning Summary Report (new) ──
app.get('/api/cleaning-summary/:id', async (req,res) => {
  try {
    const up = await dbGet(`SELECT * FROM uploads WHERE id=? AND user_id=?`,[req.params.id,req.userId]);
    if (!up) return res.status(404).json({error:'غير موجود'});
    const meta   = JSON.parse(up.metadata||'{}');
    const errors = await dbAll(`SELECT * FROM error_reports WHERE upload_id=?`,[req.params.id]);
    const stats  = meta.stats||{};

    const bySeverity = {حرج:0,مرتفع:0,متوسط:0,منخفض:0};
    const byType     = {};
    errors.forEach(e=>{
      bySeverity[e.severity]=(bySeverity[e.severity]||0)+1;
      byType[e.issue_type]=(byType[e.issue_type]||0)+1;
    });

    const totalFixed  = errors.filter(e=>e.fix_status==='تم التصحيح').length;
    const totalDeleted= errors.filter(e=>e.fix_status==='تم الحذف').length;
    const totalSkipped= errors.filter(e=>e.fix_status==='تم التخطي').length;

    res.json({
      upload: up,
      qualityScore: up.quality_score||0,
      summary: {
        totalRows:        stats.total||0,
        cleanRows:        Math.max(0,(stats.total||0)-(stats.missingData||0)-(stats.duplicates||0)),
        corruptedRows:    bySeverity['حرج']||0,
        duplicateRows:    stats.duplicates||0,
        missingValues:    stats.missingData||0,
        processingMs:     meta.processingMs||0,
        totalErrors:      errors.length,
        fixedErrors:      totalFixed,
        deletedErrors:    totalDeleted,
        skippedErrors:    totalSkipped,
      },
      bySeverity,
      byType: Object.entries(byType).sort((a,b)=>b[1]-a[1]).map(([type,cnt])=>({type,cnt})),
      insights: meta.insights||[],
      colMap:   meta.colMap||[],
    });
  } catch(e) { res.status(500).json({error:e.message}); }
});
  try {
    const up = await dbGet(`SELECT * FROM uploads WHERE id=? AND user_id=?`,[req.params.id,req.userId]);
    if (!up) return res.status(404).json({error:'غير موجود'});
    const meta   = JSON.parse(up.metadata||'{}');
    const errors = await dbAll(`SELECT * FROM error_reports WHERE upload_id=? ORDER BY severity DESC LIMIT 50`,[req.params.id]);
    const colMap = meta.colMap || [];
    const html   = buildReportHTML(up, meta.stats||{}, meta.insights||[], errors, up.quality_score||0, colMap);
    res.setHeader('Content-Type','text/html; charset=utf-8');
    res.send(html);
  } catch(e) { res.status(500).json({error:e.message}); }
});

// ── AI Chat (new) ──
app.post('/api/ai/:id', async (req,res) => {
  try {
    const { question } = req.body;
    if (!question) return res.status(400).json({error:'السؤال مطلوب'});
    const up   = await dbGet(`SELECT * FROM uploads WHERE id=? AND user_id=?`,[req.params.id,req.userId]);
    if (!up) return res.status(403).json({error:'غير مصرح'});
    const meta = JSON.parse(up.metadata||'{}');
    const st   = meta.stats || {};

    let ctx = `الملف: ${up.original_name}\nالصفوف: ${up.row_count} | الأعمدة: ${up.col_count}\nجودة البيانات: ${up.quality_score}%\n\n`;
    ctx += `العمليات: CREATE=${st.create||0} | UPDATE=${st.update||0} | DELETE=${st.delete||0} | غير_محدد=${st.unknown||0}\n`;
    ctx += `مكررة: ${st.duplicates||0} | مفقودة: ${st.missingData||0}\n`;
    const colMap = meta.colMap||[];
    if (colMap.length) ctx += `\nالأعمدة: ${colMap.map(c=>`${c.original}(${c.type})`).join(', ')}\n`;

    const apiRes = await fetch('https://api.anthropic.com/v1/messages',{
      method:'POST',
      headers:{'Content-Type':'application/json'},
      body:JSON.stringify({
        model:'claude-sonnet-4-20250514',
        max_tokens:1200,
        messages:[{role:'user',content:
          `أنت DataPulse AI — محلل بيانات احترافي.\n\nبيانات الملف:\n${ctx}\nالسؤال: ${question}\n\nأجب بالعربية بشكل موجز واحترافي مع أرقام دقيقة من البيانات.`
        }]
      })
    });
    const aiData = await apiRes.json();
    res.json({ answer: aiData.content?.[0]?.text || 'تعذّر الحصول على إجابة.' });
  } catch(e) {
    res.json({ answer:'خطأ في الاتصال بمحرك الذكاء الاصطناعي.' });
  }
});

// ── Serve frontend ──
app.get('/',    (_,res)=>res.sendFile(path.join(__dirname,'index.html')));
app.get('/app', (_,res)=>res.sendFile(path.join(__dirname,'app.html')));

// ── Global error handler ──
app.use((err,req,res,next)=>{
  log('error','Unhandled',{error:err.message,path:req.path});
  if (err.code==='LIMIT_FILE_SIZE') return res.status(413).json({error:'الملف كبير جداً (الحد الأقصى 50MB)'});
  res.status(500).json({error:err.message||'خطأ داخلي في الخادم'});
});

// ═══════════════════════════════════════════════════════
//  START
// ═══════════════════════════════════════════════════════
initDB().then(()=>{
  app.listen(PORT,()=>{
    log('info',`DataPulse v3 running on http://localhost:${PORT}`);
    console.log(`\n🚀 DataPulse SaaS v3.0\n   → http://localhost:${PORT}\n`);
  });
}).catch(err=>{ console.error('Init failed:',err); process.exit(1); });
