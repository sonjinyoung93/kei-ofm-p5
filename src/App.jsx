import React, { useState, useEffect, useRef } from 'react';
import * as XLSX from 'xlsx';
import jsPDF from 'jspdf';
import { NanumGothicBase64 } from './NanumGothicFont';
import { Plus, Trash2, Download, ClipboardList, LayoutDashboard, Loader2, AlertCircle, CheckCircle2, XCircle, X, Save, LogOut, Building2, Users, ListChecks, CalendarDays, Lock, PenLine, PackageMinus, RefreshCw, MapPin, Package } from 'lucide-react';

const UNITS = ['EA', 'M', 'SET', 'BOX', 'ROLL', 'KG', '본', '롤'];

// 품목명에 따라 허용 단위 제한 (부분 문자열 매칭)
const ITEM_UNIT_MAP = [
  { match: '무나사전선관', units: ['본', 'M'] },
  { match: '커플링', units: ['EA', 'BOX'] },
  { match: '박스커넥터', units: ['EA', 'BOX'] },
  { match: '통신케이블', units: ['M', '롤'] },
  { match: '내화케이블', units: ['M', '롤'] },
];

function unitsForItem(itemName) {
  if (!itemName) return UNITS;
  const rule = ITEM_UNIT_MAP.find(r => itemName.includes(r.match));
  return rule ? rule.units : UNITS;
}
const STATUS_FLOW = ['요청됨', '확인됨', '입고완료'];
const RETURN_STATUS_FLOW = ['반출요청', '반출확인완료', '반려됨'];
const STATUS_COLOR = {
  '요청됨':       { bg: '#EEF0EC', fg: '#5C6B73', bd: '#C9CFC6' },
  '확인됨':       { bg: '#E3ECF5', fg: '#2B5A8C', bd: '#9FBEDC' },
  '입고완료':     { bg: '#E1EBE3', fg: '#2E6B47', bd: '#9FC7AC' },
  '반려됨':       { bg: '#FBE7DA', fg: '#B84B10', bd: '#F0A97A' },
  '반출요청':     { bg: '#FBE7DA', fg: '#B84B10', bd: '#F0A97A' },
  '반출확인완료': { bg: '#E1EBE3', fg: '#2E6B47', bd: '#9FC7AC' },
};
const FALLBACK_STATUS_COLOR = { bg: '#EEF0EC', fg: '#5C6B73', bd: '#C9CFC6' };

const DEFAULT_PROJECTS = [
  { id: 'proj-1', name: 'P4 Ph4 (삼성물산)' },
  { id: 'proj-2', name: '신규 프로젝트' },
];

// ⚠️ 구글 Apps Script를 "웹 앱으로 배포"한 뒤 나오는 URL로 반드시 교체하세요.
const APPS_SCRIPT_URL = 'https://script.google.com/macros/s/AKfycbxTbQELYNwPcahqIfJ2-gMgv2QLHlA1alhvB6VzaiSeJZidfhHeJru6d_lcaAsPOUtZ/exec';

async function apiGet(action) {
  const res = await fetch(`${APPS_SCRIPT_URL}?action=${action}`);
  if (!res.ok) throw new Error(`GET ${action} failed: ${res.status}`);
  return res.json();
}
async function apiPost(action, data) {
  const res = await fetch(APPS_SCRIPT_URL, {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain;charset=utf-8' },
    body: JSON.stringify({ action, ...data }),
  });
  if (!res.ok) throw new Error(`POST ${action} failed: ${res.status}`);
  return res.json();
}

function pad(n) { return String(n).padStart(2, '0'); }
function genReqNo() {
  const d = new Date();
  const stamp = `${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}`;
  const rand = Math.random().toString(36).slice(2, 6).toUpperCase();
  return `MRS-${stamp}-${rand}`;
}
function genId(prefix = '') { return (prefix ? prefix + '-' : '') + Math.random().toString(36).slice(2, 10); }
function fmtDate(iso) {
  if (!iso) return '';
  const d = new Date(iso);
  if (isNaN(d.getTime())) return String(iso);
  return `${d.getFullYear()}.${pad(d.getMonth() + 1)}.${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
}
function isToday(iso) {
  const d = new Date(iso);
  const now = new Date();
  return d.getFullYear() === now.getFullYear() && d.getMonth() === now.getMonth() && d.getDate() === now.getDate();
}

// 낱개 총량을 대단위/중단위로 분해해 문자열로 표시
// 예: 무나사전선관 4698M → "10타 35본" / 통신케이블 1648M → "5롤 148M"
function formatStockByUnit(catItem, baseQty) {
  const q = Number(baseQty) || 0;
  if (!catItem) return `${q.toLocaleString()}`;
  const f1 = Number(catItem.factor1) || 0;
  const f2 = Number(catItem.factor2) || 0;
  const hasMid = catItem.midUnit && f2 > 0;
  const hasBig = catItem.bigUnit && f1 > 0;
  const baseUnit = catItem.unit || 'EA';

  if (hasMid) {
    // 낱개 → 중 → 대  (예: M → 본 → 타)
    const perBig = f1 * f2;              // 1대 = f1*f2 낱개
    const bigCnt = Math.floor(q / perBig);
    const restAfterBig = q - bigCnt * perBig;
    const midCnt = Math.floor(restAfterBig / f2);
    const smallRest = +(restAfterBig - midCnt * f2).toFixed(2);
    const parts = [];
    if (bigCnt > 0) parts.push(`${bigCnt}${catItem.bigUnit}`);
    if (midCnt > 0) parts.push(`${midCnt}${catItem.midUnit}`);
    if (smallRest > 0 || parts.length === 0) parts.push(`${smallRest}${baseUnit}`);
    return parts.join(' ');
  }
  if (hasBig) {
    // 낱개 → 대 (예: M → 롤, EA → BOX)
    const bigCnt = Math.floor(q / f1);
    const smallRest = +(q - bigCnt * f1).toFixed(2);
    const parts = [];
    if (bigCnt > 0) parts.push(`${bigCnt}${catItem.bigUnit}`);
    if (smallRest > 0 || parts.length === 0) parts.push(`${smallRest}${baseUnit}`);
    return parts.join(' ');
  }
  return `${q.toLocaleString()}${baseUnit}`;
}

// 특정 프로젝트+품목+규격의 재고 계산
// 실재고 = 보유물량 − 입고완료
// 진행중 = 요청됨 + 확인됨 (입고 전, 아직 빠져나갈 예정)
// 가용재고 = 보유물량 − 진행중 − 입고완료
function computeStockInfo(stock, requests, projectId, name, spec) {
  const stockItem = stock.find(s => s.projectId === projectId && s.itemName === name && s.itemSpec === spec);
  if (!stockItem) return null; // 보유물량 미등록
  let delivered = 0, inProgress = 0;
  requests.forEach(r => {
    if (r.projectId !== projectId) return;
    r.items.forEach(it => {
      if (it.name !== name || it.spec !== spec) return;
      const q = Number(it.qty) || 0;
      if (it.status === '입고완료') { if (r.confirmedAt) delivered += q; }
      else if (it.status === '요청됨' || it.status === '확인됨') { inProgress += q; }
    });
  });
  const base = Number(stockItem.qty) || 0;
  return { base, delivered, inProgress, real: base - delivered, available: base - delivered - inProgress };
}

// 하위호환: 가용재고 반환 (기존 호출부용)
function computeStockRemain(stock, requests, projectId, name, spec) {
  const info = computeStockInfo(stock, requests, projectId, name, spec);
  return info ? info.available : null;
}

// 요청/반출 품목 1개를 대단위+낱개로 표시하는 문자열 (예: "5타 18본 (2,358 M)")
function formatItemQty(catalog, name, spec, qty, unit) {
  const cat = findCatalogItem(catalog, name, spec);
  const base = Number(qty) || 0;
  const conv = cat && ((cat.bigUnit && Number(cat.factor1) > 0) || (cat.midUnit && Number(cat.factor2) > 0));
  const big = formatStockByUnit(cat, base);
  return { big, baseStr: `${base.toLocaleString()} ${unit || (cat ? cat.unit : 'EA')}`, conv };
}

// ── 카탈로그 유틸 ─────────────────────────────────────────
function catalogNames(catalog) { return [...new Set(catalog.map(c => c.name))]; }
function catalogSpecs(catalog, name) { return [...new Set(catalog.filter(c => c.name === name).map(c => c.spec))]; }
function findCatalogItem(catalog, name, spec) {
  return catalog.find(c => c.name === name && c.spec === spec) || null;
}
function catalogUnit(catalog, name, spec) {
  const found = findCatalogItem(catalog, name, spec);
  return found ? found.unit : 'EA';
}

// 환산 계산: 대단위/중단위/낱개 → 낱개 총합
// 총합(낱개) = big*factor1*factor2 + mid*factor2 + small   (factor2 없으면 big*factor1 + small)
function convertToBase(catItem, big, mid, small) {
  const b = Number(big) || 0, m = Number(mid) || 0, s = Number(small) || 0;
  if (!catItem) return s;
  const f1 = Number(catItem.factor1) || 0;
  const f2 = Number(catItem.factor2) || 0;
  const hasMid = catItem.midUnit && f2 > 0;      // 3단계 (타→본→M)
  const hasBig = catItem.bigUnit && f1 > 0;       // 대단위 존재
  if (hasMid) {
    // 무나사전선관: 타/본/M, big*f1*f2 + mid*f2 + small
    return b * f1 * f2 + m * f2 + s;
  }
  if (hasBig) {
    // 커플링/통신케이블: big*f1 + small
    return b * f1 + s;
  }
  // 내화케이블: M 단독
  return s;
}

function newItemRow(catalog) {
  if (catalog.length === 0) return { id: genId(), name: '', spec: '', big: '', mid: '', small: '', qty: 0, unit: 'EA' };
  const name = catalogNames(catalog)[0];
  const spec = catalogSpecs(catalog, name)[0];
  const cat = findCatalogItem(catalog, name, spec);
  return { id: genId(), name, spec, big: '', mid: '', small: '', qty: 0, unit: cat ? cat.unit : 'EA' };
}

// 물량반출 전용: 품목(규격 없음) + 무게(kg) + 보관장소
function newReturnRow(catalog) {
  const name = catalog.length > 0 ? catalogNames(catalog)[0] : '';
  return { id: genId(), name, weight: '', storageLocation: '' };
}

// 물량반출 품목 입력기 — 규격 없이 품목명만, 무게(kg)·보관장소
function ReturnItemEditor({ item, catalog, onChange, onRemove, removable }) {
  const names = catalogNames(catalog);
  return (
    <div className="mrs-card" style={{ padding: 12, marginBottom: 8, background: '#F7F5EF' }}>
      <div style={{ display: 'grid', gridTemplateColumns: '1.5fr 0.9fr 1.3fr auto', gap: 6, alignItems: 'end' }}>
        <div>
          <span style={{ fontSize: 10, color: 'var(--ink-soft)' }}>품목</span>
          <select className="mrs-select" value={item.name} onChange={e => onChange({ ...item, name: e.target.value })}>
            {names.length === 0 ? <option value="">품목 없음</option> : names.map(n => <option key={n} value={n}>{n}</option>)}
          </select>
        </div>
        <div>
          <span style={{ fontSize: 10, color: 'var(--ink-soft)' }}>무게 (kg)</span>
          <input className="mrs-input" type="number" min="0" step="0.1" value={item.weight} onChange={e => onChange({ ...item, weight: e.target.value })} placeholder="실측값" />
        </div>
        <div>
          <span style={{ fontSize: 10, color: 'var(--ink-soft)' }}>보관 장소</span>
          <input className="mrs-input" value={item.storageLocation} onChange={e => onChange({ ...item, storageLocation: e.target.value })} placeholder="예: A동 야적장" />
        </div>
        <button className="mrs-btn mrs-btn-danger" onClick={onRemove} disabled={!removable} title="삭제" style={{ padding: 8 }}><Trash2 size={16} /></button>
      </div>
      <div style={{ fontSize: 10, color: 'var(--ink-soft)', marginTop: 4 }}>※ 규격 선택 없음 · 무게는 현장 파레트 실측값(요청 시 비워두고 품질팀 확인 때 입력 가능)</div>
    </div>
  );
}

// ── 글로벌 CSS ──────────────────────────────────────────
const GlobalStyle = () => (
  <style>{`
    @import url('https://fonts.googleapis.com/css2?family=Oswald:wght@400;500;600;700&family=JetBrains+Mono:wght@400;500;700&display=swap');
    .mrs-root {
      --paper: #F0EEE6; --paper-line: #D8D4C6; --ink: #1C2A33; --ink-soft: #5C6B73;
      --steel: #8A94A6; --accent: #D9601B; --accent-dark: #B84B10; --line: #C9CFC6; --card: #FBFAF6;
      font-family: 'Apple SD Gothic Neo','Malgun Gothic',-apple-system,sans-serif;
      color: var(--ink); min-height: 100%;
      background:
        repeating-linear-gradient(0deg, transparent, transparent 27px, rgba(28,42,51,0.035) 28px),
        repeating-linear-gradient(90deg, transparent, transparent 27px, rgba(28,42,51,0.035) 28px),
        var(--paper);
    }
    .mrs-mono { font-family: 'JetBrains Mono', monospace; }
    .mrs-display { font-family: 'Oswald', 'Apple SD Gothic Neo', sans-serif; letter-spacing: 0.02em; }
    .mrs-header { background: var(--ink); color: #EDEAE0; padding: 18px 20px; display: flex; justify-content: space-between; align-items: center; gap: 16px; flex-wrap: wrap; border-bottom: 3px solid var(--accent); }
    .mrs-project-chip { display: flex; align-items: center; gap: 8px; border: 1px solid #3A4954; border-radius: 20px; padding: 6px 14px; font-size: 12px; color: #C9CFC6; }
    .mrs-project-chip b { color: #EDEAE0; font-weight: 600; font-size: 13px; }
    .mrs-header-right { display: flex; align-items: center; gap: 10px; flex-wrap: wrap; }
    .mrs-user-chip { font-size: 12px; color: #C9CFC6; display: flex; align-items: center; gap: 6px; }
    .mrs-logout-btn, .mrs-refresh-btn { display: flex; align-items: center; gap: 6px; background: none; border: 1px solid #3A4954; color: #C9CFC6; border-radius: 20px; padding: 6px 12px; font-size: 12px; cursor: pointer; }
    .mrs-logout-btn:hover, .mrs-refresh-btn:hover { border-color: var(--accent); color: #EDEAE0; }
    .mrs-tabs { display: flex; gap: 0; background: var(--card); border-bottom: 1px solid var(--line); padding: 0 16px; flex-wrap: wrap; }
    .mrs-tab { display: flex; align-items: center; gap: 7px; padding: 12px 18px; font-size: 14px; font-weight: 600; color: var(--ink-soft); cursor: pointer; border-bottom: 3px solid transparent; transition: all .15s ease; background: none; border-top:none; border-left:none; border-right:none; }
    .mrs-tab.active { color: var(--ink); border-bottom-color: var(--accent); }
    .mrs-tab:hover:not(.active) { color: var(--ink); background: rgba(217,96,27,0.05); }
    .mrs-body { padding: 20px; max-width: 1150px; margin: 0 auto; }
    .mrs-card { background: var(--card); border: 1px solid var(--line); border-radius: 3px; box-shadow: 0 1px 2px rgba(28,42,51,0.06); }
    .mrs-field-label { font-size: 12px; font-weight: 600; color: var(--ink-soft); margin-bottom: 6px; display: block; text-transform: uppercase; letter-spacing: 0.04em; }
    .mrs-input, .mrs-select, .mrs-textarea { width: 100%; box-sizing: border-box; padding: 9px 10px; border: 1px solid var(--line); border-radius: 2px; background: #fff; font-size: 14px; color: var(--ink); font-family: inherit; }
    .mrs-input:focus, .mrs-select:focus, .mrs-textarea:focus { outline: none; border-color: var(--accent); box-shadow: 0 0 0 3px rgba(217,96,27,0.12); }
    .mrs-input:disabled, .mrs-select:disabled { background: #F1EFE9; color: var(--ink-soft); }
    .mrs-top-grid { display: grid; grid-template-columns: 1fr 1fr 1fr; gap: 8px; }
    @media (max-width: 480px) { .mrs-top-grid { gap: 6px; } .mrs-top-grid .mrs-field-label { font-size: 10px; } .mrs-top-grid input, .mrs-top-grid select { font-size: 12px; padding: 7px 6px; } }
    .mrs-zone-grid { display: grid; grid-template-columns: 1fr 1fr 1fr; gap: 8px; }
    @media (max-width: 480px) { .mrs-zone-grid { gap: 6px; } .mrs-zone-grid select { font-size: 12px; padding: 7px 4px; } }
    .mrs-item-row { display: grid; grid-template-columns: 1.6fr 1fr 0.7fr 0.6fr 0.7fr auto; gap: 6px; align-items: end; padding: 10px 0; border-bottom: 1px dashed var(--line); }
    @media (max-width: 480px) { .mrs-item-row { gap: 4px; } .mrs-item-row select, .mrs-item-row input { font-size: 12px; padding: 7px 3px; } }
    .mrs-btn { display: inline-flex; align-items: center; gap: 6px; padding: 10px 16px; border-radius: 2px; font-size: 14px; font-weight: 600; cursor: pointer; border: 1px solid transparent; transition: all .15s ease; }
    .mrs-btn-primary { background: var(--accent); color: #fff; }
    .mrs-btn-primary:hover { background: var(--accent-dark); }
    .mrs-btn-ghost { background: transparent; color: var(--ink-soft); border-color: var(--line); }
    .mrs-btn-ghost:hover { border-color: var(--ink-soft); color: var(--ink); }
    .mrs-btn-danger { background: transparent; color: #B84B10; }
    .mrs-btn:disabled { opacity: 0.5; cursor: not-allowed; }
    .mrs-chip { display: inline-flex; align-items: center; padding: 3px 9px; border-radius: 20px; font-size: 12px; font-weight: 600; border: 1px solid; white-space: nowrap; }
    .mrs-table-wrap { overflow-x: auto; border: 1px solid var(--line); border-radius: 3px; background: var(--card); }
    table.mrs-table { width: 100%; border-collapse: collapse; font-size: 13px; min-width: 950px; }
    table.mrs-table th { text-align: left; padding: 10px 12px; background: var(--ink); color: #C9CFC6; font-size: 11px; text-transform: uppercase; letter-spacing: 0.04em; position: sticky; top: 0; }
    table.mrs-table td { padding: 10px 12px; border-bottom: 1px solid var(--paper-line); vertical-align: middle; }
    table.mrs-table tr:hover td { background: rgba(217,96,27,0.04); }
    .mrs-stat { display: flex; flex-direction: column; gap: 2px; padding: 10px 16px; border-right: 1px solid var(--line); }
    .mrs-stat:last-child { border-right: none; }
    .mrs-stat .n { font-size: 22px; font-weight: 700; }
    .mrs-stat .l { font-size: 11px; color: var(--ink-soft); text-transform: uppercase; letter-spacing: 0.04em; }
    select.mrs-status-select { font-size: 12px; font-weight: 600; border-radius: 20px; padding: 4px 24px 4px 10px; border: 1px solid; cursor: pointer; -webkit-appearance: none; appearance: none; background-repeat: no-repeat; background-position: right 8px center; background-size: 10px; }
    .mrs-empty { text-align: center; padding: 40px 20px; color: var(--ink-soft); }
    .mrs-spin { animation: mrs-spin 1s linear infinite; }
    @keyframes mrs-spin { to { transform: rotate(360deg); } }
    .mrs-login-wrap { min-height: 100vh; display: flex; align-items: center; justify-content: center; padding: 20px; }
    .mrs-login-card { width: 100%; max-width: 380px; background: var(--card); border: 1px solid var(--line); border-top: 4px solid var(--accent); border-radius: 3px; padding: 32px 28px; box-shadow: 0 4px 16px rgba(28,42,51,0.08); }
    .mrs-role-badge { display: inline-flex; align-items: center; gap: 5px; font-size: 11px; font-weight: 600; padding: 2px 9px; border-radius: 20px; }
  `}</style>
);

function StatusBadge({ value }) {
  const c = STATUS_COLOR[value] || FALLBACK_STATUS_COLOR;
  return <span className="mrs-chip" style={{ background: c.bg, color: c.fg, borderColor: c.bd }}>{value || '알 수 없음'}</span>;
}

function StatusSelect({ value, options, onChange }) {
  const c = STATUS_COLOR[value] || FALLBACK_STATUS_COLOR;
  const safe = options.includes(value) ? value : options[0];
  return (
    <select className="mrs-status-select" value={safe} onChange={e => onChange(e.target.value)} style={{ background: c.bg, color: c.fg, borderColor: c.bd }}>
      {options.map(s => <option key={s} value={s}>{s}</option>)}
    </select>
  );
}

// ── 서명패드 ─────────────────────────────────────────────
function SignaturePad({ onChange }) {
  const canvasRef = useRef(null);
  const drawing = useRef(false);
  function getPos(e, canvas) {
    const rect = canvas.getBoundingClientRect();
    return { x: e.clientX - rect.left, y: e.clientY - rect.top };
  }
  function start(e) {
    drawing.current = true;
    const ctx = canvasRef.current.getContext('2d');
    const { x, y } = getPos(e, canvasRef.current);
    ctx.beginPath(); ctx.moveTo(x, y);
  }
  function move(e) {
    if (!drawing.current) return;
    const ctx = canvasRef.current.getContext('2d');
    const { x, y } = getPos(e, canvasRef.current);
    ctx.lineTo(x, y); ctx.strokeStyle = '#1C2A33'; ctx.lineWidth = 2.2; ctx.lineCap = 'round'; ctx.stroke();
  }
  function end() {
    if (!drawing.current) return;
    drawing.current = false;
    onChange(canvasRef.current.toDataURL('image/png'));
  }
  function clear() {
    const canvas = canvasRef.current;
    canvas.getContext('2d').clearRect(0, 0, canvas.width, canvas.height);
    onChange('');
  }
  return (
    <div>
      <canvas
        ref={canvasRef} width={280} height={120}
        style={{ width: '100%', maxWidth: 280, height: 120, background: '#fff', border: '1px solid var(--line)', borderRadius: 4, touchAction: 'none', cursor: 'crosshair' }}
        onPointerDown={start} onPointerMove={move} onPointerUp={end} onPointerLeave={end}
      />
      <button type="button" className="mrs-btn mrs-btn-ghost" style={{ marginTop: 6, padding: '4px 10px', fontSize: 12 }} onClick={clear}>지우고 다시 서명</button>
    </div>
  );
}

function ConfirmSignaturePanel({ deliverLabel, receiveLabel, deliverNameDefault, receiveNameDefault, onCancel, onSubmit, saving }) {
  const [deliverName, setDeliverName] = useState(deliverNameDefault || '');
  const [receiveName, setReceiveName] = useState(receiveNameDefault || '');
  const [deliverSig, setDeliverSig] = useState('');
  const [receiveSig, setReceiveSig] = useState('');
  function submit() {
    if (!deliverName.trim() || !receiveName.trim()) { alert('인도자, 인수자 이름을 모두 입력해주세요.'); return; }
    if (!deliverSig || !receiveSig) { alert('양쪽 서명을 모두 받아주세요.'); return; }
    onSubmit({ deliverName: deliverName.trim(), deliverSignature: deliverSig, receiveName: receiveName.trim(), receiveSignature: receiveSig });
  }
  return (
    <div className="mrs-card" style={{ padding: 16, marginTop: 10, background: '#F1EFE9' }}>
      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 14 }}>
        <div>
          <label className="mrs-field-label">{deliverLabel}</label>
          <input className="mrs-input" value={deliverName} onChange={e => setDeliverName(e.target.value)} placeholder="이름" style={{ marginBottom: 8 }} />
          <SignaturePad onChange={setDeliverSig} />
        </div>
        <div>
          <label className="mrs-field-label">{receiveLabel}</label>
          <input className="mrs-input" value={receiveName} onChange={e => setReceiveName(e.target.value)} placeholder="이름" style={{ marginBottom: 8 }} />
          <SignaturePad onChange={setReceiveSig} />
        </div>
      </div>
      <div style={{ display: 'flex', gap: 8, marginTop: 14 }}>
        <button className="mrs-btn mrs-btn-primary" onClick={submit} disabled={saving}><PenLine size={15} /> 서명 완료 및 확인</button>
        <button className="mrs-btn mrs-btn-ghost" onClick={onCancel}>취소</button>
      </div>
    </div>
  );
}

// ── PDF 생성 (한글 폰트 임베드) ────────────────────────────
let pdfFontLoaded = false;
function ensurePdfFont(doc) {
  if (!pdfFontLoaded) {
    doc.addFileToVFS('NanumGothic.ttf', NanumGothicBase64);
    doc.addFont('NanumGothic.ttf', 'NanumGothic', 'normal');
    pdfFontLoaded = true;
  }
  doc.setFont('NanumGothic');
}

function generateDocPdf({ title, docNo, dateStr, projectName, zoneStr, items, catalog = [], isReturn = false, deliverLabel, deliverName, deliverSignature, receiveLabel, receiveName, receiveSignature }) {
  const doc = new jsPDF({ unit: 'mm', format: 'a5' });
  // 한글 폰트를 매 인스턴스마다 등록
  doc.addFileToVFS('NanumGothic.ttf', NanumGothicBase64);
  doc.addFont('NanumGothic.ttf', 'NanumGothic', 'normal');
  doc.setFont('NanumGothic');

  const pw = doc.internal.pageSize.getWidth();
  let y = 16;

  doc.setFontSize(16);
  doc.text(title, pw / 2, y, { align: 'center' });
  y += 6;
  doc.setFontSize(9);
  doc.setTextColor(120);
  doc.text(docNo, pw / 2, y, { align: 'center' });
  doc.setTextColor(0);
  y += 10;

  doc.setFontSize(10);
  doc.text(`일자: ${dateStr}`, 14, y);
  doc.text(`프로젝트: ${projectName || '-'}`, pw - 14, y, { align: 'right' });
  y += 6;
  if (zoneStr) { doc.text(`구역: ${zoneStr}`, 14, y); y += 8; }
  else { y += 2; }

  doc.setDrawColor(200);
  doc.line(14, y, pw - 14, y);
  y += 6;
  doc.setFontSize(9);
  if (isReturn) {
    // 반출확인서: 품목 / 보관장소 / 무게
    doc.text('품목', 14, y);
    doc.text('보관장소', 60, y);
    doc.text('무게', pw - 14, y, { align: 'right' });
    y += 4;
    doc.line(14, y, pw - 14, y);
    y += 6;
    items.forEach(it => {
      doc.text(String(it.name || ''), 14, y);
      doc.text(String(it.storageLocation || '-'), 60, y);
      const hasW = it.weight !== '' && it.weight !== undefined && it.weight !== null && !isNaN(Number(it.weight));
      const wStr = hasW ? `${Number(it.weight).toLocaleString()} kg` : (Number(it.qty) > 0 ? `${Number(it.qty).toLocaleString()} ${it.unit || ''}` : '-');
      doc.text(wStr, pw - 14, y, { align: 'right' });
      y += 6;
    });
  } else {
    doc.text('품목', 14, y);
    doc.text('규격', 60, y);
    doc.text('수량', pw - 14, y, { align: 'right' });
    y += 4;
    doc.line(14, y, pw - 14, y);
    y += 6;
    items.forEach(it => {
      doc.text(String(it.name || ''), 14, y);
      doc.text(String(it.spec || '-'), 60, y);
      const cat = findCatalogItem(catalog, it.name, it.spec);
      const conv = cat && ((cat.bigUnit && Number(cat.factor1) > 0) || (cat.midUnit && Number(cat.factor2) > 0));
      if (conv) {
        const bigStr = formatStockByUnit(cat, it.qty);
        doc.text(bigStr, pw - 14, y, { align: 'right' });
        doc.setFontSize(7);
        doc.setTextColor(130);
        y += 3.5;
        doc.text(`(${(Number(it.qty)||0).toLocaleString()} ${it.unit})`, pw - 14, y, { align: 'right' });
        doc.setTextColor(0);
        doc.setFontSize(9);
        y += 6;
      } else {
        doc.text(`${it.qty} ${it.unit}`, pw - 14, y, { align: 'right' });
        y += 6;
      }
    });
  }
  y += 6;

  const boxW = (pw - 14 * 2 - 8) / 2;
  const boxH = 40;
  doc.setDrawColor(150);
  doc.rect(14, y, boxW, boxH);
  doc.rect(14 + boxW + 8, y, boxW, boxH);
  doc.setFontSize(9);
  doc.text(deliverLabel, 14 + boxW / 2, y + 6, { align: 'center' });
  doc.text(receiveLabel, 14 + boxW + 8 + boxW / 2, y + 6, { align: 'center' });
  if (deliverSignature) { try { doc.addImage(deliverSignature, 'PNG', 16, y + 9, boxW - 4, boxH - 18); } catch (e) {} }
  if (receiveSignature) { try { doc.addImage(receiveSignature, 'PNG', 14 + boxW + 10, y + 9, boxW - 4, boxH - 18); } catch (e) {} }
  doc.setFontSize(8);
  doc.text(deliverName || '', 14 + boxW / 2, y + boxH - 3, { align: 'center' });
  doc.text(receiveName || '', 14 + boxW + 8 + boxW / 2, y + boxH - 3, { align: 'center' });

  doc.save(`${title}_${docNo}.pdf`);
}

// ── 품목 행 편집기 (카탈로그 기반) ────────────────────────
function ItemRowEditor({ item, catalog, onChange, onRemove, removable, stockInfo }) {
  const names = catalogNames(catalog);
  const specs = catalogSpecs(catalog, item.name);
  const cat = findCatalogItem(catalog, item.name, item.spec);

  const hasMid = cat && cat.midUnit && (Number(cat.factor2) || 0) > 0;
  const hasBig = cat && cat.bigUnit && (Number(cat.factor1) || 0) > 0;
  const baseUnit = cat ? cat.unit : (item.unit || 'EA');
  const conv = hasBig || hasMid;

  const reqQty = Number(item.qty) || 0;
  const hasStock = stockInfo !== null && stockInfo !== undefined;
  const available = hasStock ? stockInfo.available : 0;
  const real = hasStock ? stockInfo.real : 0;
  const overStock = hasStock && reqQty > available;

  function recalc(next) {
    const c = findCatalogItem(catalog, next.name, next.spec);
    const total = convertToBase(c, next.big, next.mid, next.small);
    onChange({ ...next, qty: total, unit: c ? c.unit : (next.unit || 'EA') });
  }
  function handleNameChange(name) {
    const spec = catalogSpecs(catalog, name)[0] || '';
    recalc({ ...item, name, spec, big: '', mid: '', small: '' });
  }
  function handleSpecChange(spec) {
    recalc({ ...item, spec, big: '', mid: '', small: '' });
  }

  return (
    <div className="mrs-card" style={{ padding: 12, marginBottom: 8, background: '#F7F5EF' }}>
      <div style={{ display: 'grid', gridTemplateColumns: '1.4fr 1.4fr auto', gap: 6, marginBottom: 8, alignItems: 'end' }}>
        <div><span style={{ fontSize: 10, color: 'var(--ink-soft)' }}>품목</span><select className="mrs-select" value={item.name} onChange={e => handleNameChange(e.target.value)}>{names.length === 0 ? <option value="">품목 없음</option> : names.map(n => <option key={n} value={n}>{n}</option>)}</select></div>
        <div><span style={{ fontSize: 10, color: 'var(--ink-soft)' }}>규격</span><select className="mrs-select" value={item.spec} onChange={e => handleSpecChange(e.target.value)}>{specs.map(s => <option key={s} value={s}>{s}</option>)}</select></div>
        <button className="mrs-btn mrs-btn-danger" onClick={onRemove} disabled={!removable} title="삭제" style={{ padding: 8 }}><Trash2 size={16} /></button>
      </div>

      {hasStock && (
        <div style={{ display: 'flex', justifyContent: 'flex-end', gap: 5, marginBottom: 8, flexWrap: 'wrap' }}>
          <span style={{ fontSize: 11, padding: '3px 9px', borderRadius: 8, textAlign: 'center', lineHeight: 1.3,
            border: `1.5px solid ${overStock ? '#D9601B' : '#2E6B47'}`,
            background: overStock ? '#FBE7DA' : '#E1EBE3', color: overStock ? '#B84B10' : '#2E6B47' }}>
            <span style={{ fontSize: 8, display: 'block', opacity: 0.8, fontWeight: 600 }}>가용</span>
            {formatStockByUnit(cat, available)}
            {conv && <span style={{ fontSize: 9, opacity: 0.7 }}> ({available.toLocaleString()})</span>}
          </span>
          <span style={{ fontSize: 11, padding: '3px 9px', borderRadius: 8, textAlign: 'center', lineHeight: 1.3,
            border: '1.5px solid #B0A99A', background: '#FAF8F2', color: 'var(--ink-soft)' }}>
            <span style={{ fontSize: 8, display: 'block', opacity: 0.8, fontWeight: 600 }}>실재고</span>
            {formatStockByUnit(cat, real)}
            {conv && <span style={{ fontSize: 9, opacity: 0.7 }}> ({real.toLocaleString()})</span>}
          </span>
        </div>
      )}

      <div style={{ display: 'flex', gap: 8, alignItems: 'flex-end', flexWrap: 'wrap' }}>
        {hasBig && (
          <div style={{ width: 80 }}>
            <span style={{ fontSize: 10, color: 'var(--ink-soft)' }}>{cat.bigUnit}</span>
            <input className="mrs-input" type="number" min="0" value={item.big} onChange={e => recalc({ ...item, big: e.target.value })} placeholder="0" />
          </div>
        )}
        {hasMid && (
          <div style={{ width: 80 }}>
            <span style={{ fontSize: 10, color: 'var(--ink-soft)' }}>{cat.midUnit}</span>
            <input className="mrs-input" type="number" min="0" value={item.mid} onChange={e => recalc({ ...item, mid: e.target.value })} placeholder="0" />
          </div>
        )}
        <div style={{ width: 80 }}>
          <span style={{ fontSize: 10, color: 'var(--ink-soft)' }}>{baseUnit}</span>
          <input className="mrs-input" type="number" min="0" value={item.small} onChange={e => recalc({ ...item, small: e.target.value })} placeholder="0" />
        </div>
        <div style={{ flex: 1, textAlign: 'right', minWidth: 90 }}>
          <span style={{ fontSize: 10, color: 'var(--ink-soft)' }}>= 총 {baseUnit}</span>
          <div className="mrs-mono" style={{ fontSize: 18, fontWeight: 700, color: 'var(--accent)' }}>{reqQty.toLocaleString()}</div>
        </div>
      </div>
      {overStock && (
        <div style={{ fontSize: 11, color: '#B84B10', marginTop: 6, display: 'flex', alignItems: 'center', gap: 4 }}>
          <AlertCircle size={13} /> 요청량({reqQty.toLocaleString()})이 가용재고({available.toLocaleString()})를 초과합니다
        </div>
      )}
      {(hasBig || hasMid) && (
        <div style={{ fontSize: 10, color: 'var(--ink-soft)', marginTop: 4 }}>
          {hasMid ? `1${cat.bigUnit} = ${cat.factor1}${cat.midUnit}, 1${cat.midUnit} = ${cat.factor2}${baseUnit}` : hasBig ? `1${cat.bigUnit} = ${cat.factor1}${baseUnit}` : ''}
        </div>
      )}
    </div>
  );
}

// ── 로그인 화면 ─────────────────────────────────────────
function LoginScreen({ onLogin, loading, error }) {
  const [username, setUsername] = useState('');
  const [password, setPassword] = useState('');
  function submit() {
    if (!username.trim() || !password) { alert('아이디와 비밀번호를 입력해주세요.'); return; }
    onLogin(username.trim(), password);
  }
  return (
    <div className="mrs-root">
      <GlobalStyle />
      <div className="mrs-login-wrap">
        <div className="mrs-login-card">
          <div style={{ display: 'flex', alignItems: 'center', gap: 8, marginBottom: 4 }}>
            <Building2 size={20} color="var(--accent)" />
            <span className="mrs-display" style={{ fontSize: 18, fontWeight: 600 }}>자재 요청 관리 시스템</span>
          </div>
          <div style={{ fontSize: 12, color: 'var(--ink-soft)', marginBottom: 24 }}>로그인 · 건국이엔아이 공무팀</div>
          <label className="mrs-field-label">아이디</label>
          <input className="mrs-input" value={username} onChange={e => setUsername(e.target.value)} onKeyDown={e => e.key === 'Enter' && submit()} placeholder="아이디" style={{ marginBottom: 14 }} />
          <label className="mrs-field-label">비밀번호</label>
          <input className="mrs-input" type="password" value={password} onChange={e => setPassword(e.target.value)} onKeyDown={e => e.key === 'Enter' && submit()} placeholder="비밀번호" style={{ marginBottom: 14 }} />
          {error && <div style={{ display: 'flex', alignItems: 'center', gap: 6, color: '#B84B10', fontSize: 12, marginBottom: 14 }}><AlertCircle size={14} /> {error}</div>}
          <button className="mrs-btn mrs-btn-primary" style={{ width: '100%', justifyContent: 'center' }} onClick={submit} disabled={loading}>
            {loading ? <Loader2 size={15} className="mrs-spin" /> : <Lock size={15} />} 로그인
          </button>
        </div>
      </div>
    </div>
  );
}

// ── 팀장: 자재요청 시트 ─────────────────────────────────
function RequestForm({ session, projectName, catalog, stock, requests, onSubmit, saving }) {
  const [note, setNote] = useState('');
  const [items, setItems] = useState([newItemRow(catalog)]);
  const [justSubmitted, setJustSubmitted] = useState(false);

  useEffect(() => { setItems([newItemRow(catalog)]); }, [catalog.length]);

  function updateItem(id, updated) { setItems(items.map(it => it.id === id ? updated : it)); }
  function addItem() { setItems([...items, newItemRow(catalog)]); }
  function removeItem(id) { if (items.length === 1) return; setItems(items.filter(it => it.id !== id)); }

  const [checking, setChecking] = useState(false);

  async function handleSubmit() {
    if (catalog.length === 0) { alert('품목이 등록되어 있지 않습니다.'); return; }
    const valid = items.filter(it => it.name && Number(it.qty) > 0);
    if (valid.length === 0) { alert('최소 1개 이상의 품목에 수량을 입력해주세요.'); return; }

    // A안: 제출 직전 서버에서 최신 요청 목록을 다시 불러와 가용재고 재검증 (초과 시에만 확인창)
    let latestRequests = requests;
    try {
      setChecking(true);
      const fresh = await apiGet('list');
      if (Array.isArray(fresh)) latestRequests = fresh;
    } catch (e) { /* 조회 실패 시 로컬 기준으로 진행 */ }
    finally { setChecking(false); }

    const overList = [];
    valid.forEach(it => {
      const info = computeStockInfo(stock, latestRequests, session.projectId, it.name, it.spec);
      if (info && Number(it.qty) > info.available) {
        overList.push(`· ${it.name} ${it.spec}: 요청 ${formatStockByUnit(findCatalogItem(catalog, it.name, it.spec), it.qty)} / 가용 ${formatStockByUnit(findCatalogItem(catalog, it.name, it.spec), info.available)}`);
      }
    });
    if (overList.length > 0) {
      const ok = confirm(`다른 팀장의 요청으로 아래 품목이 가용재고를 초과합니다.\n\n${overList.join('\n')}\n\n그래도 제출할까요?`);
      if (!ok) return;
    }

    const payload = {
      id: genId(), reqNo: genReqNo(), requester: session.name, username: session.username,
      projectId: session.projectId, zoneName: '', process: '', note: note.trim(), createdAt: new Date().toISOString(),
      items: valid.map(it => ({ id: genId(), name: it.name, spec: it.spec, qty: it.qty, unit: it.unit, status: '요청됨' })),
    };
    await onSubmit(payload);
    setNote(''); setItems([newItemRow(catalog)]);
    setJustSubmitted(true);
    setTimeout(() => setJustSubmitted(false), 3000);
  }

  return (
    <div className="mrs-card" style={{ padding: 22 }}>
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 18 }}>
        <h2 className="mrs-display" style={{ fontSize: 18, margin: 0, fontWeight: 600 }}>자재 요청 시트</h2>
        <span className="mrs-mono" style={{ fontSize: 11, color: 'var(--ink-soft)' }}>NEW REQUEST</span>
      </div>

      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 8, marginBottom: 14 }}>
        <div><label className="mrs-field-label">요청자</label><input className="mrs-input" value={session.name} disabled /></div>
        <div><label className="mrs-field-label">프로젝트</label><input className="mrs-input" value={projectName} disabled /></div>
      </div>

      <div style={{ marginBottom: 8 }}><label className="mrs-field-label">요청 품목</label></div>
      {catalog.length === 0 ? (
        <div style={{ padding: 10, background: '#FBE7DA', color: '#B84B10', fontSize: 13, borderRadius: 3, marginBottom: 10 }}>
          등록된 품목이 없습니다.
        </div>
      ) : (
        <>
          {items.map(it => (
            <ItemRowEditor key={it.id} item={it} catalog={catalog}
              stockInfo={computeStockInfo(stock, requests, session.projectId, it.name, it.spec)}
              onChange={u => updateItem(it.id, u)} onRemove={() => removeItem(it.id)} removable={items.length > 1} />
          ))}
          <button className="mrs-btn mrs-btn-ghost" style={{ marginTop: 10 }} onClick={addItem}><Plus size={15} /> 품목 추가</button>
        </>
      )}

      <div style={{ marginTop: 18 }}>
        <label className="mrs-field-label">특이사항 (선택)</label>
        <input className="mrs-input" value={note} onChange={e => setNote(e.target.value)} placeholder="" />
      </div>

      <div style={{ display: 'flex', alignItems: 'center', gap: 12, marginTop: 22 }}>
        <button className="mrs-btn mrs-btn-primary" onClick={handleSubmit} disabled={saving || checking}>
          {(saving || checking) ? <Loader2 size={15} className="mrs-spin" /> : <ClipboardList size={15} />} {checking ? '재고 확인 중…' : '요청 제출'}
        </button>
        {justSubmitted && <span style={{ display: 'flex', alignItems: 'center', gap: 6, color: '#2E6B47', fontSize: 13, fontWeight: 600 }}><CheckCircle2 size={16} /> 요청이 접수되었습니다</span>}
      </div>
    </div>
  );
}

// ── 팀장: 요청리스트 (본인 요청 조회 + 삭제 + 입고확인 + PDF) ──
function MyRequestList({ requests, session, projects, catalog = [], stock = [], onConfirmReceipt, onDelete, saving }) {
  const [confirmingReqId, setConfirmingReqId] = useState(null);
  const projectNameById = {};
  projects.forEach(p => { projectNameById[p.id] = p.name; });

  const mine = requests
    .filter(r => (r.username ? r.username === session.username : r.requester === session.name))
    .slice()
    .sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt));

  function allRequested(r) { return r.items.every(it => it.status === '요청됨'); }
  function isRejected(r) { return r.items.every(it => it.status === '반려됨'); }
  function allConfirmedOrDelivered(r) { return r.items.every(it => it.status === '확인됨' || it.status === '입고완료'); }
  function allDelivered(r) { return r.items.every(it => it.status === '입고완료'); }

  // 이 요청을 제외한 가용재고 (자기 자신 제외)
  function availableExcluding(r, name, spec) {
    const stockItem = stock.find(s => s.projectId === r.projectId && s.itemName === name && s.itemSpec === spec);
    if (!stockItem) return null;
    let delivered = 0, inProgress = 0;
    requests.forEach(rr => {
      if (rr.projectId !== r.projectId || rr.id === r.id) return;
      rr.items.forEach(it => {
        if (it.name !== name || it.spec !== spec) return;
        const q = Number(it.qty) || 0;
        if (it.status === '입고완료') { if (rr.confirmedAt) delivered += q; }
        else if (it.status === '요청됨' || it.status === '확인됨') { inProgress += q; }
      });
    });
    return (Number(stockItem.qty) || 0) - delivered - inProgress;
  }

  async function handleConfirm(r) {
    if (!confirm('입고확인하시겠습니까?')) return;
    // 서명 없이 확인 — 인도자(자재팀)/인수자(팀장) 이름만 기록
    await onConfirmReceipt(r.id, { deliverName: '자재팀', deliverSignature: '', receiveName: session.name, receiveSignature: '' });
    setConfirmingReqId(null);
  }

  function downloadPdf(r) {
    generateDocPdf({
      title: '거래명세표', docNo: r.reqNo, dateStr: fmtDate(r.confirmedAt || r.createdAt),
      projectName: projectNameById[r.projectId], zoneStr: r.zoneName,
      items: r.items, catalog, deliverLabel: '인도자 (자재팀)', deliverName: r.deliverName, deliverSignature: r.deliverSignature,
      receiveLabel: '인수자 (현장팀장)', receiveName: r.receiveName, receiveSignature: r.receiveSignature,
    });
  }

  return (
    <div>
      <h2 className="mrs-display" style={{ fontSize: 18, margin: '0 0 14px', fontWeight: 600 }}>요청리스트</h2>
      {mine.length === 0 ? (
        <div className="mrs-card mrs-empty">제출한 요청이 없습니다.</div>
      ) : mine.map(r => {
        const rejected = isRejected(r);
        const rejectNote = rejected && r.note && r.note.includes('[반려]') ? r.note.split('[반려]').pop().trim() : '';
        return (
        <div className="mrs-card" key={r.id} style={{ padding: 16, marginBottom: 12, borderColor: rejected ? '#F0A97A' : undefined }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 8, flexWrap: 'wrap', gap: 6 }}>
            <span className="mrs-mono" style={{ fontSize: 12, color: 'var(--ink-soft)' }}>{r.reqNo}</span>
            <span className="mrs-mono" style={{ fontSize: 12, color: 'var(--ink-soft)' }}>{fmtDate(r.createdAt)}</span>
          </div>
          {r.note && !rejected && <div style={{ fontSize: 13, color: 'var(--ink-soft)', marginBottom: 10 }}>{r.note}</div>}
          {r.items.map(it => {
            const q = formatItemQty(catalog, it.name, it.spec, it.qty, it.unit);
            const avail = allRequested(r) ? availableExcluding(r, it.name, it.spec) : null;
            const over = avail !== null && (Number(it.qty) || 0) > avail;
            return (
            <div key={it.id} style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', padding: '6px 0', borderBottom: '1px dashed var(--paper-line)' }}>
              <span style={{ fontSize: 13 }}>
                <b>{it.name}</b> {it.spec}
                <span style={{ fontWeight: 700, color: 'var(--accent)', marginLeft: 6 }}>{q.big}</span>
                {q.conv && <span style={{ fontSize: 11, color: 'var(--ink-soft)' }}> ({q.baseStr})</span>}
              </span>
              <span style={{ display: 'flex', gap: 5, alignItems: 'center' }}>
                {over && <span style={{ fontSize: 10, padding: '2px 7px', borderRadius: 6, background: '#FBE7DA', color: '#B84B10', border: '1px solid #F0A97A' }}>가용초과</span>}
                <StatusBadge value={it.status} />
              </span>
            </div>
            );
          })}

          {rejected && (
            <div style={{ marginTop: 10, padding: 9, background: '#FBE7DA', borderRadius: 6, fontSize: 12, color: '#B84B10' }}>
              ⚠ 자재팀 반려{rejectNote ? `: ${rejectNote}` : ''} — 삭제 후 다시 요청해주세요.
            </div>
          )}

          <div style={{ display: 'flex', gap: 8, marginTop: 12, flexWrap: 'wrap' }}>
            {(allRequested(r) || rejected) && (
              <button className="mrs-btn mrs-btn-danger" style={{ borderColor: '#F0A97A' }} onClick={() => { if (confirm('이 요청을 삭제할까요?')) onDelete(r.id); }}>
                <Trash2 size={15} /> {rejected ? '삭제 후 재요청' : '요청 삭제'}
              </button>
            )}
            {allDelivered(r) ? (
              <button className="mrs-btn mrs-btn-ghost" onClick={() => downloadPdf(r)}><Download size={15} /> 거래명세표 다운로드</button>
            ) : allConfirmedOrDelivered(r) ? (
              <button className="mrs-btn mrs-btn-primary" onClick={() => handleConfirm(r)} disabled={saving}><CheckCircle2 size={15} /> 입고확인</button>
            ) : null}
          </div>
        </div>
        );
      })}
    </div>
  );
}

// ── 팀장: 물량반출 ──────────────────────────────────────
// 반출 품목 1개를 "무게 320kg · 보관 A동" 형식으로 표시
function formatReturnItem(it) {
  const w = (it.weight === '' || it.weight === undefined || it.weight === null) ? null : Number(it.weight);
  const hasW = w !== null && !isNaN(w);
  const loc = it.storageLocation || '';
  // 구버전 호환: weight 없고 qty 있으면 기존 수량 표기
  const legacy = !hasW && !loc && (Number(it.qty) || 0) > 0;
  return { hasW, w, loc, legacy, qtyStr: legacy ? `${(Number(it.qty) || 0).toLocaleString()} ${it.unit || ''}` : '' };
}

function ReturnPanel({ session, projectName, catalog, returns, onSubmit, saving }) {
  const [reason, setReason] = useState('');
  const [items, setItems] = useState([newReturnRow(catalog)]);
  const [justSubmitted, setJustSubmitted] = useState(false);

  useEffect(() => { setItems([newReturnRow(catalog)]); }, [catalog.length]);

  function updateItem(id, updated) { setItems(items.map(it => it.id === id ? updated : it)); }
  function addItem() { setItems([...items, newReturnRow(catalog)]); }
  function removeItem(id) { if (items.length === 1) return; setItems(items.filter(it => it.id !== id)); }

  async function handleSubmit() {
    if (catalog.length === 0) { alert('품목이 등록되어 있지 않습니다.'); return; }
    const valid = items.filter(it => it.name);
    if (valid.length === 0) { alert('최소 1개 이상의 품목을 선택해주세요.'); return; }
    const payload = {
      id: genId(), reqNo: genReqNo(), requester: session.name, username: session.username,
      projectId: session.projectId, zoneName: '', reason: reason.trim(), createdAt: new Date().toISOString(),
      items: valid.map(it => ({ id: genId(), name: it.name, spec: '', qty: 0, unit: '', weight: it.weight === '' ? '' : Number(it.weight), storageLocation: (it.storageLocation || '').trim() })),
    };
    await onSubmit(payload);
    setReason(''); setItems([newReturnRow(catalog)]);
    setJustSubmitted(true);
    setTimeout(() => setJustSubmitted(false), 3000);
  }

  const mine = returns
    .filter(r => (r.username ? r.username === session.username : r.requester === session.name))
    .slice().sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt));

  function downloadPdf(r) {
    generateDocPdf({
      title: '반출확인서', docNo: r.reqNo, dateStr: fmtDate(r.confirmedAt || r.createdAt),
      projectName, zoneStr: r.zoneName, isReturn: true,
      items: r.items, catalog, deliverLabel: '인도자 (현장팀장)', deliverName: r.deliverName, deliverSignature: r.deliverSignature,
      receiveLabel: '인수자 (품질팀)', receiveName: r.receiveName, receiveSignature: r.receiveSignature,
    });
  }

  return (
    <div>
      <div className="mrs-card" style={{ padding: 22, marginBottom: 20 }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 18 }}>
          <h2 className="mrs-display" style={{ fontSize: 18, margin: 0, fontWeight: 600 }}>물량반출 요청</h2>
          <span className="mrs-mono" style={{ fontSize: 11, color: 'var(--ink-soft)' }}>RETURN REQUEST</span>
        </div>

        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 8, marginBottom: 14 }}>
          <div><label className="mrs-field-label">요청자</label><input className="mrs-input" value={session.name} disabled /></div>
          <div><label className="mrs-field-label">프로젝트</label><input className="mrs-input" value={projectName} disabled /></div>
        </div>

        <div style={{ marginBottom: 8 }}><label className="mrs-field-label">반출 품목 (품목 · 무게 · 보관장소)</label></div>
        {catalog.length === 0 ? (
          <div style={{ padding: 10, background: '#FBE7DA', color: '#B84B10', fontSize: 13, borderRadius: 3, marginBottom: 10 }}>
            등록된 품목이 없습니다.
          </div>
        ) : (
          <>
            {items.map(it => <ReturnItemEditor key={it.id} item={it} catalog={catalog} onChange={u => updateItem(it.id, u)} onRemove={() => removeItem(it.id)} removable={items.length > 1} />)}
            <button className="mrs-btn mrs-btn-ghost" style={{ marginTop: 10 }} onClick={addItem}><Plus size={15} /> 품목 추가</button>
          </>
        )}

        <div style={{ marginTop: 18 }}>
          <label className="mrs-field-label">반출 사유 (선택)</label>
          <input className="mrs-input" value={reason} onChange={e => setReason(e.target.value)} placeholder="" />
        </div>

        <div style={{ display: 'flex', alignItems: 'center', gap: 12, marginTop: 22 }}>
          <button className="mrs-btn mrs-btn-primary" onClick={handleSubmit} disabled={saving}>
            {saving ? <Loader2 size={15} className="mrs-spin" /> : <PackageMinus size={15} />} 반출 요청 제출
          </button>
          {justSubmitted && <span style={{ display: 'flex', alignItems: 'center', gap: 6, color: '#2E6B47', fontSize: 13, fontWeight: 600 }}><CheckCircle2 size={16} /> 요청이 접수되었습니다</span>}
        </div>
      </div>

      <h3 className="mrs-display" style={{ fontSize: 15, margin: '0 0 12px', fontWeight: 600 }}>반출내역</h3>
      {mine.length === 0 ? (
        <div className="mrs-card mrs-empty">제출한 반출요청이 없습니다.</div>
      ) : mine.map(r => {
        const rejected = r.status === '반려됨';
        const rejectNote = rejected && r.reason && r.reason.includes('[반려]') ? r.reason.split('[반려]').pop().trim() : '';
        return (
        <div className="mrs-card" key={r.id} style={{ padding: 16, marginBottom: 10, borderColor: rejected ? '#F0A97A' : undefined }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 6 }}>
            <span className="mrs-mono" style={{ fontSize: 12, color: 'var(--ink-soft)' }}>{r.reqNo}</span>
            <StatusBadge value={r.status} />
          </div>
          {r.reason && !rejected && <div style={{ fontSize: 13, color: 'var(--ink-soft)', marginBottom: 8 }}>{r.reason}</div>}
          {r.items.map(it => {
            const f = formatReturnItem(it);
            return (
            <div key={it.id} style={{ fontSize: 13, padding: '3px 0' }}>
              <b>{it.name}</b>
              {f.legacy ? <span style={{ color: 'var(--accent)', fontWeight: 700, marginLeft: 6 }}>{f.qtyStr}</span> : (
                <span style={{ marginLeft: 6 }}>
                  {f.hasW ? <span style={{ fontWeight: 700, color: 'var(--accent)' }}>{f.w.toLocaleString()} kg</span> : <span style={{ color: 'var(--ink-soft)' }}>무게 미입력</span>}
                  {f.loc && <span style={{ color: 'var(--ink-soft)' }}> · 보관 {f.loc}</span>}
                </span>
              )}
            </div>
            );
          })}
          {rejected && (
            <div style={{ marginTop: 8, padding: 9, background: '#FBE7DA', borderRadius: 6, fontSize: 12, color: '#B84B10' }}>
              ⚠ 품질팀 반려{rejectNote ? `: ${rejectNote}` : ''}
            </div>
          )}
          {r.status === '반출확인완료' && (
            <button className="mrs-btn mrs-btn-ghost" style={{ marginTop: 10 }} onClick={() => downloadPdf(r)}><Download size={15} /> 반출확인서 다운로드</button>
          )}
        </div>
        );
      })}
    </div>
  );
}

function LeaderApp({ session, requests, returns, projects, catalog, stock, onSubmit, onSubmitReturn, onConfirmReceipt, onDeleteRequest, saving }) {
  const [tab, setTab] = useState('form');
  const projectName = (projects.find(p => p.id === session.projectId) || {}).name || '(알 수 없음)';
  // 팀장 자신의 반출내역만 필터링
  const myReturns = returns.filter(r => (r.username ? r.username === session.username : r.requester === session.name));
  return (
    <div className="mrs-body">
      <div className="mrs-tabs" style={{ margin: '-20px -20px 20px', padding: '0 20px' }}>
        <button className={`mrs-tab ${tab === 'form' ? 'active' : ''}`} onClick={() => setTab('form')}><ClipboardList size={16} /> 자재요청 시트</button>
        <button className={`mrs-tab ${tab === 'mylist' ? 'active' : ''}`} onClick={() => setTab('mylist')}><ListChecks size={16} /> 요청리스트</button>
        <button className={`mrs-tab ${tab === 'return' ? 'active' : ''}`} onClick={() => setTab('return')}><PackageMinus size={16} /> 물량반출</button>
        <button className={`mrs-tab ${tab === 'returnlist' ? 'active' : ''}`} onClick={() => setTab('returnlist')}><CalendarDays size={16} /> 반출리스트</button>
      </div>
      {tab === 'form' && <RequestForm session={session} projectName={projectName} catalog={catalog} stock={stock} requests={requests} onSubmit={onSubmit} saving={saving} />}
      {tab === 'mylist' && <MyRequestList requests={requests} session={session} projects={projects} catalog={catalog} stock={stock} onConfirmReceipt={onConfirmReceipt} onDelete={onDeleteRequest} saving={saving} />}
      {tab === 'return' && <ReturnPanel session={session} projectName={projectName} catalog={catalog} returns={returns} onSubmit={onSubmitReturn} saving={saving} />}
      {tab === 'returnlist' && <ReturnsTable returns={myReturns} projects={projects} catalog={catalog} />}
    </div>
  );
}

// ── 누계요청리스트 (관리자/자재팀 공용) ─────────────────────
function RequestsTable({ requests, projects, catalog = [], onUpdateStatus, onDelete, scope, allowPdf, role }) {
  const [projectFilter, setProjectFilter] = useState('전체');
  const [statusFilter, setStatusFilter] = useState('전체');
  const [requesterFilter, setRequesterFilter] = useState('전체');
  const [dateFrom, setDateFrom] = useState('');
  const [dateTo, setDateTo] = useState('');

  const projectNameById = {};
  projects.forEach(p => { projectNameById[p.id] = p.name; });

  const rows = [];
  requests.forEach(r => {
    if (scope === 'today' && !isToday(r.createdAt)) return;
    r.items.forEach(it => {
      rows.push({
        req: r, reqId: r.id, itemId: it.id, reqNo: r.reqNo, requester: r.requester,
        projectId: r.projectId, projectName: projectNameById[r.projectId] || '(삭제된 프로젝트)',
        name: it.name, spec: it.spec, qty: it.qty, unit: it.unit,
        status: it.status, note: r.note, createdAt: r.createdAt,
      });
    });
  });

  const statuses = ['전체', ...STATUS_FLOW];
  // 요청자(팀장) 목록 — 선택된 프로젝트 범위 내에서 수집
  const requesters = [...new Set(
    rows.filter(r => projectFilter === '전체' || r.projectId === projectFilter).map(r => r.requester).filter(Boolean)
  )].sort((a, b) => a.localeCompare(b));
  const filtered = rows.filter(r =>
    (projectFilter === '전체' || r.projectId === projectFilter) &&
    (statusFilter === '전체' || r.status === statusFilter) &&
    (requesterFilter === '전체' || r.requester === requesterFilter) &&
    (dateFrom === '' || new Date(r.createdAt) >= new Date(dateFrom + 'T00:00:00')) &&
    (dateTo === '' || new Date(r.createdAt) <= new Date(dateTo + 'T23:59:59'))
  ).sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt));

  const counts = STATUS_FLOW.reduce((acc, s) => { acc[s] = rows.filter(r => (projectFilter === '전체' || r.projectId === projectFilter) && r.status === s).length; return acc; }, {});
  const totalCount = rows.filter(r => projectFilter === '전체' || r.projectId === projectFilter).length;

  function exportExcel() {
    const data = filtered.map(r => ({
      '프로젝트': r.projectName, '요청번호': r.reqNo, '요청일시': fmtDate(r.createdAt), '요청자': r.requester,
      '품목명': r.name, '규격': r.spec,
      '수량(대단위)': formatStockByUnit(findCatalogItem(catalog, r.name, r.spec), r.qty),
      '수량(낱개)': r.qty, '단위': r.unit, '상태': r.status, '특이사항': r.note || '',
    }));
    const ws = XLSX.utils.json_to_sheet(data);
    ws['!cols'] = [{wch:16},{wch:18},{wch:16},{wch:12},{wch:16},{wch:14},{wch:8},{wch:14},{wch:10},{wch:8},{wch:8},{wch:30}];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, '자재요청');
    const d = new Date();
    const label = (scope === 'today' ? '금일_' : '누계_') + (projectFilter === '전체' ? '전체프로젝트' : (projectNameById[projectFilter] || '프로젝트'));
    XLSX.writeFile(wb, `${label}_자재요청_${d.getFullYear()}${pad(d.getMonth()+1)}${pad(d.getDate())}.xlsx`);
  }

  function downloadPdf(req) {
    generateDocPdf({
      title: '거래명세표', docNo: req.reqNo, dateStr: fmtDate(req.confirmedAt || req.createdAt),
      projectName: projectNameById[req.projectId], zoneStr: req.zoneName,
      items: req.items, catalog, deliverLabel: '인도자 (자재팀)', deliverName: req.deliverName, deliverSignature: req.deliverSignature,
      receiveLabel: '인수자 (현장팀장)', receiveName: req.receiveName, receiveSignature: req.receiveSignature,
    });
  }

  return (
    <div>
      <div style={{ display: 'flex', gap: 10, marginBottom: 14, flexWrap: 'wrap' }}>
        <select className="mrs-select" style={{ width: 'auto', fontWeight: 600 }} value={projectFilter} onChange={e => setProjectFilter(e.target.value)}>
          <option value="전체">전체 프로젝트</option>
          {projects.map(p => <option key={p.id} value={p.id}>{p.name}</option>)}
        </select>
      </div>

      <div className="mrs-card" style={{ display: 'flex', flexWrap: 'wrap', marginBottom: 16 }}>
        <div className="mrs-stat"><span className="n mrs-mono">{totalCount}</span><span className="l">{scope === 'today' ? '금일 요청' : '전체 요청'}</span></div>
        {STATUS_FLOW.map(s => (
          <div className="mrs-stat" key={s}><span className="n mrs-mono" style={{ color: STATUS_COLOR[s].fg }}>{counts[s]}</span><span className="l">{s}</span></div>
        ))}
      </div>

      <div style={{ display: 'flex', gap: 10, flexWrap: 'wrap', marginBottom: 14, alignItems: 'center' }}>
        {scope === 'all' && (
          <>
            <input className="mrs-input" type="date" style={{ width: 145 }} value={dateFrom} onChange={e => setDateFrom(e.target.value)} />
            <span style={{ fontSize: 12, color: 'var(--ink-soft)' }}>~</span>
            <input className="mrs-input" type="date" style={{ width: 145 }} value={dateTo} onChange={e => setDateTo(e.target.value)} />
          </>
        )}
        <select className="mrs-select" style={{ width: 'auto' }} value={requesterFilter} onChange={e => setRequesterFilter(e.target.value)}>
          <option value="전체">전체 팀장</option>
          {requesters.map(nm => <option key={nm} value={nm}>{nm}</option>)}
        </select>
        <select className="mrs-select" style={{ width: 'auto' }} value={statusFilter} onChange={e => setStatusFilter(e.target.value)}>
          {statuses.map(s => <option key={s} value={s}>{s === '전체' ? '전체 상태' : s}</option>)}
        </select>
        <div style={{ flex: 1 }} />
        <button className="mrs-btn mrs-btn-primary" onClick={exportExcel} disabled={filtered.length === 0}><Download size={15} /> 엑셀로 내보내기</button>
      </div>

      {filtered.length === 0 ? (
        <div className="mrs-card mrs-empty">표시할 요청이 없습니다.</div>
      ) : (
        <div className="mrs-table-wrap">
          <table className="mrs-table">
            <thead><tr><th>프로젝트</th><th>요청번호</th><th>요청일시</th><th>요청자</th><th>품목명</th><th>규격</th><th>수량</th><th>상태</th><th></th><th></th></tr></thead>
            <tbody>
              {filtered.map(r => (
                <tr key={r.itemId}>
                  <td style={{ fontWeight: 600 }}>{r.projectName}</td>
                  <td className="mrs-mono" style={{ fontSize: 12, color: 'var(--ink-soft)' }}>{r.reqNo}</td>
                  <td className="mrs-mono" style={{ fontSize: 12 }}>{fmtDate(r.createdAt)}</td>
                  <td>{r.requester}</td>
                  <td style={{ fontWeight: 600 }}>{r.name}</td><td style={{ color: 'var(--ink-soft)' }}>{r.spec || '-'}</td>
                  <td>
                    {(() => {
                      const q = formatItemQty(catalog, r.name, r.spec, r.qty, r.unit);
                      return <><div style={{ fontWeight: 600 }}>{q.big}</div>{q.conv && <div className="mrs-mono" style={{ fontSize: 11, color: 'var(--ink-soft)' }}>{q.baseStr}</div>}</>;
                    })()}
                  </td>
                  <td>{role === 'material' ? <StatusBadge value={r.status} /> : <StatusSelect value={r.status} options={STATUS_FLOW} onChange={v => onUpdateStatus(r.reqId, r.itemId, v)} />}</td>
                  <td>
                    {allowPdf && r.status === '입고완료' && (
                      <button className="mrs-btn mrs-btn-ghost" style={{ padding: '4px 8px', fontSize: 12 }} onClick={() => downloadPdf(r.req)} title="거래명세표"><Download size={13} /></button>
                    )}
                  </td>
                  <td>
                    {onDelete && (
                      <button style={{ background: 'none', border: 'none', cursor: 'pointer', padding: 4, color: '#B84B10' }} onClick={() => { if (confirm('이 요청 전체를 삭제할까요?')) onDelete(r.reqId); }} title="요청 삭제"><X size={15} /></button>
                    )}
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

// ── 누계반출리스트 (관리자/자재팀 공용) ─────────────────────
function ReturnsTable({ returns, projects, catalog = [], onDelete }) {
  const [dateFrom, setDateFrom] = useState('');
  const [dateTo, setDateTo] = useState('');
  const [statusFilter, setStatusFilter] = useState('전체');
  const projectNameById = {};
  projects.forEach(p => { projectNameById[p.id] = p.name; });

  const rows = [];
  returns.forEach(r => {
    r.items.forEach(it => {
      rows.push({
        ret: r, reqId: r.id, reqNo: r.reqNo, requester: r.requester,
        projectName: projectNameById[r.projectId] || '-',
        zoneName: r.zoneName || '', name: it.name, spec: it.spec, qty: it.qty, unit: it.unit,
        weight: it.weight, storageLocation: it.storageLocation,
        status: r.status, reason: r.reason, createdAt: r.createdAt,
      });
    });
  });

  const filtered = rows.filter(r =>
    (statusFilter === '전체' || r.status === statusFilter) &&
    (dateFrom === '' || new Date(r.createdAt) >= new Date(dateFrom + 'T00:00:00')) &&
    (dateTo === '' || new Date(r.createdAt) <= new Date(dateTo + 'T23:59:59'))
  ).sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt));

  function weightStr(r) {
    const f = formatReturnItem(r);
    if (f.legacy) return f.qtyStr;
    return f.hasW ? `${f.w.toLocaleString()} kg` : '';
  }

  function exportExcel() {
    const data = filtered.map(r => ({
      '프로젝트': r.projectName, '반출번호': r.reqNo, '반출일시': fmtDate(r.createdAt), '요청자': r.requester,
      '품목명': r.name, '무게/수량': weightStr(r), '보관장소': r.storageLocation || '',
      '상태': r.status, '사유': r.reason || '',
    }));
    const ws = XLSX.utils.json_to_sheet(data);
    ws['!cols'] = [{wch:16},{wch:18},{wch:16},{wch:12},{wch:16},{wch:12},{wch:16},{wch:12},{wch:30}];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, '물량반출');
    const d = new Date();
    XLSX.writeFile(wb, `누계반출리스트_${d.getFullYear()}${pad(d.getMonth()+1)}${pad(d.getDate())}.xlsx`);
  }

  function downloadPdf(r) {
    generateDocPdf({
      title: '반출확인서', docNo: r.reqNo, dateStr: fmtDate(r.confirmedAt || r.createdAt),
      projectName: projectNameById[r.projectId], zoneStr: r.zoneName, isReturn: true,
      items: r.items, catalog, deliverLabel: '인도자 (현장팀장)', deliverName: r.deliverName, deliverSignature: r.deliverSignature,
      receiveLabel: '인수자 (품질팀)', receiveName: r.receiveName, receiveSignature: r.receiveSignature,
    });
  }

  return (
    <div>
      <div style={{ display: 'flex', gap: 10, flexWrap: 'wrap', marginBottom: 14, alignItems: 'center' }}>
        <input className="mrs-input" type="date" style={{ width: 145 }} value={dateFrom} onChange={e => setDateFrom(e.target.value)} />
        <span style={{ fontSize: 12, color: 'var(--ink-soft)' }}>~</span>
        <input className="mrs-input" type="date" style={{ width: 145 }} value={dateTo} onChange={e => setDateTo(e.target.value)} />
        <select className="mrs-select" style={{ width: 'auto' }} value={statusFilter} onChange={e => setStatusFilter(e.target.value)}>
          <option value="전체">전체 상태</option>
          {RETURN_STATUS_FLOW.map(s => <option key={s} value={s}>{s}</option>)}
        </select>
        <div style={{ flex: 1 }} />
        <button className="mrs-btn mrs-btn-primary" onClick={exportExcel} disabled={filtered.length === 0}><Download size={15} /> 엑셀로 내보내기</button>
      </div>

      {filtered.length === 0 ? (
        <div className="mrs-card mrs-empty">표시할 반출요청이 없습니다.</div>
      ) : (
        <div className="mrs-table-wrap">
          <table className="mrs-table">
            <thead><tr><th>프로젝트</th><th>반출번호</th><th>반출일시</th><th>요청자</th><th>품목명</th><th>무게/수량</th><th>보관장소</th><th>상태</th><th></th></tr></thead>
            <tbody>
              {filtered.map((r, i) => (
                <tr key={i}>
                  <td style={{ fontWeight: 600 }}>{r.projectName}</td>
                  <td className="mrs-mono" style={{ fontSize: 12, color: 'var(--ink-soft)' }}>{r.reqNo}</td>
                  <td className="mrs-mono" style={{ fontSize: 12 }}>{fmtDate(r.createdAt)}</td>
                  <td>{r.requester}</td>
                  <td style={{ fontWeight: 600 }}>{r.name}</td>
                  <td style={{ fontWeight: 600, color: 'var(--accent)' }}>{weightStr(r) || '-'}</td>
                  <td style={{ color: 'var(--ink-soft)' }}>{r.storageLocation || '-'}</td>
                  <td><StatusBadge value={r.status} /></td>
                  <td>
                    <div style={{ display: 'flex', gap: 4, alignItems: 'center' }}>
                      {r.status === '반출확인완료' && (
                        <button className="mrs-btn mrs-btn-ghost" style={{ padding: '4px 8px', fontSize: 12 }} onClick={() => downloadPdf(r.ret)} title="반출확인서"><Download size={13} /></button>
                      )}
                      {onDelete && (
                        <button style={{ background: 'none', border: 'none', cursor: 'pointer', padding: 4, color: '#B84B10' }} onClick={() => onDelete(r.reqId)} title="반출 삭제"><X size={15} /></button>
                      )}
                    </div>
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

// ── 관리 설정: 프로젝트 ────────────────────────────────
function ProjectManager({ projects, onSave, saving }) {
  const [draft, setDraft] = useState(projects);
  useEffect(() => setDraft(projects), [projects]);
  function addRow() { setDraft([...draft, { id: genId('proj'), name: '' }]); }
  function remove(idx) { setDraft(draft.filter((_, i) => i !== idx)); }
  return (
    <div className="mrs-card" style={{ padding: 18, marginBottom: 20 }}>
      <h3 className="mrs-display" style={{ fontSize: 15, margin: '0 0 12px', fontWeight: 600 }}>프로젝트 관리</h3>
      {draft.map((p, idx) => (
        <div key={p.id} style={{ display: 'flex', gap: 10, marginBottom: 8, alignItems: 'center' }}>
          <input className="mrs-input" value={p.name} onChange={e => { const next = [...draft]; next[idx] = { ...p, name: e.target.value }; setDraft(next); }} />
          <button className="mrs-btn mrs-btn-danger" onClick={() => remove(idx)} style={{ padding: 8 }}><Trash2 size={15} /></button>
        </div>
      ))}
      <div style={{ display: 'flex', gap: 8, marginTop: 10 }}>
        <button className="mrs-btn mrs-btn-ghost" onClick={addRow}><Plus size={15} /> 프로젝트 추가</button>
        <button className="mrs-btn mrs-btn-primary" disabled={saving || draft.some(p => !p.name.trim())} onClick={() => onSave(draft)}><Save size={15} /> 저장</button>
      </div>
    </div>
  );
}

// ── 관리 설정: 구역명 (프로젝트/층/실/구역 + 엑셀 업로드) ──
function ZoneManager({ zones, projects, onSave, saving }) {
  const [draft, setDraft] = useState(zones);
  const fileRef = useRef(null);
  useEffect(() => setDraft(zones), [zones]);

  function addRow() { setDraft([...draft, { id: genId('zone'), projectId: projects[0]?.id || '', floor: '', room: '', zone: '' }]); }
  function remove(idx) { setDraft(draft.filter((_, i) => i !== idx)); }
  function update(idx, field, val) { const next = [...draft]; next[idx] = { ...next[idx], [field]: val }; setDraft(next); }

  function downloadTemplate() {
    const rows = [
      { '프로젝트명': 'P4 Ph4 (삼성물산)', '층': '1F', '실': 'N실', '구역': 'A구역' },
      { '프로젝트명': 'P4 Ph4 (삼성물산)', '층': '1F', '실': 'N실', '구역': 'B구역' },
    ];
    const ws = XLSX.utils.json_to_sheet(rows);
    ws['!cols'] = [{ wch: 24 }, { wch: 10 }, { wch: 12 }, { wch: 14 }];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, '구역');
    XLSX.writeFile(wb, '구역_업로드_양식.xlsx');
  }

  function handleUpload(e) {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = ev => {
      try {
        const wb = XLSX.read(new Uint8Array(ev.target.result), { type: 'array' });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(ws);
        const projectByName = {};
        projects.forEach(p => { projectByName[p.name] = p.id; });
        const parsed = rows.map(row => ({
          id: genId('zone'),
          projectId: projectByName[String(row['프로젝트명'] || row['프로젝트'] || '').trim()] || projects[0]?.id || '',
          floor: String(row['층'] || '').trim(),
          room: String(row['실'] || '').trim(),
          zone: String(row['구역'] || '').trim(),
        })).filter(z => z.floor && z.room && z.zone);
        if (parsed.length === 0) { alert('업로드할 데이터가 없습니다. 양식을 확인해주세요.'); return; }
        if (confirm(`${parsed.length}건의 구역을 추가할까요? (기존 구역은 유지됩니다)`)) {
          setDraft([...draft, ...parsed]);
        }
      } catch (err) { alert('엑셀 읽기 실패: ' + err.message); }
    };
    reader.readAsArrayBuffer(file);
    e.target.value = '';
  }

  const projectName = id => (projects.find(p => p.id === id) || {}).name || '-';

  return (
    <div className="mrs-card" style={{ padding: 18, marginBottom: 20 }}>
      <h3 className="mrs-display" style={{ fontSize: 15, margin: '0 0 12px', fontWeight: 600 }}><MapPin size={15} style={{ verticalAlign: -2 }} /> 구역 관리 (프로젝트/층/실/구역)</h3>
      <div style={{ display: 'flex', gap: 8, marginBottom: 12, flexWrap: 'wrap' }}>
        <button className="mrs-btn mrs-btn-ghost" onClick={addRow}><Plus size={15} /> 구역 추가</button>
        <button className="mrs-btn mrs-btn-primary" onClick={() => fileRef.current?.click()}><Download size={15} style={{ transform: 'rotate(180deg)' }} /> 엑셀 업로드</button>
        <button className="mrs-btn mrs-btn-ghost" onClick={downloadTemplate}><Download size={15} /> 양식 다운로드</button>
        <input ref={fileRef} type="file" accept=".xlsx,.xls" style={{ display: 'none' }} onChange={handleUpload} />
      </div>

      {draft.length === 0 ? (
        <div style={{ fontSize: 13, color: 'var(--ink-soft)', padding: '10px 0' }}>등록된 구역이 없습니다.</div>
      ) : (
        <>
          <div style={{ display: 'grid', gridTemplateColumns: '1.5fr 0.8fr 1fr 1fr auto', gap: 6, marginBottom: 4 }}>
            <span style={{ fontSize: 10, color: 'var(--ink-soft)' }}>프로젝트</span>
            <span style={{ fontSize: 10, color: 'var(--ink-soft)' }}>층</span>
            <span style={{ fontSize: 10, color: 'var(--ink-soft)' }}>실</span>
            <span style={{ fontSize: 10, color: 'var(--ink-soft)' }}>구역</span>
            <span></span>
          </div>
          {draft.map((z, idx) => (
            <div key={z.id} style={{ display: 'grid', gridTemplateColumns: '1.5fr 0.8fr 1fr 1fr auto', gap: 6, marginBottom: 6, alignItems: 'center' }}>
              <select className="mrs-select" value={z.projectId} onChange={e => update(idx, 'projectId', e.target.value)}>
                {projects.map(p => <option key={p.id} value={p.id}>{p.name}</option>)}
              </select>
              <input className="mrs-input" value={z.floor} onChange={e => update(idx, 'floor', e.target.value)} placeholder="1F" />
              <input className="mrs-input" value={z.room} onChange={e => update(idx, 'room', e.target.value)} placeholder="N실" />
              <input className="mrs-input" value={z.zone} onChange={e => update(idx, 'zone', e.target.value)} placeholder="A구역" />
              <button className="mrs-btn mrs-btn-danger" onClick={() => remove(idx)} style={{ padding: 8 }}><Trash2 size={15} /></button>
            </div>
          ))}
        </>
      )}
      <button className="mrs-btn mrs-btn-primary" style={{ marginTop: 10 }} disabled={saving || draft.some(z => !z.floor.trim() || !z.room.trim() || !z.zone.trim() || !z.projectId)} onClick={() => onSave(draft)}><Save size={15} /> 전체 저장</button>
    </div>
  );
}

// ── 관리 설정: 품목/규격/색상/단위 (+ 엑셀 업로드) ──────────
function CatalogManager({ catalog, onSave, saving }) {
  const [draft, setDraft] = useState(catalog);
  const fileRef = useRef(null);
  useEffect(() => setDraft(catalog), [catalog]);

  function addRow() { setDraft([...draft, { id: genId('cat'), name: '', spec: '', unit: 'EA', bigUnit: '', midUnit: '', factor1: 0, factor2: 0, surchargeRate: 0, unitWeight: 0 }]); }
  function remove(idx) { setDraft(draft.filter((_, i) => i !== idx)); }
  function update(idx, field, val) { const next = [...draft]; next[idx] = { ...next[idx], [field]: val }; setDraft(next); }

  function downloadTemplate() {
    const rows = [
      { '품목명': '무나사전선관', '규격': 'E19', '낱개단위': 'M', '대단위': '타', '중단위': '본', '1대=중': 127, '1중=낱개': 3.6 },
      { '품목명': '커플링', '규격': 'E19', '낱개단위': 'EA', '대단위': 'BOX', '중단위': '', '1대=중': 120, '1중=낱개': '' },
      { '품목명': '통신케이블', '규격': '14AWGx1P,TP(적)', '낱개단위': 'M', '대단위': '롤', '중단위': '', '1대=중': 300, '1중=낱개': '' },
      { '품목명': '내화케이블', '규격': '0.6/1kV,TFR-8,4mm2,03C', '낱개단위': 'M', '대단위': '', '중단위': '', '1대=중': '', '1중=낱개': '' },
    ];
    const ws = XLSX.utils.json_to_sheet(rows);
    ws['!cols'] = [{ wch: 16 }, { wch: 24 }, { wch: 10 }, { wch: 8 }, { wch: 8 }, { wch: 10 }, { wch: 10 }];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, '품목');
    XLSX.writeFile(wb, '품목_업로드_양식.xlsx');
  }

  function handleUpload(e) {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = ev => {
      try {
        const wb = XLSX.read(new Uint8Array(ev.target.result), { type: 'array' });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(ws);
        const parsed = rows.map(row => ({
          id: genId('cat'),
          name: String(row['품목명'] || row['품목'] || '').trim(),
          spec: String(row['규격'] || '').trim(),
          unit: String(row['낱개단위'] || row['단위'] || 'EA').trim() || 'EA',
          bigUnit: String(row['대단위'] || '').trim(),
          midUnit: String(row['중단위'] || '').trim(),
          factor1: Number(row['1대=중'] || 0) || 0,
          factor2: Number(row['1중=낱개'] || 0) || 0,
          surchargeRate: Number(row['할증률'] || row['할증률%'] || 0) || 0,
          unitWeight: Number(row['단위중량'] || row['단위중량kg'] || 0) || 0,
        })).filter(it => it.name && it.spec);
        if (parsed.length === 0) { alert('업로드할 데이터가 없습니다.'); return; }
        if (confirm(`${parsed.length}건의 품목을 추가할까요? (기존 품목은 유지됩니다)`)) {
          setDraft([...draft, ...parsed]);
        }
      } catch (err) { alert('엑셀 읽기 실패: ' + err.message); }
    };
    reader.readAsArrayBuffer(file);
    e.target.value = '';
  }

  const GRID = '1.3fr 1.1fr 0.6fr 0.55fr 0.55fr 0.6fr 0.6fr 0.7fr 0.75fr auto';

  return (
    <div className="mrs-card" style={{ padding: 18, marginBottom: 20 }}>
      <h3 className="mrs-display" style={{ fontSize: 15, margin: '0 0 12px', fontWeight: 600 }}><Package size={15} style={{ verticalAlign: -2 }} /> 품목 관리</h3>
      <div style={{ fontSize: 12, color: 'var(--ink-soft)', marginBottom: 6 }}>단위 환산: 낱개단위(M/EA)가 기준, 대단위(타/BOX/롤)·중단위(본)와 계수 입력.</div>
      <div style={{ fontSize: 11, color: 'var(--ink-soft)', marginBottom: 10, lineHeight: 1.5 }}>
        · 무나사전선관: 대=타, 중=본, 1대=중 127, 1중=낱개 3.6<br />
        · 커플링/박스커넥터: 대=BOX, 1대=중(=낱개) 120 등, 중단위 비움<br />
        · 통신케이블: 대=롤, 1대=중 300 · 내화케이블: 대/중 비움 (M 단독)<br />
        · <b style={{ color: '#B84B10' }}>할증률(%)·단위중량(kg)</b>: 고철 환수 계산용 (환수의무 = 발주×할증률×단위중량)
      </div>
      <div style={{ display: 'flex', gap: 8, marginBottom: 12, flexWrap: 'wrap' }}>
        <button className="mrs-btn mrs-btn-ghost" onClick={addRow}><Plus size={15} /> 품목 추가</button>
        <button className="mrs-btn mrs-btn-primary" onClick={() => fileRef.current?.click()}><Download size={15} style={{ transform: 'rotate(180deg)' }} /> 엑셀 업로드</button>
        <button className="mrs-btn mrs-btn-ghost" onClick={downloadTemplate}><Download size={15} /> 양식 다운로드</button>
        <input ref={fileRef} type="file" accept=".xlsx,.xls" style={{ display: 'none' }} onChange={handleUpload} />
      </div>

      {draft.length === 0 ? (
        <div style={{ fontSize: 13, color: 'var(--ink-soft)', padding: '10px 0' }}>등록된 품목이 없습니다.</div>
      ) : (
        <div style={{ overflowX: 'auto' }}>
          <div style={{ minWidth: 880 }}>
            <div style={{ display: 'grid', gridTemplateColumns: GRID, gap: 5, marginBottom: 4 }}>
              <span style={{ fontSize: 10, color: 'var(--ink-soft)' }}>품목명</span>
              <span style={{ fontSize: 10, color: 'var(--ink-soft)' }}>규격</span>
              <span style={{ fontSize: 10, color: 'var(--ink-soft)' }}>낱개</span>
              <span style={{ fontSize: 10, color: 'var(--ink-soft)' }}>대단위</span>
              <span style={{ fontSize: 10, color: 'var(--ink-soft)' }}>중단위</span>
              <span style={{ fontSize: 10, color: 'var(--ink-soft)' }}>1대=중</span>
              <span style={{ fontSize: 10, color: 'var(--ink-soft)' }}>1중=낱개</span>
              <span style={{ fontSize: 10, color: '#B84B10' }}>할증률%</span>
              <span style={{ fontSize: 10, color: '#B84B10' }}>단위중량kg</span>
              <span></span>
            </div>
            {draft.map((it, idx) => (
              <div key={it.id} style={{ display: 'grid', gridTemplateColumns: GRID, gap: 5, marginBottom: 6, alignItems: 'center' }}>
                <input className="mrs-input" value={it.name} onChange={e => update(idx, 'name', e.target.value)} placeholder="무나사전선관" />
                <input className="mrs-input" value={it.spec} onChange={e => update(idx, 'spec', e.target.value)} placeholder="E19" />
                <select className="mrs-select" value={it.unit} onChange={e => update(idx, 'unit', e.target.value)}>
                  {UNITS.map(u => <option key={u} value={u}>{u}</option>)}
                </select>
                <input className="mrs-input" value={it.bigUnit || ''} onChange={e => update(idx, 'bigUnit', e.target.value)} placeholder="타" />
                <input className="mrs-input" value={it.midUnit || ''} onChange={e => update(idx, 'midUnit', e.target.value)} placeholder="본" />
                <input className="mrs-input" type="number" min="0" value={it.factor1 || ''} onChange={e => update(idx, 'factor1', e.target.value)} placeholder="127" />
                <input className="mrs-input" type="number" min="0" step="0.1" value={it.factor2 || ''} onChange={e => update(idx, 'factor2', e.target.value)} placeholder="3.6" />
                <input className="mrs-input" type="number" min="0" step="0.1" value={it.surchargeRate || ''} onChange={e => update(idx, 'surchargeRate', e.target.value)} placeholder="3" style={{ borderColor: '#F0A97A' }} />
                <input className="mrs-input" type="number" min="0" step="0.001" value={it.unitWeight || ''} onChange={e => update(idx, 'unitWeight', e.target.value)} placeholder="0.530" style={{ borderColor: '#F0A97A' }} />
                <button className="mrs-btn mrs-btn-danger" onClick={() => remove(idx)} style={{ padding: 8 }}><Trash2 size={15} /></button>
              </div>
            ))}
          </div>
        </div>
      )}
      <button className="mrs-btn mrs-btn-primary" style={{ marginTop: 10 }} disabled={saving || draft.some(it => !it.name.trim() || !it.spec.trim())} onClick={() => onSave(draft)}><Save size={15} /> 전체 저장</button>
    </div>
  );
}

// ── 관리 설정: 보유물량 (프로젝트+품목+규격+색상 + 엑셀 업로드) ──
// 낱개 총량을 대/중/낱개로 분해 (보유물량 편집 시드용)
function decomposeToUnits(cat, baseQty) {
  const q = Number(baseQty) || 0;
  if (!cat) return { big: '', mid: '', small: q ? String(q) : '' };
  const f1 = Number(cat.factor1) || 0, f2 = Number(cat.factor2) || 0;
  const hasMid = cat.midUnit && f2 > 0;
  const hasBig = cat.bigUnit && f1 > 0;
  if (hasMid) {
    const perBig = f1 * f2;
    const big = Math.floor(q / perBig);
    const rest = q - big * perBig;
    const mid = Math.floor(rest / f2);
    const small = +(rest - mid * f2).toFixed(2);
    return { big: big ? String(big) : '', mid: mid ? String(mid) : '', small: small ? String(small) : '' };
  }
  if (hasBig) {
    const big = Math.floor(q / f1);
    const small = +(q - big * f1).toFixed(2);
    return { big: big ? String(big) : '', mid: '', small: small ? String(small) : '' };
  }
  return { big: '', mid: '', small: q ? String(q) : '' };
}

function StockManager({ stock, catalog, projects, onSave, saving }) {
  // 기존 stock(낱개 qty)을 big/mid/small로 분해해서 편집 상태 구성
  function seed(list) {
    return list.map(s => {
      const cat = findCatalogItem(catalog, s.itemName, s.itemSpec);
      const d = decomposeToUnits(cat, s.qty);
      return { ...s, big: d.big, mid: d.mid, small: d.small };
    });
  }
  const [draft, setDraft] = useState(() => seed(stock));
  const fileRef = useRef(null);
  useEffect(() => setDraft(seed(stock)), [stock, catalog]);

  const names = catalogNames(catalog);

  function addRow() {
    const name = names[0] || '';
    const spec = catalogSpecs(catalog, name)[0] || '';
    const cat = findCatalogItem(catalog, name, spec);
    setDraft([...draft, { id: genId('stock'), projectId: projects[0]?.id || '', itemName: name, itemSpec: spec, unit: cat ? cat.unit : 'EA', big: '', mid: '', small: '', qty: 0 }]);
  }
  function remove(idx) { setDraft(draft.filter((_, i) => i !== idx)); }

  function recalc(idx, patch) {
    const next = [...draft];
    const row = { ...next[idx], ...patch };
    const cat = findCatalogItem(catalog, row.itemName, row.itemSpec);
    row.qty = convertToBase(cat, row.big, row.mid, row.small);
    row.unit = cat ? cat.unit : (row.unit || 'EA');
    next[idx] = row;
    setDraft(next);
  }
  function changeName(idx, name) {
    const spec = catalogSpecs(catalog, name)[0] || '';
    recalc(idx, { itemName: name, itemSpec: spec, big: '', mid: '', small: '' });
  }
  function changeSpec(idx, spec) {
    recalc(idx, { itemSpec: spec, big: '', mid: '', small: '' });
  }

  function downloadTemplate() {
    const rows = [
      { '프로젝트명': projects[0]?.name || 'P5 Ph1 (삼성물산)', '품목명': '무나사전선관', '규격': 'E19', '대단위수량': 10, '중단위수량': 35, '낱개수량': 0 },
      { '프로젝트명': projects[0]?.name || 'P5 Ph1 (삼성물산)', '품목명': '커플링', '규격': 'E19', '대단위수량': 10, '중단위수량': 0, '낱개수량': 2 },
      { '프로젝트명': projects[0]?.name || 'P5 Ph1 (삼성물산)', '품목명': '내화케이블', '규격': '0.6/1kV,TFR-8,4mm2,03C', '대단위수량': 0, '중단위수량': 0, '낱개수량': 141 },
    ];
    const ws = XLSX.utils.json_to_sheet(rows);
    ws['!cols'] = [{ wch: 24 }, { wch: 16 }, { wch: 24 }, { wch: 12 }, { wch: 12 }, { wch: 10 }];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, '보유물량');
    XLSX.writeFile(wb, '보유물량_업로드_양식.xlsx');
  }

  function handleUpload(e) {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = ev => {
      try {
        const wb = XLSX.read(new Uint8Array(ev.target.result), { type: 'array' });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(ws);
        const projectByName = {};
        projects.forEach(p => { projectByName[p.name] = p.id; });
        const parsed = rows.map(row => {
          const itemName = String(row['품목명'] || row['품목'] || '').trim();
          const itemSpec = String(row['규격'] || '').trim();
          const cat = findCatalogItem(catalog, itemName, itemSpec);
          let qty, big = '', mid = '', small = '';
          if (row['대단위수량'] !== undefined || row['중단위수량'] !== undefined || row['낱개수량'] !== undefined) {
            big = row['대단위수량'] != null ? String(row['대단위수량']) : '';
            mid = row['중단위수량'] != null ? String(row['중단위수량']) : '';
            small = row['낱개수량'] != null ? String(row['낱개수량']) : '';
            qty = convertToBase(cat, big, mid, small);
          } else {
            qty = Number(row['수량'] || row['보유물량'] || 0) || 0;
            const d = decomposeToUnits(cat, qty); big = d.big; mid = d.mid; small = d.small;
          }
          return {
            id: genId('stock'),
            projectId: projectByName[String(row['프로젝트명'] || row['프로젝트'] || '').trim()] || projects[0]?.id || '',
            itemName, itemSpec, unit: cat ? cat.unit : 'EA', big, mid, small, qty,
          };
        }).filter(it => it.itemName && it.itemSpec);
        if (parsed.length === 0) { alert('업로드할 데이터가 없습니다.'); return; }
        if (confirm(`${parsed.length}건의 보유물량을 추가할까요? (기존 항목은 유지됩니다)`)) {
          setDraft([...draft, ...parsed]);
        }
      } catch (err) { alert('엑셀 읽기 실패: ' + err.message); }
    };
    reader.readAsArrayBuffer(file);
    e.target.value = '';
  }

  function handleSave() {
    // 저장 시 big/mid/small은 빼고 낱개 qty만 저장
    const clean = draft.map(({ big, mid, small, ...rest }) => rest);
    onSave(clean);
  }

  const GRID = '1.3fr 1.1fr 0.9fr 58px 58px 58px 1fr auto';

  return (
    <div className="mrs-card" style={{ padding: 18, marginBottom: 20 }}>
      <h3 className="mrs-display" style={{ fontSize: 15, margin: '0 0 12px', fontWeight: 600 }}><Package size={15} style={{ verticalAlign: -2 }} /> 보유물량 관리</h3>
      <div style={{ fontSize: 12, color: 'var(--ink-soft)', marginBottom: 4 }}>재고 = 보유물량 − 팀장 입고확인 수량. 품목에 맞는 단위 칸만 입력하면 낱개로 자동 환산되어 저장됩니다.</div>
      <div style={{ fontSize: 11, color: 'var(--ink-soft)', marginBottom: 10 }}>예: 커플링 E19 → BOX 10, EA 2 = 1,202 EA / 무나사전선관 → 타·본·M</div>
      <div style={{ display: 'flex', gap: 8, marginBottom: 12, flexWrap: 'wrap' }}>
        <button className="mrs-btn mrs-btn-ghost" onClick={addRow} disabled={names.length === 0}><Plus size={15} /> 항목 추가</button>
        <button className="mrs-btn mrs-btn-primary" onClick={() => fileRef.current?.click()}><Download size={15} style={{ transform: 'rotate(180deg)' }} /> 엑셀 업로드</button>
        <button className="mrs-btn mrs-btn-ghost" onClick={downloadTemplate}><Download size={15} /> 양식 다운로드</button>
        <input ref={fileRef} type="file" accept=".xlsx,.xls" style={{ display: 'none' }} onChange={handleUpload} />
      </div>

      {names.length === 0 ? (
        <div style={{ padding: 10, background: '#FBE7DA', color: '#B84B10', fontSize: 13, borderRadius: 3 }}>먼저 품목 관리에서 품목을 등록하세요.</div>
      ) : draft.length === 0 ? (
        <div style={{ fontSize: 13, color: 'var(--ink-soft)', padding: '10px 0' }}>등록된 보유물량이 없습니다.</div>
      ) : (
        <div style={{ overflowX: 'auto' }}>
          <div style={{ minWidth: 760 }}>
            <div style={{ display: 'grid', gridTemplateColumns: GRID, gap: 6, marginBottom: 4 }}>
              <span style={{ fontSize: 10, color: 'var(--ink-soft)' }}>프로젝트</span>
              <span style={{ fontSize: 10, color: 'var(--ink-soft)' }}>품목명</span>
              <span style={{ fontSize: 10, color: 'var(--ink-soft)' }}>규격</span>
              <span style={{ fontSize: 10, color: 'var(--ink-soft)' }}>대</span>
              <span style={{ fontSize: 10, color: 'var(--ink-soft)' }}>중</span>
              <span style={{ fontSize: 10, color: 'var(--ink-soft)' }}>낱개</span>
              <span style={{ fontSize: 10, color: 'var(--ink-soft)' }}>= 총(낱개)</span>
              <span></span>
            </div>
            {draft.map((it, idx) => {
              const cat = findCatalogItem(catalog, it.itemName, it.itemSpec);
              const hasMid = cat && cat.midUnit && Number(cat.factor2) > 0;
              const hasBig = cat && cat.bigUnit && Number(cat.factor1) > 0;
              const baseUnit = cat ? cat.unit : (it.unit || 'EA');
              const specs = catalogSpecs(catalog, it.itemName);
              return (
              <div key={it.id} style={{ display: 'grid', gridTemplateColumns: GRID, gap: 6, marginBottom: 6, alignItems: 'center' }}>
                <select className="mrs-select" value={it.projectId} onChange={e => recalc(idx, { projectId: e.target.value })}>
                  {projects.map(p => <option key={p.id} value={p.id}>{p.name}</option>)}
                </select>
                <select className="mrs-select" value={it.itemName} onChange={e => changeName(idx, e.target.value)}>
                  {names.map(n => <option key={n} value={n}>{n}</option>)}
                </select>
                <select className="mrs-select" value={it.itemSpec} onChange={e => changeSpec(idx, e.target.value)}>
                  {specs.map(s => <option key={s} value={s}>{s}</option>)}
                </select>
                {hasBig ? (
                  <div><div style={{ fontSize: 9, color: 'var(--ink-soft)' }}>{cat.bigUnit}</div><input className="mrs-input" type="number" min="0" value={it.big} onChange={e => recalc(idx, { big: e.target.value })} /></div>
                ) : <div><div style={{ fontSize: 9, color: 'var(--ink-soft)', opacity: 0.3 }}>—</div><input className="mrs-input" disabled style={{ background: '#EDEAE2' }} /></div>}
                {hasMid ? (
                  <div><div style={{ fontSize: 9, color: 'var(--ink-soft)' }}>{cat.midUnit}</div><input className="mrs-input" type="number" min="0" value={it.mid} onChange={e => recalc(idx, { mid: e.target.value })} /></div>
                ) : <div><div style={{ fontSize: 9, color: 'var(--ink-soft)', opacity: 0.3 }}>—</div><input className="mrs-input" disabled style={{ background: '#EDEAE2' }} /></div>}
                <div><div style={{ fontSize: 9, color: 'var(--ink-soft)' }}>{baseUnit}</div><input className="mrs-input" type="number" min="0" value={it.small} onChange={e => recalc(idx, { small: e.target.value })} /></div>
                <span style={{ fontSize: 13, fontWeight: 700, color: 'var(--accent)' }}>{(Number(it.qty) || 0).toLocaleString()} {baseUnit}</span>
                <button className="mrs-btn mrs-btn-danger" onClick={() => remove(idx)} style={{ padding: 8 }}><Trash2 size={15} /></button>
              </div>
              );
            })}
          </div>
        </div>
      )}
      <button className="mrs-btn mrs-btn-primary" style={{ marginTop: 10 }} disabled={saving || draft.some(it => !it.itemName || !it.itemSpec || !it.projectId)} onClick={handleSave}><Save size={15} /> 전체 저장</button>
    </div>
  );
}

// ── 재고 현황 뷰 (자재팀/관리자) ────────────────────────
function StockView({ stock, requests, projects, catalog = [] }) {
  const [projectFilter, setProjectFilter] = useState('전체');
  const projectNameById = {};
  projects.forEach(p => { projectNameById[p.id] = p.name; });

  // 입고완료(실재고 차감) + 진행중(가용재고 추가 차감) 집계
  const deliveredMap = {};
  const inProgressMap = {};
  requests.forEach(r => {
    r.items.forEach(it => {
      const key = `${r.projectId}|${it.name}|${it.spec}`;
      const q = Number(it.qty) || 0;
      if (it.status === '입고완료') { if (r.confirmedAt) deliveredMap[key] = (deliveredMap[key] || 0) + q; }
      else if (it.status === '요청됨' || it.status === '확인됨') { inProgressMap[key] = (inProgressMap[key] || 0) + q; }
    });
  });

  const rows = stock.map(s => {
    const key = `${s.projectId}|${s.itemName}|${s.itemSpec}`;
    const delivered = deliveredMap[key] || 0;
    const inProgress = inProgressMap[key] || 0;
    const base = Number(s.qty) || 0;
    const real = base - delivered;
    const available = base - delivered - inProgress;
    const cat = findCatalogItem(catalog, s.itemName, s.itemSpec);
    return {
      id: s.id, projectId: s.projectId, projectName: projectNameById[s.projectId] || '-',
      itemName: s.itemName, itemSpec: s.itemSpec, unit: s.unit,
      stockQty: base, deliveredQty: delivered, inProgressQty: inProgress, real, available, cat,
    };
  });

  const filtered = rows.filter(r => projectFilter === '전체' || r.projectId === projectFilter)
    .sort((a, b) => a.projectName.localeCompare(b.projectName) || a.itemName.localeCompare(b.itemName));

  function exportExcel() {
    const data = filtered.map(r => ({
      '프로젝트': r.projectName, '품목명': r.itemName, '규격': r.itemSpec,
      '보유물량': formatStockByUnit(r.cat, r.stockQty),
      '진행중': formatStockByUnit(r.cat, r.inProgressQty),
      '입고완료': formatStockByUnit(r.cat, r.deliveredQty),
      '가용재고': formatStockByUnit(r.cat, r.available),
      '실재고': formatStockByUnit(r.cat, r.real),
      '보유(낱개)': r.stockQty, '진행중(낱개)': r.inProgressQty, '입고(낱개)': r.deliveredQty,
      '가용(낱개)': r.available, '실재고(낱개)': r.real, '단위': r.unit,
    }));
    const ws = XLSX.utils.json_to_sheet(data);
    ws['!cols'] = [{wch:20},{wch:16},{wch:22},{wch:14},{wch:12},{wch:14},{wch:14},{wch:14},{wch:10},{wch:10},{wch:10},{wch:10},{wch:10},{wch:8}];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, '재고현황');
    const d = new Date();
    XLSX.writeFile(wb, `재고현황_${d.getFullYear()}${pad(d.getMonth()+1)}${pad(d.getDate())}.xlsx`);
  }

  return (
    <div>
      <div style={{ display: 'flex', gap: 10, marginBottom: 14, flexWrap: 'wrap' }}>
        <select className="mrs-select" style={{ width: 'auto', fontWeight: 600 }} value={projectFilter} onChange={e => setProjectFilter(e.target.value)}>
          <option value="전체">전체 프로젝트</option>
          {projects.map(p => <option key={p.id} value={p.id}>{p.name}</option>)}
        </select>
        <div style={{ flex: 1 }} />
        <button className="mrs-btn mrs-btn-primary" onClick={exportExcel} disabled={filtered.length === 0}><Download size={15} /> 엑셀로 내보내기</button>
      </div>

      <div style={{ fontSize: 11, color: 'var(--ink-soft)', marginBottom: 10, lineHeight: 1.5 }}>
        · <b style={{ color: '#B84B10' }}>가용재고</b> = 보유 − 진행중 − 입고완료 (발주 판단용) &nbsp;·&nbsp;
        <b style={{ color: '#2E6B47' }}>실재고</b> = 보유 − 입고완료 (창고 실물) &nbsp;·&nbsp;
        <b style={{ color: '#B8791F' }}>진행중</b> = 요청·확인됐으나 입고 전
      </div>

      {filtered.length === 0 ? (
        <div className="mrs-card mrs-empty">등록된 보유물량이 없습니다. 관리자 → 관리 설정에서 등록하세요.</div>
      ) : (
        <div className="mrs-table-wrap">
          <table className="mrs-table">
            <thead><tr><th>프로젝트</th><th>품목</th><th>규격</th><th>보유물량</th><th>진행중</th><th>입고완료</th><th>가용재고</th><th>실재고</th></tr></thead>
            <tbody>
              {filtered.map(r => {
                const conv = r.cat && ((r.cat.bigUnit && Number(r.cat.factor1) > 0) || (r.cat.midUnit && Number(r.cat.factor2) > 0));
                return (
                <tr key={r.id}>
                  <td style={{ fontWeight: 600 }}>{r.projectName}</td>
                  <td style={{ fontWeight: 600 }}>{r.itemName}</td>
                  <td style={{ color: 'var(--ink-soft)' }}>{r.itemSpec}</td>
                  <td>
                    <div style={{ fontWeight: 600 }}>{formatStockByUnit(r.cat, r.stockQty)}</div>
                    {conv && <div className="mrs-mono" style={{ fontSize: 11, color: 'var(--ink-soft)' }}>{r.stockQty.toLocaleString()} {r.unit}</div>}
                  </td>
                  <td>
                    <div style={{ color: '#B8791F', fontWeight: 600 }}>{r.inProgressQty > 0 ? formatStockByUnit(r.cat, r.inProgressQty) : '-'}</div>
                    {conv && r.inProgressQty > 0 && <div className="mrs-mono" style={{ fontSize: 11, color: 'var(--ink-soft)' }}>{r.inProgressQty.toLocaleString()} {r.unit}</div>}
                  </td>
                  <td>
                    <div style={{ color: '#2B5A8C', fontWeight: 600 }}>{r.deliveredQty > 0 ? formatStockByUnit(r.cat, r.deliveredQty) : '-'}</div>
                    {conv && r.deliveredQty > 0 && <div className="mrs-mono" style={{ fontSize: 11, color: 'var(--ink-soft)' }}>{r.deliveredQty.toLocaleString()} {r.unit}</div>}
                  </td>
                  <td>
                    <div style={{ color: r.available < 0 ? '#B84B10' : '#B84B10', fontWeight: 700 }}>{formatStockByUnit(r.cat, r.available)}</div>
                    {conv && <div className="mrs-mono" style={{ fontSize: 11, color: 'var(--ink-soft)' }}>{r.available.toLocaleString()} {r.unit}</div>}
                  </td>
                  <td>
                    <div style={{ color: '#2E6B47', fontWeight: 700 }}>{formatStockByUnit(r.cat, r.real)}</div>
                    {conv && <div className="mrs-mono" style={{ fontSize: 11, color: 'var(--ink-soft)' }}>{r.real.toLocaleString()} {r.unit}</div>}
                  </td>
                </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
}

// ── 관리 설정: 팀장/자재팀 계정 ─────────────────────────
function StaffManager({ users, projects, onAdd, onUpdate, onDelete, saving }) {
  const staff = users.filter(u => u.role === 'leader' || u.role === 'material' || u.role === 'quality');
  const [editingId, setEditingId] = useState(null);
  const [editDraft, setEditDraft] = useState({});
  const [newStaff, setNewStaff] = useState({ name: '', username: '', password: '', role: 'leader', projectId: projects[0]?.id || '' });

  useEffect(() => {
    if (!newStaff.projectId && projects.length) setNewStaff(n => ({ ...n, projectId: projects[0].id }));
  }, [projects]);

  function startEdit(u) { setEditingId(u.id); setEditDraft({ name: u.name, username: u.username, password: '', role: u.role, projectId: u.projectId }); }
  function saveEdit(id) { onUpdate({ id, ...editDraft, projectId: editDraft.role === 'leader' ? editDraft.projectId : '' }); setEditingId(null); }
  function submitNew() {
    if (!newStaff.name.trim() || !newStaff.username.trim() || !newStaff.password) { alert('이름, 아이디, 비밀번호를 모두 입력해주세요.'); return; }
    onAdd({ ...newStaff, projectId: newStaff.role === 'leader' ? newStaff.projectId : '' });
    setNewStaff({ name: '', username: '', password: '', role: 'leader', projectId: projects[0]?.id || '' });
  }

  const projectName = id => (projects.find(p => p.id === id) || {}).name || '-';
  const roleLabel = r => r === 'material' ? '자재팀' : r === 'quality' ? '품질팀' : '팀장';
  const roleChip = r => r === 'material' ? { background: '#FBE7DA', color: '#B84B10', borderColor: '#F0A97A' }
    : r === 'quality' ? { background: '#EDE4F3', color: '#6A3D8F', borderColor: '#C9B2DD' }
    : { background: '#E3ECF5', color: '#2B5A8C', borderColor: '#9FBEDC' };

  return (
    <div className="mrs-card" style={{ padding: 18, marginBottom: 20 }}>
      <h3 className="mrs-display" style={{ fontSize: 15, margin: '0 0 12px', fontWeight: 600 }}>팀장 · 자재팀 · 품질팀 계정 관리</h3>

      {staff.length === 0 ? (
        <p style={{ fontSize: 13, color: 'var(--ink-soft)', marginBottom: 16 }}>등록된 계정이 없습니다.</p>
      ) : (
        <div style={{ marginBottom: 18 }}>
          {staff.map(u => (
            <div key={u.id} style={{ borderBottom: '1px solid var(--paper-line)', padding: '10px 0' }}>
              {editingId === u.id ? (
                <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1fr 1fr 1fr auto auto', gap: 8, alignItems: 'center' }}>
                  <input className="mrs-input" value={editDraft.name} onChange={e => setEditDraft({ ...editDraft, name: e.target.value })} placeholder="이름" />
                  <input className="mrs-input" value={editDraft.username} onChange={e => setEditDraft({ ...editDraft, username: e.target.value })} placeholder="아이디" />
                  <input className="mrs-input" type="password" value={editDraft.password} onChange={e => setEditDraft({ ...editDraft, password: e.target.value })} placeholder="새 비밀번호(변경시)" />
                  <select className="mrs-select" value={editDraft.role} onChange={e => setEditDraft({ ...editDraft, role: e.target.value })}>
                    <option value="leader">팀장</option><option value="material">자재팀</option><option value="quality">품질팀</option>
                  </select>
                  {editDraft.role === 'leader' ? (
                    <select className="mrs-select" value={editDraft.projectId} onChange={e => setEditDraft({ ...editDraft, projectId: e.target.value })}>
                      {projects.map(p => <option key={p.id} value={p.id}>{p.name}</option>)}
                    </select>
                  ) : <span style={{ fontSize: 12, color: 'var(--ink-soft)' }}>전체 프로젝트</span>}
                  <button className="mrs-btn mrs-btn-primary" onClick={() => saveEdit(u.id)} disabled={saving}>저장</button>
                  <button className="mrs-btn mrs-btn-ghost" onClick={() => setEditingId(null)}>취소</button>
                </div>
              ) : (
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 8 }}>
                  <div style={{ fontSize: 14 }}>
                    <span className="mrs-chip" style={{ marginRight: 8, ...roleChip(u.role) }}>{roleLabel(u.role)}</span>
                    <b>{u.name}</b>
                    <span style={{ color: 'var(--ink-soft)', marginLeft: 8 }}>@{u.username}</span>
                    {u.role === 'leader' && <span className="mrs-chip" style={{ marginLeft: 10, background: '#EEF0EC', color: '#5C6B73', borderColor: '#C9CFC6' }}>{projectName(u.projectId)}</span>}
                  </div>
                  <div style={{ display: 'flex', gap: 8 }}>
                    <button className="mrs-btn mrs-btn-ghost" onClick={() => startEdit(u)}>수정</button>
                    <button className="mrs-btn mrs-btn-danger" onClick={() => { if (confirm(`${u.name} 계정을 삭제할까요?`)) onDelete(u.id); }}>삭제</button>
                  </div>
                </div>
              )}
            </div>
          ))}
        </div>
      )}

      <div style={{ borderTop: '1px solid var(--line)', paddingTop: 14 }}>
        <label className="mrs-field-label">새 계정 추가</label>
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1fr 1fr 1fr auto', gap: 8 }}>
          <input className="mrs-input" value={newStaff.name} onChange={e => setNewStaff({ ...newStaff, name: e.target.value })} placeholder="이름" />
          <input className="mrs-input" value={newStaff.username} onChange={e => setNewStaff({ ...newStaff, username: e.target.value })} placeholder="아이디" />
          <input className="mrs-input" type="password" value={newStaff.password} onChange={e => setNewStaff({ ...newStaff, password: e.target.value })} placeholder="비밀번호" />
          <select className="mrs-select" value={newStaff.role} onChange={e => setNewStaff({ ...newStaff, role: e.target.value })}>
            <option value="leader">팀장</option><option value="material">자재팀</option><option value="quality">품질팀</option>
          </select>
          {newStaff.role === 'leader' ? (
            <select className="mrs-select" value={newStaff.projectId} onChange={e => setNewStaff({ ...newStaff, projectId: e.target.value })}>
              {projects.map(p => <option key={p.id} value={p.id}>{p.name}</option>)}
            </select>
          ) : <span style={{ fontSize: 12, color: 'var(--ink-soft)', alignSelf: 'center' }}>전체 프로젝트</span>}
          <button className="mrs-btn mrs-btn-primary" onClick={submitNew} disabled={saving}><Plus size={15} /> 추가</button>
        </div>
      </div>
    </div>
  );
}

function AdminAccountManager({ session, onUpdate, saving }) {
  const [username, setUsername] = useState(session.username);
  const [password, setPassword] = useState('');
  return (
    <div className="mrs-card" style={{ padding: 18 }}>
      <h3 className="mrs-display" style={{ fontSize: 15, margin: '0 0 12px', fontWeight: 600 }}>관리자 계정</h3>
      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr auto', gap: 8, alignItems: 'end' }}>
        <div><label className="mrs-field-label">아이디</label><input className="mrs-input" value={username} onChange={e => setUsername(e.target.value)} /></div>
        <div><label className="mrs-field-label">새 비밀번호 (변경시에만 입력)</label><input className="mrs-input" type="password" value={password} onChange={e => setPassword(e.target.value)} placeholder="변경하지 않으면 비워두세요" /></div>
        <button className="mrs-btn mrs-btn-primary" disabled={saving} onClick={() => { onUpdate({ id: session.id, username, password: password || undefined }); setPassword(''); }}><Save size={15} /> 저장</button>
      </div>
    </div>
  );
}

// ── 관리자 전체 화면 (자재팀과 동일한 구성 + 관리 설정) ───
// ── 고철 환수 현황 (관리자·품질팀) ─────────────────────────
function kg1(n) { return (Math.round((Number(n) || 0) * 10) / 10).toLocaleString(); }

function ScrapReturnView({ requests, catalog = [], projects = [], scrap = [], session, onSaveRound, onDeleteRound, saving }) {
  const [projectId, setProjectId] = useState(projects[0]?.id || '');
  const [draft, setDraft] = useState({}); // { "name|spec": weight }
  const [returnDate, setReturnDate] = useState(() => {
    const d = new Date(); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  });
  useEffect(() => { if (!projectId && projects[0]) setProjectId(projects[0].id); }, [projects]);

  const projName = (projects.find(p => p.id === projectId) || {}).name || '-';

  // 발주수량 집계 (반려됨 제외, 요청·확인·입고 모두)
  const orderMap = {};
  requests.forEach(r => {
    if (r.projectId !== projectId) return;
    r.items.forEach(it => {
      if (it.status === '반려됨') return;
      const k = `${it.name}|${it.spec}`;
      orderMap[k] = (orderMap[k] || 0) + (Number(it.qty) || 0);
    });
  });
  // 차수별 누적 환수 (이 프로젝트)
  const scrapMine = scrap.filter(s => s.projectId === projectId);
  const returnedMap = {};
  scrapMine.forEach(s => {
    const k = `${s.itemName}|${s.itemSpec}`;
    returnedMap[k] = (returnedMap[k] || 0) + (Number(s.weight) || 0);
  });

  // 규격별 행
  const rows = Object.keys(orderMap).map(k => {
    const [name, spec] = k.split('|');
    const cat = findCatalogItem(catalog, name, spec);
    const orderQty = orderMap[k];
    const rate = cat ? Number(cat.surchargeRate) || 0 : 0;
    const uw = cat ? Number(cat.unitWeight) || 0 : 0;
    const surchargeQty = orderQty * rate / 100;
    const duty = surchargeQty * uw;
    const returned = returnedMap[k] || 0;
    const remain = duty - returned;
    return { key: k, name, spec, unit: cat ? cat.unit : '', orderQty, rate, uw, surchargeQty, duty, returned, remain };
  }).filter(r => r.duty > 0 || r.returned > 0)
    .sort((a, b) => a.name.localeCompare(b.name) || a.spec.localeCompare(b.spec));

  // 품목별 집계
  const byItem = {};
  rows.forEach(r => {
    if (!byItem[r.name]) byItem[r.name] = { name: r.name, duty: 0, returned: 0 };
    byItem[r.name].duty += r.duty; byItem[r.name].returned += r.returned;
  });
  const itemRows = Object.values(byItem).map(x => ({ ...x, remain: x.duty - x.returned }));

  const totalDuty = rows.reduce((s, r) => s + r.duty, 0);
  const totalReturned = rows.reduce((s, r) => s + r.returned, 0);
  const totalRemain = totalDuty - totalReturned;
  const rate = totalDuty > 0 ? Math.round(totalReturned / totalDuty * 100) : 0;

  // 차수 목록
  const roundsMap = {};
  scrapMine.forEach(s => {
    const rn = Number(s.round) || 0;
    if (!roundsMap[rn]) roundsMap[rn] = { round: rn, returnDate: s.returnDate, total: 0, items: [] };
    roundsMap[rn].total += Number(s.weight) || 0;
    roundsMap[rn].items.push(s);
  });
  const roundList = Object.values(roundsMap).sort((a, b) => a.round - b.round);
  const nextRound = (roundList.reduce((m, r) => Math.max(m, r.round), 0)) + 1;

  function setW(k, v) { setDraft({ ...draft, [k]: v }); }
  async function saveRound() {
    const items = rows
      .map(r => ({ itemName: r.name, itemSpec: r.spec, weight: Number(draft[r.key]) || 0 }))
      .filter(it => it.weight > 0);
    if (items.length === 0) { alert('이번 차수에 환수할 무게를 1개 이상 입력하세요.'); return; }
    const ok = await onSaveRound({ projectId, round: nextRound, returnDate, items, createdBy: session.name });
    if (ok) setDraft({});
  }

  function exportExcel() {
    const data = rows.map(r => ({
      '프로젝트': projName, '품목': r.name, '규격': r.spec,
      '발주수량': r.orderQty, '단위': r.unit, '할증률%': r.rate, '할증수량': +r.surchargeQty.toFixed(2),
      '단위중량kg': r.uw, '환수의무kg': +r.duty.toFixed(1), '누적환수kg': +r.returned.toFixed(1), '미환수kg': +r.remain.toFixed(1),
    }));
    const ws = XLSX.utils.json_to_sheet(data);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, '고철환수');
    const d = new Date();
    XLSX.writeFile(wb, `고철환수_${d.getFullYear()}${pad(d.getMonth()+1)}${pad(d.getDate())}.xlsx`);
  }

  const tile = (label, val, danger, success) => (
    <div style={{ flex: 1, minWidth: 100, border: `${danger ? 1 : 0.5}px solid ${danger ? '#D9601B' : 'var(--paper-line)'}`, borderRadius: 10, padding: 10, textAlign: 'center', background: danger ? '#FBE7DA' : 'var(--paper)' }}>
      <div style={{ fontSize: 10, color: danger ? '#B84B10' : 'var(--ink-soft)' }}>{label}</div>
      <div style={{ fontSize: 17, fontWeight: 800, color: danger ? '#B84B10' : success ? '#2E6B47' : 'var(--ink)' }}>{val}</div>
    </div>
  );

  return (
    <div>
      <div style={{ display: 'flex', gap: 10, marginBottom: 14, flexWrap: 'wrap', alignItems: 'center' }}>
        <select className="mrs-select" style={{ width: 'auto', fontWeight: 600 }} value={projectId} onChange={e => setProjectId(e.target.value)}>
          {projects.map(p => <option key={p.id} value={p.id}>{p.name}</option>)}
        </select>
        <div style={{ flex: 1 }} />
        <button className="mrs-btn mrs-btn-primary" onClick={exportExcel} disabled={rows.length === 0}><Download size={15} /> 엑셀로 내보내기</button>
      </div>

      <div style={{ display: 'flex', gap: 8, marginBottom: 14, flexWrap: 'wrap' }}>
        {tile('환수 의무', `${kg1(totalDuty)} kg`)}
        {tile('누적 환수', `${kg1(totalReturned)} kg`, false, true)}
        {tile('미환수', `${kg1(totalRemain)} kg`, true)}
        {tile('환수율', `${rate}%`)}
      </div>

      {rows.length === 0 ? (
        <div className="mrs-card mrs-empty">발주 내역이 없거나, 품목에 할증률·단위중량이 등록되지 않았습니다. (관리 설정 → 품목 관리에서 입력)</div>
      ) : (
        <>
          {/* 품목별 집계 */}
          <div style={{ fontSize: 12, fontWeight: 700, color: 'var(--accent)', margin: '4px 0 6px' }}>▸ 품목별 집계</div>
          <div className="mrs-table-wrap" style={{ marginBottom: 18 }}>
            <table className="mrs-table">
              <thead><tr><th>품목</th><th>환수의무</th><th>누적환수</th><th>미환수</th><th>환수율</th></tr></thead>
              <tbody>
                {itemRows.map(r => (
                  <tr key={r.name}>
                    <td style={{ fontWeight: 700 }}>{r.name}</td>
                    <td style={{ fontWeight: 600 }}>{kg1(r.duty)} kg</td>
                    <td style={{ color: '#2E6B47' }}>{kg1(r.returned)} kg</td>
                    <td style={{ color: r.remain > 0.05 ? '#B84B10' : '#2E6B47', fontWeight: 700 }}>{kg1(r.remain)} kg</td>
                    <td>{r.duty > 0 ? Math.round(r.returned / r.duty * 100) : 0}%</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>

          {/* 규격별 집계 */}
          <div style={{ fontSize: 12, fontWeight: 700, color: 'var(--accent)', margin: '4px 0 6px' }}>▸ 규격별 집계</div>
          <div className="mrs-table-wrap" style={{ marginBottom: 18 }}>
            <table className="mrs-table">
              <thead><tr><th>품목</th><th>규격</th><th>발주수량</th><th>할증%</th><th>단위중량</th><th>환수의무</th><th>누적환수</th><th>미환수</th></tr></thead>
              <tbody>
                {rows.map(r => (
                  <tr key={r.key}>
                    <td>{r.name}</td><td style={{ color: 'var(--ink-soft)' }}>{r.spec}</td>
                    <td className="mrs-mono">{r.orderQty.toLocaleString()} {r.unit}</td>
                    <td>{r.rate}%</td>
                    <td className="mrs-mono">{r.uw}</td>
                    <td style={{ fontWeight: 700 }}>{kg1(r.duty)} kg</td>
                    <td style={{ color: '#2E6B47' }}>{kg1(r.returned)} kg</td>
                    <td style={{ color: r.remain > 0.05 ? '#B84B10' : '#2E6B47', fontWeight: 700 }}>{kg1(r.remain)} kg</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>

          {/* 차수별 기록 */}
          <div style={{ fontSize: 12, fontWeight: 700, color: 'var(--accent)', margin: '4px 0 6px' }}>▸ 차수별 환수 기록</div>
          <div style={{ display: 'flex', gap: 6, marginBottom: 12, flexWrap: 'wrap' }}>
            {roundList.length === 0 ? <span style={{ fontSize: 12, color: 'var(--ink-soft)' }}>기록된 차수가 없습니다.</span> :
              roundList.map(r => (
                <span key={r.round} style={{ border: '1px solid var(--paper-line)', borderRadius: 16, padding: '5px 12px', fontSize: 12, display: 'inline-flex', alignItems: 'center', gap: 8 }}>
                  <b>{r.round}차</b> · {r.returnDate || '-'} · {kg1(r.total)} kg
                  <button onClick={() => { if (confirm(`${r.round}차 환수 기록을 삭제할까요?`)) onDeleteRound(projectId, r.round); }} style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#B84B10', padding: 0, display: 'flex' }}><X size={13} /></button>
                </span>
              ))}
          </div>

          {/* 새 차수 입력 */}
          <div className="mrs-card" style={{ padding: 14, border: '1px solid #F0A97A', background: '#FBF5EF' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 10, flexWrap: 'wrap', gap: 8 }}>
              <b style={{ fontSize: 13 }}>＋ {nextRound}차 환수 입력</b>
              <span style={{ fontSize: 12 }}>환수일 <input type="date" className="mrs-input" style={{ width: 'auto', display: 'inline-block' }} value={returnDate} onChange={e => setReturnDate(e.target.value)} /></span>
            </div>
            <div className="mrs-table-wrap">
              <table className="mrs-table">
                <thead><tr><th>품목</th><th>규격</th><th>환수의무</th><th>누적환수</th><th>미환수</th><th>이번 환수(kg)</th></tr></thead>
                <tbody>
                  {rows.map(r => (
                    <tr key={r.key}>
                      <td>{r.name}</td><td style={{ color: 'var(--ink-soft)' }}>{r.spec}</td>
                      <td>{kg1(r.duty)}</td>
                      <td style={{ color: '#2E6B47' }}>{kg1(r.returned)}</td>
                      <td style={{ color: r.remain > 0.05 ? '#B84B10' : '#2E6B47', fontWeight: 700 }}>{kg1(r.remain)}</td>
                      <td><input className="mrs-input" type="number" min="0" step="0.1" style={{ width: 80, borderColor: '#F0A97A' }} value={draft[r.key] || ''} onChange={e => setW(r.key, e.target.value)} placeholder="0" /></td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <div style={{ display: 'flex', justifyContent: 'flex-end', marginTop: 12 }}>
              <button className="mrs-btn mrs-btn-primary" onClick={saveRound} disabled={saving}>{saving ? <Loader2 size={15} className="mrs-spin" /> : <Save size={15} />} {nextRound}차 환수 저장</button>
            </div>
          </div>
        </>
      )}
    </div>
  );
}

function AdminApp({ session, requests, returns, projects, users, zones, catalog, stock, scrap, onUpdateStatus, onReject, onRejectReturn, onDelete, onDeleteReturn, onSaveProjects, onSaveZones, onSaveCatalog, onSaveStock, onSaveScrapRound, onDeleteScrapRound, onAddUser, onUpdateUser, onDeleteUser, onConfirmReturn, savingSettings }) {
  const [tab, setTab] = useState('outbound');
  return (
    <div className="mrs-body">
      <div className="mrs-tabs" style={{ margin: '-20px -20px 20px', padding: '0 20px' }}>
        <button className={`mrs-tab ${tab === 'outbound' ? 'active' : ''}`} onClick={() => setTab('outbound')}><ClipboardList size={16} /> 발주확인 대기</button>
        <button className={`mrs-tab ${tab === 'all' ? 'active' : ''}`} onClick={() => setTab('all')}><LayoutDashboard size={16} /> 누계 요청리스트</button>
        <button className={`mrs-tab ${tab === 'return' ? 'active' : ''}`} onClick={() => setTab('return')}><PackageMinus size={16} /> 반출확인 대기</button>
        <button className={`mrs-tab ${tab === 'returns' ? 'active' : ''}`} onClick={() => setTab('returns')}><CalendarDays size={16} /> 누계 반출리스트</button>
        <button className={`mrs-tab ${tab === 'stock' ? 'active' : ''}`} onClick={() => setTab('stock')}><Package size={16} /> 재고 현황</button>
        <button className={`mrs-tab ${tab === 'scrap' ? 'active' : ''}`} onClick={() => setTab('scrap')}><PackageMinus size={16} /> 고철 환수</button>
        <button className={`mrs-tab ${tab === 'manage' ? 'active' : ''}`} onClick={() => setTab('manage')}><Users size={16} /> 관리 설정</button>
      </div>

      {tab === 'outbound' && <MaterialOutbound requests={requests} projects={projects} catalog={catalog} stock={stock} onUpdateStatus={onUpdateStatus} onReject={onReject} />}
      {tab === 'all' && <RequestsTable requests={requests} projects={projects} catalog={catalog} onUpdateStatus={onUpdateStatus} onDelete={onDelete} scope="all" allowPdf />}
      {tab === 'return' && <ReturnConfirmPanel returns={returns} projects={projects} catalog={catalog} onConfirmReturn={onConfirmReturn} onReject={onRejectReturn} saving={savingSettings} confirmerName={session.name} canReject />}
      {tab === 'returns' && <ReturnsTable returns={returns} projects={projects} catalog={catalog} onDelete={onDeleteReturn} />}
      {tab === 'stock' && <StockView stock={stock} requests={requests} projects={projects} catalog={catalog} />}
      {tab === 'scrap' && <ScrapReturnView requests={requests} catalog={catalog} projects={projects} scrap={scrap} session={session} onSaveRound={onSaveScrapRound} onDeleteRound={onDeleteScrapRound} saving={savingSettings} />}
      {tab === 'manage' && (
        <div>
          <ProjectManager projects={projects} onSave={onSaveProjects} saving={savingSettings} />
          <ZoneManager zones={zones} projects={projects} onSave={onSaveZones} saving={savingSettings} />
          <CatalogManager catalog={catalog} onSave={onSaveCatalog} saving={savingSettings} />
          <StockManager stock={stock} catalog={catalog} projects={projects} onSave={onSaveStock} saving={savingSettings} />
          <StaffManager users={users} projects={projects} onAdd={onAddUser} onUpdate={onUpdateUser} onDelete={onDeleteUser} saving={savingSettings} />
          <AdminAccountManager session={session} onUpdate={onUpdateUser} saving={savingSettings} />
        </div>
      )}
    </div>
  );
}

// ── 자재팀: 발주확인 대기 ──────────────────────────────
function MaterialOutbound({ requests, projects, catalog = [], stock = [], onUpdateStatus, onReject }) {
  const projectNameById = {};
  projects.forEach(p => { projectNameById[p.id] = p.name; });

  // 요청 단위로 그룹핑 (모든 품목이 '요청됨'인 요청만)
  const pending = requests
    .filter(r => r.items.length > 0 && r.items.every(it => it.status === '요청됨'))
    .slice()
    .sort((a, b) => new Date(a.createdAt) - new Date(b.createdAt));

  // 이 요청(r)을 제외한 가용재고 계산 → 자기 자신 때문에 초과로 뜨는 오류 방지
  function availableExcluding(r, name, spec) {
    const stockItem = stock.find(s => s.projectId === r.projectId && s.itemName === name && s.itemSpec === spec);
    if (!stockItem) return null;
    let delivered = 0, inProgress = 0;
    requests.forEach(rr => {
      if (rr.projectId !== r.projectId || rr.id === r.id) return; // 자기 요청 제외
      rr.items.forEach(it => {
        if (it.name !== name || it.spec !== spec) return;
        const q = Number(it.qty) || 0;
        if (it.status === '입고완료') { if (rr.confirmedAt) delivered += q; }
        else if (it.status === '요청됨' || it.status === '확인됨') { inProgress += q; }
      });
    });
    return (Number(stockItem.qty) || 0) - delivered - inProgress;
  }

  async function confirmAll(r) {
    // 요청의 모든 품목을 '확인됨'으로 일괄 변경
    for (const it of r.items) {
      await onUpdateStatus(r.id, it.id, '확인됨');
    }
  }

  function rejectReq(r) {
    const reason = prompt('반려 사유를 입력하세요 (선택, 비워도 됩니다):', '');
    if (reason === null) return; // 취소
    onReject(r.id, reason.trim());
  }

  return (
    <div>
      {pending.length === 0 ? (
        <div className="mrs-card mrs-empty">발주확인 대기 중인 요청이 없습니다.</div>
      ) : pending.map(r => (
        <div className="mrs-card" key={r.id} style={{ padding: 16, marginBottom: 12 }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 6, flexWrap: 'wrap', gap: 6 }}>
            <span style={{ fontSize: 14, fontWeight: 600 }}>{r.requester}</span>
            <StatusBadge value="요청됨" />
          </div>
          <div style={{ fontSize: 12, color: 'var(--ink-soft)', marginBottom: 10 }}>
            {projectNameById[r.projectId] || '-'} · {fmtDate(r.createdAt)}
          </div>
          {r.items.map(it => {
            const q = formatItemQty(catalog, it.name, it.spec, it.qty, it.unit);
            const cat = findCatalogItem(catalog, it.name, it.spec);
            const avail = availableExcluding(r, it.name, it.spec);
            const over = avail !== null && (Number(it.qty) || 0) > avail;
            return (
            <div key={it.id} style={{ padding: '6px 0', borderTop: '1px dashed var(--paper-line)' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 6 }}>
                <span style={{ fontSize: 13 }}><b>{it.name}</b> {it.spec}</span>
                {avail !== null && (
                  <span style={{ fontSize: 10, padding: '2px 8px', borderRadius: 6,
                    border: `1px solid ${over ? '#D9601B' : '#2E6B47'}`,
                    background: over ? '#FBE7DA' : '#E1EBE3', color: over ? '#B84B10' : '#2E6B47' }}>
                    {over ? '가용초과' : '가용재고 내'}
                  </span>
                )}
              </div>
              <div style={{ fontSize: 15, fontWeight: 700, color: 'var(--accent)' }}>{q.big}{q.conv && <span style={{ fontSize: 11, fontWeight: 400, color: 'var(--ink-soft)' }}> ({q.baseStr})</span>}</div>
              {over && (
                <div style={{ fontSize: 11, color: '#B84B10' }}>가용재고 {formatStockByUnit(cat, avail)}({avail.toLocaleString()}) 초과</div>
              )}
            </div>
            );
          })}
          <div style={{ display: 'flex', gap: 6, marginTop: 12 }}>
            <button className="mrs-btn mrs-btn-primary" style={{ flex: 1, justifyContent: 'center' }} onClick={() => confirmAll(r)}>
              <CheckCircle2 size={15} /> 발주확인
            </button>
            <button className="mrs-btn" style={{ flex: 1, justifyContent: 'center', background: 'var(--paper)', color: '#B84B10', border: '1px solid #F0A97A' }} onClick={() => rejectReq(r)}>
              <XCircle size={15} /> 반려
            </button>
          </div>
        </div>
      ))}
    </div>
  );
}

// 품질팀/관리자: 반출확인 대기 — 팀장이 작성한 무게·보관장소를 확인(읽기전용)만 하고 서명 + 반려
function ReturnConfirmPanel({ returns, projects = [], catalog = [], onConfirmReturn, onReject, saving, confirmerName = '', canReject = true }) {
  const [confirmingId, setConfirmingId] = useState(null);
  const projectNameById = {};
  projects.forEach(p => { projectNameById[p.id] = p.name; });
  const pending = returns.filter(r => r.status !== '반출확인완료' && r.status !== '반려됨').slice().sort((a, b) => new Date(a.createdAt) - new Date(b.createdAt));

  async function handleConfirm(r) {
    if (!confirm('반출확인하시겠습니까?')) return;
    // 서명 없이 확인 — 인도자(팀장)/인수자(품질팀) 이름만 기록, 무게·보관장소는 팀장 작성값 유지
    await onConfirmReturn(r.id, { deliverName: r.requester, deliverSignature: '', receiveName: confirmerName, receiveSignature: '' });
    setConfirmingId(null);
  }
  function handleReject(r) {
    const reason = prompt('반려 사유를 입력하세요 (선택, 비워도 됩니다):', '');
    if (reason === null) return;
    onReject(r.id, reason.trim());
  }

  return (
    <div>
      {pending.length === 0 ? (
        <div className="mrs-card mrs-empty">반출확인 대기 중인 요청이 없습니다.</div>
      ) : pending.map(r => (
        <div className="mrs-card" key={r.id} style={{ padding: 16, marginBottom: 12 }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 6 }}>
            <span style={{ fontSize: 14, fontWeight: 600 }}>{r.requester}</span>
            <span className="mrs-mono" style={{ fontSize: 12, color: 'var(--ink-soft)' }}>{fmtDate(r.createdAt)}</span>
          </div>
          {(projectNameById[r.projectId] || r.reason) && <div style={{ fontSize: 13, color: 'var(--ink-soft)', marginBottom: 8 }}>{projectNameById[r.projectId] || ''}{r.reason ? ` · ${r.reason}` : ''}</div>}
          {r.items.map(it => {
            const f = formatReturnItem(it);
            return (
            <div key={it.id} style={{ padding: '6px 0', borderTop: '1px dashed var(--paper-line)' }}>
              <div style={{ fontSize: 13, fontWeight: 600, marginBottom: 4 }}>{it.name}</div>
              <div style={{ display: 'flex', gap: 18, flexWrap: 'wrap' }}>
                <div>
                  <span style={{ fontSize: 10, color: 'var(--ink-soft)', display: 'block' }}>무게 (kg)</span>
                  <span style={{ fontSize: 15, fontWeight: 700, color: 'var(--accent)' }}>
                    {f.legacy ? f.qtyStr : (f.hasW ? `${f.w.toLocaleString()} kg` : <span style={{ fontSize: 12, fontWeight: 400, color: '#B84B10' }}>미입력</span>)}
                  </span>
                </div>
                <div>
                  <span style={{ fontSize: 10, color: 'var(--ink-soft)', display: 'block' }}>보관 장소</span>
                  <span style={{ fontSize: 14, fontWeight: 600 }}>{f.loc || <span style={{ fontSize: 12, fontWeight: 400, color: 'var(--ink-soft)' }}>미입력</span>}</span>
                </div>
              </div>
            </div>
            );
          })}
          <div style={{ display: 'flex', gap: 6, marginTop: 12 }}>
            <button className="mrs-btn mrs-btn-primary" style={{ flex: 1, justifyContent: 'center' }} onClick={() => handleConfirm(r)} disabled={saving}><CheckCircle2 size={15} /> 반출확인</button>
            {canReject && <button className="mrs-btn" style={{ flex: 1, justifyContent: 'center', background: 'var(--paper)', color: '#B84B10', border: '1px solid #F0A97A' }} onClick={() => handleReject(r)}><XCircle size={15} /> 반려</button>}
          </div>
        </div>
      ))}
    </div>
  );
}

function MaterialApp({ requests, projects, returns, stock, catalog, onUpdateStatus, onReject, savingSettings }) {
  const [tab, setTab] = useState('outbound');
  return (
    <div className="mrs-body">
      <div className="mrs-tabs" style={{ margin: '-20px -20px 20px', padding: '0 20px' }}>
        <button className={`mrs-tab ${tab === 'outbound' ? 'active' : ''}`} onClick={() => setTab('outbound')}><ClipboardList size={16} /> 발주확인 대기</button>
        <button className={`mrs-tab ${tab === 'all' ? 'active' : ''}`} onClick={() => setTab('all')}><LayoutDashboard size={16} /> 누계 요청리스트</button>
        <button className={`mrs-tab ${tab === 'returns' ? 'active' : ''}`} onClick={() => setTab('returns')}><CalendarDays size={16} /> 누계 반출리스트</button>
        <button className={`mrs-tab ${tab === 'stock' ? 'active' : ''}`} onClick={() => setTab('stock')}><Package size={16} /> 재고 현황</button>
      </div>
      {tab === 'outbound' && <MaterialOutbound requests={requests} projects={projects} catalog={catalog} stock={stock} onUpdateStatus={onUpdateStatus} onReject={onReject} />}
      {tab === 'all' && <RequestsTable requests={requests} projects={projects} catalog={catalog} onUpdateStatus={onUpdateStatus} scope="all" allowPdf role="material" />}
      {tab === 'returns' && <ReturnsTable returns={returns} projects={projects} catalog={catalog} />}
      {tab === 'stock' && <StockView stock={stock} requests={requests} projects={projects} catalog={catalog} />}
    </div>
  );
}

// ── 품질팀 화면 ──────────────────────────────────────────
function QualityApp({ session, requests, returns, projects, catalog, scrap, onConfirmReturn, onReject, onSaveScrapRound, onDeleteScrapRound, savingSettings }) {
  const [tab, setTab] = useState('confirm');
  return (
    <div className="mrs-body">
      <div className="mrs-tabs" style={{ margin: '-20px -20px 20px', padding: '0 20px' }}>
        <button className={`mrs-tab ${tab === 'confirm' ? 'active' : ''}`} onClick={() => setTab('confirm')}><PackageMinus size={16} /> 반출확인 대기</button>
        <button className={`mrs-tab ${tab === 'returns' ? 'active' : ''}`} onClick={() => setTab('returns')}><CalendarDays size={16} /> 누계 반출리스트</button>
        <button className={`mrs-tab ${tab === 'scrap' ? 'active' : ''}`} onClick={() => setTab('scrap')}><PackageMinus size={16} /> 고철 환수</button>
      </div>
      {tab === 'confirm' && <ReturnConfirmPanel returns={returns} projects={projects} catalog={catalog} onConfirmReturn={onConfirmReturn} onReject={onReject} saving={savingSettings} confirmerName={session.name} canReject />}
      {tab === 'returns' && <ReturnsTable returns={returns} projects={projects} catalog={catalog} />}
      {tab === 'scrap' && <ScrapReturnView requests={requests} catalog={catalog} projects={projects} scrap={scrap} session={session} onSaveRound={onSaveScrapRound} onDeleteRound={onDeleteScrapRound} saving={savingSettings} />}
    </div>
  );
}

// ── 최상위 App ──────────────────────────────────────────
export default function App() {
  const [session, setSession] = useState(null);
  const [loginLoading, setLoginLoading] = useState(false);
  const [loginError, setLoginError] = useState(null);

  const [requests, setRequests] = useState([]);
  const [returns, setReturns] = useState([]);
  const [projects, setProjects] = useState(DEFAULT_PROJECTS);
  const [users, setUsers] = useState([]);
  const [zones, setZones] = useState([]);
  const [catalog, setCatalog] = useState([]);
  const [stock, setStock] = useState([]);
  const [scrap, setScrap] = useState([]);
  const [dataLoading, setDataLoading] = useState(false);
  const [saving, setSaving] = useState(false);
  const [savingSettings, setSavingSettings] = useState(false);
  const [error, setError] = useState(null);

  async function handleLogin(username, password) {
    setLoginLoading(true); setLoginError(null);
    try {
      const result = await apiPost('login', { username, password });
      if (result.error) { setLoginError(result.error); return; }
      setSession(result);
      await loadData(result.role);
    } catch (e) {
      setLoginError('로그인 중 오류가 발생했습니다. 네트워크를 확인해주세요.');
    } finally {
      setLoginLoading(false);
    }
  }

  async function loadData(role) {
    setDataLoading(true); setError(null);
    try {
      // 전체 데이터를 한 번의 호출로 로드 (Apps Script 직렬 대기 방지 → 로딩 속도 개선)
      const d = await apiGet(`all&role=${role}`);
      if (d && typeof d === 'object' && !Array.isArray(d) && (d.list || d.catalog || d.projects)) {
        setRequests(Array.isArray(d.list) ? d.list : []);
        setProjects(Array.isArray(d.projects) && d.projects.length ? d.projects : DEFAULT_PROJECTS);
        setReturns(Array.isArray(d.returns) ? d.returns : []);
        setCatalog(Array.isArray(d.catalog) ? d.catalog : []);
        setStock(Array.isArray(d.stock) ? d.stock : []);
        setScrap(Array.isArray(d.scrap) ? d.scrap : []);
        if (role === 'admin') setUsers(Array.isArray(d.users) ? d.users : []);
      } else {
        // 구버전 백엔드 호환: 개별 엔드포인트로 폴백
        const calls = [apiGet('list'), apiGet('projects'), apiGet('returns'), apiGet('catalog'), apiGet('stock'), apiGet('scrap')];
        if (role === 'admin') calls.push(apiGet('users'));
        const results = await Promise.all(calls);
        setRequests(Array.isArray(results[0]) ? results[0] : []);
        setProjects(Array.isArray(results[1]) && results[1].length ? results[1] : DEFAULT_PROJECTS);
        setReturns(Array.isArray(results[2]) ? results[2] : []);
        setCatalog(Array.isArray(results[3]) ? results[3] : []);
        setStock(Array.isArray(results[4]) ? results[4] : []);
        setScrap(Array.isArray(results[5]) ? results[5] : []);
        if (role === 'admin') setUsers(Array.isArray(results[6]) ? results[6] : []);
      }
    } catch (e) {
      setError('데이터를 불러오지 못했습니다. 네트워크를 확인해주세요.');
    } finally {
      setDataLoading(false);
    }
  }

  async function handleRefresh() {
    if (!session) return;
    await loadData(session.role);
  }

  async function handleSubmit(payload) {
    setRequests([payload, ...requests]);
    setSaving(true); setError(null);
    try { await apiPost('addRequest', { payload }); }
    catch (e) { setError('요청 저장에 실패했습니다.'); await loadData(session.role); }
    finally { setSaving(false); }
  }

  async function handleUpdateStatus(reqId, itemId, status) {
    const next = requests.map(r => r.id !== reqId ? r : { ...r, items: r.items.map(it => it.id !== itemId ? it : { ...it, status }) });
    setRequests(next);
    setSaving(true); setError(null);
    try { await apiPost('updateStatus', { itemId, status }); }
    catch (e) { setError('상태 변경에 실패했습니다.'); await loadData(session.role); }
    finally { setSaving(false); }
  }

  async function handleReject(reqId, reason) {
    const rejNote = reason ? `[반려] ${reason}` : '[반려]';
    const next = requests.map(r => r.id !== reqId ? r : {
      ...r, items: r.items.map(it => ({ ...it, status: '반려됨' })),
      note: r.note ? `${r.note} ${rejNote}` : rejNote,
    });
    setRequests(next);
    setSaving(true); setError(null);
    try { await apiPost('rejectRequest', { data: { reqId, reason } }); }
    catch (e) { setError('반려 처리에 실패했습니다.'); await loadData(session.role); }
    finally { setSaving(false); }
  }

  async function handleConfirmReceipt(reqId, sig) {
    const next = requests.map(r => r.id !== reqId ? r : {
      ...r, items: r.items.map(it => ({ ...it, status: '입고완료' })),
      deliverName: sig.deliverName, deliverSignature: sig.deliverSignature,
      receiveName: sig.receiveName, receiveSignature: sig.receiveSignature, confirmedAt: new Date().toISOString(),
    });
    setRequests(next);
    setSaving(true); setError(null);
    try { await apiPost('confirmReceipt', { data: { reqId, ...sig } }); }
    catch (e) { setError('입고확인에 실패했습니다.'); await loadData(session.role); }
    finally { setSaving(false); }
  }

  async function handleDelete(reqId) {
    setRequests(requests.filter(r => r.id !== reqId));
    setSaving(true); setError(null);
    try { await apiPost('deleteRequest', { reqId }); }
    catch (e) { setError('삭제에 실패했습니다.'); await loadData(session.role); }
    finally { setSaving(false); }
  }

  // 관리자 비밀번호 확인 후 요청 삭제
  async function handleDeleteWithPassword(reqId) {
    const pwd = prompt('정말 삭제하시겠습니까?\n관리자 비밀번호를 입력해주세요.');
    if (pwd === null) return; // 취소
    if (!pwd) { alert('비밀번호를 입력해주세요.'); return; }
    // 서버에 재로그인으로 비밀번호 검증
    try {
      const check = await apiPost('login', { username: session.username, password: pwd });
      if (check.error) { alert('비밀번호가 올바르지 않습니다.'); return; }
    } catch (e) { alert('비밀번호 확인 중 오류가 발생했습니다.'); return; }
    await handleDelete(reqId);
  }

  async function handleSubmitReturn(payload) {
    setReturns([{ ...payload, status: '반출요청' }, ...returns]);
    setSaving(true); setError(null);
    try { await apiPost('addReturn', { payload }); }
    catch (e) { setError('반출요청 저장에 실패했습니다.'); await loadData(session.role); }
    finally { setSaving(false); }
  }

  async function handleConfirmReturn(reqId, sig, items) {
    const itemMap = {};
    (items || []).forEach(it => { itemMap[it.itemId] = it; });
    const next = returns.map(r => r.id !== reqId ? r : {
      ...r, status: '반출확인완료',
      deliverName: sig.deliverName, deliverSignature: sig.deliverSignature,
      receiveName: sig.receiveName, receiveSignature: sig.receiveSignature, confirmedAt: new Date().toISOString(),
      items: r.items.map(it => itemMap[it.id] ? { ...it, weight: itemMap[it.id].weight, storageLocation: itemMap[it.id].storageLocation } : it),
    });
    setReturns(next);
    setSavingSettings(true); setError(null);
    try { await apiPost('confirmReturn', { data: { reqId, ...sig, items: items || [] } }); }
    catch (e) { setError('반출확인에 실패했습니다.'); await loadData(session.role); }
    finally { setSavingSettings(false); }
  }

  async function handleDeleteReturn(reqId) {
    const pwd = prompt('이 반출 기록을 삭제하시겠습니까?\n관리자 비밀번호를 입력해주세요.');
    if (pwd === null) return;
    if (!pwd) { alert('비밀번호를 입력해주세요.'); return; }
    try {
      const check = await apiPost('login', { username: session.username, password: pwd });
      if (check.error) { alert('비밀번호가 올바르지 않습니다.'); return; }
    } catch (e) { alert('비밀번호 확인 중 오류가 발생했습니다.'); return; }
    setReturns(returns.filter(r => r.id !== reqId));
    setSavingSettings(true); setError(null);
    try { await apiPost('deleteReturn', { reqId }); }
    catch (e) { setError('반출 삭제에 실패했습니다.'); await loadData(session.role); }
    finally { setSavingSettings(false); }
  }

  async function handleRejectReturn(reqId, reason) {
    const rejNote = reason ? `[반려] ${reason}` : '[반려]';
    const next = returns.map(r => r.id !== reqId ? r : {
      ...r, status: '반려됨', reason: r.reason ? `${r.reason} ${rejNote}` : rejNote,
    });
    setReturns(next);
    setSavingSettings(true); setError(null);
    try { await apiPost('rejectReturn', { data: { reqId, reason } }); }
    catch (e) { setError('반출 반려 처리에 실패했습니다.'); await loadData(session.role); }
    finally { setSavingSettings(false); }
  }

  async function handleSaveProjects(next) {
    setSavingSettings(true); setError(null);
    try { await apiPost('saveProjects', { projects: next }); setProjects(next); }
    catch (e) { setError('프로젝트 저장에 실패했습니다.'); }
    finally { setSavingSettings(false); }
  }

  async function handleSaveZones(next) {
    setSavingSettings(true); setError(null);
    try { await apiPost('saveZones', { zones: next }); setZones(next); }
    catch (e) { setError('구역 저장에 실패했습니다.'); }
    finally { setSavingSettings(false); }
  }

  async function handleSaveCatalog(next) {
    setSavingSettings(true); setError(null);
    try { await apiPost('saveCatalog', { items: next }); setCatalog(next); }
    catch (e) { setError('품목 저장에 실패했습니다.'); }
    finally { setSavingSettings(false); }
  }

  async function handleSaveStock(next) {
    setSavingSettings(true); setError(null);
    try { await apiPost('saveStock', { items: next }); setStock(next); }
    catch (e) { setError('보유물량 저장에 실패했습니다.'); }
    finally { setSavingSettings(false); }
  }

  async function handleSaveScrapRound(payload) {
    setSavingSettings(true); setError(null);
    try {
      await apiPost('addScrapRound', { payload });
      await loadData(session.role); // 저장 후 최신 집계 반영
      return true;
    } catch (e) { setError('고철 환수 저장에 실패했습니다.'); return false; }
    finally { setSavingSettings(false); }
  }

  async function handleDeleteScrapRound(projectId, round) {
    setSavingSettings(true); setError(null);
    try {
      await apiPost('deleteScrapRound', { data: { projectId, round } });
      setScrap(scrap.filter(s => !(s.projectId === projectId && Number(s.round) === Number(round))));
    } catch (e) { setError('차수 삭제에 실패했습니다.'); await loadData(session.role); }
    finally { setSavingSettings(false); }
  }

  async function handleAddUser(user) {
    setSavingSettings(true); setError(null);
    try {
      const res = await apiPost('addUser', { user });
      if (res.error) { alert(res.error); return; }
      await loadData('admin');
    } catch (e) { setError('계정 추가에 실패했습니다.'); }
    finally { setSavingSettings(false); }
  }

  async function handleUpdateUser(user) {
    setSavingSettings(true); setError(null);
    try {
      const res = await apiPost('updateUser', { user });
      if (res.error) { alert(res.error); return; }
      if (session.id === user.id) setSession({ ...session, username: user.username || session.username });
      await loadData('admin');
    } catch (e) { setError('계정 수정에 실패했습니다.'); }
    finally { setSavingSettings(false); }
  }

  async function handleDeleteUser(id) {
    setSavingSettings(true); setError(null);
    try {
      const res = await apiPost('deleteUser', { id });
      if (res.error) { alert(res.error); return; }
      await loadData('admin');
    } catch (e) { setError('계정 삭제에 실패했습니다.'); }
    finally { setSavingSettings(false); }
  }

  if (!session) {
    return <LoginScreen onLogin={handleLogin} loading={loginLoading} error={loginError} />;
  }

  const currentProjectName = session.role === 'leader'
    ? (projects.find(p => p.id === session.projectId) || {}).name || '(알 수 없음)'
    : null;

  return (
    <div className="mrs-root">
      <GlobalStyle />
      <div className="mrs-header">
        <div>
          <div className="mrs-display" style={{ fontSize: 21, fontWeight: 600, letterSpacing: '0.03em' }}>자재 요청 관리 시스템</div>
          <div style={{ fontSize: 12, color: '#9AA5AC', marginTop: 2 }}>Material Requisition System · 건국이엔아이 공무팀</div>
        </div>
        <div className="mrs-header-right">
          {session.role === 'leader' && <div className="mrs-project-chip">PROJECT&nbsp;<b>{currentProjectName}</b></div>}
          <span className="mrs-role-badge" style={{ background: session.role === 'admin' ? '#FBE7DA' : session.role === 'material' ? '#E1EBE3' : session.role === 'quality' ? '#EDE4F3' : '#E3ECF5', color: session.role === 'admin' ? '#B84B10' : session.role === 'material' ? '#2E6B47' : session.role === 'quality' ? '#6A3D8F' : '#2B5A8C' }}>
            {session.role === 'admin' ? '관리자' : session.role === 'material' ? '자재팀' : session.role === 'quality' ? '품질팀' : '팀장'}
          </span>
          <span className="mrs-user-chip">{session.name}</span>
          <button className="mrs-refresh-btn" onClick={handleRefresh} disabled={dataLoading} title="새로고침">
            <RefreshCw size={13} className={dataLoading ? 'mrs-spin' : ''} /> 새로고침
          </button>
          <button className="mrs-logout-btn" onClick={() => { setSession(null); setRequests([]); setReturns([]); setUsers([]); setZones([]); setCatalog([]); setStock([]); }}><LogOut size={13} /> 로그아웃</button>
        </div>
      </div>

      {error && (
        <div className="mrs-card" style={{ margin: '16px 20px 0', padding: '10px 14px', borderColor: '#F0A97A', background: '#FBE7DA', display: 'flex', alignItems: 'center', gap: 8, color: '#B84B10', fontSize: 13 }}>
          <AlertCircle size={16} /> {error}
        </div>
      )}

      {dataLoading ? (
        <div className="mrs-empty"><Loader2 size={20} className="mrs-spin" /><div style={{ marginTop: 8 }}>불러오는 중...</div></div>
      ) : session.role === 'admin' ? (
        <AdminApp
          session={session} requests={requests} returns={returns} projects={projects} users={users} zones={zones} catalog={catalog} stock={stock} scrap={scrap}
          onUpdateStatus={handleUpdateStatus} onReject={handleReject} onRejectReturn={handleRejectReturn} onDelete={handleDeleteWithPassword} onDeleteReturn={handleDeleteReturn} onConfirmReturn={handleConfirmReturn}
          onSaveProjects={handleSaveProjects} onSaveZones={handleSaveZones} onSaveCatalog={handleSaveCatalog} onSaveStock={handleSaveStock}
          onSaveScrapRound={handleSaveScrapRound} onDeleteScrapRound={handleDeleteScrapRound}
          onAddUser={handleAddUser} onUpdateUser={handleUpdateUser} onDeleteUser={handleDeleteUser}
          savingSettings={savingSettings}
        />
      ) : session.role === 'material' ? (
        <MaterialApp requests={requests} projects={projects} returns={returns} stock={stock} catalog={catalog} onUpdateStatus={handleUpdateStatus} onReject={handleReject} savingSettings={savingSettings} />
      ) : session.role === 'quality' ? (
        <QualityApp session={session} requests={requests} returns={returns} projects={projects} catalog={catalog} scrap={scrap} onConfirmReturn={handleConfirmReturn} onReject={handleRejectReturn} onSaveScrapRound={handleSaveScrapRound} onDeleteScrapRound={handleDeleteScrapRound} savingSettings={savingSettings} />
      ) : (
        <LeaderApp session={session} requests={requests} returns={returns} projects={projects} catalog={catalog} stock={stock} onSubmit={handleSubmit} onSubmitReturn={handleSubmitReturn} onConfirmReceipt={handleConfirmReceipt} onDeleteRequest={handleDelete} saving={saving} />
      )}
    </div>
  );
}
