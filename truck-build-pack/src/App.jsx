import React, { useState, useMemo, useCallback, useEffect } from "react";
import * as XLSX from "xlsx";

// ─── Global styles ──────────────────────────────────────────────────
const NoSpinnerStyle = () => (
  <style dangerouslySetInnerHTML={{ __html: `
    input.no-spinner::-webkit-outer-spin-button,
    input.no-spinner::-webkit-inner-spin-button { -webkit-appearance: none; margin: 0; }
    input.no-spinner[type=number] { -moz-appearance: textfield; }
  `}} />
);

// ─── Constants ──────────────────────────────────────────────────────
const DEFAULT_CATEGORIES = ["Audio", "Lighting", "Video", "Staging", "Backline", "Rigging", "Power/Distro", "Misc"];

const DEFAULT_TRUCK_TYPES = [
  { id: "artic45", name: "Artic Trailer (45ft)", lengthFt: 45, widthFt: 8, heightFt: 9, maxWeightLbs: 44000 },
  { id: "box40", name: "40ft Box", lengthFt: 40, widthFt: 8, heightFt: 8.5, maxWeightLbs: 36000 },
  { id: "box26", name: "26ft Box", lengthFt: 26, widthFt: 8, heightFt: 8, maxWeightLbs: 10000 },
  { id: "18t", name: "18T Truck", lengthFt: 24, widthFt: 7.5, heightFt: 7.5, maxWeightLbs: 18000 },
  { id: "luton", name: "Luton Van", lengthFt: 13, widthFt: 7, heightFt: 7, maxWeightLbs: 3300 },
  { id: "sprinter", name: "Sprinter / LWB", lengthFt: 12, widthFt: 5.5, heightFt: 5.5, maxWeightLbs: 2600 },
];

const DEFAULT_STOCK = [
  { id: "deck8x4", name: "8x4 Deck", category: "Staging", lengthFt: 8, lengthIn: 0, widthFt: 4, widthIn: 0, heightFt: 0, heightIn: 6, weightLbs: 75, stackable: true, stackMax: 12, lengthwaysOnly: true, notes: "Standard stage deck" },
  { id: "deck6x4", name: "6x4 Deck", category: "Staging", lengthFt: 6, lengthIn: 0, widthFt: 4, widthIn: 0, heightFt: 0, heightIn: 6, weightLbs: 55, stackable: true, stackMax: 12, lengthwaysOnly: false, notes: "" },
  { id: "deck4x2", name: "4x2 Deck", category: "Staging", lengthFt: 4, lengthIn: 0, widthFt: 2, widthIn: 0, heightFt: 0, heightIn: 6, weightLbs: 35, stackable: true, stackMax: 12, lengthwaysOnly: false, notes: "Half-size deck" },
  { id: "deck2x2", name: "2x2 Deck", category: "Staging", lengthFt: 2, lengthIn: 0, widthFt: 2, widthIn: 0, heightFt: 0, heightIn: 6, weightLbs: 20, stackable: true, stackMax: 12, lengthwaysOnly: false, notes: "Quarter-size deck" },
  { id: "legset3ft", name: "Leg Set (3ft)", category: "Staging", lengthFt: 3, lengthIn: 0, widthFt: 0, widthIn: 6, heightFt: 0, heightIn: 6, weightLbs: 15, stackable: true, stackMax: 40, notes: "Pair of legs" },
  { id: "legStillage", name: "Leg Stillage", category: "Staging", lengthFt: 4, lengthIn: 0, widthFt: 4, widthIn: 0, heightFt: 3, heightIn: 0, weightLbs: 120, stackable: true, stackMax: 3, notes: "Holds up to 150 bar legs" },
  { id: "barLegs", name: "Bar Legs", category: "Staging", lengthFt: 3, lengthIn: 0, widthFt: 0, widthIn: 6, heightFt: 0, heightIn: 6, weightLbs: 10, stackable: false, stackMax: 1, containerId: "legStillage", perContainer: 150, notes: "Packed in Leg Stillages (150 per stillage)" },
];

const STORAGE_KEY = "truckBuildPack_v6";

// ─── Helpers ────────────────────────────────────────────────────────
const dimFt = (ft, inch) => (ft || 0) + (inch || 0) / 12;

const calcVolume = (item) => {
  return dimFt(item.lengthFt, item.lengthIn) * dimFt(item.widthFt, item.widthIn) * dimFt(item.heightFt, item.heightIn);
};

const calcTruckVolume = (t) => t.lengthFt * t.widthFt * t.heightFt;

// ─── Physical Packing Calculator ────────────────────────────────────
// Calculates how items physically fit in a truck space, given real dimensions.
// Items are placed: width across truck width, stacked vertically, rows along truck length.
// Tries both orientations (LxW vs WxL) and picks the one that fits more.
const calcPhysicalFit = (item, truckW, truckH, availableLength) => {
  const iL = dimFt(item.lengthFt, item.lengthIn);
  const iW = dimFt(item.widthFt, item.widthIn);
  const iH = dimFt(item.heightFt, item.heightIn);
  if (iL === 0 || iW === 0 || iH === 0) return { count: 0, usedLength: 0, across: 0, high: 0, deep: 0, orientation: "N/A" };

  const stackMax = (item.stackable && item.stackMax > 1) ? item.stackMax : 1;

  // Orientation A: item length along truck length, item width across truck width
  const aAcross = Math.floor(truckW / iW);
  const aHigh = Math.min(Math.floor(truckH / iH), stackMax);
  const aDeep = Math.floor(availableLength / iL);
  const aCount = aAcross * aHigh * aDeep;
  const aUsedLen = aDeep * iL;

  // Orientation B: item width along truck length, item length across truck width
  const bAcross = Math.floor(truckW / iL);
  const bHigh = Math.min(Math.floor(truckH / iH), stackMax);
  const bDeep = Math.floor(availableLength / iW);
  const bCount = bAcross * bHigh * bDeep;
  const bUsedLen = bDeep * iW;

  // If lengthways only, don't consider orientation B
  if (item.lengthwaysOnly || aCount >= bCount) {
    return { count: aCount, usedLength: aUsedLen, across: aAcross, high: aHigh, deep: aDeep, orientation: iL + "ft deep x " + iW + "ft wide" };
  } else {
    return { count: bCount, usedLength: bUsedLen, across: bAcross, high: bHigh, deep: bDeep, orientation: iW + "ft deep x " + iL + "ft wide" };
  }
};

// Calculate how many of a qty actually fit, and how much truck length is used
// If item.lengthwaysOnly is true, item length MUST go along truck length (no rotation)
const packItemInSpace = (item, qty, truckW, truckH, availableLength) => {
  const iL = dimFt(item.lengthFt, item.lengthIn);
  const iW = dimFt(item.widthFt, item.widthIn);
  const iH = dimFt(item.heightFt, item.heightIn);
  if (iL === 0 || iW === 0 || iH === 0 || qty === 0) return { fitted: 0, usedLength: 0, across: 0, high: 0, rowsUsed: 0 };

  const stackMax = (item.stackable && item.stackMax > 1) ? item.stackMax : 1;

  const tryOrientation = (dimAlong, dimAcross) => {
    const across = Math.floor(truckW / dimAcross);
    const high = Math.min(Math.floor(truckH / iH), stackMax);
    const perRow = across * high;
    if (perRow === 0) return { fitted: 0, usedLength: 0, across: 0, high: 0, rowsUsed: 0, dimAlong, dimAcross };
    const rowsNeeded = Math.ceil(qty / perRow);
    const rowsThatFit = Math.floor(availableLength / dimAlong);
    const rowsUsed = Math.min(rowsNeeded, rowsThatFit);
    const fitted = Math.min(qty, rowsUsed * perRow);
    const usedLength = rowsUsed * dimAlong;
    return { fitted, usedLength, across, high, rowsUsed, dimAlong, dimAcross };
  };

  // Orientation A: item length along truck length, item width across truck width
  const optA = tryOrientation(iL, iW);

  // If lengthways only, don't try rotation
  if (item.lengthwaysOnly) return optA;

  // Orientation B: item width along truck length, item length across truck width
  const optB = tryOrientation(iW, iL);
  return optA.fitted >= optB.fitted ? optA : optB;
};

// ─── Gap Packing ─────────────────────────────────────────────────
// Pack items into a rectangular gap space left by a partial row.
// gap = { w, h, d } — width, height, depth of available space.
// Returns { fitted, remainingGaps: [{w,h,d}] }
const packIntoGap = (item, qty, gap) => {
  const iL = dimFt(item.lengthFt, item.lengthIn);
  const iW = dimFt(item.widthFt, item.widthIn);
  const iH = dimFt(item.heightFt, item.heightIn);
  if (iL === 0 || iW === 0 || iH === 0 || qty === 0) return { fitted: 0, remainingGaps: [gap] };

  const stackMax = (item.stackable && item.stackMax > 1) ? item.stackMax : 1;

  const tryOri = (along, across) => {
    const ac = Math.floor(gap.w / across);
    const hi = Math.min(Math.floor(gap.h / iH), stackMax);
    const dp = Math.floor(gap.d / along);
    return { total: ac * hi * dp, along, across, ac, hi, dp };
  };

  let best = tryOri(iL, iW);
  if (!item.lengthwaysOnly) {
    const alt = tryOri(iW, iL);
    if (alt.total > best.total) {
      best = alt;
    } else if (alt.total === best.total && alt.total > 0) {
      // When tied, prefer orientation that uses less depth (leaves more remaining gap)
      const actualQty = Math.min(qty, best.total);
      const bestDepth = Math.ceil(actualQty / Math.max(best.ac * best.hi, 1)) * best.along;
      const altDepth = Math.ceil(actualQty / Math.max(alt.ac * alt.hi, 1)) * alt.along;
      if (altDepth < bestDepth) best = alt;
    }
  }

  if (best.total === 0) return { fitted: 0, remainingGaps: [gap] };

  const fitted = Math.min(qty, best.total);
  const remainingGaps = [];

  // Calculate depth used by the packed items
  const perLayer = best.ac * best.hi;
  const layersUsed = perLayer > 0 ? Math.ceil(fitted / perLayer) : 0;
  const depthUsed = layersUsed * best.along;
  const depthLeft = gap.d - depthUsed;

  // Remaining depth becomes a new gap (same width & height as original)
  if (depthLeft >= 0.1) {
    remainingGaps.push({ w: gap.w, h: gap.h, d: depthLeft });
  }

  return { fitted, remainingGaps };
};

// ─── Gap Computation ─────────────────────────────────────────────
// After packing items that don't fill the last row, compute gap spaces.
// Returns array of { w, h, d } rectangular blocks.
const computeRowGaps = (fit, item) => {
  const gaps = [];
  const perRow = fit.across * fit.high;
  if (perRow === 0 || fit.fitted === 0 || fit.fitted % perRow === 0) return gaps;

  const iH = dimFt(item.heightFt, item.heightIn);
  const lastRowCount = fit.fitted - (fit.rowsUsed - 1) * perRow;

  // Items fill column by column (bottom to top, left to right)
  const fullColumns = Math.floor(lastRowCount / fit.high);
  const partialColumnItems = lastRowCount % fit.high;
  const emptyColumns = fit.across - fullColumns - (partialColumnItems > 0 ? 1 : 0);

  // Full empty columns: full-height gap
  for (let c = 0; c < emptyColumns; c++) {
    gaps.push({ w: fit.dimAcross, h: fit.high * iH, d: fit.dimAlong });
  }

  // Partial column: gap at top of that column
  if (partialColumnItems > 0) {
    const emptyInColumn = fit.high - partialColumnItems;
    if (emptyInColumn > 0) {
      gaps.push({ w: fit.dimAcross, h: emptyInColumn * iH, d: fit.dimAlong });
    }
  }

  return gaps;
};

// Calculate total packed volume for display purposes
const calcPackedVolume = (item, qty) => {
  return calcVolume(item) * qty;
};

const fmtVol = (v) => v < 0.1 ? v.toFixed(2) : v.toFixed(1);
const fmtDim = (ft, inch) => {
  const f = ft || 0;
  const i = inch || 0;
  if (f === 0 && i === 0) return "0";
  if (i === 0) return f + "ft";
  return f + "ft " + i + "in";
};
const fmtWeight = (w) => w ? w.toLocaleString() + " lbs" : "-";

const genId = () => "id_" + Date.now() + "_" + Math.random().toString(36).substr(2, 6);

// ─── Persistence ────────────────────────────────────────────────────
const loadData = () => {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (raw) return JSON.parse(raw);
  } catch(e) {}
  return null;
};

const saveData = (data) => {
  try { localStorage.setItem(STORAGE_KEY, JSON.stringify(data)); } catch(e) {}
};

// ─── Icons ──────────────────────────────────────────────────────────
const Icons = {
  truck: <svg className="w-5 h-5" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M9 17a2 2 0 11-4 0 2 2 0 014 0zM19 17a2 2 0 11-4 0 2 2 0 014 0z" /><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M13 16V6a1 1 0 00-1-1H4a1 1 0 00-1 1v10a1 1 0 001 1h1m8-1a1 1 0 01-1 1H9m4-1V8a1 1 0 011-1h2.586a1 1 0 01.707.293l3.414 3.414a1 1 0 01.293.707V16a1 1 0 01-1 1h-1m-6-1a1 1 0 001 1h1M5 17a2 2 0 104 0m-4 0a2 2 0 114 0m6 0a2 2 0 104 0m-4 0a2 2 0 114 0" /></svg>,
  box: <svg className="w-5 h-5" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M20 7l-8-4-8 4m16 0l-8 4m8-4v10l-8 4m0-10L4 7m8 4v10M4 7v10l8 4" /></svg>,
  list: <svg className="w-5 h-5" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M9 5H7a2 2 0 00-2 2v12a2 2 0 002 2h10a2 2 0 002-2V7a2 2 0 00-2-2h-2M9 5a2 2 0 002 2h2a2 2 0 002-2M9 5a2 2 0 012-2h2a2 2 0 012 2" /></svg>,
  clipboard: <svg className="w-5 h-5" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M9 5H7a2 2 0 00-2 2v12a2 2 0 002 2h10a2 2 0 002-2V7a2 2 0 00-2-2h-2M9 5a2 2 0 002 2h2a2 2 0 002-2M9 5a2 2 0 012-2h2a2 2 0 012 2m-3 7h3m-3 4h3m-6-4h.01M9 16h.01" /></svg>,
  plus: <svg className="w-4 h-4" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M12 4v16m8-8H4" /></svg>,
  trash: <svg className="w-4 h-4" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M19 7l-.867 12.142A2 2 0 0116.138 21H7.862a2 2 0 01-1.995-1.858L5 7m5 4v6m4-6v6m1-10V4a1 1 0 00-1-1h-4a1 1 0 00-1 1v3M4 7h16" /></svg>,
  copy: <svg className="w-4 h-4" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M8 16H6a2 2 0 01-2-2V6a2 2 0 012-2h8a2 2 0 012 2v2m-6 12h8a2 2 0 002-2v-8a2 2 0 00-2-2h-8a2 2 0 00-2 2v8a2 2 0 002 2z" /></svg>,
  download: <svg className="w-4 h-4" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M12 10v6m0 0l-3-3m3 3l3-3m2 8H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z" /></svg>,
  zap: <svg className="w-4 h-4" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M13 10V3L4 14h7v7l9-11h-7z" /></svg>,
  edit: <svg className="w-3.5 h-3.5" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M15.232 5.232l3.536 3.536m-2.036-5.036a2.5 2.5 0 113.536 3.536L6.5 21.036H3v-3.572L16.732 3.732z" /></svg>,
  warehouse: <svg className="w-5 h-5" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M8 14v3m4-3v3m4-3v3M3 21h18M3 10h18M3 7l9-4 9 4M4 10h16v11H4V10z" /></svg>,
};

// ─── Shared number input ────────────────────────────────────────────
const NumInput = ({ value, onChange, placeholder, className }) => (
  <input type="number" min={0} value={value || ""} onChange={e => onChange(Number(e.target.value) || 0)} onWheel={e => e.target.blur()} placeholder={placeholder || "0"}
    className={"no-spinner border border-gray-300 rounded px-2 py-1.5 text-sm focus:outline-none focus:ring-2 focus:ring-blue-400 " + (className || "w-16")} />
);

// ═══════════════════════════════════════════════════════════════════
// STOCK LIBRARY VIEW
// ═══════════════════════════════════════════════════════════════════
function StockLibraryView({ stock, onAdd, onUpdate, onRemove, categories }) {
  const [showAddForm, setShowAddForm] = useState(false);
  const [newItem, setNewItem] = useState({ name: "", category: "Staging", lengthFt: 0, lengthIn: 0, widthFt: 0, widthIn: 0, heightFt: 0, heightIn: 0, weightLbs: 0, stackable: false, stackMax: 1, lengthwaysOnly: false, containerId: "", perContainer: 0, notes: "" });
  const [filterCat, setFilterCat] = useState("All");
  const [editingId, setEditingId] = useState(null);
  const [editValues, setEditValues] = useState({});
  const [confirmRemoveId, setConfirmRemoveId] = useState(null);

  const filtered = filterCat === "All" ? stock : stock.filter(e => e.category === filterCat);

  const handleAdd = () => {
    if (!newItem.name.trim()) return;
    onAdd({ ...newItem, id: genId() });
    setNewItem({ name: "", category: newItem.category, lengthFt: 0, lengthIn: 0, widthFt: 0, widthIn: 0, heightFt: 0, heightIn: 0, weightLbs: 0, stackable: false, stackMax: 1, lengthwaysOnly: false, containerId: "", perContainer: 0, notes: "" });
    setShowAddForm(false);
  };

  const startEdit = (item) => { setEditingId(item.id); setEditValues({ ...item }); };
  const saveEdit = () => { if (editingId && editValues.name) { onUpdate(editingId, editValues); setEditingId(null); } };
  const cancelEdit = () => { setEditingId(null); setEditValues({}); };

  return (
    <div className="space-y-5">
      {/* Header */}
      <div className="bg-gradient-to-r from-blue-600 to-blue-800 rounded-xl p-5 text-white">
        <h2 className="text-lg font-bold">Stock Library</h2>
        <p className="text-sm text-blue-200 mt-1">Define your equipment types here. Set dimensions once, then pick quantities in Job Builder.</p>
      </div>

      {/* Filter and Add */}
      <div className="flex items-center justify-between">
        <div className="flex items-center gap-2">
          <span className="text-xs text-gray-500 font-medium">Category:</span>
          <select value={filterCat} onChange={e => setFilterCat(e.target.value)} className="text-sm border border-gray-300 rounded-lg px-3 py-1.5 focus:outline-none focus:ring-2 focus:ring-blue-400">
            <option>All</option>
            {categories.map(c => <option key={c} value={c}>{c}</option>)}
          </select>
          <span className="text-xs text-gray-400">{filtered.length} item types</span>
        </div>
        <button onClick={() => setShowAddForm(true)} className="flex items-center gap-2 bg-blue-600 hover:bg-blue-500 text-white px-4 py-2 rounded-lg text-sm font-medium transition-all">
          {Icons.plus} Add Stock Item
        </button>
      </div>

      {/* Add form */}
      {showAddForm && (
        <div className="bg-blue-50 border border-blue-200 rounded-xl p-5 space-y-3">
          <h4 className="font-semibold text-sm text-blue-900">New Stock Item</h4>
          <div className="grid grid-cols-6 gap-3">
            <div className="col-span-2">
              <label className="block text-xs font-medium text-gray-500 mb-1">Name</label>
              <input type="text" value={newItem.name} onChange={e => setNewItem(p => ({ ...p, name: e.target.value }))} placeholder="e.g. 8x4 Deck"
                className="w-full border border-gray-300 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-blue-400" />
            </div>
            <div>
              <label className="block text-xs font-medium text-gray-500 mb-1">Category</label>
              <select value={newItem.category} onChange={e => setNewItem(p => ({ ...p, category: e.target.value }))} className="w-full border border-gray-300 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-blue-400">
                {categories.map(c => <option key={c}>{c}</option>)}
              </select>
            </div>
            <div>
              <label className="block text-xs font-medium text-gray-500 mb-1">Weight/unit (lbs)</label>
              <NumInput value={newItem.weightLbs} onChange={v => setNewItem(p => ({ ...p, weightLbs: v }))} className="w-full" />
            </div>
            <div>
              <label className="block text-xs font-medium text-gray-500 mb-1">Stacking</label>
              <div className="flex items-center gap-2 mt-1">
                <input type="checkbox" checked={newItem.stackable} onChange={e => setNewItem(p => ({ ...p, stackable: e.target.checked, stackMax: e.target.checked ? 12 : 1 }))} className="w-4 h-4 rounded" />
                <span className="text-xs text-gray-500">Stack</span>
                {newItem.stackable && <NumInput value={newItem.stackMax} onChange={v => setNewItem(p => ({ ...p, stackMax: v }))} placeholder="Max" className="w-14" />}
              </div>
              <div className="flex items-center gap-2 mt-1">
                <input type="checkbox" checked={newItem.lengthwaysOnly || false} onChange={e => setNewItem(p => ({ ...p, lengthwaysOnly: e.target.checked }))} className="w-4 h-4 rounded" />
                <span className="text-xs text-gray-500">Lengthways only</span>
              </div>
            </div>
            <div>
              <label className="block text-xs font-medium text-gray-500 mb-1">Unit Vol</label>
              <div className="text-lg font-bold text-blue-700 mt-1">{fmtVol(calcVolume(newItem))} <span className="text-xs font-normal">cu ft</span></div>
            </div>
          </div>
          <div className="grid grid-cols-6 gap-3">
            <div><label className="block text-xs font-medium text-gray-500 mb-1">Length ft</label><NumInput value={newItem.lengthFt} onChange={v => setNewItem(p => ({ ...p, lengthFt: v }))} className="w-full" /></div>
            <div><label className="block text-xs font-medium text-gray-500 mb-1">Length in</label><NumInput value={newItem.lengthIn} onChange={v => setNewItem(p => ({ ...p, lengthIn: v }))} className="w-full" /></div>
            <div><label className="block text-xs font-medium text-gray-500 mb-1">Width ft</label><NumInput value={newItem.widthFt} onChange={v => setNewItem(p => ({ ...p, widthFt: v }))} className="w-full" /></div>
            <div><label className="block text-xs font-medium text-gray-500 mb-1">Width in</label><NumInput value={newItem.widthIn} onChange={v => setNewItem(p => ({ ...p, widthIn: v }))} className="w-full" /></div>
            <div><label className="block text-xs font-medium text-gray-500 mb-1">Height ft</label><NumInput value={newItem.heightFt} onChange={v => setNewItem(p => ({ ...p, heightFt: v }))} className="w-full" /></div>
            <div><label className="block text-xs font-medium text-gray-500 mb-1">Height in</label><NumInput value={newItem.heightIn} onChange={v => setNewItem(p => ({ ...p, heightIn: v }))} className="w-full" /></div>
          </div>
          <div>
            <label className="block text-xs font-medium text-gray-500 mb-1">Notes</label>
            <input type="text" value={newItem.notes} onChange={e => setNewItem(p => ({ ...p, notes: e.target.value }))} placeholder="Optional notes"
              className="w-full border border-gray-300 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-blue-400" />
          </div>
          <div className="bg-amber-50 border border-amber-200 rounded-lg p-3">
            <label className="block text-xs font-semibold text-amber-800 mb-2">Container (optional) — items packed into a container for transport</label>
            <div className="flex items-center gap-3">
              <select value={newItem.containerId || ""} onChange={e => setNewItem(p => ({ ...p, containerId: e.target.value }))}
                className="border border-gray-300 rounded-lg px-3 py-1.5 text-sm focus:ring-2 focus:ring-amber-400">
                <option value="">No container</option>
                {stock.filter(s => s.id !== newItem.id).map(s => <option key={s.id} value={s.id}>{s.name}</option>)}
              </select>
              {newItem.containerId && (
                <div className="flex items-center gap-2">
                  <span className="text-xs text-gray-500">Qty per container:</span>
                  <NumInput value={newItem.perContainer} onChange={v => setNewItem(p => ({ ...p, perContainer: v }))} className="w-20" />
                </div>
              )}
            </div>
          </div>
          <div className="flex items-center gap-2 pt-1">
            <button onClick={handleAdd} className="bg-blue-600 hover:bg-blue-500 text-white px-4 py-2 rounded-lg text-sm font-medium">Add Item</button>
            <button onClick={() => setShowAddForm(false)} className="bg-gray-200 hover:bg-gray-300 text-gray-700 px-4 py-2 rounded-lg text-sm font-medium">Cancel</button>
          </div>
        </div>
      )}

      {/* Stock table */}
      <div className="bg-white rounded-xl border border-gray-200 overflow-hidden">
        <table className="w-full text-sm">
          <thead>
            <tr className="bg-gray-50 border-b text-xs text-gray-500 uppercase">
              <th className="text-left px-4 py-2.5 font-medium">Name</th>
              <th className="text-left px-3 py-2.5 font-medium">Category</th>
              <th className="text-center px-3 py-2.5 font-medium">Dimensions (L x W x H)</th>
              <th className="text-center px-3 py-2.5 font-medium">Weight/unit</th>
              <th className="text-center px-3 py-2.5 font-medium">Packing</th>
              <th className="text-center px-3 py-2.5 font-medium">Unit Vol</th>
              <th className="text-center px-3 py-2.5 font-medium w-28">Actions</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-gray-100">
            {filtered.map(item => {
              const vol = calcVolume(item);
              const isEditing = editingId === item.id;

              if (isEditing) {
                return (
                  <tr key={item.id} className="bg-blue-50">
                    <td className="px-4 py-2"><input type="text" value={editValues.name || ""} onChange={e => setEditValues(p => ({ ...p, name: e.target.value }))} className="w-full border border-gray-300 rounded px-2 py-1 text-sm focus:ring-2 focus:ring-blue-400" /></td>
                    <td className="px-3 py-2">
                      <select value={editValues.category || ""} onChange={e => setEditValues(p => ({ ...p, category: e.target.value }))} className="border border-gray-300 rounded px-2 py-1 text-sm">
                        {categories.map(c => <option key={c}>{c}</option>)}
                      </select>
                    </td>
                    <td className="px-3 py-2">
                      <div className="flex items-center gap-1 justify-center text-xs">
                        <NumInput value={editValues.lengthFt} onChange={v => setEditValues(p => ({ ...p, lengthFt: v }))} className="w-9" />
                        <span className="text-gray-400">{"'"}</span>
                        <NumInput value={editValues.lengthIn} onChange={v => setEditValues(p => ({ ...p, lengthIn: v }))} className="w-9" />
                        <span className="text-gray-400">x</span>
                        <NumInput value={editValues.widthFt} onChange={v => setEditValues(p => ({ ...p, widthFt: v }))} className="w-9" />
                        <span className="text-gray-400">{"'"}</span>
                        <NumInput value={editValues.widthIn} onChange={v => setEditValues(p => ({ ...p, widthIn: v }))} className="w-9" />
                        <span className="text-gray-400">x</span>
                        <NumInput value={editValues.heightFt} onChange={v => setEditValues(p => ({ ...p, heightFt: v }))} className="w-9" />
                        <span className="text-gray-400">{"'"}</span>
                        <NumInput value={editValues.heightIn} onChange={v => setEditValues(p => ({ ...p, heightIn: v }))} className="w-9" />
                      </div>
                    </td>
                    <td className="px-3 py-2 text-center"><NumInput value={editValues.weightLbs} onChange={v => setEditValues(p => ({ ...p, weightLbs: v }))} className="w-20" /></td>
                    <td className="px-3 py-2 text-center">
                      <div className="flex items-center justify-center gap-1">
                        <input type="checkbox" checked={editValues.stackable || false} onChange={e => setEditValues(p => ({ ...p, stackable: e.target.checked }))} className="w-3.5 h-3.5 rounded" />
                        <span className="text-[10px] text-gray-400">Stack</span>
                        {editValues.stackable && <NumInput value={editValues.stackMax} onChange={v => setEditValues(p => ({ ...p, stackMax: v }))} className="w-12" />}
                      </div>
                      <div className="flex items-center justify-center gap-1 mt-0.5">
                        <input type="checkbox" checked={editValues.lengthwaysOnly || false} onChange={e => setEditValues(p => ({ ...p, lengthwaysOnly: e.target.checked }))} className="w-3.5 h-3.5 rounded" />
                        <span className="text-[10px] text-gray-400">Lengthways</span>
                      </div>
                      <div className="mt-1 border-t border-gray-200 pt-1">
                        <select value={editValues.containerId || ""} onChange={e => setEditValues(p => ({ ...p, containerId: e.target.value }))}
                          className="w-full border border-gray-300 rounded px-1 py-0.5 text-[10px] focus:ring-1 focus:ring-amber-400">
                          <option value="">No container</option>
                          {stock.filter(s => s.id !== editingId).map(s => <option key={s.id} value={s.id}>{s.name}</option>)}
                        </select>
                        {editValues.containerId && (
                          <div className="flex items-center justify-center gap-1 mt-0.5">
                            <span className="text-[10px] text-gray-400">Per:</span>
                            <NumInput value={editValues.perContainer || 0} onChange={v => setEditValues(p => ({ ...p, perContainer: v }))} className="w-12" />
                          </div>
                        )}
                      </div>
                    </td>
                    <td className="px-3 py-2 text-center text-gray-500">{fmtVol(calcVolume(editValues))}</td>
                    <td className="px-3 py-2 text-center">
                      <div className="flex items-center justify-center gap-1">
                        <button onClick={saveEdit} className="text-blue-600 hover:text-blue-800 text-xs font-medium px-2 py-1 rounded bg-blue-100">Save</button>
                        <button onClick={cancelEdit} className="text-gray-500 hover:text-gray-700 text-xs font-medium px-2 py-1 rounded bg-gray-100">Cancel</button>
                      </div>
                    </td>
                  </tr>
                );
              }

              return (
                <tr key={item.id} className="hover:bg-gray-50 transition-colors">
                  <td className="px-4 py-2.5">
                    <div className="font-medium text-gray-900">{item.name}</div>
                    {item.notes && <div className="text-[10px] text-gray-400 mt-0.5">{item.notes}</div>}
                  </td>
                  <td className="px-3 py-2.5"><span className="inline-block bg-gray-100 text-gray-600 rounded-md px-2 py-0.5 text-xs font-medium">{item.category}</span></td>
                  <td className="px-3 py-2.5 text-center text-gray-600 text-xs">{fmtDim(item.lengthFt, item.lengthIn)} x {fmtDim(item.widthFt, item.widthIn)} x {fmtDim(item.heightFt, item.heightIn)}</td>
                  <td className="px-3 py-2.5 text-center text-gray-600">{fmtWeight(item.weightLbs)}</td>
                  <td className="px-3 py-2.5 text-center text-gray-500 text-xs">
                    {item.containerId
                      ? <div className="text-[10px] text-amber-700 font-medium">{item.perContainer} per {(stock.find(s => s.id === item.containerId) || {}).name || "container"}</div>
                      : item.stackable ? "Stack " + (item.stackMax || "-") : "-"}
                    {item.lengthwaysOnly && <div className="text-[10px] text-amber-600 font-medium">Lengthways</div>}
                  </td>
                  <td className="px-3 py-2.5 text-center font-bold">{fmtVol(vol)} cu ft</td>
                  <td className="px-3 py-2.5 text-center">
                    <div className="flex items-center justify-center gap-1">
                      <button onClick={() => startEdit(item)} className="p-1.5 rounded hover:bg-gray-200 text-gray-400 hover:text-gray-600 transition-colors" title="Edit">{Icons.edit}</button>
                      {confirmRemoveId === item.id
                        ? <button onClick={() => { onRemove(item.id); setConfirmRemoveId(null); }} className="px-2 py-1 rounded bg-red-600 text-white text-xs font-medium">Confirm</button>
                        : <button onClick={() => setConfirmRemoveId(item.id)} className="p-1.5 rounded hover:bg-red-100 text-gray-400 hover:text-red-600 transition-colors" title="Remove">{Icons.trash}</button>}
                    </div>
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
        {filtered.length === 0 && (
          <div className="px-4 py-12 text-center text-sm text-gray-400">
            {stock.length === 0 ? "No stock items yet. Click 'Add Stock Item' to define your equipment." : "No items match this filter."}
          </div>
        )}
      </div>
    </div>
  );
}

// ═══════════════════════════════════════════════════════════════════
// JOB BUILDER VIEW
// ═══════════════════════════════════════════════════════════════════
function JobBuilderView({ stock, truckTypes, jobs, setJobs, activeJobId, setActiveJobId }) {

  // Job management
  const createJob = () => {
    const job = { id: genId(), name: "New Job", items: [], trucks: [], createdAt: new Date().toISOString() };
    setJobs(prev => [...prev, job]);
    setActiveJobId(job.id);
  };

  const activeJob = jobs.find(j => j.id === activeJobId);
  const updateJob = (updates) => setJobs(prev => prev.map(j => j.id === activeJobId ? { ...j, ...updates } : j));
  const deleteJob = (id) => {
    setJobs(prev => prev.filter(j => j.id !== id));
    if (activeJobId === id) setActiveJobId(null);
  };

  // Add stock item to job
  const addItemToJob = (stockItem) => {
    if (!activeJob) return;
    const existing = activeJob.items.find(i => i.stockId === stockItem.id);
    if (existing) {
      updateJob({ items: activeJob.items.map(i => i.stockId === stockItem.id ? { ...i, qty: i.qty + 1 } : i) });
    } else {
      updateJob({ items: [...activeJob.items, { stockId: stockItem.id, qty: 1 }] });
    }
  };

  const updateItemQty = (stockId, qty) => {
    if (!activeJob) return;
    if (qty <= 0) {
      updateJob({ items: activeJob.items.filter(i => i.stockId !== stockId) });
    } else {
      updateJob({ items: activeJob.items.map(i => i.stockId === stockId ? { ...i, qty } : i) });
    }
  };

  const removeItemFromJob = (stockId) => {
    if (!activeJob) return;
    updateJob({ items: activeJob.items.filter(i => i.stockId !== stockId) });
  };

  // Calculate totals
  const jobTotals = useMemo(() => {
    if (!activeJob) return { volume: 0, weight: 0, itemCount: 0 };
    let volume = 0, weight = 0, itemCount = 0;
    activeJob.items.forEach(ji => {
      const si = stock.find(s => s.id === ji.stockId);
      if (!si) return;
      volume += calcPackedVolume(si, ji.qty);
      weight += (si.weightLbs || 0) * ji.qty;
      itemCount += ji.qty;
    });
    return { volume, weight, itemCount };
  }, [activeJob, stock]);

  // ── Physical dimension-based packing algorithm ──
  // Packs items by real dimensions: how many across truck width, stacked high, rows deep.
  // Tracks remaining truck LENGTH and GAP SPACES (partial rows) so smaller items
  // can fill unfilled positions within already-allocated rows.
  const calculateTrucks = useCallback(() => {
    if (!activeJob || activeJob.items.length === 0) return;

    // Sort truck types by volume descending (biggest first)
    const sortedTrucks = [...truckTypes].sort((a, b) => calcTruckVolume(b) - calcTruckVolume(a));

    // Build job items sorted by footprint (largest items first)
    // Items with containers get converted: e.g. 300 Bar Legs → 2 Leg Stillages
    const jobItems = activeJob.items.map(ji => {
      const si = stock.find(s => s.id === ji.stockId);
      if (!si) return null;

      // If item has a container, pack the containers instead
      if (si.containerId && si.perContainer > 0) {
        const container = stock.find(s => s.id === si.containerId);
        if (container) {
          const containerQty = Math.ceil(ji.qty / si.perContainer);
          const footprint = dimFt(container.lengthFt, container.lengthIn) * dimFt(container.widthFt, container.widthIn);
          return {
            ...ji,
            stockItem: container,
            qty: containerQty,
            footprint,
            isContainer: true,
            originalName: si.name,
            originalQty: ji.qty,
            containerName: container.name,
            perContainer: si.perContainer,
          };
        }
      }

      const footprint = dimFt(si.lengthFt, si.lengthIn) * dimFt(si.widthFt, si.widthIn);
      return { ...ji, stockItem: si, footprint };
    }).filter(Boolean).sort((a, b) => b.footprint - a.footprint);

    // Each packed truck tracks: truckTypeId, items, usedLength, remainingLength, usedWeight, gaps
    // gaps = [{w, h, d}] — rectangular spaces within used rows where smaller items can fit
    const packedTrucks = [];

    jobItems.forEach(ji => {
      let remaining = ji.qty;
      const si = ji.stockItem;
      const baseName = ji.isContainer ? ji.containerName : si.name;
      // For container items, track how many original items are accounted for
      let remainingOriginal = ji.isContainer ? ji.originalQty : 0;

      // Helper: build a truck item entry with correct per-truck quantities
      const makeTruckItem = (fitted, extra) => {
        const entry = {
          stockId: ji.stockId, name: baseName, qty: fitted,
          volume: calcPackedVolume(si, fitted),
          weight: (si.weightLbs || 0) * fitted,
          across: 0, high: 0, rowsUsed: 0,
          ...extra,
        };
        // For container items, calculate how many original items this batch represents
        if (ji.isContainer) {
          const origInBatch = Math.min(fitted * ji.perContainer, remainingOriginal);
          entry.originalName = ji.originalName;
          entry.originalQty = origInBatch;
          remainingOriginal -= origInBatch;
        }
        return entry;
      };

      // Try to fit into existing trucks: first gaps, then remaining length
      for (const truck of packedTrucks) {
        if (remaining <= 0) break;

        // 1) Try gap spaces first (unfilled positions in partial rows)
        if (truck.gaps && truck.gaps.length > 0) {
          const newGaps = [];
          for (const gap of truck.gaps) {
            if (remaining <= 0) { newGaps.push(gap); continue; }
            const gapResult = packIntoGap(si, remaining, gap);
            if (gapResult.fitted > 0) {
              truck.items.push(makeTruckItem(gapResult.fitted, { inGap: true }));
              truck.usedWeight += (si.weightLbs || 0) * gapResult.fitted;
              truck.usedVolume += calcPackedVolume(si, gapResult.fitted);
              remaining -= gapResult.fitted;
            }
            newGaps.push(...gapResult.remainingGaps);
          }
          truck.gaps = newGaps;
        }

        // 2) Try remaining truck length
        if (remaining <= 0) break;
        const tt = truckTypes.find(t => t.id === truck.truckTypeId);
        if (!tt || truck.remainingLength <= 0) continue;

        const fit = packItemInSpace(si, remaining, tt.widthFt, tt.heightFt, truck.remainingLength);
        if (fit.fitted > 0) {
          truck.items.push(makeTruckItem(fit.fitted, {
            across: fit.across, high: fit.high, rowsUsed: fit.rowsUsed,
          }));
          truck.usedLength += fit.usedLength;
          truck.remainingLength -= fit.usedLength;
          truck.usedWeight += (si.weightLbs || 0) * fit.fitted;
          truck.usedVolume += calcPackedVolume(si, fit.fitted);
          remaining -= fit.fitted;

          // Record gaps from partial last row
          const newGaps = computeRowGaps(fit, si);
          if (newGaps.length > 0) {
            if (!truck.gaps) truck.gaps = [];
            truck.gaps.push(...newGaps);
          }
        }
      }

      // Pack remaining into new trucks
      while (remaining > 0) {
        // Pick truck type: use biggest first, downsize when remaining is small
        let chosenType = sortedTrucks[0];
        const remainingVol = calcPackedVolume(si, remaining);
        for (const tt of sortedTrucks) {
          const cap = calcTruckVolume(tt);
          // Check if item physically fits in this truck at all
          const testFit = packItemInSpace(si, 1, tt.widthFt, tt.heightFt, tt.lengthFt);
          if (testFit.fitted === 0) continue;
          // Use this truck if remaining fills at least 25% or it is a good match
          if (remainingVol >= cap * 0.25 || remaining <= testFit.fitted * 1.2) {
            chosenType = tt;
            break;
          }
        }

        const fit = packItemInSpace(si, remaining, chosenType.widthFt, chosenType.heightFt, chosenType.lengthFt);
        const fitted = Math.min(remaining, fit.fitted);
        if (fitted === 0) {
          // Item physically doesn't fit in any truck — skip to avoid infinite loop
          break;
        }

        // Record gaps from partial last row
        const newGaps = computeRowGaps(fit, si);

        packedTrucks.push({
          id: genId(),
          truckTypeId: chosenType.id,
          label: chosenType.name,
          items: [makeTruckItem(fitted, {
            across: fit.across, high: fit.high, rowsUsed: fit.rowsUsed,
          })],
          usedLength: fit.usedLength,
          remainingLength: chosenType.lengthFt - fit.usedLength,
          usedVolume: calcPackedVolume(si, fitted),
          usedWeight: (si.weightLbs || 0) * fitted,
          gaps: newGaps,
        });
        remaining -= fitted;
      }
    });

    // Re-label trucks with counts
    const typeCount = {};
    packedTrucks.forEach(t => {
      const tt = truckTypes.find(x => x.id === t.truckTypeId);
      const name = tt ? tt.name : "Truck";
      typeCount[name] = (typeCount[name] || 0) + 1;
      t.label = name + " #" + typeCount[name];
    });

    updateJob({ trucks: packedTrucks });
  }, [activeJob, stock, truckTypes, updateJob]);

  // Change truck type on a packed truck (manual override)
  const changeTruckType = (truckId, newTruckTypeId) => {
    if (!activeJob) return;
    const updatedTrucks = activeJob.trucks.map(t => {
      if (t.id !== truckId) return t;
      return { ...t, truckTypeId: newTruckTypeId };
    });
    // Re-label
    const typeCount = {};
    updatedTrucks.forEach(t => {
      const tt = truckTypes.find(x => x.id === t.truckTypeId);
      const name = tt ? tt.name : "Truck";
      typeCount[name] = (typeCount[name] || 0) + 1;
      t.label = name + " #" + typeCount[name];
    });
    updateJob({ trucks: updatedTrucks });
  };

  // Export to Excel
  const exportXLSX = () => {
    if (!activeJob) return;
    const rows = [];
    // Job items
    rows.push({ Section: "JOB ITEMS", Item: "", Qty: "", "Unit Vol (cu ft)": "", "Total Vol (cu ft)": "", "Total Weight (lbs)": "" });
    activeJob.items.forEach(ji => {
      const si = stock.find(s => s.id === ji.stockId);
      if (!si) return;
      const uv = calcVolume(si);
      const tv = calcPackedVolume(si, ji.qty);
      rows.push({ Section: "", Item: si.name, Qty: ji.qty, "Unit Vol (cu ft)": Number(uv.toFixed(2)), "Total Vol (cu ft)": Number(tv.toFixed(1)), "Total Weight (lbs)": (si.weightLbs || 0) * ji.qty });
    });
    rows.push({ Section: "TOTAL", Item: "", Qty: jobTotals.itemCount, "Unit Vol (cu ft)": "", "Total Vol (cu ft)": Number(jobTotals.volume.toFixed(1)), "Total Weight (lbs)": jobTotals.weight });
    rows.push({});

    // Trucks
    if (activeJob.trucks.length > 0) {
      rows.push({ Section: "TRUCK ALLOCATION", Item: "", Qty: "", "Unit Vol (cu ft)": "", "Total Vol (cu ft)": "", "Total Weight (lbs)": "" });
      activeJob.trucks.forEach(truck => {
        const tt = truckTypes.find(t => t.id === truck.truckTypeId);
        const cap = tt ? calcTruckVolume(tt) : 0;
        const pct = cap > 0 ? ((truck.usedVolume / cap) * 100).toFixed(1) + "%" : "";
        rows.push({ Section: truck.label, Item: "", Qty: "", "Unit Vol (cu ft)": "Capacity: " + cap, "Total Vol (cu ft)": Number(truck.usedVolume.toFixed(1)), "Total Weight (lbs)": truck.usedWeight + " / " + (tt?.maxWeightLbs || 0) + " (" + pct + " vol)" });
        truck.items.forEach(item => {
          rows.push({ Section: "", Item: item.name + (item.qty > 1 ? " (x" + item.qty + " stack)" : ""), Qty: item.qty, "Unit Vol (cu ft)": "", "Total Vol (cu ft)": Number(item.volume.toFixed(1)), "Total Weight (lbs)": item.weight });
        });
        rows.push({});
      });
    }

    const ws = XLSX.utils.json_to_sheet(rows);
    ws["!cols"] = [{ wch: 22 }, { wch: 28 }, { wch: 8 }, { wch: 16 }, { wch: 16 }, { wch: 18 }];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, activeJob.name || "Job");
    const wbout = XLSX.write(wb, { bookType: "xlsx", type: "array" });
    const blob = new Blob([wbout], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = (activeJob.name || "Truck Build Pack") + ".xlsx";
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 100);
  };

  // Truck summary string e.g. "1 x Artic Trailer + 1 x 18T Truck"
  const truckSummary = useMemo(() => {
    if (!activeJob || activeJob.trucks.length === 0) return "";
    const counts = {};
    activeJob.trucks.forEach(t => {
      const tt = truckTypes.find(x => x.id === t.truckTypeId);
      const name = tt ? tt.name : "Truck";
      counts[name] = (counts[name] || 0) + 1;
    });
    return Object.entries(counts).map(([name, count]) => count + " x " + name).join(" + ");
  }, [activeJob, truckTypes]);

  if (!activeJobId || !activeJob) {
    return (
      <div className="space-y-5">
        <div className="bg-gradient-to-r from-emerald-600 to-teal-700 rounded-xl p-5 text-white flex items-center justify-between">
          <div>
            <h2 className="text-lg font-bold">Job Builder</h2>
            <p className="text-sm text-emerald-200 mt-1">Create a job, pick items from your stock, and calculate truck requirements.</p>
          </div>
          <button onClick={createJob} className="flex items-center gap-2 bg-white/20 hover:bg-white/30 text-white px-5 py-2.5 rounded-lg text-sm font-semibold transition-all backdrop-blur">
            {Icons.plus} New Job
          </button>
        </div>

        {/* Job list */}
        {jobs.length > 0 ? (
          <div className="grid grid-cols-2 gap-4">
            {jobs.map(job => {
              const itemCount = job.items.reduce((s, i) => s + i.qty, 0);
              return (
                <div key={job.id} className="bg-white rounded-xl border border-gray-200 p-5 hover:shadow-md transition-shadow cursor-pointer" onClick={() => setActiveJobId(job.id)}>
                  <div className="flex items-center justify-between mb-2">
                    <h3 className="font-semibold text-gray-900">{job.name}</h3>
                    <button onClick={e => { e.stopPropagation(); deleteJob(job.id); }} className="p-1 rounded hover:bg-red-100 text-gray-400 hover:text-red-600">{Icons.trash}</button>
                  </div>
                  <div className="text-sm text-gray-500">{itemCount} items &bull; {job.trucks.length} truck{job.trucks.length !== 1 ? "s" : ""}</div>
                </div>
              );
            })}
          </div>
        ) : (
          <div className="bg-white rounded-xl border border-gray-200 flex flex-col items-center justify-center py-16">
            <div className="text-gray-300 mb-3">{Icons.clipboard}</div>
            <h3 className="text-base font-semibold text-gray-400 mb-1">No jobs yet</h3>
            <p className="text-sm text-gray-400">Create a new job to start building truck packs</p>
          </div>
        )}
      </div>
    );
  }

  return (
    <div className="space-y-5">
      {/* Job header */}
      <div className="bg-gradient-to-r from-emerald-600 to-teal-700 rounded-xl p-5 text-white">
        <div className="flex items-center justify-between">
          <div className="flex items-center gap-3">
            <button onClick={() => setActiveJobId(null)} className="text-emerald-200 hover:text-white transition-colors text-sm">&larr; All Jobs</button>
            <input type="text" value={activeJob.name} onChange={e => updateJob({ name: e.target.value })}
              className="bg-white/10 border border-white/20 rounded-lg px-3 py-1.5 text-white text-lg font-bold focus:outline-none focus:ring-2 focus:ring-white/50 placeholder-white/50" />
          </div>
          <div className="flex items-center gap-2">
            {activeJob.trucks.length > 0 && (
              <button onClick={exportXLSX} className="flex items-center gap-2 bg-white/20 hover:bg-white/30 text-white px-4 py-2 rounded-lg text-sm font-medium backdrop-blur">
                {Icons.download} Export Excel
              </button>
            )}
          </div>
        </div>
      </div>

      {/* Summary cards */}
      <div className="grid grid-cols-4 gap-4">
        <div className="bg-white rounded-xl border border-gray-200 px-5 py-4">
          <div className="text-xs text-gray-500 uppercase font-medium">Total Items</div>
          <div className="text-2xl font-bold mt-1">{jobTotals.itemCount}</div>
        </div>
        <div className="bg-white rounded-xl border border-gray-200 px-5 py-4">
          <div className="text-xs text-gray-500 uppercase font-medium">Total Volume</div>
          <div className="text-2xl font-bold mt-1">{fmtVol(jobTotals.volume)} <span className="text-sm font-normal text-gray-400">cu ft</span></div>
        </div>
        <div className="bg-white rounded-xl border border-gray-200 px-5 py-4">
          <div className="text-xs text-gray-500 uppercase font-medium">Total Weight</div>
          <div className="text-2xl font-bold mt-1">{jobTotals.weight.toLocaleString()} <span className="text-sm font-normal text-gray-400">lbs</span></div>
        </div>
        <div className="bg-white rounded-xl border border-gray-200 px-5 py-4">
          <div className="text-xs text-gray-500 uppercase font-medium">Trucks Needed</div>
          <div className="text-2xl font-bold mt-1">{activeJob.trucks.length}</div>
        </div>
      </div>

      {/* Truck result banner */}
      {truckSummary && (
        <div className="bg-emerald-50 border border-emerald-200 rounded-xl px-5 py-4 flex items-center justify-between">
          <div>
            <div className="text-xs text-emerald-600 uppercase font-medium mb-1">Truck Requirement</div>
            <div className="text-lg font-bold text-emerald-900">{truckSummary}</div>
          </div>
          <button onClick={calculateTrucks} className="flex items-center gap-2 bg-emerald-600 hover:bg-emerald-500 text-white px-4 py-2 rounded-lg text-sm font-medium transition-all">
            {Icons.zap} Recalculate
          </button>
        </div>
      )}

      {/* Two columns: pick from stock + job items */}
      <div className="grid grid-cols-2 gap-5">
        {/* Left: Pick from stock */}
        <div>
          <h3 className="text-sm font-semibold text-gray-700 mb-3">Pick from Stock</h3>
          <div className="bg-white rounded-xl border border-gray-200 overflow-hidden max-h-[400px] overflow-y-auto">
            {stock.length === 0 ? (
              <div className="p-8 text-center text-sm text-gray-400">Add items in Stock Library first</div>
            ) : (
              <div className="divide-y divide-gray-100">
                {stock.map(si => {
                  const inJob = activeJob.items.find(i => i.stockId === si.id);
                  return (
                    <div key={si.id} className="px-4 py-2.5 flex items-center justify-between hover:bg-gray-50">
                      <div>
                        <div className="text-sm font-medium text-gray-900">{si.name}</div>
                        <div className="text-[10px] text-gray-400">{fmtDim(si.lengthFt, si.lengthIn)} x {fmtDim(si.widthFt, si.widthIn)} x {fmtDim(si.heightFt, si.heightIn)} &bull; {fmtVol(calcVolume(si))} cu ft</div>
                      </div>
                      <div className="flex items-center gap-2">
                        {inJob && <span className="bg-emerald-100 text-emerald-700 text-xs font-bold px-2 py-0.5 rounded">{inJob.qty} in job</span>}
                        <button onClick={() => addItemToJob(si)} className="bg-emerald-600 hover:bg-emerald-500 text-white px-3 py-1.5 rounded-lg text-xs font-medium transition-all">+ Add</button>
                      </div>
                    </div>
                  );
                })}
              </div>
            )}
          </div>
        </div>

        {/* Right: Job items with qty controls */}
        <div>
          <h3 className="text-sm font-semibold text-gray-700 mb-3">Job Items</h3>
          <div className="bg-white rounded-xl border border-gray-200 overflow-hidden">
            {activeJob.items.length === 0 ? (
              <div className="p-8 text-center text-sm text-gray-400">Pick items from stock to add to this job</div>
            ) : (
              <div className="divide-y divide-gray-100">
                {activeJob.items.map(ji => {
                  const si = stock.find(s => s.id === ji.stockId);
                  if (!si) return null;
                  const totalVol = calcPackedVolume(si, ji.qty);
                  const hasContainer = si.containerId && si.perContainer > 0;
                  const container = hasContainer ? stock.find(s => s.id === si.containerId) : null;
                  const containerQty = hasContainer ? Math.ceil(ji.qty / si.perContainer) : 0;
                  return (
                    <div key={ji.stockId} className="px-4 py-2.5 flex items-center justify-between hover:bg-gray-50">
                      <div className="flex-1 min-w-0">
                        <div className="text-sm font-medium text-gray-900">{si.name}</div>
                        {hasContainer && container
                          ? <div className="text-[10px] text-amber-600 font-medium">{ji.qty} {si.name} &rarr; {containerQty} x {container.name}</div>
                          : <div className="text-[10px] text-gray-400">{fmtVol(totalVol)} cu ft &bull; {((si.weightLbs || 0) * ji.qty).toLocaleString()} lbs</div>}
                      </div>
                      <div className="flex items-center gap-2">
                        <button onClick={() => updateItemQty(ji.stockId, ji.qty - 1)} className="w-7 h-7 rounded bg-gray-100 hover:bg-gray-200 text-gray-600 flex items-center justify-center text-lg font-bold">-</button>
                        <input type="number" min={1} value={ji.qty} onChange={e => updateItemQty(ji.stockId, Number(e.target.value) || 1)} onWheel={e => e.target.blur()}
                          className="no-spinner w-16 text-center border border-gray-300 rounded-lg py-1 text-sm font-bold focus:outline-none focus:ring-2 focus:ring-emerald-400" />
                        <button onClick={() => updateItemQty(ji.stockId, ji.qty + 1)} className="w-7 h-7 rounded bg-gray-100 hover:bg-gray-200 text-gray-600 flex items-center justify-center text-lg font-bold">+</button>
                        <button onClick={() => removeItemFromJob(ji.stockId)} className="p-1 rounded hover:bg-red-100 text-gray-400 hover:text-red-600">{Icons.trash}</button>
                      </div>
                    </div>
                  );
                })}
              </div>
            )}
          </div>

          {/* Calculate button */}
          {activeJob.items.length > 0 && (
            <button onClick={calculateTrucks} className="w-full mt-3 flex items-center justify-center gap-2 bg-emerald-600 hover:bg-emerald-500 text-white px-5 py-3 rounded-xl text-sm font-semibold transition-all shadow-lg shadow-emerald-500/20">
              {Icons.zap} Calculate Trucks
            </button>
          )}
        </div>
      </div>

      {/* Truck breakdown */}
      {activeJob.trucks.length > 0 && (
        <div className="space-y-4">
          <h3 className="text-sm font-semibold text-gray-700">Truck Breakdown</h3>
          {activeJob.trucks.map(truck => {
            const truckType = truckTypes.find(t => t.id === truck.truckTypeId);
            const truckLen = truckType ? truckType.lengthFt : 0;
            const capacity = truckType ? calcTruckVolume(truckType) : 1;
            const lengthPct = truckLen > 0 ? ((truck.usedLength || 0) / truckLen) * 100 : 0;
            const remainLen = truck.remainingLength || 0;
            const weightLimit = truckType?.maxWeightLbs || 0;
            const overWeight = weightLimit > 0 && truck.usedWeight > weightLimit;
            const overLength = lengthPct > 100;
            const barColor = (overLength || lengthPct > 95) ? "bg-red-500" : lengthPct > 75 ? "bg-amber-500" : "bg-emerald-500";

            return (
              <div key={truck.id} className={"bg-white rounded-xl border overflow-hidden " + (overLength ? "border-red-300" : "border-gray-200")}>
                <div className="px-5 py-3 bg-gray-50 border-b flex items-center justify-between">
                  <div className="flex items-center gap-3">
                    <div className="text-blue-600">{Icons.truck}</div>
                    <div>
                      <select value={truck.truckTypeId} onChange={e => changeTruckType(truck.id, e.target.value)}
                        className="font-semibold text-gray-900 text-sm bg-transparent border border-gray-300 rounded-lg px-2 py-1 cursor-pointer focus:outline-none focus:ring-2 focus:ring-blue-400 hover:border-blue-400 transition-colors">
                        {truckTypes.map(tt => (
                          <option key={tt.id} value={tt.id}>{tt.name} ({tt.lengthFt}ft x {tt.widthFt}ft x {tt.heightFt}ft)</option>
                        ))}
                      </select>
                      <div className="text-xs text-gray-400 mt-0.5">{truckLen}ft long x {truckType?.widthFt}ft wide x {truckType?.heightFt}ft high</div>
                    </div>
                  </div>
                  <div className="flex items-center gap-4">
                    {overWeight && <span className="bg-red-100 text-red-700 text-xs font-bold px-2 py-1 rounded">OVERWEIGHT</span>}
                    {overLength && <span className="bg-red-100 text-red-700 text-xs font-bold px-2 py-1 rounded">OVER LENGTH</span>}
                    <div className="text-right">
                      <div className="text-sm font-bold">{(truck.usedLength || 0).toFixed(1)}ft / {truckLen}ft used</div>
                      <div className="text-xs text-gray-400">{truck.usedWeight.toLocaleString()} / {weightLimit.toLocaleString()} lbs</div>
                    </div>
                    <div className="w-28">
                      <div className="flex items-center justify-between text-xs font-bold mb-1">
                        <span>{Math.min(lengthPct, 100).toFixed(0)}% length</span>
                      </div>
                      <div className="h-2.5 bg-gray-200 rounded-full overflow-hidden">
                        <div className={"h-full rounded-full transition-all " + barColor} style={{ width: Math.min(lengthPct, 100) + "%" }} />
                      </div>
                    </div>
                  </div>
                </div>
                <div className="divide-y divide-gray-100">
                  {truck.items.map((item, idx) => (
                    <div key={item.stockId + "-" + idx} className="px-5 py-2.5 flex items-center justify-between hover:bg-gray-50">
                      <div>
                        <span className="text-sm font-medium text-gray-900">{item.qty} x {item.name}</span>
                        {item.originalName && (
                          <span className="text-[10px] text-amber-600 font-medium ml-2">({item.originalQty} x {item.originalName})</span>
                        )}
                        {item.inGap
                          ? <span className="text-[10px] text-blue-500 ml-2">(packed in gap space)</span>
                          : item.across > 0 && (
                          <span className="text-[10px] text-gray-400 ml-2">({item.across} wide x {item.high} high x {item.rowsUsed} deep)</span>
                        )}
                      </div>
                      <div className="flex items-center gap-3 text-xs text-gray-400">
                        <span>{item.weight.toLocaleString()} lbs</span>
                      </div>
                    </div>
                  ))}
                  {remainLen > 0.5 && (
                    <div className="px-5 py-2 bg-blue-50 text-blue-700 text-xs font-medium">
                      Remaining space: {remainLen.toFixed(1)}ft x {truckType?.widthFt}ft x {truckType?.heightFt}ft ({fmtVol(remainLen * (truckType?.widthFt || 0) * (truckType?.heightFt || 0))} cu ft)
                    </div>
                  )}
                </div>
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}

// ═══════════════════════════════════════════════════════════════════
// TRUCK TYPES VIEW
// ═══════════════════════════════════════════════════════════════════
function TruckTypesView({ truckTypes, onAdd, onUpdate, onRemove }) {
  const [showAddForm, setShowAddForm] = useState(false);
  const [newTruck, setNewTruck] = useState({ name: "", lengthFt: 0, widthFt: 0, heightFt: 0, maxWeightLbs: 0 });
  const [confirmRemoveId, setConfirmRemoveId] = useState(null);
  const [editingId, setEditingId] = useState(null);
  const [editValues, setEditValues] = useState({});

  const handleAdd = () => {
    if (!newTruck.name.trim()) return;
    onAdd({ ...newTruck, id: genId(), isCustom: true });
    setNewTruck({ name: "", lengthFt: 0, widthFt: 0, heightFt: 0, maxWeightLbs: 0 });
    setShowAddForm(false);
  };

  const startEdit = (t) => { setEditingId(t.id); setEditValues({ name: t.name, lengthFt: t.lengthFt, widthFt: t.widthFt, heightFt: t.heightFt, maxWeightLbs: t.maxWeightLbs }); };
  const saveEdit = () => { if (editingId && editValues.name) { onUpdate(editingId, editValues); setEditingId(null); } };
  const cancelEdit = () => { setEditingId(null); setEditValues({}); };

  return (
    <div className="space-y-5">
      <div className="bg-gradient-to-r from-slate-600 to-slate-800 rounded-xl p-5 text-white flex items-center justify-between">
        <div>
          <h2 className="text-lg font-bold">Truck Fleet</h2>
          <p className="text-sm text-slate-300 mt-1">{truckTypes.length} truck types available for job calculations.</p>
        </div>
        <button onClick={() => setShowAddForm(true)} className="flex items-center gap-2 bg-white/20 hover:bg-white/30 text-white px-4 py-2 rounded-lg text-sm font-medium backdrop-blur">
          {Icons.plus} Add Custom Truck
        </button>
      </div>

      {showAddForm && (
        <div className="bg-blue-50 border border-blue-200 rounded-xl p-5 space-y-3">
          <h4 className="font-semibold text-sm text-blue-900">New Custom Truck</h4>
          <div className="grid grid-cols-5 gap-3">
            <div className="col-span-2">
              <label className="block text-xs font-medium text-gray-500 mb-1">Truck Name</label>
              <input type="text" value={newTruck.name} onChange={e => setNewTruck(p => ({ ...p, name: e.target.value }))} placeholder="e.g. 18ft Box" className="w-full border border-gray-300 rounded-lg px-3 py-2 text-sm focus:ring-2 focus:ring-blue-400" />
            </div>
            <div><label className="block text-xs font-medium text-gray-500 mb-1">Length (ft)</label><NumInput value={newTruck.lengthFt} onChange={v => setNewTruck(p => ({ ...p, lengthFt: v }))} className="w-full" /></div>
            <div><label className="block text-xs font-medium text-gray-500 mb-1">Width (ft)</label><NumInput value={newTruck.widthFt} onChange={v => setNewTruck(p => ({ ...p, widthFt: v }))} className="w-full" /></div>
            <div><label className="block text-xs font-medium text-gray-500 mb-1">Height (ft)</label><NumInput value={newTruck.heightFt} onChange={v => setNewTruck(p => ({ ...p, heightFt: v }))} className="w-full" /></div>
          </div>
          <div>
            <label className="block text-xs font-medium text-gray-500 mb-1">Max Weight (lbs)</label>
            <NumInput value={newTruck.maxWeightLbs} onChange={v => setNewTruck(p => ({ ...p, maxWeightLbs: v }))} className="w-40" />
          </div>
          <div className="flex gap-2">
            <button onClick={handleAdd} className="bg-blue-600 hover:bg-blue-500 text-white px-4 py-2 rounded-lg text-sm font-medium">Add Truck</button>
            <button onClick={() => setShowAddForm(false)} className="bg-gray-200 hover:bg-gray-300 text-gray-700 px-4 py-2 rounded-lg text-sm font-medium">Cancel</button>
          </div>
        </div>
      )}

      <div className="grid grid-cols-2 gap-4">
        {truckTypes.map(t => {
          const vol = calcTruckVolume(t);
          const isEditing = editingId === t.id;

          if (isEditing) {
            return (
              <div key={t.id} className="bg-blue-50 rounded-xl border border-blue-300 p-5">
                <div className="flex items-center gap-3 mb-4">
                  <div className="w-10 h-10 rounded-xl bg-blue-200 flex items-center justify-center text-blue-600">{Icons.truck}</div>
                  <div className="flex-1">
                    <label className="block text-[10px] font-medium text-gray-500 mb-0.5">Truck Name</label>
                    <input type="text" value={editValues.name || ""} onChange={e => setEditValues(p => ({ ...p, name: e.target.value }))}
                      className="w-full border border-gray-300 rounded-lg px-3 py-1.5 text-sm font-semibold focus:outline-none focus:ring-2 focus:ring-blue-400" />
                  </div>
                </div>
                <div className="grid grid-cols-4 gap-3 text-center">
                  <div>
                    <div className="text-[10px] text-gray-400 uppercase mb-1">Length (ft)</div>
                    <NumInput value={editValues.lengthFt} onChange={v => setEditValues(p => ({ ...p, lengthFt: v }))} className="w-full text-center" />
                  </div>
                  <div>
                    <div className="text-[10px] text-gray-400 uppercase mb-1">Width (ft)</div>
                    <NumInput value={editValues.widthFt} onChange={v => setEditValues(p => ({ ...p, widthFt: v }))} className="w-full text-center" />
                  </div>
                  <div>
                    <div className="text-[10px] text-gray-400 uppercase mb-1">Height (ft)</div>
                    <NumInput value={editValues.heightFt} onChange={v => setEditValues(p => ({ ...p, heightFt: v }))} className="w-full text-center" />
                  </div>
                  <div>
                    <div className="text-[10px] text-gray-400 uppercase mb-1">Max Weight</div>
                    <NumInput value={editValues.maxWeightLbs} onChange={v => setEditValues(p => ({ ...p, maxWeightLbs: v }))} className="w-full text-center" />
                  </div>
                </div>
                <div className="flex items-center justify-between mt-4">
                  <div className="text-xs text-gray-400">Volume: {(editValues.lengthFt * editValues.widthFt * editValues.heightFt).toLocaleString()} cu ft</div>
                  <div className="flex gap-2">
                    <button onClick={saveEdit} className="bg-blue-600 hover:bg-blue-500 text-white px-4 py-1.5 rounded-lg text-xs font-medium">Save</button>
                    <button onClick={cancelEdit} className="bg-gray-200 hover:bg-gray-300 text-gray-700 px-4 py-1.5 rounded-lg text-xs font-medium">Cancel</button>
                  </div>
                </div>
              </div>
            );
          }

          return (
            <div key={t.id} className="bg-white rounded-xl border border-gray-200 p-5 relative group">
              <div className="flex items-center justify-between mb-3">
                <div className="flex items-center gap-3">
                  <div className="w-10 h-10 rounded-xl bg-blue-100 flex items-center justify-center text-blue-600">{Icons.truck}</div>
                  <div>
                    <h4 className="font-semibold text-gray-900 text-sm">{t.name}</h4>
                    {t.isCustom && <span className="text-[10px] bg-amber-100 text-amber-700 rounded px-1.5 py-0.5 font-medium">Custom</span>}
                  </div>
                </div>
                <div className="flex items-center gap-1">
                  <button onClick={() => startEdit(t)} className="opacity-0 group-hover:opacity-100 p-1.5 rounded hover:bg-blue-100 text-gray-400 hover:text-blue-600 transition-all" title="Edit">{Icons.edit}</button>
                  {confirmRemoveId === t.id
                    ? <button onClick={() => { onRemove(t.id); setConfirmRemoveId(null); }} className="px-3 py-1 rounded bg-red-600 text-white text-xs font-medium">Confirm Delete</button>
                    : <button onClick={() => setConfirmRemoveId(t.id)} className="opacity-0 group-hover:opacity-100 p-1.5 rounded hover:bg-red-100 text-gray-400 hover:text-red-600 transition-all" title="Remove">{Icons.trash}</button>}
                </div>
              </div>
              <div className="grid grid-cols-4 gap-3 text-center">
                <div><div className="text-[10px] text-gray-400 uppercase">Length</div><div className="text-sm font-bold">{t.lengthFt}ft</div></div>
                <div><div className="text-[10px] text-gray-400 uppercase">Width</div><div className="text-sm font-bold">{t.widthFt}ft</div></div>
                <div><div className="text-[10px] text-gray-400 uppercase">Height</div><div className="text-sm font-bold">{t.heightFt}ft</div></div>
                <div><div className="text-[10px] text-gray-400 uppercase">Volume</div><div className="text-sm font-bold">{vol.toLocaleString()} cu ft</div></div>
              </div>
              <div className="mt-2 text-center text-xs text-gray-400">Max weight: {t.maxWeightLbs.toLocaleString()} lbs</div>
            </div>
          );
        })}
      </div>
    </div>
  );
}

// ═══════════════════════════════════════════════════════════════════
// MAIN APP
// ═══════════════════════════════════════════════════════════════════
export default function App() {
  const [activeView, setActiveView] = useState("jobBuilder");
  const [sidebarOpen, setSidebarOpen] = useState(true);

  const saved = useMemo(() => loadData(), []);

  const [projectName, setProjectName] = useState(saved?.projectName || "Truck Build Pack");
  const [stock, setStock] = useState(saved?.stock || DEFAULT_STOCK);
  const [truckTypes, setTruckTypes] = useState(saved?.truckTypes || DEFAULT_TRUCK_TYPES);
  const [jobs, setJobs] = useState(saved?.jobs || []);
  const [activeJobId, setActiveJobId] = useState(saved?.activeJobId || null);
  const [customCategories, setCustomCategories] = useState(saved?.customCategories || []);

  const categories = useMemo(() => [...DEFAULT_CATEGORIES, ...customCategories], [customCategories]);

  // Auto-save
  useEffect(() => {
    const data = { projectName, stock, truckTypes, jobs, activeJobId, customCategories, _lastSaved: new Date().toISOString() };
    saveData(data);
  }, [projectName, stock, truckTypes, jobs, activeJobId, customCategories]);

  // Stock handlers
  const handleAddStock = useCallback((item) => setStock(prev => [...prev, item]), []);
  const handleUpdateStock = useCallback((id, updates) => setStock(prev => prev.map(e => e.id === id ? { ...e, ...updates } : e)), []);
  const handleRemoveStock = useCallback((id) => setStock(prev => prev.filter(e => e.id !== id)), []);

  // Truck type handlers
  const handleAddTruckType = useCallback((t) => setTruckTypes(prev => [...prev, t]), []);
  const handleUpdateTruckType = useCallback((id, updates) => setTruckTypes(prev => prev.map(t => t.id === id ? { ...t, ...updates } : t)), []);
  const handleRemoveTruckType = useCallback((id) => setTruckTypes(prev => prev.filter(t => t.id !== id)), []);

  const navItems = [
    { key: "jobBuilder", label: "Job Builder", icon: Icons.clipboard },
    { key: "stock", label: "Stock Library", icon: Icons.warehouse },
    { key: "truckTypes", label: "Truck Fleet", icon: Icons.truck },
  ];

  return (
    <div className="flex h-screen bg-gray-50 text-gray-900 font-sans">
      <NoSpinnerStyle />
      {/* Sidebar */}
      <aside className={"bg-slate-900 text-white flex flex-col transition-all duration-200 flex-shrink-0 " + (sidebarOpen ? "w-56" : "w-16")}>
        <div className="p-4 border-b border-slate-700/50">
          <button onClick={() => setSidebarOpen(p => !p)} className="w-full flex items-center gap-3">
            <div className="w-9 h-9 rounded-xl bg-gradient-to-br from-amber-400 to-orange-600 flex items-center justify-center font-bold text-sm text-white shadow-lg shadow-orange-500/20 flex-shrink-0">TB</div>
            {sidebarOpen && <div className="text-left min-w-0"><div className="text-sm font-bold truncate">Truck Build Pack</div><div className="text-[10px] text-slate-400 truncate">{stock.length} stock items &bull; {jobs.length} jobs</div></div>}
          </button>
        </div>
        <nav className="flex-1 py-2 overflow-y-auto">
          {navItems.map(item => (
            <button key={item.key} onClick={() => setActiveView(item.key)}
              className={"w-full flex items-center gap-3 px-4 py-2.5 text-sm transition-all " + (activeView === item.key ? "bg-slate-700/50 text-white font-medium border-r-2 border-amber-400" : "text-slate-400 hover:text-white hover:bg-slate-800/30")}>
              <span className="flex-shrink-0">{item.icon}</span>
              {sidebarOpen && <span className="truncate">{item.label}</span>}
            </button>
          ))}
        </nav>
      </aside>

      {/* Main content */}
      <main className="flex-1 flex flex-col overflow-hidden">
        <header className="bg-white border-b border-gray-200 px-6 py-3 flex items-center justify-between flex-shrink-0">
          <input type="text" value={projectName} onChange={e => setProjectName(e.target.value)}
            className="text-lg font-bold bg-transparent border-none focus:outline-none focus:ring-0 text-gray-900 w-auto min-w-[200px]" />
          <div className="flex items-center gap-3 text-xs text-gray-400">
            <span>{stock.length} stock items</span>
            <span>&bull;</span>
            <span>{jobs.length} jobs</span>
          </div>
        </header>

        <div className="flex-1 overflow-y-auto p-6">
          {activeView === "stock" && (
            <StockLibraryView stock={stock} onAdd={handleAddStock} onUpdate={handleUpdateStock} onRemove={handleRemoveStock} categories={categories} />
          )}
          {activeView === "jobBuilder" && (
            <JobBuilderView stock={stock} truckTypes={truckTypes} jobs={jobs} setJobs={setJobs} activeJobId={activeJobId} setActiveJobId={setActiveJobId} />
          )}
          {activeView === "truckTypes" && (
            <TruckTypesView truckTypes={truckTypes} onAdd={handleAddTruckType} onUpdate={handleUpdateTruckType} onRemove={handleRemoveTruckType} />
          )}
        </div>
      </main>
    </div>
  );
}
