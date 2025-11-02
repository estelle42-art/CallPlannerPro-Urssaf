
/* CallPlanner PRO (lite) - Express API */
const express = require('express');
const cors = require('cors');
const helmet = require('helmet');
const rateLimit = require('express-rate-limit');
const cookieParser = require('cookie-parser');
const multer = require('multer');
const XLSX = require('xlsx');
const dayjs = require('dayjs');
const path = require('path');
const fs = require('fs');

const app = express();
const upload = multer({ storage: multer.memoryStorage() });

app.use(cors());
app.use(helmet());
app.use(express.json({limit:"2mb"}));
app.use(cookieParser());
app.use(express.static(path.join(__dirname, "..", "public")));

const limiter = rateLimit({ windowMs: 60*1000, max: 200 });
app.use(limiter);

/* ---------------- In-memory store (DEMO) ---------------- */
const db = {
  units: {},        // unitId -> { name, collaborators: [ {id,name} ], planning: { rows }, needs, wishes }
  changeRequests: [], // { id, unitId, date, slot, fromAgent, toAgent, status }
  telRequests: []     // { id, unitId, date, slot, agent, status }
};

function uid(prefix="id"){
  return prefix+"_"+Math.random().toString(36).slice(2,9);
}

/* --------- Helpers: parse/import/export Excel/CSV --------- */
function parseWorkbook(buffer){
  const wb = XLSX.read(buffer, {type:'buffer'});
  const sheetName = wb.SheetNames[0];
  const ws = wb.Sheets[sheetName];
  const json = XLSX.utils.sheet_to_json(ws, {header:1, defval:""});
  return json; // array of rows
}

function exportPlanningToXlsx(planning){
  // planning rows: Array<Array<string>>
  const ws = XLSX.utils.aoa_to_sheet(planning);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Planning");
  return XLSX.write(wb, {type:'buffer', bookType:'xlsx'});
}

/* ---- Sample format (CSV template) ----
Columns expected minimal:
Date | Jour | Collaborateur | Slot | Canal | Statut | Commentaire
Slot ∈ [T1,T2,T3,T4,T5]
Canal ∈ [TEL, CHAT, ABSENCE, REUNION, FORMATION]
Statut libre
*/
function normalizeRows(rows){
  // Ensure header exists, otherwise add it
  const header = ["Date","Jour","Collaborateur","Slot","Canal","Statut","Commentaire"];
  // If first row lacks Date header, prepend header
  const hasHeader = Array.isArray(rows[0]) && (rows[0][0]||"").toString().toLowerCase().includes("date");
  if(!hasHeader){
    rows = [header, ...rows];
  }
  // fill missing columns
  rows = rows.map(r => {
    const a = new Array(7).fill("");
    for(let i=0;i<Math.min(r.length,7);i++){ a[i]=r[i]; }
    return a;
  });
  return rows;
}

function planningToAssignments(rows){
  // Build map: date -> slot -> array of items
  const map = {};
  const header = rows[0];
  const idx = {
    date: header.indexOf("Date"),
    jour: header.indexOf("Jour"),
    collab: header.indexOf("Collaborateur"),
    slot: header.indexOf("Slot"),
    canal: header.indexOf("Canal"),
    statut: header.indexOf("Statut"),
    comment: header.indexOf("Commentaire"),
  };
  for(let i=1;i<rows.length;i++){
    const r = rows[i];
    const date = r[idx.date];
    const slot = r[idx.slot];
    const canal = (r[idx.canal]||"").toUpperCase();
    if(!date || !slot) continue;
    map[date] = map[date] || {};
    map[date][slot] = map[date][slot] || [];
    map[date][slot].push({
      collab: r[idx.collab] || "",
      canal,
      raw: r
    });
  }
  return map;
}

/* -------------- API endpoints -------------- */

// Create unit
app.post('/api/unit', (req,res)=>{
  const { name, collaborators=[] } = req.body;
  const unitId = uid("unit");
  const cols = collaborators.map(c => ({ id: uid("agent"), name: c }));
  db.units[unitId] = {
    name, collaborators: cols,
    planning: null,
    needs: {}, // date -> slot -> needed count TEL
    wishes: {} // agentName -> array of { dayOfWeek, slot, prefer: true/false }
  };
  res.json({ unitId, name, collaborators: cols });
});


// Get unit info (name + collaborators count/list)
app.get('/api/unit/:unitId', (req,res)=>{
  const { unitId } = req.params;
  const unit = db.units[unitId];
  if(!unit) return res.status(404).json({error:"unit not found"});
  res.json({ name: unit.name, collaborators: unit.collaborators });
});

// Add collaborators
app.post('/api/unit/:unitId/collaborators', (req,res)=>{
  const { unitId } = req.params;
  const { collaborators=[] } = req.body;
  if(!db.units[unitId]) return res.status(404).json({error:"unit not found"});
  const added = collaborators.map(c => ({ id: uid("agent"), name: c }));
  db.units[unitId].collaborators.push(...added);
  res.json({ ok:true, added });
});

// Upload planning Excel/CSV
app.post('/api/unit/:unitId/import', upload.single('file'), (req,res)=>{
  const { unitId } = req.params;
  if(!db.units[unitId]) return res.status(404).json({error:"unit not found"});
  if(!req.file) return res.status(400).json({error:"file missing"});
  try{
    const rows = parseWorkbook(req.file.buffer);
    const norm = normalizeRows(rows);
    db.units[unitId].planning = norm;
    return res.json({ ok:true, rows: norm.length });
  }catch(e){
    return res.status(400).json({ error: e.message });
  }
});

// Set needs: { date, slot, tel }
app.post('/api/unit/:unitId/needs', (req,res)=>{
  const { unitId } = req.params;
  const { items=[] } = req.body; // [{date, slot, tel}]
  if(!db.units[unitId]) return res.status(404).json({error:"unit not found"});
  items.forEach(it=>{
    const { date, slot, tel } = it;
    db.units[unitId].needs[date] = db.units[unitId].needs[date] || {};
    db.units[unitId].needs[date][slot] = Number(tel||0);
  });
  res.json({ ok:true });
});

// Set wishes: { agentName, dayOfWeek (1=Mon..7=Sun), slot, prefer:true/false }
app.post('/api/unit/:unitId/wishes', (req,res)=>{
  const { unitId } = req.params;
  const { items=[] } = req.body;
  if(!db.units[unitId]) return res.status(404).json({error:"unit not found"});
  items.forEach(it=>{
    const key = it.agentName;
    db.units[unitId].wishes[key] = db.units[unitId].wishes[key] || [];
    db.units[unitId].wishes[key].push({
      dayOfWeek: Number(it.dayOfWeek),
      slot: it.slot,
      prefer: !!it.prefer
    });
  });
  res.json({ ok:true });
});

// Auto schedule
app.post('/api/unit/:unitId/auto_schedule', (req,res)=>{
  const { unitId } = req.params;
  const unit = db.units[unitId];
  if(!unit || !unit.planning) return res.status(400).json({error:"planning not imported"});

  const rows = unit.planning.map(r => r.slice()); // clone
  const header = rows[0];
  const idx = {
    date: header.indexOf("Date"),
    jour: header.indexOf("Jour"),
    collab: header.indexOf("Collaborateur"),
    slot: header.indexOf("Slot"),
    canal: header.indexOf("Canal"),
    statut: header.indexOf("Statut"),
    comment: header.indexOf("Commentaire"),
  };

  const assignments = planningToAssignments(rows); // contains prefilled items (CHAT/ABSENCE/...)

  const alerts = [];
  const collabNames = unit.collaborators.map(c => c.name);

  // Build availability map: date -> slot -> available set (exclude CHAT/ABSENCE/...)
  const availability = {};
  for(const date of Object.keys(assignments)){
    availability[date] = availability[date] || {};
    for(const slot of Object.keys(assignments[date])){
      // start with full set
      const blocked = new Set();
      assignments[date][slot].forEach(item => {
        const canal = item.canal;
        if(canal && canal !== "TEL"){
          if(item.collab) blocked.add(item.collab);
        }
      });
      const avail = collabNames.filter(n => !blocked.has(n));
      availability[date][slot] = new Set(avail);
    }
  }

  // For each needs date/slot, assign TEL respecting wishes and availability
  function wishesScore(agentName, dateStr, slot){
    // +1 if prefer true, -2 if prefer false for that weekday/slot
    const d = dayjs(dateStr);
    const dow = d.day(); // 0=Sunday..6=Saturday
    const normDow = dow === 0 ? 7 : dow; // 1..7
    const list = unit.wishes[agentName] || [];
    let score = 0;
    list.forEach(w => {
      if(w.dayOfWeek === normDow && w.slot === slot){
        score += (w.prefer? 2 : -3);
      }
    });
    return score;
  }

  // We will add TEL lines as needed (append rows) OR fill empty "TEL" rows if present
  // Strategy: for each date/slot -> pick best agents by score (availability + wishes) and not already TEL elsewhere same slot
  const alreadyAssigned = {}; // date -> slot -> Set(agentName)
  for(const date of Object.keys(unit.needs)){
    for(const slot of Object.keys(unit.needs[date])){
      const need = unit.needs[date][slot];
      if(need<=0) continue;
      const availSet = (availability[date] && availability[date][slot]) ? availability[date][slot] : new Set(collabNames);
      const candidates = Array.from(availSet);
      // Remove those already TEL in same date/slot (from existing rows)
      if(assignments[date] && assignments[date][slot]){
        assignments[date][slot].forEach(it => {
          if(it.canal === "TEL" && it.collab){
            if(alreadyAssigned[date]===undefined) alreadyAssigned[date]={};
            if(alreadyAssigned[date][slot]===undefined) alreadyAssigned[date][slot]=new Set();
            alreadyAssigned[date][slot].add(it.collab);
          }
        });
      }
      const assignedSet = (alreadyAssigned[date] && alreadyAssigned[date][slot]) ? alreadyAssigned[date][slot] : new Set();

      const ranked = candidates
        .filter(n => !assignedSet.has(n))
        .map(n => ({ name:n, s: wishesScore(n, date, slot) }))
        .sort((a,b)=> b.s - a.s);

      let count= assignedSet.size;
      let idxPick = 0;
      while(count < need && idxPick < ranked.length){
        const pick = ranked[idxPick].name;
        // append a TEL row
        const newRow = new Array(header.length).fill("");
        newRow[idx.date] = date;
        newRow[idx.jour] = ""; // optional
        newRow[idx.collab] = pick;
        newRow[idx.slot] = slot;
        newRow[idx.canal] = "TEL";
        newRow[idx.statut] = "auto";
        newRow[idx.comment] = "";
        rows.push(newRow);

        if(!alreadyAssigned[date]) alreadyAssigned[date] = {};
        if(!alreadyAssigned[date][slot]) alreadyAssigned[date][slot] = new Set();
        alreadyAssigned[date][slot].add(pick);
        count++;
        idxPick++;
      }

      if(count < need){
        alerts.push({ kind:"missing_tel", date, slot, missing: (need-count) });
      }
    }
  }

  // Detect duplicates / conflicts: same person assigned TEL and CHAT at same date/slot
  const map2 = planningToAssignments(rows);
  for(const date of Object.keys(map2)){
    for(const slot of Object.keys(map2[date])){
      const perAgent = {};
      map2[date][slot].forEach(it => {
        const agent = it.collab || "";
        if(!agent) return;
        perAgent[agent] = perAgent[agent] || new Set();
        perAgent[agent].add(it.canal);
      });
      Object.keys(perAgent).forEach(agent => {
        const canals = perAgent[agent];
        if(canals.has("TEL") && (canals.has("CHAT") || canals.has("ABSENCE") || canals.has("FORMATION") || canals.has("REUNION"))){
          alerts.push({ kind:"conflict", date, slot, agent });
        }
      });
    }
  }

  unit.planning = rows; // save updated
  return res.json({ ok:true, alerts, totalRows: rows.length });
});

// Export Excel
app.get('/api/unit/:unitId/export', (req,res)=>{
  const { unitId } = req.params;
  const unit = db.units[unitId];
  if(!unit || !unit.planning) return res.status(400).json({error:"planning not ready"});
  const buf = exportPlanningToXlsx(unit.planning);
  res.setHeader("Content-Type","application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
  res.setHeader("Content-Disposition","attachment; filename=planning.xlsx");
  res.send(buf);
});


// TEL request (agent asks to be assigned TEL on a given date/slot)
app.post('/api/unit/:unitId/tel_request', (req,res)=>{
  const { unitId } = req.params;
  const { date, slot, agent } = req.body;
  if(!db.units[unitId]) return res.status(404).json({error:"unit not found"});
  const id = uid("tr");
  db.telRequests.push({ id, unitId, date, slot, agent, status: "pending" });
  res.json({ ok:true, id });
});

app.get('/api/unit/:unitId/tel_requests', (req,res)=>{
  const { unitId } = req.params;
  const list = db.telRequests.filter(tr => tr.unitId === unitId);
  res.json({ list });
});

// Manager approves TEL request -> add TEL row if free
app.post('/api/unit/:unitId/tel_approve', (req,res)=>{
  const { unitId } = req.params;
  const { id } = req.body;
  const tr = db.telRequests.find(x => x.id === id && x.unitId === unitId);
  if(!tr) return res.status(404).json({error:"not found"});
  const unit = db.units[unitId];
  if(!unit || !unit.planning) return res.status(400).json({error:"planning not imported"});

  const rows = unit.planning;
  const header = rows[0];
  const idx = {
    date: header.indexOf("Date"),
    collab: header.indexOf("Collaborateur"),
    slot: header.indexOf("Slot"),
    canal: header.indexOf("Canal"),
    statut: header.indexOf("Statut"),
    comment: header.indexOf("Commentaire"),
  };

  // Check conflicts for that agent/date/slot
  for(let i=1;i<rows.length;i++){
    const r = rows[i];
    if(r[idx.date]===tr.date && r[idx.slot]===tr.slot && r[idx.collab]===tr.agent){
      if(r[idx.canal] && r[idx.canal] !== "TEL"){
        return res.status(400).json({error:`Conflit: ${tr.agent} a déjà ${r[idx.canal]} sur ${tr.date} ${tr.slot}`});
      }
      if(r[idx.canal] === "TEL"){
        // already assigned TEL, mark approved anyway
        tr.status = "approved";
        return res.json({ ok:true, info:"déjà TEL" });
      }
    }
  }
  // If not existing TEL row, append one
  const newRow = new Array(header.length).fill("");
  newRow[idx.date] = tr.date;
  newRow[idx.collab] = tr.agent;
  newRow[idx.slot] = tr.slot;
  newRow[idx.canal] = "TEL";
  newRow[idx.statut] = "req-approved";
  newRow[idx.comment] = "";
  rows.push(newRow);
  tr.status = "approved";
  res.json({ ok:true });
});

// Change request (agent asks to switch slot or trade with someone)
app.post('/api/unit/:unitId/change_request', (req,res)=>{
  const { unitId } = req.params;
  const { date, slot, fromAgent, toAgent } = req.body;
  if(!db.units[unitId]) return res.status(404).json({error:"unit not found"});
  const id = uid("cr");
  db.changeRequests.push({ id, unitId, date, slot, fromAgent, toAgent, status: "pending" });
  res.json({ ok:true, id });
});

app.get('/api/unit/:unitId/change_requests', (req,res)=>{
  const { unitId } = req.params;
  const list = db.changeRequests.filter(cr => cr.unitId === unitId);
  res.json({ list });
});

app.post('/api/unit/:unitId/change_approve', (req,res)=>{
  const { unitId } = req.params;
  const { id } = req.body;
  const cr = db.changeRequests.find(x => x.id === id && x.unitId === unitId);
  if(!cr) return res.status(404).json({error:"not found"});
  // Apply: replace rows where (date,slot,fromAgent,TEL) -> toAgent
  const unit = db.units[unitId];
  const rows = unit.planning;
  const header = rows[0];
  const idx = {
    date: header.indexOf("Date"),
    collab: header.indexOf("Collaborateur"),
    slot: header.indexOf("Slot"),
    canal: header.indexOf("Canal"),
  };
  for(let i=1;i<rows.length;i++){
    const r = rows[i];
    if(r[idx.date]===cr.date && r[idx.slot]===cr.slot && r[idx.canal]==="TEL" && r[idx.collab]===cr.fromAgent){
      r[idx.collab] = cr.toAgent;
    }
  }
  cr.status = "approved";
  res.json({ ok:true });
});

// Static index
app.get('/', (req,res)=>{
  res.sendFile(path.join(__dirname, "..", "public", "index.html"));
});
app.get('/manager', (req,res)=>{
  res.sendFile(path.join(__dirname, "..", "public", "manager.html"));
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, ()=> console.log("CallPlanner PRO (lite) running on http://localhost:"+PORT));
