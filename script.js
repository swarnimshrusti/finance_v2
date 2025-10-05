// Swarnim Shrusti Dashboard script (v2)
// Parses IN, OUT, Members; builds totals, charts, member table; downloads summary/member XLSX

let workbook=null, parsed={IN:[],OUT:[],Members:[]}, totals={};

const $ = id => document.getElementById(id);
function fmtINR(v){ return '₹' + Number(v||0).toLocaleString('en-IN',{maximumFractionDigits:2}); }
function toNum(x){ if(x==null) return 0; const s=String(x).replace(/[^0-9.\-]/g,''); return Number(s)||0; }

// tab handling
document.querySelectorAll('.tablink').forEach(btn=>btn.addEventListener('click', (e)=>{
  document.querySelectorAll('.tablink').forEach(b=>b.classList.remove('active'));
  e.currentTarget.classList.add('active');
  const tab = e.currentTarget.getAttribute('data-tab');
  document.querySelectorAll('.tabcontent').forEach(t=>t.style.display='none');
  document.getElementById(tab).style.display='block';
}));

// file input
$('fileInput').addEventListener('change', (ev)=>{
  const f = ev.target.files[0]; if(!f) return;
  const r = new FileReader();
  r.onload = (e)=>{ const data=new Uint8Array(e.target.result); workbook = XLSX.read(data,{type:'array'}); populateSheets(); };
  r.readAsArrayBuffer(f);
});

function populateSheets(){
  const sheets = workbook.SheetNames;
  ['inSheetSelect','outSheetSelect','membersSheetSelect'].forEach(id=>{ const sel=$(id); sel.innerHTML=''; sheets.forEach(s=> sel.appendChild(new Option(s,s))); });
  if(sheets.includes('IN')) $('inSheetSelect').value='IN';
  if(sheets.includes('OUT')) $('outSheetSelect').value='OUT';
  if(sheets.includes('Members')) $('membersSheetSelect').value='Members';
  detectColumns();
}

function detectColumns(){
  const inName=$('inSheetSelect').value, outName=$('outSheetSelect').value;
  const inA = XLSX.utils.sheet_to_json(workbook.Sheets[inName],{header:1,range:0,blankrows:false})||[];
  const outA = XLSX.utils.sheet_to_json(workbook.Sheets[outName],{header:1,range:0,blankrows:false})||[];
  const heads = Array.from(new Set([...(inA[0]||[]),...(outA[0]||[])])).map(h=>h||'');
  const amt=$('amountColumnSelect'), desc=$('descColumnSelect'); amt.innerHTML=''; desc.innerHTML='';
  heads.forEach(h=>{ amt.appendChild(new Option(h,h)); desc.appendChild(new Option(h,h)); });
  amt.value = heads.find(h=>/amount|amt|spend/i.test(h))||heads[0]||'';
  desc.value = heads.find(h=>/description|remark|details|desc/i.test(h))||heads[1]||heads[0]||'';
}

$('applyCols').addEventListener('click', ()=>{
  if(!workbook) return alert('Please upload Excel file first.');
  const inName=$('inSheetSelect').value, outName=$('outSheetSelect').value, memName=$('membersSheetSelect').value;
  const amtKey=$('amountColumnSelect').value, descKey=$('descColumnSelect').value;
  const donationK = $('donationKeywords').value.split(',').map(s=>s.trim().toLowerCase()).filter(Boolean);
  const contribK = $('contribKeywords').value.split(',').map(s=>s.trim().toLowerCase()).filter(Boolean);

  const inRows = XLSX.utils.sheet_to_json(workbook.Sheets[inName],{defval:''});
  const outRows = XLSX.utils.sheet_to_json(workbook.Sheets[outName],{defval:''});
  const memRows = XLSX.utils.sheet_to_json(workbook.Sheets[memName],{defval:''});

  parsed.IN = inRows; parsed.OUT = outRows; parsed.Members = memRows;

  // compute totals and per-flat
  let totalContrib=0, totalDonation=0, totalExpenses=0, totalInOther=0;
  const perFlat = {}; // flat -> {contrib, donation}
  inRows.forEach(r=>{
    const amt = toNum(r[amtKey]||r['Amount']);
    const desc = String(r[descKey]||'').toLowerCase();
    if(donationK.some(k=>k && desc.includes(k))){ totalDonation += amt; const flat = String(r['Flat Number']||r['Flat#']||r['Flat']||r['Flat No']||'').trim() || 'Unknown'; perFlat[flat]=perFlat[flat]||{contrib:0,donation:0}; perFlat[flat].donation += amt; }
    else if(contribK.some(k=>k && desc.includes(k))){ totalContrib += amt; const flat = String(r['Flat Number']||r['Flat#']||r['Flat']||r['Flat No']||'').trim() || 'Unknown'; perFlat[flat]=perFlat[flat]||{contrib:0,donation:0}; perFlat[flat].contrib += amt; }
    else { totalInOther += amt; }
  });
  outRows.forEach(r=>{ const amt = toNum(r['Spend Amount']||r['Amount']||r['SpendAmount']||r['Spend']); totalExpenses += amt; });

  const activeMembers = memRows.filter(m=>String(m['Moved In?']||'').toUpperCase()==='Y');
  totals = { totalContrib, totalDonation, totalExpenses, totalInOther, perFlat, members: activeMembers };

  renderOverview();
  renderMemberTable();
  $('downloadSummary').disabled = false;
  $('downloadMembers').disabled = false;
});

function renderOverview(){
  const t = totals;
  const balance = (t.totalIn||0) + t.totalContrib + t.totalDonation - t.totalExpenses;
  $('totals').innerHTML = `
    <p><strong>Total Contributions:</strong> ${fmtINR(t.totalContrib)}</p>
    <p><strong>Total Donations:</strong> ${fmtINR(t.totalDonation)}</p>
    <p><strong>Total Expenses:</strong> ${fmtINR(t.totalExpenses)}</p>
    <p><strong>Balance:</strong> ${fmtINR(balance)}</p>
    <p><strong>Active Members:</strong> ${(t.members||[]).length}</p>
  `;

  // pie
  const pieCtx = document.getElementById('pieChart').getContext('2d');
  if(window._pie) window._pie.destroy();
  window._pie = new Chart(pieCtx, { type:'pie', data:{ labels:['Contributions','Donations','Expenses'], datasets:[{ data:[t.totalContrib,t.totalDonation,t.totalExpenses], backgroundColor:['#7aa971','#a7c696','#e76f51'] }] } });

  // bar
  const barCtx = document.getElementById('barChart').getContext('2d');
  if(window._bar) window._bar.destroy();
  window._bar = new Chart(barCtx, { type:'bar', data:{ labels:['Contrib','Donation','Expenses'], datasets:[{ label:'Amount', data:[t.totalContrib,t.totalDonation,t.totalExpenses], backgroundColor:['#7aa971','#a7c696','#e76f51'] }] }, options:{ scales:{ y:{ beginAtZero:true } } } });
}

function renderMemberTable(){
  const table = document.getElementById('memberTable'); table.querySelector('thead').innerHTML=''; table.querySelector('tbody').innerHTML='';
  const headers = ['Flat Number','Owner Name','Total Contributions','Total Donations'];
  const thead = document.createElement('tr'); headers.forEach(h=>{ const th=document.createElement('th'); th.textContent=h; thead.appendChild(th); }); document.getElementById('memberTable').querySelector('thead').appendChild(thead);
  const perFlat = totals.perFlat || {};
  (totals.members||[]).forEach(m=>{
    const flat = String(m['Flat No']||m['Flat Number']||m['Flat#']||m['Flat']||'').trim() || (m['Flat No']||'Unknown');
    const owner = m['Name'] || m['Owner'] || m['Member Name'] || '';
    const pf = perFlat[flat] || {contrib:0,donation:0};
    const tr = document.createElement('tr');
    tr.innerHTML = `<td>${flat}</td><td>${owner}</td><td>${fmtINR(pf.contrib)}</td><td>${fmtINR(pf.donation)}</td>`;
    document.getElementById('memberTable').querySelector('tbody').appendChild(tr);
  });
}

// Downloads
$('downloadMembers').addEventListener('click', ()=>{
  const rows = (totals.members||[]).map(m=>{
    const flat = String(m['Flat No']||m['Flat Number']||m['Flat#']||m['Flat']||'').trim();
    const owner = m['Name']||m['Owner']||'';
    const pf = totals.perFlat[flat] || {contrib:0,donation:0};
    return { 'Flat Number': flat, 'Owner Name': owner, 'Total Contributions': fmtINR(pf.contrib), 'Total Donations': fmtINR(pf.donation) };
  });
  const wb = XLSX.utils.book_new(); const ws = XLSX.utils.json_to_sheet(rows); XLSX.utils.book_append_sheet(wb, ws, 'MemberSummary'); XLSX.writeFile(wb, 'member_summary.xlsx');
});

$('downloadSummary').addEventListener('click', ()=>{
  const s = totals; const balance = (s.totalIn||0) + s.totalContrib + s.totalDonation - s.totalExpenses;
  const summary = [ ['Metric','Amount'], ['Total Contributions', s.totalContrib], ['Total Donations', s.totalDonation], ['Total Expenses', s.totalExpenses], ['Balance', balance], ['Active Members', (s.members||[]).length] ];
  const wb = XLSX.utils.book_new(); const ws = XLSX.utils.aoa_to_sheet(summary); XLSX.utils.book_append_sheet(wb, ws, 'Summary');
  // add member summary
  const rows = (s.members||[]).map(m=>{ const flat = String(m['Flat No']||m['Flat Number']||m['Flat#']||m['Flat']||'').trim(); const owner = m['Name']||m['Owner']||''; const pf = s.perFlat[flat]||{contrib:0,donation:0}; return {'Flat Number':flat,'Owner Name':owner,'Total Contributions':pf.contrib,'Total Donations':pf.donation}; });
  const mws = XLSX.utils.json_to_sheet(rows); XLSX.utils.book_append_sheet(wb, mws, 'MemberSummary');
  XLSX.writeFile(wb, 'swarnim_shrusti_summary.xlsx');
});
