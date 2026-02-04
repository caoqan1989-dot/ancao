<!DOCTYPE html>
<html lang="vi">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Quản lý Tài sản PC - Offline (theo file Excel)</title>
  <script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
  <style>
    :root{--primary:#0b5cff;--primary-d:#0a41b8;--accent:#00a86b;--danger:#dc3545;--warn:#ffc107;--info:#17a2b8;--bg:#f6f8fb;--card:#fff;--text:#222;--muted:#667085;--border:#e6e8ec;--radius:12px}
    *{box-sizing:border-box} body{margin:0;font-family:Segoe UI,system-ui,Arial,sans-serif;background:linear-gradient(135deg,#eef2f7,#dfe8ff)}
    .container{max-width:1280px;margin:0 auto;padding:24px}
    .header{background:linear-gradient(135deg,var(--primary),var(--primary-d));color:#fff;border-radius:16px;padding:28px 20px;margin-bottom:20px;box-shadow:0 10px 20px rgba(11,92,255,.15)}
    .header h1{margin:0 0 8px;font-size:24px}
    .stat-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:12px;margin:16px 0}
    .stat{background:var(--card);border:1px solid var(--border);border-radius:var(--radius);padding:16px;box-shadow:0 4px 12px rgba(0,0,0,.06)}
    .stat .num{font-weight:700;font-size:20px;color:var(--primary)}
    .card{background:var(--card);border:1px solid var(--border);border-radius:16px;margin:16px 0;box-shadow:0 6px 16px rgba(0,0,0,.06)}
    .card .hd{padding:12px 16px;background:linear-gradient(135deg,var(--accent),#2ecc71);color:#fff;border-top-left-radius:16px;border-top-right-radius:16px;font-weight:600;display:flex;justify-content:space-between}
    .card .bd{padding:16px}
    .grid{display:grid;gap:12px}
    .grid.cols-6{grid-template-columns:2fr 1fr 1fr 1fr 1fr 1fr}
    .grid.cols-4{grid-template-columns:repeat(4,1fr)}
    label{font-weight:600;font-size:13px;color:#0f172a;margin-bottom:6px;display:block}
    input,select{width:100%;padding:10px 12px;border:2px solid var(--border);border-radius:10px;font:inherit;transition:.2s}
    input:focus,select:focus{outline:none;border-color:var(--primary);box-shadow:0 0 0 3px rgba(11,92,255,.12)}
    .row{display:flex;gap:10px;flex-wrap:wrap}
    .btn{padding:10px 14px;border:none;border-radius:10px;font-weight:600;cursor:pointer;display:inline-flex;align-items:center;gap:8px}
    .btn-primary{background:linear-gradient(135deg,var(--primary),#6aa7ff);color:#fff}
    .btn-accent{background:linear-gradient(135deg,var(--accent),#2ecc71);color:#fff}
    .btn-warn{background:var(--warn)} .btn-info{background:var(--info);color:#fff}
    .btn-danger{background:var(--danger);color:#fff}
    .toolbar{display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin-bottom:12px}
    .table-wrap{overflow:auto;max-height:60vh;border-radius:12px;border:1px solid var(--border)}
    table{width:100%;border-collapse:collapse;background:#fff}
    th,td{padding:10px 8px;border-bottom:1px solid var(--border);font-size:13px}
    thead th{position:sticky;top:0;background:#0b5cff;color:#fff;text-align:center;cursor:pointer}
    tbody tr:nth-child(even){background:#f8fafc}
    .muted{color:var(--muted)} .right{text-align:right} .center{text-align:center}
    .notice{position:fixed;right:16px;top:16px;background:#0b5cff;color:#fff;padding:10px 14px;border-radius:10px;box-shadow:0 10px 20px rgba(0,0,0,.2);transform:translateX(400px);transition:.3s}
    .notice.show{transform:none}
    @media (max-width: 768px){.grid.cols-6{grid-template-columns:1fr}.grid.cols-4{grid-template-columns:1fr}}
  </style>
</head>
<body>
  <div class="container">
    <div class="header">
      <h1>Quản lý Tài sản PC (theo mẫu Excel)</h1>
      <div class="row" style="justify-content:space-between">
        <div><b>Chế độ:</b> Offline • Auto-save localStorage</div>
        <div id="lastSaved" class="muted">Chưa lưu</div>
      </div>
    </div>

    <div class="stat-grid">
      <div class="stat"><div class="num" id="statCount">0</div><div class="muted">Số máy</div></div>
      <div class="stat"><div class="num" id="statRAM">0 GB</div><div class="muted">Tổng RAM</div></div>
      <div class="stat"><div class="num" id="statSSD">0</div><div class="muted">Số máy dùng SSD</div></div>
      <div class="stat"><div class="num" id="statOffice">0</div><div class="muted">Đã Active Office</div></div>
    </div>

    <div class="card">
      <div class="hd">➕ Thêm/ Sửa máy</div>
      <div class="bd">
        <form id="pcForm" class="grid cols-6">
          <div>
            <label>Nhân viên</label>
            <input id="staffName" placeholder="VD: Tram Nguyen" required />
          </div>
          <div>
            <label>Windows (WIN)</label>
            <select id="win"><option value="">—</option><option>10</option><option>11</option></select>
          </div>
          <div>
            <label>CPU</label>
            <input id="cpu" placeholder="VD: i5-6500 3.2GHz" />
          </div>
          <div>
            <label>RAM (GB)</label>
            <input id="ram" type="number" min="0" step="1" placeholder="8" />
          </div>
          <div>
            <label>Loại RAM</label>
            <select id="ramType"><option>DDR3</option><option selected>DDR4</option><option>DDR5</option></select>
          </div>
          <div>
            <label>ECC</label>
            <select id="ecc"><option>NON-ECC</option><option>ECC</option></select>
          </div>
          <div>
            <label>Bus RAM (MHz)</label>
            <input id="ramBus" placeholder="2133MHz" />
          </div>
          <div>
            <label>DISK</label>
            <input id="disk" placeholder="SSD 256Gb / HDD 1TB" />
          </div>
          <div>
            <label>GRAPHIC</label>
            <input id="graphic" placeholder="ON BOARD / GTX 1650" />
          </div>
          <div>
            <label>Dọn rác (ngày)</label>
            <input id="cleanDate" type="date" />
          </div>
          <div>
            <label>Active Office (ngày)</label>
            <input id="officeDate" type="date" />
          </div>
          <div>
            <label>Địa điểm</label>
            <input id="location" placeholder="VD: Nha Trang" />
          </div>
          <div style="grid-column:1/-1">
            <label>Ghi chú</label>
            <input id="notes" placeholder="Ghi chú khác (VD: danh sách người dùng chung)" />
          </div>
        </form>
        <div class="row" style="margin-top:10px">
          <button class="btn btn-primary" id="btnSave">💾 Lưu</button>
          <button class="btn btn-warn" id="btnReset">🧹 Xoá form</button>
          <button class="btn btn-danger" id="btnClearAll">🗑️ Xoá tất cả</button>
        </div>
      </div>
    </div>

    <div class="card">
      <div class="hd">📁 Import/Export</div>
      <div class="bd">
        <div class="toolbar">
          <button class="btn btn-accent" id="btnExportExcel">📊 Xuất Excel</button>
          <button class="btn btn-info" id="btnExportBackup">💾 Xuất Backup JSON</button>
          <input type="file" id="fileInput" accept=".xlsx,.xls,.json" style="display:none" />
          <button class="btn" id="btnChoose">📥 Chọn file import</button>
          <span class="muted">Hỗ trợ map tự động theo các cột: Staff Name, WIN, CPU, RAM, (RAM Type), (ECC), (Bus), DISK, GRAPHIC, Dọn Rác, Active-Office, Địa điểm, (Ghi chú)</span>
        </div>
      </div>
    </div>

    <div class="card">
      <div class="hd">
        Danh sách máy
        <div class="row">
          <input id="search" placeholder="Tìm theo nhân viên/CPU/DISK/Địa điểm… (Enter)" />
          <button class="btn btn-warn" id="btnClearSearch">❌ Xoá lọc</button>
        </div>
      </div>
      <div class="bd">
        <div class="table-wrap">
          <table id="tbl">
            <thead>
              <tr>
                <th data-k="stt">STT</th>
                <th data-k="staffName">Nhân viên</th>
                <th data-k="win">WIN</th>
                <th data-k="cpu">CPU</th>
                <th data-k="ram" class="right">RAM</th>
                <th data-k="ramType">Loại</th>
                <th data-k="ecc">ECC</th>
                <th data-k="ramBus">Bus</th>
                <th data-k="disk">DISK</th>
                <th data-k="graphic">GRAPHIC</th>
                <th data-k="cleanDate">Dọn rác</th>
                <th data-k="officeDate">Active Office</th>
                <th data-k="location">Địa điểm</th>
                <th data-k="notes">Ghi chú</th>
                <th>Thao tác</th>
              </tr>
            </thead>
            <tbody id="tbody"></tbody>
          </table>
        </div>
      </div>
    </div>
  </div>

  <div id="notice" class="notice">Đã lưu</div>

  <script>
    const KEY='pcAssets.v1'; const KEY_TIME='pcAssets.savedAt';
    let rows=[]; let editId=null; let sort={k:'stt',dir:'asc'}; let q='';

    const $=sel=>document.querySelector(sel);
    const fmt=(n)=> new Intl.NumberFormat('vi-VN').format(Number(n||0));
    const toISO=d=>{ if(!d) return ''; const x=new Date(d); return isNaN(x)?'':x.toISOString().slice(0,10)};
    const toVI=iso=> iso? new Date(iso).toLocaleDateString('vi-VN'):'';

    document.addEventListener('DOMContentLoaded',()=>{
      load(); bind(); render(); stats();
    });

    function bind(){
      $('#btnSave').onclick=saveForm; $('#btnReset').onclick=resetForm; $('#btnClearAll').onclick=clearAll;
      $('#btnExportExcel').onclick=exportExcel; $('#btnExportBackup').onclick=exportBackup; $('#btnChoose').onclick=()=>$('#fileInput').click();
      $('#fileInput').onchange=(e)=>{ const f=e.target.files[0]; if(f) processFile(f); };
      $('#search').addEventListener('keydown',e=>{ if(e.key==='Enter'){ q=$('#search').value.trim(); render(); stats(); }});
      $('#btnClearSearch').onclick=()=>{ q=''; $('#search').value=''; render(); stats(); };
      document.querySelectorAll('thead th[data-k]').forEach(th=> th.onclick=()=>{ const k=th.dataset.k; sort.dir = (sort.k===k && sort.dir==='asc')?'desc':'asc'; sort.k=k; render(); });
    }

    function getForm(){
      return {
        id: editId||Date.now().toString(),
        staffName: $('#staffName').value.trim(),
        win: $('#win').value.trim(),
        cpu: $('#cpu').value.trim(),
        ram: Number($('#ram').value||0),
        ramType: $('#ramType').value.trim(),
        ecc: $('#ecc').value.trim(),
        ramBus: $('#ramBus').value.trim(),
        disk: $('#disk').value.trim(),
        graphic: $('#graphic').value.trim(),
        cleanDate: toISO($('#cleanDate').value),
        officeDate: toISO($('#officeDate').value),
        location: $('#location').value.trim(),
        notes: $('#notes').value.trim()
      }
    }

    function setForm(r){
      $('#staffName').value=r.staffName||''; $('#win').value=r.win||''; $('#cpu').value=r.cpu||''; $('#ram').value=r.ram||''; $('#ramType').value=r.ramType||'DDR4';
      $('#ecc').value=r.ecc||'NON-ECC'; $('#ramBus').value=r.ramBus||''; $('#disk').value=r.disk||''; $('#graphic').value=r.graphic||''; $('#cleanDate').value=r.cleanDate||'';
      $('#officeDate').value=r.officeDate||''; $('#location').value=r.location||''; $('#notes').value=r.notes||'';
    }

    function saveForm(){
      const r=getForm(); if(!r.staffName){notice('Tên nhân viên không được trống',true); return;}
      if(editId){ const i=rows.findIndex(x=>x.id===editId); if(i>-1) rows[i]=r; editId=null; }
      else rows.push(r);
      persist(); resetForm(); render(); stats(); notice('Đã lưu');
    }

    function editRow(id){ const r=rows.find(x=>x.id===id); if(!r) return; editId=id; setForm(r); window.scrollTo({top:0,behavior:'smooth'}); }
    function delRow(id){ const r=rows.find(x=>x.id===id); if(r && confirm(`Xoá máy của ${r.staffName}?`)){ rows=rows.filter(x=>x.id!==id); persist(); render(); stats(); notice('Đã xoá'); } }
    function resetForm(){ editId=null; $('#pcForm').reset(); }

    function persist(){ localStorage.setItem(KEY, JSON.stringify(rows)); const t=new Date().toLocaleString('vi-VN'); localStorage.setItem(KEY_TIME,t); $('#lastSaved').textContent='Lần lưu cuối: '+t; }
    function load(){ const s=localStorage.getItem(KEY); if(s) rows=JSON.parse(s); const t=localStorage.getItem(KEY_TIME); if(t) $('#lastSaved').textContent='Lần lưu cuối: '+t; }

    function filtered(){ return rows.filter(r=>{ if(!q) return true; const blob=`${r.staffName} ${r.win} ${r.cpu} ${r.disk} ${r.location} ${r.notes}`.toLowerCase(); return blob.includes(q.toLowerCase()); }); }

    function render(){
      const list=[...filtered()].sort((a,b)=>{ const d = sort.dir==='asc'?1:-1; switch(sort.k){ case 'staffName': return a.staffName.localeCompare(b.staffName)*d; case 'win': return a.win.localeCompare(b.win)*d; case 'cpu': return a.cpu.localeCompare(b.cpu)*d; case 'ram': return (a.ram-b.ram)*d; default: return 0; }});
      const tb=$('#tbody'); tb.innerHTML='';
      if(list.length===0){ tb.innerHTML=`<tr><td colspan="15" class="center muted" style="padding:24px">Chưa có dữ liệu</td></tr>`; return; }
      list.forEach((r,i)=>{
        const tr=document.createElement('tr'); tr.innerHTML=
          `<td class='center'>${i+1}</td>
           <td>${escape(r.staffName)}</td>
           <td class='center'>${escape(r.win)}</td>
           <td>${escape(r.cpu)}</td>
           <td class='right'>${fmt(r.ram)}</td>
           <td class='center'>${escape(r.ramType)}</td>
           <td class='center'>${escape(r.ecc)}</td>
           <td class='center'>${escape(r.ramBus)}</td>
           <td>${escape(r.disk)}</td>
           <td>${escape(r.graphic)}</td>
           <td class='center'>${toVI(r.cleanDate)}</td>
           <td class='center'>${toVI(r.officeDate)}</td>
           <td class='center'>${escape(r.location)}</td>
           <td>${escape(r.notes)}</td>
           <td class='center'><button class='btn btn-warn' onclick="editRow('${r.id}')">✏️</button> <button class='btn btn-danger' onclick="delRow('${r.id}')">🗑️</button></td>`;
        tb.appendChild(tr);
      });
    }

    function stats(){
      const list=filtered();
      document.getElementById('statCount').textContent=list.length;
      const totalRAM=list.reduce((s,r)=>s+Number(r.ram||0),0); document.getElementById('statRAM').textContent=fmt(totalRAM)+ ' GB';
      const ssd=list.filter(r=>/SSD/i.test(r.disk||'')).length; document.getElementById('statSSD').textContent=fmt(ssd);
      const act=list.filter(r=>r.officeDate).length; document.getElementById('statOffice').textContent=fmt(act);
    }

    function exportExcel(){
      if(rows.length===0){ notice('Không có dữ liệu để xuất',true); return; }
      const wb=XLSX.utils.book_new();
      const data=rows.map((r,i)=>({
        STT:i+1,
        'Staff Name': r.staffName,
        'WIN': r.win,
        'CPU': r.cpu,
        'RAM': r.ram,
        'RAM Type': r.ramType,
        'ECC': r.ecc,
        'Bus (MHz)': r.ramBus,
        'DISK': r.disk,
        'GRAPHIC': r.graphic,
        'Dọn Rác': toVI(r.cleanDate),
        'Active-Office': toVI(r.officeDate),
        'Địa điểm': r.location,
        'Ghi chú': r.notes
      }));
      const ws=XLSX.utils.json_to_sheet(data); ws['!cols']=[{wch:5},{wch:18},{wch:6},{wch:20},{wch:6},{wch:10},{wch:8},{wch:10},{wch:16},{wch:16},{wch:12},{wch:14},{wch:12},{wch:24}];
      XLSX.utils.book_append_sheet(wb, ws, 'PC');
      XLSX.writeFile(wb, `pc-assets-${new Date().toISOString().slice(0,10)}.xlsx`);
      notice('Xuất Excel OK');
    }

    function exportBackup(){
      const blob=new Blob([JSON.stringify({items:rows,version:'pc.v1',exportAt:new Date().toISOString()},null,2)],{type:'application/json'});
      const url=URL.createObjectURL(blob); const a=document.createElement('a'); a.href=url; a.download=`pc-assets-backup-${Date.now()}.json`; a.click(); URL.revokeObjectURL(url); notice('Đã xuất backup');
    }

    function processFile(file){
      const name=file.name.toLowerCase(); if(/\.(xlsx|xls)$/.test(name)) importExcel(file); else if(/\.json$/.test(name)) importJson(file); else notice('File không hỗ trợ',true);
    }

    function importJson(file){ const r=new FileReader(); r.onload=e=>{ try{ const data=JSON.parse(e.target.result); if(Array.isArray(data.items)) rows=data.items; else rows=data; persist(); render(); stats(); notice('Import JSON OK'); }catch(err){ notice('JSON lỗi: '+err.message,true);} }; r.readAsText(file); }

    // Auto-mapper: dò cột theo tên hoặc nội dung mẫu (DDRx/ECC/MHz…)
    function importExcel(file){
      const r=new FileReader(); r.onload=e=>{ try{
        const wb=XLSX.read(new Uint8Array(e.target.result),{type:'array'}); const sh=wb.SheetNames[0]; const ws=wb.Sheets[sh];
        // read as raw then normalize header
        const raw=XLSX.utils.sheet_to_json(ws,{header:1,defval:''});
        // find header row (row that contains most known labels)
        const keys=['Staff Name','WIN','CPU','RAM','DISK','GRAPHIC','Dọn Rác','Active-Office','Địa điểm'];
        let hdrIdx=0,maxHit=-1; raw.slice(0,10).forEach((row,i)=>{ const hit=row.filter(v=>keys.includes(String(v).trim())).length; if(hit>maxHit){maxHit=hit; hdrIdx=i;} });
        const header = raw[hdrIdx].map(v=>String(v).trim());
        const body = raw.slice(hdrIdx+1).filter(r=> r.some(x=>String(x).trim()!==''));
        const idx = (name)=> header.findIndex(h=>h.toLowerCase()===name.toLowerCase());
        const gi = {
          staffName: idx('Staff Name'), win: idx('WIN'), cpu: idx('CPU'), ram: idx('RAM'), disk: idx('DISK'), graphic: idx('GRAPHIC'),
          cleanDate: idx('Dọn Rác'), officeDate: idx('Active-Office'), location: idx('Địa điểm')
        };
        // guess RAM type/ECC/BUS by unnamed columns (values like DDR3/DDR4, ECC/NON-ECC, 2133MHz)
        const cand = header.map((h,i)=>({h,i})).filter(x=>!x.h || /^Unnamed|^$/.test(x.h));
        const guessType = (row)=>{ const v=row.find(x=>/DDR\d/i.test(String(x))); return v||''; };
        const guessECC = (row)=>{ const v=row.find(x=>/ECC/i.test(String(x))); return v||''; };
        const guessBus = (row)=>{ const v=row.find(x=>/\d+\s*(MHz)/i.test(String(x))); return v||''; };
        const res=[];
        body.forEach(r=>{
          const pick=(i)=> i>=0? r[i]:'';
          const unnamedVals = cand.map(c=> r[c.i]);
          res.push({
            id: Date.now().toString()+Math.random().toString(16).slice(2),
            staffName: pick(gi.staffName), win: String(pick(gi.win)), cpu: pick(gi.cpu), ram: Number(String(pick(gi.ram)).replace(/[^0-9.]/g,''))||0,
            ramType: String(guessType(unnamedVals)).toUpperCase(),
            ecc: /ECC/i.test(String(guessECC(unnamedVals)))? String(guessECC(unnamedVals)).toUpperCase(): (/(NON[- ]?ECC)/i.test(unnamedVals.join(' '))?'NON-ECC':''),
            ramBus: String(guessBus(unnamedVals)),
            disk: pick(gi.disk), graphic: pick(gi.graphic),
            cleanDate: normDate(pick(gi.cleanDate)), officeDate: normDate(pick(gi.officeDate)), location: pick(gi.location), notes: ''
          })
        });
        rows = res; persist(); render(); stats(); notice(`Import Excel OK (${rows.length} dòng)`);
      }catch(err){ notice('Excel lỗi: '+err.message,true);} }; r.readAsArrayBuffer(file);
    }

    function normDate(v){
      if(!v) return '';
      if(/\d{4}-\d{2}-\d{2}/.test(String(v))) return String(v).slice(0,10);
      // Excel serial
      if(/^[0-9]{3,6}$/.test(String(v))){ const d = XLSX.SSF.parse_date_code(Number(v)); if(d) return `${d.y}-${String(d.m).padStart(2,'0')}-${String(d.d).padStart(2,'0')}`; }
      // dd/mm/yyyy
      const m=String(v).match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/); if(m){ return `${m[3]}-${m[2].padStart(2,'0')}-${m[1].padStart(2,'0')}`; }
      return '';
    }

    function clearAll(){ if(confirm('Xoá toàn bộ danh sách?')){ rows=[]; persist(); render(); stats(); notice('Đã xoá hết'); } }
    function escape(s){ return String(s||'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;'); }
    function notice(msg,err){ const n=document.getElementById('notice'); n.textContent=msg; n.style.background=err? '#dc3545':'#0b5cff'; n.classList.add('show'); setTimeout(()=>n.classList.remove('show'),2500); }
  </script>
</body>
</html>
