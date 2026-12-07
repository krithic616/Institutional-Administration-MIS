function chart(id,labels,values,type='bar'){
 const c=$(id),ctx=c.getContext('2d'),w=c.clientWidth,h=230,scale=window.devicePixelRatio||1;
 c.dataset.labels=JSON.stringify(labels);c.dataset.values=JSON.stringify(values);
 c.width=w*scale;c.height=h*scale;ctx.scale(scale,scale);ctx.clearRect(0,0,w,h);
 const max=Math.max(...values,1),pad=28;ctx.font='10px system-ui';ctx.strokeStyle='#e1e8ee';ctx.fillStyle='#607286';
 for(let i=0;i<4;i++){const y=pad+(h-pad*2)*i/3;ctx.beginPath();ctx.moveTo(30,y);ctx.lineTo(w-8,y);ctx.stroke();}
 if(type==='line'){
  ctx.beginPath();values.forEach((v,i)=>{const x=35+(w-50)*(i/Math.max(1,values.length-1)),y=h-pad-(h-pad*2)*(v/max);i?ctx.lineTo(x,y):ctx.moveTo(x,y);});
  ctx.strokeStyle='#138a8a';ctx.lineWidth=2.5;ctx.stroke();
  values.forEach((v,i)=>{const x=35+(w-50)*(i/Math.max(1,values.length-1)),y=h-pad-(h-pad*2)*(v/max);ctx.fillStyle='#138a8a';ctx.beginPath();ctx.arc(x,y,3,0,7);ctx.fill();});
 }else{
  const bw=Math.min(28,(w-50)/Math.max(1,values.length)*.62);
  values.forEach((v,i)=>{const x=36+(w-48)*(i+.5)/values.length,y=h-pad-(h-pad*2)*(v/max);ctx.fillStyle=['#138a8a','#315d80','#5f7b93','#59aaa3'][i%4];ctx.fillRect(x-bw/2,y,bw,h-pad-y);});
 }
 ctx.fillStyle='#607286';labels.forEach((label,i)=>{if(labels.length>12&&i%2)return;const x=36+(w-48)*(i+.5)/labels.length;ctx.save();ctx.translate(x,h-6);if(labels.length>8)ctx.rotate(-.45);ctx.textAlign='center';ctx.fillText(String(label).slice(0,13),0,0);ctx.restore();});
}
const filters=()=>({dep:$('department').value,loc:$('location').value,month:$('month').value,es:$('empStatus').value,rs:$('recordStatus').value});
const employeeMatches=(e,f)=>!!e&&(!f.dep||e.department_id===f.dep)&&(!f.loc||e.location===f.loc)&&(!f.es||e.status===f.es);
function scopeEmployees(f=filters()){return D.employees.filter(e=>employeeMatches(e,f));}
const employeeById=new Map(D.employees.map(e=>[e.employee_id,e]));
function scopeRecords(rows,{dateField,personFields,departmentField='department_id',statusField='status'}={}){
 const f=filters();
 return rows.filter(x=>{
  const links=(personFields||[]).map(k=>x[k]).filter(Boolean).map(id=>employeeById.get(id)).filter(Boolean);
  if(f.dep){const rowDept=departmentField&&x[departmentField];if(rowDept?rowDept!==f.dep:!links.some(e=>e.department_id===f.dep))return false;}
  if(f.loc&&!links.some(e=>e.location===f.loc))return false;
  if(f.es&&!links.some(e=>e.status===f.es))return false;
  if(f.month&&dateField&&String(x[dateField]||'').slice(0,7)!==f.month)return false;
  if(f.rs&&statusField&&x[statusField]!==f.rs)return false;
  return true;
 });
}
const scoped={
 attendance:()=>scopeRecords(D.attendance,{dateField:'date',personFields:['employee_id'],departmentField:null}),
 leaves:()=>scopeRecords(D.leaves,{dateField:'applied_date',personFields:['employee_id'],departmentField:null}),
 inward:()=>scopeRecords(D.inward,{dateField:'received_date',personFields:['employee_id','assigned_to']}),
 outward:()=>scopeRecords(D.outward,{dateField:'received_date',personFields:['employee_id','assigned_to']}),
 documents:()=>scopeRecords(D.documents,{dateField:'created_date',personFields:['owner_id']}),
 tasks:()=>scopeRecords(D.tasks,{dateField:'created_date',personFields:['owner_id']})
};
function scopeRows(){return [...scoped.attendance().map(x=>({...x,_kind:'Attendance'})),...scoped.leaves().map(x=>({...x,_kind:'Leave'})),...scoped.inward().map(x=>({...x,_kind:'Inward'})),...scoped.outward().map(x=>({...x,_kind:'Outward'})),...scoped.documents().map(x=>({...x,_kind:'Document'})),...scoped.tasks().map(x=>({...x,_kind:'Task'}))];}
function setMetrics(){
 const es=scopeEmployees(),att=scoped.attendance(),leaves=scoped.leaves(),ins=scoped.inward(),outs=scoped.outward(),docs=scoped.documents(),tasks=scoped.tasks();
 const open=[...ins,...outs].filter(x=>x.status!=='Closed'),overdue=open.filter(x=>x.due_date<D.asOf),good=att.filter(x=>['Present','Work From Home'].includes(x.status)).length,absent=att.filter(x=>x.status==='Absent').length;
 const closedins=ins.filter(x=>x.closed_date).map(x=>(Date.parse(x.closed_date)-Date.parse(x.received_date))/864e5),turnaround=closedins.length?closedins.reduce((a,b)=>a+b,0)/closedins.length:0,active=es.filter(x=>x.status==='Active').length;
 const cards=[['Total employees',es.length,'filtered directory · point-in-time; month/status do not apply'],['Active employees',active,'current headcount'],['Attendance',(att.length?100*good/att.length:0).toFixed(1)+'%',`${good} credited / ${att.length} filtered attendance rows`],['Absenteeism',(att.length?100*absent/att.length:0).toFixed(1)+'%',`${absent} absent / ${att.length} filtered attendance rows`],['Pending leave',leaves.filter(x=>x.status==='Pending').length,'filtered applications'],['Approved / rejected leave',leaves.filter(x=>x.status==='Approved').length+' / '+leaves.filter(x=>x.status==='Rejected').length,'filtered applications'],['Correspondence',ins.length+outs.length,'filtered inward + outward'],['Pending correspondence',open.length,overdue.length+' overdue in filtered set'],['Pending tasks',tasks.filter(x=>x.status!=='Completed').length,'filtered not completed'],['Document turnaround',turnaround.toFixed(1)+' days','filtered closed inward records average'],['Task completion',tasks.length?(100*tasks.filter(x=>x.status==='Completed').length/tasks.length).toFixed(1)+'%':'0%',`${tasks.filter(x=>x.status==='Completed').length} / ${tasks.length} filtered tasks`],['Documents',docs.length,'filtered register records']];
 $('metrics').innerHTML=cards.map(c=>`<div class="card metric"><small>${c[0]}</small><strong>${c[1]}</strong><em>${c[2]}</em></div>`).join('');return {es,att,leaves,ins,outs,docs,tasks};
}
function filteredTableRows(){let rows=scopeRows(),q=$('search').value.trim().toLocaleLowerCase();if(q)rows=rows.filter(x=>JSON.stringify(x).toLocaleLowerCase().includes(q));if(sortKey){const key=sortKey;rows.sort((a,b)=>String(a[key]??'').localeCompare(String(b[key]??''),undefined,{numeric:true,sensitivity:'base'})*sortDir);}return rows;}
function draw(){
 const a=setMetrics(),f=filters(),dept=D.departments.map(d=>[d.name,a.es.filter(e=>e.department_id===d.id).length]);
 chart('deptChart',dept.map(x=>x[0].split(' ')[0]),dept.map(x=>x[1]));
 const months=unique(a.att.map(x=>x.date.slice(0,7))).filter(m=>!f.month||m===f.month),attendanceTrend=months.map(m=>{const rows=a.att.filter(x=>x.date.startsWith(m));return rows.length?100*rows.filter(x=>['Present','Work From Home'].includes(x.status)).length/rows.length:0;});chart('attChart',months,attendanceTrend,'line');
 const leaveMonths=unique(a.leaves.map(x=>x.applied_date.slice(0,7))).filter(m=>!f.month||m===f.month);chart('leaveChart',leaveMonths,leaveMonths.map(m=>a.leaves.filter(x=>x.applied_date.startsWith(m)).length));
 const docStatuses=['Filed','In Review','Pending','Archived'];chart('docChart',docStatuses,docStatuses.map(s=>a.docs.filter(x=>x.status===s).length));
 const taskStatuses=['Completed','In Progress','Not Started','Blocked'];chart('taskChart',taskStatuses,taskStatuses.map(s=>a.tasks.filter(x=>x.status===s).length));
 const workloadDepts=D.departments.map(d=>[d.id,a.tasks.filter(x=>x.department_id===d.id&&x.status!=='Completed').length]);chart('workChart',workloadDepts.map(x=>x[0]),workloadDepts.map(x=>x[1]));renderTable();
}
let sortKey='',sortDir=1;
function renderTable(){const rows=filteredTableRows(),cols=['_kind','attendance_id','record_id','leave_id','document_id','task_id','employee_id','owner_id','department_id','date','subject','title','status','from_date','received_date','due_date','priority'],used=cols.filter(k=>rows.some(x=>x[k]!=null)),thead=$('table').querySelector('thead');thead.innerHTML='<tr>'+used.map(k=>`<th data-key="${k}">${k.replaceAll('_',' ')}</th>`).join('')+'</tr>';thead.querySelectorAll('th').forEach(th=>th.onclick=()=>{if(sortKey===th.dataset.key)sortDir*=-1;else{sortKey=th.dataset.key;sortDir=1;}renderTable();});$('rowCount').textContent=rows.length+' matching records';$('table').querySelector('tbody').innerHTML=rows.slice(0,250).map(x=>'<tr>'+used.map(k=>`<td>${String(x[k]??'').replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;')}</td>`).join('')+'</tr>').join('');$('table').querySelectorAll('tbody tr').forEach((tr,i)=>tr.onclick=()=>{$('detail').textContent=JSON.stringify(rows[i],null,2);$('modal').style.display='grid';});}
['department','location','month','empStatus','recordStatus'].forEach(x=>$(x).addEventListener('change',draw));$('search').addEventListener('input',renderTable);
$('reset').onclick=()=>{['department','location','month','empStatus','recordStatus'].forEach(x=>$(x).value='');$('search').value='';sortKey='';sortDir=1;draw();};
$('export').onclick=()=>{const rows=filteredTableRows(),cols=[...new Set(rows.flatMap(x=>Object.keys(x)))],esc=v=>'"'+String(v??'').replaceAll('"','""')+'"',csv=[cols.map(esc).join(','),...rows.map(x=>cols.map(k=>esc(x[k])).join(','))].join('\n'),a=document.createElement('a');a.href=URL.createObjectURL(new Blob(['\ufeff',csv],{type:'text/csv;charset=utf-8'}));a.download='administration_records_export.csv';a.click();setTimeout(()=>URL.revokeObjectURL(a.href),1000);};
window.addEventListener('resize',draw);draw();window.__dashboardTest={data:D,filters,scopeEmployees,scoped,scopeRows,filteredTableRows,draw};
