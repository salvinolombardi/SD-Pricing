const $=id=>document.getElementById(id);
const key=s=>String(s??'').normalize('NFC').toLowerCase().replace(/\s+/g,' ').trim();
const esc=s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const say=t=>$('msg').textContent=t;
let conf={},products=new Map(),pending={},undoLog=[];
let changeHandlers=new Set(),refreshTimer=null,refreshBusy=false,lastWriteAt=0;

const saveConf=()=>{Office.context.document.settings.set('sd-conf',conf);Office.context.document.settings.saveAsync();showConf()};
function showConf(){
 $('conf').innerHTML=Object.entries(conf).map(([s,c])=>`<div><b>${esc(s)}</b><span>(dòng ${c.row+1})</span><span>${esc(c.name.label)} → ${c.prices.map(p=>esc(p.label)).join(', ')||'<i>chưa chọn giá</i>'}</span><button data-del="${esc(s)}" aria-label="Bỏ sheet">Bỏ</button></div>`).join('');
}
const run=fn=>async()=>{try{say('Đang xử lý…');await Excel.run(fn)}catch(e){say('Lỗi: '+e.message+' (nếu đang nhập trong ô Excel, hãy nhấn Enter rồi thử lại)')}};

async function selected(ctx){
 const ws=ctx.workbook.worksheets.getActiveWorksheet();ws.load('name');
 const areas=ctx.workbook.getSelectedRanges().areas;areas.load('items/rowIndex,items/columnIndex,items/rowCount,items/columnCount,items/values');await ctx.sync();
 const cells=[];areas.items.forEach(a=>{if(a.rowCount>10||a.columnCount>30)throw new Error('Hãy chọn ô tiêu đề, không chọn cả cột hay cả hàng');
  for(let c=0;c<a.columnCount;c++){let r=a.rowCount-1;while(r>0&&a.values[r][c]==='')r--;const label=String(a.values[r][c]).trim();if(label||a.columnCount===1)cells.push({row:a.rowIndex+a.rowCount-1,col:a.columnIndex+c,label:label||'Cột '+(a.columnIndex+c+1)})}});
 return {sheet:ws.name,cells};
}

$('bName').onclick=run(async ctx=>{const {sheet,cells}=await selected(ctx);if(cells.length!==1)return say('Hãy chọn đúng một ô tiêu đề');
 const old=conf[sheet];conf[sheet]={row:cells[0].row,name:cells[0],prices:(old?.prices||[]).filter(p=>p.col!==cells[0].col)};reset();saveConf();say('Đã chọn cột tên')});
$('bPrice').onclick=run(async ctx=>{const {sheet,cells}=await selected(ctx),c=conf[sheet];if(!c)return say('Hãy chọn cột tên trước (nút 1)');
 c.prices=cells.filter(x=>x.col!==c.name.col);c.row=Math.max(c.row,...c.prices.map(p=>p.row));reset();saveConf();say('Đã chọn '+c.prices.length+' cột giá')});

async function used(ctx){
 const sheets=ctx.workbook.worksheets;sheets.load('items/name');
 await ctx.sync();
 const list=sheets.items.map(ws=>({ws,r:ws.getUsedRangeOrNullObject(true)}));
 list.forEach(x=>x.r.load('values,formulas,rowIndex,columnIndex'));
 await ctx.sync();
 return list.filter(x=>!x.r.isNullObject);
}

$('bAll').onclick=run(async ctx=>{
 const active=ctx.workbook.worksheets.getActiveWorksheet();active.load('name');
 const all=await used(ctx),src=conf[active.name];
 if(!src?.prices.length)return say('Hãy chọn đủ cột tên và cột giá ở sheet đang mở');
 let n=0;
 all.forEach(({ws,r})=>{if(ws.name===active.name)return;const v=r.values;
  for(let i=0;i<Math.min(v.length,40);i++){const j=v[i].findIndex(x=>key(x)===key(src.name.label));if(j<0)continue;
   let bottom=i;const prices=[];
   src.prices.forEach(p=>{for(let a=i;a<Math.min(v.length,i+3);a++){const b=v[a].findIndex((x,c)=>key(x)===key(p.label)&&!prices.some(q=>q.col===c+r.columnIndex));if(b>=0){prices.push({col:b+r.columnIndex,label:p.label});bottom=Math.max(bottom,a);break}}});
   if(prices.length){conf[ws.name]={row:bottom+r.rowIndex,name:{col:j+r.columnIndex,label:src.name.label},prices};n++}break;
  }
 });
 reset();saveConf();say('Đã áp dụng thêm cho '+n+' sheet. Hãy kiểm tra cấu hình.');
});

async function scan(ctx){
 const map=new Map();
 (await used(ctx)).forEach(({ws,r})=>{
  const c=conf[ws.name];if(!c)return;
  r.values.forEach((line,i)=>{
   const row=i+r.rowIndex;if(row<=c.row)return;
   const name=String(line[c.name.col-r.columnIndex]??'').trim(),k=key(name);
   if(!k||/^(tổng cộng|cộng|tổng tiền)$/.test(k))return;
   if(!map.has(k))map.set(k,{name,cells:{}});
   const cells=map.get(k).cells;
   c.prices.forEach(p=>{
    const j=p.col-r.columnIndex;
    if(j<0||j>=line.length)return;
    const f=r.formulas[i][j];
    (cells[key(p.label)]=cells[key(p.label)]||{label:p.label,list:[]}).list.push({
     sheet:ws.name,row,col:p.col,value:line[j]??'',formula:typeof f==='string'&&f.startsWith('=')
    });
   });
  });
 });
 return map;
}

function draw(){
 const q=key($('q').value),all=[...products].filter(([k])=>k.includes(q));
 $('count').textContent=products.size?`${products.size} sản phẩm · ${all.length} kết quả`:'Chưa tải dữ liệu';
 $('list').innerHTML=all.slice(0,200).map(([k,p])=>`<div class="p"><b>${esc(p.name)}</b>${Object.entries(p.cells).map(([f,x])=>{
  const open=x.list.filter(c=>!c.formula),vals=[...new Set(open.map(c=>String(c.value)))];
  return `<label>${esc(x.label)} · ${x.list.length} ô<input inputmode="decimal" data-k="${esc(k)}" data-f="${esc(f)}" value="${esc(pending[k]?.[f]??(vals.length===1?vals[0]:''))}" placeholder="${!open.length?'Ô công thức – không ghi':vals.length>1?'Nhiều mức giá khác nhau':''}" ${open.length?'':'disabled'}></label>`;
 }).join('')}</div>`).join('')+(all.length>200?'<p class="muted">Đang hiển thị 200 sản phẩm đầu. Hãy tìm để thu hẹp.</p>':'');
}
function reset(){products=new Map();pending={};draw()}

async function refreshFromExcel(message='Đã nhận thay đổi từ Excel'){
 if(refreshBusy||Date.now()-lastWriteAt<700)return;
 refreshBusy=true;
 try{
  await Excel.run(async ctx=>{products=await scan(ctx)});
  draw();if(products.size)say(message);
 }catch(e){say('Không thể tự tải lại: '+e.message+' · Hãy bấm Tải danh sách.')}
 finally{refreshBusy=false;}
}
function queueRefresh(){
 if(Date.now()-lastWriteAt<700)return;
 clearTimeout(refreshTimer);
 refreshTimer=setTimeout(()=>refreshFromExcel(),450);
}
async function attachWorksheetEvents(){
 try{
  await Excel.run(async ctx=>{
   const sheets=ctx.workbook.worksheets;
   sheets.load('items/id,items/name');
   await ctx.sync();
   for(const ws of sheets.items){
    if(changeHandlers.has(ws.id))continue;
    const handler=()=>queueRefresh();
    ws.onChanged.add(handler);
    changeHandlers.add(ws.id);
   }
   sheets.onAdded.add(async event=>{
    try{
     await Excel.run(async inner=>{
      const ws=inner.workbook.worksheets.getItem(event.worksheetId);
      ws.load('id');await inner.sync();
      if(!changeHandlers.has(ws.id)){
       ws.onChanged.add(()=>queueRefresh());
       changeHandlers.add(ws.id);
      }
     });
    }catch(e){/* sheet mới có thể chưa sẵn sàng; tải lại thủ công vẫn dùng được */}
   });
  });
 }catch(e){say('Tự cập nhật chưa được hỗ trợ ở phiên bản Excel này. Bạn vẫn có thể bấm Tải danh sách.')}
}

$('bLoad').onclick=run(async ctx=>{products=await scan(ctx);draw();say(products.size?'Đã tải '+products.size+' sản phẩm':'Chưa có dữ liệu, hãy chọn cột trước')});
$('q').oninput=draw;
$('list').oninput=e=>{const d=e.target.dataset;if(!d.k||!d.f)return;(pending[d.k]=pending[d.k]||{})[d.f]=e.target.value};
$('conf').onclick=e=>{const s=e.target.dataset.del;if(s){delete conf[s];reset();saveConf();say('Đã bỏ cấu hình sheet '+s)}};

function num(t){
 let s=String(t).replace(/[\s₫đ]/gi,'');
 if(/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(s))s=s.replace(/\./g,'').replace(',','.');
 else if(/^-?\d{1,3}(,\d{3})+(\.\d+)?$/.test(s))s=s.replace(/,/g,'');
 else s=s.replace(',','.');
 return s===''?NaN:Number(s);
}
$('bWrite').onclick=run(async ctx=>{
 const fresh=await scan(ctx),log=[];let bad=0;
 Object.entries(pending).forEach(([k,fs])=>Object.entries(fs).forEach(([f,t])=>{
  const v=num(t);if(!Number.isFinite(v)){bad++;return}
  fresh.get(k)?.cells[f]?.list.forEach(c=>{
   if(c.formula||String(c.value)===String(v)||Number(c.value)===v)return;
   ctx.workbook.worksheets.getItem(c.sheet).getCell(c.row,c.col).values=[[v]];
   log.push(c);
  });
 }));
 lastWriteAt=Date.now();
 await ctx.sync();
 if(log.length)undoLog=log;
 pending={};products=await scan(ctx);draw();
 say('Đã ghi '+log.length+' ô'+(bad?', bỏ qua '+bad+' giá trị không hợp lệ':''));
});
$('bUndo').onclick=run(async ctx=>{
 if(!undoLog.length)return say('Không có gì để hoàn tác');
 undoLog.forEach(c=>ctx.workbook.worksheets.getItem(c.sheet).getCell(c.row,c.col).values=[[c.value]]);
 lastWriteAt=Date.now();await ctx.sync();
 const n=undoLog.length;undoLog=[];products=await scan(ctx);draw();say('Đã trả lại '+n+' ô');
});

Office.onReady(async info=>{
 if(info.host!==Office.HostType.Excel)return say('Hãy mở SD Pricing bên trong Excel.');
 conf=Office.context.document.settings.get('sd-conf')||{};
 showConf();
 $('live').textContent='ĐANG KẾT NỐI EXCEL';
 await attachWorksheetEvents();
 try{await Excel.run(async ctx=>{products=await scan(ctx)});draw();if(products.size)say('Đã kết nối workbook · '+products.size+' sản phẩm');}
 catch(e){say('Đã kết nối Excel. Hãy chọn cột và tải danh sách để bắt đầu.');}
});
