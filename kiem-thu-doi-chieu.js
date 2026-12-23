// Kiểm thử trang đối chiếu bằng sinh viên giả. Cần Node và Google Chrome.
// Chạy: node kiem-thu-doi-chieu.js [đường dẫn trang.html]   (CHROME=... nếu Chrome nằm chỗ khác)
const fs=require('fs'),os=require('os'),path=require('path'),http=require('http'),{spawn}=require('child_process')
const page=process.argv[2]||path.join(__dirname,'index.html')
const chrome=process.env.CHROME||'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome'

// Hàm này chạy bên trong trang, thao tác như người dùng
async function tests(){
  const $=s=>document.querySelector(s), log=[], asked=[]
  let answer=true, blob
  window.confirm=m=>(asked.push(m),answer);window.alert=m=>{throw Error(m)}
  URL.createObjectURL=b=>(blob=b,'#');HTMLAnchorElement.prototype.click=()=>{}
  const eq=(a,b,what)=>{if(JSON.stringify(a)!==JSON.stringify(b)) throw Error(`${what}: nhận ${JSON.stringify(a)}, cần ${JSON.stringify(b)}`)}
  const until=async f=>{for(let i=0;i<500;i++){if(f())return;await new Promise(r=>setTimeout(r,20))}throw Error('Quá thời gian chờ')}
  const fire=(el,v)=>{el.value=v;el.dispatchEvent(new Event('change',{bubbles:true}))}
  const upload=async(id,data)=>{
    const wb=XLSX.utils.book_new(), el=$('#f-'+id), dt=new DataTransfer()
    if(typeof data!=='string') XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(data),'S')
    dt.items.add(typeof data==='string'?new File([data],'t.csv'):new File([XLSX.write(wb,{type:'array',bookType:'xlsx'})],'t.xlsx'))
    el.files=dt.files;el.dispatchEvent(new Event('change'));await until(()=>!el.files.length)
  }
  const roster=ids=>[['STT','Mã sinh viên','Họ và tên','Lớp'],...ids.map((id,i)=>[i+1,id,'SV '+id,'L'])]
  const quiz=(q,list)=>[['Quiz Name','ZipGrade ID','Num Questions','Num Correct'],...list.map(([id,n])=>[q,id,50,n])]
  const both=async list=>{await upload(0,quiz('a',list));await upload(1,quiz('b',list))}
  const row=i=>[...$('#rows').rows[i].cells].slice(4,11).filter((_,j)=>j!==5).map(c=>c.querySelector('input')?.value??c.textContent)
  const cell=(i,f)=>$('#rows').rows[i].querySelector(`[data-f="${f}"]`)
  const book=async()=>{blob=null;$('#export').click();await until(()=>blob);return XLSX.read(await blob.arrayBuffer()).Sheets}
  const test=async(name,f)=>{try{await f();log.push('ok   '+name)}catch(e){log.push('FAIL '+name+' | '+e.message)}}
  const start=()=>upload('roster',roster(['26.0001','26.0002','26.0003']))

  await test('điểm khớp được chuyển, điểm lệch để trống',async()=>{
    await start();await upload(0,quiz('a',[[260001,39],[260002,37],[260003,20]]));await upload(1,quiz('b',[[260003,20],[260001,39],[260002,38]]))
    eq(row(0),['39','7,5','39','7,5','7,5','Khớp'],'dòng 1');eq(row(1),['37','7','38','7','','Lệch 1 câu'],'dòng 2')
    const s=(await book()).BangKQ;eq([s.I11.v,s.J11.v,s.I12.v,s.J12.v],[39,7.5,'',''],'Excel')
  })
  await test('mã tô sai được gợi ý và gán đúng người',async()=>{
    await start();await both([[260001,39],[260002,37],[270003,20]])
    eq($('#issues select').selectedOptions[0].textContent,'SV 26.0003','gợi ý');$('[data-assign]').click()
    eq(row(2),['20','3','20','3','3','Khớp'],'dòng 3')
  })
  await test('trùng bài và thiếu bài đều bị báo',async()=>{
    await start();await upload(0,quiz('a',[[260001,39],[260002,37]]));await upload(1,quiz('b',[[260001,39],[260001,39]]))
    eq([row(0)[5],row(1)[5],row(2)[5]],['CB2 có nhiều bài cùng mã','Thiếu điểm CB2','Không có bài'],'trạng thái')
  })
  await test('1. bài không mã không giữ cách gán của file cũ',async()=>{
    await start();await both([['',30],[260002,40]])
    for(let i=0;i<2;i++){$('#issues select').value='0';$('[data-assign]').click()}
    eq(row(0)[5],'Khớp','sau khi gán');await both([['',45],['',30],[260002,40]]);eq(row(0)[5],'Không có bài','sau khi nạp file mới')
  })
  await test('2. file mới thay số nhập tay, có hỏi trước',async()=>{
    await start();await both([[260001,40]]);fire(cell(0,0),'39');fire(cell(0,1),'39');eq(row(0)[0],'39','số nhập tay')
    answer=false;await upload(0,quiz('a',[[260001,41]]));eq(row(0)[0],'39','khi bấm Hủy')
    answer=true;asked.length=0;await both([[260001,41]]);eq(asked.length,2,'số lần hỏi');eq(row(0),['41','8','41','8','8','Khớp'],'sau khi nạp')
  })
  await test('3. số câu đúng ngoài khoảng không thành điểm',async()=>{
    await start();await both([[260001,51],[260002,50],[260003,0]])
    eq(row(0),['51','','51','','','SCĐ ngoài khoảng cho phép'],'51/50');eq(row(1)[4],'10','50/50');eq(row(2)[4],'0','0/50')
    const s=(await book()).BangKQ;eq([s.F11.v,s.I11.v,s.J11.v,s.J12.v,s.J13.v],['','','',10,0],'Excel')
  })
  await test('4. danh sách CSV giữ nguyên ngày và mã',async()=>{
    await upload('roster','NGÀY THI:,05/12/2026\nSTT,Mã sinh viên,Họ và tên,Lớp\n1,0602140335,An,L\n2,,Bình,L\n')
    eq([$('#m-date').value,cell(0,'id').value,$('#rows').rows.length],['2026-12-05','0602140335',2],'CSV')
  })
  await test('5. chọn nhầm danh sách lớp không làm trang phình ra',async()=>{
    await upload('roster',roster(Array.from({length:300},(_,i)=>'99'+(1000+i))));await both(Array.from({length:300},(_,i)=>[551000+i,30]))
    const n=document.querySelectorAll('option').length;if(n>7000) throw Error(n+' lựa chọn');eq($('#h-issues').textContent,'Cần xử lý: 300 mục','số mục')
  })
  await fetch('/done',{method:'POST',body:log.join('\n')})
}

const html=fs.readFileSync(page,'utf8'), at=html.lastIndexOf('</body>')
const tmp=fs.mkdtempSync(path.join(os.tmpdir(),'kiem-thu-'))
let browser
const end=(text,code)=>{console.log(text);process.exitCode=code;browser.once('exit',()=>fs.rmSync(tmp,{recursive:true,force:true,maxRetries:5}));browser.kill();server.close();server.closeAllConnections();clearTimeout(timer)}
const server=http.createServer((q,r)=>{
  if(q.method!=='POST') return r.end(q.url==='/'?html.slice(0,at)+`<script>(${tests})()</script>`+html.slice(at):'')
  let b='';q.setEncoding('utf8').on('data',d=>b+=d).on('end',()=>{r.end();end(b,/^FAIL/m.test(b)?1:0)})
}).listen(0,'127.0.0.1',()=>{browser=spawn(chrome,['--headless','--no-first-run','--user-data-dir='+tmp,`http://127.0.0.1:${server.address().port}/`],{stdio:'ignore'})})
const timer=setTimeout(()=>end('FAIL quá 60 giây chưa xong',1),60000)
