// Run with Node, Playwright and a local Edge browser. All API traffic stays on loopback.
const {chromium}=require('playwright')
const assert=require('node:assert/strict')
const http=require('node:http')
const fs=require('node:fs')
const XLSX=require('../public/vendor/xlsx.full.min.js')
const csp=fs.readFileSync('public/_headers','utf8').split('Content-Security-Policy: ')[1].trim()
const errors=[]
const stock=()=>({tasks:[{id:'a',n:1,g:2,a:true,title:'급여 입금 확인'}],start:'2026-12-01',edits:{},progress:{},rules:{},off:[],work:[],annual:{},groups:['공통','상가','병원','아키디컬'],templates:Array(12).fill(''),guides:[],payments:[]})
let version=1,state=stock(),requests=0
function file(name,rows,sheet='Sheet1',bookType='xlsx'){
  const b=XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(b,XLSX.utils.aoa_to_sheet(rows),sheet)
  return {name,mimeType:'application/octet-stream',buffer:Buffer.from(XLSX.write(b,{type:'array',bookType}))}
}
const h=['입금일','입금자','금액']
const a=file('로컬전용_통장입금내역.xlsx',[h,['2026/12/1','SENSITIVE_PERSON',987654321],['2026/12/3','이름',440],['2026-12-04','이름',110]])
const b=file('로컬전용_병원비입금내역.xls',[h,['2026-12-01','SENSITIVE_PERSON',987654321],['2026/12/03','이름',441]],'Sheet1','xls')
const payroll=file('로컬전용_병원_급여대장(2026.12).xlsx',[['12월 급여대장'],['사번','성명','기본급'],[10,'SENSITIVE_PERSON',987654321]])
async function main(scenario,widths=[1350,390,320]){
 const {validState}=await import('../public/validate.js')
 const server=http.createServer(async(req,res)=>{
   const url=req.url
   res.setHeader('Cache-Control','no-store')
   res.setHeader('Content-Security-Policy',csp)
   if(url==='/api/workspace'){
     res.setHeader('Content-Type','application/json')
     if(req.method==='PUT'){
       const parts=[]
       for await (const chunk of req)parts.push(chunk)
       const body=Buffer.concat(parts).toString()
       const payload=JSON.parse(body)
       if(/로컬전용|SENSITIVE_PERSON|987654321|\.xlsx?|[a-f0-9]{64}/.test(body)||!validState(payload.data)){
         errors.push('privacy or validation error')
         res.writeHead(422);res.end();return
       }
       if(payload.version!==version){res.writeHead(409);res.end('{}');return}
       state=payload.data;requests++;version++
       res.end(JSON.stringify({version}));return
     }
     res.end(JSON.stringify({version,data:state}));return
   }
   const relative=url==='/'?'index.html':url.slice(1)
   if(!/^(vendor\/)?[.\w-]+\.(js|css|html)$/.test(relative)||!fs.existsSync('public/'+relative)){
     res.writeHead(404);res.end();return
   }
   res.setHeader('Content-Type',relative.endsWith('.html')?'text/html; charset=utf-8':relative.endsWith('.css')?'text/css':'text/javascript')
   res.end(fs.readFileSync('public/'+relative))
 })
 await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve))
 const origin='http://127.0.0.1:'+server.address().port
 const browser=await chromium.launch({channel:'msedge',headless:true,args:['--disable-background-networking']})
 try{
  for(const width of widths){
   state=stock();version=1
   async function open(){
    const p=await browser.newPage({viewport:{width,height:900}})
    p.setDefaultTimeout(8000)
    p.on('pageerror',e=>{errors.push(e.message);console.log(e.message.slice(0,200))})
    p.on('dialog',async d=>{if(d.type()==='alert')errors.push('alert '+d.message().slice(0,70));await d.accept()})
    await p.route('**/*',r=>r.request().url().startsWith(origin+'/')?r.continue():r.abort())
    await p.clock.setFixedTime(new Date('2026-12-23T02:00:00Z'))
    await p.goto(origin)
    await p.waitForSelector('body.ready')
    return p
   }
   const p=await open()
   const tab=n=>p.locator('#nav button').nth(n).click()
   const valid=async()=>{
     assert.deepEqual(errors,[])
     const w=await p.evaluate(()=>document.documentElement.scrollWidth)
     assert.ok(w<=width+1,'overflow '+w+' > '+width)
   }
   async function add(arr){
     await p.setInputFiles('#xl-files',arr)
     await p.waitForSelector('#xl-preview',{timeout:90000})
     await valid()
     await p.click('.xl-action .primary')
     await p.waitForFunction(()=>!ExcelInbox.busy&&document.querySelector('#syncStatus').dataset.state==='ok',{},{timeout:120000})
     await valid()
   }
   await tab(6)
   if(scenario){
     const before=requests
     await scenario({p,tab,open,add,width,file,valid,errors,writes:()=>requests-before})
     await valid()
     await p.close()
     continue
   }
   await add([a])
   assert.match(await p.innerText('.xl-card'),/병원비 입금내역 미등록/)
   await add([b,payroll])
   assert.equal(Object.keys(state.excel).length,3)
   assert.equal(state.xmatch['2026-12:2'].s,'review')
   assert.equal(Object.keys(state.xplan).length,2)
   assert.ok(await p.evaluate(()=>pool.filter(t=>t.title==='급여 입금 확인'&&t.raw==='2027-01-01'&&t.sheetKeys).length===1))
   if(process.env.SHOT)await p.screenshot({path:process.env.SHOT+'/xl-'+width+'.png',fullPage:true})
   await p.locator('#board').getByText('대조 결과 보기',{exact:true}).click()
   assert.match(await p.innerText('#xl-rows'),/세부 차이/)
   assert.match(await p.innerText('#xl-rows'),/원장만/)
   await p.click('#xl-ack')
   await p.waitForSelector('#syncStatus[data-state="ok"]')
   await p.reload()
   await p.waitForSelector('body.ready')
   assert.match(await p.innerText('#day-desk'),/입금 대조/)
   assert.match(await p.innerText('#day-desk'),/이체명단/)
   await valid()
   await tab(1)
   assert.match(await p.innerText('#board'),/입금 대조/)
   await tab(2)
   assert.match(await p.innerText('#month-day-2026-12-23'),/입금 대조/)
   assert.match(await p.innerText('#month-day-2026-12-23'),/근태/)
   assert.match(await p.innerText('#month-day-2026-12-28'),/과장 결재/)
   assert.match(await p.innerText('#month-day-2026-12-29'),/이사장 결재/)
   assert.match(await p.innerText('#month-day-2026-12-31'),/급여 입금 확인/)
   await valid()
   await p.locator('.month-event').filter({hasText:'입금 대조'}).first().click()
   await p.getByText('엑셀 자료 열기',{exact:true}).click()
   await p.locator('#board').getByText('대조 결과 보기',{exact:true}).click()
   await p.waitForSelector('#xl-rows')
   await p.keyboard.press('Escape')
   await p.setInputFiles('#xl-files',[a])
   await p.waitForSelector('#xl-preview')
   assert.ok(await p.locator('.xl-action .primary').isDisabled())
   await p.getByText('모두 취소').click()
   const p2=await open()
   await p2.locator('#nav button').nth(6).click()
   assert.doesNotMatch(await p2.innerText('#board'),/로컬전용/)
   assert.match(await p2.innerText('#board'),/대조 결과 보기/)
   await p2.close()
   await p.locator('.xl-card').filter({hasText:'입금 대조'}).getByText('자료·일정 설정').click()
   await p.uncheck('input[value="cash"]')
   await p.click('#xl-plan .primary')
   await tab(0)
   assert.match(await p.innerText('#day-finished'),/입금 대조/)
   await tab(6)
   await p.locator('.xl-doc').filter({hasText:'통장 입금내역'}).getByRole('button',{name:/등록됨/}).click()
   await p.click('#xl-delete')
   await p.waitForSelector('#syncStatus[data-state="ok"]')
   assert.equal(Object.keys(state.excel).length,2)
   assert.equal(Object.keys(state.xmatch).length,0)
   assert.match(await p.innerText('#board'),/통장 입금내역 미등록/)
   await tab(0)
   assert.doesNotMatch(await p.innerText('#day-finished'),/입금 대조/)
   await valid()
   console.log('PASS',width,requests)
   await p.close()
  }
 }finally{await browser.close();server.close()}
}
module.exports=main
if(require.main===module)main().catch(err=>{console.error(err.stack.slice(0,950));process.exit(1)})
