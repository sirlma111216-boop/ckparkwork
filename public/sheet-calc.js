// Local display only. Never write these values to a workbook or treat a
// stale cached formula as input to another formula. Unknown syntax fails
// closed, including external books, dynamic links, arrays and named ranges.
;(()=>{
  'use strict'
  const fail=()=>{throw Error('Use Excel to recalculate')}
  const check=v=>{if(!v)fail()}
  const decimal=/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?$/
  const blank=v=>v===undefined||v===null
  function number(v){
    if(blank(v))return 0
    if(typeof v==='boolean')return +v
    if(typeof v==='string'&&decimal.test(v.trim()))v=Number(v)
    check(Number.isFinite(v))
    return v
  }
  function round(n,d,kind){
    d=Math.trunc(d)
    check(Math.abs(d)<=15)
    const shift=(x,e)=>{
      const [s,p=0]=String(x).split('e')
      return Number(s+'e'+(+p+e))
    }
    // Work in decimal exponents and use Excel's half-away-from-zero rule.
    const x=+shift(Math.abs(n),d).toPrecision(15)
    const result=kind==='ROUNDUP'?Math.ceil(x):kind==='ROUND'?Math.round(x):Math.floor(x)
    return Math.sign(n)*shift(result,-d)
  }
  function compare(a,b,op){
    if(blank(a))a=typeof b==='string'?'':typeof b==='boolean'?false:0
    if(blank(b))b=typeof a==='string'?'':typeof a==='boolean'?false:0
    if(typeof a==='string')a=a.toUpperCase()
    if(typeof b==='string')b=b.toUpperCase()
    if(typeof a!==typeof b){
      const rank=x=>typeof x==='boolean'?3:typeof x==='string'?2:1
      a=rank(a);b=rank(b)
    }
    return op==='='?a===b:op==='<>'?a!==b:op==='>'?a>b:op==='>='?a>=b:op==='<'?a<b:a<=b
  }
  function datePart(v,old,kind){
    const d=Math.floor(number(v))
    check(d>=0&&d<2958466)
    if(!old&&(d===60||d===0))return kind==='YEAR'?1900:kind==='MONTH'?d===60?2:1:d===60?29:0
    const dt=new Date((d-25569+(old?1462:d<60?1:0))*86400000)
    check(dt.getUTCFullYear()<=9999)
    return kind==='YEAR'?dt.getUTCFullYear():kind==='MONTH'?dt.getUTCMonth()+1:dt.getUTCDate()
  }
  function dateSerial(year,month,day,old){
    year=Math.trunc(year);month=Math.trunc(month);day=Math.trunc(day)
    check(year>=0&&year<10000&&Math.abs(month)<120000&&Math.abs(day)<3000000)
    if(year<1900)year+=1900
    // Excel counts a fictitious leap day before March 1900. Apply the
    // offset before rolling the requested day past either end of a month.
    const first=Date.UTC(year,month-1,1)/86400000+25569
    const serial=first-(old?1462:first<=60?1:0)+day-1
    check(serial>=0&&serial<2958466-(old?1462:0))
    return serial
  }
  const order={'=':1,'<>':1,'>':1,'<':1,'>=':1,'<=':1,'+':2,'-':2,'*':3,'/':3,'^':4}
  const address=/^\$?([A-Z]{1,3})\$?([1-9]\d{0,6})$/i
  function coords(s){
    const m=address.exec(s)
    check(m)
    let c=0
    for(const ch of m[1].toUpperCase())c=c*26+ch.charCodeAt(0)-64
    check(c<=16384&&+m[2]<=1048576)
    return [+m[2],c]
  }
  function column(c){
    let a=''
    while(c>0){
      c--
      a=String.fromCharCode(65+c%26)+a
      c=Math.floor(c/26)
    }
    return a
  }
  // Parse into a limited expression tree to permit lazy IF branches.
  function parse(formula){
    check(typeof formula==='string'&&formula.length<=2048)
    const f=formula.trim().replace(/^=/,'')
    const lexer=/\s*("(?:[^"]|"")*"|'(?:[^']|'')*'!|[\p{L}\d_.]+!|\$?[A-Za-z]{1,3}\$?[1-9]\d*(?![\w.])|[a-z_][\w.]*|(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?|>=|<=|<>|[-+*/^(),:%=<>])/iyu
    const tokens=[]
    while(lexer.lastIndex<f.length){
      const m=lexer.exec(f)
      check(m&&tokens.length<384)
      tokens.push(m[1])
    }
    let i=0
    const take=t=>{if(tokens[i]===t){i++;return true}return false}
    function expression(depth=0,min=1){
      check(depth<40)
      let t=tokens[i++],node
      check(t)
      if(t==='('){
        node=expression(depth+1)
        check(take(')'))
      }else if(t==='+'||t==='-'){
        node={op:'sign',t,arg:expression(depth+1,5)}
      }else if(t.startsWith('"'))node={literal:t.slice(1,-1).replace(/""/g,'"')}
      else if(decimal.test(t))node={literal:Number(t)}
      else if(/^(TRUE|FALSE)$/i.test(t))node={literal:t.toUpperCase()==='TRUE'}
      else if(take('(')){
        const args=[expression(depth+1)]
        while(take(','))args.push(expression(depth+1))
        check(take(')'))
        node={op:'function',name:t.toUpperCase(),args}
      }else{
        let name
        if(t.endsWith('!')){
          name=t.startsWith("'")?t.slice(1,-2).replace(/''/g,"'"):t.slice(0,-1)
          check(name&&!/[\[\]:]/.test(name))
          t=tokens[i++]
        }
        const [r,c]=coords(t)
        if(take(':')){
          const [endR,endC]=coords(tokens[i++])
          check(endR>=r&&endC>=c&&(endR-r+1)*(endC-c+1)<=25000)
          node={op:'range',name,r,c,endR,endC}
        }else node={op:'cell',name,addr:column(c)+r}
      }
      while(take('%'))node={op:'%',arg:node}
      while(Object.hasOwn(order,tokens[i])&&order[tokens[i]]>=min){
        const op=tokens[i++]
        node={op,left:node,right:expression(depth+1,order[op]+1)}
      }
      return node
    }
    const root=expression()
    check(i===tokens.length)
    return root
  }
  function create(wb,{edits=[],sheet,copyTo,clearOnCopy=[],old=!!wb.Workbook?.WBProps?.date1904}={}){
    const names=new Map((wb.SheetNames||Object.keys(wb.Sheets)).map(s=>[s.toUpperCase(),s]))
    const source=name=>name===copyTo?sheet:name
    const ws=name=>wb.Sheets[source(name)]
    const resolve=(name,local)=>{
      if(name===undefined)return local
      const match=names.get(name.toUpperCase())
      check(match)
      return match
    }
    const overrides=new Map(),memo=new Map()
    const key=(name,addr)=>name+'\0'+addr
    const target=copyTo||sheet
    if(copyTo)for(const a of clearOnCopy)overrides.set(key(target,a),'')
    for(const e of edits){
      const name=e.sheet||sheet
      overrides.set(key(name===sheet?target:name,e.addr),e.raw)
    }
    const changed=overrides.size>0||!!copyTo
    const pending=Symbol(),bad=Symbol()
    // Bounds apply across a render, including malicious repeated ranges.
    let budget=400000
    function cell(name,addr,depth){
      check(--budget>=0&&depth<64)
      const id=key(name,addr)
      if(overrides.has(id)){
        const v=overrides.get(id)
        return v===''?undefined:v
      }
      const c=ws(name)?.[addr]
      if(!c||c.t==='z'&&!c.f&&!c.F)return undefined
      if(memo.has(id)){
        const cached=memo.get(id)
        check(cached!==pending&&cached!==bad)
        return cached
      }
      if(!changed&&!blank(c.v)||!c.f&&!c.F){
        check(c.t!=='e')
        return c.v
      }
      memo.set(id,pending)
      try{
        check(c.f&&!c.F)
        const result=evaluate(parse(c.f),name,depth+1)
        const v=blank(result)?0:result
        check(typeof v==='string'||typeof v==='boolean'||Number.isFinite(v))
        memo.set(id,v)
        return v
      }catch{
        memo.set(id,bad)
        fail()
      }
    }
    function evaluate(node,name,depth){
      check(--budget>=0&&depth<80)
      const sub=n=>evaluate(n,name,depth+1)
      const {op}=node
      if(!op)return node.literal
      if(op==='cell')return cell(resolve(node.name,name),node.addr,depth+1)
      if(op==='sign')return (node.t==='-'?-1:1)*number(sub(node.arg))
      if(op==='%')return number(sub(node.arg))/100
      if(op==='function'){
        let {name:fn,args}=node
        const num=i=>number(sub(args[i]))
        if(fn==='IF'){
          check(args.length===2||args.length===3)
          const condition=sub(args[0])
          check(typeof condition!=='string')
          return condition?sub(args[1]):args.length===3?sub(args[2]):false
        }
        if(fn==='ROUND'||fn==='ROUNDUP'||fn==='ROUNDDOWN'||fn==='TRUNC'){
          check(args.length===2||fn==='TRUNC'&&args.length===1)
          return round(num(0),args.length===1?0:num(1),fn)
        }
        if(fn==='ABS'||fn==='INT'){
          check(args.length===1)
          return fn==='ABS'?Math.abs(num(0)):Math.floor(num(0))
        }
        if(fn==='YEAR'||fn==='MONTH'||fn==='DAY'){
          check(args.length===1)
          return datePart(num(0),old,fn)
        }
        if(fn==='DATE'){
          check(args.length===3)
          return dateSerial(num(0),num(1),num(2),old)
        }
        const subtotal=fn==='SUBTOTAL'
        if(subtotal){
          const code=num(0)
          check(Number.isInteger(code)&&args.length>1)
          fn=({1:'AVERAGE',2:'COUNT',3:'COUNTA',4:'MAX',5:'MIN',9:'SUM'})[code>100?code-100:code]
          args=args.slice(1)
        }
        check(['SUM','COUNT','COUNTA','MIN','MAX','AVERAGE'].includes(fn))
        let count=0,nonempty=0,total=0,min=Infinity,max=-Infinity
        function add(v,ref){
          if(blank(v))return
          nonempty++
          if(ref&&typeof v!=='number'||fn==='COUNTA')return
          v=number(v)
          total+=v;count++
          min=Math.min(v,min);max=Math.max(v,max)
        }
        for(const a of args){
          if(subtotal){
            // Do not approximate filtered or hidden rows. The worksheet
            // reader cannot always distinguish filters from manual hiding.
            check(a.op==='range'&&!ws(resolve(a.name,name))['!autofilter'])
          }
          if(a.op!=='range'){
            add(sub(a),a.op==='cell')
            continue
          }
          const rangeSheet=resolve(a.name,name)
          for(let c=a.c;c<=a.endC;c++){
            const letter=column(c)
            for(let r=a.r;r<=a.endR;r++){
              const addr=letter+r
              if(subtotal){
                const tab=ws(rangeSheet)
                check(!tab['!rows']?.[r-1]?.hidden)
                if(/\bSUBTOTAL\s*\(/i.test(tab[addr]?.f||'')){check(--budget>=0);continue}
              }
              add(cell(rangeSheet,addr,depth+1),true)
            }
          }
        }
        if(fn==='SUM')return total
        if(fn==='COUNT')return count
        if(fn==='COUNTA')return nonempty
        if(fn==='AVERAGE'){check(count);return total/count}
        return count?fn==='MAX'?max:min:0
      }
      check(Object.hasOwn(order,op))
      const a=sub(node.left),b=sub(node.right)
      if(order[op]===1)return compare(a,b,op)
      const x=number(a),y=number(b)
      if(op==='^'&&!x&&!y)fail()
      const v=op==='+'?x+y:op==='-'?x-y:op==='*'?x*y:op==='/'?x/y:x**y
      check(Number.isFinite(v))
      return v
    }
    return (name,addr)=>{
      const local=name===sheet?target:name
      const c=ws(local)?.[addr],id=key(local,addr)
      if(overrides.has(id))return {value:overrides.get(id),stale:false}
      if(!c||!c.f&&!c.F||!changed&&!blank(c.v))return {value:c?.v,stale:false}
      try{return {value:cell(local,addr,0),stale:false}}
      catch{return {value:c.v,stale:true}}
    }
  }
  self.SheetCalc={create}
})()
