// Payroll printouts and statutory lookups are references. A run of names,
// employee numbers, or tax brackets is never evidence of a writable table.
;(()=>{
  'use strict'
  const {decode_col}=XLSX.utils
  function detect({ws,kind,first,last,value:v,groups,block}){
    if(groups.length||!['payroll','tax'].includes(kind))return groups
    function outline(title,cols,start,end,predicate){
      const points=[]
      for(let r=Math.max(first,start);r<=Math.min(last,end);r++){
        if(ws['!rows']?.[r-1]?.hidden)continue
        for(const c of cols){
          const cell=ws[c+r]
          if(!cell||ws['!cols']?.[decode_col(c)]?.hidden||cell.t==='e'||!predicate(cell,c,r))continue
          points.push(c+r)
        }
      }
      if(points.length)groups.push({role:'outline',title,points,rows:[],keys:[],inputs:[],inferred:true,readOnly:true,method:'withholding'})
      return groups
    }
    const numeric=cell=>cell.t==='n'&&Number.isFinite(cell.v)
    const heading=cell=>cell.t==='s'&&!!cell.v
    if(v('B',4)==='성명'&&/^수령확인/.test(v('C',4)))
      return outline('수령 확인란',['C','G','K','O'],4,last,(_,c,r)=>/^수령확인/.test(v(c,r)))
    if(v('B',19)==='관계코드'&&v('F',19)==='기본'&&v('M',19)==='보험료')
      return outline('소득공제 항목',['F','M','O','S'],19,19,heading)
    if(v('A',2)==='연금보험료공제'&&v('D',2)==='근무지구분')
      return outline('연금보험료 공제 구분',['D'],3,9,(_,c,r)=>/연금|보험료/.test(v(c,r)))
    if(/보험료부과구분부호/.test(v('A',1))&&v('B',3)==='부과범위')
      return outline('보험료 부과 구분',['F'],6,12,heading)
    if(v('A',1)==='성명'&&/부과/.test(v('C',1))){
      const cols=['F','G','H','J','K','L'].filter(c=>/연간보수총액|월평균보수/.test(v(c,1)))
      outline('보험별 보수 내역',cols,2,last,numeric)
      return groups.length?groups:outline('보험별 보수 항목',cols,1,1,heading)
    }
    if((v('A',3)==='지급월'&&v('C',3)==='총인원')||(v('B',3)==='지급월'&&v('D',3)==='총인원'))
      return outline('월별 지급 인원',[v('A',3)==='지급월'?'C':'D'],4,23,numeric)
    if(v('B',3)==='성명'&&v('C',3)==='부서명'&&v('B',8)==='급여')
      return outline('급여 명세',['C'],8,8,numeric)
    if(v('B',8)==='월'&&v('I',8)==='소득세'&&v('R',8)==='차인지급액')
      return outline('월별 차인지급액',['R'],9,20,numeric)
    if(v('B',1)==='사원코드'&&v('J',1)==='총급여'&&v('Z',1)==='결정소득세'&&/차감/.test(v('AD',1)))
      return outline('연말정산 차감세액',['AD'],4,last,(cell,c,r)=>numeric(cell)&&(r-4)%3===0)
    if(/퇴직/.test(v('A',1))&&v('B',86)==='구분')
      return outline('퇴직소득 계산 기준',['D','E','F','G'],87,88,numeric)
    if(/^월급여액/.test(v('A',3))&&/공제대상가족/.test(v('C',3)))
      return outline('근로소득 간이세액표 · 월급여액',['A'],6,last,numeric)
    if(v('A',7)==='성명'&&v('H',7)==='부서'&&v('Q',7)==='성명')
      return outline('급여 명세 합계',['D','T','AJ'],20,last,(cell,c,r)=>(r-20)%24===0&&/^SUM\(/i.test(cell.f))
    if(v('B',2)==='보장성보험료'&&v('C',2)==='신용카드'&&v('D',2)==='직불카드')
      return outline('공제 대상 카드 사용액',['C','D'],3,last,numeric)
    // Only existing amount cells backed by a matching contiguous SUM.
    function settlement(title,cols,start,end){
      const summed=cols.filter(c=>ws[c+(end+1)]?.f?.replace(/[\s$]/g,'').toUpperCase()===`SUM(${c}${start}:${c}${end})`)
      const add=block(title)
      for(let r=start;r<=end;r++){
        const amounts=summed.filter(c=>ws[c+r]&&numeric(ws[c+r]))
        if(amounts.length)add(r,amounts,amounts,amounts[0])
      }
      return groups.length?groups:outline(title,cols,start,end,numeric)
    }
    if(v('A',2)==='납부일'&&v('C',2)==='총세금'&&v('E',2)==='현금납부')
      return settlement('세금 납부 내역',['C','D','E'],3,5)
    if(/연말/.test(v('B',1))&&v('C',3)==='소득세'&&v('D',3)==='지방소득세'&&v('B',13)==='계')
      return settlement('연말정산 세액',['C','D'],4,12)
    return groups
  }
  self.WithholdingBlocks={detect}
})()
