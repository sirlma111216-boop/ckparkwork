// Runs inside the local workbook worker. Never return filenames, sheet text or cell values.
;(() => {
  'use strict'
  const clean = value => String(value ?? '').normalize('NFKC').replace(/\s+/g, '')
  const rules = [
    ['manual', /인수인계|업무매뉴얼|업무메뉴얼/],
    ['feeTotal', /관리비.*(?:총괄|총계)|(?:부과|관리비)총괄/],
    ['feeDetail', /관리비.*(?:명세|점포|상세|개별)|점포별|관리비고지/],
    ['cash', /현금(?:수입|수납|매출)/],
    ['receipt', /병원비|계좌입금내역|수납(?:내역|장부|대장)|정산장부|진료비입금/],
    ['bank', /통장(?:입출금|거래|입금|내역)|은행(?:거래|입금|내역)|계좌거래내역|입출금내역/],
    ['carePay', /간병(?:료|비).*(?:지급|내역|정산|신고)|사업소득.*간병/],
    ['careWork', /간병.*(?:근무|근태|현황)|간병인일지/],
    ['transfer', /이체(?:리스트|내역|명단|목록|자료|등록|결과)|급여(?:송금|송부|이체)/],
    ['pension', /퇴직연금|연금부담금/],
    ['insurance', /(?:4|사)대보험|보험료(?:내역|산출|고지|납부)|건강보험고지/],
    ['tax', /원천세|원천징수|사업소득(?:신고|내역)|연말정산|일용근로소득/],
    ['staff', /입[·,./ㆍ・및]?퇴사|입사자|퇴사자|인사발령|직원명부/],
    ['attendance', /근태|출근부|출퇴근|근무표|근태대장/],
    ['payroll', /급여|위하고|WEHAGO|임금대장|월급명세/i],
    ['report', /일일(?:업무)?보고|업무일지|총무과일보/],
    ['ledger', /경리일[보지]|자금일보|자금일지/],
    ['card', /법인카드|카드(?:승인|청구|사용|이용)|이용대금청구/],
    ['expense', /지출(?:결의|품의|결재)|품의서|(?:월말|말일)결재|고정지출/],
    ['monthly', /수입[·,./ㆍ・과및]?지출|수지내역|월별손익/],
    ['sales', /매입[·,./ㆍ・과및]?매출|매출장|매입장/]
  ]
  const kindOf = value => rules.find(([, pattern]) => pattern.test(value))?.[0]
  const accountKinds = ['bank', 'receipt', 'cash']
  function shape(text, rows) {
    if (/전일잔액/.test(text) && /금일잔액|당일잔액/.test(text)) return 'ledger'
    // The combined receipt workbook also contains a separate cash tab.
    for (const row of rows) {
      if (row.includes('입금일') && row.includes('병원비총계') && row.some(x => x.includes('정산')))
        return row.some(x => /수납일|출금액|마감일|입금자1/.test(x)) ? 'bank' : 'receipt'
    }
    if (rows.some(row => row.includes('양방현금') && row.includes('한방현금'))) return 'cash'
    if (/근무|병실/.test(text) && /간병/.test(text) && /환자수/.test(text)) return 'careWork'
    if (/이체|은행코드/.test(text) && /계좌/.test(text)) return 'transfer'
    if (/기본급/.test(text) && /차인지급액|공제|수당|실수령/.test(text)) return 'payroll'
    if (/출근/.test(text) && /퇴근|사원번호/.test(text)) return 'attendance'
    if (/입사일/.test(text) && /퇴사일/.test(text)) return 'staff'
    if (/공급가/.test(text) && /부가세/.test(text) && /거래처/.test(text)) return 'sales'
    if (/카드번호/.test(text) && /청구금액|승인번호/.test(text)) return 'card'
    for (const row of rows) {
      if (row.some(x => /^(?:입금|거래|수납)?(?:날짜|일|일자|일시)$/.test(x)) &&
          row.some(x => /^(?:입금자|입금인|송금인|보낸분|보내신분)(?:성?명)?(?:\(보호자\))?$/.test(x)) &&
          row.some(x => /^(?:입금액|입금금액|금액|수납액|수납금액|총계)(?:\(원\))?$/.test(x))) return 'deposit'
    }
  }

  // Inspect real header cells rather than allocating a matrix from the sheet's used range.
  function inspect(wb) {
    const rows = [], titles = []
    let refError = false, hasValues = false
    for (const [index,name] of wb.SheetNames.entries()) {
      const ws = wb.Sheets[name], lines = []
      if (!ws) continue
      if (index >= 32 && refError) break
      for (const key in ws) {
        if (key.startsWith('!')) continue
        const cell = ws[key]
        if (!cell) continue
        if ((cell.t === 'e' && cell.v === 23) || cell.f?.includes('#REF!')) refError = true
        if (cell.f || (cell.v !== null && cell.v !== undefined && cell.v !== '')) hasValues = true
        if (index >= 32 || typeof cell.v !== 'string' || cell.v.length > 200) continue
        const address = /^[A-Z]{1,2}([1-9]|[12]\d|30)$/.exec(key)
        if (!address) continue
        const row = +address[1], value = clean(cell.v)
        if (!value) continue
        ;(lines[row] ||= []).push(value)
        if (row <= 4) titles.push(value)
      }
      rows.push(...lines.filter(Boolean))
    }
    return {rows,titles,hasValues,refError}
  }

  function monthString(y,m) {
    return (y.length === 2 ? '20'+y : y)+'-'+m.padStart(2,'0')
  }
  function readMonth(s) {
    const match = /(?:^|\D)((?:19|20|21)\d\d|\d\d)[년._/-](1[0-2]|0?[1-9])(?!\d)/.exec(s) ||
      /(?:^|\D)((?:19|20|21)\d\d)(0[1-9]|1[0-2])(?:[0-3]\d)?(?!\d)/.exec(s) ||
      /(?:^|\D)(\d\d)(0[1-9]|1[0-2])월/.exec(s)
    return match && monthString(match[1],match[2])
  }
  function invalidDay(s) {
    for (const [,y,m,d] of s.matchAll(/((?:19|20|21)\d\d)[년.-](\d{1,2})[월.-](\d{1,2})(?!\d)/g)) {
      const date = new Date(Date.UTC(+y,+m-1,+d))
      if (date.getUTCMonth()+1 !== +m || date.getUTCDate() !== +d) return true
    }
    return false
  }
  function period(kind, name, folder, titles, sheets, fallback, warnings) {
    const named = readMonth(name)
    if (kind === 'manual') return fallback
    const dates = new Set(sheets.filter(s => !/^\d{1,2}[.-]\d{1,2}$/.test(s)).map(readMonth).filter(Boolean))
    const monthHeadings = titles.filter(s => /(?:19|20|21)\d\d년\d{1,2}월|귀속|대상기간|산출기간|부과기간|급여대장|납부내역/.test(s))
    const months = new Set(monthHeadings.map(readMonth).filter(Boolean))
    if (monthHeadings.some(invalidDay)) warnings.push('본문에 달력에 없는 날짜가 있습니다. 기간을 확인하세요.')
    // Multi-month receipt registers and personnel histories are reused across periods.
    const ongoing = accountKinds.includes(kind) || ['staff','ledger','careWork','pension'].includes(kind)
    if (named && months.size && !months.has(named) && !ongoing)
      warnings.push('파일명과 본문에 적힌 월이 다릅니다. 귀속월과 처리월을 확인하세요.')
    if (named && dates.size === 1 && !dates.has(named) && !ongoing && kind !== 'tax' && !months.size)
      warnings.push('파일명과 시트의 기준월이 다릅니다. 대상 기간을 확인하세요.')
    const folderMonth = readMonth(folder.at(-1) || '')
    if (named && folderMonth && named !== folderMonth && ['feeTotal','feeDetail'].includes(kind)) {
      // A reused filename can still contain last month's label. Do not infer
      // the month from a parent directory alone or a partial date range.
      if (/^\d{4}[년._-]\d{1,2}월?$/.test(folder.at(-1)) && months.size === 1 && months.has(folderMonth)) {
        warnings.push('파일명과 달리 본문과 월 폴더가 일치해 '+folderMonth+'월로 분류했습니다.')
        return folderMonth
      }
      warnings.push('관리비 폴더와 파일명의 월이 다릅니다. 부과 기간을 확인하세요.')
    }
    // A withholding cover with a filing date is normally named after the
    // following month's deadline. A plain month remains as written.
    if (kind === 'tax' && named && /원천세/.test(name) && /표지|신고일|신고분|납부일/.test(name) &&
        /\d{2,4}[년._/-]\d{1,2}[월._/-]\d{1,2}(?!\d)/.test(name) && !/귀속/.test(name)) {
      warnings.push('신고일 기준으로 전월을 제안했습니다. 실제 귀속월을 확인하세요.')
      const [year, month] = named.split('-').map(Number)
      return new Date(Date.UTC(year,month-2,1)).toISOString().slice(0,7)
    }
    if (named) return named
    if (dates.size > 1 || months.size > 1) return fallback
    if (months.size === 1) return [...months][0]
    if (dates.size === 1) return [...dates][0]
    const month = /(?:^|\D)(1[0-2]|0?[1-9])월/.exec(name)
    if (month) return monthString(folderMonth?.slice(0,4) || fallback.slice(0,4),month[1])
    if (folderMonth && /^\d{4}[년._-]\d{1,2}월?$/.test(folder.at(-1))) return folderMonth
    return fallback
  }

  function site(s) {
    if (/아키디컬|아키디칼/.test(s)) return 3
    if (/상가/.test(s)) return 1
    if (/병원/.test(s)) return 2
    return 0
  }
  function classify(wb, path, fallbackYm) {
    const folders = String(path || '').split(/[\\/]/).map(clean)
    const name = folders.pop().replace(/\.(?:xlsx?|xlsm|xlsb|csv)$/i,'')
    const sheets = wb.SheetNames.map(clean)
    const {titles,rows,hasValues,refError} = inspect(wb)
    const text = rows.slice(0,80).flat().join('|')
    const byName = kindOf(name), byShape = shape(text,rows)
    const bySheet = sheets.map(kindOf).find(Boolean)
    const byTitle = titles.map(kindOf).find(Boolean)
    let kind = byName || bySheet || byTitle
    if (byShape === 'deposit') {
      if (!kind || /^(bank|receipt)$/.test(kind))
        kind = /병원비|수납|정산장부|계좌입금/.test([name,...sheets].join('|')) ? 'receipt' : 'bank'
    } else if (byShape && (!kind || accountKinds.includes(byShape) && (!byName || accountKinds.includes(byName)) ||
        !byName && ['payroll','ledger'].includes(byShape))) {
      kind = byShape
    }
    if (!kind) kind = folders.slice().reverse().map(kindOf).find(Boolean) || 'other'
    const warnings = []
    if (!hasValues) {
      kind = 'other'
      warnings.push('읽을 수 있는 데이터가 없습니다. 빈 양식인지 확인하세요.')
    } else if (refError) warnings.push('시트에 #REF! 참조 오류가 있습니다. 사용하는 수식인지 확인하세요.')
    if (byName && byName !== kind && kind !== 'other')
      warnings.push('파일명과 표 구조가 다릅니다. 업무 분류를 확인하세요.')
    const ym = period(kind,name,folders,titles,sheets,fallbackYm,warnings)
    const explicit = folders.slice().reverse().map(site).find(Boolean) || site(name)
    const dailyLedger = kind === 'ledger' && sheets.filter(s => /^\d{1,2}[.-]\d{1,2}$/.test(s)).length >= 2
    const g = (kind === 'manual' ? 0 : explicit ||
      (['feeTotal','feeDetail'].includes(kind) ? 1 : 0) ||
      titles.slice(0,16).map(site).find(Boolean) ||
      (dailyLedger || ['bank','cash','receipt','careWork','carePay','report','staff','attendance','monthly','transfer'].includes(kind) ? 2 : 0))
    const confidence = kind === 'other' || !(byName || bySheet || byTitle || byShape) ? 'low' :
      byName === kind && [byShape,bySheet,byTitle].includes(kind) ? 'high' : 'medium'
    return {kind,g,ym,confidence,warnings}
  }
  function hint(path,ym){
    const folders=path.split(/[\\/]/).map(clean)
    const name=folders.pop().replace(/\.xls[xmb]?$/i,'')
    const k=kindOf(name)||folders.slice().reverse().map(kindOf).find(Boolean)||'other'
    const g=folders.slice().reverse().map(site).find(Boolean)||site(name)||
      (['feeTotal','feeDetail'].includes(k)?1:['ledger','cash','receipt','report','carePay','careWork','transfer'].includes(k)?2:0)
    return {k,g,ym:period(k,name,folders,[],[],ym,[])}
  }
  self.ExcelClassify = {classify,hint}
})()
