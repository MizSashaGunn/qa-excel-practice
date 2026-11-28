// Builds qa-excel-practice.xlsx (plus calls.csv and agents.csv for Power BI) from the made-up data.
// No libraries needed: an .xlsx file is a zip of XML files, written here by hand.
// Run with:  node build/build-workbook.mjs   (from the qa-excel-practice folder)
import {writeFileSync} from 'node:fs';
import {deflateRawSync,crc32} from 'node:zlib';
import {buildData} from './data.mjs';

const OUT='qa-excel-practice.xlsx';
const {calls,agents}=buildData();
const N=calls.length,LAST=N+1;                     // data rows are 2..LAST on the Calls sheet
const ag=Object.fromEntries(agents.map(a=>[a.agent_id,a]));

// ---------- Expected answers, worked out here in JavaScript (independently of Excel) ----------
const avg=a=>a.reduce((s,x)=>s+x,0)/a.length;
const R=`$2:$`;                                     // helper for column ranges
const col=(c)=>`Calls!$${c}$2:$${c}$${LAST}`;
const surveyed=calls.filter(c=>c.csat!=null);
const ex=[
 {task:'How many calls are in the Calls sheet?',hint:'COUNTA counts cells that aren\'t empty. Count the call_id column.',
  f:`=COUNTA(${col('A')})`,exp:N,tol:0.5,fmt:'int',note:'Or =ROWS(Calls[call_id]) if you use the table name.'},
 {task:'How many calls were "Technical" calls?',hint:'COUNTIF(range, "what to count"). The range is the call_type column (E).',
  f:`=COUNTIF(${col('E')},"Technical")`,exp:calls.filter(c=>c.call_type==='Technical').length,tol:0.5,fmt:'int',note:''},
 {task:'How many Technical calls lasted more than 900 seconds (15 minutes)?',hint:'COUNTIFS takes pairs: (range1, criteria1, range2, criteria2). Use ">900" in quotes.',
  f:`=COUNTIFS(${col('E')},"Technical",${col('F')},">900")`,exp:calls.filter(c=>c.call_type==='Technical'&&c.handle_secs>900).length,tol:0.5,fmt:'int',note:'Matches lesson 3 of the QA SQL Lab.'},
 {task:'What is the average handle time, in minutes? (2 decimals)',hint:'AVERAGE the handle_secs column (F), then divide by 60.',
  f:`=AVERAGE(${col('F')})/60`,exp:avg(calls.map(c=>c.handle_secs))/60,tol:0.006,fmt:'dec',note:''},
 {task:'What percentage of calls passed "resolved"? (as a %)',hint:'resolved is 1 for pass and 0 for fail, so the AVERAGE of column G is the pass rate. Format the cell as a percentage.',
  f:`=AVERAGE(${col('G')})`,exp:avg(calls.map(c=>c.resolved)),tol:0.0006,fmt:'pct',note:'You can type 76% or 0.76. Both count.'},
 {task:'What is the "resolved" pass rate for Payment issue calls only?',hint:'AVERAGEIFS(average_range, criteria_range, criteria). Average G where E is "Payment issue".',
  f:`=AVERAGEIFS(${col('G')},${col('E')},"Payment issue")`,exp:avg(calls.filter(c=>c.call_type==='Payment issue').map(c=>c.resolved)),tol:0.0006,fmt:'pct',note:'Matches lesson 7 of the QA SQL Lab.'},
 {task:'Look up agent A105\'s tenure band from the Agents sheet.',hint:'XLOOKUP("A105", Agents!A:A, Agents!C:C) in Excel 365 or Excel for the web. In older Excel use INDEX and MATCH.',
  f:`=INDEX(Agents!$C$2:$C$31,MATCH("A105",Agents!$A$2:$A$31,0))`,exp:ag['A105'].tenure_band,tol:null,fmt:'text',note:'XLOOKUP version: =XLOOKUP("A105",Agents!A2:A31,Agents!C2:C31)'},
 {task:'How many calls have a customer survey (CSAT) score?',hint:'COUNT only counts numbers, so it skips the empty csat cells in column M.',
  f:`=COUNT(${col('M')})`,exp:surveyed.length,tol:0.5,fmt:'int',note:''},
 {task:'Average CSAT score for calls that PASSED "resolved"? (2 decimals)',hint:'AVERAGEIFS on the csat column (M) where resolved (G) is 1. Empty csat cells are skipped automatically.',
  f:`=AVERAGEIFS(${col('M')},${col('G')},1)`,exp:avg(surveyed.filter(c=>c.resolved===1).map(c=>c.csat)),tol:0.006,fmt:'dec',note:'Matches lesson 10 of the QA SQL Lab.'},
 {task:'Average CSAT score for calls that FAILED "resolved"? (2 decimals)',hint:'Same as the last one, but where resolved is 0.',
  f:`=AVERAGEIFS(${col('M')},${col('G')},0)`,exp:avg(surveyed.filter(c=>c.resolved===0).map(c=>c.csat)),tol:0.006,fmt:'dec',note:'The gap between this and the last answer shows customers notice "resolved".'}];
const weeks=[...Array(12)].map((_,i)=>{const w=i+1;return {w,f:`=AVERAGEIFS(${col('G')},${col('C')},${w})`,exp:avg(calls.filter(c=>c.week===w).map(c=>c.resolved))};});

// ---------- Styles ----------
// Index of each cell style in styles.xml (cellXfs), in the same order as XFS below
const S={def:0,head:1,title:2,bold:3,wrap:4,date:5,pct:6,dec:7,input:8,check:9,sub:10,inputPct:11,boldWrap:12,int:13,note:14,code:15,spoiler:16,ok:17};
const stylesXml=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="2"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/><numFmt numFmtId="165" formatCode="0.0%"/></numFmts>
<fonts count="7">
<font><sz val="10"/><color rgb="FF1F2933"/><name val="Arial"/><family val="2"/></font>
<font><b/><sz val="10"/><color rgb="FF1F2933"/><name val="Arial"/><family val="2"/></font>
<font><b/><sz val="16"/><color rgb="FF0B6E72"/><name val="Arial"/><family val="2"/></font>
<font><sz val="11"/><color rgb="FF52606D"/><name val="Arial"/><family val="2"/></font>
<font><b/><sz val="10"/><color rgb="FF1756A9"/><name val="Arial"/><family val="2"/></font>
<font><i/><sz val="9"/><color rgb="FF5A6673"/><name val="Arial"/><family val="2"/></font>
<font><sz val="10"/><color rgb="FF1F2933"/><name val="Consolas"/><family val="3"/></font>
</fonts>
<fills count="5">
<fill><patternFill patternType="none"/></fill>
<fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFE4E7EB"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFFFF59D"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFE6EEFA"/><bgColor indexed="64"/></patternFill></fill>
</fills>
<borders count="2">
<border><left/><right/><top/><bottom/><diagonal/></border>
<border><left style="thin"><color rgb="FFA7B1BC"/></left><right style="thin"><color rgb="FFA7B1BC"/></right><top style="thin"><color rgb="FFA7B1BC"/></top><bottom style="thin"><color rgb="FFA7B1BC"/></bottom><diagonal/></border>
</borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="18">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"><alignment vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="2" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyProtection="1"><alignment vertical="top"/><protection locked="0"/></xf>
<xf numFmtId="0" fontId="4" fillId="0" borderId="0" xfId="0" applyFont="1"><alignment vertical="top"/></xf>
<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="165" fontId="0" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1" applyProtection="1"><protection locked="0"/></xf>
<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="3" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="0" fontId="5" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="6" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="4" fillId="4" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"><alignment horizontal="center" vertical="top"/></xf>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>`;

// ---------- Sheet writer ----------
const x=s=>String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
const L=n=>{let s='';n++;while(n>0){const m=(n-1)%26;s=String.fromCharCode(65+m)+s;n=Math.floor((n-1)/26);}return s;}; // 0 -> A
function sheetXml({rows,cols=[],freeze=null,tables=0,merges=[]}){
  const rowXml=rows.map((cells,ri)=>{
    if(!cells)return '';
    const r=ri+1,ht=cells.ht?` ht="${cells.ht}" customHeight="1"`:'';
    const cx=cells.filter(Boolean).map(c=>{
      const ref=L(c.c)+r,s=c.s?` s="${c.s}"`:'';
      if(c.f!=null)return `<c r="${ref}"${s}${c.str?' t="str"':''}><f>${x(c.f.replace(/^=/,''))}</f></c>`;
      if(c.v==null||c.v==='')return c.s?`<c r="${ref}"${s}/>`:'';
      if(typeof c.v==='number')return `<c r="${ref}"${s}><v>${c.v}</v></c>`;
      return `<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${x(c.v)}</t></is></c>`;
    }).join('');
    return `<row r="${r}"${ht}>${cx}</row>`;
  }).join('');
  const pane=freeze?`<pane ySplit="${freeze}" topLeftCell="A${freeze+1}" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A${freeze+1}" sqref="A${freeze+1}"/>`:'';
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheetViews><sheetView workbookViewId="0" showGridLines="${freeze?1:0}">${pane}</sheetView></sheetViews>
<sheetFormatPr defaultRowHeight="15"/>
${cols.length?`<cols>${cols.map((w,i)=>`<col min="${i+1}" max="${i+1}" width="${w}" customWidth="1"/>`).join('')}</cols>`:''}
<sheetData>${rowXml}</sheetData>
${merges.length?`<mergeCells count="${merges.length}">${merges.map(m=>`<mergeCell ref="${m}"/>`).join('')}</mergeCells>`:''}
<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
${tables?`<tableParts count="1"><tablePart r:id="rId1"/></tableParts>`:''}
</worksheet>`;
}
const T=(c,v,s)=>({c,v,s});            // text or number cell
const F=(c,f,s,str)=>({c,f,s,str});    // formula cell
const excelDate=iso=>Math.round((Date.UTC(+iso.slice(0,4),+iso.slice(5,7)-1,+iso.slice(8,10))-Date.UTC(1899,11,30))/864e5);

// ---------- Sheet 1: Start here ----------
const start=[
 [T(0,'QA Excel Practice',S.title)],
 [T(0,'Practise the Excel skills QA Analyst job ads ask for, on made-up call-centre data.',S.sub)],
 null,
 [T(0,'How it works',S.bold)],
 [T(0,'1. The Calls and Agents sheets hold the data: 720 made-up calls and 30 agents (ID numbers only, no names or real customers). It is the same data as the QA SQL Lab, so your answers will match.',S.wrap)],
 [T(0,'2. Go to Exercises. Type a formula in each yellow cell. The Check column turns to "Correct" when your answer is right.',S.wrap)],
 [T(0,'3. Then do Weekly trend: fill in 12 weekly pass rates and turn them into a chart that tells a story.',S.wrap)],
 [T(0,'4. Stuck? Each exercise has a hint. Answer key has the formulas, but try first!',S.wrap)],
 [T(0,'5. Power BI guide walks you through building a small QA dashboard from the same data, in Power BI Desktop (free on Windows).',S.wrap)],
 null,
 [T(0,'Legend',S.bold)],
 [T(0,'Yellow cell = yours to fill in.',S.input)],
 [T(0,'Example of a filled answer: in a yellow cell type  =COUNTA(Calls!A2:A721)  and press Enter.',S.code)],
 null,
 [T(0,'Workbook health check',S.bold)],
 [T(0,'Open the Answer key sheet and look at the "Health check" column. Every row should say OK. That confirms each answer formula matches the correct answer, which was worked out separately when this file was built.',S.wrap)],
 null,
 [T(0,'Works in Excel for the web (free with a Microsoft account), Excel 365 and Excel 2019 or later. XLOOKUP needs Excel 365 or Excel for the web; older versions can use INDEX and MATCH instead.',S.note)],
 [T(0,'All data is made up. Made by Sasha Gunn. Built with Claude. MIT License. mizsashagunn.github.io',S.note)],
 [T(0,'Excel and Power BI are trademarks of Microsoft. This is an independent learning project, not affiliated with or endorsed by Microsoft.',S.note)]];

// ---------- Sheet 2: Calls (an Excel table) ----------
const CALL_COLS=['call_id','call_date','week','agent_id','call_type','handle_secs','resolved','empathy','hold_updates','accuracy','compliance','evaluator_id','csat'];
const callRows=[CALL_COLS.map((h,i)=>T(i,h,S.head))];
calls.forEach(c=>callRows.push([T(0,c.call_id),T(1,excelDate(c.call_date),S.date),T(2,c.week),T(3,c.agent_id),T(4,c.call_type),T(5,c.handle_secs),T(6,c.resolved),T(7,c.empathy),T(8,c.hold_updates),T(9,c.accuracy),T(10,c.compliance),T(11,c.evaluator_id),c.csat==null?null:T(12,c.csat)]));
const AG_COLS=['agent_id','team','tenure_band'];
const agentRows=[AG_COLS.map((h,i)=>T(i,h,S.head))];
agents.forEach(a=>agentRows.push([T(0,a.agent_id),T(1,a.team),T(2,a.tenure_band)]));

// ---------- Sheet 4: Exercises ----------
const EX0=6;   // first exercise row (1-based)
const exRows=[
 [T(0,'Exercises',S.title)],
 [T(0,'Type a formula in each yellow cell. Calls data is in Calls!A2:M721, agents in Agents!A2:C31. Column letters: E = call_type, F = handle_secs, G = resolved, M = csat.',S.sub)],
 [T(0,'Yellow cell = yours. The Check column says "Correct" when you get it right.',S.note)],
 null,
 [T(0,'#',S.head),T(1,'Task',S.head),T(2,'Your answer',S.head),T(3,'Check',S.head),T(4,'Hint',S.head)]];
ex.forEach((e,i)=>{
  const r=EX0+i,key=`'Answer key'!$D$${r}`,tol=`'Answer key'!$F$${r}`;
  const check=e.fmt==='text'
    ?`=IF(C${r}="","",IF(LOWER(TRIM(C${r}))=LOWER(${key}),"Correct","Not yet"))`
    :`=IF(C${r}="","",IF(ISNUMBER(C${r}),IF(OR(ABS(C${r}-${key})<=${tol},ABS(C${r}/100-${key})<=${tol}),"Correct","Not yet"),"Type a number or formula"))`;
  exRows.push(Object.assign([T(0,i+1,S.bold),T(1,e.task,S.wrap),T(2,null,e.fmt==='pct'?S.inputPct:S.input),F(3,check,S.check,true),T(4,e.hint,S.note)],{ht:42}));
});
exRows.push(null);
const P=EX0+ex.length+1;
exRows.push([T(0,ex.length+1,S.bold),T(1,'Pivot table: on a new sheet, insert a PivotTable from the Calls table. Put call_type in Rows and the average of resolved in Values. Format as a percentage and sort smallest to largest.',S.wrap),T(2,'',null),T(3,'Check yourself',S.check),T(4,'Insert > PivotTable. In Values, click the field, then "Summarize values by" > Average. Payment issue should be lowest, at 59.0%.',S.note)]);
exRows[exRows.length-1].ht=54;

// ---------- Sheet 5: Weekly trend ----------
const W0=6;
const wkRows=[
 [T(0,'Weekly trend',S.title)],
 [T(0,'Fill in the "resolved" pass rate for each week, then turn it into a chart that tells the story.',S.sub)],
 [T(0,'Hint: =AVERAGEIFS(Calls!$G$2:$G$721,Calls!$C$2:$C$721,A6) then fill it down. The $ signs keep the ranges fixed as you copy.',S.code)],
 null,
 [T(0,'week',S.head),T(1,'resolved pass rate',S.head),T(2,'Check',S.head)]];
weeks.forEach((w,i)=>{const r=W0+i,key=`'Answer key'!$D$${20+i}`;
  wkRows.push([T(0,w.w),T(1,null,S.inputPct),F(2,`=IF(B${r}="","",IF(ISNUMBER(B${r}),IF(OR(ABS(B${r}-${key})<=0.0006,ABS(B${r}/100-${key})<=0.0006),"Correct","Not yet"),"Type a number or formula"))`,S.check,true)]);});
wkRows.push(null);
wkRows.push([T(0,'Make the chart tell the story',S.bold)]);
['1. Select the week and pass rate cells, then Insert > Line chart.',
 '2. Make the line gray, then colour only weeks 9 to 12 blue: that is where the drop is.',
 '3. Delete the gridlines and the legend. Label the line directly if you need to.',
 '4. Change the chart title to the takeaway, for example "Resolved dropped after week 8".',
 '5. Is the drop real or just noise? Paste the 12 numbers into the Control Chart Playground: mizsashagunn.github.io/control-chart-playground'].forEach(t=>wkRows.push([T(0,t,S.wrap)]));
const wkMerges=[];for(let i=0;i<5;i++)wkMerges.push(`A${W0+14+i}:F${W0+14+i}`);

// ---------- Sheet 6: Answer key, with the health check ----------
const keyRows=[
 [T(0,'Answer key',S.title)],
 [T(0,'Spoilers: try the exercises first!',S.spoiler)],
 [T(0,'Health check: each answer formula is compared with the correct answer worked out separately when this file was built. Every row should say OK.',S.note)],
 null,
 [T(0,'#',S.head),T(1,'Task',S.head),T(2,'Formula',S.head),T(3,'Answer',S.head),T(4,'Expected',S.head),T(5,'Tolerance',S.head),T(6,'Health check',S.head),T(7,'Notes',S.head)]];
const fmtStyle=f=>f==='pct'?S.pct:f==='dec'?S.dec:f==='int'?S.int:S.def;
ex.forEach((e,i)=>{const r=EX0+i;
  const health=e.fmt==='text'?`=IF(D${r}=E${r},"OK","Check")`:`=IF(ABS(D${r}-E${r})<0.0005,"OK","Check")`;
  keyRows.push(Object.assign([T(0,i+1,S.bold),T(1,e.task,S.wrap),T(2,e.f,S.code),F(3,e.f,fmtStyle(e.fmt),e.fmt==='text'),T(4,e.exp,fmtStyle(e.fmt)),T(5,e.tol==null?'exact text':e.tol),F(6,health,S.ok,true),T(7,e.note,S.note)],{ht:42}));});
while(keyRows.length<18)keyRows.push(null);
keyRows.push([T(0,'Weekly trend',S.bold)]);
keyRows.push([T(0,'week',S.head),T(1,'',S.head),T(2,'Formula',S.head),T(3,'Answer',S.head),T(4,'Expected',S.head),T(5,'',S.head),T(6,'Health check',S.head)]);
// rows 20..31 hold the weekly answers (Weekly trend checks point here)
keyRows.length=19;
keyRows.push(...weeks.map((w,i)=>{const r=20+i;return [T(0,w.w),null,T(2,w.f,S.code),F(3,w.f,S.pct),T(4,w.exp,S.pct),null,F(6,`=IF(ABS(D${r}-E${r})<0.0005,"OK","Check")`,S.ok,true)];}));
// put the weekly header on row 19 (index 18)
keyRows[18]=[T(0,'week',S.head),T(1,'Weekly trend',S.head),T(2,'Formula',S.head),T(3,'Answer',S.head),T(4,'Expected',S.head),T(5,'',S.head),T(6,'Health check',S.head)];
keyRows.push(null);
keyRows.push([T(0,'',null),T(1,'Overall',S.bold),T(2,'Every row says OK?',S.bold),null,null,null,F(6,`=IF(COUNTIF(G${EX0}:G${EX0+ex.length-1},"OK")+COUNTIF(G20:G31,"OK")=${ex.length+12},"All OK","Check rows")`,S.ok,true)]);

// ---------- Sheet 7: Power BI guide ----------
const pbi=[
 [T(0,'Power BI guide',S.title)],
 [T(0,'Build a small QA dashboard from the same data in Power BI Desktop, which is free on Windows. About 30 minutes.',S.sub)],
 null,
 ...[
 ['Get the data','Download calls.csv and agents.csv from mizsashagunn.github.io/qa-excel-practice. Or, in Power BI, choose Get data > Excel workbook and pick this file, then tick the Calls and Agents tables.'],
 ['Connect the tables','Go to Model view. Drag agent_id from Calls onto agent_id in Agents. That lets you split results by team and tenure.'],
 ['Make a measure','On the Calls table, choose New measure and type:  Resolved % = AVERAGE(Calls[resolved])  Then set its format to Percentage.'],
 ['Card','Add a Card visual showing Resolved %. This is your headline number.'],
 ['Bar chart','Add a bar chart: call_type on the axis, Resolved % as the value. Sort by value, lowest first.'],
 ['Line chart','Add a line chart: week on the axis, Resolved % as the value. This shows the trend.'],
 ['Slicer','Add a slicer for tenure_band, so you can filter everything by how long agents have worked there.'],
 ['Tell the story','Make everything gray, then colour only the thing that matters blue: the lowest call type, or weeks 9 to 12. Turn off gridlines. Change each title to its takeaway, like "Payment issue calls fail resolved most often".'],
 ['Check your numbers','Overall Resolved % should be 76.0%, and Payment issue should be 59.0%. Those match the Exercises sheet and the QA SQL Lab.']
 ].map(([h,t],i)=>Object.assign([T(0,`${i+1}. ${h}`,S.boldWrap),T(1,t,S.wrap)],{ht:44})),
 null,
 [T(0,'Excel and Power BI are trademarks of Microsoft. This guide is independent and not affiliated with or endorsed by Microsoft.',S.note)]];

// ---------- Assemble the workbook ----------
const sheets=[
 {name:'Start here',xml:sheetXml({rows:start,cols:[110]})},
 {name:'Calls',xml:sheetXml({rows:callRows,cols:[9,12,7,10,17,12,9,9,13,10,12,12,7],freeze:1,tables:1}),table:{name:'Calls',cols:CALL_COLS,ref:`A1:M${LAST}`}},
 {name:'Agents',xml:sheetXml({rows:agentRows,cols:[10,10,18],freeze:1,tables:1}),table:{name:'Agents',cols:AG_COLS,ref:`A1:C${agents.length+1}`}},
 {name:'Exercises',xml:sheetXml({rows:exRows,cols:[5,52,16,22,62]})},
 {name:'Weekly trend',xml:sheetXml({rows:wkRows,cols:[8,20,20,10,10,40],merges:wkMerges})},
 {name:'Answer key',xml:sheetXml({rows:keyRows,cols:[6,40,52,12,12,11,14,40]})},
 {name:'Power BI guide',xml:sheetXml({rows:pbi,cols:[24,90]})}];

const files={};
let tableN=0;
sheets.forEach((s,i)=>{
  files[`xl/worksheets/sheet${i+1}.xml`]=s.xml;
  if(s.table){tableN++;
    files[`xl/worksheets/_rels/sheet${i+1}.xml.rels`]=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table${tableN}.xml"/></Relationships>`;
    files[`xl/tables/table${tableN}.xml`]=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="${tableN}" name="${s.table.name}" displayName="${s.table.name}" ref="${s.table.ref}" totalsRowShown="0"><autoFilter ref="${s.table.ref}"/><tableColumns count="${s.table.cols.length}">${s.table.cols.map((c,j)=>`<tableColumn id="${j+1}" name="${c}"/>`).join('')}</tableColumns><tableStyleInfo name="TableStyleLight1" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>`;
  }
});
files['xl/workbook.xml']=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<bookViews><workbookView activeTab="0"/></bookViews>
<sheets>${sheets.map((s,i)=>`<sheet name="${x(s.name)}" sheetId="${i+1}" r:id="rId${i+1}"/>`).join('')}</sheets>
<calcPr calcId="191029" fullCalcOnLoad="1"/>
</workbook>`;
files['xl/_rels/workbook.xml.rels']=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheets.map((s,i)=>`<Relationship Id="rId${i+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i+1}.xml"/>`).join('')}<Relationship Id="rId${sheets.length+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`;
files['xl/styles.xml']=stylesXml;
files['docProps/core.xml']=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>QA Excel Practice</dc:title><dc:creator>Sasha Gunn</dc:creator><dc:description>Made-up call-centre data for practising Excel. Built with Claude.</dc:description></cp:coreProperties>`;
files['docProps/app.xml']=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>QA Excel Practice builder</Application></Properties>`;
files['_rels/.rels']=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>`;
files['[Content_Types].xml']=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${sheets.map((s,i)=>`<Override PartName="/xl/worksheets/sheet${i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}${[...Array(tableN)].map((_,i)=>`<Override PartName="/xl/tables/table${i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>`).join('')}<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>`;

// ---------- A tiny zip writer ----------
function zip(entries){
  const locals=[],centrals=[];let offset=0;
  const order=['[Content_Types].xml',...Object.keys(entries).filter(k=>k!=='[Content_Types].xml')];
  for(const name of order){
    const data=Buffer.from(entries[name],'utf8'),comp=deflateRawSync(data),nameB=Buffer.from(name,'utf8'),crc=crc32(data);
    const lh=Buffer.alloc(30);lh.writeUInt32LE(0x04034b50,0);lh.writeUInt16LE(20,4);lh.writeUInt16LE(0x0800,6);lh.writeUInt16LE(8,8);lh.writeUInt16LE(0,10);lh.writeUInt16LE(0x5B21,12);
    lh.writeUInt32LE(crc>>>0,14);lh.writeUInt32LE(comp.length,18);lh.writeUInt32LE(data.length,22);lh.writeUInt16LE(nameB.length,26);lh.writeUInt16LE(0,28);
    locals.push(lh,nameB,comp);
    const ch=Buffer.alloc(46);ch.writeUInt32LE(0x02014b50,0);ch.writeUInt16LE(20,4);ch.writeUInt16LE(20,6);ch.writeUInt16LE(0x0800,8);ch.writeUInt16LE(8,10);ch.writeUInt16LE(0,12);ch.writeUInt16LE(0x5B21,14);
    ch.writeUInt32LE(crc>>>0,16);ch.writeUInt32LE(comp.length,20);ch.writeUInt32LE(data.length,24);ch.writeUInt16LE(nameB.length,28);ch.writeUInt32LE(offset,42);
    centrals.push(ch,nameB);offset+=30+nameB.length+comp.length;
  }
  const cd=Buffer.concat(centrals),end=Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50,0);end.writeUInt16LE(order.length,8);end.writeUInt16LE(order.length,10);end.writeUInt32LE(cd.length,12);end.writeUInt32LE(offset,16);
  return Buffer.concat([...locals,cd,end]);
}
writeFileSync(OUT,zip(files));

// ---------- CSV files for Power BI (UTF-8 with a BOM so Excel reads it correctly) ----------
const csv=(head,rows)=>'﻿'+[head.join(','),...rows.map(r=>r.map(v=>v==null?'':/[",\n]/.test(String(v))?`"${String(v).replace(/"/g,'""')}"`:v).join(','))].join('\r\n')+'\r\n';
writeFileSync('calls.csv',csv(CALL_COLS,calls.map(c=>CALL_COLS.map(k=>c[k]))));
writeFileSync('agents.csv',csv(AG_COLS,agents.map(a=>AG_COLS.map(k=>a[k]))));

// Print the expected answers, so they can be compared with Excel later
console.log(JSON.stringify({file:OUT,exercises:ex.map((e,i)=>({n:i+1,expected:typeof e.exp==='number'?Math.round(e.exp*10000)/10000:e.exp})),weeks:weeks.map(w=>Math.round(w.exp*1000)/10)},null,0));
