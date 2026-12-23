import fs from 'node:fs/promises';
import {createRequire} from 'node:module';
import {pathToFileURL} from 'node:url';
const req=createRequire('C:/Program Files/WindowsApps/OpenAI.CodexPrimaryRuntime.v26-1123-915-0_26.1123.915.0_x64__3k8sg7r9htsxt/dependencies/node/package.json');
const {Workbook,SpreadsheetFile}=await import(pathToFileURL(req.resolve('@oai/artifact-tool')).href);
const data=JSON.parse(await fs.readFile('working/license_days_temp.json','utf8'));
const wb=Workbook.create(), s=wb.worksheets.add('3개월 주간 준비계획');s.showGridLines=false;
s.getRange('A1').values=[['미용사 일반 자격증 준비 | 3개월 일차별 계획']];
s.getRange('A2').values=[['연속 90일 기준 제안 · 주차는 7일 단위이며 실제 요일·근무일이 아닙니다.']];
s.getRange('A3').values=[['실제 학습 시간·휴식일과 시험 접수·응시·발표일은 현 업무와 Q-Net 일정에 맞춰 협의합니다.']];
s.getRange('A4').values=[['PT 연습은 자격증 취득 확인 이후 별도 협의 · 3개월 내 취득은 목표이며 결과는 미확정']];
s.getRange('A5').values=[['출처: 기존 90일 준비계획 및 신입사원 연수표 · 평가일과 비용·지원은 미확정']];
s.getRange('A:A').format.columnWidth=14;
for(const c of ['B','C','D','E','F','G','H'])s.getRange(`${c}:${c}`).format.columnWidth=24;
s.getRange('A1:H90').format.font={name:'맑은 고딕',size:10,color:'#222222'};
s.getRange('A1').format.font={name:'맑은 고딕',size:15,bold:true,color:'#222222'};
s.getRange('A2:H5').format.font={name:'맑은 고딕',size:9,color:'#555555'};
let start=7;
for(let i=0;i<13;i++){
 const group=data.slice(i*7,(i+1)*7);const padded=Array.from({length:7},(_,j)=>group[j]??null);
 const n=start,dates=n+1,phase=n+2,plan=n+3,note=n+4;
 s.getRange(`A${n}`).values=[['이름']];s.mergeCells(`B${n}:H${n}`);s.getRange(`B${n}`).values=[[`정현도  |  ${i+1}주차 제안`]];
 s.getRange(`A${dates}:H${dates}`).values=[['일차',...padded.map(x=>x?x[0]:'기간 외')]];
 s.getRange(`A${phase}:H${phase}`).values=[['학습 단계',...padded.map(x=>x?x[1]:null)]];
 s.getRange(`A${plan}:H${plan}`).values=[['학습계획\n시간 미정',...padded.map(x=>x?x[2]:null)]];
 s.getRange(`A${note}:H${note}`).values=[['기록·조정',...padded.map(x=>x&&x[3]?x[3]:null)]];
 s.getRange(`A${n}:H${note}`).format.borders={preset:'all',style:'thin',color:'#777777'};
 s.getRange(`A${n}:H${note}`).format.verticalAlignment='center';s.getRange(`A${n}:H${note}`).format.horizontalAlignment='center';s.getRange(`A${n}:H${note}`).format.wrapText=true;
 s.getRange(`A${n}:H${dates}`).format.fill='#F2F2F2';s.getRange(`A${phase}:A${note}`).format.fill='#F2F2F2';
 s.getRange(`A${n}:H${dates}`).format.font={name:'맑은 고딕',size:10,bold:true,color:'#222222'};
 s.getRange(`A${n}:H${n}`).format.rowHeight=24;s.getRange(`A${dates}:H${phase}`).format.rowHeight=27;
 s.getRange(`A${plan}:H${plan}`).format.rowHeight=95;s.getRange(`A${note}:H${note}`).format.rowHeight=38;
 if(group.length<7)s.getRange(`H${dates}:H${note}`).format.fill='#F3F3F3';
 start=note+2;
}
wb.recalculate();await (await SpreadsheetFile.exportXlsx(wb)).save('output/미용사_자격증_3개월_주간표_초안.xlsx');
try{let p=await wb.render({sheetName:'3개월 주간 준비계획',range:'A1:H12',scale:1,format:'png'});await fs.writeFile('working/license_weekly_preview.png',new Uint8Array(await p.arrayBuffer()));}catch(e){console.error('render:',e.message)}
console.log('생성 완료:',data.length,'일',13,'주차');
