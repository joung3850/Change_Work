import fs from 'node:fs/promises';
import { createRequire } from 'node:module';
import { pathToFileURL } from 'node:url';
const require = createRequire('C:/Program Files/WindowsApps/OpenAI.CodexPrimaryRuntime.v26-1123-915-0_26.1123.915.0_x64__3k8sg7r9htsxt/dependencies/node/package.json');
const { Workbook, SpreadsheetFile } = await import(pathToFileURL(require.resolve('@oai/artifact-tool')).href);
const weeks=JSON.parse(await fs.readFile('working/choi_weekly_temp.json','utf8'));
const wb=Workbook.create(), s=wb.worksheets.add('최수원 주간 활동표'); s.showGridLines=false;
s.getRange('A1').values=[['최수원 강사 주간 활동표 | 2026년 1~3월']];
s.getRange('A2').values=[['출처: 2026년도 1월~3월_활동보고서_서울지점.xlsx']];
s.getRange('A3').values=[['1월: 최수원 이름이 원본에 없어 기록 확인 불가 · 3월 5주차의 4월 일정은 제외']];
s.getRange('A4').values=[['원본 표의 기재 내용과 시간대이며 실제 활동 완료 여부나 진행 시간과는 다를 수 있습니다.']];
s.getRange('A:A').format.columnWidth=17;
for(const col of ['B','C','D','E','F']) s.getRange(`${col}:${col}`).format.columnWidth=23;
s.getRange('A1:F190').format.font={name:'맑은 고딕',size:10,color:'#202020'};
s.getRange('A1:F1').format.font={name:'맑은 고딕',size:15,bold:true,color:'#222222'};
s.getRange('A2:F4').format.font={name:'맑은 고딕',size:9,color:'#555555'};
let start=6;
for(const w of weeks){
 const n=start, d=n+1, body=n+2, last=body+10;
 s.getRange(`A${n}`).values=[['이름']]; s.mergeCells(`B${n}:F${n}`);
 s.getRange(`B${n}`).values=[[`최수원  |  ${w.sheet}${w.found?'':'  |  원본 이름 미확인'}`]];
 s.getRange(`A${d}:F${d}`).values=[['날짜',...w.days.map(x=>/^4월/.test(x)?`${x}\n기간 외`:x)]];
 s.getRange(`A${body}:F${last}`).values=w.grid;
 s.getRange(`A${n}:F${last}`).format.borders={preset:'all',style:'thin',color:'#777777'};
 s.getRange(`A${n}:F${last}`).format.verticalAlignment='center';
 s.getRange(`A${n}:F${last}`).format.horizontalAlignment='center';
 s.getRange(`A${n}:F${last}`).format.wrapText=true;
 s.getRange(`A${n}:F${d}`).format.fill='#F2F2F2';
 s.getRange(`A${body}:A${last}`).format.fill='#F2F2F2';
 s.getRange(`A${n}:F${d}`).format.font={name:'맑은 고딕',size:10,bold:true,color:'#222222'};
 s.getRange(`A${n}:F${n}`).format.rowHeight=24;
 s.getRange(`A${d}:F${d}`).format.rowHeight=30;
 s.getRange(`A${body}:F${last}`).format.rowHeight=51;
 if(w.sheet==='3월 5주차') s.getRange(`D${d}:F${last}`).format.fill='#F7F7F7';
 start=last+2;
}
wb.recalculate();
const out=await SpreadsheetFile.exportXlsx(wb);
await out.save('output/최수원_강사_2026년_1~3월_주간활동표.xlsx');
for(const [name,range] of [['jan','A1:F19'],['feb','A61:F75']]){
 try {const png=await wb.render({sheetName:'최수원 주간 활동표',range,scale:1,format:'png'}); await fs.writeFile(`working/choi_weekly_${name}.png`,new Uint8Array(await png.arrayBuffer()));}catch(e){console.error('render',name,e.message)}
}
console.log('저장:',weeks.length,'개 주차');
