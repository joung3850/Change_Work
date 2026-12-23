import fs from 'node:fs/promises';
import {createRequire} from 'node:module';
import {pathToFileURL} from 'node:url';
const req=createRequire('C:/Program Files/WindowsApps/OpenAI.CodexPrimaryRuntime.v26-1123-915-0_26.1123.915.0_x64__3k8sg7r9htsxt/dependencies/node/package.json');
const {FileBlob,SpreadsheetFile}=await import(pathToFileURL(req.resolve('@oai/artifact-tool')).href);
const src='output/미용사_자격증_3개월_주간표_초안.xlsx';
const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(src));
const s=wb.worksheets.getItem('3개월 주간 준비계획');
const phases=[
 ['평가 범위 확인',['PT 주제·교육 대상과 평가 취지를 담당자와 협의','최신 PT 평가표와 항목별 기준 확인','발표시간·평가일·피드백 가능 여부 확인','회사에서 승인한 제품·교육자료 확인','현 업무와 병행할 연습 시간 협의','확인되지 않은 사항과 질문 목록 정리','복습 또는 휴식']],
 ['제품·교육 내용 이해',['과제로 정한 제품의 교육 목적과 핵심 정리','제품 특징과 사용 목적을 교육자료로 학습','사용법 및 주의사항을 공식 자료로 확인','핵심 용어와 모르는 내용 정리','질문 목록을 교육 담당자에게 확인','교육 내용을 본인의 말로 요약','복습 또는 휴식']],
 ['발표 구조 작성',['수강자와 교육 목적에 맞는 도입 구성','핵심 내용의 설명 순서 정리','과제에 필요한 회사소개 범위 확인','과제에 필요한 이론·실습 안내 구성','설명 자료와 발표 원고 초안 작성','자료의 정확성과 흐름 자체 점검','복습 또는 휴식']],
 ['내용 숙지·중간 점검',['발표 초안을 소리 내어 읽고 표현 정리','핵심 내용을 자료를 보며 설명 연습','각 항목을 본인의 말로 설명 연습','실제 평가시간을 확인한 경우 시간 측정','1차 모의 발표 및 점검 기록','가능하면 선임자에게 내용 피드백 요청','복습 또는 휴식']],
 ['발성과 전달력',['발표 녹음 후 발음과 목소리 크기 확인','말하는 속도와 문장 끊기를 연습','반복 표현과 이해하기 어려운 설명 수정','도입과 교육 진행 안내 연습','발표를 녹음해 개선 전후 비교','확인된 발표시간에 맞춰 전체 흐름 점검','복습 또는 휴식']],
 ['판서·질문·태도',['수강자의 이해를 확인할 질문 준비','판서 또는 설명 보조 방법 구성','질문 후 수강자의 반응을 기다리는 연습','자세와 표정·시선 처리를 녹화 점검','2차 모의 발표: 질문과 판서 활용','가능하면 선임자에게 전달·태도 피드백 요청','복습 또는 휴식']],
 ['평가표 기준 종합 점검',['내용 숙지·정리 항목 자체 점검','교육 목적과 진행 방법 안내 점검','발성·발음·속도 항목 점검','질문·판서와 수강자 소통 점검','평가표 5개 항목으로 모의 발표','가능하면 선임자 피드백 후 개선점 정리','복습 또는 휴식']],
 ['최종 보완·평가 준비',['내용 정확성과 보완 사항 재확인','발표자료와 핵심 설명 최종 정리','자세·표정·시선 및 질문 대응 복습','최종 모의 발표와 시간 점검','평가 일정·방법·준비물을 담당자와 협의','평가 또는 추가 보완: 실제 일정에 맞춰 조정','준비 과정과 피드백 정리']]
];
const title=86;
s.getRange(`A${title}`).values=[['PT 평가 2개월 주간 연습계획']];
s.getRange(`A${title+1}`).values=[['자격증 취득 확인 이후 시작하는 8주·56일 제안이며 시작일과 평가일은 미정입니다.']];
s.getRange(`A${title+2}`).values=[['PT 1개 과제 기준 · 실제 주제·발표시간·평가 기준과 피드백 일정은 교육영업부와 협의']];
s.getRange(`A${title+3}`).values=[['PT 일차는 자격증 준비 90일과 별도로 계산하며 연속 7일 단위입니다.']];
s.getRange(`A${title}:H${title+3}`).format.font={name:'맑은 고딕',size:9,color:'#555555'};
s.getRange(`A${title}`).format.font={name:'맑은 고딕',size:15,bold:true,color:'#222222'};
let start=91;
for(let i=0;i<8;i++){
 const [phase,tasks]=phases[i],n=start,dates=n+1,topic=n+2,plan=n+3,note=n+4;
 s.getRange(`A${n}`).values=[['이름']];s.mergeCells(`B${n}:H${n}`);s.getRange(`B${n}`).values=[[`정현도  |  PT 준비 ${i+1}주차 제안`]];
 s.getRange(`A${dates}:H${dates}`).values=[['일차',...tasks.map((_,j)=>`PT ${i*7+j+1}일차`)]];
 s.getRange(`A${topic}:H${topic}`).values=[['준비 단계',...tasks.map(()=>phase)]];
 s.getRange(`A${plan}:H${plan}`).values=[['연습계획\n시간 미정',...tasks]];
 s.getRange(`A${note}:H${note}`).values=[['기록·조정',null,null,null,null,null,null,null]];
 s.getRange(`A${n}:H${note}`).format.borders={preset:'all',style:'thin',color:'#777777'};
 s.getRange(`A${n}:H${note}`).format.verticalAlignment='center';s.getRange(`A${n}:H${note}`).format.horizontalAlignment='center';s.getRange(`A${n}:H${note}`).format.wrapText=true;
 s.getRange(`A${n}:H${dates}`).format.fill='#F2F2F2';s.getRange(`A${topic}:A${note}`).format.fill='#F2F2F2';
 s.getRange(`A${n}:H${dates}`).format.font={name:'맑은 고딕',size:10,bold:true,color:'#222222'};
 s.getRange(`A${n}:H${n}`).format.rowHeight=24;s.getRange(`A${dates}:H${topic}`).format.rowHeight=27;
 s.getRange(`A${plan}:H${plan}`).format.rowHeight=95;s.getRange(`A${note}:H${note}`).format.rowHeight=38;
 start=note+2;
}
wb.recalculate();await (await SpreadsheetFile.exportXlsx(wb)).save('output/미용사_자격증_PT연습_주간표_초안.xlsx');
try{let png=await wb.render({sheetName:'3개월 주간 준비계획',range:'A86:H96',scale:1,format:'png'});await fs.writeFile('working/pt_weekly_preview.png',new Uint8Array(await png.arrayBuffer()));}catch(e){console.error('render:',e.message)}
console.log('PT 일차:',phases.reduce((a,b)=>a+b[1].length,0));
