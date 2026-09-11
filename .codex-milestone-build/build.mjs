import fs from 'node:fs/promises';
import path from 'node:path';
import {pathToFileURL} from 'node:url';
import {Presentation, PresentationFile, FileBlob} from '@oai/artifact-tool';

const SKILL='/home/user/.codex/plugins/cache/openai-primary-runtime/presentations/26.909.11814/skills/presentations';
const ROOT='/home/user/Code/Python/trans';
const BUILD=path.join(ROOT,'.codex-milestone-build');
const OUT=path.join(ROOT,'output','执行侧安全底座-六个月里程碑-单页版.pptx');
const {resolvePresentationFont,finalizePresentation}=await import(pathToFileURL(path.join(SKILL,'container_tools/artifact_tool_utils.mjs')).href);
const FONT=resolvePresentationFont({fontFamily:'Noto Sans CJK SC'});
const fontPolicy={basis:'design',families:[FONT]};
const p=Presentation.create({slideSize:{width:1280,height:720}});
const s=p.slides.add();
s.background.fill='#F7F9FC';
function txt(name,text,x,y,w,h,size,color='#17324D',bold=false){
  const o=s.shapes.add({geometry:'textbox',name,position:{left:x,top:y,width:w,height:h},fill:'none',line:{fill:'none',width:0}});
  o.text=text;
  o.text.style={typeface:FONT,fontSize:size,color,bold,autoFit:'none',wrap:'none',verticalAlignment:'middle',insets:{left:0,right:0,top:0,bottom:0}};
  return o;
}
txt('slide-title','执行侧安全底座：六个月里程碑',60,42,1160,60,40,'#17324D',true);
txt('objective','第 3 月形成最小可用版本，第 6 月完成小范围试点交付',60,115,1160,36,24,'#2F6F73',true);
const rows=[
 ['时间','阶段目标','月底达到的程度'],
 ['第 1 月','确认基础能力','文件上传、Python 计算、下载和权限测试通过'],
 ['第 2 月','提供账号服务','两人独立登录、提交任务，仅访问本人文件'],
 ['第 3 月','最小可用版本','接入 Agent，落实访问限制、资源限额和异常终止'],
 ['第 4 月','支持持续使用','文件跨任务保留，支持排队和备份恢复'],
 ['第 5 月','小范围试用','3–5 人试用 5 个工作日，修复影响使用的问题'],
 ['第 6 月','完成试点交付','5–10 人观察 10 个工作日，完成验收与运维交接'],
];
const table=s.tables.add({rows:7,columns:3,left:60,top:183,width:1160,height:392,columnWidths:[136,226,798],
 values:rows.map((row,r)=>row.map((v,c)=>[{run:v,textStyle:{typeface:FONT,fontSize:r===0?'21px':'24px',bold:r===0||c<2,color:r===0?'#FFFFFF':c<2?'#17324D':'#283A48'}}]))});
table.borders.assign({style:'solid',fill:'#D8E1EA',width:0.6});
for(let r=0;r<7;r++){
 table.rows[r].height=56;
 for(let c=0;c<3;c++){
  const cell=table.getCell(r,c);
  cell.fill=r===0?'#17324D':(r===3||r===6)?'#E8F3F2':'#FFFFFF';
  cell.text.style={typeface:FONT,fontSize:r===0?21:24,bold:r===0||c<2,color:r===0?'#FFFFFF':c<2?'#17324D':'#283A48',alignment:'left',verticalAlignment:'middle',autoFit:'none',wrap:'none',insets:{left:18,right:12,top:8,bottom:8}};
 }
}
txt('scope','首版范围：固定 Python 环境，最多 3 个任务同时运行，其余排队',60,606,1160,30,20,'#2F6F73',true);
txt('staffing','投入假设：1 名主开发，基础设施同事协助；账号、机器和存储条件在第 1 月确认',60,648,1160,27,18,'#607080');
s.speakerNotes.textFrame.setText('依据：/home/user/Code/Python/trans/执行侧安全底座-六个月里程碑-MVP保守版.md，第 3–6 节。\n本页为计划目标，月份自正式投入起算。第 3 月验收身份授权、任务闭环、文件及执行隔离、网络与资源限额、终止清理、日志和最小恢复能力。第 4 月完善环境复用与持续使用。第 5 月关键问题解决后再扩大试点。第 6 月仅交付 5–10 名指定用户的试点范围，未承诺高可用、GPU、通用浏览器或任意软件环境。固定并发上限 3 个，超额排队。');
const candidate=path.join(BUILD,'candidate.pptx');
await(await PresentationFile.exportPptx(p)).save(candidate);
await finalizePresentation({workspaceDir:ROOT,candidatePath:candidate,finalPath:OUT,explicitTotalSlideCount:1,requiredNativeTableOwnerSlides:[1],requiredNativeChartOwnerSlides:[],fontPolicy,
 pythonExecutable:'/home/user/.cache/codex-runtimes/codex-primary-runtime/dependencies/python/bin/python3',
 integrityValidatorPath:path.join(SKILL,'container_tools/inspect_presentation_package_integrity.py'),
 layoutValidatorPath:path.join(SKILL,'container_tools/inspect_presentation_layout_geometry.py'),
 layoutArgs:['--expected-slide-size-emu','12192000,6858000','--validate-heading-fit','--require-native-table-slide','1'],verifyArtifactToolImport:true,receiptPath:path.join(BUILD,'validation.json')});
const final=await PresentationFile.importPptx(await FileBlob.load(OUT));
const png=await final.slides.items[0].export({format:'png',scale:1.5});
await fs.writeFile(path.join(BUILD,'preview.png'),new Uint8Array(await png.arrayBuffer()));
console.log(JSON.stringify({final:OUT,slides:final.slides.items.length,preview:path.join(BUILD,'preview.png')}));
