import fs from 'node:fs/promises';
import path from 'node:path';
import {pathToFileURL} from 'node:url';
import {Presentation, PresentationFile, FileBlob} from '@oai/artifact-tool';

const SKILL='/home/user/.codex/plugins/cache/openai-primary-runtime/presentations/26.909.11814/skills/presentations';
const ROOT='/home/user/Code/Python/trans';
const BUILD=path.join(ROOT,'.codex-milestone-build');
const OUT=path.join(ROOT,'output','执行侧安全底座-六个月里程碑-时间轴版.pptx');
const {resolvePresentationFont,finalizePresentation}=await import(pathToFileURL(path.join(SKILL,'container_tools/artifact_tool_utils.mjs')).href);
const FONT=resolvePresentationFont({fontFamily:'Noto Sans CJK SC'});
const p=Presentation.create({slideSize:{width:1280,height:720}});
const s=p.slides.add();
s.background.fill='#F7F9FC';
function txt(name,text,x,y,w,h,size,color='#17324D',bold=false,align='left'){
  const o=s.shapes.add({geometry:'textbox',name,position:{left:x,top:y,width:w,height:h},fill:'none',line:{fill:'none',width:0}});
  o.text=text;
  o.text.style={typeface:FONT,fontSize:size,color,bold,alignment:align,autoFit:'none',wrap:'none',verticalAlignment:'middle',insets:{left:0,right:0,top:0,bottom:0}};
  return o;
}
txt('slide-title','执行侧安全底座：六个月里程碑',60,42,1160,60,40,'#17324D',true);
txt('objective','第 3 月形成最小可用版本，第 6 月完成小范围试点交付',60,115,1160,36,24,'#2F6F73',true);
s.shapes.add({name:'timeline-rail',geometry:'line',position:{left:140,top:318,width:1000,height:0},fill:'none',line:{fill:'#BBCBD7',width:3}});
const stages=[
  ['确认基础能力',['上传、计算、下载','及权限测试通过']],
  ['提供账号服务',['两人独立登录','文件和任务隔离']],
  ['最小可用版本',['接入 Agent','限制权限与资源','异常任务可终止']],
  ['支持持续使用',['文件跨任务保留','任务排队','支持备份恢复']],
  ['小范围试用',['3–5 人试用','5 个工作日','修复关键问题']],
  ['完成试点交付',['5–10 人观察','10 个工作日','验收与运维交接']],
];
stages.forEach(([title,lines],i)=>{
  const cx=140+i*200, key=i===2||i===5, c=key?'#2F6F73':'#17324D', r=key?12:9;
  txt(`month-${i+1}`,`第 ${i+1} 月`,cx-90,254,180,38,26,c,true,'center');
  s.shapes.add({name:`milestone-${i+1}`,geometry:'ellipse',position:{left:cx-r,top:318-r,width:r*2,height:r*2},fill:key?'#2F6F73':'#F7F9FC',line:{fill:key?'#2F6F73':'#829BAE',width:key?0:3}});
  txt(`stage-${i+1}`,title,cx-94,355,188,38,24,c,true,'center');
  lines.forEach((line,j)=>txt(`detail-${i+1}-${j+1}`,line,cx-94,412+j*32,188,30,20,'#435565',false,'center'));
});
txt('scope','首版范围：固定 Python 环境，最多 3 个任务同时运行，其余排队',60,606,1160,30,20,'#2F6F73',true);
txt('staffing','投入假设：1 名主开发，基础设施同事协助，账号、机器和存储条件在第 1 月确认',60,648,1160,27,18,'#607080');
s.speakerNotes.textFrame.setText('依据：/home/user/Code/Python/trans/执行侧安全底座-六个月里程碑-MVP保守版.md，第 3–6 节。\n本页为计划目标，月份自正式投入起算。第 1 月验证文件上传、Python 计算、结果下载及权限控制。第 3 月验收身份授权、任务闭环、文件及执行隔离、网络与资源限额、终止清理、日志和最小恢复能力。第 4 月完善持续使用能力。第 5 月连续试用 5 个工作日，关键问题解决后再扩大试点。第 6 月连续观察 10 个工作日，仅交付 5–10 名指定用户的试点范围，未承诺高可用、GPU、通用浏览器或任意软件环境。本计划不含进化与发布治理，固定并发上限 3 个，超额排队。');
const candidate=path.join(BUILD,'timeline-candidate.pptx');
await(await PresentationFile.exportPptx(p)).save(candidate);
await finalizePresentation({workspaceDir:ROOT,candidatePath:candidate,finalPath:OUT,explicitTotalSlideCount:1,requiredNativeTableOwnerSlides:[],requiredNativeChartOwnerSlides:[],fontPolicy:{basis:'design',families:[FONT]},
 pythonExecutable:'/home/user/.cache/codex-runtimes/codex-primary-runtime/dependencies/python/bin/python3',
 integrityValidatorPath:path.join(SKILL,'container_tools/inspect_presentation_package_integrity.py'),
 layoutValidatorPath:path.join(SKILL,'container_tools/inspect_presentation_layout_geometry.py'),
 layoutArgs:['--expected-slide-size-emu','12192000,6858000','--validate-heading-fit'],verifyArtifactToolImport:true,receiptPath:path.join(BUILD,'timeline-validation.json')});
const final=await PresentationFile.importPptx(await FileBlob.load(OUT));
const png=await final.slides.items[0].export({format:'png',scale:1.5});
await fs.writeFile(path.join(BUILD,'timeline-preview.png'),new Uint8Array(await png.arrayBuffer()));
console.log(JSON.stringify({final:OUT,slides:final.slides.items.length,preview:path.join(BUILD,'timeline-preview.png')}));
