import { CHECKLIST_GROUPS, emptyChecklist, type NoticeChecklist } from './noticeChecklist';

/** Preserve list boundaries while joining hard wraps inside dates and Chinese words. */
export function cleanNotice(text: string): string {
  const lines = text.replace(/[０-９％]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0))
    .replace(/[\u200b\ufeff\u00ad]/g, '').split(/\r?\n|\f/);
  const result: string[] = [];
  let previous = '';
  for (const raw of lines) {
    const line = raw.trim().replace(/([\d年月日])[ \t　]+(?=[\d年月日])/g, '$1');
    if (!line || /^(?:[-—–]+\s*\d{1,3}\s*[-—–]+|第\s*\d+\s*页(?:[，, ]*共\s*\d+\s*页)?|\d{1,3}\/\d{1,3})$/.test(line)) continue;
    if (/^\d{1,3}$/.test(line) && !/[\d年月]$/.test(previous)) continue;
    const join = /[\d年月]$/.test(previous) && /^[\d年月日]/.test(line) ||
      /(?:写成|格式为|统一用|填写为)[：:]?$/.test(previous) && /^[“「"‘]?(?:\d{4}|YYYY)/.test(line) ||
      (previous.length >= 18 && /[\u4e00-\u9fff，、]$/.test(previous) && /^[\u4e00-\u9fff]/.test(line) &&
        !/^(?:[一二三四五六七八九十]+[、.]|电子版|纸质|国家.*所交材料)/.test(line));
    if (previous && !join) result.push('\n');
    result.push(line);
    previous = line;
  }
  return result.join('');
}

export function noticePublisher(text: string): string {
  return text.slice(0, 180).replace(/\s/g, '').match(/(?:^|共青团|关于|【|《|由|来自)([\u4e00-\u9fff]{2,12}?(?:大学(?:[\u4e00-\u9fff]{2,8}学院)?|学院|省教育厅))/)?.[1] ?? '';
}

const deadline = /截止|截至|上交|报送|上报|交至|提交|递交|交齐|交到|收齐|送交|报至|材料报|上传至/;
const datePattern = /(?:\d{4}年)?(?:1[0-2]|0?[1-9])月(?:[12]\d|3[01]|0?[1-9])(?:日|号|(?=上交|提交|截止|[-—至]\d{1,2}日))(?:[—–\-至到~～]{1,2}(?:\d{4}年)?(?:\d{1,2}月)?\d{1,2}日)?(?:[（(](?:星期|周)[一二三四五六日天][）)])?(?:(?:上午|下午|中午|晚上)?\d{1,2}(?:[:：]\d{2}(?:[-—至]\d{1,2}[:：]\d{2})?|点(?:半|\d{1,2}分)?|时(?:\d{1,2}分)?))?/g;

function dateItems(text: string): string[] {
  const events = new Map<string, number>();
  for (const match of text.matchAll(datePattern)) {
    const at = match.index!;
    const left = text.slice(Math.max(0, at - 32), at).split(/[。；\n]/).pop()!;
    const end = at + match[0].length;
    // 例如“11月6日12：00前，上报纸质版”。只接续紧随日期的动作，不跨到下一个日期。
    const right = text.slice(end, end + 42).replace(/^(前|期间)?[，,]/, '$1').split(/[。；\n，,]|\d{1,2}月/)[0];
    const before = left.split(/[，、]|\d日/).pop()!;
    // Adjacent labels can be separated by spaces only in Word tables.
    const context = before + right.split(/(?:公示|会议|签名|申请)日期[：:]/)[0];
    let label = '';
    let priority = 3;
    if (/(?:申请|申报)(?:时间|日期|书日期|表日期)[为是：:在]*$/.test(before)) {
      label = '申请时间'; priority = 0;
    } else if (/签[名字署](?:时间|日期)?[为是：:在]*$/.test(before) || /^(?:辅导员)?签[名字]/.test(right)) {
      label = (before + right).includes('辅导员') ? '辅导员签名时间' : '签字时间'; priority = 0;
    } else if (deadline.test(context) || /^前将.{0,10}(?:表|材料|名单)/.test(right) || /^前/.test(right) && /材料|交|报/.test(left)) {
      label = '材料上交截止日期'; priority = 1;
    } else if (/召开班会/.test(right)) {
      label = '班会时间';
    } else if (/公布|笔试考核/.test(right)) {
      label = right.includes('公布') ? '结果公布' : '笔试考核';
    } else if (/审核/.test(right)) {
      label = '审核';
    } else if (/公示/.test(context)) {
      label = '公示日期'; priority = 2;
    } else if (/评审会|会议日期|评议会|评审时间/.test(context)) {
      label = '评审会日期'; priority = 2;
    } else if (/申请|申报|报名/.test(context) || /(?:申请|申报|认定|办理|报名).{0,14}起至$/.test(left)) label = '申请时间';
    else if (/时间[:：](?:.+、)?$/.test(left) || /答辩|评阅|审核|工作时间|公示期|提交时间|填报|填表|办理|系统开放|完成/.test(context)) {
      label = context.match(/预答辩|答辩|评阅|审核|填报|填表|办理|系统开放|完成/)?.[0] ?? '工作时间';
    }
    if (!label) continue;
    const program = left.includes('励志') ? '励志' : left.includes('助学金') ? '助学金' : '';
    const date = match[0].replace(/月(\d{1,2})$/, '月$1日');
    const value = `${program ? program + ' · ' : ''}${label}：${date}`;
    events.set(value, priority);
  }
  return [...events.keys()].sort((a, b) => events.get(a)! - events.get(b)!);
}

function eligibilityItems(text: string): string[] {
  const result: string[] = [];
  const rank = /(?:成绩|班级|专业|排名|综合考评|年级)[^，。；、（）\n]{0,12}?前(\d{1,2}(?:\.\d+)?%)/.exec(text);
  if (rank && !/未进入|没有进入/.test(rank[0])) result.push(rank[0]);
  else if (/前\d{1,2}%[，、且并]?(?:无挂科|无不及格)/.test(text)) result.push(text.match(/前\d{1,2}%/)![0]);
  if (/无挂科|无任何不及格|无不及格|无挂考|不得有挂科/.test(text)) result.push('无挂科');
  if (/家庭经济困难学生认定数据库|家庭经济困难学生库|家庭经济困难认定库/.test(text)) result.push('须在家庭经济困难学生认定数据库内');
  if (/二年级(?:（含二年级）|\(含二年级\)|及|或)?以上/.test(text)) result.push('二年级及以上');
  if (/专升本[^，。；\n]{0,20}第二年/.test(text)) result.push('专升本第二年起可申请');
  if (/(?:国奖|国家奖学金)[^，。；\n]{0,24}(?:不允许评选|不得同时|不可兼得|不能兼得|不能同时|不可同时)[^，。；\n]{0,16}励志|(?:国家奖学金|国奖)[与和、或](?:国家)?励志(?:奖学金)?(?:不可|不能|不得)兼得/.test(text)) result.push('国奖与励志不可兼得');
  for (const clause of text.split(/[。；，\n]/)) {
    if (clause.length > 60 || clause.length < 5) continue;
    if (/年满\d+周岁|周岁以上|一年级学生不具备|全日制.{0,12}(?:本科|研究生|在校|学生)|无违纪|无处分|未受.{0,8}处分|不得重复申报|不得再次申报|不得转|不允许转|未受到退学|完成.{1,12}必修课|考试合格|课程成绩优秀|体育考试成绩合格|团队一般不少于|取得规定的总学分|不得出现[A-Z]/.test(clause)) result.push(stripIndex(clause));
  }
  return result;
}

function stripIndex(line: string) {
  return line.replace(/^(?:[（(][一二三四五六七八九十\d]+[）)]|[一二三四五六七八九十\d]+[．.、])/, '').replace(/[：:。；，]+$/, '');
}

const numbered = /^(?:[（(](\d{1,2})[）)]|(\d{1,2})[、．.])/;
const material = /表|证书|照片|申请书|视频|证明|成绩单|记录|复印件|报告|附件|名单|模板|论文|摘要|推荐信|材料|档案袋|文件|一式|原件/;

function extractMaterials(text: string, items: NoticeChecklist) {
  let group: 'electronic' | 'paper' | null = null;
  let program = '';
  let sequence = 0;
  const lines = text.replace(/([；，。])(?=[（(]?\d[)）.、])/g, '\n').split(/[\n。；]/);
  for (const raw of lines) {
    const line = stripIndex(raw);
    if (!line) continue;
    if (/^(?:国家)?(?:励志奖学金|助学金).{0,12}(?:所交材料|月\d{1,2}日?上交)/.test(line)) {
      program = line.includes('励志') ? '励志' : '助学金';
      group = null;
      sequence = 0;
      continue;
    }
    const header = /^(纸质(?:版)?|电子(?:版|稿|文档))(?:材料|文件|及顺序|装袋顺序|清单|及装袋顺序)*[：:（(]?/.exec(line);
    if (header && /[：:（(]|顺序|材料$|版$/.test(line)) {
      group = header[1].startsWith('纸') ? 'paper' : 'electronic';
      sequence = 0;
      const rest = line.slice(header[0].length);
      if (group === 'electronic' && material.test(rest)) {
        for (const part of rest.split(/[，、]/)) {
          if (part && part.length <= 55) items.electronic.push((program && !part.includes(program) ? program + ' · ' : '') + part);
        }
      } else if (group === 'paper' && rest && !/档案袋|顺序/.test(rest)) {
        for (const part of rest.split('、')) if (material.test(part)) items.paper.push(part);
      }
      continue;
    }
    const index = numbered.exec(raw);
    if (group && index && Number(index[1] ?? index[2]) === sequence + 1) {
      sequence++;
      const value = line.replace(/^\d{4}-\d{4}学年度普通高等学校(?:国家励志奖学金|国家助学金)/, '').replace(/（推荐理由.*$/, '');
      items[group].push(`${program ? program + ' ' : ''}${sequence}. ${value}`);
      continue;
    }
    if (index || /^[一二三四五六七八九十]+、/.test(raw)) group = null;
    if (!material.test(line)) continue;
    for (const clause of line.split(/[，]/)) {
      if (clause.length < 4 || clause.length > 56 || !material.test(clause) || /宣布|讨论|宣读/.test(clause)) continue;
      if (/不再报送|无需提交|不需提交/.test(clause)) items.other.push(clause);
      else if (/电子版|电子稿|电子文档|电子材料|电子文件|扫描件|上传|发至|发送至/.test(clause)) items.electronic.push(clause);
      else if (/纸质|装袋|一式[两一二三四五六\d]份|打印|复印件/.test(clause)) items.paper.push(clause);
      else if (/(?:提交|报送|上交|提供|递交|交至|交教|交到|送交).{0,20}(?:表|证明|申请书|名单|报告|论文|摘要|原件)|《[^》]+》.{0,10}(?:交|报送)/.test(clause)) items.other.push(clause);
    }
  }
  for (const item of text.matchAll(/一个班一个档案袋|以班级(?:的)?名称命名|一式[两一二三四五六\d]份|(?:文件名|命名规则|命名格式|命名)[为：:]{1,2}[^。；\n，）]{2,48}|以“[^”\n]{2,48}”命名|用[^，。；\n]{2,24}\+[^，。；\n]{2,24}命名|不得少于\d{2,5}字/g)) {
    if (![...items.electronic, ...items.paper].some((value) => value.includes(item[0]))) items.other.unshift(item[0]);
  }
}

export function extractChecklist(clean: string): NoticeChecklist {
  const text = clean.replace(/[^\S\n]/g, '');
  const items = emptyChecklist();
  items.dates = dateItems(text);
  items.eligibility = eligibilityItems(text);
  extractMaterials(text, items);
  for (const { key, limit } of CHECKLIST_GROUPS) {
    items[key] = [...new Set(items[key].filter((value) => value.length <= 80))].slice(0, limit);
  }
  return items;
}
