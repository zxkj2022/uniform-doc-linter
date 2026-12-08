/**
 * scenarioGuides.ts — 6 大场景「填表避坑图鉴 + 非套话高分写作骨架」纯数据.
 *
 * 全部内容是结构与口径提示：只给「每段写什么、大概多少字」，绝不替学生编造
 * 任何经历、奖项或数字。骨架复制出来是一份带占位标记的提纲，学生照着填自己的
 * 真实情况即可。
 */
import type { TemplateScenarioId } from '../core/templateGenerator';

export interface GuidePitfall {
  /** 一句话标题（卡片主文案）。 */
  title: string;
  /** 具体怎么错、正确口径是什么。 */
  detail: string;
  /** 被退回时评审/辅导员通常怎么说。 */
  consequence: string;
}

export interface SkeletonParagraph {
  /** 段落任务，如「学术成绩」。 */
  heading: string;
  /** 这一段必须落到实处的要点。 */
  points: string[];
  /** 建议字数。 */
  words: number;
}

export interface WritingSkeleton {
  id: string;
  /** 骨架名，如「学术竞赛型」。 */
  name: string;
  /** 适合谁用。 */
  fitFor: string;
  /** 建议总字数（各段之和）。 */
  totalWords: number;
  paragraphs: SkeletonParagraph[];
}

export interface ScenarioGuide {
  templateId: TemplateScenarioId;
  presetId: string;
  /** 场景名，与空表库一致。 */
  scenario: string;
  /** 这一张表最核心的一句话提醒。 */
  headline: string;
  /** 最易被退回的 5 个坑。 */
  pitfalls: GuidePitfall[];
  /** 2 套非套话写作骨架。 */
  skeletons: WritingSkeleton[];
}

/* ------------------------------------------------------------------ */
/* 6 大场景                                                            */
/* ------------------------------------------------------------------ */

export const SCENARIO_GUIDES: readonly ScenarioGuide[] = [
  {
    templateId: 'scholarship',
    presetId: 'cn-uni-scholarship-v1',
    scenario: '奖助学金申请表',
    headline: '评审看的是「可核对的实绩」，不是形容词堆叠。',
    pitfalls: [
      {
        title: '申请理由写成口号，没有一条可核对的事实',
        detail:
          '「学习努力、表现优秀」这类句子在评审表里等于空白。要写清绩点/排名、通过了哪项考试、承担了哪项工作、覆盖了多少人次。',
        consequence: '常见退回意见：「理由太空，无法证明符合评审条件」',
      },
      {
        title: '文件名没按「学号-姓名-表名」命名',
        detail:
          '命名是归档的第一道关。学号写错一位、姓名写成拼音、漏掉表名，班委收齐后无法按人排序。',
        consequence: '班委直接在群里点名退回，不进入评审',
      },
      {
        title: '日期写成「2025年9月1日」或「2025/9」',
        detail:
          '表格只要求写到年月，统一用 YYYY.MM（如 2025.09）。多写日期、用斜杠、月份不补零都算不规范。',
        consequence: '格式审查环节被标红，需要重新改表',
      },
      {
        title: '身份证号与性别、出生年月对不上',
        detail:
          '身份证第 17 位奇偶决定性别，第 7–12 位是出生年月。抄错一位就会和表内「性别」「出生年月」矛盾。',
        consequence: '被判定为信息不一致，需要本人到学工办核验',
      },
      {
        title: '表格被撑到第二页，评审只看第一页',
        detail:
          '理由写太长、照片被拉大、页边距被改过，都会把表格挤跨页。控制在规定页数内，长文本宁可精炼。',
        consequence: '跨页后第二页内容常被漏看，等于没写',
      },
    ],
    skeletons: [
      {
        id: 'scholarship-academic',
        name: '学术竞赛型',
        fitFor: '成绩排名靠前、有竞赛或科研经历的同学',
        totalWords: 320,
        paragraphs: [
          {
            heading: '学业成绩（可核对）',
            points: [
              '写清学年、绩点或专业排名（用百分制或名次，别写「名列前茅」）',
              '列 1–2 项有证书的考试或课程成绩',
            ],
            words: 90,
          },
          {
            heading: '科研 / 竞赛实绩',
            points: [
              '写清项目或赛事全称、级别、本人承担的角色',
              '写清获奖等级与时间，团队奖项要说明本人分工',
            ],
            words: 120,
          },
          {
            heading: '社会服务与班级贡献',
            points: [
              '写清岗位、服务时长、覆盖人数等能量化的数字',
              '一句话说明这项工作解决了什么问题',
            ],
            words: 70,
          },
          {
            heading: '申请承诺',
            points: ['一句话说明材料真实、愿意接受核验'],
            words: 40,
          },
        ],
      },
      {
        id: 'scholarship-service',
        name: '实践服务型',
        fitFor: '学生干部、志愿者、社会实践经历突出的同学',
        totalWords: 320,
        paragraphs: [
          {
            heading: '服务岗位与时长',
            points: [
              '写清担任的职务、起止时间、累计服务时长',
              '写清服务对象是谁（班级 / 社区 / 乡村学校）',
            ],
            words: 100,
          },
          {
            heading: '做成了哪几件具体事',
            points: [
              '挑 2 件最能说明问题的事，写清「做了什么—结果如何」',
              '有数据就上数据（场次、人次、覆盖范围）',
            ],
            words: 130,
          },
          {
            heading: '能力与收获',
            points: ['写清从中沉淀下来的能力，而不是空泛的「锻炼了自己」'],
            words: 50,
          },
          {
            heading: '申请承诺',
            points: ['一句话说明材料真实、愿意接受核验'],
            words: 40,
          },
        ],
      },
    ],
  },
  {
    templateId: 'aid',
    presetId: 'cn-uni-aid-v1',
    scenario: '家庭经济困难认定表',
    headline: '口径一致比数字好看更重要：家庭人口、年收入、认定类型要互相印证。',
    pitfalls: [
      {
        title: '家庭人口与户口簿、证明材料对不上',
        detail:
          '家庭人口按「共同生活且有抚养关系」统计。漏算在外读书的兄弟姐妹、或多算了已独立的亲属，都会被核出来。',
        consequence: '认定材料被退回重开证明，错过当批认定时间',
      },
      {
        title: '人均年收入用「家庭年收入」冒充',
        detail:
          '人均年收入 = 家庭年总收入 ÷ 家庭人口。直接填家庭总收入的，等于口径错位。',
        consequence: '核算时被发现口径错误，认定等级被下调',
      },
      {
        title: '认定类型勾了不止一项，或者一个都没勾',
        detail:
          '特别困难 / 一般困难 / 不困难只能勾一项。方框没勾、勾了两个，系统里都算无效。',
        consequence: '表格被判「勾选项未填写」，直接退回',
      },
      {
        title: '资助申请理由写成诉苦，没有可核对信息',
        detail:
          '要写清家庭经济来源、主要支出项（学费、医疗、赡养）、已获得的资助情况，而不是反复强调「家里很困难」。',
        consequence: '评审无法判断困难程度，建议补充材料',
      },
      {
        title: '证明材料是旧年份的',
        detail:
          '收入证明、户口簿复印件一般要求在有效期内。用去年甚至更早的材料，会被认为未更新。',
        consequence: '需要重新开具证明，认定顺延到下一批',
      },
    ],
    skeletons: [
      {
        id: 'aid-income',
        name: '收入来源型',
        fitFor: '家庭主要收入来自务农、务工或个体经营的同学',
        totalWords: 260,
        paragraphs: [
          {
            heading: '家庭基本情况',
            points: [
              '写清家庭人口构成（几口人、各自身份与在读情况）',
              '写清家庭所在地区与居住情况',
            ],
            words: 70,
          },
          {
            heading: '主要收入来源',
            points: [
              '写清收入类型（务农 / 务工 / 个体经营 / 退休金）',
              '写清收入是否稳定、是否有季节性中断',
            ],
            words: 80,
          },
          {
            heading: '主要支出项',
            points: [
              '分项列出学费生活费、医疗、赡养等刚性支出',
              '说明是否存在突发性大额支出',
            ],
            words: 70,
          },
          {
            heading: '已获资助与承诺',
            points: ['写清本学年已获得的资助项目', '一句话承诺材料真实'],
            words: 40,
          },
        ],
      },
      {
        id: 'aid-burden',
        name: '家庭负担型',
        fitFor: '家里有长期医疗、赡养或多子女就学负担的同学',
        totalWords: 260,
        paragraphs: [
          {
            heading: '家庭人口与负担构成',
            points: [
              '写清需要抚养 / 赡养的人数与各自情况',
              '写清在读兄弟姐妹的数量与学段',
            ],
            words: 80,
          },
          {
            heading: '长期支出说明',
            points: [
              '写清长期医疗、康复或照护支出的大致性质与频率',
              '说明这类支出对家庭收入的影响',
            ],
            words: 90,
          },
          {
            heading: '本人已做的努力',
            points: ['写清勤工俭学、奖学金等自筹部分', '说明这些收入如何用于学业'],
            words: 50,
          },
          {
            heading: '承诺',
            points: ['一句话承诺材料真实、愿意接受家访或核验'],
            words: 40,
          },
        ],
      },
    ],
  },
  {
    templateId: 'merit',
    presetId: 'cn-uni-merit-v1',
    scenario: '评优评先申报表',
    headline: '主要事迹要「带时间、带级别、带角色」，三样缺一样就不算实绩。',
    pitfalls: [
      {
        title: '命名漏了班级',
        detail:
          '评优评先按班级汇总排序，命名格式是「班级-学号-姓名-表名.docx」。漏掉班级，班委无法归档到对应班。',
        consequence: '班委退回重命名，错过汇总截止时间',
      },
      {
        title: '主要事迹只写头衔，不写做了什么',
        detail:
          '「担任班长」不是事迹。要写清组织了什么、覆盖多少人、带来了什么变化。',
        consequence: '评委认为事迹不具体，评审时吃亏',
      },
      {
        title: '获奖级别写错（省级写成国家级）',
        detail:
          '奖项级别必须与证书一致。团队奖要写清本人排名或分工，不能把集体奖写成个人奖。',
        consequence: '被认定材料不实，可能取消当次评优资格',
      },
      {
        title: '政治面貌写成简称',
        detail:
          '「团员」应写「共青团员」，「预备党员」应写「中共预备党员」。简称在系统里匹配不上标准枚举。',
        consequence: '字段校验不通过，需要改表重交',
      },
      {
        title: '证件照被拉伸或没贴',
        detail:
          '一寸照宽高比约 5:7。拖动图片时把宽高一起拉，会把人脸拉变形；照片格还留着提示文字也算没贴。',
        consequence: '公示材料需要重做，影响公示时间',
      },
    ],
    skeletons: [
      {
        id: 'merit-student-leader',
        name: '学生干部型',
        fitFor: '担任班委、团支书、学生组织骨干的同学',
        totalWords: 300,
        paragraphs: [
          {
            heading: '任职与职责',
            points: ['写清职务、任期、负责的具体板块', '写清对接的对象与规模'],
            words: 80,
          },
          {
            heading: '代表性工作（挑 2 件）',
            points: [
              '每件按「起因—做了什么—结果」写',
              '结果尽量量化：场次、人次、通过率、变化幅度',
            ],
            words: 130,
          },
          {
            heading: '获奖与荣誉',
            points: ['按时间倒序列 2–3 项，写清级别与颁奖单位'],
            words: 50,
          },
          {
            heading: '自我评价',
            points: ['一句话概括工作风格，一句话说明仍需改进之处'],
            words: 40,
          },
        ],
      },
      {
        id: 'merit-volunteer',
        name: '志愿服务型',
        fitFor: '志愿时长长、有社会实践或公益项目经历的同学',
        totalWords: 300,
        paragraphs: [
          {
            heading: '服务概况',
            points: ['写清服务类型、累计时长、服务地点与对象'],
            words: 80,
          },
          {
            heading: '印象最深的一次服务',
            points: [
              '写清当时面对的具体问题',
              '写清自己承担的部分与最终结果',
            ],
            words: 120,
          },
          {
            heading: '获奖与荣誉',
            points: ['列优秀志愿者、优秀实践团队等，写清级别'],
            words: 60,
          },
          {
            heading: '自我评价',
            points: ['一句话说明这项经历带来的改变'],
            words: 40,
          },
        ],
      },
    ],
  },
  {
    templateId: 'party',
    presetId: 'cn-uni-party-v1',
    scenario: '入党 / 推优考察表',
    headline: '党团材料审的是时间线：任何一环断档，整份材料都要补。',
    pitfalls: [
      {
        title: '时间线断档：入团、递交申请书、确定为积极分子之间有空隙',
        detail:
          '各节点日期要能首尾相接。中间缺了哪一段，支部会要求补充说明材料。',
        consequence: '支部退回补充材料，考察期顺延',
      },
      {
        title: '日期格式不统一',
        detail:
          '党团材料一般要求「YYYY年MM月」。同一份表里混用「2024.09」和「2024年9月」会被直接标出。',
        consequence: '格式审查不通过，需要重新填表',
      },
      {
        title: '表格跨页被拆成两截',
        detail:
          '党团材料对版式要求最严，表格一旦跨页，装订后骑缝章盖不上，直接判不合规。',
        consequence: '材料被退回重排，严重时错过推优时间',
      },
      {
        title: '个人自传写成简历或决心书',
        detail:
          '自传要按时间顺序写思想认识的变化过程，不是把获奖列一遍，也不是反复写「我要努力」。',
        consequence: '支部认为自传不合格，要求重写',
      },
      {
        title: '培养联系人 / 意见栏空着',
        detail:
          '需要他人填写的栏目，学生自己先留空即可，但表头不能删、不能写「无」。',
        consequence: '材料不完整，无法进入下一环节',
      },
    ],
    skeletons: [
      {
        id: 'party-timeline',
        name: '时间线叙事型',
        fitFor: '入团早、经历节点清晰的同学',
        totalWords: 400,
        paragraphs: [
          {
            heading: '启蒙阶段（写清起点）',
            points: ['写清什么时候、因为什么事开始关注党组织', '写清入团时间与当时的认识'],
            words: 90,
          },
          {
            heading: '递交申请书后的变化',
            points: [
              '写清递交时间',
              '写清此后在学习、工作、生活中具体改变了什么行为',
            ],
            words: 120,
          },
          {
            heading: '确定为积极分子后的实践',
            points: [
              '写清参加的组织生活、理论学习或服务活动',
              '写清这些经历让自己对哪一点认识更深',
            ],
            words: 130,
          },
          {
            heading: '当前差距与打算',
            points: ['写清自己看到的不足', '写清下一阶段具体打算怎么做'],
            words: 60,
          },
        ],
      },
      {
        id: 'party-thought',
        name: '思想成长型',
        fitFor: '经历节点不多、但思想认识变化明显的同学',
        totalWords: 400,
        paragraphs: [
          {
            heading: '最初的认识',
            points: ['写清入学时对党组织的理解停留在哪一层', '避免写成口号'],
            words: 90,
          },
          {
            heading: '触动我的一件具体事',
            points: [
              '写清一件真实经历（课程、实践、身边党员的做法）',
              '写清这件事改变了我哪个具体判断',
            ],
            words: 130,
          },
          {
            heading: '把认识落到行动',
            points: ['写清此后坚持做的一件具体事', '写清遇到的困难与如何处理'],
            words: 120,
          },
          {
            heading: '当前差距与打算',
            points: ['写清不足与下一阶段计划'],
            words: 60,
          },
        ],
      },
    ],
  },
  {
    templateId: 'graduate',
    presetId: 'cn-uni-graduate-v1',
    scenario: '毕业生登记与就业推荐表',
    headline: '这张表进档案：生源地、专业全称、毕业时间三处错一处都很麻烦。',
    pitfalls: [
      {
        title: '生源地只写到省或县',
        detail:
          '生源地要精确到地级市（如「浙江省杭州市」）。只写「浙江」或「杭州余杭」都可能与就业派遣系统对不上。',
        consequence: '派遣信息核对不通过，影响报到证办理',
      },
      {
        title: '专业写简称或方向名',
        detail:
          '专业必须写教育部专业目录里的全称（如「计算机科学与技术」），不能写「计科」「软工方向」。',
        consequence: '档案信息与学籍库不一致，需要回校更正',
      },
      {
        title: '毕业时间写成预计日期或带日',
        detail:
          '毕业时间统一写到年月。写成「2026年6月30日」或「预计2026.06」都会被标出。',
        consequence: '格式审查不通过，需重新填表',
      },
      {
        title: '表格串页影响装订',
        detail:
          '毕业生登记表要入档装订，表格被拆到两页会破坏骑缝章和页码。',
        consequence: '档案退回重排，耽误归档时间',
      },
      {
        title: '个人鉴定写成简历',
        detail:
          '个人鉴定要写自我评价与在校表现的整体概括，不是把获奖清单再抄一遍。',
        consequence: '鉴定内容不合格，需要重写',
      },
    ],
    skeletons: [
      {
        id: 'graduate-self-eval',
        name: '个人自我鉴定三段式',
        fitFor: '绝大多数毕业生通用',
        totalWords: 320,
        paragraphs: [
          {
            heading: '第一段 · 在校学到了什么',
            points: [
              '写清专业能力与学习方法上的收获',
              '举 1 个能代表专业水平的具体成果',
            ],
            words: 110,
          },
          {
            heading: '第二段 · 在校做成了什么',
            points: [
              '写清实践、实习、学生工作中的代表性经历',
              '写清这些经历让自己具备了哪项可迁移能力',
            ],
            words: 130,
          },
          {
            heading: '第三段 · 不足与今后方向',
            points: [
              '坦诚写 1 条真实不足（不要写「性格急躁」这类套话）',
              '写清毕业后的具体方向与准备',
            ],
            words: 80,
          },
        ],
      },
      {
        id: 'graduate-career',
        name: '就业方向型',
        fitFor: '已明确求职方向、需要突出岗位匹配度的同学',
        totalWords: 320,
        paragraphs: [
          {
            heading: '专业基础与岗位匹配',
            points: ['写清核心课程或技能与目标岗位的对应关系', '避免泛泛而谈「基础扎实」'],
            words: 110,
          },
          {
            heading: '实习与项目经历',
            points: ['写清实习单位、岗位与具体产出', '写清项目中本人负责的部分'],
            words: 130,
          },
          {
            heading: '职业规划',
            points: ['写清短期目标（1 年内）与长期方向', '写清为此已在做的准备'],
            words: 80,
          },
        ],
      },
    ],
  },
  {
    templateId: 'internship',
    presetId: 'cn-uni-internship-v1',
    scenario: '毕业实习与大创申报表',
    headline: '实习单位写全称、指导教师写实名，总结要落到「做了什么、产出了什么」。',
    pitfalls: [
      {
        title: '实习单位写简称或「某公司」',
        detail:
          '实习单位须写工商登记全称（如「杭州某某科技有限公司」），简称在鉴定环节无法核验。',
        consequence: '实习鉴定无法盖章确认，需要补材料',
      },
      {
        title: '指导教师栏空着或写「待定」',
        detail:
          '指导教师须写校内指导老师姓名。「待定」「老师」都不算填写完成。',
        consequence: '表格被判必填项缺失，退回',
      },
      {
        title: '实习起止时间写成同一天或跨度不合理',
        detail:
          '起止时间要与实际实习周数匹配。开始晚于结束、时间跨度过短都会被核出来。',
        consequence: '实习学时认定不通过，需要补充说明',
      },
      {
        title: '实习总结写成工作日报',
        detail:
          '总结要写岗位承担的任务、解决的具体问题与最终产出，不是把每天做了什么流水账列一遍。',
        consequence: '鉴定评语给不出实质评价，影响实习成绩',
      },
      {
        title: '日期格式与班级其他同学不一致',
        detail:
          '实习大创场景一般要求 YYYY-MM。混用「2025.06」和「2025年6月」会被整批标出。',
        consequence: '批量审查时整份退回重填',
      },
    ],
    skeletons: [
      {
        id: 'internship-post',
        name: '岗位实绩型',
        fitFor: '在企业、机构完成岗位实习的同学',
        totalWords: 300,
        paragraphs: [
          {
            heading: '实习岗位与时间',
            points: ['写清单位全称、部门、岗位与起止时间', '写清每周投入时长'],
            words: 70,
          },
          {
            heading: '承担的主要任务',
            points: [
              '写清 2–3 项具体任务，说明用到的方法或工具',
              '写清任务难度与本人独立完成的部分',
            ],
            words: 120,
          },
          {
            heading: '成果与产出',
            points: ['写清可量化的产出（文档数量、系统模块、报告份数）', '写清成果是否被采纳或使用'],
            words: 70,
          },
          {
            heading: '收获与不足',
            points: ['写清能力上的变化', '写清仍需补强的具体方面'],
            words: 40,
          },
        ],
      },
      {
        id: 'internship-project',
        name: '大创项目型',
        fitFor: '以大创项目、创新训练申报为主的同学',
        totalWords: 300,
        paragraphs: [
          {
            heading: '项目背景与问题',
            points: ['写清要解决的真问题与调研依据', '避免把背景写成宏大叙事'],
            words: 90,
          },
          {
            heading: '研究方法与本人分工',
            points: ['写清方法（问卷、访谈、实验、系统开发）', '写清团队中本人负责的环节'],
            words: 110,
          },
          {
            heading: '阶段成果',
            points: ['写清已完成的样本量、模块或论文进度', '写清下一阶段计划'],
            words: 60,
          },
          {
            heading: '预期价值',
            points: ['一句话说明成果可能怎么被使用'],
            words: 40,
          },
        ],
      },
    ],
  },
  {
    templateId: 'thesis',
    presetId: 'cn-uni-thesis-v1',
    scenario: '毕业论文（设计）全流程表',
    headline: '全流程表考的是「前后一致」，封面、表内与时间线必须对得上。',
    pitfalls: [
      {
        title: '封面题目和表内题目不是同一句话',
        detail:
          '开题改了题目却只改了一处，是最常见的退回原因。封面、表内「论文题目」与任务书三处必须逐字一致。',
        consequence: '常见退回意见：「题目与封面不一致，请核对后重交」',
      },
      {
        title: '开题、中期、答辩时间顺序颠倒',
        detail:
          '三个阶段必须依次推进，写成「答辩早于中期」会直接被认定为填写错误。日期统一写到年月。',
        consequence: '教务系统核验时间线失败，需要重新走审批',
      },
      {
        title: '研究内容写成摘要复述，没有方法与数据',
        detail:
          '研究内容要写清研究问题、方法、样本/数据来源与阶段结论，不能只是把摘要抄一遍。',
        consequence: '开题答辩被要求补充研究方案',
      },
      {
        title: '指导教师只写姓氏或写错职称',
        detail:
          '指导教师姓名须与学院公布的指导教师名单一致，不得写「王老师」这类称呼。',
        consequence: '指导教师签字环节对不上人，需要重新找老师确认',
      },
      {
        title: '命名没按「学号-姓名-毕业论文开题报告」',
        detail:
          '同一届几十份开题报告混在一起，命名不规范会让归档与抽检都找不到你的材料。',
        consequence: '材料在归档环节被退回重命名',
      },
    ],
    skeletons: [
      {
        id: 'thesis-empirical',
        name: '实证研究型',
        fitFor: '以问卷、实验或数据分析为主的同学',
        totalWords: 320,
        paragraphs: [
          {
            heading: '研究问题与对象',
            points: ['一句话写清要回答的问题', '写清研究对象、样本范围与选取方式'],
            words: 90,
          },
          {
            heading: '研究方法与数据来源',
            points: ['写清方法（问卷、访谈、实验、模型）', '写清数据来源与已获取的样本量'],
            words: 120,
          },
          {
            heading: '阶段进展与结论',
            points: ['写清已完成的分析或实验结果', '写清下一阶段计划'],
            words: 70,
          },
          {
            heading: '预期成果',
            points: ['一句话说明最终成果形态（论文、报告、系统）'],
            words: 40,
          },
        ],
      },
      {
        id: 'thesis-design',
        name: '设计实现型',
        fitFor: '以系统开发、装置或作品设计为主的同学',
        totalWords: 300,
        paragraphs: [
          {
            heading: '设计目标与约束',
            points: ['写清要实现的功能与性能目标', '写清软硬件环境或工艺约束'],
            words: 90,
          },
          {
            heading: '总体方案与关键技术',
            points: ['写清模块划分与技术路线', '写清本人负责的核心模块'],
            words: 110,
          },
          {
            heading: '已完成部分',
            points: ['写清已实现并验证的模块', '写清测试方式与结果'],
            words: 60,
          },
          {
            heading: '后续计划',
            points: ['写清剩余工作量与时间安排'],
            words: 40,
          },
        ],
      },
    ],
  },
  {
    templateId: 'blind',
    presetId: 'cn-uni-blind-review-v1',
    scenario: '盲审表强制脱敏专检',
    headline: '盲审是「反向查隐私」：任何一处能认出你的信息都要抹掉。',
    pitfalls: [
      {
        title: '页眉页脚里还留着学院或姓名',
        detail:
          '正文删干净了，页眉「××大学××学院」或页脚作者名还在，等于没脱敏。全文都要查。',
        consequence: '盲审材料被判定为未脱敏，直接作废',
      },
      {
        title: '文档属性里的作者 / 最后修改人没清',
        detail:
          'Word 会把作者名写进 docProps/core.xml。右键属性里能看到的名字，评审老师也能看到。',
        consequence: '抽检时被发现，材料按违规处理',
      },
      {
        title: '致谢或作者简介里出现导师姓名',
        detail:
          '盲审稿应删除致谢、作者简介与资助项目编号中的可识别信息，导师姓名一律不留。',
        consequence: '需要重新删改后再次送审',
      },
      {
        title: '学号出现在图表编号或文件名里',
        detail:
          '图表说明、附录编号、文件名中的学号都属于身份线索，送审前必须替换。',
        consequence: '评审系统按学号反查作者，盲审失效',
      },
      {
        title: '批注与修订痕迹没清干净',
        detail:
          '残留的批注和修订会显示谁在什么时候改了什么，等于把身份写在脸上。',
        consequence: '材料被退回，并要求说明修改痕迹来源',
      },
    ],
    skeletons: [
      {
        id: 'blind-abstract',
        name: '盲审摘要型',
        fitFor: '送审盲审表的内容摘要栏',
        totalWords: 260,
        paragraphs: [
          {
            heading: '研究问题',
            points: ['一句话写清研究问题，不出现机构与个人名称'],
            words: 70,
          },
          {
            heading: '方法与数据',
            points: ['写清方法与数据口径，样本描述用「某高校」等中性表述'],
            words: 100,
          },
          {
            heading: '主要结论',
            points: ['写清可复核的结论，不引用可识别身份的致谢'],
            words: 60,
          },
          {
            heading: '创新点',
            points: ['一句话说明相对已有研究的增量'],
            words: 30,
          },
        ],
      },
      {
        id: 'blind-review-notes',
        name: '送审说明型',
        fitFor: '需要说明脱敏处理口径的送审材料',
        totalWords: 220,
        paragraphs: [
          {
            heading: '脱敏范围',
            points: ['写清已删除的致谢、作者简介与项目编号'],
            words: 80,
          },
          {
            heading: '替代表述',
            points: ['写清机构、导师等被替换成的中性表述'],
            words: 80,
          },
          {
            heading: '可复核承诺',
            points: ['一句话说明原始材料可在答辩环节提供'],
            words: 60,
          },
        ],
      },
    ],
  },
  {
    templateId: 'academic',
    presetId: 'cn-uni-academic-v1',
    scenario: '教务与学籍异动申请表',
    headline: '这张表的关键是「该你填的填全，该老师填的一律留空」。',
    pitfalls: [
      {
        title: '把任课教师 / 学院 / 教务处意见栏自己写了',
        detail:
          '审批栏只能由老师填写，学生代填属于伪造审批意见。留空即可，不要写「同意」。',
        consequence: '材料作废，并可能按违规处理',
      },
      {
        title: '课程代码或学分与教务系统不一致',
        detail:
          '课程代码必须与教务系统逐字一致，学分要写数字，不能写「3 分左右」。',
        consequence: '教务处核验失败，需要重新提交',
      },
      {
        title: '申请理由只写一句「因个人原因」',
        detail:
          '理由要写清事实、时间与影响，例如「2025.11.12 因病住院，附医院证明」。',
        consequence: '审批老师无法判断，材料被退回补充',
      },
      {
        title: '附件证明勾选框一个都没勾',
        detail:
          '附件证明栏要如实勾选并随表提交材料，勾选与实际附件必须一致。',
        consequence: '材料不齐，审批流程被挂起',
      },
      {
        title: '申请类型与实际办理事项不符',
        detail:
          '缓考、免修、转专业、休学、体测免测是不同事项，类型写错会走错审批流程。',
        consequence: '审批流转到错误科室，需要撤回重办',
      },
    ],
    skeletons: [
      {
        id: 'academic-exam',
        name: '缓考 / 免修型',
        fitFor: '因病、因事申请缓考或免修的同学',
        totalWords: 220,
        paragraphs: [
          {
            heading: '事项与课程',
            points: ['写清申请类型、课程名称、课程代码与学分'],
            words: 70,
          },
          {
            heading: '事实与时间',
            points: ['写清具体时间与客观原因，不写情绪化表述'],
            words: 90,
          },
          {
            heading: '证明材料',
            points: ['写清随表提交的证明材料名称'],
            words: 60,
          },
        ],
      },
      {
        id: 'academic-status',
        name: '转专业 / 休学型',
        fitFor: '申请转专业、休学等学籍异动的同学',
        totalWords: 240,
        paragraphs: [
          {
            heading: '现状与诉求',
            points: ['写清当前学院、专业与申请变更事项'],
            words: 80,
          },
          {
            heading: '理由与依据',
            points: ['写清学业或健康方面的客观依据', '写清已与家长、辅导员沟通的情况'],
            words: 100,
          },
          {
            heading: '后续安排',
            points: ['写清变更后的学习或复学安排'],
            words: 60,
          },
        ],
      },
    ],
  },
];

/* ------------------------------------------------------------------ */
/* 查询与复制                                                          */
/* ------------------------------------------------------------------ */

export function getScenarioGuide(id: TemplateScenarioId): ScenarioGuide {
  const guide = SCENARIO_GUIDES.find((item) => item.templateId === id);
  if (!guide) throw new Error(`未知场景指南：${id}`);
  return guide;
}

/**
 * 把骨架渲染成可直接粘贴的纯文本提纲。
 * 只输出结构与字数建议，占位处用方括号提示，不含任何虚构经历。
 */
export function skeletonToText(guide: ScenarioGuide, skeleton: WritingSkeleton): string {
  const lines: string[] = [
    `【${guide.scenario} · ${skeleton.name}】`,
    `适用：${skeleton.fitFor}`,
    `建议总字数：约 ${skeleton.totalWords} 字`,
    '',
  ];
  skeleton.paragraphs.forEach((paragraph, index) => {
    lines.push(`第 ${index + 1} 段 · ${paragraph.heading}（约 ${paragraph.words} 字）`);
    for (const point of paragraph.points) lines.push(`  · ${point}`);
    lines.push('  写在这里：［请填入你自己的真实情况］');
    lines.push('');
  });
  lines.push('提示：以上只是结构骨架，请只写你真实经历过的内容，不要套用他人经历。');
  return lines.join('\n');
}
