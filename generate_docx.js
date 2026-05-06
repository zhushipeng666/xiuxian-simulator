const fs = require('fs');
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, 
        HeadingLevel, AlignmentType, BorderStyle, WidthType, ShadingType,
        PageBreak, Header, Footer, PageNumber, TableOfContents,
        LevelFormat, ExternalHyperlink } = require('docx');

const border = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
const borders = { top: border, bottom: border, left: border, right: border };

function cell(text, width, opts = {}) {
    return new TableCell({
        borders,
        width: { size: width, type: WidthType.DXA },
        shading: opts.shading ? { fill: opts.shading, type: ShadingType.CLEAR } : undefined,
        margins: { top: 60, bottom: 60, left: 100, right: 100 },
        children: [new Paragraph({ children: [new TextRun({ text, bold: opts.bold, size: 20, font: "Microsoft YaHei" })] })]
    });
}

function h1(text) { return new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun({ text, font: "Microsoft YaHei", bold: true, size: 32 })] }); }
function h2(text) { return new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun({ text, font: "Microsoft YaHei", bold: true, size: 28 })] }); }
function h3(text) { return new Paragraph({ children: [new TextRun({ text, font: "Microsoft YaHei", bold: true, size: 24 })] }); }
function p(text) { return new Paragraph({ spacing: { after: 120 }, children: [new TextRun({ text, font: "Microsoft YaHei", size: 22 })] }); }
function bullet(text) { return new Paragraph({ spacing: { after: 80 }, children: [new TextRun({ text: "  " + text, font: "Microsoft YaHei", size: 22 })] }); }
function hr() { return new Paragraph({ spacing: { before: 120, after: 120 }, children: [new TextRun({ text: "─────────────────────────────", font: "Microsoft YaHei", size: 18, color: "888888" })] }); }

function makeTable(headers, rows, colWidths) {
    const totalWidth = colWidths.reduce((a, b) => a + b, 0);
    return new Table({
        width: { size: totalWidth, type: WidthType.DXA },
        columnWidths: colWidths,
        rows: [
            new TableRow({ children: headers.map((h, i) => cell(h, colWidths[i], { bold: true, shading: "1A3A5C" })) }),
            ...rows.map(row => new TableRow({ children: row.map((c, i) => cell(c, colWidths[i])) }))
        ]
    });
}

const children = [];

// Title
children.push(new Paragraph({ spacing: { after: 200 }, children: [new TextRun({ text: "洪荒纪元 · 修仙模拟器", font: "Microsoft YaHei", bold: true, size: 48, color: "1A3A5C" })] }));
children.push(new Paragraph({ spacing: { after: 100 }, children: [new TextRun({ text: "完整设定文档 v2.0", font: "Microsoft YaHei", size: 28, color: "444444" })] }));
children.push(new Paragraph({ spacing: { after: 300 }, children: [new TextRun({ text: "2026年5月", font: "Microsoft YaHei", size: 22, color: "888888" })] }));
children.push(new Paragraph({ children: [new PageBreak()] }));

// TOC
children.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun({ text: "目录", font: "Microsoft YaHei", bold: true, size: 32 })] }));
children.push(new TableOfContents("目录", { hyperlink: true, headingStyleRange: "1-2" }));
children.push(new Paragraph({ children: [new PageBreak()] }));

// ============ SECTION 1 ============
children.push(h1("一、世界观"));
children.push(h2("洪荒纪元"));
children.push(p("上古洪荒大劫，天地破碎，化为三千世界碎片，散落虚空。每一块碎片自成一方界域，灵气浓度各异，法则碎片残缺。修仙者穿梭界域之间，争夺机缘、宝物、气运，以求超脱轮回、证道飞升。"));
children.push(p("这个世界没有固定的'主角'，每个人都是自己命运的主宰。你从投胎开始，随机获得天资、家世、体质，然后踏上漫漫修仙路。"));

children.push(h2("七大界域"));
children.push(makeTable(
    ["界域", "解锁条件", "灵气浓度", "特色"],
    [
        ["凡人界", "初始", "★☆☆☆☆", "起点，凡人国度、散修聚集地"],
        ["灵域", "筑基后解锁", "★★★☆☆", "宗门林立，灵脉汇聚之地"],
        ["魔渊", "金丹后解锁", "★★★☆☆", "魔道修士、禁术传承"],
        ["妖界", "金丹后解锁", "★★★☆☆", "妖族势力、妖兽材料"],
        ["古战场", "元婴后解锁", "★★★★☆", "上古遗迹、仙人遗宝"],
        ["天墟", "化神后解锁", "★★★★★", "虚空裂缝、法则碎片"],
        ["仙界", "渡劫飞升后", "★★★★★", "最终目标"],
    ],
    [1400, 2000, 1600, 3400]
));
children.push(p(""));

children.push(h2("随机世界观事件"));
children.push(p("以下大型事件在游戏进程中随机触发（概率1%-5%）："));
children.push(bullet("灵潮爆发：全界域灵气浓度翻倍，修炼速度+50%，持续10轮"));
children.push(bullet("天魔入侵：魔渊裂隙扩大，魔物入侵其他界域，大量战斗事件"));
children.push(bullet("上古秘境开启：限时秘境，内含稀有宝物和传承"));
children.push(bullet("仙门大战：大宗门之间开战，可选择参战/中立/渔利"));
children.push(bullet("天道垂青：极低概率，直接获得天道馈赠（仙品法器/上古功法）"));
children.push(hr());

// ============ SECTION 2 ============
children.push(h1("二、投胎系统"));
children.push(p("游戏从'投胎'开始，所有属性随机生成。"));

children.push(h2("天资属性"));
children.push(makeTable(
    ["属性", "范围", "说明"],
    [
        ["灵根品级", "1-10", "决定修炼速度和灵气亲和度。1-3废灵根，4-6凡灵根，7-8地灵根，9-10天灵根"],
        ["灵根属性", "金/木/水/火/土/风/雷/冰/暗/光", "随机1-2种。变异灵根（风雷冰暗光）自带稀有功法加成"],
        ["悟性", "1-100", "决定功法领悟速度和新技能学习成功率"],
        ["根骨", "1-100", "决定体力上限、防御力和炼体效果"],
        ["机缘", "1-100", "决定遇到特殊事件的概率"],
        ["气运", "1-100", "决定事件结果的幸运程度"],
        ["魅力", "1-100", "决定NPC初始好感度和交易折扣"],
    ],
    [1800, 1600, 5000]
));
children.push(p(""));

children.push(h2("体质（随机获取）"));
children.push(makeTable(
    ["体质", "概率", "效果"],
    [
        ["凡体", "60%", "无特殊效果"],
        ["五行灵体", "15%", "对应属性亲和+30%，修炼速度+20%"],
        ["纯阳之体", "5%", "修炼速度+30%，对阴邪功法免疫"],
        ["九阴绝脉", "4%", "修炼速度+50%，但每10级经历一次'阴劫'"],
        ["混沌道体", "1%", "全属性亲和+50%，可修炼任意功法无冲突"],
        ["天妖血脉", "3%", "体魄+40%，变身技能，妖族好感+50%"],
        ["先天道骨", "2%", "根骨+50，突破境界无需丹药辅助"],
        ["轮回圣体", "0.5%", "灵根固定为天灵根，悟性+30，突破后回满全状态"],
        ["万法归宗", "0.3%", "可同时修炼三条不同功法路线，无排斥"],
        ["天命之人", "0.2%", "气运锁定100，机缘+50，天道垂青概率翻倍"],
    ],
    [2000, 1200, 5200]
));
children.push(p(""));

children.push(h2("家世出身（随机）"));
children.push(makeTable(
    ["出身", "概率", "初始资源", "隐藏加成"],
    [
        ["散修遗孤", "20%", "灵石x50，基础功法一本", "自由度高"],
        ["凡间农家", "18%", "灵石x20", "根骨+5"],
        ["凡间商贾", "12%", "灵石x200", "魅力+5，交易折扣10%"],
        ["凡间乞丐", "5%", "灵石x0", "机缘+10"],
        ["凡间帝王", "2%", "灵石x1000，侍卫", "初始声望+50"],
        ["修仙小族", "15%", "灵石x100，凡品法器x1", "解锁功法x3"],
        ["修仙世家", "10%", "灵石x500，地品法器x1", "人脉+20"],
        ["上古遗族", "3%", "灵石x300，神秘信物", "隐藏剧情线"],
        ["仙门弃徒", "5%", "灵石x50，残破功法", "已解锁灵域"],
        ["神秘转世", "3%", "灵石x100", "必定觉醒特殊体质"],
        ["魔道后裔", "5%", "灵石x150", "魔渊好感+30%"],
        ["妖界混血", "2%", "灵石x100", "妖族好感+20%"],
    ],
    [1800, 1000, 2400, 3200]
));
children.push(hr());

// ============ SECTION 3 ============
children.push(h1("三、修为体系"));
children.push(h2("境界与等级"));
children.push(makeTable(
    ["境界", "等级范围", "寿元", "突破条件"],
    [
        ["凡人", "0", "-", "初始"],
        ["炼气", "1-20", "150岁", "灵气入体"],
        ["筑基", "21-40", "300岁", "等级20+突破丹/灵脉洗礼"],
        ["金丹", "41-60", "600岁", "等级40+结丹丹+天道感悟"],
        ["元婴", "61-80", "1500岁", "等级60+元婴丹+心魔考验"],
        ["化神", "81-100", "5000岁", "等级80+化神丹+法则领悟"],
        ["渡劫", "101", "-", "等级100+渡劫"],
        ["飞升", "102", "长生", "渡劫成功"],
    ],
    [1600, 1600, 1600, 3600]
));
children.push(p(""));

children.push(h2("升级方式"));
children.push(bullet("修炼（基础）：每轮消耗1点体力，获得经验。灵根品级决定速度"));
children.push(bullet("战斗胜利：大量经验+掉落"));
children.push(bullet("服用丹药：一次性经验"));
children.push(bullet("传承/机缘：大量经验+稀有物品"));
children.push(bullet("灵脉修炼：特殊地点修炼，经验翻倍"));
children.push(bullet("双修：与道侣共同修炼，双方经验+30%加成"));
children.push(p(""));

children.push(h2("寿元系统"));
children.push(bullet("超过寿元上限未突破，触发'寿元将尽'事件"));
children.push(bullet("可寻找延寿丹、续命灵药延长寿命"));
children.push(bullet("寿元耗尽→轮回转世（继承部分修为重新投胎）"));
children.push(hr());

// ============ SECTION 4 ============
children.push(h1("四、机缘事件系统"));
children.push(p("每个'回合'，AI从当前界域的事件池中随机抽取1-3个事件，结合角色状态，生成3-4个选项。"));

children.push(h2("事件类型池"));
children.push(makeTable(
    ["类型", "比例", "示例"],
    [
        ["战斗类", "30%", "遭遇散修劫道、妖兽突袭、秘境守卫战、宗门比试"],
        ["探索类", "25%", "发现前人洞府、误入秘境、灵药成熟之地、古老遗迹"],
        ["社交类", "20%", "遇到受伤修士、坊市交易会、宗门收徒、拍卖会"],
        ["机缘类", "15%", "天降异象、上古传承显化、仙人残魂指路、灵物认主"],
        ["日常类", "10%", "灵田收获、丹药炼制、功法参悟、法器淬炼"],
    ],
    [1600, 1200, 5600]
));
children.push(p(""));

children.push(h2("选项后果"));
children.push(p("每个选项标注：成功率（基于对应属性计算）、奖励预览、风险提示。"));
children.push(p("成功/失败后的结果由属性+随机数决定。"));
children.push(hr());

// ============ SECTION 5 ============
children.push(h1("五、宝物法器系统"));
children.push(h2("法器品阶"));
children.push(makeTable(
    ["品阶", "效果倍数", "获取方式"],
    [
        ["凡品", "1.0x", "初始/商店"],
        ["灵品", "1.5x", "任务/合成"],
        ["地品", "2.0x", "秘境/传承"],
        ["天品", "3.0x", "上古遗迹/机缘"],
        ["仙品", "5.0x", "极稀有事件"],
        ["圣品", "10.0x", "天道垂青"],
    ],
    [1600, 2000, 4800]
));
children.push(p(""));

children.push(h2("法器类型"));
children.push(bullet("剑（攻击+暴击）、刀（攻击+破甲）、鼎（防御+炼丹）、符（法术+控制）"));
children.push(bullet("阵（防御+范围）、扇（辅助+回复）、琴（魅惑+治疗）、镜（洞察+反弹）"));
children.push(p(""));

children.push(h2("合成与强化"));
children.push(bullet("每种法器需要5个同名碎片合成"));
children.push(bullet("碎片通过战斗、探索、任务获取"));
children.push(bullet("法器等级与当前角色等级同步"));
children.push(bullet("可用矿石材料强化，每消耗若干矿石提升1级"));
children.push(p(""));

children.push(h2("丹药系统"));
children.push(makeTable(
    ["丹药", "效果"],
    [
        ["回灵丹", "恢复体力30点"],
        ["续骨膏", "治疗轻伤状态"],
        ["筑基丹", "突破筑基必备"],
        ["结丹丹", "突破金丹必备"],
        ["元婴丹", "突破元婴必备"],
        ["化神丹", "突破化神必备"],
        ["延寿丹", "延长寿命50年"],
        ["清心丹", "消除负面状态"],
        ["爆灵丹", "临时提升修炼速度100%，持续3轮"],
    ],
    [2400, 6000]
));
children.push(hr());

// ============ SECTION 6 ============
children.push(h1("六、人物羁绊系统"));
children.push(h2("NPC随机生成"));
children.push(p("每次遇到新NPC，随机生成：姓名、性别、修为境界、性格、身份、初始好感度"));

children.push(h2("好感度系统"));
children.push(makeTable(
    ["好感度", "关系", "解锁内容"],
    [
        ["0-20", "陌生人", "基础对话"],
        ["21-40", "相识", "交易折扣10%"],
        ["41-60", "好友", "可组队、交易折扣20%"],
        ["61-80", "挚友", "可双修、特殊事件"],
        ["81-100", "道侣", "双修加成50%，合击技能"],
        ["负值", "仇敌", "遭遇即战斗"],
    ],
    [1600, 1600, 5200]
));
children.push(p(""));

children.push(h2("羁绊事件"));
children.push(bullet("赠送礼物（+好感度）"));
children.push(bullet("共同历练（+好感度+经验）"));
children.push(bullet("双修（+好感度+修炼速度）"));
children.push(bullet("救援/被救援（大幅+好感度）"));
children.push(bullet("背叛/拒绝（-好感度）"));
children.push(bullet("生死之交（特殊事件触发）"));
children.push(hr());

// ============ SECTION 7 ============
children.push(h1("七、物品体系"));
children.push(makeTable(
    ["类别", "说明"],
    [
        ["丹药", "消耗品，恢复/治疗/突破"],
        ["材料", "炼丹/炼器/布阵"],
        ["法器碎片", "集齐5个合成对应法器"],
        ["矿石", "强化法器"],
        ["功法", "修炼/技能"],
        ["特殊物品", "任务/剧情/信物"],
        ["灵石", "通用货币"],
    ],
    [2400, 6000]
));
children.push(hr());

// ============ SECTION 8 ============
children.push(h1("八、游戏面板"));
children.push(p("面板结构：左侧菜单栏 + 右侧主区域。"));

children.push(makeTable(
    ["入口", "功能"],
    [
        ["属性", "查看角色完整属性"],
        ["背包", "查看持有物品分类"],
        ["道侣", "查看所有遇到过的人物及好感度"],
        ["地图", "查看已解锁界域和当前所在"],
        ["修炼", "主动修炼"],
        ["提示", "当前建议操作"],
    ],
    [2400, 6000]
));
children.push(hr());

// ============ SECTION 9 ============
children.push(h1("九、交互规则"));
children.push(bullet("选择模式：每次推进给出3-4个选项 + '自由行动'输入框"));
children.push(bullet("自由模式：用户可自由输入想做的事情，AI根据世界观判断可行性"));
children.push(bullet("每轮推进：每次交互推进一小段剧情，关键节点停下等待"));
children.push(bullet("面板查看：输入菜单项查看数据，不推进剧情"));
children.push(bullet("属性影响：所有选项的成功率和结果受角色属性影响"));
children.push(bullet("随机性保障：即使属性很低，也有保底概率（不低于5%）"));
children.push(bullet("后果分支：同一选项的成功/失败/大成功/大失败四种结果"));
children.push(bullet("存档机制：随时显示关键数据，支持存档回溯"));
children.push(hr());

// ============ SECTION 10 ============
children.push(h1("十、约束"));
children.push(bullet("每次只推进一段剧情，关键节点停下等待用户输入"));
children.push(bullet("战斗简洁，突出策略和随机性"));
children.push(bullet("保持轻松休闲风格，不过度沉重"));
children.push(bullet("角色对话需性格一致"));
children.push(bullet("物品获取和消耗需跟踪数量"));
children.push(bullet("所有随机结果需告知用户（骰子过程可视化）"));
children.push(bullet("不可刷属性（防止玩家无限重复同一操作）"));
children.push(hr());

// ============ SECTION 11 ============
children.push(h1("十一、首轮输出"));
children.push(p("从投胎开始，系统自动随机生成角色所有初始属性，展示给玩家确认（不满意可重投一次），然后进入第一个事件选择。"));
children.push(p(""));

children.push(new Paragraph({ spacing: { before: 400 }, children: [new TextRun({ text: "── 洪荒纪元 · 修仙模拟器 v2.0 ──", font: "Microsoft YaHei", bold: true, size: 24, color: "1A3A5C" })] }));

// Build doc
const doc = new Document({
    styles: {
        default: { document: { run: { font: "Microsoft YaHei", size: 22 } } },
        paragraphStyles: [
            { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
              run: { size: 36, bold: true, font: "Microsoft YaHei", color: "1A3A5C" },
              paragraph: { spacing: { before: 360, after: 200 }, outlineLevel: 0 } },
            { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
              run: { size: 28, bold: true, font: "Microsoft YaHei", color: "2B5797" },
              paragraph: { spacing: { before: 240, after: 120 }, outlineLevel: 1 } },
        ]
    },
    sections: [{
        properties: {
            page: {
                size: { width: 11906, height: 16838 },
                margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
            },
        },
        headers: {
            default: new Header({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: "洪荒纪元 · 修仙模拟器 v2.0", font: "Microsoft YaHei", size: 18, color: "999999" })] })] })
        },
        footers: {
            default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "第 ", font: "Microsoft YaHei", size: 18, color: "999999" }), new TextRun({ children: [PageNumber.CURRENT], font: "Microsoft YaHei", size: 18, color: "999999" }), new TextRun({ text: " 页", font: "Microsoft YaHei", size: 18, color: "999999" })] })] })
        },
        children,
    }]
});

Packer.toBuffer(doc).then(buffer => {
    fs.writeFileSync("C:\\Users\\zhushipeng\\Desktop\\juqing\\洪荒纪元_修仙模拟器_设定.docx", buffer);
    console.log("DOCX generated successfully!");
});
