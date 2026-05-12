const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
        AlignmentType, HeadingLevel, BorderStyle, WidthType, ShadingType,
        PageBreak, LevelFormat } = require('docx');
const fs = require('fs');

// 字体配置
const fonts = { ascii: "Microsoft YaHei", hAnsi: "Microsoft YaHei", eastAsia: "Microsoft YaHei" };

// 表格边框样式
const border = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
const borders = { top: border, bottom: border, left: border, right: border };

// 创建段落
const createParagraph = (text, options = {}) => {
    return new Paragraph({
        children: [new TextRun({ text, font: fonts, ...options.runOptions })],
        alignment: options.alignment || AlignmentType.LEFT,
        spacing: options.spacing || { before: 60, after: 60 },
        ...options.paragraphOptions
    });
};

// 创建带格式的标题段落
const createHeading = (text, level) => {
    const configs = {
        1: { size: 36, before: 300, after: 180, outlineLevel: 0 },
        2: { size: 28, before: 240, after: 120, outlineLevel: 1 },
        3: { size: 24, before: 180, after: 60, outlineLevel: 2 }
    };
    const config = configs[level] || configs[3];
    return new Paragraph({
        heading: level === 1 ? HeadingLevel.HEADING_1 : level === 2 ? HeadingLevel.HEADING_2 : HeadingLevel.HEADING_3,
        children: [new TextRun({ text, font: fonts, size: config.size, bold: true })],
        spacing: { before: config.before, after: config.after },
        outlineLevel: config.outlineLevel
    });
};

// 创建表格单元格
const createCell = (text, widthPercent, options = {}) => {
    return new TableCell({
        borders,
        width: { size: widthPercent, type: WidthType.PERCENTAGE },
        shading: options.shading ? { fill: options.shading, type: ShadingType.CLEAR } : undefined,
        margins: { top: 80, bottom: 80, left: 120, right: 120 },
        children: [new Paragraph({
            children: [new TextRun({ text, font: fonts, size: 20, bold: options.bold || false })],
            alignment: options.alignment || AlignmentType.LEFT
        })]
    });
};

// 创建列表项
const createBulletItem = (text, level = 0) => {
    return new Paragraph({
        numbering: { reference: "bullets", level },
        children: [new TextRun({ text, font: fonts, size: 22 })],
        spacing: { before: 40, after: 40 }
    });
};

const doc = new Document({
    numbering: {
        config: [
            {
                reference: "bullets",
                levels: [
                    { level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
                      style: { paragraph: { indent: { left: 600, hanging: 300 } } } },
                    { level: 1, format: LevelFormat.BULLET, text: "○", alignment: AlignmentType.LEFT,
                      style: { paragraph: { indent: { left: 1000, hanging: 300 } } } }
                ]
            }
        ]
    },
    styles: {
        default: {
            document: { run: { font: fonts, size: 22 } }
        },
        paragraphStyles: [
            { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
              run: { size: 36, bold: true, font: fonts }, paragraph: { spacing: { before: 300, after: 180 }, outlineLevel: 0, keepNext: false, keepLines: false } },
            { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
              run: { size: 28, bold: true, font: fonts }, paragraph: { spacing: { before: 240, after: 120 }, outlineLevel: 1, keepNext: false, keepLines: false } },
            { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
              run: { size: 24, bold: true, font: fonts }, paragraph: { spacing: { before: 180, after: 60 }, outlineLevel: 2, keepNext: false, keepLines: false } }
        ]
    },
    sections: [{
        properties: {
            page: {
                size: { width: 11906, height: 16838 },
                margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
            }
        },
        children: [
            // 封面标题
            new Paragraph({
                children: [new TextRun({ text: "公寓管理系统", font: fonts, size: 56, bold: true })],
                alignment: AlignmentType.CENTER,
                spacing: { before: 400, after: 200 }
            }),
            new Paragraph({
                children: [new TextRun({ text: "产品框架设计", font: fonts, size: 44, bold: true })],
                alignment: AlignmentType.CENTER,
                spacing: { before: 100, after: 400 }
            }),
            new Paragraph({
                children: [new TextRun({ text: "版本 V1.0（含楼盘字典系统）", font: fonts, size: 28 })],
                alignment: AlignmentType.CENTER,
                spacing: { before: 100, after: 100 }
            }),
            new Paragraph({
                children: [new TextRun({ text: "2026年5月", font: fonts, size: 24 })],
                alignment: AlignmentType.CENTER,
                spacing: { before: 50, after: 200 }
            }),
            new Paragraph({ children: [new PageBreak()] }),

            // 目录章节
            createHeading("目 录", 1),
            new Paragraph({ children: [new TextRun({ text: "1. 产品概述", font: fonts, size: 24 })], spacing: { before: 100, after: 80 } }),
            new Paragraph({ children: [new TextRun({ text: "2. 产品定位与目标用户", font: fonts, size: 24 })], spacing: { before: 80, after: 80 } }),
            new Paragraph({ children: [new TextRun({ text: "3. 系统整体架构", font: fonts, size: 24 })], spacing: { before: 80, after: 80 } }),
            new Paragraph({ children: [new TextRun({ text: "4. 核心模块设计", font: fonts, size: 24 })], spacing: { before: 80, after: 80 } }),
            new Paragraph({ children: [new TextRun({ text: "   4.1 楼盘字典系统", font: fonts, size: 24 })], spacing: { before: 60, after: 60 } }),
            new Paragraph({ children: [new TextRun({ text: "   4.2 商家入驻与认证", font: fonts, size: 24 })], spacing: { before: 60, after: 60 } }),
            new Paragraph({ children: [new TextRun({ text: "   4.3 员工管理与权限", font: fonts, size: 24 })], spacing: { before: 60, after: 60 } }),
            new Paragraph({ children: [new TextRun({ text: "   4.4 房源资源管理", font: fonts, size: 24 })], spacing: { before: 60, after: 60 } }),
            new Paragraph({ children: [new TextRun({ text: "   4.5 客户与委托管理", font: fonts, size: 24 })], spacing: { before: 60, after: 60 } }),
            new Paragraph({ children: [new TextRun({ text: "   4.6 营销推广（竞价排名）", font: fonts, size: 24 })], spacing: { before: 60, after: 60 } }),
            new Paragraph({ children: [new TextRun({ text: "   4.7 平台运营支撑", font: fonts, size: 24 })], spacing: { before: 60, after: 60 } }),
            new Paragraph({ children: [new TextRun({ text: "5. 权限体系设计", font: fonts, size: 24 })], spacing: { before: 80, after: 80 } }),
            new Paragraph({ children: [new TextRun({ text: "6. 核心业务流程", font: fonts, size: 24 })], spacing: { before: 80, after: 80 } }),
            new Paragraph({ children: [new TextRun({ text: "7. 小程序端协同", font: fonts, size: 24 })], spacing: { before: 80, after: 80 } }),
            new Paragraph({ children: [new PageBreak()] }),

            // 第一章：产品概述
            createHeading("1. 产品概述", 1),
            createParagraph("公寓管理系统是一款面向公寓运营商的B端管理平台，旨在提供完整的房源管理、客户管理、营销推广等核心功能，支持多商家入驻模式，为公寓运营商提供数字化运营管理能力。"),
            createParagraph("系统与C端小程序深度整合，商家通过B端平台发布和管理房源、设置营销策略，C端用户通过小程序浏览房源、提交委托、预约看房，实现B端与C端的完整业务闭环。"),
            createParagraph("系统内置楼盘字典系统，提供标准化的楼盘、小区、楼栋、单元、房号等地址信息，确保房源地址信息的准确性和一致性。"),

            // 第二章：产品定位与目标用户
            createHeading("2. 产品定位与目标用户", 1),
            createHeading("2.1 产品定位", 2),
            new Paragraph({
                children: [
                    new TextRun({ text: "定位：", font: fonts, size: 22, bold: true }),
                    new TextRun({ text: "中小型公寓运营商的SaaS管理平台，支持多商家入驻的平台模式", font: fonts, size: 22 })
                ],
                spacing: { before: 60, after: 60 }
            }),
            new Paragraph({
                children: [
                    new TextRun({ text: "核心价值：", font: fonts, size: 22, bold: true }),
                    new TextRun({ text: "帮助公寓运营商实现房源数字化管理、提升获客效率、优化营销投入", font: fonts, size: 22 })
                ],
                spacing: { before: 60, after: 60 }
            }),

            createHeading("2.2 目标用户", 2),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("用户角色", 25, { shading: "E8F4FD", bold: true }),
                            createCell("用户描述", 75, { shading: "E8F4FD", bold: true })
                        ]
                    }),
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("平台管理员", 25),
                            createCell("平台运营方，负责商家入驻审核、平台规则制定、平台数据监控、楼盘字典维护", 75)
                        ]
                    }),
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("商家管理员", 25),
                            createCell("公寓运营商老板，负责店铺设置、员工管理、财务结算", 75)
                        ]
                    }),
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("商家员工", 25),
                            createCell("门店经纪人，负责房源维护、客户跟进、预约带看", 75)
                        ]
                    })
                ]
            }),

            // 第三章：系统整体架构
            createHeading("3. 系统整体架构", 1),
            createHeading("3.1 系统架构图", 2),
            createParagraph("系统采用前后端分离架构，主要包含以下层次："),
            createBulletItem("接入层：C端小程序 + B端Web管理后台"),
            createBulletItem("应用层：商家服务、房源服务、客户服务、营销服务、权限服务、楼盘字典服务"),
            createBulletItem("支撑层：用户认证、数据存储、消息通知、支付结算、地址服务"),
            createBulletItem("基础层：云服务器、数据库、缓存、文件存储"),

            createHeading("3.2 核心功能模块", 2),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2000, 3000, 5000],
                rows: [
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("模块分类", 17, { shading: "E8F4FD", bold: true }),
                            createCell("模块名称", 25, { shading: "E8F4FD", bold: true }),
                            createCell("核心功能", 58, { shading: "E8F4FD", bold: true })
                        ]
                    }),
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("楼盘字典", 17),
                            createCell("楼盘地址管理", 25),
                            createCell("楼盘/小区、楼栋、单元、楼层、房号的标准化地址库", 58)
                        ]
                    }),
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("商家管理", 17),
                            createCell("商家入驻与认证", 25),
                            createCell("商家入驻申请、资质审核、店铺设置、商家入驻协议", 58)
                        ]
                    }),
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("员工管理", 17),
                            createCell("员工账号与权限", 25),
                            createCell("员工创建、角色分配、权限配置、操作日志", 58)
                        ]
                    }),
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("资源管理", 17),
                            createCell("房源管理", 25),
                            createCell("房源发布、编辑、上下架、标签管理、房型管理", 58)
                        ]
                    }),
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("客户管理", 17),
                            createCell("客户与委托", 25),
                            createCell("委托录入、委托跟进、客户池分配、意向管理", 58)
                        ]
                    }),
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("营销管理", 17),
                            createCell("置顶推广", 25),
                            createCell("竞价排名、推广预算、出价规则、推广效果统计", 58)
                        ]
                    }),
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("平台管理", 17),
                            createCell("平台运营支撑", 25),
                            createCell("Banner管理、分类管理、标签管理、区域管理", 58)
                        ]
                    })
                ]
            }),

            createHeading("3.3 B端Web端功能菜单结构", 2),
            createParagraph("B端Web管理后台按照模块划分菜单，典型结构如下："),

            createHeading("3.3.1 平台管理端（平台管理员）", 3),
            createBulletItem("工作台：数据概览、入驻统计、运营数据"),
            createBulletItem("楼盘字典：楼盘管理、楼栋管理、单元管理、房号管理、地址审核"),
            createBulletItem("商家管理：商家列表、入驻审核、商家详情"),
            createBulletItem("内容管理：Banner管理、分类管理、标签库"),
            createBulletItem("系统设置：区域管理、基础配置"),

            createHeading("3.3.2 商家管理端（商家管理员）", 3),
            createBulletItem("工作台：房源统计、委托统计、推广消耗"),
            createBulletItem("店铺管理：店铺设置、员工管理、角色权限"),
            createBulletItem("房源管理：房源列表、发布房源、批量导入"),
            createBulletItem("客户管理：委托列表、客户池、我的客户"),
            createBulletItem("营销中心：置顶推广、推广记录、费用账单"),
            createBulletItem("数据中心：数据看板、转化漏斗"),

            createHeading("3.3.3 商家员工端（商家员工）", 3),
            createBulletItem("工作台：今日任务、待跟进客户"),
            createBulletItem("房源管理：我的房源、维护跟进"),
            createBulletItem("客户管理：我的客户、待跟进、已成交"),
            createBulletItem("营销工具：查看推广状态"),

            // 第四章：核心模块设计
            createHeading("4. 核心模块设计", 1),

            createHeading("4.1 楼盘字典系统", 2),
            createParagraph("楼盘字典是系统的基础数据模块，提供标准化的楼盘地址信息，确保房源地址的准确性和一致性。房源发布时必须关联楼盘字典中的地址信息。"),

            createHeading("4.1.1 楼盘字典层级结构", 3),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2000, 3000, 5000],
                rows: [
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("层级", 17, { shading: "E8F4FD", bold: true }),
                            createCell("字段说明", 25, { shading: "E8F4FD", bold: true }),
                            createCell("具体内容", 58, { shading: "E8F4FD", bold: true })
                        ]
                    }),
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("一级：城市", 17),
                            createCell("城市信息", 25),
                            createCell("省份、城市、区县、商圈", 58)
                        ]
                    }),
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("二级：楼盘/小区", 17),
                            createCell("楼盘基础信息", 25),
                            createCell("楼盘名称、地址、坐标、物业类型、总楼栋数、总户数", 58)
                        ]
                    }),
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("三级：楼栋", 17),
                            createCell("楼栋信息", 25),
                            createCell("楼栋编号、总楼层、总单元数、电梯配置", 58)
                        ]
                    }),
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("四级：单元", 17),
                            createCell("单元信息", 25),
                            createCell("单元编号、楼层范围、每层户数", 58)
                        ]
                    }),
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("五级：楼层", 17),
                            createCell("楼层信息", 25),
                            createCell("楼层编号、该层总户数", 58)
                        ]
                    }),
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("六级：房号", 17),
                            createCell("具体房号", 25),
                            createCell("房号、面积、户型、朝向", 58)
                        ]
                    })
                ]
            }),

            createHeading("4.1.2 楼盘信息管理", 3),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("字段", 25, { shading: "E8F4FD", bold: true }),
                            createCell("说明", 75, { shading: "E8F4FD", bold: true })
                        ]
                    }),
                    new TableRow({ cantSplit: true, children: [createCell("楼盘名称", 25), createCell("楼盘/小区标准名称", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("所属城市", 25), createCell("省市区三级联动选择", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("详细地址", 25), createCell("楼盘的具体街道地址", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("经纬度坐标", 25), createCell("用于地图定位和距离计算", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("物业类型", 25), createCell("住宅/公寓/别墅/商住两用", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("建筑年代", 25), createCell("楼盘建成年份", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("总楼栋数", 25), createCell("楼盘内楼栋总数", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("总户数", 25), createCell("楼盘内总户数", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("开发商", 25), createCell("楼盘开发商名称", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("物业公司", 25), createCell("物业管理公司名称", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("状态", 25), createCell("启用/禁用，禁用后不可关联", 75)] })
                ]
            }),

            createHeading("4.1.3 楼栋信息管理", 3),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("字段", 25, { shading: "E8F4FD", bold: true }),
                            createCell("说明", 75, { shading: "E8F4FD", bold: true })
                        ]
                    }),
                    new TableRow({ cantSplit: true, children: [createCell("所属楼盘", 25), createCell("关联的楼盘ID", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("楼栋编号", 25), createCell("楼栋标识，如\"1栋\"、\"A座\"", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("总楼层", 25), createCell("该楼栋的总层数", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("总单元数", 25), createCell("该楼栋的单元数量", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("电梯配置", 25), createCell("电梯数量、梯户比", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("建筑类型", 25), createCell("板楼/塔楼/板塔结合", 75)] })
                ]
            }),

            createHeading("4.1.4 单元信息管理", 3),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("字段", 25, { shading: "E8F4FD", bold: true }),
                            createCell("说明", 75, { shading: "E8F4FD", bold: true })
                        ]
                    }),
                    new TableRow({ cantSplit: true, children: [createCell("所属楼栋", 25), createCell("关联的楼栋ID", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("单元编号", 25), createCell("单元标识，如\"1单元\"、\"东单元\"", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("楼层范围", 25), createCell("该单元的起始楼层和结束楼层", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("每层户数", 25), createCell("每层包含的房号数量", 75)] })
                ]
            }),

            createHeading("4.1.5 房号信息管理", 3),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("字段", 25, { shading: "E8F4FD", bold: true }),
                            createCell("说明", 75, { shading: "E8F4FD", bold: true })
                        ]
                    }),
                    new TableRow({ cantSplit: true, children: [createCell("所属单元", 25), createCell("关联的单元ID", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("所属楼层", 25), createCell("楼层编号", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("房号", 25), createCell("具体房号，如\"101\"、\"1201\"", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("建筑面积", 25), createCell("房屋建筑面积（平方米）", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("户型", 25), createCell("X室X厅X卫", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("朝向", 25), createCell("东/南/西/北/东南/西南/东北/西北", 75)] })
                ]
            }),

            createHeading("4.1.6 楼盘字典维护流程", 3),
            createParagraph("楼盘字典由平台管理员统一维护，确保数据的标准化和准确性："),
            createBulletItem("数据初始化：平台导入城市、楼盘基础数据"),
            createBulletItem("商家申请：商家在发布房源时，如楼盘不存在，可申请添加"),
            createBulletItem("平台审核：平台管理员审核商家提交的楼盘信息"),
            createBulletItem("数据完善：审核通过后，补充楼栋、单元、房号等详细信息"),
            createBulletItem("数据更新：定期更新楼盘信息，保持数据准确性"),

            createHeading("4.1.7 地址搜索与选择", 3),
            createParagraph("房源发布时，通过楼盘字典选择地址："),
            createBulletItem("级联选择：城市 → 楼盘 → 楼栋 → 单元 → 楼层 → 房号"),
            createBulletItem("智能搜索：支持关键词搜索楼盘名称"),
            createBulletItem("地图选点：支持在地图上选择楼盘位置"),
            createBulletItem("地址补全：自动补全楼盘的省市区、详细地址信息"),

            createHeading("4.2 商家入驻与认证模块", 2),
            createHeading("4.2.1 商家入驻流程", 3),
            createParagraph("商家入驻采用线上申请+平台审核模式："),
            createBulletItem("注册账号：填写手机号、设置密码、完成基础验证"),
            createBulletItem("提交资质：上传营业执照、法人信息、公寓规模等资质材料"),
            createBulletItem("签署协议：在线签署平台入驻协议和服务条款"),
            createBulletItem("平台审核：平台管理员审核资质，1-3个工作日反馈"),
            createBulletItem("缴纳费用：缴纳入驻保证金/年费（根据商业模式设定）"),
            createBulletItem("开通店铺：审核通过后自动开通商家后台访问权限"),

            createHeading("4.2.2 商家信息管理", 3),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("字段", 25, { shading: "E8F4FD", bold: true }),
                            createCell("说明", 75, { shading: "E8F4FD", bold: true })
                        ]
                    }),
                    new TableRow({ cantSplit: true, children: [createCell("商家名称", 25), createCell("公寓品牌名称，展示给C端用户", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("商家Logo", 25), createCell("品牌标识，建议尺寸200x200", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("联系电话", 25), createCell("商家客服电话，用于C端咨询展示", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("所在城市", 25), createCell("商家主要运营城市，影响区域展示", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("商家简介", 25), createCell("品牌介绍，展示给C端用户，限制200字", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("营业执照", 25), createCell("上传营业执照图片，用于资质审核", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("运营门店数", 25), createCell("商家当前运营的门店/楼盘数量", 75)] })
                ]
            }),

            createHeading("4.3 员工管理与权限模块", 2),
            createHeading("4.3.1 员工管理", 3),
            createParagraph("商家管理员可创建员工账号，分配相应权限："),
            createBulletItem("员工账号创建：手机号、姓名、初始密码"),
            createBulletItem("角色分配：为员工分配预设角色（如：店长、经纪人、客服）"),
            createBulletItem("状态管理：启用/禁用员工账号，禁用后无法登录"),
            createBulletItem("操作日志：记录员工关键操作，便于审计追溯"),

            createHeading("4.3.2 角色与权限设计", 3),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2000, 2500, 5500],
                rows: [
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("角色", 17, { shading: "E8F4FD", bold: true }),
                            createCell("权限范围", 21, { shading: "E8F4FD", bold: true }),
                            createCell("权限说明", 62, { shading: "E8F4FD", bold: true })
                        ]
                    }),
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("商家管理员", 17),
                            createCell("全部功能", 21),
                            createCell("店铺设置、员工管理、权限配置、财务查看、全量数据", 62)
                        ]
                    }),
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("店长/主管", 17),
                            createCell("本店管理", 21),
                            createCell("本店房源管理、本店员工管理、本店客户管理", 62)
                        ]
                    }),
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("经纪人", 17),
                            createCell("个人业务", 21),
                            createCell("个人负责房源维护、个人客户跟进、参与营销推广", 62)
                        ]
                    }),
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("客服", 17),
                            createCell("客户服务", 21),
                            createCell("查看房源、接待咨询、预约管理", 62)
                        ]
                    })
                ]
            }),

            createHeading("4.3.3 权限点设计", 3),
            createParagraph("权限采用功能点控制，商家管理员可自定义配置："),
            createBulletItem("房源管理：查看、新增、编辑、删除、上下架、批量操作"),
            createBulletItem("客户管理：查看、分配、跟进、录入、导出"),
            createBulletItem("营销管理：查看、创建推广、调整预算"),
            createBulletItem("数据统计：查看个人数据、查看本店数据、查看全店数据"),
            createBulletItem("员工管理：查看、新增、编辑、删除（管理员专属）"),

            createHeading("4.4 房源资源管理模块", 2),
            createHeading("4.4.1 房源基本信息", 3),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("字段", 25, { shading: "E8F4FD", bold: true }),
                            createCell("说明", 75, { shading: "E8F4FD", bold: true })
                        ]
                    }),
                    new TableRow({ cantSplit: true, children: [createCell("房源标题", 25), createCell("简洁有吸引力的房源名称，建议包含核心卖点", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("关联楼盘", 25), createCell("通过楼盘字典选择：楼盘→楼栋→单元→楼层→房号", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("房源类型", 25), createCell("整租/合租/短租", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("房型", 25), createCell("X室X厅X卫，如\"3室2厅2卫\"", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("面积", 25), createCell("建筑面积（平方米）", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("朝向", 25), createCell("东/南/西/北/东南/西南/东北/西北", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("装修情况", 25), createCell("毛坯/简装/精装/豪华装修", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("租金", 25), createCell("月租金价格（元/月），支持面议", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("付款方式", 25), createCell("押一付一/押一付三/半年付/年付", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("配套设施", 25), createCell("空调、洗衣机、冰箱、热水器、床、衣柜、宽带等", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("特色标签", 25), createCell("近地铁、精装修、押一付一、独立卫生间等", 75)] })
                ]
            }),

            createHeading("4.4.2 房源地址关联说明", 3),
            createParagraph("房源地址通过楼盘字典进行标准化关联："),
            createBulletItem("地址来源：房源地址必须从楼盘字典中选择，不可手动输入"),
            createBulletItem("地址层级：城市 → 楼盘 → 楼栋 → 单元 → 楼层 → 房号"),
            createBulletItem("坐标信息：自动继承楼盘字典中的经纬度坐标"),
            createBulletItem("地址展示：C端展示完整的地址信息，包括楼盘名称、楼层、房号"),
            createBulletItem("地图定位：基于楼盘坐标在地图上展示房源位置"),

            createHeading("4.4.3 房源图片管理", 3),
            createParagraph("房源图片是影响C端转化的重要因素："),
            createBulletItem("图片要求：建议上传6-15张，包含客厅、卧室、厨房、卫生间、阳台等"),
            createBulletItem("封面图：第一张图片为封面图，在列表页展示"),
            createBulletItem("图片排序：支持拖拽调整图片顺序"),
            createBulletItem("图片水印：可配置自动添加水印，防止盗用"),
            createBulletItem("图片合规：支持图片审核，违规图片自动下架提醒"),

            createHeading("4.4.4 房源状态管理", 3),
            new Paragraph({
                children: [
                    new TextRun({ text: "草稿", font: fonts, size: 22, bold: true }),
                    new TextRun({ text: "：编辑中，未对外展示", font: fonts, size: 22 })
                ],
                spacing: { before: 60, after: 40 }
            }),
            new Paragraph({
                children: [
                    new TextRun({ text: "待发布", font: fonts, size: 22, bold: true }),
                    new TextRun({ text: "：信息完善，等待审核或定时发布", font: fonts, size: 22 })
                ],
                spacing: { before: 40, after: 40 }
            }),
            new Paragraph({
                children: [
                    new TextRun({ text: "上架中", font: fonts, size: 22, bold: true }),
                    new TextRun({ text: "：正常对外展示，可被C端用户搜索和浏览", font: fonts, size: 22 })
                ],
                spacing: { before: 40, after: 40 }
            }),
            new Paragraph({
                children: [
                    new TextRun({ text: "已出租", font: fonts, size: 22, bold: true }),
                    new TextRun({ text: "：已成交，不对外展示", font: fonts, size: 22 })
                ],
                spacing: { before: 40, after: 40 }
            }),
            new Paragraph({
                children: [
                    new TextRun({ text: "已下架", font: fonts, size: 22, bold: true }),
                    new TextRun({ text: "：手动下架，不对外展示，可重新上架", font: fonts, size: 22 })
                ],
                spacing: { before: 40, after: 60 }
            }),

            createHeading("4.4.5 房型管理", 3),
            createParagraph("支持商家定义标准房型模板，便于批量创建房源："),
            createBulletItem("房型模板：商家可预设常用房型（X室X厅X卫）"),
            createBulletItem("批量发布：基于房型模板快速创建多套房源"),
            createBulletItem("房型统计：查看各房型的房源数量和出租率"),

            createHeading("4.5 客户与委托管理模块", 2),
            createHeading("4.5.1 委托来源", 3),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("来源", 25, { shading: "E8F4FD", bold: true }),
                            createCell("说明", 75, { shading: "E8F4FD", bold: true })
                        ]
                    }),
                    new TableRow({ cantSplit: true, children: [createCell("C端小程序提交", 25), createCell("C端用户在房源详情页提交委托，系统自动分配给商家", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("员工手动录入", 25), createCell("员工通过电话、微信等方式获客后手动录入系统", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("平台导入", 25), createCell("平台方统一收集的委托数据，按规则分配给商家", 75)] })
                ]
            }),

            createHeading("4.5.2 委托信息管理", 3),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("字段", 25, { shading: "E8F4FD", bold: true }),
                            createCell("说明", 75, { shading: "E8F4FD", bold: true })
                        ]
                    }),
                    new TableRow({ cantSplit: true, children: [createCell("客户姓名", 25), createCell("客户姓名（脱敏存储）", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("联系电话", 25), createCell("客户手机号（脱敏存储）", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("意向区域", 25), createCell("客户期望的租房区域", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("意向房型", 25), createCell("客户期望的房型，如\"2室\"", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("租金预算", 25), createCell("客户的预算范围", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("入住时间", 25), createCell("计划入住时间", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("委托状态", 25), createCell("待跟进/跟进中/已成交/已失效", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("来源渠道", 25), createCell("小程序/手动录入/平台导入", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("关联房源", 25), createCell("客户有意向的房源，可关联多条", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("跟进记录", 25), createCell("跟进过程的文字记录", 75)] })
                ]
            }),

            createHeading("4.5.3 客户池与分配机制", 3),
            createParagraph("委托数据采用客户池模式管理："),
            createBulletItem("公共池：未分配的委托进入公共池，店员可主动认领"),
            createBulletItem("手动分配：商家管理员可将委托分配给指定员工"),
            createBulletItem("自动分配：根据预设规则（如轮询、区域匹配）自动分配"),
            createBulletItem("保护期：员工认领后进入保护期，保护期内其他员工无法抢客"),

            createHeading("4.5.4 委托跟进流程", 3),
            createParagraph("员工对委托的跟进流程："),
            createBulletItem("1. 接收委托：系统通知或主动认领委托"),
            createBulletItem("2. 联系客户：拨打电话或添加微信，了解详细需求"),
            createBulletItem("3. 匹配房源：根据需求匹配合适房源，推送给客户"),
            createBulletItem("4. 预约带看：与客户约定看房时间"),
            createBulletItem("5. 带看反馈：记录带看结果，评估客户意向"),
            createBulletItem("6. 成交/持续跟进：根据反馈决定成交或继续跟进"),

            createHeading("4.6 营销推广模块（竞价排名）", 2),
            createHeading("4.6.1 竞价排名机制", 3),
            createParagraph("C端小程序房源列表支持竞价排名，商家可付费提升房源展示位置："),
            createBulletItem("竞价原理：商家对房源进行出价，出价越高，在C端列表中展示位置越靠前"),
            createBulletItem("按点击计费（CPC）：用户点击推广房源时扣除费用"),
            createBulletItem("按天计费（CPD）：包天展示，固定每天收取费用"),
            createBulletItem("最低出价：设置最低出价门槛，防止恶意竞争"),
            createBulletItem("实时竞价：支持商家随时调整出价，价格实时生效"),

            createHeading("4.6.2 推广计划管理", 3),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("字段", 25, { shading: "E8F4FD", bold: true }),
                            createCell("说明", 75, { shading: "E8F4FD", bold: true })
                        ]
                    }),
                    new TableRow({ cantSplit: true, children: [createCell("推广名称", 25), createCell("商家自定义，便于识别", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("推广房源", 25), createCell("选择要推广的房源，可多选", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("出价金额", 25), createCell("每次点击愿意支付的金额", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("每日预算", 25), createCell("每天最高消耗，超过自动暂停", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("推广时段", 25), createCell("可设置只在特定时段推广", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("推广地域", 25), createCell("可限定只对特定区域用户展示", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("状态", 25), createCell("推广中/已暂停/已结束", 75)] })
                ]
            }),

            createHeading("4.6.3 推广效果统计", 3),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2000, 8000],
                rows: [
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("指标", 17, { shading: "E8F4FD", bold: true }),
                            createCell("说明", 83, { shading: "E8F4FD", bold: true })
                        ]
                    }),
                    new TableRow({ cantSplit: true, children: [createCell("曝光量", 17), createCell("推广房源在C端被展示的次数", 83)] }),
                    new TableRow({ cantSplit: true, children: [createCell("点击量", 17), createCell("C端用户点击推广房源的次数", 83)] }),
                    new TableRow({ cantSplit: true, children: [createCell("点击率", 17), createCell("点击量/曝光量，反映房源吸引力", 83)] }),
                    new TableRow({ cantSplit: true, children: [createCell("消耗金额", 17), createCell("本次推广实际消耗的费用", 83)] }),
                    new TableRow({ cantSplit: true, children: [createCell("点击单价", 17), createCell("消耗金额/点击量，平均每次点击成本", 83)] }),
                    new TableRow({ cantSplit: true, children: [createCell("委托转化", 17), createCell("点击后提交委托的数量", 83)] }),
                    new TableRow({ cantSplit: true, children: [createCell("成交转化", 17), createCell("最终成交的订单数量", 83)] })
                ]
            }),

            createHeading("4.6.4 账户与充值", 3),
            createBulletItem("账户余额：商家在平台预存的推广费用"),
            createBulletItem("在线充值：支持支付宝、微信支付、企业转账"),
            createBulletItem("消费明细：每笔消费清晰记录，随时可查"),
            createBulletItem("发票申请：支持在线申请发票"),

            createHeading("4.7 平台运营支撑模块", 2),
            createParagraph("平台管理员可配置和管理平台公共资源："),
            createBulletItem("楼盘字典管理：楼盘、楼栋、单元、房号的标准化维护"),
            createBulletItem("Banner管理：配置小程序首页Banner，支持链接到指定页面"),
            createBulletItem("分类管理：管理房源分类（区域、租金、房型等筛选条件）"),
            createBulletItem("标签库：维护可供商家选择的房源标签"),
            createBulletItem("区域管理：维护城市、区县、商圈等地理信息"),
            createBulletItem("热门搜索词：配置小程序搜索框热门关键词"),

            // 第五章：权限体系设计
            createHeading("5. 权限体系设计", 1),
            createHeading("5.1 权限架构", 2),
            createParagraph("系统采用三级权限架构："),
            createBulletItem("平台级权限：平台管理员独有，如商家入驻审核、楼盘字典维护、平台配置"),
            createBulletItem("商家级权限：商家管理员独有，如店铺设置、员工管理、财务"),
            createBulletItem("员工级权限：商家员工操作权限，由商家管理员分配"),

            createHeading("5.2 权限控制粒度", 2),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [3000, 7000],
                rows: [
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("控制维度", 25, { shading: "E8F4FD", bold: true }),
                            createCell("说明", 75, { shading: "E8F4FD", bold: true })
                        ]
                    }),
                    new TableRow({ cantSplit: true, children: [createCell("菜单权限", 25), createCell("控制能看到哪些菜单模块", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("页面权限", 25), createCell("控制页面内的按钮和操作", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("数据权限", 25), createCell("控制能看到哪些范围的数据（如只看本人/本组/全店）", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("字段权限", 25), createCell("控制能看到哪些字段（如敏感字段对普通员工隐藏）", 75)] })
                ]
            }),

            createHeading("5.3 权限配置流程", 2),
            createBulletItem("1. 创建角色：商家管理员定义角色名称和描述"),
            createBulletItem("2. 分配权限：为角色勾选需要的权限点"),
            createBulletItem("3. 绑定员工：将角色分配给员工账号"),
            createBulletItem("4. 权限生效：员工登录后只能使用已授权的功能"),

            // 第六章：核心业务流程
            createHeading("6. 核心业务流程", 1),

            createHeading("6.1 商家入驻流程", 2),
            new Paragraph({
                children: [new TextRun({ text: "注册账号 → 填写信息 → 上传资质 → 签署协议 → 缴纳费用 → 平台审核 → 开通店铺", font: fonts, size: 22 })],
                spacing: { before: 80, after: 80 }
            }),
            createParagraph("关键节点："),
            createBulletItem("资质审核：平台管理员审核营业执照、法人信息等"),
            createBulletItem("协议签署：采用电子签名，支持在线签署"),
            createBulletItem("费用缴纳：支持线上支付，支付成功即进入审核"),

            createHeading("6.2 房源发布流程", 2),
            new Paragraph({
                children: [new TextRun({ text: "选择楼盘 → 选择楼栋/单元/楼层/房号 → 填写房源信息 → 上传图片 → 设置价格 → 选择标签 → 发布上线", font: fonts, size: 22 })],
                spacing: { before: 80, after: 80 }
            }),
            createParagraph("关键节点："),
            createBulletItem("地址选择：必须通过楼盘字典选择地址，确保地址准确性"),
            createBulletItem("信息完善度：必填项未填写无法发布"),
            createBulletItem("审核机制：可配置是否需要审核后上线，或直接发布"),

            createHeading("6.3 委托处理流程", 2),
            new Paragraph({
                children: [new TextRun({ text: "C端提交委托 → 系统通知商家 → 商家分配员工 → 员工跟进联系 → 预约看房 → 成交签约", font: fonts, size: 22 })],
                spacing: { before: 80, after: 80 }
            }),
            createParagraph("关键节点："),
            createBulletItem("委托时效：设置回复时限，超时提醒"),
            createBulletItem("客户保护：员工认领后进入保护期"),
            createBulletItem("成交登记：成交后需在系统登记，关联房源状态变更"),

            createHeading("6.4 竞价推广流程", 2),
            new Paragraph({
                children: [new TextRun({ text: "创建推广计划 → 选择房源 → 设置出价和预算 → 审核/直接上线 → 实时竞价 → 效果统计", font: fonts, size: 22 })],
                spacing: { before: 80, after: 80 }
            }),
            createParagraph("关键节点："),
            createBulletItem("账户余额：余额不足时暂停推广并提醒"),
            createBulletItem("出价调整：支持随时修改出价，实时生效"),
            createBulletItem("预算控制：每日预算消耗完毕自动暂停"),

            // 第七章：小程序端协同
            createHeading("7. 小程序端协同", 1),
            createHeading("7.1 B端与C端数据交互", 2),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 3000, 4500],
                rows: [
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("交互类型", 21, { shading: "E8F4FD", bold: true }),
                            createCell("数据流向", 25, { shading: "E8F4FD", bold: true }),
                            createCell("说明", 54, { shading: "E8F4FD", bold: true })
                        ]
                    }),
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("楼盘字典", 21),
                            createCell("平台 → C端", 25),
                            createCell("楼盘地址数据同步至C端，用于搜索和展示", 54)
                        ]
                    }),
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("房源发布", 21),
                            createCell("B端 → C端", 25),
                            createCell("B端发布房源后，数据同步至C端展示", 54)
                        ]
                    }),
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("委托提交", 21),
                            createCell("C端 → B端", 25),
                            createCell("C端提交委托，数据推送至B端商家", 54)
                        ]
                    }),
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("预约带看", 21),
                            createCell("C端 → B端", 25),
                            createCell("C端预约看房，B端员工接收并确认", 54)
                        ]
                    }),
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("房源状态", 21),
                            createCell("B端 → C端", 25),
                            createCell("B端房源下架/出租后，C端实时更新", 54)
                        ]
                    }),
                    new TableRow({
                        cantSplit: true,
                        children: [
                            createCell("竞价排名", 21),
                            createCell("B端出价 → C端排序", 25),
                            createCell("B端出价影响C端房源排序展示", 54)
                        ]
                    })
                ]
            }),

            createHeading("7.2 典型交互场景", 2),
            createParagraph("场景一：用户找房租房"),
            createBulletItem("C端：小程序浏览房源列表 → 查看详情 → 提交委托 → 预约看房"),
            createBulletItem("B端：接收委托 → 分配员工 → 员工跟进 → 带看成交"),

            createParagraph("场景二：商家营销推广"),
            createBulletItem("B端：创建推广计划 → 设置竞价出价 → 监控推广效果"),
            createBulletItem("C端：浏览房源时，付费推广房源排在前面"),

            createHeading("7.3 数据同步机制", 2),
            createBulletItem("实时同步：关键数据（委托、预约）采用实时推送"),
            createBulletItem("定时同步：房源基础信息采用定时同步（如每5分钟）"),
            createBulletItem("手动刷新：商家可手动触发数据同步操作"),

            // 文档结束
            new Paragraph({ children: [new PageBreak()] }),
            new Paragraph({
                children: [new TextRun({ text: "— 文档结束 —", font: fonts, size: 24 })],
                alignment: AlignmentType.CENTER,
                spacing: { before: 200, after: 200 }
            })
        ]
    }]
});

// 生成文档
Packer.toBuffer(doc).then(buffer => {
    fs.writeFileSync('f:\\xiangdidi\\公寓管理系统产品框架设计_含楼盘字典.docx', buffer);
    console.log('文档已生成：公寓管理系统产品框架设计_含楼盘字典.docx');
}).catch(err => {
    console.error('生成失败：', err);
});
