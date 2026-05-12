const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
        AlignmentType, HeadingLevel, BorderStyle, WidthType, ShadingType,
        PageBreak, LevelFormat } = require('docx');
const fs = require('fs');

const fonts = { ascii: "Microsoft YaHei", hAnsi: "Microsoft YaHei", eastAsia: "Microsoft YaHei" };
const border = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
const borders = { top: border, bottom: border, left: border, right: border };

const createParagraph = (text, options = {}) => {
    return new Paragraph({
        children: [new TextRun({ text, font: fonts, ...options.runOptions })],
        alignment: options.alignment || AlignmentType.LEFT,
        spacing: options.spacing || { before: 60, after: 60 },
        ...options.paragraphOptions
    });
};

const createHeading = (text, level) => {
    const configs = {
        1: { size: 36, before: 300, after: 180 },
        2: { size: 28, before: 240, after: 120 },
        3: { size: 24, before: 180, after: 60 }
    };
    const config = configs[level] || configs[3];
    return new Paragraph({
        heading: level === 1 ? HeadingLevel.HEADING_1 : level === 2 ? HeadingLevel.HEADING_2 : HeadingLevel.HEADING_3,
        children: [new TextRun({ text, font: fonts, size: config.size, bold: true })],
        spacing: { before: config.before, after: config.after }
    });
};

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
                    { level: 0, format: LevelFormat.BULLET, text: "\u2022", alignment: AlignmentType.LEFT,
                      style: { paragraph: { indent: { left: 600, hanging: 300 } } } },
                    { level: 1, format: LevelFormat.BULLET, text: "\u25CB", alignment: AlignmentType.LEFT,
                      style: { paragraph: { indent: { left: 1000, hanging: 300 } } } }
                ]
            }
        ]
    },
    styles: {
        default: { document: { run: { font: fonts, size: 22 } } },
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
            // ========== 封面 ==========
            new Paragraph({
                children: [new TextRun({ text: "\u516C\u5BD3\u7BA1\u7406\u7CFB\u7EDF", font: fonts, size: 56, bold: true })],
                alignment: AlignmentType.CENTER, spacing: { before: 400, after: 200 }
            }),
            new Paragraph({
                children: [new TextRun({ text: "\u4EA7\u54C1\u6846\u67B6\u8BBE\u8BA1", font: fonts, size: 44, bold: true })],
                alignment: AlignmentType.CENTER, spacing: { before: 100, after: 400 }
            }),
            new Paragraph({
                children: [new TextRun({ text: "\u7248\u672C V1.2", font: fonts, size: 28 })],
                alignment: AlignmentType.CENTER, spacing: { before: 100, after: 100 }
            }),
            new Paragraph({
                children: [new TextRun({ text: "2026\u5E745\u6708", font: fonts, size: 24 })],
                alignment: AlignmentType.CENTER, spacing: { before: 50, after: 200 }
            }),
            new Paragraph({ children: [new PageBreak()] }),

            // ========== 目录 ==========
            createHeading("\u76EE \u5F55", 1),
            createParagraph("1. \u4EA7\u54C1\u6982\u8FF0", { spacing: { before: 100, after: 80 } }),
            createParagraph("2. \u4EA7\u54C1\u5B9A\u4F4D\u4E0E\u76EE\u6807\u7528\u6237", { spacing: { before: 80, after: 80 } }),
            createParagraph("3. \u7CFB\u7EDF\u6574\u4F53\u67B6\u6784", { spacing: { before: 80, after: 80 } }),
            createParagraph("4. \u6838\u5FC3\u6A21\u5757\u8BBE\u8BA1", { spacing: { before: 80, after: 80 } }),
            createParagraph("   4.1 \u5546\u5BB6\u5165\u9A7B\u4E0E\u8BA4\u8BC1", { spacing: { before: 60, after: 60 } }),
            createParagraph("   4.2 \u623F\u6E90\u8D44\u6E90\u7BA1\u7406\uFF08\u542B\u623F\u95F4\u7BA1\u7406\uFF09", { spacing: { before: 60, after: 60 } }),
            createParagraph("   4.3 \u5546\u673A\u7BA1\u7406\u6A21\u5757", { spacing: { before: 60, after: 60 } }),
            createParagraph("   4.4 \u8425\u9500\u63A8\u5E7F\u6A21\u5757", { spacing: { before: 60, after: 60 } }),
            createParagraph("   4.5 \u5E73\u53F0\u89C4\u5219\u914D\u7F6E", { spacing: { before: 60, after: 60 } }),
            createParagraph("   4.6 \u6570\u636E\u76D1\u63A7\u4E2D\u5FC3", { spacing: { before: 60, after: 60 } }),
            createParagraph("   4.7 \u5E73\u53F0\u8FD0\u8425\u652F\u6491", { spacing: { before: 60, after: 60 } }),
            createParagraph("5. \u6743\u9650\u7BA1\u7406\u6A21\u5757", { spacing: { before: 80, after: 80 } }),
            createParagraph("   5.1 \u89D2\u8272\u7BA1\u7406", { spacing: { before: 60, after: 60 } }),
            createParagraph("   5.2 \u6743\u9650\u914D\u7F6E", { spacing: { before: 60, after: 60 } }),
            createParagraph("   5.3 \u83DC\u5355\u7BA1\u7406", { spacing: { before: 60, after: 60 } }),
            createParagraph("   5.4 \u6570\u636E\u6743\u9650", { spacing: { before: 60, after: 60 } }),
            createParagraph("   5.5 \u64CD\u4F5C\u65E5\u5FD7", { spacing: { before: 60, after: 60 } }),
            createParagraph("6. \u6838\u5FC3\u4E1A\u52A1\u6D41\u7A0B", { spacing: { before: 80, after: 80 } }),
            createParagraph("7. \u5916\u90E8\u7CFB\u7EDF\u96C6\u6210", { spacing: { before: 80, after: 80 } }),
            createParagraph("8. \u5C0F\u7A0B\u5E8F\u7AEF\u534F\u540C", { spacing: { before: 80, after: 80 } }),
            new Paragraph({ children: [new PageBreak()] }),

            // ========== 第一章：产品概述 ==========
            createHeading("1. \u4EA7\u54C1\u6982\u8FF0", 1),
            createParagraph("\u516C\u5BD3\u7BA1\u7406\u7CFB\u7EDF\u662F\u4E00\u6B3E\u9762\u5411\u516C\u5BD3\u8FD0\u8425\u5546\u7684B\u7AEF\u7BA1\u7406\u5E73\u53F0\uFF0C\u65E8\u5728\u63D0\u4F9B\u5B8C\u6574\u7684\u623F\u6E90\u7BA1\u7406\u3001\u5546\u673A\u7BA1\u7406\u3001\u8425\u9500\u63A8\u5E7F\u3001\u6743\u9650\u7BA1\u7406\u3001\u5E73\u53F0\u89C4\u5219\u914D\u7F6E\u3001\u6570\u636E\u76D1\u63A7\u7B49\u6838\u5FC3\u529F\u80FD\uFF0C\u652F\u6301\u591A\u5546\u5BB6\u5165\u9A7B\u6A21\u5F0F\uFF0C\u4E3A\u516C\u5BD3\u8FD0\u8425\u5546\u63D0\u4F9B\u6570\u5B57\u5316\u8FD0\u8425\u7BA1\u7406\u80FD\u529B\u3002"),
            createParagraph("\u7CFB\u7EDF\u4E0EC\u7AEF\u5C0F\u7A0B\u5E8F\u6DF1\u5EA6\u6574\u5408\uFF0C\u5546\u5BB6\u901A\u8FC7B\u7AEF\u5E73\u53F0\u53D1\u5E03\u548C\u7BA1\u7406\u623F\u6E90\u3001\u5904\u7406\u5546\u673A\u3001\u8BBE\u7F6E\u8425\u9500\u7B56\u7565\uFF0CC\u7AEF\u7528\u6237\u901A\u8FC7\u5C0F\u7A0B\u5E8F\u6D4F\u89C8\u623F\u6E90\u3001\u63D0\u4EA4\u59D4\u6258\u3001\u9884\u7EA6\u770B\u623F\u3001\u5728\u7EBF\u54A8\u8BE2\uFF0C\u5B9E\u73B0B\u7AEF\u4E0EC\u7AEF\u7684\u5B8C\u6574\u4E1A\u52A1\u95ED\u73AF\u3002"),

            // ========== 第二章：产品定位与目标用户 ==========
            createHeading("2. \u4EA7\u54C1\u5B9A\u4F4D\u4E0E\u76EE\u6807\u7528\u6237", 1),
            createHeading("2.1 \u4EA7\u54C1\u5B9A\u4F4D", 2),
            new Paragraph({
                children: [
                    new TextRun({ text: "\u5B9A\u4F4D\uFF1A", font: fonts, size: 22, bold: true }),
                    new TextRun({ text: "\u4E2D\u5C0F\u578B\u516C\u5BD3\u8FD0\u8425\u5546\u7684SaaS\u7BA1\u7406\u5E73\u53F0\uFF0C\u652F\u6301\u591A\u5546\u5BB6\u5165\u9A7B\u7684\u5E73\u53F0\u6A21\u5F0F", font: fonts, size: 22 })
                ],
                spacing: { before: 60, after: 60 }
            }),
            new Paragraph({
                children: [
                    new TextRun({ text: "\u6838\u5FC3\u4EF7\u503C\uFF1A", font: fonts, size: 22, bold: true }),
                    new TextRun({ text: "\u5E2E\u52A9\u516C\u5BD3\u8FD0\u8425\u5546\u5B9E\u73B0\u623F\u6E90\u6570\u5B57\u5316\u7BA1\u7406\u3001\u5546\u673A\u7CBE\u7EC6\u5316\u8DDF\u8FDB\u3001\u63D0\u5347\u83B7\u5BA2\u6548\u7387\u3001\u4F18\u5316\u8425\u9500\u6295\u5165", font: fonts, size: 22 })
                ],
                spacing: { before: 60, after: 60 }
            }),

            createHeading("2.2 \u76EE\u6807\u7528\u6237", 2),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u7528\u6237\u89D2\u8272", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u7528\u6237\u63CF\u8FF0", 75, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5E73\u53F0\u7BA1\u7406\u5458", 25),
                        createCell("\u5E73\u53F0\u8FD0\u8425\u65B9\uFF0C\u8D1F\u8D23\u5546\u5BB6\u5165\u9A7B\u5BA1\u6838\u3001\u5E73\u53F0\u89C4\u5219\u914D\u7F6E\u3001\u6743\u9650\u7BA1\u7406\u3001\u6570\u636E\u76D1\u63A7\u3001\u8D22\u52A1\u7ED3\u7B97", 75)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5546\u5BB6\u7BA1\u7406\u5458", 25),
                        createCell("\u516C\u5BD3\u8FD0\u8425\u5546\u8001\u677F\uFF0C\u8D1F\u8D23\u5E97\u94FA\u8BBE\u7F6E\u3001\u5458\u5DE5\u7BA1\u7406\u3001\u6743\u9650\u5206\u914D\u3001\u8D22\u52A1\u7ED3\u7B97", 75)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5546\u5BB6\u5458\u5DE5", 25),
                        createCell("\u95E8\u5E97\u7ECF\u7EAA\u4EBA\uFF0C\u8D1F\u8D23\u623F\u6E90\u7EF4\u62A4\u3001\u5546\u673A\u8DDF\u8FDB\u3001\u5BA2\u6237\u670D\u52A1\u3001\u9884\u7EA6\u5E26\u770B", 75)
                    ]})
                ]
            }),

            // ========== 第三章：系统整体架构 ==========
            createHeading("3. \u7CFB\u7EDF\u6574\u4F53\u67B6\u6784", 1),
            createHeading("3.1 \u7CFB\u7EDF\u67B6\u6784\u56FE", 2),
            createParagraph("\u7CFB\u7EDF\u91C7\u7528\u524D\u540E\u7AEF\u5206\u79BB\u67B6\u6784\uFF0C\u4E3B\u8981\u5305\u542B\u4EE5\u4E0B\u5C42\u6B21\uFF1A"),
            createBulletItem("\u63A5\u5165\u5C42\uFF1AC\u7AEF\u5C0F\u7A0B\u5E8F + B\u7AEFWeb\u7BA1\u7406\u540E\u53F0"),
            createBulletItem("\u5E94\u7528\u5C42\uFF1A\u5546\u5BB6\u670D\u52A1\u3001\u623F\u6E90\u670D\u52A1\u3001\u5546\u673A\u670D\u52A1\u3001\u8425\u9500\u670D\u52A1\u3001\u6743\u9650\u670D\u52A1\u3001\u89C4\u5219\u670D\u52A1"),
            createBulletItem("\u652F\u6491\u5C42\uFF1A\u7528\u6237\u8BA4\u8BC1\u3001\u6570\u636E\u5B58\u50A8\u3001\u6D88\u606F\u901A\u77E5\u3001\u652F\u4ED8\u7ED3\u7B97"),
            createBulletItem("\u57FA\u7840\u5C42\uFF1A\u4E91\u670D\u52A1\u5668\u3001\u6570\u636E\u5E93\u3001\u7F13\u5B58\u3001\u6587\u4EF6\u5B58\u50A8"),
            createBulletItem("\u5916\u90E8\u96C6\u6210\uFF1A\u7B2C\u4E09\u65B9\u697C\u76D8\u5B57\u5178\u7CFB\u7EDF\u3001400\u7535\u8BDD\u7CFB\u7EDF\u3001IM\u804A\u5929\u670D\u52A1"),

            createHeading("3.2 \u6838\u5FC3\u529F\u80FD\u6A21\u5757", 2),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2000, 3000, 5000],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u6A21\u5757\u5206\u7C7B", 17, { shading: "E8F4FD", bold: true }),
                        createCell("\u6A21\u5757\u540D\u79F0", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u6838\u5FC3\u529F\u80FD", 58, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5546\u5BB6\u7BA1\u7406", 17), createCell("\u5546\u5BB6\u5165\u9A7B\u4E0E\u8BA4\u8BC1", 25),
                        createCell("\u5546\u5BB6\u5165\u9A7B\u7533\u8BF7\u3001\u8D44\u8D28\u5BA1\u6838\u3001\u5E97\u94FA\u8BBE\u7F6E\u3001\u5546\u5BB6\u5165\u9A7B\u534F\u8BAE", 58)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u8D44\u6E90\u7BA1\u7406", 17), createCell("\u623F\u6E90\u4E0E\u623F\u95F4\u7BA1\u7406", 25),
                        createCell("\u623F\u6E90\u53D1\u5E03\u3001\u623F\u95F4\u7BA1\u7406\u3001\u7F16\u8F91\u3001\u4E0A\u4E0B\u67B6\u3001\u6807\u7B7E\u7BA1\u7406", 58)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5546\u673A\u7BA1\u7406", 17), createCell("\u5546\u673A\u4E0E\u5BA2\u6237", 25),
                        createCell("\u59D4\u6258\u7BA1\u7406\u3001\u9884\u7EA6\u770B\u623F\u3001400\u7535\u8BDD\u3001\u5728\u7EBF\u804A\u5929\u3001\u5546\u673A\u5206\u914D\u4E0E\u8DDF\u8FDB", 58)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u8425\u9500\u7BA1\u7406", 17), createCell("\u8425\u9500\u63A8\u5E7F", 25),
                        createCell("\u7ADE\u4EF7\u6392\u540D\u3001\u7F6E\u9876\u63A8\u5E7F\u3001\u63A8\u5E7F\u9884\u7B97\u7BA1\u7406\u3001\u63A8\u5E7F\u6548\u679C\u5206\u6790", 58)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u6743\u9650\u7BA1\u7406", 17), createCell("\u6743\u9650\u7BA1\u7406\u6A21\u5757", 25),
                        createCell("\u89D2\u8272\u7BA1\u7406\u3001\u6743\u9650\u914D\u7F6E\u3001\u83DC\u5355\u7BA1\u7406\u3001\u6570\u636E\u6743\u9650\u3001\u64CD\u4F5C\u65E5\u5FD7", 58)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5E73\u53F0\u89C4\u5219", 17), createCell("\u5E73\u53F0\u89C4\u5219\u914D\u7F6E", 25),
                        createCell("\u8425\u9500\u89C4\u5219\u914D\u7F6E\u3001\u62FD\u4F63\u6BD4\u4F8B\u8BBE\u7F6E\u3001\u623F\u6E90\u53D1\u5E03\u89C4\u8303", 58)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u6570\u636E\u76D1\u63A7", 17), createCell("\u6570\u636E\u76D1\u63A7\u4E2D\u5FC3", 25),
                        createCell("\u8FD0\u8425\u5927\u5C4F\u3001\u8D22\u52A1\u62A5\u8868\u3001\u64CD\u4F5C\u65E5\u5FD7", 58)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5E73\u53F0\u7BA1\u7406", 17), createCell("\u5E73\u53F0\u8FD0\u8425\u652F\u6491", 25),
                        createCell("Banner\u7BA1\u7406\u3001\u5206\u7C7B\u7BA1\u7406\u3001\u6807\u7B7E\u7BA1\u7406\u3001\u533A\u57DF\u7BA1\u7406", 58)
                    ]})
                ]
            }),

            createHeading("3.3 B\u7AEFWeb\u7AEF\u529F\u80FD\u83DC\u5355\u7ED3\u6784", 2),

            createHeading("3.3.1 \u5E73\u53F0\u7BA1\u7406\u7AEF\uFF08\u5E73\u53F0\u7BA1\u7406\u5458\uFF09", 3),
            createBulletItem("\u5DE5\u4F5C\u53F0\uFF1A\u6570\u636E\u6982\u89C8\u3001\u5165\u9A7B\u7EDF\u8BA1\u3001\u8FD0\u8425\u6570\u636E"),
            createBulletItem("\u6570\u636E\u76D1\u63A7\uFF1A\u8FD0\u8425\u5927\u5C4F\u3001\u8D22\u52A1\u62A5\u8868\u3001\u64CD\u4F5C\u65E5\u5FD7"),
            createBulletItem("\u5546\u5BB6\u7BA1\u7406\uFF1A\u5546\u5BB6\u5217\u8868\u3001\u5165\u9A7B\u5BA1\u6838\u3001\u5546\u5BB6\u8BE6\u60C5"),
            createBulletItem("\u6743\u9650\u7BA1\u7406\uFF1A\u89D2\u8272\u7BA1\u7406\u3001\u6743\u9650\u914D\u7F6E\u3001\u83DC\u5355\u7BA1\u7406\u3001\u6570\u636E\u6743\u9650"),
            createBulletItem("\u5E73\u53F0\u89C4\u5219\uFF1A\u8425\u9500\u89C4\u5219\u914D\u7F6E\u3001\u62FD\u4F63\u6BD4\u4F8B\u8BBE\u7F6E\u3001\u623F\u6E90\u53D1\u5E03\u89C4\u8303"),
            createBulletItem("\u5185\u5BB9\u7BA1\u7406\uFF1ABanner\u7BA1\u7406\u3001\u5206\u7C7B\u7BA1\u7406\u3001\u6807\u7B7E\u5E93"),
            createBulletItem("\u7CFB\u7EDF\u8BBE\u7F6E\uFF1A\u533A\u57DF\u7BA1\u7406\u3001\u57FA\u7840\u914D\u7F6E"),

            createHeading("3.3.2 \u5546\u5BB6\u7BA1\u7406\u7AEF\uFF08\u5546\u5BB6\u7BA1\u7406\u5458\uFF09", 3),
            createBulletItem("\u5DE5\u4F5C\u53F0\uFF1A\u623F\u6E90\u7EDF\u8BA1\u3001\u5546\u673A\u7EDF\u8BA1\u3001\u63A8\u5E7F\u6D88\u8017"),
            createBulletItem("\u5E97\u94FA\u7BA1\u7406\uFF1A\u5E97\u94FA\u8BBE\u7F6E\u3001\u5458\u5DE5\u7BA1\u7406"),
            createBulletItem("\u6743\u9650\u7BA1\u7406\uFF1A\u89D2\u8272\u7BA1\u7406\u3001\u6743\u9650\u5206\u914D"),
            createBulletItem("\u623F\u6E90\u7BA1\u7406\uFF1A\u623F\u6E90\u5217\u8868\u3001\u53D1\u5E03\u623F\u6E90\u3001\u623F\u95F4\u7BA1\u7406\u3001\u6279\u91CF\u5BFC\u5165"),
            createBulletItem("\u5546\u673A\u7BA1\u7406\uFF1A\u59D4\u6258\u5217\u8868\u3001\u9884\u7EA6\u770B\u623F\u3001400\u7535\u8BDD\u3001\u5728\u7EBF\u804A\u5929\u3001\u5BA2\u6237\u6C60"),
            createBulletItem("\u8425\u9500\u4E2D\u5FC3\uFF1A\u7ADE\u4EF7\u6392\u540D\u3001\u7F6E\u9876\u63A8\u5E7F\u3001\u63A8\u5E7F\u9884\u7B97\u3001\u6548\u679C\u5206\u6790\u3001\u8D39\u7528\u8D26\u5355"),
            createBulletItem("\u6570\u636E\u4E2D\u5FC3\uFF1A\u6570\u636E\u770B\u677F\u3001\u8F6C\u5316\u6F0F\u6597"),

            createHeading("3.3.3 \u5546\u5BB6\u5458\u5DE5\u7AEF\uFF08\u5546\u5BB6\u5458\u5DE5\uFF09", 3),
            createBulletItem("\u5DE5\u4F5C\u53F0\uFF1A\u4ECA\u65E5\u4EFB\u52A1\u3001\u5F85\u8DDF\u8FDB\u5546\u673A"),
            createBulletItem("\u623F\u6E90\u7BA1\u7406\uFF1A\u6211\u7684\u623F\u6E90\u3001\u623F\u95F4\u7EF4\u62A4"),
            createBulletItem("\u5546\u673A\u7BA1\u7406\uFF1A\u6211\u7684\u5546\u673A\u3001\u9884\u7EA6\u770B\u623F\u3001\u804A\u5929\u8BB0\u5F55\u3001\u5BA2\u6237\u8DDF\u8FDB"),
            createBulletItem("\u8425\u9500\u5DE5\u5177\uFF1A\u67E5\u770B\u63A8\u5E7F\u72B6\u6001"),

            // ========== 第四章：核心模块设计 ==========
            createHeading("4. \u6838\u5FC3\u6A21\u5757\u8BBE\u8BA1", 1),

            // --- 4.1 商家入驻与认证 ---
            createHeading("4.1 \u5546\u5BB6\u5165\u9A7B\u4E0E\u8BA4\u8BC1\u6A21\u5757", 2),
            createHeading("4.1.1 \u5546\u5BB6\u5165\u9A7B\u6D41\u7A0B", 3),
            createParagraph("\u5546\u5BB6\u5165\u9A7B\u91C7\u7528\u7EBF\u4E0A\u7533\u8BF7+\u5E73\u53F0\u5BA1\u6838\u6A21\u5F0F\uFF1A"),
            createBulletItem("\u6CE8\u518C\u8D26\u53F7\uFF1A\u586B\u5199\u624B\u673A\u53F7\u3001\u8BBE\u7F6E\u5BC6\u7801\u3001\u5B8C\u6210\u57FA\u7840\u9A8C\u8BC1"),
            createBulletItem("\u63D0\u4EA4\u8D44\u8D28\uFF1A\u4E0A\u4F20\u8425\u4E1A\u6267\u7167\u3001\u6CD5\u4EBA\u4FE1\u606F\u3001\u516C\u5BD3\u89C4\u6A21\u7B49\u8D44\u8D28\u6750\u6599"),
            createBulletItem("\u7B7E\u7F72\u534F\u8BAE\uFF1A\u5728\u7EBF\u7B7E\u7F72\u5E73\u53F0\u5165\u9A7B\u534F\u8BAE\u548C\u670D\u52A1\u6761\u6B3E"),
            createBulletItem("\u5E73\u53F0\u5BA1\u6838\uFF1A\u5E73\u53F0\u7BA1\u7406\u5458\u5BA1\u6838\u8D44\u8D28\uFF0C1-3\u4E2A\u5DE5\u4F5C\u65E5\u53CD\u9988"),
            createBulletItem("\u7F34\u7EB3\u8D39\u7528\uFF1A\u7F34\u7EB3\u5165\u9A7B\u4FDD\u8BC1\u91D1/\u5E74\u8D39\uFF08\u6839\u636E\u5546\u4E1A\u6A21\u5F0F\u8BBE\u5B9A\uFF09"),
            createBulletItem("\u5F00\u901A\u5E97\u94FA\uFF1A\u5BA1\u6838\u901A\u8FC7\u540E\u81EA\u52A8\u5F00\u901A\u5546\u5BB6\u540E\u53F0\u8BBF\u95EE\u6743\u9650"),

            // --- 4.2 房源资源管理 ---
            createHeading("4.2 \u623F\u6E90\u8D44\u6E90\u7BA1\u7406\u6A21\u5757\uFF08\u542B\u623F\u95F4\u7BA1\u7406\uFF09", 2),
            createHeading("4.2.1 \u623F\u6E90\u4E0E\u623F\u95F4\u5173\u7CFB", 3),
            createParagraph("\u623F\u6E90\u4E0E\u623F\u95F4\u91C7\u7528\u4E00\u5BF9\u591A\u7684\u5173\u7CFB\uFF0C\u4E00\u4E2A\u623F\u6E90\u4E0B\u53EF\u5305\u542B\u591A\u4E2A\u623F\u95F4\uFF1A"),
            createBulletItem("\u623F\u6E90\uFF1A\u4EE3\u8868\u4E00\u4E2A\u53EF\u79DF\u8D41\u7684\u623F\u5C4B\u5355\u5143\uFF0C\u5305\u542B\u623F\u6E90\u57FA\u672C\u4FE1\u606F\u3001\u5730\u5740\u3001\u56FE\u7247\u7B49"),
            createBulletItem("\u623F\u95F4\uFF1A\u623F\u6E90\u4E0B\u7684\u5177\u4F53\u623F\u95F4\uFF0C\u6BCF\u4E2A\u623F\u95F4\u53EF\u5355\u72EC\u51FA\u79DF\uFF0C\u6709\u72EC\u7ACB\u7684\u72B6\u6001\u3001\u79DF\u91D1\u3001\u623F\u5BA2\u4FE1\u606F"),
            createBulletItem("\u4E1A\u52A1\u573A\u666F\uFF1A\u6574\u79DF\u623F\u6E90\u53EA\u6709\u4E00\u4E2A\u623F\u95F4\uFF1B\u5408\u79DF\u623F\u6E90\u6709\u591A\u4E2A\u623F\u95F4\uFF08\u5982\u5355\u95F4\u3001\u4E3B\u5367\u3001\u6B21\u5367\u7B49\uFF09"),

            createHeading("4.2.2 \u623F\u95F4\u7BA1\u7406", 3),
            createParagraph("\u623F\u95F4\u662F\u623F\u6E90\u4E0B\u7684\u5177\u4F53\u79DF\u8D41\u5355\u5143\uFF0C\u6BCF\u4E2A\u623F\u95F4\u6709\u72EC\u7ACB\u7684\u4FE1\u606F\u548C\u72B6\u6001\uFF1A"),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5B57\u6BB5", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u8BF4\u660E", 75, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [createCell("\u6240\u5C5E\u623F\u6E90", 25), createCell("\u5173\u8054\u7684\u623F\u6E90ID", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u623F\u95F4\u540D\u79F0", 25), createCell("\u5982\u201C\u4E3B\u5367\u201D\u3001\u201C\u6B21\u5367\u201D\u3001\u201C\u5355\u95F41\u201D\u7B49", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u623F\u95F4\u7C7B\u578B", 25), createCell("\u4E3B\u5367/\u6B21\u5367/\u5355\u95F4/\u5BA2\u5367/\u536B\u751F\u95F4\u7B49", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u79DF\u91D1", 25), createCell("\u623F\u95F4\u6708\u79DF\u91D1\uFF08\u5143/\u6708\uFF09", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u623F\u95F4\u72B6\u6001", 25), createCell("\u7A7A\u95F2/\u5DF2\u9884\u8BA2/\u5DF2\u51FA\u79DF/\u7EF4\u4FEE\u4E2D", 75)] })
                ]
            }),

            // --- 4.3 商机管理模块 ---
            createHeading("4.3 \u5546\u673A\u7BA1\u7406\u6A21\u5757", 2),
            createParagraph("\u5546\u673A\u7BA1\u7406\u6A21\u5757\u662F\u7CFB\u7EDF\u7684\u6838\u5FC3\u6A21\u5757\u4E4B\u4E00\uFF0C\u6574\u5408\u591A\u79CD\u5BA2\u6237\u63A5\u89E6\u6E20\u9053\uFF0C\u5305\u62EC\u59D4\u6258\u3001\u9884\u7EA6\u770B\u623F\u3001400\u7535\u8BDD\u3001\u5728\u7EBF\u804A\u5929\u7B49\u3002"),

            createHeading("4.3.1 \u5546\u673A\u6765\u6E90\u6E20\u9053", 3),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2000, 3000, 5000],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u6765\u6E90\u6E20\u9053", 17, { shading: "E8F4FD", bold: true }),
                        createCell("\u4F18\u5148\u7EA7", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u8BF4\u660E", 58, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u59D4\u6258\u7533\u8BF7", 17), createCell("P0", 25),
                        createCell("C\u7AEF\u7528\u6237\u5728\u623F\u6E90\u8BE6\u60C5\u9875\u63D0\u4EA4\u79DF\u623F\u610F\u5411\uFF0C\u7CFB\u7EDF\u81EA\u52A8\u5206\u914D\u7ED9\u5546\u5BB6", 58)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u9884\u7EA6\u770B\u623F", 17), createCell("P0", 25),
                        createCell("C\u7AEF\u7528\u6237\u5728\u623F\u6E90\u8BE6\u60C5\u9875\u63D0\u4EA4\u9884\u7EA6\u770B\u623F\u7533\u8BF7\uFF0C\u5546\u5BB6\u5458\u5DE5\u786E\u8BA4\u540E\u5F62\u6210\u5546\u673A", 58)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("400\u7535\u8BDD", 17), createCell("P0", 25),
                        createCell("\u63A5\u5165400\u7535\u8BDD\u7CFB\u7EDF\uFF0C\u5BA2\u6237\u62E8\u6253400\u70ED\u7EBF\u540E\u81EA\u52A8\u5F55\u5165\u4E3A\u5546\u673A\uFF0C\u5E76\u5F55\u5165\u901A\u8BDD\u5F55\u97F3", 58)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5728\u7EBF\u804A\u5929", 17), createCell("P0", 25),
                        createCell("\u63A5\u5165IM\u804A\u5929\u670D\u52A1\uFF0CC\u7AEF\u7528\u6237\u5728\u7EBF\u54A8\u8BE2\u540E\u81EA\u52A8\u751F\u6210\u5546\u673A\uFF0C\u804A\u5929\u8BB0\u5F55\u540C\u6B65\u5173\u8054", 58)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5458\u5DE5\u5F55\u5165", 17), createCell("P1", 25),
                        createCell("\u5458\u5DE5\u901A\u8FC7\u7535\u8BDD\u3001\u5FAE\u4FE1\u7B49\u65B9\u5F0F\u83B7\u5BA2\u540E\u624B\u52A8\u5F55\u5165\u7CFB\u7EDF", 58)
                    ]})
                ]
            }),

            createHeading("4.3.2 \u5546\u673A\u4FE1\u606F\u7BA1\u7406", 3),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5B57\u6BB5", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u8BF4\u660E", 75, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [createCell("\u5546\u673A\u7F16\u53F7", 25), createCell("\u7CFB\u7EDF\u81EA\u52A8\u751F\u6210\u7684\u5546\u673A\u552F\u4E00\u6807\u8BC6", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u5BA2\u6237\u59D3\u540D", 25), createCell("\u5BA2\u6237\u59D3\u540D\uFF08\u8131\u654F\u5B58\u50A8\uFF09", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u8054\u7CFB\u7535\u8BDD", 25), createCell("\u5BA2\u6237\u624B\u673A\u53F7\uFF08\u8131\u654F\u5B58\u50A8\uFF09", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u5546\u673A\u6765\u6E90", 25), createCell("\u59D4\u6258/\u9884\u7EA6\u770B\u623F/400\u7535\u8BDD/\u5728\u7EBF\u804A\u5929/\u624B\u52A8\u5F55\u5165", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u5546\u673A\u7C7B\u578B", 25), createCell("\u79DF\u623F\u610F\u5411/\u770B\u623F\u9884\u7EA6/\u54A8\u8BE2\u4E86\u89E3/\u5176\u4ED6", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u610F\u5411\u533A\u57DF", 25), createCell("\u5BA2\u6237\u671F\u671B\u7684\u79DF\u623F\u533A\u57DF", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u610F\u5411\u623F\u578B", 25), createCell("\u5BA2\u6237\u671F\u671B\u7684\u623F\u578B", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u79DF\u91D1\u9884\u7B97", 25), createCell("\u5BA2\u6237\u7684\u9884\u7B97\u8303\u56F4", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u5173\u8054\u623F\u6E90", 25), createCell("\u5BA2\u6237\u6709\u610F\u5411\u7684\u623F\u6E90\uFF0C\u53EF\u5173\u8054\u591A\u6761", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u5546\u673A\u72B6\u6001", 25), createCell("\u65B0\u5EFA/\u5F85\u8DDF\u8FDB/\u8DDF\u8FDB\u4E2D/\u5DF2\u6210\u4EA4/\u5DF2\u5931\u6548", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u8D1F\u8D23\u4EBA", 25), createCell("\u5F53\u524D\u8D1F\u8D23\u8DDF\u8FDB\u8BE5\u5546\u673A\u7684\u5458\u5DE5", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u8DDF\u8FDB\u8BB0\u5F55", 25), createCell("\u5546\u673A\u8DDF\u8FDB\u8FC7\u7A0B\u7684\u8BB0\u5F55\uFF08\u6587\u5B57\u3001\u56FE\u7247\u3001\u8BED\u97F3\u7B49\uFF09", 75)] })
                ]
            }),

            createHeading("4.3.3 \u9884\u7EA6\u770B\u623F\u7BA1\u7406", 3),
            createParagraph("\u529F\u80FD\u8BF4\u660E\uFF1A\u7BA1\u7406\u5BA2\u6237\u7684\u770B\u623F\u9884\u7EA6\uFF0C\u652F\u6301\u5458\u5DE5\u786E\u8BA4\u3001\u6539\u671F\u3001\u53D6\u6D88\u7B49\u64CD\u4F5C\u3002\u4F18\u5148\u7EA7\uFF1AP0"),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5B57\u6BB5", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u8BF4\u660E", 75, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [createCell("\u5173\u8054\u5546\u673A", 25), createCell("\u5173\u8054\u7684\u5546\u673AID", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u9884\u7EA6\u623F\u6E90", 25), createCell("\u8981\u770B\u7684\u623F\u6E90\u4FE1\u606F", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u9884\u7EA6\u65F6\u95F4", 25), createCell("\u5BA2\u6237\u5E0C\u671B\u770B\u623F\u7684\u65F6\u95F4", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u9884\u7EA6\u72B6\u6001", 25), createCell("\u5F85\u786E\u8BA4/\u5DF2\u786E\u8BA4/\u5DF2\u5B8C\u6210/\u5DF2\u53D6\u6D88/\u5DF2\u8FC7\u671F", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u8D1F\u8D23\u4EBA", 25), createCell("\u8D1F\u8D23\u63A5\u5F85\u7684\u5458\u5DE5", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u770B\u623F\u53CD\u9988", 25), createCell("\u770B\u623F\u540E\u7684\u53CD\u9988\u8BB0\u5F55\uFF08\u5BA2\u6237\u610F\u5411\u3001\u5173\u6CE8\u70B9\u7B49\uFF09", 75)] })
                ]
            }),

            createHeading("4.3.4 400\u7535\u8BDD\u7BA1\u7406", 3),
            createParagraph("\u529F\u80FD\u8BF4\u660E\uFF1A\u63A5\u5165400\u7535\u8BDD\u7CFB\u7EDF\uFF0C\u81EA\u52A8\u5F55\u5165\u6765\u7535\u4E3A\u5546\u673A\uFF0C\u5E76\u5F55\u5165\u901A\u8BDD\u5F55\u97F3\u3002\u4F18\u5148\u7EA7\uFF1AP0"),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5B57\u6BB5", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u8BF4\u660E", 75, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [createCell("\u6765\u7535\u53F7\u7801", 25), createCell("\u5BA2\u6237\u62E8\u6253\u7684\u7535\u8BDD\u53F7\u7801", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u88AB\u53EB\u53F7\u7801", 25), createCell("\u5458\u5DE5\u7684\u5206\u673A\u53F7\u7801\u6216400\u603B\u673A", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u901A\u8BDD\u65F6\u957F", 25), createCell("\u901A\u8BDD\u6301\u7EED\u65F6\u95F4", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u901A\u8BDD\u5F55\u97F3", 25), createCell("\u901A\u8BDD\u8FC7\u7A0B\u7684\u5F55\u97F3\u6587\u4EF6\uFF0C\u53EF\u56DE\u653E", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u901A\u8BDD\u65F6\u95F4", 25), createCell("\u901A\u8BDD\u53D1\u751F\u7684\u65F6\u95F4", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u5173\u8054\u5546\u673A", 25), createCell("\u81EA\u52A8\u6216\u624B\u52A8\u5173\u8054\u7684\u5546\u673AID", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u63A5\u542C\u4EBA", 25), createCell("\u63A5\u542C\u7535\u8BDD\u7684\u5458\u5DE5", 75)] })
                ]
            }),

            createHeading("4.3.5 \u5728\u7EBF\u804A\u5929\u7BA1\u7406", 3),
            createParagraph("\u529F\u80FD\u8BF4\u660E\uFF1A\u63A5\u5165IM\u804A\u5929\u670D\u52A1\uFF0C\u5BA2\u6237\u5728\u7EBF\u54A8\u8BE2\u81EA\u52A8\u751F\u6210\u5546\u673A\uFF0C\u804A\u5929\u8BB0\u5F55\u540C\u6B65\u5173\u8054\u3002\u4F18\u5148\u7EA7\uFF1AP0"),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5B57\u6BB5", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u8BF4\u660E", 75, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [createCell("\u4F1A\u8BDDID", 25), createCell("\u804A\u5929\u4F1A\u8BDD\u7684\u552F\u4E00\u6807\u8BC6", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u5BA2\u6237\u4FE1\u606F", 25), createCell("\u53D1\u8D77\u804A\u5929\u7684\u5BA2\u6237\u4FE1\u606F\uFF08\u5FAE\u4FE1\u6635\u79F0\u3001\u5934\u50CF\u7B49\uFF09", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u63A5\u5F85\u4EBA", 25), createCell("\u63A5\u5F85\u8BE5\u5BA2\u6237\u7684\u5458\u5DE5", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u804A\u5929\u8BB0\u5F55", 25), createCell("\u5B8C\u6574\u7684\u804A\u5929\u5185\u5BB9\u8BB0\u5F55\uFF08\u6587\u5B57\u3001\u56FE\u7247\u3001\u8BED\u97F3\u7B49\uFF09", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u6D88\u606F\u72B6\u6001", 25), createCell("\u5DF2\u8BFB/\u672A\u8BFB", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u5173\u8054\u5546\u673A", 25), createCell("\u81EA\u52A8\u6216\u624B\u52A8\u5173\u8054\u7684\u5546\u673AID", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u521B\u5EFA\u65F6\u95F4", 25), createCell("\u4F1A\u8BDD\u521B\u5EFA\u65F6\u95F4", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u6700\u540E\u6D88\u606F\u65F6\u95F4", 25), createCell("\u6700\u540E\u4E00\u6761\u6D88\u606F\u7684\u65F6\u95F4", 75)] })
                ]
            }),

            createHeading("4.3.6 \u5546\u673A\u5206\u914D\u4E0E\u8DDF\u8FDB", 3),
            createParagraph("\u5546\u673A\u5206\u914D\uFF1A"),
            createBulletItem("\u516C\u5171\u6C60\uFF1A\u672A\u5206\u914D\u7684\u5546\u673A\u8FDB\u5165\u516C\u5171\u6C60\uFF0C\u5458\u5DE5\u53EF\u4E3B\u52A8\u8BA4\u9886"),
            createBulletItem("\u624B\u52A8\u5206\u914D\uFF1A\u5546\u5BB6\u7BA1\u7406\u5458\u53EF\u5C06\u5546\u673A\u5206\u914D\u7ED9\u6307\u5B9A\u5458\u5DE5"),
            createBulletItem("\u81EA\u52A8\u5206\u914D\uFF1A\u6839\u636E\u9884\u8BBE\u89C4\u5219\uFF08\u5982\u8F6E\u8BE2\u3001\u533A\u57DF\u5339\u914D\uFF09\u81EA\u52A8\u5206\u914D"),
            createBulletItem("\u4FDD\u62A4\u671F\uFF1A\u5458\u5DE5\u8BA4\u9886\u540E\u8FDB\u5165\u4FDD\u62A4\u671F\uFF0C\u4FDD\u62A4\u671F\u5185\u5176\u4ED6\u5458\u5DE5\u65E0\u6CD5\u62A2\u5BA2"),

            createParagraph("\u5546\u673A\u8DDF\u8FDB\u6D41\u7A0B\uFF1A"),
            createBulletItem("1. \u63A5\u6536\u5546\u673A\uFF1A\u7CFB\u7EDF\u901A\u77E5\u6216\u4E3B\u52A8\u8BA4\u9886"),
            createBulletItem("2. \u8054\u7CFB\u5BA2\u6237\uFF1A\u62E8\u6253\u7535\u8BDD\u6216\u6DFB\u52A0\u5FAE\u4FE1\uFF0C\u4E86\u89E3\u8BE6\u7EC6\u9700\u6C42"),
            createBulletItem("3. \u5339\u914D\u623F\u6E90\uFF1A\u6839\u636E\u9700\u6C42\u5339\u914D\u5408\u9002\u623F\u6E90\uFF0C\u63A8\u9001\u7ED9\u5BA2\u6237"),
            createBulletItem("4. \u9884\u7EA6\u5E26\u770B\uFF1A\u4E0E\u5BA2\u6237\u7EA6\u5B9A\u770B\u623F\u65F6\u95F4"),
            createBulletItem("5. \u5E26\u770B\u53CD\u9988\uFF1A\u8BB0\u5F55\u5E26\u770B\u7ED3\u679C\uFF0C\u8BC4\u4F30\u5BA2\u6237\u610F\u5411"),
            createBulletItem("6. \u6210\u4EA4/\u6301\u7EED\u8DDF\u8FDB\uFF1A\u6839\u636E\u53CD\u9988\u51B3\u5B9A\u6210\u4EA4\u6216\u7EE7\u7EED\u8DDF\u8FDB"),

            // --- 4.4 营销推广模块 ---
            createHeading("4.4 \u8425\u9500\u63A8\u5E7F\u6A21\u5757", 2),
            createParagraph("\u8425\u9500\u63A8\u5E7F\u6A21\u5757\u5305\u542B\u7ADE\u4EF7\u6392\u540D\u3001\u7F6E\u9876\u63A8\u5E7F\u3001\u63A8\u5E7F\u9884\u7B97\u7BA1\u7406\u3001\u63A8\u5E7F\u6548\u679C\u5206\u6790\u56DB\u4E2A\u5B50\u6A21\u5757\u3002"),

            createHeading("4.4.1 \u7ADE\u4EF7\u6392\u540D\uFF08P0\uFF09", 3),
            createParagraph("\u8BBE\u7F6E\u623F\u6E90\u5173\u952E\u8BCD\u51FA\u4EF7\uFF0C\u53C2\u4E0EC\u7AEF\u641C\u7D22\u7ED3\u679C\u7ADE\u4EF7\u6392\u5E8F\uFF0C\u51FA\u4EF7\u8D8A\u9AD8\u6392\u540D\u8D8A\u9760\u524D\u3002\u8BA1\u8D39\u65B9\u5F0F\uFF1A\u6309\u70B9\u51FB\u8BA1\u8D39\uFF08CPC\uFF09\u3002"),

            createHeading("4.4.2 \u7F6E\u9876\u63A8\u5E7F\uFF08P0\uFF09", 3),
            createParagraph("\u8D2D\u4E70\u623F\u6E90\u7F6E\u9876\u670D\u52A1\uFF0C\u5728\u5206\u7C7B\u5217\u8868\u4E2D\u7F6E\u9876\u5C55\u793A\u3002\u8BA1\u8D39\u65B9\u5F0F\uFF1A\u6309\u65F6\u6BB5/\u6309\u5929\u8BA1\u8D39\uFF08CPD\uFF09\u3002"),

            createHeading("4.4.3 \u63A8\u5E7F\u9884\u7B97\u7BA1\u7406\uFF08P0\uFF09", 3),
            createParagraph("\u8BBE\u7F6E\u65E5\u9884\u7B97/\u603B\u9884\u7B97\uFF0C\u8D85\u8FC7\u81EA\u52A8\u6682\u505C\u63A8\u5E7F\u3002\u67E5\u770B\u63A8\u5E7F\u6D88\u8017\u660E\u7EC6\u3001\u8D26\u6237\u4F59\u989D\u3001\u5145\u503C\u8BB0\u5F55\u3002"),

            createHeading("4.4.4 \u63A8\u5E7F\u6548\u679C\u5206\u6790\uFF08P1\uFF09", 3),
            createParagraph("\u67E5\u770B\u5404\u623F\u6E90\u63A8\u5E7F\u6570\u636E\uFF1A\u66DD\u5149\u91CF\u3001\u70B9\u51FB\u91CF\u3001\u70B9\u51FB\u7387\u3001\u54A8\u8BE2\u91CF\u3001\u59D4\u6258\u8F6C\u5316\u3001\u6210\u4EA4\u8F6C\u5316\u3001\u6D88\u8017\u91D1\u989D\u3001\u6295\u5165\u4EA7\u51FA\u6BD4\u3002"),

            // --- 4.5 平台规则配置 ---
            createHeading("4.5 \u5E73\u53F0\u89C4\u5219\u914D\u7F6E\u6A21\u5757", 2),
            createHeading("4.5.1 \u8425\u9500\u89C4\u5219\u914D\u7F6E\uFF08P0\uFF09", 3),
            createParagraph("\u914D\u7F6E\u7ADE\u4EF7\u6392\u540D\u89C4\u5219\u3001\u63A8\u5E7F\u8D39\u7528\u533A\u95F4\u3001\u7F6E\u9876\u89C4\u5219\u3001\u6392\u540D\u6743\u91CD\u7B49\u3002"),

            createHeading("4.5.2 \u62BD\u4F63\u6BD4\u4F8B\u8BBE\u7F6E\uFF08P0\uFF09", 3),
            createParagraph("\u8BBE\u7F6E\u5E73\u53F0\u5BF9\u4E0D\u540C\u5546\u5BB6\u7B49\u7EA7/\u4E1A\u52A1\u7C7B\u578B\u7684\u62BD\u4F63\u6BD4\u4F8B\u3001\u9636\u68AF\u62BD\u4F63\u3001\u7ED3\u7B97\u5468\u671F\u7B49\u3002"),

            createHeading("4.5.3 \u623F\u6E90\u53D1\u5E03\u89C4\u8303\uFF08P0\uFF09", 3),
            createParagraph("\u8BBE\u7F6E\u5FC5\u586B\u5B57\u6BB5\u3001\u56FE\u7247\u8981\u6C42\u3001\u6587\u5B57\u8981\u6C42\u3001\u5BA1\u6838\u89C4\u5219\u3001\u8FDD\u89C4\u5904\u7406\u7B49\u3002"),

            // --- 4.6 数据监控中心 ---
            createHeading("4.6 \u6570\u636E\u76D1\u63A7\u4E2D\u5FC3", 2),
            createHeading("4.6.1 \u8FD0\u8425\u5927\u5C4F\uFF08P0\uFF09", 3),
            createParagraph("\u5B9E\u65F6\u5C55\u793A\u5E73\u53F0\u6838\u5FC3\u8FD0\u8425\u6307\u6807\uFF1AGMV\u3001\u8BA2\u5355\u91CF\u3001\u7528\u6237\u6570\u3001\u623F\u6E90\u6570\u3001\u5546\u5BB6\u6570\u3001\u8F6C\u5316\u7387\u7B49\u3002"),

            createHeading("4.6.2 \u8D22\u52A1\u62A5\u8868\uFF08P0\uFF09", 3),
            createParagraph("\u5E73\u53F0\u6536\u5165\u62A5\u8868\u3001\u5206\u6210\u7ED3\u7B97\u62A5\u8868\u3001\u5546\u5BB6\u7ED3\u7B97\u5BF9\u8D26\u3001\u652F\u51FA\u660E\u7EC6\u7B49\u3002"),

            createHeading("4.6.3 \u64CD\u4F5C\u65E5\u5FD7\uFF08P0\uFF09", 3),
            createParagraph("\u8BB0\u5F55\u5E73\u53F0\u548C\u5546\u5BB6\u7684\u5173\u952E\u64CD\u4F5C\uFF0C\u5305\u542B\uFF1A\u64CD\u4F5C\u4EBA\u3001\u64CD\u4F5C\u65F6\u95F4\u3001\u64CD\u4F5C\u7C7B\u578B\u3001\u64CD\u4F5C\u5BF9\u8C61\u3001\u64CD\u4F5C\u5185\u5BB9\u3001\u64CD\u4F5C\u524D\u540E\u5BF9\u6BD4\u3001IP\u5730\u5740\u7B49\u3002"),

            // --- 4.7 平台运营支撑 ---
            createHeading("4.7 \u5E73\u53F0\u8FD0\u8425\u652F\u6491\u6A21\u5757", 2),
            createParagraph("\u5E73\u53F0\u7BA1\u7406\u5458\u53EF\u914D\u7F6E\u548C\u7BA1\u7406\u5E73\u53F0\u516C\u5171\u8D44\u6E90\uFF1A"),
            createBulletItem("Banner\u7BA1\u7406\uFF1A\u914D\u7F6E\u5C0F\u7A0B\u5E8F\u9996\u9875Banner"),
            createBulletItem("\u5206\u7C7B\u7BA1\u7406\uFF1A\u7BA1\u7406\u623F\u6E90\u5206\u7C7B\u7B5B\u9009\u6761\u4EF6"),
            createBulletItem("\u6807\u7B7E\u5E93\uFF1A\u7EF4\u62A4\u623F\u6E90\u6807\u7B7E"),
            createBulletItem("\u533A\u57DF\u7BA1\u7406\uFF1A\u7EF4\u62A4\u57CE\u5E02\u3001\u533A\u53BF\u3001\u5546\u5708\u7B49\u5730\u7406\u4FE1\u606F"),
            createBulletItem("\u70ED\u95E8\u641C\u7D22\u8BCD\uFF1A\u914D\u7F6E\u5C0F\u7A0B\u5E8F\u641C\u7D22\u6846\u70ED\u95E8\u5173\u952E\u8BCD"),

            // ========== 第五章：权限管理模块 ==========
            createHeading("5. \u6743\u9650\u7BA1\u7406\u6A21\u5757", 1),
            createParagraph("\u6743\u9650\u7BA1\u7406\u662F\u7CFB\u7EDF\u7684\u6838\u5FC3\u6A21\u5757\u4E4B\u4E00\uFF0C\u8D1F\u8D23\u6574\u4E2A\u7CFB\u7EDF\u7684\u8BBF\u95EE\u63A7\u5236\u3002\u652F\u6301\u5E73\u53F0\u7EA7\u3001\u5546\u5BB6\u7EA7\u3001\u5458\u5DE5\u7EA7\u4E09\u5C42\u6743\u9650\u4F53\u7CFB\uFF0C\u5B9E\u73B0\u7EC6\u7C92\u5EA6\u7684\u6743\u9650\u63A7\u5236\u3002"),

            createHeading("5.1 \u89D2\u8272\u7BA1\u7406", 2),
            createParagraph("\u89D2\u8272\u662F\u6743\u9650\u7684\u96C6\u5408\uFF0C\u901A\u8FC7\u89D2\u8272\u6279\u91CF\u5206\u914D\u6743\u9650\u7ED9\u7528\u6237\u3002"),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2000, 3000, 5000],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u89D2\u8272\u7C7B\u578B", 17, { shading: "E8F4FD", bold: true }),
                        createCell("\u89D2\u8272\u540D\u79F0", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u6743\u9650\u8303\u56F4", 58, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5E73\u53F0\u89D2\u8272", 17), createCell("\u5E73\u53F0\u7BA1\u7406\u5458", 25),
                        createCell("\u5168\u5E73\u53F0\u6570\u636E\u67E5\u770B\u3001\u5546\u5BB6\u5BA1\u6838\u3001\u5E73\u53F0\u89C4\u5219\u914D\u7F6E\u3001\u6743\u9650\u7BA1\u7406", 58)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5546\u5BB6\u89D2\u8272", 17), createCell("\u5546\u5BB6\u7BA1\u7406\u5458", 25),
                        createCell("\u672C\u5E97\u5168\u90E8\u529F\u80FD\u3001\u5458\u5DE5\u7BA1\u7406\u3001\u6743\u9650\u5206\u914D\u3001\u8D22\u52A1\u67E5\u770B", 58)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5546\u5BB6\u89D2\u8272", 17), createCell("\u5E97\u957F/\u4E3B\u7BA1", 25),
                        createCell("\u672C\u5E97\u623F\u6E90\u7BA1\u7406\u3001\u5546\u673A\u7BA1\u7406\u3001\u5458\u5DE5\u7BA1\u7406\u3001\u6570\u636E\u67E5\u770B", 58)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5546\u5BB6\u89D2\u8272", 17), createCell("\u7ECF\u7EAA\u4EBA", 25),
                        createCell("\u4E2A\u4EBA\u623F\u6E90\u7BA1\u7406\u3001\u4E2A\u4EBA\u5546\u673A\u8DDF\u8FDB\u3001\u8425\u9500\u63A8\u5E7F\u53C2\u4E0E", 58)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5546\u5BB6\u89D2\u8272", 17), createCell("\u5BA2\u670D", 25),
                        createCell("\u623F\u6E90\u67E5\u770B\u3001\u5546\u673A\u63A5\u5F85\u3001\u9884\u7EA6\u7BA1\u7406\u3001\u804A\u5929\u63A5\u5F85", 58)
                    ]})
                ]
            }),
            createParagraph("\u89D2\u8272\u7BA1\u7406\u529F\u80FD\uFF1A"),
            createBulletItem("\u89D2\u8272\u521B\u5EFA\uFF1A\u65B0\u589E\u89D2\u8272\uFF0C\u8BBE\u7F6E\u89D2\u8272\u540D\u79F0\u3001\u63CF\u8FF0"),
            createBulletItem("\u89D2\u8272\u7F16\u8F91\uFF1A\u4FEE\u6539\u89D2\u8272\u4FE1\u606F\u3001\u8C03\u6574\u89D2\u8272\u6743\u9650"),
            createBulletItem("\u89D2\u8272\u5220\u9664\uFF1A\u5220\u9664\u4E0D\u518D\u4F7F\u7528\u7684\u89D2\u8272\uFF08\u5DF2\u5206\u914D\u7684\u7528\u6237\u9700\u5148\u89E3\u9664\u5173\u8054\uFF09"),
            createBulletItem("\u89D2\u8272\u590D\u5236\uFF1A\u5FEB\u901F\u521B\u5EFA\u4E0E\u73B0\u6709\u89D2\u8272\u6743\u9650\u76F8\u540C\u7684\u65B0\u89D2\u8272"),

            createHeading("5.2 \u6743\u9650\u914D\u7F6E", 2),
            createParagraph("\u6743\u9650\u91C7\u7528RBAC\u6A21\u578B\uFF08\u57FA\u4E8E\u89D2\u8272\u7684\u8BBF\u95EE\u63A7\u5236\uFF09\uFF0C\u652F\u6301\u7EC6\u7C92\u5EA6\u7684\u6743\u9650\u914D\u7F6E\u3002"),
            createHeading("5.2.1 \u6743\u9650\u7C7B\u578B", 3),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u6743\u9650\u7C7B\u578B", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u8BF4\u660E", 75, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [createCell("\u83DC\u5355\u6743\u9650", 25), createCell("\u63A7\u5236\u7528\u6237\u80FD\u770B\u5230\u54EA\u4E9B\u83DC\u5355\u6A21\u5757", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u9875\u9762\u6743\u9650", 25), createCell("\u63A7\u5236\u9875\u9762\u5185\u7684\u6309\u94AE\u548C\u64CD\u4F5C\uFF08\u65B0\u589E/\u7F16\u8F91/\u5220\u9664/\u5BFC\u51FA\u7B49\uFF09", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u6570\u636E\u6743\u9650", 25), createCell("\u63A7\u5236\u80FD\u770B\u5230\u54EA\u4E9B\u8303\u56F4\u7684\u6570\u636E\uFF08\u672C\u4EBA/\u672C\u7EC4/\u672C\u5E97/\u5168\u90E8\uFF09", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u5B57\u6BB5\u6743\u9650", 25), createCell("\u63A7\u5236\u80FD\u770B\u5230\u54EA\u4E9B\u5B57\u6BB5\uFF08\u654F\u611F\u5B57\u6BB5\u5BF9\u7279\u5B9A\u89D2\u8272\u9690\u85CF\uFF09", 75)] })
                ]
            }),

            createHeading("5.2.2 \u6743\u9650\u914D\u7F6E\u6D41\u7A0B", 3),
            createBulletItem("1. \u9009\u62E9\u89D2\u8272\uFF1A\u5728\u89D2\u8272\u7BA1\u7406\u4E2D\u9009\u62E9\u8981\u914D\u7F6E\u7684\u89D2\u8272"),
            createBulletItem("2. \u914D\u7F6E\u83DC\u5355\u6743\u9650\uFF1A\u52FE\u9009\u89D2\u8272\u53EF\u8BBF\u95EE\u7684\u83DC\u5355\u6A21\u5757"),
            createBulletItem("3. \u914D\u7F6E\u9875\u9762\u6743\u9650\uFF1A\u52FE\u9009\u6BCF\u4E2A\u9875\u9762\u5185\u7684\u64CD\u4F5C\u6309\u94AE"),
            createBulletItem("4. \u914D\u7F6E\u6570\u636E\u6743\u9650\uFF1A\u8BBE\u7F6E\u6570\u636E\u8BBF\u95EE\u8303\u56F4"),
            createBulletItem("5. \u4FDD\u5B58\u751F\u6548\uFF1A\u4FDD\u5B58\u540E\u6743\u9650\u7ACB\u5373\u751F\u6548"),

            createHeading("5.3 \u83DC\u5355\u7BA1\u7406", 2),
            createParagraph("\u83DC\u5355\u7BA1\u7406\u652F\u6301\u52A8\u6001\u914D\u7F6E\u7CFB\u7EDF\u83DC\u5355\uFF0C\u65B9\u4FBF\u7CFB\u7EDF\u6269\u5C55\u548C\u5B9A\u5236\u5316\u3002"),
            createHeading("5.3.1 \u83DC\u5355\u914D\u7F6E\u529F\u80FD", 3),
            createBulletItem("\u83DC\u5355\u65B0\u589E\uFF1A\u6DFB\u52A0\u65B0\u83DC\u5355\u9879\uFF0C\u8BBE\u7F6E\u83DC\u5355\u540D\u79F0\u3001\u56FE\u6807\u3001\u8DEF\u7531\u3001\u6392\u5E8F"),
            createBulletItem("\u83DC\u5355\u7F16\u8F91\uFF1A\u4FEE\u6539\u83DC\u5355\u4FE1\u606F"),
            createBulletItem("\u83DC\u5355\u5220\u9664\uFF1A\u5220\u9664\u4E0D\u9700\u8981\u7684\u83DC\u5355\u9879"),
            createBulletItem("\u83DC\u5355\u6392\u5E8F\uFF1A\u8C03\u6574\u83DC\u5355\u663E\u793A\u987A\u5E8F"),
            createBulletItem("\u83DC\u5355\u542F\u7528/\u7981\u7528\uFF1A\u63A7\u5236\u83DC\u5355\u662F\u5426\u663E\u793A"),
            createHeading("5.3.2 \u83DC\u5355\u5C42\u7EA7", 3),
            createParagraph("\u83DC\u5355\u652F\u6301\u591A\u7EA7\u5C42\u7EA7\u7ED3\u6784\uFF1A"),
            createBulletItem("\u4E00\u7EA7\u83DC\u5355\uFF1A\u4E3B\u8981\u6A21\u5757\uFF08\u5982\u623F\u6E90\u7BA1\u7406\u3001\u5546\u673A\u7BA1\u7406\u7B49\uFF09"),
            createBulletItem("\u4E8C\u7EA7\u83DC\u5355\uFF1A\u5B50\u6A21\u5757\uFF08\u5982\u623F\u6E90\u5217\u8868\u3001\u53D1\u5E03\u623F\u6E90\u7B49\uFF09"),
            createBulletItem("\u4E09\u7EA7\u83DC\u5355\uFF1A\u5177\u4F53\u529F\u80FD\u6309\u94AE\uFF08\u5982\u65B0\u589E\u3001\u7F16\u8F91\u3001\u5220\u9664\u7B49\uFF09"),

            createHeading("5.4 \u6570\u636E\u6743\u9650", 2),
            createParagraph("\u6570\u636E\u6743\u9650\u63A7\u5236\u7528\u6237\u80FD\u591F\u8BBF\u95EE\u7684\u6570\u636E\u8303\u56F4\uFF0C\u5B9E\u73B0\u6570\u636E\u9694\u79BB\u3002"),
            createHeading("5.4.1 \u6570\u636E\u6743\u9650\u8303\u56F4", 3),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u6743\u9650\u8303\u56F4", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u8BF4\u660E", 75, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [createCell("\u4EC5\u672C\u4EBA", 25), createCell("\u53EA\u80FD\u67E5\u770B\u81EA\u5DF1\u521B\u5EFA/\u8D1F\u8D23\u7684\u6570\u636E", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u672C\u7EC4/\u90E8\u95E8", 25), createCell("\u53EF\u67E5\u770B\u6240\u5C5E\u7EC4/\u90E8\u95E8\u7684\u6570\u636E", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u672C\u5E97", 25), createCell("\u53EF\u67E5\u770B\u6240\u5C5E\u95E8\u5E97\u7684\u5168\u90E8\u6570\u636E", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u5168\u90E8", 25), createCell("\u53EF\u67E5\u770B\u5546\u5BB6/\u5E73\u53F0\u7684\u5168\u90E8\u6570\u636E", 75)] })
                ]
            }),

            createHeading("5.4.2 \u6570\u636E\u6743\u9650\u914D\u7F6E", 3),
            createParagraph("\u6570\u636E\u6743\u9650\u53EF\u6309\u6A21\u5757\u5206\u522B\u914D\u7F6E\uFF1A"),
            createBulletItem("\u623F\u6E90\u7BA1\u7406\uFF1A\u53EF\u8BBE\u7F6E\u6743\u9650\u8303\u56F4\uFF08\u4EC5\u672C\u4EBA/\u672C\u5E97/\u5168\u90E8\uFF09"),
            createBulletItem("\u5546\u673A\u7BA1\u7406\uFF1A\u53EF\u8BBE\u7F6E\u6743\u9650\u8303\u56F4\uFF08\u4EC5\u672C\u4EBA/\u672C\u5E97/\u5168\u90E8\uFF09"),
            createBulletItem("\u5BA2\u6237\u7BA1\u7406\uFF1A\u53EF\u8BBE\u7F6E\u6743\u9650\u8303\u56F4\uFF08\u4EC5\u672C\u4EBA/\u672C\u5E97/\u5168\u90E8\uFF09"),
            createBulletItem("\u8D22\u52A1\u6570\u636E\uFF1A\u53EF\u8BBE\u7F6E\u6743\u9650\u8303\u56F4\uFF08\u4EC5\u67E5\u770B/\u672C\u5E97/\u5168\u90E8\uFF09"),

            createHeading("5.5 \u64CD\u4F5C\u65E5\u5FD7", 2),
            createParagraph("\u64CD\u4F5C\u65E5\u5FD7\u8BB0\u5F55\u7528\u6237\u5728\u7CFB\u7EDF\u4E2D\u7684\u6240\u6709\u5173\u952E\u64CD\u4F5C\uFF0C\u4FBF\u4E8E\u5BA1\u8BA1\u8FFD\u6EAF\u548C\u95EE\u9898\u6392\u67E5\u3002"),
            createHeading("5.5.1 \u65E5\u5FD7\u8BB0\u5F55\u5185\u5BB9", 3),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5B57\u6BB5", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u8BF4\u660E", 75, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [createCell("\u64CD\u4F5C\u4EBA", 25), createCell("\u6267\u884C\u64CD\u4F5C\u7684\u7528\u6237\u59D3\u540D\u3001\u8D26\u53F7\u3001\u89D2\u8272\u3001\u6240\u5C5E\u5546\u5BB6", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u64CD\u4F5C\u65F6\u95F4", 25), createCell("\u64CD\u4F5C\u53D1\u751F\u7684\u65F6\u95F4", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u64CD\u4F5C\u7C7B\u578B", 25), createCell("\u65B0\u589E/\u7F16\u8F91/\u5220\u9664/\u5BA1\u6838/\u5BFC\u51FA/\u767B\u5F55\u7B49", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u64CD\u4F5C\u6A21\u5757", 25), createCell("\u623F\u6E90\u7BA1\u7406/\u5546\u673A\u7BA1\u7406/\u6743\u9650\u7BA1\u7406\u7B49", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u64CD\u4F5C\u5BF9\u8C61", 25), createCell("\u88AB\u64CD\u4F5C\u7684\u6570\u636E\u7C7B\u578B\u548CID", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u64CD\u4F5C\u5185\u5BB9", 25), createCell("\u5177\u4F53\u7684\u64CD\u4F5C\u52A8\u4F5C\u63CF\u8FF0", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u64CD\u4F5C\u524D\u6570\u636E", 25), createCell("\u64CD\u4F5C\u524D\u7684\u6570\u636E\u5185\u5BB9\uFF08JSON\u683C\u5F0F\uFF09", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u64CD\u4F5C\u540E\u6570\u636E", 25), createCell("\u64CD\u4F5C\u540E\u7684\u6570\u636E\u5185\u5BB9\uFF08JSON\u683C\u5F0F\uFF09", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("IP\u5730\u5740", 25), createCell("\u64CD\u4F5C\u8005\u7684IP\u5730\u5740", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u8BBE\u5907\u4FE1\u606F", 25), createCell("\u64CD\u4F5C\u8005\u7684\u8BBE\u5907\u7C7B\u578B\u3001\u6D4F\u89C8\u5668\u7B49", 75)] })
                ]
            }),

            createHeading("5.5.2 \u65E5\u5FD7\u67E5\u8BE2\u4E0E\u5BFC\u51FA", 3),
            createBulletItem("\u67E5\u8BE2\u6761\u4EF6\uFF1A\u652F\u6301\u6309\u65F6\u95F4\u8303\u56F4\u3001\u64CD\u4F5C\u4EBA\u3001\u64CD\u4F5C\u7C7B\u578B\u3001\u64CD\u4F5C\u6A21\u5757\u7B49\u7B5B\u9009"),
            createBulletItem("\u65E5\u5FD7\u8BE6\u60C5\uFF1A\u70B9\u51FB\u67E5\u770B\u64CD\u4F5C\u524D\u540E\u6570\u636E\u5BF9\u6BD4"),
            createBulletItem("\u65E5\u5FD7\u5BFC\u51FA\uFF1A\u652F\u6301\u5BFC\u51FA\u4E3AExcel\u6587\u4EF6"),
            createBulletItem("\u65E5\u5FD7\u4FDD\u7559\uFF1A\u65E5\u5FD7\u9ED8\u8BA4\u4FDD\u7559\u65F6\u95F4\uFF08\u598290\u5929\uFF09\uFF0C\u8D85\u8FC7\u81EA\u52A8\u5F52\u6863"),

            // ========== 第六章：核心业务流程 ==========
            createHeading("6. \u6838\u5FC3\u4E1A\u52A1\u6D41\u7A0B", 1),

            createHeading("6.1 \u5546\u5BB6\u5165\u9A7B\u6D41\u7A0B", 2),
            new Paragraph({
                children: [new TextRun({ text: "\u6CE8\u518C\u8D26\u53F7 \u2192 \u586B\u5199\u4FE1\u606F \u2192 \u4E0A\u4F20\u8D44\u8D28 \u2192 \u7B7E\u7F72\u534F\u8BAE \u2192 \u7F34\u7EB3\u8D39\u7528 \u2192 \u5E73\u53F0\u5BA1\u6838 \u2192 \u5F00\u901A\u5E97\u94FA", font: fonts, size: 22 })],
                spacing: { before: 80, after: 80 }
            }),

            createHeading("6.2 \u623F\u6E90\u53D1\u5E03\u6D41\u7A0B", 2),
            new Paragraph({
                children: [new TextRun({ text: "\u9009\u62E9\u57CE\u5E02 \u2192 \u641C\u7D22\u697C\u76D8 \u2192 \u9009\u62E9\u697C\u680B/\u5355\u5143/\u697C\u5C42/\u623F\u53F7 \u2192 \u586B\u5199\u623F\u6E90\u4FE1\u606F \u2192 \u6DFB\u52A0\u623F\u95F4 \u2192 \u4E0A\u4F20\u56FE\u7247 \u2192 \u8BBE\u7F6E\u4EF7\u683C\u6807\u7B7E \u2192 \u53D1\u5E03\u4E0A\u7EBF", font: fonts, size: 22 })],
                spacing: { before: 80, after: 80 }
            }),

            createHeading("6.3 \u5546\u673A\u5904\u7406\u6D41\u7A0B", 2),
            new Paragraph({
                children: [new TextRun({ text: "\u5BA2\u6237\u89E6\u8FBE\uFF08\u59D4\u6258/\u9884\u7EA6/400/\u804A\u5929\uFF09 \u2192 \u751F\u6210\u5546\u673A \u2192 \u5206\u914D\u5458\u5DE5 \u2192 \u5458\u5DE5\u8DDF\u8FDB \u2192 \u9884\u7EA6\u770B\u623F \u2192 \u6210\u4EA4\u7B7E\u7EA6", font: fonts, size: 22 })],
                spacing: { before: 80, after: 80 }
            }),

            createHeading("6.4 \u8425\u9500\u63A8\u5E7F\u6D41\u7A0B", 2),
            new Paragraph({
                children: [new TextRun({ text: "\u521B\u5EFA\u63A8\u5E7F\u8BA1\u5212 \u2192 \u9009\u62E9\u623F\u6E90 \u2192 \u8BBE\u7F6E\u51FA\u4EF7/\u7F6E\u9876\u4F4D\u7F6E \u2192 \u8BBE\u7F6E\u9884\u7B97 \u2192 \u4E0A\u7EBF\u63A8\u5E7F \u2192 \u6548\u679C\u5206\u6790", font: fonts, size: 22 })],
                spacing: { before: 80, after: 80 }
            }),

            // ========== 第七章：外部系统集成 ==========
            createHeading("7. \u5916\u90E8\u7CFB\u7EDF\u96C6\u6210", 1),
            createHeading("7.1 \u697C\u76D8\u5B57\u5178\u7CFB\u7EDF", 2),
            createParagraph("\u63A5\u5165\u7B2C\u4E09\u65B9\u697C\u76D8\u5B57\u5178\u7CFB\u7EDF\uFF0C\u63D0\u4F9B\u6807\u51C6\u5316\u7684\u697C\u76D8\u5730\u5740\u6570\u636E\u670D\u52A1\u3002\u623F\u6E90\u53D1\u5E03\u65F6\u901A\u8FC7\u697C\u76D8\u5B57\u5178\u9009\u62E9\u6807\u51C6\u5316\u5730\u5740\u3002"),

            createHeading("7.2 400\u7535\u8BDD\u7CFB\u7EDF", 2),
            createParagraph("\u63A5\u5165400\u7535\u8BDD\u7CFB\u7EDF\uFF0C\u81EA\u52A8\u5F55\u5165\u6765\u7535\u4E3A\u5546\u673A\uFF0C\u5E76\u540C\u6B65\u901A\u8BDD\u5F55\u97F3\u3002400\u7535\u8BDD\u662F\u91CD\u8981\u7684\u5BA2\u6237\u54A8\u8BE2\u6E20\u9053\u3002"),

            createHeading("7.3 IM\u804A\u5929\u670D\u52A1", 2),
            createParagraph("\u63A5\u5165IM\u804A\u5929\u670D\u52A1\uFF0C\u5BA2\u6237\u5728\u7EBF\u54A8\u8BE2\u81EA\u52A8\u751F\u6210\u5546\u673A\uFF0C\u804A\u5929\u8BB0\u5F55\u540C\u6B65\u5173\u8054\u3002\u652F\u6301\u6587\u5B57\u3001\u56FE\u7247\u3001\u8BED\u97F3\u7B49\u591A\u79CD\u6D88\u606F\u7C7B\u578B\u3002"),

            // ========== 第八章：小程序端协同 ==========
            createHeading("8. \u5C0F\u7A0B\u5E8F\u7AEF\u534F\u540C", 1),
            createHeading("8.1 B\u7AEF\u4E0EC\u7AEF\u6570\u636E\u4EA4\u4E92", 2),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 3000, 4500],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u4EA4\u4E92\u7C7B\u578B", 21, { shading: "E8F4FD", bold: true }),
                        createCell("\u6570\u636E\u6D41\u5411", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u8BF4\u660E", 54, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u623F\u6E90\u53D1\u5E03", 21), createCell("B\u7AEF \u2192 C\u7AEF", 25),
                        createCell("B\u7AEF\u53D1\u5E03\u623F\u6E90\u540E\uFF0C\u6570\u636E\u540C\u6B65\u81F3C\u7AEF\u5C55\u793A", 54)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u59D4\u6258\u63D0\u4EA4", 21), createCell("C\u7AEF \u2192 B\u7AEF", 25),
                        createCell("C\u7AEF\u63D0\u4EA4\u59D4\u6258\uFF0C\u751F\u6210\u5546\u673A\u63A8\u9001\u81F3B\u7AEF", 54)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u9884\u7EA6\u770B\u623F", 21), createCell("C\u7AEF \u2192 B\u7AEF", 25),
                        createCell("C\u7AEF\u9884\u7EA6\u770B\u623F\uFF0CB\u7AEF\u5458\u5DE5\u63A5\u6536\u5E76\u786E\u8BA4", 54)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("400\u7535\u8BDD", 21), createCell("400\u7CFB\u7EDF \u2192 B\u7AEF", 25),
                        createCell("\u6765\u7535\u81EA\u52A8\u5F55\u5165\u5546\u673A\uFF0C\u540C\u6B65\u901A\u8BDD\u8BB0\u5F55", 54)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5728\u7EBF\u804A\u5929", 21), createCell("IM\u670D\u52A1 \u2192 B\u7AEF", 25),
                        createCell("\u804A\u5929\u81EA\u52A8\u751F\u6210\u5546\u673A\uFF0C\u540C\u6B65\u804A\u5929\u8BB0\u5F55", 54)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u7ADE\u4EF7\u6392\u540D", 21), createCell("B\u7AEF\u51FA\u4EF7 \u2192 C\u7AEF\u6392\u5E8F", 25),
                        createCell("B\u7AEF\u51FA\u4EF7\u5F71\u54CDC\u7AEF\u623F\u6E90\u6392\u5E8F\u5C55\u793A", 54)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u7F6E\u9876\u5C55\u793A", 21), createCell("B\u7AEF\u8D2D\u4E70 \u2192 C\u7AEF\u5C55\u793A", 25),
                        createCell("B\u7AEF\u8D2D\u4E70\u7F6E\u9876\u670D\u52A1\uFF0CC\u7AEF\u5728\u5206\u7C7B\u5217\u8868\u7F6E\u9876\u5C55\u793A", 54)
                    ]})
                ]
            }),

            // 文档结束
            new Paragraph({ children: [new PageBreak()] }),
            new Paragraph({
                children: [new TextRun({ text: "\u2014 \u6587\u6863\u7ED3\u675F \u2014", font: fonts, size: 24 })],
                alignment: AlignmentType.CENTER, spacing: { before: 200, after: 200 }
            })
        ]
    }]
});

Packer.toBuffer(doc).then(buffer => {
    fs.writeFileSync('f:\\xiangdidi\\公寓管理系统产品框架设计V1.2.docx', buffer);
    console.log('文档已生成：公寓管理系统产品框架设计V1.2.docx');
}).catch(err => {
    console.error('生成失败：', err);
});
