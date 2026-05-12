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
                children: [new TextRun({ text: "\u7248\u672C V1.0", font: fonts, size: 28 })],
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
            createParagraph("   4.2 \u5458\u5DE5\u7BA1\u7406\u4E0E\u6743\u9650", { spacing: { before: 60, after: 60 } }),
            createParagraph("   4.3 \u623F\u6E90\u8D44\u6E90\u7BA1\u7406", { spacing: { before: 60, after: 60 } }),
            createParagraph("   4.4 \u5BA2\u6237\u4E0E\u59D4\u6258\u7BA1\u7406", { spacing: { before: 60, after: 60 } }),
            createParagraph("   4.5 \u8425\u9500\u63A8\u5E7F\uFF08\u7ADE\u4EF7\u6392\u540D\uFF09", { spacing: { before: 60, after: 60 } }),
            createParagraph("   4.6 \u5E73\u53F0\u8FD0\u8425\u652F\u6491", { spacing: { before: 60, after: 60 } }),
            createParagraph("5. \u6743\u9650\u4F53\u7CFB\u8BBE\u8BA1", { spacing: { before: 80, after: 80 } }),
            createParagraph("6. \u6838\u5FC3\u4E1A\u52A1\u6D41\u7A0B", { spacing: { before: 80, after: 80 } }),
            createParagraph("7. \u5916\u90E8\u7CFB\u7EDF\u96C6\u6210", { spacing: { before: 80, after: 80 } }),
            createParagraph("8. \u5C0F\u7A0B\u5E8F\u7AEF\u534F\u540C", { spacing: { before: 80, after: 80 } }),
            new Paragraph({ children: [new PageBreak()] }),

            // ========== 第一章：产品概述 ==========
            createHeading("1. \u4EA7\u54C1\u6982\u8FF0", 1),
            createParagraph("\u516C\u5BD3\u7BA1\u7406\u7CFB\u7EDF\u662F\u4E00\u6B3E\u9762\u5411\u516C\u5BD3\u8FD0\u8425\u5546\u7684B\u7AEF\u7BA1\u7406\u5E73\u53F0\uFF0C\u65E8\u5728\u63D0\u4F9B\u5B8C\u6574\u7684\u623F\u6E90\u7BA1\u7406\u3001\u5BA2\u6237\u7BA1\u7406\u3001\u8425\u9500\u63A8\u5E7F\u7B49\u6838\u5FC3\u529F\u80FD\uFF0C\u652F\u6301\u591A\u5546\u5BB6\u5165\u9A7B\u6A21\u5F0F\uFF0C\u4E3A\u516C\u5BD3\u8FD0\u8425\u5546\u63D0\u4F9B\u6570\u5B57\u5316\u8FD0\u8425\u7BA1\u7406\u80FD\u529B\u3002"),
            createParagraph("\u7CFB\u7EDF\u4E0EC\u7AEF\u5C0F\u7A0B\u5E8F\u6DF1\u5EA6\u6574\u5408\uFF0C\u5546\u5BB6\u901A\u8FC7B\u7AEF\u5E73\u53F0\u53D1\u5E03\u548C\u7BA1\u7406\u623F\u6E90\u3001\u8BBE\u7F6E\u8425\u9500\u7B56\u7565\uFF0CC\u7AEF\u7528\u6237\u901A\u8FC7\u5C0F\u7A0B\u5E8F\u6D4F\u89C8\u623F\u6E90\u3001\u63D0\u4EA4\u59D4\u6258\u3001\u9884\u7EA6\u770B\u623F\uFF0C\u5B9E\u73B0B\u7AEF\u4E0EC\u7AEF\u7684\u5B8C\u6574\u4E1A\u52A1\u95ED\u73AF\u3002"),
            createParagraph("\u7CFB\u7EDF\u96C6\u6210\u7B2C\u4E09\u65B9\u697C\u76D8\u5B57\u5178\u7CFB\u7EDF\uFF0C\u63D0\u4F9B\u6807\u51C6\u5316\u7684\u697C\u76D8\u3001\u5C0F\u533A\u3001\u697C\u680B\u3001\u5355\u5143\u3001\u697C\u5C42\u3001\u623F\u53F7\u7B49\u5730\u5740\u4FE1\u606F\uFF0C\u786E\u4FDD\u623F\u6E90\u5730\u5740\u4FE1\u606F\u7684\u51C6\u786E\u6027\u548C\u4E00\u81F4\u6027\u3002"),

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
                    new TextRun({ text: "\u5E2E\u52A9\u516C\u5BD3\u8FD0\u8425\u5546\u5B9E\u73B0\u623F\u6E90\u6570\u5B57\u5316\u7BA1\u7406\u3001\u63D0\u5347\u83B7\u5BA2\u6548\u7387\u3001\u4F18\u5316\u8425\u9500\u6295\u5165", font: fonts, size: 22 })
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
                        createCell("\u5E73\u53F0\u8FD0\u8425\u65B9\uFF0C\u8D1F\u8D23\u5546\u5BB6\u5165\u9A7B\u5BA1\u6838\u3001\u5E73\u53F0\u89C4\u5219\u5236\u5B9A\u3001\u5E73\u53F0\u6570\u636E\u76D1\u63A7", 75)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5546\u5BB6\u7BA1\u7406\u5458", 25),
                        createCell("\u516C\u5BD3\u8FD0\u8425\u5546\u8001\u677F\uFF0C\u8D1F\u8D23\u5E97\u94FA\u8BBE\u7F6E\u3001\u5458\u5DE5\u7BA1\u7406\u3001\u8D22\u52A1\u7ED3\u7B97", 75)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5546\u5BB6\u5458\u5DE5", 25),
                        createCell("\u95E8\u5E97\u7ECF\u7EAA\u4EBA\uFF0C\u8D1F\u8D23\u623F\u6E90\u7EF4\u62A4\u3001\u5BA2\u6237\u8DDF\u8FDB\u3001\u9884\u7EA6\u5E26\u770B", 75)
                    ]})
                ]
            }),

            // ========== 第三章：系统整体架构 ==========
            createHeading("3. \u7CFB\u7EDF\u6574\u4F53\u67B6\u6784", 1),
            createHeading("3.1 \u7CFB\u7EDF\u67B6\u6784\u56FE", 2),
            createParagraph("\u7CFB\u7EDF\u91C7\u7528\u524D\u540E\u7AEF\u5206\u79BB\u67B6\u6784\uFF0C\u4E3B\u8981\u5305\u542B\u4EE5\u4E0B\u5C42\u6B21\uFF1A"),
            createBulletItem("\u63A5\u5165\u5C42\uFF1AC\u7AEF\u5C0F\u7A0B\u5E8F + B\u7AEFWeb\u7BA1\u7406\u540E\u53F0"),
            createBulletItem("\u5E94\u7528\u5C42\uFF1A\u5546\u5BB6\u670D\u52A1\u3001\u623F\u6E90\u670D\u52A1\u3001\u5BA2\u6237\u670D\u52A1\u3001\u8425\u9500\u670D\u52A1\u3001\u6743\u9650\u670D\u52A1"),
            createBulletItem("\u652F\u6491\u5C42\uFF1A\u7528\u6237\u8BA4\u8BC1\u3001\u6570\u636E\u5B58\u50A8\u3001\u6D88\u606F\u901A\u77E5\u3001\u652F\u4ED8\u7ED3\u7B97"),
            createBulletItem("\u57FA\u7840\u5C42\uFF1A\u4E91\u670D\u52A1\u5668\u3001\u6570\u636E\u5E93\u3001\u7F13\u5B58\u3001\u6587\u4EF6\u5B58\u50A8"),
            createBulletItem("\u5916\u90E8\u96C6\u6210\uFF1A\u7B2C\u4E09\u65B9\u697C\u76D8\u5B57\u5178\u7CFB\u7EDF\uFF08\u63D0\u4F9B\u6807\u51C6\u5316\u697C\u76D8\u5730\u5740\u6570\u636E\uFF09"),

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
                        createCell("\u5458\u5DE5\u7BA1\u7406", 17), createCell("\u5458\u5DE5\u8D26\u53F7\u4E0E\u6743\u9650", 25),
                        createCell("\u5458\u5DE5\u521B\u5EFA\u3001\u89D2\u8272\u5206\u914D\u3001\u6743\u9650\u914D\u7F6E\u3001\u64CD\u4F5C\u65E5\u5FD7", 58)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u8D44\u6E90\u7BA1\u7406", 17), createCell("\u623F\u6E90\u7BA1\u7406", 25),
                        createCell("\u623F\u6E90\u53D1\u5E03\u3001\u7F16\u8F91\u3001\u4E0A\u4E0B\u67B6\u3001\u6807\u7B7E\u7BA1\u7406\u3001\u623F\u578B\u7BA1\u7406", 58)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5BA2\u6237\u7BA1\u7406", 17), createCell("\u5BA2\u6237\u4E0E\u59D4\u6258", 25),
                        createCell("\u59D4\u6258\u5F55\u5165\u3001\u59D4\u6258\u8DDF\u8FDB\u3001\u5BA2\u6237\u6C60\u5206\u914D\u3001\u610F\u5411\u7BA1\u7406", 58)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u8425\u9500\u7BA1\u7406", 17), createCell("\u7F6E\u9876\u63A8\u5E7F", 25),
                        createCell("\u7ADE\u4EF7\u6392\u540D\u3001\u63A8\u5E7F\u9884\u7B97\u3001\u51FA\u4EF7\u89C4\u5219\u3001\u63A8\u5E7F\u6548\u679C\u7EDF\u8BA1", 58)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5E73\u53F0\u7BA1\u7406", 17), createCell("\u5E73\u53F0\u8FD0\u8425\u652F\u6491", 25),
                        createCell("Banner\u7BA1\u7406\u3001\u5206\u7C7B\u7BA1\u7406\u3001\u6807\u7B7E\u7BA1\u7406\u3001\u533A\u57DF\u7BA1\u7406", 58)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5916\u90E8\u96C6\u6210", 17), createCell("\u697C\u76D8\u5B57\u5178\u7CFB\u7EDF", 25),
                        createCell("\u63A5\u5165\u7B2C\u4E09\u65B9\u697C\u76D8\u5B57\u5178\uFF0C\u63D0\u4F9B\u6807\u51C6\u5316\u5730\u5740\u9009\u62E9", 58)
                    ]})
                ]
            }),

            createHeading("3.3 B\u7AEFWeb\u7AEF\u529F\u80FD\u83DC\u5355\u7ED3\u6784", 2),

            createHeading("3.3.1 \u5E73\u53F0\u7BA1\u7406\u7AEF\uFF08\u5E73\u53F0\u7BA1\u7406\u5458\uFF09", 3),
            createBulletItem("\u5DE5\u4F5C\u53F0\uFF1A\u6570\u636E\u6982\u89C8\u3001\u5165\u9A7B\u7EDF\u8BA1\u3001\u8FD0\u8425\u6570\u636E"),
            createBulletItem("\u5546\u5BB6\u7BA1\u7406\uFF1A\u5546\u5BB6\u5217\u8868\u3001\u5165\u9A7B\u5BA1\u6838\u3001\u5546\u5BB6\u8BE6\u60C5"),
            createBulletItem("\u5185\u5BB9\u7BA1\u7406\uFF1ABanner\u7BA1\u7406\u3001\u5206\u7C7B\u7BA1\u7406\u3001\u6807\u7B7E\u5E93"),
            createBulletItem("\u7CFB\u7EDF\u8BBE\u7F6E\uFF1A\u533A\u57DF\u7BA1\u7406\u3001\u57FA\u7840\u914D\u7F6E"),

            createHeading("3.3.2 \u5546\u5BB6\u7BA1\u7406\u7AEF\uFF08\u5546\u5BB6\u7BA1\u7406\u5458\uFF09", 3),
            createBulletItem("\u5DE5\u4F5C\u53F0\uFF1A\u623F\u6E90\u7EDF\u8BA1\u3001\u59D4\u6258\u7EDF\u8BA1\u3001\u63A8\u5E7F\u6D88\u8017"),
            createBulletItem("\u5E97\u94FA\u7BA1\u7406\uFF1A\u5E97\u94FA\u8BBE\u7F6E\u3001\u5458\u5DE5\u7BA1\u7406\u3001\u89D2\u8272\u6743\u9650"),
            createBulletItem("\u623F\u6E90\u7BA1\u7406\uFF1A\u623F\u6E90\u5217\u8868\u3001\u53D1\u5E03\u623F\u6E90\u3001\u6279\u91CF\u5BFC\u5165"),
            createBulletItem("\u5BA2\u6237\u7BA1\u7406\uFF1A\u59D4\u6258\u5217\u8868\u3001\u5BA2\u6237\u6C60\u3001\u6211\u7684\u5BA2\u6237"),
            createBulletItem("\u8425\u9500\u4E2D\u5FC3\uFF1A\u7F6E\u9876\u63A8\u5E7F\u3001\u63A8\u5E7F\u8BB0\u5F55\u3001\u8D39\u7528\u8D26\u5355"),
            createBulletItem("\u6570\u636E\u4E2D\u5FC3\uFF1A\u6570\u636E\u770B\u677F\u3001\u8F6C\u5316\u6F0F\u6597"),

            createHeading("3.3.3 \u5546\u5BB6\u5458\u5DE5\u7AEF\uFF08\u5546\u5BB6\u5458\u5DE5\uFF09", 3),
            createBulletItem("\u5DE5\u4F5C\u53F0\uFF1A\u4ECA\u65E5\u4EFB\u52A1\u3001\u5F85\u8DDF\u8FDB\u5BA2\u6237"),
            createBulletItem("\u623F\u6E90\u7BA1\u7406\uFF1A\u6211\u7684\u623F\u6E90\u3001\u7EF4\u62A4\u8DDF\u8FDB"),
            createBulletItem("\u5BA2\u6237\u7BA1\u7406\uFF1A\u6211\u7684\u5BA2\u6237\u3001\u5F85\u8DDF\u8FDB\u3001\u5DF2\u6210\u4EA4"),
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

            createHeading("4.1.2 \u5546\u5BB6\u4FE1\u606F\u7BA1\u7406", 3),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5B57\u6BB5", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u8BF4\u660E", 75, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [createCell("\u5546\u5BB6\u540D\u79F0", 25), createCell("\u516C\u5BD3\u54C1\u724C\u540D\u79F0\uFF0C\u5C55\u793A\u7ED9C\u7AEF\u7528\u6237", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u5546\u5BB6Logo", 25), createCell("\u54C1\u724C\u6807\u8BC6\uFF0C\u5EFA\u8BAE\u5C3A\u5BF8200x200", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u8054\u7CFB\u7535\u8BDD", 25), createCell("\u5546\u5BB6\u5BA2\u670D\u7535\u8BDD\uFF0C\u7528\u4E8EC\u7AEF\u54A8\u8BE2\u5C55\u793A", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u6240\u5728\u57CE\u5E02", 25), createCell("\u5546\u5BB6\u4E3B\u8981\u8FD0\u8425\u57CE\u5E02\uFF0C\u5F71\u54CD\u533A\u57DF\u5C55\u793A", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u5546\u5BB6\u7B80\u4ECB", 25), createCell("\u54C1\u724C\u4ECB\u7ECD\uFF0C\u5C55\u793A\u7ED9C\u7AEF\u7528\u6237\uFF0C\u9650\u5236200\u5B57", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u8425\u4E1A\u6267\u7167", 25), createCell("\u4E0A\u4F20\u8425\u4E1A\u6267\u7167\u56FE\u7247\uFF0C\u7528\u4E8E\u8D44\u8D28\u5BA1\u6838", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u8FD0\u8425\u95E8\u5E97\u6570", 25), createCell("\u5546\u5BB6\u5F53\u524D\u8FD0\u8425\u7684\u95E8\u5E97/\u697C\u76D8\u6570\u91CF", 75)] })
                ]
            }),

            // --- 4.2 员工管理与权限 ---
            createHeading("4.2 \u5458\u5DE5\u7BA1\u7406\u4E0E\u6743\u9650\u6A21\u5757", 2),
            createHeading("4.2.1 \u5458\u5DE5\u7BA1\u7406", 3),
            createParagraph("\u5546\u5BB6\u7BA1\u7406\u5458\u53EF\u521B\u5EFA\u5458\u5DE5\u8D26\u53F7\uFF0C\u5206\u914D\u76F8\u5E94\u6743\u9650\uFF1A"),
            createBulletItem("\u5458\u5DE5\u8D26\u53F7\u521B\u5EFA\uFF1A\u624B\u673A\u53F7\u3001\u59D3\u540D\u3001\u521D\u59CB\u5BC6\u7801"),
            createBulletItem("\u89D2\u8272\u5206\u914D\uFF1A\u4E3A\u5458\u5DE5\u5206\u914D\u9884\u8BBE\u89D2\u8272\uFF08\u5982\uFF1A\u5E97\u957F\u3001\u7ECF\u7EAA\u4EBA\u3001\u5BA2\u670D\uFF09"),
            createBulletItem("\u72B6\u6001\u7BA1\u7406\uFF1A\u542F\u7528/\u7981\u7528\u5458\u5DE5\u8D26\u53F7\uFF0C\u7981\u7528\u540E\u65E0\u6CD5\u767B\u5F55"),
            createBulletItem("\u64CD\u4F5C\u65E5\u5FD7\uFF1A\u8BB0\u5F55\u5458\u5DE5\u5173\u952E\u64CD\u4F5C\uFF0C\u4FBF\u4E8E\u5BA1\u8BA1\u8FFD\u6EAF"),

            createHeading("4.2.2 \u89D2\u8272\u4E0E\u6743\u9650\u8BBE\u8BA1", 3),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2000, 2500, 5500],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u89D2\u8272", 17, { shading: "E8F4FD", bold: true }),
                        createCell("\u6743\u9650\u8303\u56F4", 21, { shading: "E8F4FD", bold: true }),
                        createCell("\u6743\u9650\u8BF4\u660E", 62, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5546\u5BB6\u7BA1\u7406\u5458", 17), createCell("\u5168\u90E8\u529F\u80FD", 21),
                        createCell("\u5E97\u94FA\u8BBE\u7F6E\u3001\u5458\u5DE5\u7BA1\u7406\u3001\u6743\u9650\u914D\u7F6E\u3001\u8D22\u52A1\u67E5\u770B\u3001\u5168\u91CF\u6570\u636E", 62)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5E97\u957F/\u4E3B\u7BA1", 17), createCell("\u672C\u5E97\u7BA1\u7406", 21),
                        createCell("\u672C\u5E97\u623F\u6E90\u7BA1\u7406\u3001\u672C\u5E97\u5458\u5DE5\u7BA1\u7406\u3001\u672C\u5E97\u5BA2\u6237\u7BA1\u7406", 62)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u7ECF\u7EAA\u4EBA", 17), createCell("\u4E2A\u4EBA\u4E1A\u52A1", 21),
                        createCell("\u4E2A\u4EBA\u8D1F\u8D23\u623F\u6E90\u7EF4\u62A4\u3001\u4E2A\u4EBA\u5BA2\u6237\u8DDF\u8FDB\u3001\u53C2\u4E0E\u8425\u9500\u63A8\u5E7F", 62)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5BA2\u670D", 17), createCell("\u5BA2\u6237\u670D\u52A1", 21),
                        createCell("\u67E5\u770B\u623F\u6E90\u3001\u63A5\u5F85\u54A8\u8BE2\u3001\u9884\u7EA6\u7BA1\u7406", 62)
                    ]})
                ]
            }),

            createHeading("4.2.3 \u6743\u9650\u70B9\u8BBE\u8BA1", 3),
            createParagraph("\u6743\u9650\u91C7\u7528\u529F\u80FD\u70B9\u63A7\u5236\uFF0C\u5546\u5BB6\u7BA1\u7406\u5458\u53EF\u81EA\u5B9A\u4E49\u914D\u7F6E\uFF1A"),
            createBulletItem("\u623F\u6E90\u7BA1\u7406\uFF1A\u67E5\u770B\u3001\u65B0\u589E\u3001\u7F16\u8F91\u3001\u5220\u9664\u3001\u4E0A\u4E0B\u67B6\u3001\u6279\u91CF\u64CD\u4F5C"),
            createBulletItem("\u5BA2\u6237\u7BA1\u7406\uFF1A\u67E5\u770B\u3001\u5206\u914D\u3001\u8DDF\u8FDB\u3001\u5F55\u5165\u3001\u5BFC\u51FA"),
            createBulletItem("\u8425\u9500\u7BA1\u7406\uFF1A\u67E5\u770B\u3001\u521B\u5EFA\u63A8\u5E7F\u3001\u8C03\u6574\u9884\u7B97"),
            createBulletItem("\u6570\u636E\u7EDF\u8BA1\uFF1A\u67E5\u770B\u4E2A\u4EBA\u6570\u636E\u3001\u67E5\u770B\u672C\u5E97\u6570\u636E\u3001\u67E5\u770B\u5168\u5E97\u6570\u636E"),
            createBulletItem("\u5458\u5DE5\u7BA1\u7406\uFF1A\u67E5\u770B\u3001\u65B0\u589E\u3001\u7F16\u8F91\u3001\u5220\u9664\uFF08\u7BA1\u7406\u5458\u4E13\u5C5E\uFF09"),

            // --- 4.3 房源资源管理 ---
            createHeading("4.3 \u623F\u6E90\u8D44\u6E90\u7BA1\u7406\u6A21\u5757", 2),
            createHeading("4.3.1 \u623F\u6E90\u53D1\u5E03\u6D41\u7A0B\uFF08\u5173\u8054\u697C\u76D8\u5B57\u5178\uFF09", 3),
            createParagraph("\u623F\u6E90\u53D1\u5E03\u65F6\uFF0C\u5730\u5740\u4FE1\u606F\u901A\u8FC7\u63A5\u5165\u7B2C\u4E09\u65B9\u697C\u76D8\u5B57\u5178\u7CFB\u7EDF\u8FDB\u884C\u6807\u51C6\u5316\u9009\u62E9\uFF0C\u786E\u4FDD\u5730\u5740\u51C6\u786E\u6027\u3002\u5177\u4F53\u6D41\u7A0B\u5982\u4E0B\uFF1A"),
            createBulletItem("\u7B2C\u4E00\u6B65\uFF1A\u9009\u62E9\u57CE\u5E02\uFF08\u7701/\u5E02/\u533A\uFF09"),
            createBulletItem("\u7B2C\u4E8C\u6B65\uFF1A\u641C\u7D22\u5E76\u9009\u62E9\u697C\u76D8/\u5C0F\u533A\uFF08\u652F\u6301\u5173\u952E\u8BCD\u641C\u7D22\uFF09"),
            createBulletItem("\u7B2C\u4E09\u6B65\uFF1A\u9009\u62E9\u697C\u680B\u2192\u5355\u5143\u2192\u697C\u5C42\u2192\u623F\u53F7\uFF08\u7EA7\u8054\u9009\u62E9\uFF09"),
            createBulletItem("\u7B2C\u56DB\u6B65\uFF1A\u7CFB\u7EDF\u81EA\u52A8\u56DE\u586B\u5730\u5740\u3001\u5750\u6807\u3001\u9762\u79EF\u3001\u6237\u578B\u7B49\u57FA\u7840\u4FE1\u606F"),
            createBulletItem("\u7B2C\u4E94\u6B65\uFF1A\u8865\u5145\u623F\u6E90\u4FE1\u606F\uFF08\u79DF\u91D1\u3001\u88C5\u4FEE\u3001\u914D\u5957\u8BBE\u65BD\u3001\u56FE\u7247\u7B49\uFF09"),
            createBulletItem("\u7B2C\u516D\u6B65\uFF1A\u8BBE\u7F6E\u4EF7\u683C\u3001\u6807\u7B7E\uFF0C\u53D1\u5E03\u4E0A\u7EBF"),

            createHeading("4.3.2 \u623F\u6E90\u57FA\u672C\u4FE1\u606F", 3),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5B57\u6BB5", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u8BF4\u660E", 75, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [createCell("\u623F\u6E90\u6807\u9898", 25), createCell("\u7B80\u6D01\u6709\u5438\u5F15\u529B\u7684\u623F\u6E90\u540D\u79F0\uFF0C\u5EFA\u8BAE\u5305\u542B\u6838\u5FC3\u5356\u70B9", 75)] }),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5173\u8054\u697C\u76D8\u5730\u5740", 25),
                        createCell("\u901A\u8FC7\u697C\u76D8\u5B57\u5178\u9009\u62E9\uFF1A\u57CE\u5E02\u2192\u697C\u76D8\u2192\u697C\u680B\u2192\u5355\u5143\u2192\u697C\u5C42\u2192\u623F\u53F7", 75)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u623F\u6E90\u7C7B\u578B", 25), createCell("\u6574\u79DF/\u5408\u79DF/\u77ED\u79DF", 75)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u623F\u578B", 25), createCell("X\u5BA4X\u5385X\u536B\uFF0C\u5982\"3\u5BA42\u53852\u536B\"\uFF08\u697C\u76D8\u5B57\u5178\u81EA\u52A8\u56DE\u586B\uFF0C\u53EF\u4FEE\u6539\uFF09", 75)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u9762\u79EF", 25), createCell("\u5EFA\u7B51\u9762\u79EF\uFF08\u5E73\u65B9\u7C73\uFF09\uFF08\u697C\u76D8\u5B57\u5178\u81EA\u52A8\u56DE\u586B\uFF0C\u53EF\u4FEE\u6539\uFF09", 75)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u671D\u5411", 25), createCell("\u4E1C/\u5357/\u897F/\u5317/\u4E1C\u5357/\u897F\u5357/\u4E1C\u5317/\u897F\u5317\uFF08\u697C\u76D8\u5B57\u5178\u81EA\u52A8\u56DE\u586B\uFF0C\u53EF\u4FEE\u6539\uFF09", 75)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u88C5\u4FEE\u60C5\u51B5", 25), createCell("\u6BDB\u576F/\u7B80\u88C5/\u7CBE\u88C5/\u8C6A\u534E\u88C5\u4FEE", 75)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u79DF\u91D1", 25), createCell("\u6708\u79DF\u91D1\u4EF7\u683C\uFF08\u5143/\u6708\uFF09\uFF0C\u652F\u6301\u9762\u8BAE", 75)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u4ED8\u6B3E\u65B9\u5F0F", 25), createCell("\u62BC\u4E00\u4ED8\u4E00/\u62BC\u4E00\u4ED8\u4E09/\u534A\u5E74\u4ED8/\u5E74\u4ED8", 75)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u914D\u5957\u8BBE\u65BD", 25), createCell("\u7A7A\u8C03\u3001\u6D17\u8863\u673A\u3001\u51B0\u7BB1\u3001\u70ED\u6C34\u5668\u3001\u5E8A\u3001\u8863\u67DC\u3001\u5BBD\u5E26\u7B49", 75)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u7279\u8272\u6807\u7B7E", 25), createCell("\u8FD1\u5730\u94C1\u3001\u7CBE\u88C5\u4FEE\u3001\u62BC\u4E00\u4ED8\u4E00\u3001\u72EC\u7ACB\u536B\u751F\u95F4\u7B49", 75)
                    ]})
                ]
            }),

            createHeading("4.3.3 \u623F\u6E90\u56FE\u7247\u7BA1\u7406", 3),
            createParagraph("\u623F\u6E90\u56FE\u7247\u662F\u5F71\u54CDC\u7AEF\u8F6C\u5316\u7684\u91CD\u8981\u56E0\u7D20\uFF1A"),
            createBulletItem("\u56FE\u7247\u8981\u6C42\uFF1A\u5EFA\u8BAE\u4E0A\u4F206-15\u5F20\uFF0C\u5305\u542B\u5BA2\u5385\u3001\u5367\u5BA4\u3001\u53A8\u623F\u3001\u536B\u751F\u95F4\u3001\u9633\u53F0\u7B49"),
            createBulletItem("\u5C01\u9762\u56FE\uFF1A\u7B2C\u4E00\u5F20\u56FE\u7247\u4E3A\u5C01\u9762\u56FE\uFF0C\u5728\u5217\u8868\u9875\u5C55\u793A"),
            createBulletItem("\u56FE\u7247\u6392\u5E8F\uFF1A\u652F\u6301\u62D6\u62FD\u8C03\u6574\u56FE\u7247\u987A\u5E8F"),
            createBulletItem("\u56FE\u7247\u6C34\u5370\uFF1A\u53EF\u914D\u7F6E\u81EA\u52A8\u6DFB\u52A0\u6C34\u5370\uFF0C\u9632\u6B62\u76D7\u7528"),
            createBulletItem("\u56FE\u7247\u5408\u89C4\uFF1A\u652F\u6301\u56FE\u7247\u5BA1\u6838\uFF0C\u8FDD\u89C4\u56FE\u7247\u81EA\u52A8\u4E0B\u67B6\u63D0\u9192"),

            createHeading("4.3.4 \u623F\u6E90\u72B6\u6001\u7BA1\u7406", 3),
            new Paragraph({
                children: [
                    new TextRun({ text: "\u8349\u7A3F", font: fonts, size: 22, bold: true }),
                    new TextRun({ text: "\uFF1A\u7F16\u8F91\u4E2D\uFF0C\u672A\u5BF9\u5916\u5C55\u793A", font: fonts, size: 22 })
                ], spacing: { before: 60, after: 40 }
            }),
            new Paragraph({
                children: [
                    new TextRun({ text: "\u5F85\u53D1\u5E03", font: fonts, size: 22, bold: true }),
                    new TextRun({ text: "\uFF1A\u4FE1\u606F\u5B8C\u5584\uFF0C\u7B49\u5F85\u5BA1\u6838\u6216\u5B9A\u65F6\u53D1\u5E03", font: fonts, size: 22 })
                ], spacing: { before: 40, after: 40 }
            }),
            new Paragraph({
                children: [
                    new TextRun({ text: "\u4E0A\u67B6\u4E2D", font: fonts, size: 22, bold: true }),
                    new TextRun({ text: "\uFF1A\u6B63\u5E38\u5BF9\u5916\u5C55\u793A\uFF0C\u53EF\u88ABC\u7AEF\u7528\u6237\u641C\u7D22\u548C\u6D4F\u89C8", font: fonts, size: 22 })
                ], spacing: { before: 40, after: 40 }
            }),
            new Paragraph({
                children: [
                    new TextRun({ text: "\u5DF2\u51FA\u79DF", font: fonts, size: 22, bold: true }),
                    new TextRun({ text: "\uFF1A\u5DF2\u6210\u4EA4\uFF0C\u4E0D\u5BF9\u5916\u5C55\u793A", font: fonts, size: 22 })
                ], spacing: { before: 40, after: 40 }
            }),
            new Paragraph({
                children: [
                    new TextRun({ text: "\u5DF2\u4E0B\u67B6", font: fonts, size: 22, bold: true }),
                    new TextRun({ text: "\uFF1A\u624B\u52A8\u4E0B\u67B6\uFF0C\u4E0D\u5BF9\u5916\u5C55\u793A\uFF0C\u53EF\u91CD\u65B0\u4E0A\u67B6", font: fonts, size: 22 })
                ], spacing: { before: 40, after: 60 }
            }),

            createHeading("4.3.5 \u623F\u578B\u7BA1\u7406", 3),
            createParagraph("\u652F\u6301\u5546\u5BB6\u5B9A\u4E49\u6807\u51C6\u623F\u578B\u6A21\u677F\uFF0C\u4FBF\u4E8E\u6279\u91CF\u521B\u5EFA\u623F\u6E90\uFF1A"),
            createBulletItem("\u623F\u578B\u6A21\u677F\uFF1A\u5546\u5BB6\u53EF\u9884\u8BBE\u5E38\u7528\u623F\u578B\uFF08X\u5BA4X\u5385X\u536B\uFF09"),
            createBulletItem("\u6279\u91CF\u53D1\u5E03\uFF1A\u57FA\u4E8E\u623F\u578B\u6A21\u677F\u5FEB\u901F\u521B\u5EFA\u591A\u5957\u623F\u6E90"),
            createBulletItem("\u623F\u578B\u7EDF\u8BA1\uFF1A\u67E5\u770B\u5404\u623F\u578B\u7684\u623F\u6E90\u6570\u91CF\u548C\u51FA\u79DF\u7387"),

            // --- 4.4 客户与委托管理 ---
            createHeading("4.4 \u5BA2\u6237\u4E0E\u59D4\u6258\u7BA1\u7406\u6A21\u5757", 2),
            createHeading("4.4.1 \u59D4\u6258\u6765\u6E90", 3),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u6765\u6E90", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u8BF4\u660E", 75, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [createCell("C\u7AEF\u5C0F\u7A0B\u5E8F\u63D0\u4EA4", 25), createCell("C\u7AEF\u7528\u6237\u5728\u623F\u6E90\u8BE6\u60C5\u9875\u63D0\u4EA4\u59D4\u6258\uFF0C\u7CFB\u7EDF\u81EA\u52A8\u5206\u914D\u7ED9\u5546\u5BB6", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u5458\u5DE5\u624B\u52A8\u5F55\u5165", 25), createCell("\u5458\u5DE5\u901A\u8FC7\u7535\u8BDD\u3001\u5FAE\u4FE1\u7B49\u65B9\u5F0F\u83B7\u5BA2\u540E\u624B\u52A8\u5F55\u5165\u7CFB\u7EDF", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u5E73\u53F0\u5BFC\u5165", 25), createCell("\u5E73\u53F0\u65B9\u7EDF\u4E00\u6536\u96C6\u7684\u59D4\u6258\u6570\u636E\uFF0C\u6309\u89C4\u5219\u5206\u914D\u7ED9\u5546\u5BB6", 75)] })
                ]
            }),

            createHeading("4.4.2 \u59D4\u6258\u4FE1\u606F\u7BA1\u7406", 3),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5B57\u6BB5", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u8BF4\u660E", 75, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [createCell("\u5BA2\u6237\u59D3\u540D", 25), createCell("\u5BA2\u6237\u59D3\u540D\uFF08\u8131\u654F\u5B58\u50A8\uFF09", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u8054\u7CFB\u7535\u8BDD", 25), createCell("\u5BA2\u6237\u624B\u673A\u53F7\uFF08\u8131\u654F\u5B58\u50A8\uFF09", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u610F\u5411\u533A\u57DF", 25), createCell("\u5BA2\u6237\u671F\u671B\u7684\u79DF\u623F\u533A\u57DF", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u610F\u5411\u623F\u578B", 25), createCell("\u5BA2\u6237\u671F\u671B\u7684\u623F\u578B\uFF0C\u5982\"2\u5BA4\"", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u79DF\u91D1\u9884\u7B97", 25), createCell("\u5BA2\u6237\u7684\u9884\u7B97\u8303\u56F4", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u5165\u4F4F\u65F6\u95F4", 25), createCell("\u8BA1\u5212\u5165\u4F4F\u65F6\u95F4", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u59D4\u6258\u72B6\u6001", 25), createCell("\u5F85\u8DDF\u8FDB/\u8DDF\u8FDB\u4E2D/\u5DF2\u6210\u4EA4/\u5DF2\u5931\u6548", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u6765\u6E90\u6E20\u9053", 25), createCell("\u5C0F\u7A0B\u5E8F/\u624B\u52A8\u5F55\u5165/\u5E73\u53F0\u5BFC\u5165", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u5173\u8054\u623F\u6E90", 25), createCell("\u5BA2\u6237\u6709\u610F\u5411\u7684\u623F\u6E90\uFF0C\u53EF\u5173\u8054\u591A\u6761", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u8DDF\u8FDB\u8BB0\u5F55", 25), createCell("\u8DDF\u8FDB\u8FC7\u7A0B\u7684\u6587\u5B57\u8BB0\u5F55", 75)] })
                ]
            }),

            createHeading("4.4.3 \u5BA2\u6237\u6C60\u4E0E\u5206\u914D\u673A\u5236", 3),
            createParagraph("\u59D4\u6258\u6570\u636E\u91C7\u7528\u5BA2\u6237\u6C60\u6A21\u5F0F\u7BA1\u7406\uFF1A"),
            createBulletItem("\u516C\u5171\u6C60\uFF1A\u672A\u5206\u914D\u7684\u59D4\u6258\u8FDB\u5165\u516C\u5171\u6C60\uFF0C\u5E97\u5458\u53EF\u4E3B\u52A8\u8BA4\u9886"),
            createBulletItem("\u624B\u52A8\u5206\u914D\uFF1A\u5546\u5BB6\u7BA1\u7406\u5458\u53EF\u5C06\u59D4\u6258\u5206\u914D\u7ED9\u6307\u5B9A\u5458\u5DE5"),
            createBulletItem("\u81EA\u52A8\u5206\u914D\uFF1A\u6839\u636E\u9884\u8BBE\u89C4\u5219\uFF08\u5982\u8F6E\u8BE2\u3001\u533A\u57DF\u5339\u914D\uFF09\u81EA\u52A8\u5206\u914D"),
            createBulletItem("\u4FDD\u62A4\u671F\uFF1A\u5458\u5DE5\u8BA4\u9886\u540E\u8FDB\u5165\u4FDD\u62A4\u671F\uFF0C\u4FDD\u62A4\u671F\u5185\u5176\u4ED6\u5458\u5DE5\u65E0\u6CD5\u62A2\u5BA2"),

            createHeading("4.4.4 \u59D4\u6258\u8DDF\u8FDB\u6D41\u7A0B", 3),
            createParagraph("\u5458\u5DE5\u5BF9\u59D4\u6258\u7684\u8DDF\u8FDB\u6D41\u7A0B\uFF1A"),
            createBulletItem("1. \u63A5\u6536\u59D4\u6258\uFF1A\u7CFB\u7EDF\u901A\u77E5\u6216\u4E3B\u52A8\u8BA4\u9886\u59D4\u6258"),
            createBulletItem("2. \u8054\u7CFB\u5BA2\u6237\uFF1A\u62E8\u6253\u7535\u8BDD\u6216\u6DFB\u52A0\u5FAE\u4FE1\uFF0C\u4E86\u89E3\u8BE6\u7EC6\u9700\u6C42"),
            createBulletItem("3. \u5339\u914D\u623F\u6E90\uFF1A\u6839\u636E\u9700\u6C42\u5339\u914D\u5408\u9002\u623F\u6E90\uFF0C\u63A8\u9001\u7ED9\u5BA2\u6237"),
            createBulletItem("4. \u9884\u7EA6\u5E26\u770B\uFF1A\u4E0E\u5BA2\u6237\u7EA6\u5B9A\u770B\u623F\u65F6\u95F4"),
            createBulletItem("5. \u5E26\u770B\u53CD\u9988\uFF1A\u8BB0\u5F55\u5E26\u770B\u7ED3\u679C\uFF0C\u8BC4\u4F30\u5BA2\u6237\u610F\u5411"),
            createBulletItem("6. \u6210\u4EA4/\u6301\u7EED\u8DDF\u8FDB\uFF1A\u6839\u636E\u53CD\u9988\u51B3\u5B9A\u6210\u4EA4\u6216\u7EE7\u7EED\u8DDF\u8FDB"),

            // --- 4.5 营销推广 ---
            createHeading("4.5 \u8425\u9500\u63A8\u5E7F\u6A21\u5757\uFF08\u7ADE\u4EF7\u6392\u540D\uFF09", 2),
            createHeading("4.5.1 \u7ADE\u4EF7\u6392\u540D\u673A\u5236", 3),
            createParagraph("C\u7AEF\u5C0F\u7A0B\u5E8F\u623F\u6E90\u5217\u8868\u652F\u6301\u7ADE\u4EF7\u6392\u540D\uFF0C\u5546\u5BB6\u53EF\u4ED8\u8D39\u63D0\u5347\u623F\u6E90\u5C55\u793A\u4F4D\u7F6E\uFF1A"),
            createBulletItem("\u7ADE\u4EF7\u539F\u7406\uFF1A\u5546\u5BB6\u5BF9\u623F\u6E90\u8FDB\u884C\u51FA\u4EF7\uFF0C\u51FA\u4EF7\u8D8A\u9AD8\uFF0C\u5728C\u7AEF\u5217\u8868\u4E2D\u5C55\u793A\u4F4D\u7F6E\u8D8A\u9760\u524D"),
            createBulletItem("\u6309\u70B9\u51FB\u8BA1\u8D39\uFF08CPC\uFF09\uFF1A\u7528\u6237\u70B9\u51FB\u63A8\u5E7F\u623F\u6E90\u65F6\u6263\u9664\u8D39\u7528"),
            createBulletItem("\u6309\u5929\u8BA1\u8D39\uFF08CPD\uFF09\uFF1A\u5305\u5929\u5C55\u793A\uFF0C\u56FA\u5B9A\u6BCF\u5929\u6536\u53D6\u8D39\u7528"),
            createBulletItem("\u6700\u4F4E\u51FA\u4EF7\uFF1A\u8BBE\u7F6E\u6700\u4F4E\u51FA\u4EF7\u95E8\u69DB\uFF0C\u9632\u6B62\u6076\u610F\u7ADE\u4E89"),
            createBulletItem("\u5B9E\u65F6\u7ADE\u4EF7\uFF1A\u652F\u6301\u5546\u5BB6\u968F\u65F6\u8C03\u6574\u51FA\u4EF7\uFF0C\u4EF7\u683C\u5B9E\u65F6\u751F\u6548"),

            createHeading("4.5.2 \u63A8\u5E7F\u8BA1\u5212\u7BA1\u7406", 3),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5B57\u6BB5", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u8BF4\u660E", 75, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [createCell("\u63A8\u5E7F\u540D\u79F0", 25), createCell("\u5546\u5BB6\u81EA\u5B9A\u4E49\uFF0C\u4FBF\u4E8E\u8BC6\u522B", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u63A8\u5E7F\u623F\u6E90", 25), createCell("\u9009\u62E9\u8981\u63A8\u5E7F\u7684\u623F\u6E90\uFF0C\u53EF\u591A\u9009", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u51FA\u4EF7\u91D1\u989D", 25), createCell("\u6BCF\u6B21\u70B9\u51FB\u613F\u610F\u652F\u4ED8\u7684\u91D1\u989D", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u6BCF\u65E5\u9884\u7B97", 25), createCell("\u6BCF\u5929\u6700\u9AD8\u6D88\u8017\uFF0C\u8D85\u8FC7\u81EA\u52A8\u6682\u505C", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u63A8\u5E7F\u65F6\u6BB5", 25), createCell("\u53EF\u8BBE\u7F6E\u53EA\u5728\u7279\u5B9A\u65F6\u6BB5\u63A8\u5E7F", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u63A8\u5E7F\u5730\u57DF", 25), createCell("\u53EF\u9650\u5B9A\u53EA\u5BF9\u7279\u5B9A\u533A\u57DF\u7528\u6237\u5C55\u793A", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u72B6\u6001", 25), createCell("\u63A8\u5E7F\u4E2D/\u5DF2\u6682\u505C/\u5DF2\u7ED3\u675F", 75)] })
                ]
            }),

            createHeading("4.5.3 \u63A8\u5E7F\u6548\u679C\u7EDF\u8BA1", 3),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2000, 8000],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u6307\u6807", 17, { shading: "E8F4FD", bold: true }),
                        createCell("\u8BF4\u660E", 83, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [createCell("\u66DD\u5149\u91CF", 17), createCell("\u63A8\u5E7F\u623F\u6E90\u5728C\u7AEF\u88AB\u5C55\u793A\u7684\u6B21\u6570", 83)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u70B9\u51FB\u91CF", 17), createCell("C\u7AEF\u7528\u6237\u70B9\u51FB\u63A8\u5E7F\u623F\u6E90\u7684\u6B21\u6570", 83)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u70B9\u51FB\u7387", 17), createCell("\u70B9\u51FB\u91CF/\u66DD\u5149\u91CF\uFF0C\u53CD\u6620\u623F\u6E90\u5438\u5F15\u529B", 83)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u6D88\u8017\u91D1\u989D", 17), createCell("\u672C\u6B21\u63A8\u5E7F\u5B9E\u9645\u6D88\u8017\u7684\u8D39\u7528", 83)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u70B9\u51FB\u5355\u4EF7", 17), createCell("\u6D88\u8017\u91D1\u989D/\u70B9\u51FB\u91CF\uFF0C\u5E73\u5747\u6BCF\u6B21\u70B9\u51FB\u6210\u672C", 83)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u59D4\u6258\u8F6C\u5316", 17), createCell("\u70B9\u51FB\u540E\u63D0\u4EA4\u59D4\u6258\u7684\u6570\u91CF", 83)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u6210\u4EA4\u8F6C\u5316", 17), createCell("\u6700\u7EC8\u6210\u4EA4\u7684\u8BA2\u5355\u6570\u91CF", 83)] })
                ]
            }),

            createHeading("4.5.4 \u8D26\u6237\u4E0E\u5145\u503C", 3),
            createBulletItem("\u8D26\u6237\u4F59\u989D\uFF1A\u5546\u5BB6\u5728\u5E73\u53F0\u9884\u5B58\u7684\u63A8\u5E7F\u8D39\u7528"),
            createBulletItem("\u5728\u7EBF\u5145\u503C\uFF1A\u652F\u6301\u652F\u4ED8\u5B9D\u3001\u5FAE\u4FE1\u652F\u4ED8\u3001\u4F01\u4E1A\u8F6C\u8D26"),
            createBulletItem("\u6D88\u8D39\u660E\u7EC6\uFF1A\u6BCF\u7B14\u6D88\u8D39\u6E05\u6670\u8BB0\u5F55\uFF0C\u968F\u65F6\u53EF\u67E5"),
            createBulletItem("\u53D1\u7968\u7533\u8BF7\uFF1A\u652F\u6301\u5728\u7EBF\u7533\u8BF7\u53D1\u7968"),

            // --- 4.6 平台运营支撑 ---
            createHeading("4.6 \u5E73\u53F0\u8FD0\u8425\u652F\u6491\u6A21\u5757", 2),
            createParagraph("\u5E73\u53F0\u7BA1\u7406\u5458\u53EF\u914D\u7F6E\u548C\u7BA1\u7406\u5E73\u53F0\u516C\u5171\u8D44\u6E90\uFF1A"),
            createBulletItem("Banner\u7BA1\u7406\uFF1A\u914D\u7F6E\u5C0F\u7A0B\u5E8F\u9996\u9875Banner\uFF0C\u652F\u6301\u94FE\u63A5\u5230\u6307\u5B9A\u9875\u9762"),
            createBulletItem("\u5206\u7C7B\u7BA1\u7406\uFF1A\u7BA1\u7406\u623F\u6E90\u5206\u7C7B\uFF08\u533A\u57DF\u3001\u79DF\u91D1\u3001\u623F\u578B\u7B49\u7B5B\u9009\u6761\u4EF6\uFF09"),
            createBulletItem("\u6807\u7B7E\u5E93\uFF1A\u7EF4\u62A4\u53EF\u4F9B\u5546\u5BB6\u9009\u62E9\u7684\u623F\u6E90\u6807\u7B7E"),
            createBulletItem("\u533A\u57DF\u7BA1\u7406\uFF1A\u7EF4\u62A4\u57CE\u5E02\u3001\u533A\u53BF\u3001\u5546\u5708\u7B49\u5730\u7406\u4FE1\u606F"),
            createBulletItem("\u70ED\u95E8\u641C\u7D22\u8BCD\uFF1A\u914D\u7F6E\u5C0F\u7A0B\u5E8F\u641C\u7D22\u6846\u70ED\u95E8\u5173\u952E\u8BCD"),

            // ========== 第五章：权限体系设计 ==========
            createHeading("5. \u6743\u9650\u4F53\u7CFB\u8BBE\u8BA1", 1),
            createHeading("5.1 \u6743\u9650\u67B6\u6784", 2),
            createParagraph("\u7CFB\u7EDF\u91C7\u7528\u4E09\u7EA7\u6743\u9650\u67B6\u6784\uFF1A"),
            createBulletItem("\u5E73\u53F0\u7EA7\u6743\u9650\uFF1A\u5E73\u53F0\u7BA1\u7406\u5458\u72EC\u6709\uFF0C\u5982\u5546\u5BB6\u5165\u9A7B\u5BA1\u6838\u3001\u5E73\u53F0\u914D\u7F6E"),
            createBulletItem("\u5546\u5BB6\u7EA7\u6743\u9650\uFF1A\u5546\u5BB6\u7BA1\u7406\u5458\u72EC\u6709\uFF0C\u5982\u5E97\u94FA\u8BBE\u7F6E\u3001\u5458\u5DE5\u7BA1\u7406\u3001\u8D22\u52A1"),
            createBulletItem("\u5458\u5DE5\u7EA7\u6743\u9650\uFF1A\u5546\u5BB6\u5458\u5DE5\u64CD\u4F5C\u6743\u9650\uFF0C\u7531\u5546\u5BB6\u7BA1\u7406\u5458\u5206\u914D"),

            createHeading("5.2 \u6743\u9650\u63A7\u5236\u7C92\u5EA6", 2),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [3000, 7000],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u63A7\u5236\u7EF4\u5EA6", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u8BF4\u660E", 75, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [createCell("\u83DC\u5355\u6743\u9650", 25), createCell("\u63A7\u5236\u80FD\u770B\u5230\u54EA\u4E9B\u83DC\u5355\u6A21\u5757", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u9875\u9762\u6743\u9650", 25), createCell("\u63A7\u5236\u9875\u9762\u5185\u7684\u6309\u94AE\u548C\u64CD\u4F5C", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u6570\u636E\u6743\u9650", 25), createCell("\u63A7\u5236\u80FD\u770B\u5230\u54EA\u4E9B\u8303\u56F4\u7684\u6570\u636E\uFF08\u5982\u53EA\u770B\u672C\u4EBA/\u672C\u7EC4/\u5168\u5E97\uFF09", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u5B57\u6BB5\u6743\u9650", 25), createCell("\u63A7\u5236\u80FD\u770B\u5230\u54EA\u4E9B\u5B57\u6BB5\uFF08\u5982\u654F\u611F\u5B57\u6BB5\u5BF9\u666E\u901A\u5458\u5DE5\u9690\u85CF\uFF09", 75)] })
                ]
            }),

            createHeading("5.3 \u6743\u9650\u914D\u7F6E\u6D41\u7A0B", 2),
            createBulletItem("1. \u521B\u5EFA\u89D2\u8272\uFF1A\u5546\u5BB6\u7BA1\u7406\u5458\u5B9A\u4E49\u89D2\u8272\u540D\u79F0\u548C\u63CF\u8FF0"),
            createBulletItem("2. \u5206\u914D\u6743\u9650\uFF1A\u4E3A\u89D2\u8272\u52FE\u9009\u9700\u8981\u7684\u6743\u9650\u70B9"),
            createBulletItem("3. \u7ED1\u5B9A\u5458\u5DE5\uFF1A\u5C06\u89D2\u8272\u5206\u914D\u7ED9\u5458\u5DE5\u8D26\u53F7"),
            createBulletItem("4. \u6743\u9650\u751F\u6548\uFF1A\u5458\u5DE5\u767B\u5F55\u540E\u53EA\u80FD\u4F7F\u7528\u5DF2\u6388\u6743\u7684\u529F\u80FD"),

            // ========== 第六章：核心业务流程 ==========
            createHeading("6. \u6838\u5FC3\u4E1A\u52A1\u6D41\u7A0B", 1),

            createHeading("6.1 \u5546\u5BB6\u5165\u9A7B\u6D41\u7A0B", 2),
            new Paragraph({
                children: [new TextRun({ text: "\u6CE8\u518C\u8D26\u53F7 \u2192 \u586B\u5199\u4FE1\u606F \u2192 \u4E0A\u4F20\u8D44\u8D28 \u2192 \u7B7E\u7F72\u534F\u8BAE \u2192 \u7F34\u7EB3\u8D39\u7528 \u2192 \u5E73\u53F0\u5BA1\u6838 \u2192 \u5F00\u901A\u5E97\u94FA", font: fonts, size: 22 })],
                spacing: { before: 80, after: 80 }
            }),

            createHeading("6.2 \u623F\u6E90\u53D1\u5E03\u6D41\u7A0B\uFF08\u5173\u8054\u697C\u76D8\u5B57\u5178\uFF09", 2),
            new Paragraph({
                children: [new TextRun({ text: "\u9009\u62E9\u57CE\u5E02 \u2192 \u641C\u7D22\u697C\u76D8/\u5C0F\u533A \u2192 \u9009\u62E9\u697C\u680B/\u5355\u5143/\u697C\u5C42/\u623F\u53F7 \u2192 \u81EA\u52A8\u56DE\u586B\u57FA\u7840\u4FE1\u606F \u2192 \u8865\u5145\u623F\u6E90\u8BE6\u60C5 \u2192 \u4E0A\u4F20\u56FE\u7247 \u2192 \u8BBE\u7F6E\u4EF7\u683C\u6807\u7B7E \u2192 \u53D1\u5E03\u4E0A\u7EBF", font: fonts, size: 22 })],
                spacing: { before: 80, after: 80 }
            }),
            createParagraph("\u5173\u952E\u8BF4\u660E\uFF1A"),
            createBulletItem("\u5730\u5740\u9009\u62E9\uFF1A\u5FC5\u987B\u901A\u8FC7\u697C\u76D8\u5B57\u5178\u7CFB\u7EDF\u9009\u62E9\u5730\u5740\uFF0C\u4E0D\u53EF\u624B\u52A8\u8F93\u5165"),
            createBulletItem("\u81EA\u52A8\u56DE\u586B\uFF1A\u9009\u62E9\u623F\u53F7\u540E\uFF0C\u7CFB\u7EDF\u81EA\u52A8\u56DE\u586B\u6237\u578B\u3001\u9762\u79EF\u3001\u671D\u5411\u3001\u5750\u6807\u7B49\u57FA\u7840\u4FE1\u606F"),
            createBulletItem("\u53EF\u4FEE\u6539\uFF1A\u81EA\u52A8\u56DE\u586B\u7684\u4FE1\u606F\u5546\u5BB6\u53EF\u4FEE\u6539\uFF0C\u4EE5\u9002\u914D\u5B9E\u9645\u60C5\u51B5"),

            createHeading("6.3 \u59D4\u6258\u5904\u7406\u6D41\u7A0B", 2),
            new Paragraph({
                children: [new TextRun({ text: "C\u7AEF\u63D0\u4EA4\u59D4\u6258 \u2192 \u7CFB\u7EDF\u901A\u77E5\u5546\u5BB6 \u2192 \u5546\u5BB6\u5206\u914D\u5458\u5DE5 \u2192 \u5458\u5DE5\u8DDF\u8FDB\u8054\u7CFB \u2192 \u9884\u7EA6\u770B\u623F \u2192 \u6210\u4EA4\u7B7E\u7EA6", font: fonts, size: 22 })],
                spacing: { before: 80, after: 80 }
            }),

            createHeading("6.4 \u7ADE\u4EF7\u63A8\u5E7F\u6D41\u7A0B", 2),
            new Paragraph({
                children: [new TextRun({ text: "\u521B\u5EFA\u63A8\u5E7F\u8BA1\u5212 \u2192 \u9009\u62E9\u623F\u6E90 \u2192 \u8BBE\u7F6E\u51FA\u4EF7\u548C\u9884\u7B97 \u2192 \u5BA1\u6838/\u76F4\u63A5\u4E0A\u7EBF \u2192 \u5B9E\u65F6\u7ADE\u4EF7 \u2192 \u6548\u679C\u7EDF\u8BA1", font: fonts, size: 22 })],
                spacing: { before: 80, after: 80 }
            }),

            // ========== 第七章：外部系统集成 ==========
            createHeading("7. \u5916\u90E8\u7CFB\u7EDF\u96C6\u6210", 1),
            createHeading("7.1 \u697C\u76D8\u5B57\u5178\u7CFB\u7EDF\uFF08\u7B2C\u4E09\u65B9\u63A5\u5165\uFF09", 2),
            createParagraph("\u7CFB\u7EDF\u63A5\u5165\u7B2C\u4E09\u65B9\u697C\u76D8\u5B57\u5178\u7CFB\u7EDF\uFF0C\u63D0\u4F9B\u6807\u51C6\u5316\u7684\u697C\u76D8\u5730\u5740\u6570\u636E\u670D\u52A1\u3002\u697C\u76D8\u5B57\u5178\u7CFB\u7EDF\u4E3A\u5DF2\u6709\u7CFB\u7EDF\uFF0C\u672C\u7CFB\u7EDF\u4EC5\u505A\u96C6\u6210\u5BF9\u63A5\uFF0C\u4E0D\u8D1F\u8D23\u697C\u76D8\u6570\u636E\u7684\u7EF4\u62A4\u548C\u7BA1\u7406\u3002"),

            createHeading("7.1.1 \u96C6\u6210\u65B9\u5F0F", 3),
            createParagraph("\u901A\u8FC7API\u63A5\u53E3\u5BF9\u63A5\u7B2C\u4E09\u65B9\u697C\u76D8\u5B57\u5178\u7CFB\u7EDF\uFF0C\u83B7\u53D6\u6807\u51C6\u5316\u5730\u5740\u6570\u636E\u3002\u4E3B\u8981\u96C6\u6210\u80FD\u529B\u5305\u62EC\uFF1A"),
            createBulletItem("\u57CE\u5E02\u5217\u8868\u67E5\u8BE2\uFF1A\u83B7\u53D6\u7701/\u5E02/\u533A\u7EA7\u8054\u6570\u636E"),
            createBulletItem("\u697C\u76D8\u641C\u7D22\uFF1A\u6839\u636E\u5173\u952E\u8BCD\u641C\u7D22\u697C\u76D8/\u5C0F\u533A"),
            createBulletItem("\u697C\u680B\u5217\u8868\uFF1A\u83B7\u53D6\u697C\u76D8\u4E0B\u7684\u697C\u680B\u5217\u8868"),
            createBulletItem("\u5355\u5143\u5217\u8868\uFF1A\u83B7\u53D6\u697C\u680B\u4E0B\u7684\u5355\u5143\u5217\u8868"),
            createBulletItem("\u697C\u5C42\u5217\u8868\uFF1A\u83B7\u53D6\u5355\u5143\u4E0B\u7684\u697C\u5C42\u5217\u8868"),
            createBulletItem("\u623F\u53F7\u5217\u8868\uFF1A\u83B7\u53D6\u697C\u5C42\u4E0B\u7684\u623F\u53F7\u5217\u8868"),
            createBulletItem("\u623F\u53F7\u8BE6\u60C5\uFF1A\u83B7\u53D6\u623F\u53F7\u7684\u8BE6\u7EC6\u4FE1\u606F\uFF08\u9762\u79EF\u3001\u6237\u578B\u3001\u671D\u5411\u3001\u5750\u6807\u7B49\uFF09"),

            createHeading("7.1.2 \u96C6\u6210\u573A\u666F", 3),
            createParagraph("\u697C\u76D8\u5B57\u5178\u4E3B\u8981\u5728\u4EE5\u4E0B\u573A\u666F\u4E2D\u4F7F\u7528\uFF1A"),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u4F7F\u7528\u573A\u666F", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u8BF4\u660E", 75, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("B\u7AEF\u53D1\u5E03\u623F\u6E90", 25),
                        createCell("\u5546\u5BB6\u53D1\u5E03\u623F\u6E90\u65F6\uFF0C\u901A\u8FC7\u7EA7\u8054\u9009\u62E9\u5730\u5740\uFF0C\u81EA\u52A8\u56DE\u586B\u57FA\u7840\u4FE1\u606F", 75)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("C\u7AEF\u623F\u6E90\u5C55\u793A", 25),
                        createCell("\u623F\u6E90\u8BE6\u60C5\u9875\u5C55\u793A\u6807\u51C6\u5316\u5730\u5740\u4FE1\u606F\uFF08\u697C\u76D8\u540D\u79F0\u3001\u697C\u680B\u3001\u623F\u53F7\u7B49\uFF09", 75)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("C\u7AEF\u641C\u7D22\u7B5B\u9009", 25),
                        createCell("\u652F\u6301\u6309\u697C\u76D8\u3001\u533A\u57DF\u7B49\u7EF4\u5EA6\u7B5B\u9009\u623F\u6E90", 75)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5730\u56FE\u5B9A\u4F4D", 25),
                        createCell("\u57FA\u4E8E\u697C\u76D8\u5B57\u5178\u8FD4\u56DE\u7684\u7ECF\u7EAC\u5EA6\u5750\u6807\uFF0C\u5728\u5730\u56FE\u4E0A\u5C55\u793A\u623F\u6E90\u4F4D\u7F6E", 75)
                    ]})
                ]
            }),

            createHeading("7.1.3 \u6570\u636E\u5B58\u50A8\u7B56\u7565", 3),
            createParagraph("\u672C\u7CFB\u7EDF\u4E0E\u697C\u76D8\u5B57\u5178\u7CFB\u7EDF\u7684\u6570\u636E\u5173\u7CFB\uFF1A"),
            createBulletItem("\u672C\u5730\u7F13\u5B58\uFF1A\u5E38\u7528\u57CE\u5E02\u3001\u697C\u76D8\u6570\u636E\u53EF\u7F13\u5B58\u81F3\u672C\u5730\uFF0C\u51CF\u5C11API\u8C03\u7528"),
            createBulletItem("\u5173\u8054\u5B58\u50A8\uFF1A\u623F\u6E90\u8868\u5B58\u50A8\u697C\u76D8\u5B57\u5178\u8FD4\u56DE\u7684\u552F\u4E00\u6807\u8BC6\uFF08\u697C\u76D0ID\u3001\u697C\u680BID\u3001\u623F\u53F7ID\u7B49\uFF09"),
            createBulletItem("\u5B9E\u65F6\u67E5\u8BE2\uFF1A\u623F\u6E90\u8BE6\u60C5\u9875\u8C03\u7528\u697C\u76D8\u5B57\u5178API\u83B7\u53D6\u6700\u65B0\u5730\u5740\u4FE1\u606F"),
            createBulletItem("\u5F02\u5E38\u5904\u7406\uFF1A\u697C\u76D8\u5B57\u5178\u670D\u52A1\u4E0D\u53EF\u7528\u65F6\uFF0C\u4F7F\u7528\u672C\u5730\u7F13\u5B58\u6570\u636E\u514D\u5F71\u54CD\u6B63\u5E38\u4F7F\u7528"),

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
                        createCell("\u697C\u76D8\u5730\u5740", 21), createCell("\u697C\u76D8\u5B57\u5178 \u2192 C\u7AEF", 25),
                        createCell("\u697C\u76D8\u5730\u5740\u6570\u636E\u901A\u8FC7API\u540C\u6B65\u81F3C\u7AEF\uFF0C\u7528\u4E8E\u641C\u7D22\u548C\u5C55\u793A", 54)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u623F\u6E90\u53D1\u5E03", 21), createCell("B\u7AEF \u2192 C\u7AEF", 25),
                        createCell("B\u7AEF\u53D1\u5E03\u623F\u6E90\u540E\uFF0C\u6570\u636E\u540C\u6B65\u81F3C\u7AEF\u5C55\u793A", 54)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u59D4\u6258\u63D0\u4EA4", 21), createCell("C\u7AEF \u2192 B\u7AEF", 25),
                        createCell("C\u7AEF\u63D0\u4EA4\u59D4\u6258\uFF0C\u6570\u636E\u63A8\u9001\u81F3B\u7AEF\u5546\u5BB6", 54)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u9884\u7EA6\u5E26\u770B", 21), createCell("C\u7AEF \u2192 B\u7AEF", 25),
                        createCell("C\u7AEF\u9884\u7EA6\u770B\u623F\uFF0CB\u7AEF\u5458\u5DE5\u63A5\u6536\u5E76\u786E\u8BA4", 54)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u623F\u6E90\u72B6\u6001", 21), createCell("B\u7AEF \u2192 C\u7AEF", 25),
                        createCell("B\u7AEF\u623F\u6E90\u4E0B\u67B6/\u51FA\u79DF\u540E\uFF0CC\u7AEF\u5B9E\u65F6\u66F4\u65B0", 54)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u7ADE\u4EF7\u6392\u540D", 21), createCell("B\u7AEF\u51FA\u4EF7 \u2192 C\u7AEF\u6392\u5E8F", 25),
                        createCell("B\u7AEF\u51FA\u4EF7\u5F71\u54CDC\u7AEF\u623F\u6E90\u6392\u5E8F\u5C55\u793A", 54)
                    ]})
                ]
            }),

            createHeading("8.2 \u5178\u578B\u4EA4\u4E92\u573A\u666F", 2),
            createParagraph("\u573A\u666F\u4E00\uFF1A\u7528\u6237\u627E\u623F\u79DF\u623F"),
            createBulletItem("C\u7AEF\uFF1A\u5C0F\u7A0B\u5E8F\u6D4F\u89C8\u623F\u6E90\u5217\u8868 \u2192 \u67E5\u770B\u8BE6\u60C5 \u2192 \u63D0\u4EA4\u59D4\u6258 \u2192 \u9884\u7EA6\u770B\u623F"),
            createBulletItem("B\u7AEF\uFF1A\u63A5\u6536\u59D4\u6258 \u2192 \u5206\u914D\u5458\u5DE5 \u2192 \u5458\u5DE5\u8DDF\u8FDB \u2192 \u5E26\u770B\u6210\u4EA4"),

            createParagraph("\u573A\u666F\u4E8C\uFF1A\u5546\u5BB6\u8425\u9500\u63A8\u5E7F"),
            createBulletItem("B\u7AEF\uFF1A\u521B\u5EFA\u63A8\u5E7F\u8BA1\u5212 \u2192 \u8BBE\u7F6E\u7ADE\u4EF7\u51FA\u4EF7 \u2192 \u76D1\u63A7\u63A8\u5E7F\u6548\u679C"),
            createBulletItem("C\u7AEF\uFF1A\u6D4F\u89C8\u623F\u6E90\u65F6\uFF0C\u4ED8\u8D39\u63A8\u5E7F\u623F\u6E90\u6392\u5728\u524D\u9762"),

            createHeading("8.3 \u6570\u636E\u540C\u6B65\u673A\u5236", 2),
            createBulletItem("\u5B9E\u65F6\u540C\u6B65\uFF1A\u5173\u952E\u6570\u636E\uFF08\u59D4\u6258\u3001\u9884\u7EA6\uFF09\u91C7\u7528\u5B9E\u65F6\u63A8\u9001"),
            createBulletItem("\u5B9A\u65F6\u540C\u6B65\uFF1A\u623F\u6E90\u57FA\u7840\u4FE1\u606F\u91C7\u7528\u5B9A\u65F6\u540C\u6B65\uFF08\u5982\u6BCF5\u5206\u949F\uFF09"),
            createBulletItem("\u624B\u52A8\u5237\u65B0\uFF1A\u5546\u5BB6\u53EF\u624B\u52A8\u89E6\u53D1\u6570\u636E\u540C\u6B65\u64CD\u4F5C"),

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
    fs.writeFileSync('f:\\xiangdidi\\公寓管理系统产品框架设计V1.0.docx', buffer);
    console.log('文档已生成：公寓管理系统产品框架设计V1.0.docx');
}).catch(err => {
    console.error('生成失败：', err);
});
