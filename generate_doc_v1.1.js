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
                children: [new TextRun({ text: "\u7248\u672C V1.1", font: fonts, size: 28 })],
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
            createParagraph("   4.3 \u623F\u6E90\u8D44\u6E90\u7BA1\u7406\uFF08\u542B\u623F\u95F4\u7BA1\u7406\uFF09", { spacing: { before: 60, after: 60 } }),
            createParagraph("   4.4 \u5BA2\u6237\u4E0E\u59D4\u6258\u7BA1\u7406", { spacing: { before: 60, after: 60 } }),
            createParagraph("   4.5 \u8425\u9500\u63A8\u5E7F\u6A21\u5757", { spacing: { before: 60, after: 60 } }),
            createParagraph("   4.6 \u5E73\u53F0\u89C4\u5219\u914D\u7F6E", { spacing: { before: 60, after: 60 } }),
            createParagraph("   4.7 \u6570\u636E\u76D1\u63A7\u4E2D\u5FC3", { spacing: { before: 60, after: 60 } }),
            createParagraph("   4.8 \u5E73\u53F0\u8FD0\u8425\u652F\u6491", { spacing: { before: 60, after: 60 } }),
            createParagraph("5. \u6743\u9650\u4F53\u7CFB\u8BBE\u8BA1", { spacing: { before: 80, after: 80 } }),
            createParagraph("6. \u6838\u5FC3\u4E1A\u52A1\u6D41\u7A0B", { spacing: { before: 80, after: 80 } }),
            createParagraph("7. \u5916\u90E8\u7CFB\u7EDF\u96C6\u6210", { spacing: { before: 80, after: 80 } }),
            createParagraph("8. \u5C0F\u7A0B\u5E8F\u7AEF\u534F\u540C", { spacing: { before: 80, after: 80 } }),
            new Paragraph({ children: [new PageBreak()] }),

            // ========== 第一章：产品概述 ==========
            createHeading("1. \u4EA7\u54C1\u6982\u8FF0", 1),
            createParagraph("\u516C\u5BD3\u7BA1\u7406\u7CFB\u7EDF\u662F\u4E00\u6B3E\u9762\u5411\u516C\u5BD3\u8FD0\u8425\u5546\u7684B\u7AEF\u7BA1\u7406\u5E73\u53F0\uFF0C\u65E8\u5728\u63D0\u4F9B\u5B8C\u6574\u7684\u623F\u6E90\u7BA1\u7406\u3001\u5BA2\u6237\u7BA1\u7406\u3001\u8425\u9500\u63A8\u5E7F\u3001\u5E73\u53F0\u89C4\u5219\u914D\u7F6E\u3001\u6570\u636E\u76D1\u63A7\u7B49\u6838\u5FC3\u529F\u80FD\uFF0C\u652F\u6301\u591A\u5546\u5BB6\u5165\u9A7B\u6A21\u5F0F\uFF0C\u4E3A\u516C\u5BD3\u8FD0\u8425\u5546\u63D0\u4F9B\u6570\u5B57\u5316\u8FD0\u8425\u7BA1\u7406\u80FD\u529B\u3002"),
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
                        createCell("\u5E73\u53F0\u8FD0\u8425\u65B9\uFF0C\u8D1F\u8D23\u5546\u5BB6\u5165\u9A7B\u5BA1\u6838\u3001\u5E73\u53F0\u89C4\u5219\u914D\u7F6E\u3001\u6570\u636E\u76D1\u63A7\u3001\u8D22\u52A1\u7ED3\u7B97", 75)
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
            createBulletItem("\u5E94\u7528\u5C42\uFF1A\u5546\u5BB6\u670D\u52A1\u3001\u623F\u6E90\u670D\u52A1\u3001\u5BA2\u6237\u670D\u52A1\u3001\u8425\u9500\u670D\u52A1\u3001\u6743\u9650\u670D\u52A1\u3001\u89C4\u5219\u670D\u52A1"),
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
                        createCell("\u8D44\u6E90\u7BA1\u7406", 17), createCell("\u623F\u6E90\u4E0E\u623F\u95F4\u7BA1\u7406", 25),
                        createCell("\u623F\u6E90\u53D1\u5E03\u3001\u623F\u95F4\u7BA1\u7406\u3001\u7F16\u8F91\u3001\u4E0A\u4E0B\u67B6\u3001\u6807\u7B7E\u7BA1\u7406", 58)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5BA2\u6237\u7BA1\u7406", 17), createCell("\u5BA2\u6237\u4E0E\u59D4\u6258", 25),
                        createCell("\u59D4\u6258\u5F55\u5165\u3001\u59D4\u6258\u8DDF\u8FDB\u3001\u5BA2\u6237\u6C60\u5206\u914D\u3001\u610F\u5411\u7BA1\u7406", 58)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u8425\u9500\u7BA1\u7406", 17), createCell("\u8425\u9500\u63A8\u5E7F", 25),
                        createCell("\u7ADE\u4EF7\u6392\u540D\u3001\u7F6E\u9876\u63A8\u5E7F\u3001\u63A8\u5E7F\u9884\u7B97\u7BA1\u7406\u3001\u63A8\u5E7F\u6548\u679C\u5206\u6790", 58)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5E73\u53F0\u89C4\u5219", 17), createCell("\u5E73\u53F0\u89C4\u5219\u914D\u7F6E", 25),
                        createCell("\u8425\u9500\u89C4\u5219\u914D\u7F6E\u3001\u62BD\u4F63\u6BD4\u4F8B\u8BBE\u7F6E\u3001\u623F\u6E90\u53D1\u5E03\u89C4\u8303", 58)
                    ]}),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u6570\u636E\u76D1\u63A7", 17), createCell("\u6570\u636E\u76D1\u63A7\u4E2D\u5FC3", 25),
                        createCell("\u8FD0\u8425\u5927\u5C4F\u3001\u8D22\u52A1\u62A5\u8868\u3001\u64CD\u4F5C\u65E5\u5FD7", 58)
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
            createBulletItem("\u6570\u636E\u76D1\u63A7\uFF1A\u8FD0\u8425\u5927\u5C4F\u3001\u8D22\u52A1\u62A5\u8868\u3001\u64CD\u4F5C\u65E5\u5FD7"),
            createBulletItem("\u5546\u5BB6\u7BA1\u7406\uFF1A\u5546\u5BB6\u5217\u8868\u3001\u5165\u9A7B\u5BA1\u6838\u3001\u5546\u5BB6\u8BE6\u60C5"),
            createBulletItem("\u5E73\u53F0\u89C4\u5219\uFF1A\u8425\u9500\u89C4\u5219\u914D\u7F6E\u3001\u62BD\u4F63\u6BD4\u4F8B\u8BBE\u7F6E\u3001\u623F\u6E90\u53D1\u5E03\u89C4\u8303"),
            createBulletItem("\u5185\u5BB9\u7BA1\u7406\uFF1ABanner\u7BA1\u7406\u3001\u5206\u7C7B\u7BA1\u7406\u3001\u6807\u7B7E\u5E93"),
            createBulletItem("\u7CFB\u7EDF\u8BBE\u7F6E\uFF1A\u533A\u57DF\u7BA1\u7406\u3001\u57FA\u7840\u914D\u7F6E"),

            createHeading("3.3.2 \u5546\u5BB6\u7BA1\u7406\u7AEF\uFF08\u5546\u5BB6\u7BA1\u7406\u5458\uFF09", 3),
            createBulletItem("\u5DE5\u4F5C\u53F0\uFF1A\u623F\u6E90\u7EDF\u8BA1\u3001\u59D4\u6258\u7EDF\u8BA1\u3001\u63A8\u5E7F\u6D88\u8017"),
            createBulletItem("\u5E97\u94FA\u7BA1\u7406\uFF1A\u5E97\u94FA\u8BBE\u7F6E\u3001\u5458\u5DE5\u7BA1\u7406\u3001\u89D2\u8272\u6743\u9650"),
            createBulletItem("\u623F\u6E90\u7BA1\u7406\uFF1A\u623F\u6E90\u5217\u8868\u3001\u53D1\u5E03\u623F\u6E90\u3001\u623F\u95F4\u7BA1\u7406\u3001\u6279\u91CF\u5BFC\u5165"),
            createBulletItem("\u5BA2\u6237\u7BA1\u7406\uFF1A\u59D4\u6258\u5217\u8868\u3001\u5BA2\u6237\u6C60\u3001\u6211\u7684\u5BA2\u6237"),
            createBulletItem("\u8425\u9500\u4E2D\u5FC3\uFF1A\u7ADE\u4EF7\u6392\u540D\u3001\u7F6E\u9876\u63A8\u5E7F\u3001\u63A8\u5E7F\u9884\u7B97\u3001\u6548\u679C\u5206\u6790\u3001\u8D39\u7528\u8D26\u5355"),
            createBulletItem("\u6570\u636E\u4E2D\u5FC3\uFF1A\u6570\u636E\u770B\u677F\u3001\u8F6C\u5316\u6F0F\u6597"),

            createHeading("3.3.3 \u5546\u5BB6\u5458\u5DE5\u7AEF\uFF08\u5546\u5BB6\u5458\u5DE5\uFF09", 3),
            createBulletItem("\u5DE5\u4F5C\u53F0\uFF1A\u4ECA\u65E5\u4EFB\u52A1\u3001\u5F85\u8DDF\u8FDB\u5BA2\u6237"),
            createBulletItem("\u623F\u6E90\u7BA1\u7406\uFF1A\u6211\u7684\u623F\u6E90\u3001\u623F\u95F4\u7EF4\u62A4\u3001\u8DDF\u8FDB"),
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

            // --- 4.3 房源资源管理 ---
            createHeading("4.3 \u623F\u6E90\u8D44\u6E90\u7BA1\u7406\u6A21\u5757\uFF08\u542B\u623F\u95F4\u7BA1\u7406\uFF09", 2),
            createHeading("4.3.1 \u623F\u6E90\u4E0E\u623F\u95F4\u5173\u7CFB", 3),
            createParagraph("\u623F\u6E90\u4E0E\u623F\u95F4\u91C7\u7528\u4E00\u5BF9\u591A\u7684\u5173\u7CFB\uFF0C\u4E00\u4E2A\u623F\u6E90\u4E0B\u53EF\u5305\u542B\u591A\u4E2A\u623F\u95F4\uFF1A"),
            createBulletItem("\u623F\u6E90\uFF1A\u4EE3\u8868\u4E00\u4E2A\u53EF\u79DF\u8D41\u7684\u623F\u5C4B\u5355\u5143\uFF0C\u5305\u542B\u623F\u6E90\u57FA\u672C\u4FE1\u606F\u3001\u5730\u5740\u3001\u56FE\u7247\u7B49"),
            createBulletItem("\u623F\u95F4\uFF1A\u623F\u6E90\u4E0B\u7684\u5177\u4F53\u623F\u95F4\uFF0C\u6BCF\u4E2A\u623F\u95F4\u53EF\u5355\u72EC\u51FA\u79DF\uFF0C\u6709\u72EC\u7ACB\u7684\u72B6\u6001\u3001\u79DF\u91D1\u3001\u623F\u5BA2\u4FE1\u606F"),
            createBulletItem("\u4E1A\u52A1\u573A\u666F\uFF1A\u6574\u79DF\u623F\u6E90\u53EA\u6709\u4E00\u4E2A\u623F\u95F4\uFF1B\u5408\u79DF\u623F\u6E90\u6709\u591A\u4E2A\u623F\u95F4\uFF08\u5982\u5355\u95F4\u3001\u4E3B\u5367\u3001\u6B21\u5367\u7B49\uFF09"),

            createHeading("4.3.2 \u623F\u6E90\u57FA\u672C\u4FE1\u606F", 3),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5B57\u6BB5", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u8BF4\u660E", 75, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [createCell("\u623F\u6E90\u6807\u9898", 25), createCell("\u7B80\u6D01\u6709\u5438\u5F15\u529B\u7684\u623F\u6E90\u540D\u79F0", 75)] }),
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5173\u8054\u697C\u76D8\u5730\u5740", 25),
                        createCell("\u901A\u8FC7\u697C\u76D8\u5B57\u5178\u9009\u62E9\uFF1A\u57CE\u5E02\u2192\u697C\u76D8\u2192\u697C\u680B\u2192\u5355\u5143\u2192\u697C\u5C42\u2192\u623F\u53F7", 75)
                    ]}),
                    new TableRow({ cantSplit: true, children: [createCell("\u623F\u6E90\u7C7B\u578B", 25), createCell("\u6574\u79DF/\u5408\u79DF/\u77ED\u79DF", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u603B\u623F\u95F4\u6570", 25), createCell("\u8BE5\u623F\u6E90\u4E0B\u7684\u623F\u95F4\u603B\u6570", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u914D\u5957\u8BBE\u65BD", 25), createCell("\u7A7A\u8C03\u3001\u6D17\u8863\u673A\u3001\u51B0\u7BB1\u3001\u70ED\u6C34\u5668\u3001\u5E8A\u3001\u8863\u67DC\u3001\u5BBD\u5E26\u7B49", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u7279\u8272\u6807\u7B7E", 25), createCell("\u8FD1\u5730\u94C1\u3001\u7CBE\u88C5\u4FEE\u3001\u62BC\u4E00\u4ED8\u4E00\u3001\u72EC\u7ACB\u536B\u751F\u95F4\u7B49", 75)] })
                ]
            }),

            createHeading("4.3.3 \u623F\u95F4\u7BA1\u7406", 3),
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
                    new TableRow({ cantSplit: true, children: [createCell("\u623F\u578B", 25), createCell("X\u5BA4X\u5385X\u536B\uFF0C\u5982\u201C1\u5BA40\u53851\u536B\u201D", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u9762\u79EF", 25), createCell("\u623F\u95F4\u5EFA\u7B51\u9762\u79EF\uFF08\u5E73\u65B9\u7C73\uFF09", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u671D\u5411", 25), createCell("\u4E1C/\u5357/\u897F/\u5317/\u4E1C\u5357/\u897F\u5357/\u4E1C\u5317/\u897F\u5317", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u79DF\u91D1", 25), createCell("\u623F\u95F4\u6708\u79DF\u91D1\uFF08\u5143/\u6708\uFF09", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u4ED8\u6B3E\u65B9\u5F0F", 25), createCell("\u62BC\u4E00\u4ED8\u4E00/\u62BC\u4E00\u4ED8\u4E09/\u534A\u5E74\u4ED8/\u5E74\u4ED8", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u623F\u95F4\u56FE\u7247", 25), createCell("\u8BE5\u623F\u95F4\u7684\u5B9E\u666F\u56FE\u7247", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u623F\u95F4\u72B6\u6001", 25), createCell("\u7A7A\u95F2/\u5DF2\u9884\u8BA2/\u5DF2\u51FA\u79DF/\u7EF4\u4FEE\u4E2D", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u5F53\u524D\u623F\u5BA2", 25), createCell("\u5F53\u524D\u5165\u4F4F\u7684\u623F\u5BA2\u4FE1\u606F\uFF08\u5DF2\u51FA\u79DF\u65F6\uFF09", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u79DF\u671F\u4FE1\u606F", 25), createCell("\u8D77\u6B62\u65E5\u671F\u3001\u79DF\u671F\u72B6\u6001\uFF08\u5DF2\u51FA\u79DF\u65F6\uFF09", 75)] })
                ]
            }),

            createHeading("4.3.4 \u623F\u95F4\u72B6\u6001\u7BA1\u7406", 3),
            new Paragraph({
                children: [
                    new TextRun({ text: "\u7A7A\u95F2", font: fonts, size: 22, bold: true }),
                    new TextRun({ text: "\uFF1A\u623F\u95F4\u7A7A\u7F6E\uFF0C\u53EF\u5BF9\u5916\u5C55\u793A\uFF0C\u652F\u6301\u9884\u7EA6", font: fonts, size: 22 })
                ], spacing: { before: 60, after: 40 }
            }),
            new Paragraph({
                children: [
                    new TextRun({ text: "\u5DF2\u9884\u8BA2", font: fonts, size: 22, bold: true }),
                    new TextRun({ text: "\uFF1A\u623F\u95F4\u5DF2\u88AB\u9884\u8BA2\uFF0C\u7B49\u5F85\u5165\u4F4F", font: fonts, size: 22 })
                ], spacing: { before: 40, after: 40 }
            }),
            new Paragraph({
                children: [
                    new TextRun({ text: "\u5DF2\u51FA\u79DF", font: fonts, size: 22, bold: true }),
                    new TextRun({ text: "\uFF1A\u623F\u95F4\u5DF2\u6210\u4EA4\uFF0C\u4E0D\u5BF9\u5916\u5C55\u793A", font: fonts, size: 22 })
                ], spacing: { before: 40, after: 40 }
            }),
            new Paragraph({
                children: [
                    new TextRun({ text: "\u7EF4\u4FEE\u4E2D", font: fonts, size: 22, bold: true }),
                    new TextRun({ text: "\uFF1A\u623F\u95F4\u6B63\u5728\u7EF4\u4FEE\uFF0C\u6682\u4E0D\u53EF\u9884\u7EA6", font: fonts, size: 22 })
                ], spacing: { before: 40, after: 60 }
            }),

            createHeading("4.3.5 \u623F\u6E90\u56FE\u7247\u7BA1\u7406", 3),
            createParagraph("\u623F\u6E90\u56FE\u7247\u662F\u5F71\u54CDC\u7AEF\u8F6C\u5316\u7684\u91CD\u8981\u56E0\u7D20\uFF1A"),
            createBulletItem("\u56FE\u7247\u8981\u6C42\uFF1A\u5EFA\u8BAE\u4E0A\u4F206-15\u5F20\uFF0C\u5305\u542B\u5BA2\u5385\u3001\u5367\u5BA4\u3001\u53A8\u623F\u3001\u536B\u751F\u95F4\u3001\u9633\u53F0\u7B49"),
            createBulletItem("\u5C01\u9762\u56FE\uFF1A\u7B2C\u4E00\u5F20\u56FE\u7247\u4E3A\u5C01\u9762\u56FE\uFF0C\u5728\u5217\u8868\u9875\u5C55\u793A"),
            createBulletItem("\u623F\u95F4\u56FE\u7247\uFF1A\u6BCF\u4E2A\u623F\u95F4\u53EF\u5355\u72EC\u4E0A\u4F20\u5B9E\u666F\u56FE\u7247"),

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
                    new TableRow({ cantSplit: true, children: [createCell("C\u7AEF\u5C0F\u7A0B\u5E8F\u63D0\u4EA4", 25), createCell("C\u7AEF\u7528\u6237\u5728\u623F\u6E90\u8BE6\u60C5\u9875\u63D0\u4EA4\u59D4\u6258", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u5458\u5DE5\u624B\u52A8\u5F55\u5165", 25), createCell("\u5458\u5DE5\u901A\u8FC7\u7535\u8BDD\u3001\u5FAE\u4FE1\u7B49\u65B9\u5F0F\u83B7\u5BA2\u540E\u624B\u52A8\u5F55\u5165", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u5E73\u53F0\u5BFC\u5165", 25), createCell("\u5E73\u53F0\u65B9\u7EDF\u4E00\u6536\u96C6\u7684\u59D4\u6258\u6570\u636E", 75)] })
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
                    new TableRow({ cantSplit: true, children: [createCell("\u610F\u5411\u623F\u578B", 25), createCell("\u5BA2\u6237\u671F\u671B\u7684\u623F\u578B", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u79DF\u91D1\u9884\u7B97", 25), createCell("\u5BA2\u6237\u7684\u9884\u7B97\u8303\u56F4", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u5165\u4F4F\u65F6\u95F4", 25), createCell("\u8BA1\u5212\u5165\u4F4F\u65F6\u95F4", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u59D4\u6258\u72B6\u6001", 25), createCell("\u5F85\u8DDF\u8FDB/\u8DDF\u8FDB\u4E2D/\u5DF2\u6210\u4EA4/\u5DF2\u5931\u6548", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u5173\u8054\u623F\u6E90", 25), createCell("\u5BA2\u6237\u6709\u610F\u5411\u7684\u623F\u6E90\uFF0C\u53EF\u5173\u8054\u591A\u6761", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u8DDF\u8FDB\u8BB0\u5F55", 25), createCell("\u8DDF\u8FDB\u8FC7\u7A0B\u7684\u6587\u5B57\u8BB0\u5F55", 75)] })
                ]
            }),

            // --- 4.5 营销推广模块 ---
            createHeading("4.5 \u8425\u9500\u63A8\u5E7F\u6A21\u5757", 2),
            createParagraph("\u8425\u9500\u63A8\u5E7F\u6A21\u5757\u5305\u542B\u7ADE\u4EF7\u6392\u540D\u3001\u7F6E\u9876\u63A8\u5E7F\u3001\u63A8\u5E7F\u9884\u7B97\u7BA1\u7406\u3001\u63A8\u5E7F\u6548\u679C\u5206\u6790\u56DB\u4E2A\u5B50\u6A21\u5757\u3002"),

            createHeading("4.5.1 \u7ADE\u4EF7\u6392\u540D", 3),
            createParagraph("\u529F\u80FD\u8BF4\u660E\uFF1A\u8BBE\u7F6E\u623F\u6E90\u5173\u952E\u8BCD\u51FA\u4EF7\uFF0C\u53C2\u4E0EC\u7AEF\u641C\u7D22\u7ED3\u679C\u7ADE\u4EF7\u6392\u5E8F\u3002\u4F18\u5148\u7EA7\uFF1AP0"),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5B57\u6BB5", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u8BF4\u660E", 75, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [createCell("\u63A8\u5E7F\u623F\u6E90", 25), createCell("\u9009\u62E9\u8981\u53C2\u4E0E\u7ADE\u4EF7\u7684\u623F\u6E90", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u5173\u952E\u8BCD", 25), createCell("\u8BBE\u7F6E\u7ADE\u4EF7\u5173\u952E\u8BCD\uFF08\u5982\u201C\u8FD1\u5730\u94C1\u201D\u3001\u201C\u7CBE\u88C5\u4FEE\u201D\u7B49\uFF09", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u51FA\u4EF7\u91D1\u989D", 25), createCell("\u6BCF\u6B21\u70B9\u51FB\u613F\u610F\u652F\u4ED8\u7684\u91D1\u989D", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u6392\u540D\u89C4\u5219", 25), createCell("\u51FA\u4EF7\u8D8A\u9AD8\uFF0C\u5728C\u7AEF\u641C\u7D22\u7ED3\u679C\u4E2D\u6392\u540D\u8D8A\u9760\u524D", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u8BA1\u8D39\u65B9\u5F0F", 25), createCell("\u6309\u70B9\u51FB\u8BA1\u8D39\uFF08CPC\uFF09\uFF0C\u7528\u6237\u70B9\u51FB\u65F6\u6263\u8D39", 75)] })
                ]
            }),

            createHeading("4.5.2 \u7F6E\u9876\u63A8\u5E7F", 3),
            createParagraph("\u529F\u80FD\u8BF4\u660E\uFF1A\u8D2D\u4E70\u623F\u6E90\u7F6E\u9876\u670D\u52A1\uFF0C\u5728\u5206\u7C7B\u5217\u8868\u4E2D\u7F6E\u9876\u5C55\u793A\u3002\u4F18\u5148\u7EA7\uFF1AP0"),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5B57\u6BB5", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u8BF4\u660E", 75, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [createCell("\u63A8\u5E7F\u623F\u6E90", 25), createCell("\u9009\u62E9\u8981\u7F6E\u9876\u7684\u623F\u6E90", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u7F6E\u9876\u4F4D\u7F6E", 25), createCell("\u9009\u62E9\u7F6E\u9876\u5C55\u793A\u7684\u5206\u7C7B\u5217\u8868\u4F4D\u7F6E", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u8BA1\u8D39\u65B9\u5F0F", 25), createCell("\u6309\u65F6\u6BB5\u8BA1\u8D39/\u6309\u5929\u8BA1\u8D39\uFF08CPD\uFF09", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u7F6E\u9876\u65F6\u957F", 25), createCell("\u8BBE\u7F6E\u7F6E\u9876\u6301\u7EED\u65F6\u95F4\uFF08\u598224\u5C0F\u65F6\u30013\u5929\u7B49\uFF09", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u7F6E\u9876\u8D39\u7528", 25), createCell("\u6839\u636E\u7F6E\u9876\u4F4D\u7F6E\u548C\u65F6\u957F\u8BA1\u7B97\u8D39\u7528", 75)] })
                ]
            }),

            createHeading("4.5.3 \u63A8\u5E7F\u9884\u7B97\u7BA1\u7406", 3),
            createParagraph("\u529F\u80FD\u8BF4\u660E\uFF1A\u8BBE\u7F6E\u65E5\u9884\u7B97/\u603B\u9884\u7B97\uFF0C\u67E5\u770B\u63A8\u5E7F\u6D88\u8017\u660E\u7EC6\u3002\u4F18\u5148\u7EA7\uFF1AP0"),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5B57\u6BB5", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u8BF4\u660E", 75, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [createCell("\u65E5\u9884\u7B97", 25), createCell("\u6BCF\u5929\u6700\u9AD8\u6D88\u8017\u91D1\u989D\uFF0C\u8D85\u8FC7\u81EA\u52A8\u6682\u505C\u63A8\u5E7F", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u603B\u9884\u7B97", 25), createCell("\u63A8\u5E7F\u8BA1\u5212\u7684\u603B\u9884\u7B97\u91D1\u989D", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u8D26\u6237\u4F59\u989D", 25), createCell("\u5546\u5BB6\u5728\u5E73\u53F0\u9884\u5B58\u7684\u63A8\u5E7F\u8D39\u7528", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u6D88\u8017\u660E\u7EC6", 25), createCell("\u6BCF\u7B14\u6D88\u8D39\u7684\u8BE6\u7EC6\u8BB0\u5F55\uFF08\u65F6\u95F4\u3001\u623F\u6E90\u3001\u91D1\u989D\u3001\u7C7B\u578B\uFF09", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u5145\u503C\u8BB0\u5F55", 25), createCell("\u8D26\u6237\u5145\u503C\u5386\u53F2\u8BB0\u5F55", 75)] })
                ]
            }),

            createHeading("4.5.4 \u63A8\u5E7F\u6548\u679C\u5206\u6790", 3),
            createParagraph("\u529F\u80FD\u8BF4\u660E\uFF1A\u67E5\u770B\u5404\u623F\u6E90\u63A8\u5E7F\u6570\u636E\uFF08\u66DD\u5149\u91CF\u3001\u70B9\u51FB\u91CF\u3001\u54A8\u8BE2\u91CF\u3001\u6210\u4EA4\u8F6C\u5316\uFF09\u3002\u4F18\u5148\u7EA7\uFF1AP1"),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u6307\u6807", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u8BF4\u660E", 75, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [createCell("\u66DD\u5149\u91CF", 25), createCell("\u63A8\u5E7F\u623F\u6E90\u5728C\u7AEF\u88AB\u5C55\u793A\u7684\u6B21\u6570", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u70B9\u51FB\u91CF", 25), createCell("C\u7AEF\u7528\u6237\u70B9\u51FB\u63A8\u5E7F\u623F\u6E90\u7684\u6B21\u6570", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u70B9\u51FB\u7387", 25), createCell("\u70B9\u51FB\u91CF/\u66DD\u5149\u91CF\uFF0C\u53CD\u6620\u623F\u6E90\u5438\u5F15\u529B", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u54A8\u8BE2\u91CF", 25), createCell("\u70B9\u51FB\u540E\u53D1\u8D77\u5728\u7EBF\u54A8\u8BE2\u7684\u6B21\u6570", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u59D4\u6258\u8F6C\u5316", 25), createCell("\u70B9\u51FB\u540E\u63D0\u4EA4\u59D4\u6258\u7684\u6570\u91CF", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u6210\u4EA4\u8F6C\u5316", 25), createCell("\u6700\u7EC8\u6210\u4EA4\u7684\u8BA2\u5355\u6570\u91CF", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u6D88\u8017\u91D1\u989D", 25), createCell("\u672C\u6B21\u63A8\u5E7F\u5B9E\u9645\u6D88\u8017\u7684\u8D39\u7528", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u6295\u5165\u4EA7\u51FA\u6BD4", 25), createCell("\u6210\u4EA4\u91D1\u989D/\u6D88\u8017\u91D1\u989D\uFF0C\u8BC4\u4F30\u63A8\u5E7F\u6548\u679C", 75)] })
                ]
            }),

            // --- 4.6 平台规则配置 ---
            createHeading("4.6 \u5E73\u53F0\u89C4\u5219\u914D\u7F6E\u6A21\u5757", 2),
            createParagraph("\u5E73\u53F0\u89C4\u5219\u914D\u7F6E\u7531\u5E73\u53F0\u7BA1\u7406\u5458\u64CD\u4F5C\uFF0C\u7528\u4E8E\u8BBE\u7F6E\u5E73\u53F0\u8FD0\u8425\u89C4\u5219\u3002"),

            createHeading("4.6.1 \u8425\u9500\u89C4\u5219\u914D\u7F6E", 3),
            createParagraph("\u529F\u80FD\u8BF4\u660E\uFF1A\u914D\u7F6E\u7ADE\u4EF7\u6392\u540D\u89C4\u5219\u3001\u63A8\u5E7F\u8D39\u7528\u533A\u95F4\u3001\u7F6E\u9876\u89C4\u5219\u3002\u4F18\u5148\u7EA7\uFF1AP0"),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u914D\u7F6E\u9879", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u8BF4\u660E", 75, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [createCell("\u7ADE\u4EF7\u6392\u540D\u89C4\u5219", 25), createCell("\u8BBE\u7F6E\u6700\u4F4E\u51FA\u4EF7\u3001\u51FA\u4EF7\u6B65\u957F\u3001\u6392\u540D\u7B97\u6CD5\u7B49", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u63A8\u5E7F\u8D39\u7528\u533A\u95F4", 25), createCell("\u8BBE\u7F6E\u70B9\u51FB\u5355\u4EF7\u8303\u56F4\uFF08\u59820.5-5\u5143/\u70B9\u51FB\uFF09\u3001\u7F6E\u9876\u8D39\u7528\u6807\u51C6", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u7F6E\u9876\u89C4\u5219", 25), createCell("\u8BBE\u7F6E\u7F6E\u9876\u4F4D\u7F6E\u6570\u91CF\u3001\u7F6E\u9876\u65F6\u957F\u9650\u5236\u3001\u91CD\u590D\u7F6E\u9876\u89C4\u5219", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u6392\u540D\u6743\u91CD", 25), createCell("\u8BBE\u7F6E\u4E0D\u540C\u56E0\u7D20\u5BF9\u6392\u540D\u7684\u5F71\u54CD\u6743\u91CD\uFF08\u51FA\u4EF7\u3001\u65B0\u9C9C\u5EA6\u3001\u8BC4\u5206\u7B49\uFF09", 75)] })
                ]
            }),

            createHeading("4.6.2 \u62BD\u4F63\u6BD4\u4F8B\u8BBE\u7F6E", 3),
            createParagraph("\u529F\u80FD\u8BF4\u660E\uFF1A\u8BBE\u7F6E\u5E73\u53F0\u5BF9\u4E0D\u540C\u5546\u5BB6\u7B49\u7EA7/\u4E1A\u52A1\u7C7B\u578B\u7684\u62BD\u4F63\u6BD4\u4F8B\u3002\u4F18\u5148\u7EA7\uFF1AP0"),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u914D\u7F6E\u9879", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u8BF4\u660E", 75, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [createCell("\u5546\u5BB6\u7B49\u7EA7\u62BD\u4F63", 25), createCell("\u4E0D\u540C\u5546\u5BB6\u7B49\u7EA7\uFF08\u666E\u901A/VIP/\u5408\u4F5C\u4F19\u4F34\uFF09\u8BBE\u7F6E\u4E0D\u540C\u62BD\u4F63\u6BD4\u4F8B", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u4E1A\u52A1\u7C7B\u578B\u62BD\u4F63", 25), createCell("\u4E0D\u540C\u4E1A\u52A1\u7C7B\u578B\uFF08\u6574\u79DF/\u5408\u79DF/\u77ED\u79DF\uFF09\u8BBE\u7F6E\u4E0D\u540C\u62BD\u4F63\u6BD4\u4F8B", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u9636\u68AF\u62BD\u4F63", 25), createCell("\u6839\u636E\u4EA4\u6613\u91D1\u989D\u533A\u95F4\u8BBE\u7F6E\u9636\u68AF\u5F0F\u62BD\u4F63\u6BD4\u4F8B", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u7ED3\u7B97\u5468\u671F", 25), createCell("\u8BBE\u7F6E\u62BD\u4F63\u7ED3\u7B97\u5468\u671F\uFF08\u6708\u7ED3/\u5B63\u7ED3/\u5E74\u7ED3\uFF09", 75)] })
                ]
            }),

            createHeading("4.6.3 \u623F\u6E90\u53D1\u5E03\u89C4\u8303", 3),
            createParagraph("\u529F\u80FD\u8BF4\u660E\uFF1A\u8BBE\u7F6E\u623F\u6E90\u53D1\u5E03\u7684\u89C4\u8303\u8981\u6C42\u3002\u4F18\u5148\u7EA7\uFF1AP0"),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u914D\u7F6E\u9879", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u8BF4\u660E", 75, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [createCell("\u5FC5\u586B\u5B57\u6BB5", 25), createCell("\u8BBE\u7F6E\u623F\u6E90\u53D1\u5E03\u65F6\u7684\u5FC5\u586B\u5B57\u6BB5\u8981\u6C42", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u56FE\u7247\u8981\u6C42", 25), createCell("\u8BBE\u7F6E\u6700\u5C11\u56FE\u7247\u6570\u91CF\u3001\u56FE\u7247\u5C3A\u5BF8\u8981\u6C42", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u6587\u5B57\u8981\u6C42", 25), createCell("\u8BBE\u7F6E\u623F\u6E90\u63CF\u8FF0\u6700\u5C11\u5B57\u6570\u3001\u7981\u7528\u8BCD\u8FC7\u6EE4", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u5BA1\u6838\u89C4\u5219", 25), createCell("\u8BBE\u7F6E\u623F\u6E90\u662F\u5426\u9700\u8981\u5BA1\u6838\u540E\u4E0A\u7EBF", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u8FDD\u89C4\u5904\u7406", 25), createCell("\u8BBE\u7F6E\u8FDD\u89C4\u623F\u6E90\u7684\u5904\u7406\u65B9\u5F0F\uFF08\u4E0B\u67B6/\u8B66\u544A/\u7981\u8A00\uFF09", 75)] })
                ]
            }),

            // --- 4.7 数据监控中心 ---
            createHeading("4.7 \u6570\u636E\u76D1\u63A7\u4E2D\u5FC3", 2),
            createParagraph("\u6570\u636E\u76D1\u63A7\u4E2D\u5FC3\u63D0\u4F9B\u5E73\u53F0\u8FD0\u8425\u6570\u636E\u7684\u5B9E\u65F6\u5C55\u793A\u548C\u5206\u6790\u3002"),

            createHeading("4.7.1 \u8FD0\u8425\u5927\u5C4F", 3),
            createParagraph("\u529F\u80FD\u8BF4\u660E\uFF1A\u5B9E\u65F6\u5C55\u793A\u5E73\u53F0\u6838\u5FC3\u8FD0\u8425\u6307\u6807\u3002\u4F18\u5148\u7EA7\uFF1AP0"),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u6307\u6807", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u8BF4\u660E", 75, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [createCell("GMV", 25), createCell("\u5E73\u53F0\u603B\u4EA4\u6613\u989D\uFF08\u79DF\u91D1\u603B\u989D\uFF09", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u8BA2\u5355\u91CF", 25), createCell("\u6210\u4EA4\u8BA2\u5355\u603B\u6570", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u7528\u6237\u6570", 25), createCell("\u5E73\u53F0\u6CE8\u518C\u7528\u6237\u6570\u3001\u6D3B\u8DC3\u7528\u6237\u6570", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u623F\u6E90\u6570", 25), createCell("\u5E73\u53F0\u603B\u623F\u6E90\u6570\u3001\u5728\u79DF\u623F\u6E90\u6570", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u5546\u5BB6\u6570", 25), createCell("\u5165\u9A7B\u5546\u5BB6\u6570\u3001\u6D3B\u8DC3\u5546\u5BB6\u6570", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u8F6C\u5316\u7387", 25), createCell("\u59D4\u6258\u8F6C\u5316\u7387\u3001\u770B\u623F\u8F6C\u5316\u7387\u3001\u6210\u4EA4\u8F6C\u5316\u7387", 75)] })
                ]
            }),

            createHeading("4.7.2 \u8D22\u52A1\u62A5\u8868", 3),
            createParagraph("\u529F\u80FD\u8BF4\u660E\uFF1A\u5E73\u53F0\u6536\u5165\u3001\u5206\u6210\u7ED3\u7B97\u3001\u5546\u5BB6\u7ED3\u7B97\u5BF9\u8D26\u3002\u4F18\u5148\u7EA7\uFF1AP0"),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u62A5\u8868\u7C7B\u578B", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u8BF4\u660E", 75, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [createCell("\u5E73\u53F0\u6536\u5165\u62A5\u8868", 25), createCell("\u5E73\u53F0\u603B\u6536\u5165\u3001\u63A8\u5E7F\u6536\u5165\u3001\u62BD\u4F63\u6536\u5165\u7B49", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u5206\u6210\u7ED3\u7B97\u62A5\u8868", 25), createCell("\u5E73\u53F0\u4E0E\u5546\u5BB6\u7684\u5206\u6210\u7ED3\u7B97\u660E\u7EC6", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u5546\u5BB6\u7ED3\u7B97\u5BF9\u8D26", 25), createCell("\u5404\u5546\u5BB6\u7684\u7ED3\u7B97\u72B6\u6001\u3001\u5F85\u7ED3\u7B97\u91D1\u989D\u3001\u5DF2\u7ED3\u7B97\u91D1\u989D", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u652F\u51FA\u660E\u7EC6", 25), createCell("\u5E73\u53F0\u8FD0\u8425\u6210\u672C\u3001\u63A8\u5E7F\u8FD4\u70B9\u3001\u5176\u4ED6\u652F\u51FA", 75)] })
                ]
            }),

            createHeading("4.7.3 \u64CD\u4F5C\u65E5\u5FD7", 3),
            createParagraph("\u529F\u80FD\u8BF4\u660E\uFF1A\u8BB0\u5F55\u5E73\u53F0\u548C\u5546\u5BB6\u7684\u5173\u952E\u64CD\u4F5C\uFF0C\u4FBF\u4E8E\u5BA1\u8BA1\u8FFD\u6EAF\u3002\u4F18\u5148\u7EA7\uFF1AP0"),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                columnWidths: [2500, 7500],
                rows: [
                    new TableRow({ cantSplit: true, children: [
                        createCell("\u5B57\u6BB5", 25, { shading: "E8F4FD", bold: true }),
                        createCell("\u8BF4\u660E", 75, { shading: "E8F4FD", bold: true })
                    ]}),
                    new TableRow({ cantSplit: true, children: [createCell("\u64CD\u4F5C\u4EBA", 25), createCell("\u6267\u884C\u64CD\u4F5C\u7684\u7528\u6237\u59D3\u540D\u3001\u89D2\u8272\u3001\u6240\u5C5E\u5546\u5BB6", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u64CD\u4F5C\u65F6\u95F4", 25), createCell("\u64CD\u4F5C\u53D1\u751F\u7684\u65F6\u95F4", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u64CD\u4F5C\u7C7B\u578B", 25), createCell("\u64CD\u4F5C\u5206\u7C7B\uFF08\u65B0\u589E/\u7F16\u8F91/\u5220\u9664/\u5BA1\u6838/\u5BFC\u51FA\u7B49\uFF09", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u64CD\u4F5C\u5BF9\u8C61", 25), createCell("\u88AB\u64CD\u4F5C\u7684\u6570\u636E\u7C7B\u578B\uFF08\u623F\u6E90/\u5BA2\u6237/\u8BA2\u5355\u7B49\uFF09", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u64CD\u4F5C\u5185\u5BB9", 25), createCell("\u5177\u4F53\u7684\u64CD\u4F5C\u52A8\u4F5C\u63CF\u8FF0", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("\u64CD\u4F5C\u524D\u540E\u5BF9\u6BD4", 25), createCell("\u8BB0\u5F55\u6570\u636E\u4FEE\u6539\u524D\u540E\u7684\u5DEE\u5F02", 75)] }),
                    new TableRow({ cantSplit: true, children: [createCell("IP\u5730\u5740", 25), createCell("\u64CD\u4F5C\u8005\u7684IP\u5730\u5740", 75)] })
                ]
            }),

            // --- 4.8 平台运营支撑 ---
            createHeading("4.8 \u5E73\u53F0\u8FD0\u8425\u652F\u6491\u6A21\u5757", 2),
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
            createBulletItem("\u5E73\u53F0\u7EA7\u6743\u9650\uFF1A\u5E73\u53F0\u7BA1\u7406\u5458\u72EC\u6709\uFF0C\u5982\u5546\u5BB6\u5165\u9A7B\u5BA1\u6838\u3001\u5E73\u53F0\u89C4\u5219\u914D\u7F6E\u3001\u6570\u636E\u76D1\u63A7"),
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

            createHeading("6.3 \u59D4\u6258\u5904\u7406\u6D41\u7A0B", 2),
            new Paragraph({
                children: [new TextRun({ text: "C\u7AEF\u63D0\u4EA4\u59D4\u6258 \u2192 \u7CFB\u7EDF\u901A\u77E5\u5546\u5BB6 \u2192 \u5546\u5BB6\u5206\u914D\u5458\u5DE5 \u2192 \u5458\u5DE5\u8DDF\u8FDB\u8054\u7CFB \u2192 \u9884\u7EA6\u770B\u623F \u2192 \u6210\u4EA4\u7B7E\u7EA6", font: fonts, size: 22 })],
                spacing: { before: 80, after: 80 }
            }),

            createHeading("6.4 \u8425\u9500\u63A8\u5E7F\u6D41\u7A0B", 2),
            new Paragraph({
                children: [new TextRun({ text: "\u521B\u5EFA\u63A8\u5E7F\u8BA1\u5212 \u2192 \u9009\u62E9\u623F\u6E90 \u2192 \u8BBE\u7F6E\u51FA\u4EF7/\u7F6E\u9876\u4F4D\u7F6E \u2192 \u8BBE\u7F6E\u9884\u7B97 \u2192 \u4E0A\u7EBF\u63A8\u5E7F \u2192 \u6548\u679C\u5206\u6790", font: fonts, size: 22 })],
                spacing: { before: 80, after: 80 }
            }),

            // ========== 第七章：外部系统集成 ==========
            createHeading("7. \u5916\u90E8\u7CFB\u7EDF\u96C6\u6210", 1),
            createHeading("7.1 \u697C\u76D8\u5B57\u5178\u7CFB\u7EDF\uFF08\u7B2C\u4E09\u65B9\u63A5\u5165\uFF09", 2),
            createParagraph("\u7CFB\u7EDF\u63A5\u5165\u7B2C\u4E09\u65B9\u697C\u76D8\u5B57\u5178\u7CFB\u7EDF\uFF0C\u63D0\u4F9B\u6807\u51C6\u5316\u7684\u697C\u76D8\u5730\u5740\u6570\u636E\u670D\u52A1\u3002\u697C\u76D8\u5B57\u5178\u7CFB\u7EDF\u4E3A\u5DF2\u6709\u7CFB\u7EDF\uFF0C\u672C\u7CFB\u7EDF\u4EC5\u505A\u96C6\u6210\u5BF9\u63A5\uFF0C\u4E0D\u8D1F\u8D23\u697C\u76D8\u6570\u636E\u7684\u7EF4\u62A4\u548C\u7BA1\u7406\u3002"),

            createHeading("7.1.1 \u96C6\u6210\u80FD\u529B", 3),
            createBulletItem("\u57CE\u5E02\u5217\u8868\u67E5\u8BE2\uFF1A\u83B7\u53D6\u7701/\u5E02/\u533A\u7EA7\u8054\u6570\u636E"),
            createBulletItem("\u697C\u76D8\u641C\u7D22\uFF1A\u6839\u636E\u5173\u952E\u8BCD\u641C\u7D22\u697C\u76D8/\u5C0F\u533A"),
            createBulletItem("\u697C\u680B\u3001\u5355\u5143\u3001\u697C\u5C42\u3001\u623F\u53F7\u5217\u8868\u67E5\u8BE2"),
            createBulletItem("\u623F\u53F7\u8BE6\u60C5\uFF1A\u83B7\u53D6\u623F\u53F7\u7684\u8BE6\u7EC6\u4FE1\u606F\uFF08\u9762\u79EF\u3001\u6237\u578B\u3001\u671D\u5411\u3001\u5750\u6807\u7B49\uFF09"),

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
                        createCell("\u697C\u76D8\u5730\u5740\u6570\u636E\u901A\u8FC7API\u540C\u6B65\u81F3C\u7AEF", 54)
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
    fs.writeFileSync('f:\\xiangdidi\\公寓管理系统产品框架设计V1.1.docx', buffer);
    console.log('文档已生成：公寓管理系统产品框架设计V1.1.docx');
}).catch(err => {
    console.error('生成失败：', err);
});
