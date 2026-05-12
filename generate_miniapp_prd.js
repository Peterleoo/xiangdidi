const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, 
        AlignmentType, BorderStyle, WidthType, ShadingType, HeadingLevel, PageBreak } = require('docx');
const fs = require('fs');

// 创建标题
function createHeading(text, level) {
    const sizes = { 1: 36, 2: 28, 3: 24 };
    return new Paragraph({
        children: [new TextRun({ text, bold: true, size: sizes[level] || 24, font: { ascii: 'Arial', eastAsia: 'Microsoft YaHei' } })],
        spacing: { before: 400, after: 200 },
        heading: level === 1 ? HeadingLevel.HEADING_1 : level === 2 ? HeadingLevel.HEADING_2 : HeadingLevel.HEADING_3,
    });
}

// 创建正文段落
function createParagraph(text, options = {}) {
    const { bold = false, bullet = false } = options;
    return new Paragraph({
        children: [new TextRun({ text, bold, size: 21, font: { ascii: 'Arial', eastAsia: 'Microsoft YaHei' } })],
        spacing: { before: 100, after: 100 },
        bullet: bullet ? { level: 0 } : undefined,
    });
}

// 创建二级标题段落
function createSubParagraph(text) {
    return new Paragraph({
        children: [new TextRun({ text, bold: true, size: 21, font: { ascii: 'Arial', eastAsia: 'Microsoft YaHei' } })],
        spacing: { before: 150, after: 100 },
    });
}

// 创建数据字典表格
function createDataDictTable(fields) {
    const colWidths = [1800, 1200, 1800, 2600, 700, 2200];
    const cellBorders = {
        top: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' },
        bottom: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' },
        left: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' },
        right: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' },
    };

    const headerTexts = ['字段', '类型', '来源', '说明', '必填', '备注'];
    const headerRow = new TableRow({
        children: headerTexts.map((text, i) => new TableCell({
            shading: { fill: 'E8E8E8', type: ShadingType.CLEAR },
            borders: cellBorders,
            width: { size: colWidths[i], type: WidthType.DXA },
            children: [new Paragraph({ 
                alignment: AlignmentType.CENTER,
                spacing: { before: 80, after: 80 },
                children: [new TextRun({ text, bold: true, size: 20, font: { ascii: 'Arial', eastAsia: 'Microsoft YaHei' } })] 
            })],
        })),
    });

    const dataRows = fields.map(field => new TableRow({
        children: field.map((cell, colIdx) => new TableCell({
            borders: cellBorders,
            width: { size: colWidths[colIdx], type: WidthType.DXA },
            children: [new Paragraph({ 
                alignment: colIdx === 4 ? AlignmentType.CENTER : AlignmentType.LEFT,
                spacing: { before: 60, after: 60 },
                children: [new TextRun({ text: cell, size: 20, font: { ascii: 'Arial', eastAsia: 'Microsoft YaHei' } })] 
            })],
        })),
    }));

    return new Table({ 
        rows: [headerRow, ...dataRows],
        width: { size: 100, type: WidthType.PERCENTAGE },
    });
}

// 创建筛选条件表格
function createFilterTable(items) {
    const cellBorders = {
        top: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' },
        bottom: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' },
        left: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' },
        right: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' },
    };

    const headerRow = new TableRow({
        children: ['筛选项', '选项'].map(text => new TableCell({
            shading: { fill: 'E8E8E8', type: ShadingType.CLEAR },
            borders: cellBorders,
            width: { size: 2000, type: WidthType.DXA },
            children: [new Paragraph({ 
                alignment: AlignmentType.CENTER,
                children: [new TextRun({ text, bold: true, size: 20, font: { ascii: 'Arial', eastAsia: 'Microsoft YaHei' } })] 
            })],
        })),
    });

    const dataRows = items.map(item => new TableRow({
        children: [item[0], item[1]].map((cell, colIdx) => new TableCell({
            borders: cellBorders,
            width: { size: colIdx === 0 ? 2000 : 7360, type: WidthType.DXA },
            children: [new Paragraph({ 
                children: [new TextRun({ text: cell, size: 20, font: { ascii: 'Arial', eastAsia: 'Microsoft YaHei' } })] 
            })],
        })),
    }));

    return new Table({ 
        rows: [headerRow, ...dataRows],
        width: { size: 100, type: WidthType.PERCENTAGE },
    });
}

const doc = new Document({
    styles: {
        default: {
            document: {
                run: { font: { ascii: 'Arial', eastAsia: 'Microsoft YaHei' }, size: 24 }
            }
        }
    },
    sections: [{
        properties: {
            page: { size: { width: 12240, height: 15840 } }
        },
        children: [
            // 封面
            new Paragraph({
                children: [new TextRun({ text: '象滴滴小程序产品需求文档（PRD）', bold: true, size: 48, font: { ascii: 'Arial', eastAsia: 'Microsoft YaHei' } })],
                alignment: AlignmentType.CENTER,
                spacing: { before: 2000, after: 400 },
            }),
            new Paragraph({
                children: [new TextRun({ text: '版本号：V1.0', size: 28, font: { ascii: 'Arial', eastAsia: 'Microsoft YaHei' }, color: '666666' })],
                alignment: AlignmentType.CENTER,
                spacing: { after: 200 },
            }),
            
            // 版本记录表
            new Paragraph({
                children: [new TextRun({ text: '版本记录', bold: true, size: 24, font: { ascii: 'Arial', eastAsia: 'Microsoft YaHei' } })],
                spacing: { before: 400, after: 200 },
            }),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                rows: [
                    new TableRow({
                        children: ['版本号', '日期', '修改人', '修改内容'].map(text => new TableCell({
                            shading: { fill: 'E8E8E8', type: ShadingType.CLEAR },
                            borders: { top: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' }, bottom: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' }, left: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' }, right: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' } },
                            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text, bold: true, size: 20, font: { ascii: 'Arial', eastAsia: 'Microsoft YaHei' } })] })],
                        })),
                    }),
                    new TableRow({
                        children: ['V1.0', '2026-05-11', '产品团队', '初稿'].map(text => new TableCell({
                            borders: { top: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' }, bottom: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' }, left: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' }, right: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' } },
                            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text, size: 20, font: { ascii: 'Arial', eastAsia: 'Microsoft YaHei' } })] })],
                        })),
                    }),
                ],
            }),
            
            new Paragraph({ children: [new PageBreak()] }),
            
            // ==================== 一、产品概述 ====================
            createHeading('一、产品概述', 1),
            
            createHeading('1.1 产品背景', 2),
            createParagraph('象滴滴是面向租房市场的品质房源平台，为C端用户提供真实、可靠的房源信息展示和租房服务。小程序作为用户端核心入口，承载房源浏览、搜索筛选、在线咨询、预约看房等核心功能。'),
            
            createHeading('1.2 产品定位', 2),
            createParagraph('• 目标用户：有租房需求的年轻白领、毕业生、外来务工人员'),
            createParagraph('• 核心价值：真实房源、便捷搜索、在线咨询、预约看房'),
            createParagraph('• 产品特色：微信小程序轻量化、房源核验保障、即时通讯'),
            
            createHeading('1.3 产品目标', 2),
            createParagraph('• 用户增长：吸引更多用户使用小程序，提升DAU、MAU'),
            createParagraph('• 转化提升：提高用户从浏览到咨询的转化率'),
            createParagraph('• 用户留存：提升用户粘性和复访率，优化次日留存、7日留存'),
            
            new Paragraph({ children: [new PageBreak()] }),
            
            // ==================== 二、产品描述 ====================
            createHeading('二、产品描述（做什么）', 1),
            
            createHeading('2.1 产品需求描述', 2),
            createParagraph('象滴滴小程序主要包含以下核心功能模块：'),
            createParagraph('• 首页：Banner展示、分类导航、瀑布流房源推荐、产品入驻入口'),
            createParagraph('• 搜索：关键词搜索、搜索历史、热门搜索'),
            createParagraph('• 列表：多条件筛选（区域/商圈/地铁/价格/户型）、排序、房源卡片'),
            createParagraph('• 详情：房源信息、价格明细、配套设施、小区信息、收藏、咨询'),
            createParagraph('• 消息：聊天列表、在线咨询、系统通知'),
            createParagraph('• 个人中心：用户信息、我的收藏、我的预约、隐私协议、关于'),
            createParagraph('• 产品入驻：入驻申请表单、入驻流程引导、入驻优势展示'),
            
            createHeading('2.2 产品整体流程', 2),
            createHeading('2.2.1 主流程', 3),
            createParagraph('用户打开小程序 → 浏览首页推荐 → 搜索/筛选房源 → 查看详情 → 咨询/预约 → 收藏/分享'),
            
            createHeading('2.2.2 用户旅程', 3),
            createParagraph('1. 发现房源：首页推荐 → 点击房源卡片 → 进入详情页'),
            createParagraph('2. 主动搜索：点击搜索框 → 输入关键词 → 查看搜索结果列表 → 进入详情页'),
            createParagraph('3. 筛选房源：列表页选择筛选条件 → 查看筛选结果 → 进入详情页'),
            createParagraph('4. 咨询房源：详情页点击咨询 → 进入聊天页 → 与经纪人沟通'),
            createParagraph('5. 预约看房：详情页点击预约 → 填写预约信息 → 提交预约'),
            
            createHeading('2.2.3 数据流图（DFD）', 3),
            createSubParagraph('【B端 → C端数据流】'),
            createParagraph('• 房源数据：B端发布 → 审核通过 → 同步至小程序展示'),
            createParagraph('• 经纪人信息：B端创建 → 小程序端聊天展示'),
            createParagraph('• 营销活动：B端配置 → 小程序端Banner/标签展示'),
            createSubParagraph('【C端 → B端数据流】'),
            createParagraph('• 用户咨询：聊天消息 → 回传B端IM商机管理'),
            createParagraph('• 预约看房：预约信息 → 回传B端预约管理'),
            createParagraph('• 用户行为：浏览、收藏、搜索 → 行为数据 → B端数据分析'),
            
            createHeading('2.3 全局说明', 2),
            createHeading('2.3.1 全局异常处理', 3),
            createParagraph('• 网络异常：Toast提示"网络连接失败，请检查网络"'),
            createParagraph('• 服务超时：Toast提示"请求超时，请稍后重试"'),
            createParagraph('• 数据为空：显示空状态页面，提供重新加载按钮'),
            createParagraph('• 图片加载失败：显示默认占位图'),
            
            createHeading('2.3.2 全局交互规范', 3),
            createParagraph('• 加载状态：显示骨架屏或loading动画'),
            createParagraph('• 下拉刷新：列表页支持下拉刷新'),
            createParagraph('• 上拉加载：列表页支持上拉加载更多'),
            createParagraph('• 操作反馈：Toast提示操作结果（1.5秒自动消失）'),
            createParagraph('• 页面切换：使用路由动画，支持左滑返回'),
            
            createHeading('2.4 功能清单', 2),
            createSubParagraph('【P0 - 核心功能】'),
            createParagraph('• 首页房源展示'),
            createParagraph('• 房源搜索'),
            createParagraph('• 房源列表（含筛选）'),
            createParagraph('• 房源详情'),
            createParagraph('• 在线咨询'),
            createParagraph('• 微信授权登录'),
            createSubParagraph('【P1 - 重要功能】'),
            createParagraph('• 房源收藏'),
            createParagraph('• 预约看房'),
            createParagraph('• 搜索历史'),
            createParagraph('• 消息通知'),
            createParagraph('• 个人中心'),
            createSubParagraph('【P2 - 优化功能】'),
            createParagraph('• VR看房'),
            createParagraph('• 地图找房'),
            createParagraph('• 分享功能'),
            
            new Paragraph({ children: [new PageBreak()] }),
            
            // ==================== 三、功能需求 ====================
            createHeading('三、功能需求（怎么做）', 1),
            
            // 3.1 首页
            createHeading('3.1 首页', 2),
            createHeading('3.1.1 描述', 3),
            createParagraph('首页是用户进入小程序后的第一个页面，展示平台核心价值主张和推荐房源。推荐房源采用贝壳风格的双列瀑布流布局，图片高度错落有致，提升浏览体验。页面底部提供产品入驻申请入口。'),
            createHeading('3.1.2 用户故事', 3),
            createParagraph('作为一个租房用户，我希望在首页能快速浏览推荐房源和热门房源，以便找到合适的租房选择。'),
            createHeading('3.1.3 前置条件', 3),
            createParagraph('• 用户打开小程序'),
            createHeading('3.1.4 后置条件', 3),
            createParagraph('• 用户进入详情页或搜索页'),
            createHeading('3.1.5 界面及交互', 3),
            createSubParagraph('界面元素：'),
            createParagraph('• 顶部导航：品牌名称"象滴滴" + 副标题"品质租房平台"'),
            createParagraph('• Banner区：品牌宣传图 + 房源预览 + 核验保障标签'),
            createParagraph('• 分类标签：全部/整租/合租/独栋/短租'),
            createParagraph('• 搜索区：城市选择 + 搜索框 + "查看房源"按钮'),
            createParagraph('• 推荐房源：双列瀑布流布局，图片高度错落有致，卡片包含标题/户型/标签/价格/位置'),
            createParagraph('• 产品入驻入口：蓝色图标 + "产品入驻申请"引导卡片'),
            createParagraph('• 底部Tab：首页/消息/我的'),
            createSubParagraph('交互说明：'),
            createParagraph('• 点击搜索框 → 跳转搜索页'),
            createParagraph('• 点击"查看房源"按钮 → 跳转列表页（展示全部房源）'),
            createParagraph('• 点击分类标签 → 筛选对应类型房源，瀑布流实时刷新'),
            createParagraph('• 点击瀑布流房源卡片 → 跳转房源详情页'),
            createParagraph('• 点击"产品入驻申请"入口 → 跳转入驻申请页'),
            createHeading('3.1.6 业务流程', 3),
            createParagraph('1. 用户打开小程序，进入首页'),
            createParagraph('2. 系统加载推荐房源数据'),
            createParagraph('3. 用户浏览或点击进入详情页'),
            createHeading('3.1.7 异常/分支流程', 3),
            createParagraph('• 数据加载失败：显示重试按钮'),
            createParagraph('• 网络异常：Toast提示"网络连接失败"'),
            createHeading('3.1.8 数据字典', 3),
            createDataDictTable([
                ['房源ID', 'Number', '系统生成', '房源唯一标识', '是', '-'],
                ['房源标题', 'String', 'B端录入', '房源名称', '是', '如"远东公寓 5室1厅"'],
                ['价格', 'Number', 'B端录入', '月租金', '是', '单位：元'],
                ['面积', 'Number', 'B端录入', '使用面积', '是', '单位：㎡'],
                ['户型', 'String', 'B端录入', '房间户型', '是', '如"5室1厅"'],
                ['朝向', 'String', 'B端录入', '房间朝向', '是', '东/南/西/北'],
                ['楼层', 'String', 'B端录入', '所在楼层', '是', '如"高/32层"'],
                ['图片', 'Array', 'B端上传', '房源图片列表', '是', 'JPG/PNG格式'],
                ['标签', 'Array', 'B端录入', '房源标签', '否', '如"有电梯"、"近地铁"'],
            ]),
            
            new Paragraph({ children: [new PageBreak()] }),
            
            // 3.2 搜索页
            createHeading('3.2 搜索页', 2),
            createHeading('3.2.1 描述', 3),
            createParagraph('搜索页提供房源搜索功能，支持关键词搜索，展示搜索历史和热门搜索词。'),
            createHeading('3.2.2 用户故事', 3),
            createParagraph('作为一个租房用户，我希望能够通过关键词快速搜索房源，以便找到符合我需求的房源。'),
            createHeading('3.2.3 前置条件', 3),
            createParagraph('• 用户点击首页搜索框'),
            createHeading('3.2.4 后置条件', 3),
            createParagraph('• 用户进入列表页查看搜索结果'),
            createHeading('3.2.5 界面及交互', 3),
            createSubParagraph('界面元素：'),
            createParagraph('• 搜索框：输入框 + 清除按钮 + 搜索按钮'),
            createParagraph('• 搜索历史：历史标签列表 + 清空按钮（最多10条）'),
            createParagraph('• 热门搜索：热门标签列表（运营配置）'),
            createSubParagraph('交互说明：'),
            createParagraph('• 输入关键词后点击搜索 → 跳转列表页'),
            createParagraph('• 点击历史/热门标签 → 直接跳转列表页搜索该词'),
            createParagraph('• 点击清空按钮 → 清空所有搜索历史'),
            createHeading('3.2.6 业务流程', 3),
            createParagraph('1. 用户进入搜索页'),
            createParagraph('2. 输入关键词或点击历史/热门标签'),
            createParagraph('3. 跳转列表页展示搜索结果'),
            createHeading('3.2.7 数据字典', 3),
            createDataDictTable([
                ['关键词', 'String', '用户输入', '搜索关键词', '是', '最长50字符'],
                ['搜索历史', 'Array', '本地存储', '历史搜索记录', '否', '最多10条'],
                ['热门搜索', 'Array', '后台配置', '热门搜索词', '否', '运营可配置'],
            ]),
            
            new Paragraph({ children: [new PageBreak()] }),
            
            // 3.3 列表页
            createHeading('3.3 列表页', 2),
            createHeading('3.3.1 描述', 3),
            createParagraph('列表页展示房源搜索结果，支持多维度筛选和排序，帮助用户快速定位目标房源。'),
            createHeading('3.3.2 用户故事', 3),
            createParagraph('作为一个租房用户，我希望能够通过筛选条件快速找到符合我预算、位置、户型需求的房源。'),
            createHeading('3.3.3 前置条件', 3),
            createParagraph('• 用户从首页或搜索页进入'),
            createHeading('3.3.4 后置条件', 3),
            createParagraph('• 用户进入房源详情页'),
            createHeading('3.3.5 界面及交互', 3),
            createSubParagraph('界面元素：'),
            createParagraph('• 筛选栏：区域/商圈/地铁/价格/户型/排序（吸顶）'),
            createParagraph('• 已选标签：筛选条件标签，可点击移除'),
            createParagraph('• 结果信息："找到X套房源"'),
            createParagraph('• 房源列表：房源卡片（图片+标题+价格+标签）'),
            createParagraph('• 空状态：无结果时显示提示'),
            createSubParagraph('交互说明：'),
            createParagraph('• 点击筛选项 → 展开下拉面板 → 选择选项 → 刷新列表'),
            createParagraph('• 地铁筛选支持二级展开：选择线路 → 展开站点列表 → 选择站点'),
            createParagraph('• 点击已选标签的✕ → 移除该筛选条件'),
            createParagraph('• 点击房源卡片 → 跳转详情页'),
            createHeading('3.3.6 筛选条件', 3),
            createFilterTable([
                ['区域', '不限/雨花区/天心区/岳麓区/芙蓉区/开福区/望城区'],
                ['商圈', '不限/东塘/窑岭/侯家塘/五一广场/溁湾镇/红星/高桥/梅溪湖/尖山湖'],
                ['地铁', '不限/1号线/2号线/4号线/6号线（支持选择具体站点）'],
                ['价格', '不限/500以下/500-700/700-1000/1000-1500/1500以上'],
                ['户型', '不限/一居/两居/三居及以上/合租'],
                ['排序', '默认/价格最低/价格最高/面积最大/最新发布'],
            ]),
            createHeading('3.3.7 业务流程', 3),
            createParagraph('1. 用户进入列表页'),
            createParagraph('2. 系统根据URL参数加载房源数据'),
            createParagraph('3. 用户可选择筛选条件'),
            createParagraph('4. 点击房源卡片进入详情页'),
            createHeading('3.3.8 异常/分支流程', 3),
            createParagraph('• 无搜索结果：显示空状态，提示"没有找到符合条件的房源"'),
            createParagraph('• 筛选条件过多：提示"筛选条件过于严格，建议放宽条件"'),
            createHeading('3.3.9 数据字典', 3),
            createDataDictTable([
                ['区域', 'String', '用户选择', '行政区筛选', '否', '如"雨花区"'],
                ['商圈', 'String', '用户选择', '商圈筛选', '否', '如"东塘"'],
                ['地铁线', 'String', '用户选择', '地铁线路', '否', '如"1号线"'],
                ['地铁站', 'String', '用户选择', '地铁站点', '否', '如"侯家塘站"'],
                ['价格区间', 'String', '用户选择', '价格筛选', '否', '如"500-700"'],
                ['户型', 'String', '用户选择', '户型筛选', '否', '如"一居"'],
                ['排序方式', 'String', '用户选择', '排序规则', '否', '如"price_asc"'],
            ]),
            
            new Paragraph({ children: [new PageBreak()] }),
            
            // 3.4 房源详情页
            createHeading('3.4 房源详情页', 2),
            createHeading('3.4.1 描述', 3),
            createParagraph('详情页展示房源完整信息，包括图片、价格、户型、配套设施、小区信息等，支持收藏和在线咨询。'),
            createHeading('3.4.2 用户故事', 3),
            createParagraph('作为一个租房用户，我希望能够查看房源的详细信息，包括价格、配套设施、小区环境等，以便决定是否咨询或预约看房。'),
            createHeading('3.4.3 前置条件', 3),
            createParagraph('• 用户从列表页或首页点击房源卡片进入'),
            createHeading('3.4.4 后置条件', 3),
            createParagraph('• 用户收藏房源或进入聊天页咨询'),
            createHeading('3.4.5 界面及交互', 3),
            createSubParagraph('界面元素：'),
            createParagraph('• 图片区：房源图片 + 图片类型切换（房间/小区）'),
            createParagraph('• 价格区：首月价/原价/优惠信息'),
            createParagraph('• 基本信息：户型/面积/朝向/楼层（四宫格）'),
            createParagraph('• 标签区：房源标签（合作公寓/电梯/近地铁等）'),
            createParagraph('• 位置信息：小区名 + 距地铁距离'),
            createParagraph('• 租住详情：租期/费用明细表（月付/季付）'),
            createParagraph('• 配套设施：设施图标列表（冰箱/洗衣机/空调等）'),
            createParagraph('• 小区信息：小区图片 + 建成年份'),
            createParagraph('• 房源核验：核验码 + 保障说明'),
            createParagraph('• 附近推荐：相似房源卡片'),
            createParagraph('• 底部操作栏：收藏 + 电话 + 咨询领券'),
            createSubParagraph('交互说明：'),
            createParagraph('• 点击收藏图标 → 收藏/取消收藏房源'),
            createParagraph('• 点击电话图标 → 拨打经纪人电话'),
            createParagraph('• 点击"咨询领券" → 跳转聊天页'),
            createHeading('3.4.6 业务流程', 3),
            createParagraph('1. 用户进入详情页'),
            createParagraph('2. 系统加载房源详情数据'),
            createParagraph('3. 用户浏览信息，可选择收藏或咨询'),
            createHeading('3.4.7 数据字典', 3),
            createDataDictTable([
                ['房源ID', 'Number', '系统生成', '房源唯一标识', '是', '-'],
                ['首月价', 'Number', '系统计算', '首月租金', '是', '优惠后价格'],
                ['原价', 'Number', 'B端录入', '月租金', '是', '-'],
                ['费用明细', 'Object', 'B端录入', '月付/季付价格', '是', '含服务费、押金'],
                ['配套设施', 'Array', 'B端录入', '房间设施', '否', '如冰箱、洗衣机'],
                ['核验码', 'String', '系统生成', '房源核验码', '是', '真实性保障'],
                ['收藏状态', 'Boolean', '本地存储', '是否已收藏', '否', '默认false'],
            ]),
            
            new Paragraph({ children: [new PageBreak()] }),
            
            // 3.5 消息页
            createHeading('3.5 消息页', 2),
            createHeading('3.5.1 描述', 3),
            createParagraph('消息页展示用户的聊天列表，包括与经纪人的对话和系统通知。'),
            createHeading('3.5.2 用户故事', 3),
            createParagraph('作为一个租房用户，我希望能够查看与经纪人的聊天记录，以便继续之前的咨询。'),
            createHeading('3.5.3 前置条件', 3),
            createParagraph('• 用户点击底部Tab"消息"'),
            createHeading('3.5.4 后置条件', 3),
            createParagraph('• 用户进入聊天详情页'),
            createHeading('3.5.5 界面及交互', 3),
            createSubParagraph('界面元素：'),
            createParagraph('• 聊天列表：头像 + 昵称 + 最新消息 + 时间 + 未读数'),
            createParagraph('• 系统通知：系统图标 + 通知内容 + 时间'),
            createSubParagraph('交互说明：'),
            createParagraph('• 点击聊天项 → 进入聊天详情页'),
            createParagraph('• 未读消息显示红点数字'),
            createHeading('3.5.6 数据字典', 3),
            createDataDictTable([
                ['会话ID', 'Number', '系统生成', '会话唯一标识', '是', '-'],
                ['对方昵称', 'String', 'B端录入', '经纪人昵称', '是', '-'],
                ['对方头像', 'String', 'B端上传', '经纪人头像URL', '是', '-'],
                ['最新消息', 'String', '系统记录', '最后一条消息', '否', '-'],
                ['未读数', 'Number', '系统计算', '未读消息数', '否', '默认0'],
                ['更新时间', 'DateTime', '系统生成', '最后消息时间', '是', '-'],
            ]),
            
            new Paragraph({ children: [new PageBreak()] }),
            
            // 3.6 聊天页
            createHeading('3.6 聊天页', 2),
            createHeading('3.6.1 描述', 3),
            createParagraph('聊天页提供用户与经纪人的即时通讯功能，支持文字消息和房源卡片分享。'),
            createHeading('3.6.2 用户故事', 3),
            createParagraph('作为一个租房用户，我希望能够与经纪人在线沟通，咨询房源详情和预约看房时间。'),
            createHeading('3.6.3 前置条件', 3),
            createParagraph('• 用户从消息列表或详情页进入'),
            createHeading('3.6.4 后置条件', 3),
            createParagraph('• 消息发送成功，聊天记录更新'),
            createHeading('3.6.5 界面及交互', 3),
            createSubParagraph('界面元素：'),
            createParagraph('• 消息区：聊天气泡列表（接收左/发送右）'),
            createParagraph('• 输入区：语音/文字输入 + 表情 + 更多'),
            createSubParagraph('消息类型：'),
            createParagraph('• 文字消息：普通文本内容'),
            createParagraph('• 房源卡片：经纪人分享的房源信息'),
            createParagraph('• 图片消息：房间实拍图'),
            createSubParagraph('交互说明：'),
            createParagraph('• 输入文字后点击发送 → 发送消息'),
            createParagraph('• 消息自动滚动到最新'),
            createHeading('3.6.6 数据字典', 3),
            createDataDictTable([
                ['消息ID', 'Number', '系统生成', '消息唯一标识', '是', '-'],
                ['消息类型', 'Enum', '系统判断', 'text/house/image', '是', '-'],
                ['消息内容', 'String', '用户输入', '消息文本', '是', '-'],
                ['发送方向', 'Enum', '系统判断', 'sent/received', '是', '-'],
                ['发送时间', 'DateTime', '系统生成', '消息时间', '是', '-'],
            ]),
            
            new Paragraph({ children: [new PageBreak()] }),
            
            // 3.7 个人中心
            createHeading('3.7 个人中心', 2),
            createHeading('3.7.1 描述', 3),
            createParagraph('个人中心展示用户信息和常用功能入口，提供账号管理和设置功能。'),
            createHeading('3.7.2 用户故事', 3),
            createParagraph('作为一个已登录用户，我希望能够查看我的收藏、预约记录，并管理我的账号信息。'),
            createHeading('3.7.3 前置条件', 3),
            createParagraph('• 用户点击底部Tab"我的"'),
            createHeading('3.7.4 后置条件', 3),
            createParagraph('• 用户进入收藏页或登录页'),
            createHeading('3.7.5 界面及交互', 3),
            createSubParagraph('界面元素：'),
            createParagraph('• 用户区：头像 + 昵称 + 会员等级（渐变背景）'),
            createParagraph('• 功能菜单：我的收藏/我的预约/隐私协议/关于象滴滴/退出登录'),
            createSubParagraph('登录状态：'),
            createParagraph('• 未登录：默认头像 + "点击登录" + 登录引导'),
            createParagraph('• 已登录：用户头像 + 用户昵称 + 会员等级'),
            createSubParagraph('交互说明：'),
            createParagraph('• 未登录时点击用户区 → 跳转登录页'),
            createParagraph('• 点击"我的收藏" → 跳转收藏页'),
            createParagraph('• 点击"退出登录" → 确认后退出'),
            createHeading('3.7.6 数据字典', 3),
            createDataDictTable([
                ['用户ID', 'String', '微信授权', '用户唯一标识', '是', '微信OpenID'],
                ['昵称', 'String', '微信授权', '用户昵称', '是', '-'],
                ['头像', 'String', '微信授权', '用户头像URL', '是', '-'],
                ['会员等级', 'String', '系统计算', '会员等级', '否', '默认"普通会员"'],
            ]),
            
            new Paragraph({ children: [new PageBreak()] }),
            
            // 3.8 登录页
            createHeading('3.8 登录页', 2),
            createHeading('3.8.1 描述', 3),
            createParagraph('登录页提供微信授权登录功能，用户授权后自动获取微信头像和昵称。'),
            createHeading('3.8.2 用户故事', 3),
            createParagraph('作为一个新用户，我希望能够通过微信快速登录，无需额外注册账号。'),
            createHeading('3.8.3 前置条件', 3),
            createParagraph('• 用户未登录状态'),
            createHeading('3.8.4 后置条件', 3),
            createParagraph('• 用户登录成功，返回上一页'),
            createHeading('3.8.5 界面及交互', 3),
            createSubParagraph('界面元素：'),
            createParagraph('• 品牌Logo：象滴滴 + "品质租房平台"'),
            createParagraph('• 微信登录按钮：绿色按钮，点击授权登录'),
            createParagraph('• 协议勾选：隐私协议 + 用户协议'),
            createSubParagraph('交互说明：'),
            createParagraph('• 勾选协议后点击"微信授权登录" → 调用微信授权 → 登录成功 → 返回上一页'),
            createParagraph('• 点击协议链接 → 跳转协议详情页'),
            createHeading('3.8.6 异常/分支流程', 3),
            createParagraph('• 未勾选协议：提示"请先同意隐私协议"'),
            createParagraph('• 微信授权失败：提示"授权失败，请重试"'),
            createHeading('3.8.7 数据字典', 3),
            createDataDictTable([
                ['OpenID', 'String', '微信授权', '微信用户标识', '是', '唯一标识'],
                ['昵称', 'String', '微信授权', '微信昵称', '是', '-'],
                ['头像', 'String', '微信授权', '微信头像URL', '是', '-'],
                ['登录时间', 'DateTime', '系统生成', '登录时间', '是', '-'],
                ['Token', 'String', '系统生成', '登录凭证', '是', '有效期7天'],
            ]),
            
            new Paragraph({ children: [new PageBreak()] }),
            
            // 3.9 收藏页
            createHeading('3.9 收藏页', 2),
            createHeading('3.9.1 描述', 3),
            createParagraph('收藏页展示用户收藏的房源列表，支持管理和删除。'),
            createHeading('3.9.2 用户故事', 3),
            createParagraph('作为一个租房用户，我希望能够查看和管理我收藏的房源。'),
            createHeading('3.9.3 前置条件', 3),
            createParagraph('• 用户已登录'),
            createHeading('3.9.4 后置条件', 3),
            createParagraph('• 用户进入房源详情页或移除收藏'),
            createHeading('3.9.5 界面及交互', 3),
            createSubParagraph('界面元素：'),
            createParagraph('• 统计信息："X套房源"'),
            createParagraph('• 房源列表：房源卡片 + 删除按钮'),
            createParagraph('• 空状态：无收藏时显示引导'),
            createSubParagraph('交互说明：'),
            createParagraph('• 点击房源卡片 → 跳转详情页'),
            createParagraph('• 点击删除按钮 → 移除收藏'),
            createHeading('3.9.6 数据字典', 3),
            createDataDictTable([
                ['收藏ID', 'Number', '系统生成', '收藏记录标识', '是', '-'],
                ['房源ID', 'Number', '关联数据', '被收藏房源', '是', '-'],
                ['收藏时间', 'DateTime', '系统生成', '收藏时间', '是', '-'],
            ]),

            // 3.10 产品入驻申请
            createHeading('3.10 产品入驻申请', 2),
            createHeading('3.10.1 描述', 3),
            createParagraph('产品入驻申请页面为公寓品牌方、个人房东、经纪人提供入驻平台的申请通道。页面包含入驻流程引导、申请表单和入驻优势展示，降低入驻门槛。'),

            createHeading('3.10.2 用户故事', 3),
            createParagraph('作为公寓品牌方/房东，我希望能够通过小程序提交入驻申请，以便在平台发布房源获取租客。'),

            createHeading('3.10.3 前置条件', 3),
            createParagraph('• 用户从首页入驻入口或个人中心进入'),

            createHeading('3.10.4 后置条件', 3),
            createParagraph('• 用户提交入驻申请，等待平台审核'),

            createHeading('3.10.5 界面及交互', 3),
            createSubParagraph('界面元素：'),
            createParagraph('• 顶部引导区：蓝色渐变背景 + "入驻象滴滴"标题 + 副标题'),
            createParagraph('• 流程步骤：填写信息 → 提交审核 → 审核通过 → 发布房源（4步横向流程条）'),
            createParagraph('• 入驻表单：入驻类型（品牌公寓/个人房东/经纪人）、联系人姓名、联系电话、公司/品牌名称、房源城市、预计房源数量、补充说明'),
            createParagraph('• 协议勾选：入驻协议 + 隐私政策'),
            createParagraph('• 提交按钮：蓝色渐变"提交入驻申请"按钮'),
            createParagraph('• 入驻优势：4宫格展示（海量曝光/快速上架/在线沟通/品牌背书）'),

            createSubParagraph('交互说明：'),
            createParagraph('• 入驻类型/房源数量：单选标签组，点击切换选中状态'),
            createParagraph('• 表单输入：输入框聚焦时边框变蓝，失焦恢复'),
            createParagraph('• 提交验证：必填项为空或手机号格式错误时Toast提示'),
            createParagraph('• 提交成功：按钮变为"提交中..." → "已提交"（绿色） → Toast提示 → 自动返回'),

            createHeading('3.10.6 业务流程', 3),
            createParagraph('1. 用户进入入驻申请页'),
            createParagraph('2. 浏览入驻流程和优势'),
            createParagraph('3. 填写入驻信息表单'),
            createParagraph('4. 勾选协议并提交申请'),
            createParagraph('5. 系统验证表单，提交至后台'),
            createParagraph('6. 提示成功，等待客服联系'),

            createHeading('3.10.7 异常/分支流程', 3),
            createParagraph('• 未勾选协议：提示"请先同意入驻协议和隐私政策"'),
            createParagraph('• 手机号格式错误：提示"请输入正确的手机号码"'),
            createParagraph('• 网络异常：提示"网络连接失败，请稍后重试"'),

            createHeading('3.10.8 数据字典', 3),
            createDataDictTable([
                ['入驻类型', 'Enum', '用户选择', 'apartment/landlord/agent', '是', '品牌公寓/个人房东/经纪人'],
                ['联系人姓名', 'String', '用户输入', '联系人真实姓名', '是', '最长20字符'],
                ['联系电话', 'String', '用户输入', '手机号码', '是', '11位手机号'],
                ['公司名称', 'String', '用户输入', '品牌/公司名称', '否', '品牌公寓必填'],
                ['房源城市', 'String', '用户输入', '房源所在城市', '是', '如"长沙"'],
                ['房源数量', 'String', '用户选择', '预计房源数量区间', '否', '1-10/11-50/51-200/200+'],
                ['补充说明', 'String', '用户输入', '房源情况描述', '否', '最长500字符'],
                ['提交时间', 'DateTime', '系统生成', '申请提交时间', '是', '-'],
                ['审核状态', 'Enum', '系统生成', 'pending/approved/rejected', '是', '默认pending'],
            ]),

            new Paragraph({ children: [new PageBreak()] }),

            // ==================== 四、非功能需求 ====================
            createHeading('四、非功能需求', 1),
            
            createHeading('4.1 性能要求', 2),
            createParagraph('• 首屏加载：< 2秒'),
            createParagraph('• 页面切换：< 300ms'),
            createParagraph('• 接口响应：< 1秒'),
            createParagraph('• 图片加载：懒加载 + 渐进式'),
            
            createHeading('4.2 兼容性要求', 2),
            createParagraph('• 微信版本：7.0.0及以上'),
            createParagraph('• iOS版本：11.0及以上'),
            createParagraph('• Android版本：5.0及以上'),
            
            createHeading('4.3 安全要求', 2),
            createParagraph('• 用户敏感信息加密存储'),
            createParagraph('• 接口请求HTTPS加密'),
            createParagraph('• 登录Token有效期管理'),
            
            new Paragraph({ children: [new PageBreak()] }),
            
            // ==================== 五、附录 ====================
            createHeading('五、附录', 1),
            
            createHeading('5.1 页面路由表', 2),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                rows: [
                    new TableRow({
                        children: ['路由', '页面', '说明'].map(text => new TableCell({
                            shading: { fill: 'E8E8E8', type: ShadingType.CLEAR },
                            borders: { top: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' }, bottom: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' }, left: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' }, right: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' } },
                            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text, bold: true, size: 20, font: { ascii: 'Arial', eastAsia: 'Microsoft YaHei' } })] })],
                        })),
                    }),
                    ...[
                        ['#/home', '首页', '默认入口'],
                        ['#/search', '搜索页', '搜索入口'],
                        ['#/list', '列表页', '房源列表'],
                        ['#/detail/:id', '详情页', '房源详情'],
                        ['#/message', '消息页', '消息列表'],
                        ['#/chat/:id', '聊天页', '聊天详情'],
                        ['#/profile', '个人中心', '用户中心'],
                        ['#/login', '登录页', '微信登录'],
                        ['#/favorites', '收藏页', '我的收藏'],
                        ['#/privacy', '隐私协议', '协议详情'],
                        ['#/about', '关于页', '关于平台'],
                        ['#/settle', '入驻申请', '产品入驻申请'],
                    ].map(row => new TableRow({
                        children: row.map(cell => new TableCell({
                            borders: { top: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' }, bottom: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' }, left: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' }, right: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' } },
                            children: [new Paragraph({ children: [new TextRun({ text: cell, size: 20, font: { ascii: 'Arial', eastAsia: 'Microsoft YaHei' } })] })],
                        })),
                    })),
                ],
            }),
            
            createHeading('5.2 接口清单', 2),
            new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                rows: [
                    new TableRow({
                        children: ['接口', '方法', '说明'].map(text => new TableCell({
                            shading: { fill: 'E8E8E8', type: ShadingType.CLEAR },
                            borders: { top: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' }, bottom: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' }, left: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' }, right: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' } },
                            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text, bold: true, size: 20, font: { ascii: 'Arial', eastAsia: 'Microsoft YaHei' } })] })],
                        })),
                    }),
                    ...[
                        ['/api/houses', 'GET', '房源列表'],
                        ['/api/houses/:id', 'GET', '房源详情'],
                        ['/api/favorites', 'GET/POST/DELETE', '收藏管理'],
                        ['/api/chat/list', 'GET', '聊天列表'],
                        ['/api/chat/messages/:id', 'GET', '聊天记录'],
                        ['/api/chat/send', 'POST', '发送消息'],
                        ['/api/auth/login', 'POST', '微信登录'],
                        ['/api/settle/apply', 'POST', '提交入驻申请'],
                    ].map(row => new TableRow({
                        children: row.map(cell => new TableCell({
                            borders: { top: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' }, bottom: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' }, left: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' }, right: { style: BorderStyle.SINGLE, size: 1, color: 'BBBBBB' } },
                            children: [new Paragraph({ children: [new TextRun({ text: cell, size: 20, font: { ascii: 'Arial', eastAsia: 'Microsoft YaHei' } })] })],
                        })),
                    })),
                ],
            }),
        ]
    }]
});

// 生成文档
Packer.toBuffer(doc).then(buffer => {
    fs.writeFileSync('f:/xiangdidi/小程序端PRD文档.docx', buffer);
    console.log('PRD文档已生成: f:/xiangdidi/小程序端PRD文档.docx');
});
