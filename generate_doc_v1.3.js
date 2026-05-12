const docx = require('docx');
const fs = require('fs');

const { Document, Paragraph, TextRun, HeadingLevel, AlignmentType, Table, TableCell, TableRow, WidthType, BorderStyle } = docx;

// 创建表格单元格
function createCell(text, options = {}) {
    const { bold = false, colSpan = 1, rowSpan = 1, width } = options;
    return new TableCell({
        children: [new Paragraph({
            children: [new TextRun({ text, bold, font: 'Microsoft YaHei', size: 21 })],
            alignment: AlignmentType.CENTER,
        })],
        columnSpan: colSpan,
        rowSpan: rowSpan,
        width: width ? { size: width, type: WidthType.PERCENTAGE } : undefined,
        shading: options.shading,
    });
}

// 创建标题
function createHeading(text, level) {
    const sizes = { 1: 36, 2: 28, 3: 24 };
    return new Paragraph({
        children: [new TextRun({ text, bold: true, size: sizes[level] || 24, font: 'Microsoft YaHei' })],
        spacing: { before: 400, after: 200 },
        heading: level === 1 ? HeadingLevel.HEADING_1 : level === 2 ? HeadingLevel.HEADING_2 : HeadingLevel.HEADING_3,
    });
}

// 创建正文段落
function createParagraph(text, options = {}) {
    const { bold = false, bullet = false } = options;
    return new Paragraph({
        children: [new TextRun({ text, bold, size: 21, font: 'Microsoft YaHei' })],
        spacing: { before: 100, after: 100 },
        bullet: bullet ? { level: 0 } : undefined,
    });
}

const doc = new Document({
    sections: [{
        properties: {},
        children: [
            // 封面
            new Paragraph({
                children: [new TextRun({ text: '象滴滴管理系统产品框架设计', bold: true, size: 48, font: 'Microsoft YaHei' })],
                alignment: AlignmentType.CENTER,
                spacing: { before: 2000, after: 400 },
            }),
            new Paragraph({
                children: [new TextRun({ text: 'V1.3 - 商家模块功能优化版', size: 32, font: 'Microsoft YaHei', color: '666666' })],
                alignment: AlignmentType.CENTER,
                spacing: { after: 2000 },
            }),
            new Paragraph({
                children: [new TextRun({ text: '参考行业成熟系统功能设计', size: 24, font: 'Microsoft YaHei', color: '999999' })],
                alignment: AlignmentType.CENTER,
            }),
            
            // 分页
            new Paragraph({ pageBreakBefore: true }),
            
            // 目录
            createHeading('目录', 1),
            createParagraph('1. 系统概述与定位', { bullet: true }),
            createParagraph('2. 系统架构设计', { bullet: true }),
            createParagraph('3. 平台端功能模块', { bullet: true }),
            createParagraph('4. 商家端功能模块', { bullet: true }),
            createParagraph('5. 权限管理模块', { bullet: true }),
            createParagraph('6. 数据监控与报表', { bullet: true }),
            createParagraph('7. 系统集成与接口', { bullet: true }),
            createParagraph('8. 非功能性需求', { bullet: true }),
            
            // 分页
            new Paragraph({ pageBreakBefore: true }),
            
            // 第一章：系统概述
            createHeading('1. 系统概述与定位', 1),
            createHeading('1.1 产品定位', 2),
            createParagraph('象滴滴管理系统是为公寓运营商提供的SaaS管理平台（B端），与"象滴滴小程序"（C端）联动，支持多商家入驻模式，提供房源管理、营销推广、商机管理、结算管理等一站式解决方案。B端发布的房源、营销活动等数据实时同步至C端小程序展示，C端用户产生的商机（400来电、IM聊天、预约看房等）回传至B端进行跟进管理。'),
            
            createHeading('1.2 目标用户', 2),
            createParagraph('• 流量产品合作商家：与平台深度合作的公寓运营商'),
            createParagraph('• 普通代出商家：使用平台代出服务的公寓运营商'),
            createParagraph('• 流量代理商家：代理平台流量服务的第三方'),
            createParagraph('• 平台运营人员：负责商家管理、规则配置、数据监控'),
            
            createHeading('1.3 核心功能架构', 2),
            createParagraph('系统主要包含以下核心功能模块：'),
            createParagraph('• 房源管理：分散式/集中式房源录入、门店管理、VR管理、地址管理'),
            createParagraph('• 营销推广：营销推广产品、活动招商、推广数据'),
            createParagraph('• 商机管理：400来电、IM商机、渠道商机'),
            createParagraph('• 结算管理：保证金、虚拟点、结算单'),
            createParagraph('• 权限管理：角色管理、员工管理、数据权限'),
            
            // 分页
            new Paragraph({ pageBreakBefore: true }),
            
            // 第二章：系统架构
            createHeading('2. 系统架构设计', 1),
            createHeading('2.1 整体架构', 2),
            createParagraph('系统采用SaaS多租户架构，分为平台端和商家端两个主要入口。'),
            
            createHeading('2.2 技术架构', 2),
            createParagraph('• 前端：Vue3 + Element Plus'),
            createParagraph('• 后端：Spring Cloud微服务架构'),
            createParagraph('• 数据库：MySQL + Redis + Elasticsearch'),
            createParagraph('• 文件存储：OSS对象存储'),
            createParagraph('• 消息队列：RocketMQ'),
            
            // 分页
            new Paragraph({ pageBreakBefore: true }),
            
            // 第三章：平台端功能
            createHeading('3. 平台端功能模块', 1),
            createHeading('3.1 商家管理', 2),
            createParagraph('• 商家入驻审核：资质审核、合同管理'),
            createParagraph('• 商家信息管理：基本信息、联系人、合作状态'),
            createParagraph('• 商家等级管理：等级规则、权益配置'),
            createParagraph('• 商家服务管理：服务开通、功能授权'),
            
            createHeading('3.2 平台规则配置', 2),
            createParagraph('• 营销规则配置：推广产品规则、竞价规则'),
            createParagraph('• 抽佣比例设置：不同商家等级的抽佣比例'),
            createParagraph('• 房源发布规范：信息完整性要求、图片规范、价格合理性规则（发布后触发审核，不合规房源将进入商家端"问题房源"模块，两者联动）'),
            createParagraph('• 考核规则配置：电话接听率、IM回复效率考核'),
            
            createHeading('3.3 数据监控中心', 2),
            createParagraph('• 运营大屏：实时数据展示、关键指标监控'),
            createParagraph('• 财务报表：收入统计、结算明细、资金流水'),
            createParagraph('• 操作日志：用户行为审计、数据变更追踪'),
            
            // 分页
            new Paragraph({ pageBreakBefore: true }),
            
            // 第四章：商家端功能（重点优化）
            createHeading('4. 商家端功能模块', 1),
            
            // 4.1 首页
            createHeading('4.1 首页工作台', 2),
            createParagraph('首页提供商家运营关键数据的快速查看和待办事项提醒。'),
            createHeading('4.1.1 关键数据模块', 3),
            createParagraph('• 在线房源/房型量统计'),
            createParagraph('• 新增在线房源量（今日/本周/本月）'),
            createParagraph('• 曝光量统计'),
            createParagraph('• 商机数量统计'),
            createHeading('4.1.2 考核监控模块', 3),
            createParagraph('• 电话接听率：考核时段/全时段统计'),
            createParagraph('• IM回复效率：平均响应时间、回复率'),
            createParagraph('• 问题房源量：待处理数量、问题类型分布'),
            createParagraph('• 不满意评价：差评数量、评价内容'),
            createHeading('4.1.3 快捷入口', 3),
            createParagraph('• 房源录入快捷入口'),
            createParagraph('• 待处理商机提醒'),
            createParagraph('• 待审核事项提醒'),
            
            // 4.2 房源管理
            createHeading('4.2 房源管理模块', 2),
            createParagraph('房源管理是系统的核心模块，支持分散式和集中式两种房源管理模式。'),
            
            createHeading('4.2.1 分散式房源录入', 3),
            createParagraph('【房源基础信息】（带红色星号为必填项，支持批量录入多个房源）'),
            createParagraph('• 租赁方式：整租、合租'),
            createParagraph('• 物业地址：省市区、街道、小区'),
            createParagraph('• 所属品牌：关联品牌信息'),
            createParagraph('• 楼栋-单元-门牌：详细地址信息'),
            createParagraph('• 户型信息：室/厅/卫、面积'),
            createParagraph('• 楼层信息：所在楼层、总楼层'),
            createParagraph('• 朝向：东/南/西/北等'),
            createParagraph('• 改造情况：是否改造、改造说明'),
            
            createParagraph('【房源完善信息】（创建房源后补充）'),
            createParagraph('• 房源价格：租金、押金、付款方式'),
            createParagraph('• 可入住时间：具体日期'),
            createParagraph('• 分配管家：关联负责人员'),
            createParagraph('• 房内配置：家具家电清单'),
            createParagraph('• 房源照片：室内图、户型图'),
            createParagraph('• 保存后返回房态图页面查看房源'),
            
            createHeading('4.2.2 集中式房源录入', 3),
            createParagraph('【录入流程】需依次创建门店→房型→房源'),
            createParagraph('• 第一步：创建门店（详见4.2.3门店管理）'),
            createParagraph('• 第二步：创建房型'),
            createParagraph('  - 选择已创建的门店'),
            createParagraph('  - 房型名称、面积、户型'),
            createParagraph('  - 租金范围、押金标准'),
            createParagraph('  - 房型图片、配套设施'),
            createParagraph('• 第三步：房源录入'),
            createParagraph('  - 在已创建房型基础上添加房源'),
            createParagraph('  - 支持批量添加多个房间'),
            createParagraph('  - 房间号、房型、面积等基础信息'),
            
            createHeading('4.2.3 门店管理', 3),
            createParagraph('【创建门店】'),
            createParagraph('• 门店信息：门店名称、门店类型、联系电话'),
            createParagraph('• 楼栋信息：楼栋名称、总楼层、电梯情况'),
            createParagraph('• 配套设施：公共区域设施、服务设施'),
            createParagraph('• 业务信息：营业时间、服务范围'),
            
            createParagraph('【门店列表管理】'),
            createParagraph('• 展示所有门店信息及展示/上线状态'),
            createParagraph('• 门店"平台不展示"状态查看及原因'),
            createParagraph('• 门店操作：编辑、上线、删除'),
            createParagraph('• 注：新建门店功能可限制仅BD可操作'),
            
            createHeading('4.2.4 VR管理', 3),
            createParagraph('【VR订单类型】'),
            createParagraph('• 自助拍摄模式：购买设备，自助完成拍摄及上传'),
            createParagraph('• 摄影师拍摄模式：平台专业摄影师上门服务'),
            
            createParagraph('【VR订单操作】'),
            createParagraph('• 房源VR订单：点击"加入购物车"、"下单"'),
            createParagraph('• VR订单查看：左上角"VR订单"查看详细信息'),
            createParagraph('• 订单状态：待拍摄、拍摄中、已完成'),
            
            createParagraph('【备注】推荐方案：引导商家使用"VR象视"等第三方VR服务，由商家自行拍摄并添加VR链接至房源详情页，平台仅做链接展示，降低平台运营成本。'),
            
            createHeading('4.2.5 地址管理', 3),
            createParagraph('【创建房屋地址】'),
            createParagraph('• 适用场景：创建门店或房源录入时地址缺失'),
            createParagraph('• 地址编辑：省市区、街道、小区、楼栋'),
            createParagraph('• 提交审核：地址信息提交平台审核'),
            
            createParagraph('【地址申请记录】'),
            createParagraph('• 查看审核进度'),
            createParagraph('• 审核状态：待审核、已通过、已驳回'),
            createParagraph('• 驳回原因查看及重新提交'),
            createParagraph('• 【备注】地址管理是否与楼盘字典系统的地址申请打通，需进一步确认方案：若打通则商家可直接复用楼盘字典数据，避免重复录入；若不打通则需商家独立维护地址信息。'),
            
            createHeading('4.2.6 问题房源', 3),
            createParagraph('【问题展示】'),
            createParagraph('• 问题列表：展示所有存在真房源问题的房源'),
            createParagraph('• 问题明细：具体问题类型和问题原因'),
            createParagraph('• 问题类型：图片问题、信息不实、价格异常等'),
            createParagraph('• 【备注】问题房源与平台端"房源发布规范"联动：平台配置发布审核规则后，商家发布房源时自动触发审核，不合规房源自动进入此模块，商家需按要求修改后重新提交。'),
            
            createParagraph('【问题处理】'),
            createParagraph('• 查看问题详情'),
            createParagraph('• 修改后重新提交审核'),
            createParagraph('• 问题关闭记录'),
            
            // 4.3 营销推广
            createHeading('4.3 营销推广模块', 2),
            createParagraph('营销推广模块提供多种流量获取和曝光优化工具。'),
            
            createHeading('4.3.1 营销推广产品', 3),
            createParagraph('【推广产品列表】'),
            createParagraph('• 房源宝：房源置顶推广，提升曝光量'),
            createParagraph('• 商机宝：精准商机获取，按效果付费'),
            createParagraph('• 品牌直通车：品牌专区展示'),
            createParagraph('• 直升机：快速上首页'),
            createParagraph('• 跨商圈：突破商圈限制展示'),
            
            createParagraph('【推广投放】'),
            createParagraph('• 已上架房源/房型查询'),
            createParagraph('• 推广产品选择与投放'),
            createParagraph('• 投放预算设置'),
            createParagraph('• 投放效果实时查看'),
            
            createHeading('4.3.2 活动招商', 3),
            createParagraph('• 平台营销活动报名：特惠房、品牌日等'),
            createParagraph('• 活动规则查看'),
            createParagraph('• 活动效果追踪'),
            
            createHeading('4.3.3 推广数据', 3),
            createParagraph('• 房源概况数据：曝光量、点击量、转化率'),
            createParagraph('• 推广数据：各推广产品效果统计'),
            createParagraph('• 考核数据：推广投入产出比'),
            
            // 4.4 商机管理
            createHeading('4.4 商机管理模块', 2),
            createParagraph('商机管理整合多渠道商机来源，提供统一的商机跟进和处理能力。'),
            
            createHeading('4.4.1 400来电商机', 3),
            createParagraph('【商机列表】'),
            createParagraph('• 来电号码、来电时间'),
            createParagraph('• 咨询房源信息'),
            createParagraph('• 接通状态：已接通/未接通/漏接'),
            createParagraph('• 通话时长'),
            
            createParagraph('【录音管理】'),
            createParagraph('• 播放来电录音'),
            createParagraph('• 录音下载'),
            createParagraph('• 通话质量标记'),
            
            createParagraph('【商机跟进】'),
            createParagraph('• 跟进状态更新'),
            createParagraph('• 跟进记录填写'),
            createParagraph('• 商机分配与转交'),
            
            createHeading('4.4.2 IM商机', 3),
            createParagraph('【聊天列表】'),
            createParagraph('• 客户信息、聊天时间'),
            createParagraph('• 是否为初次聊天标记'),
            createParagraph('• 管家回复间隔统计'),
            createParagraph('• 未读消息提醒'),
            
            createParagraph('【聊天详情】'),
            createParagraph('• 完整聊天记录查看'),
            createParagraph('• 快捷回复模板'),
            createParagraph('• 房源卡片发送'),
            createParagraph('• 客户意向标记'),
            
            createHeading('4.4.3 渠道商机', 3),
            createParagraph('【渠道报备商机】'),
            createParagraph('• 经纪人信息展示'),
            createParagraph('• 报备房源信息'),
            createParagraph('• 报备审核状态'),
            
            createParagraph('【审核管理】'),
            createParagraph('• 报备审核：通过/驳回'),
            createParagraph('• 驳回原因填写'),
            createParagraph('• 审核记录查询'),
            
            // 4.5 配置中心（暂不实现，后续迭代考虑）
            // createHeading('4.5 配置中心模块', 2),
            // createParagraph('配置中心提供常用配置的统一管理，提高操作效率。'),
            // createHeading('4.5.1 房源配置', 3),
            // createParagraph('【分散式房源统一配置】'),
            // createParagraph('• 房源概述模板'),
            // createParagraph('• 房源配置模板：家具家电标准配置'),
            // createParagraph('• 租客要求模板'),
            // createParagraph('• 租金信息模板'),
            // createParagraph('• 其他费用模板：物业费、水电费等'),
            // createParagraph('• 联系人设置模板'),
            // createParagraph('• 目的：提高录房时的输入效率'),
            // createHeading('4.5.2 公寓代出配置', 3),
            // createParagraph('【代出业务配置】'),
            // createParagraph('• 门店合作状态查看'),
            // createParagraph('• 代出合作系数设置（结算系数）'),
            // createParagraph('• 合作规则配置'),
            // createParagraph('• 适用对象：合作代出业务的商家'),
            
            // 4.6 钱包/结算
            createHeading('4.6 我的钱包模块', 2),
            createParagraph('钱包模块管理商家的资金账户和结算相关功能。'),
            
            createHeading('4.6.1 保证金管理', 3),
            createParagraph('• 保证金缴纳'),
            createParagraph('• 保证金补缴'),
            createParagraph('• 保证金余额查询'),
            createParagraph('• 保证金退还申请'),
            
            createHeading('4.6.2 虚拟点管理', 3),
            createParagraph('【珍珠点】'),
            createParagraph('• 珍珠点充值'),
            createParagraph('• 余额提醒设置'),
            createParagraph('• 优惠方式设置'),
            createParagraph('• 珍珠点变更明细导出'),
            
            createParagraph('【代出点】'),
            createParagraph('• 代出点充值'),
            createParagraph('• 账户余额查看'),
            createParagraph('• 代出点变更明细导出'),
            
            createHeading('4.6.3 结算管理', 3),
            createParagraph('• 结算单查询'),
            createParagraph('• 结算明细查看'),
            createParagraph('• 结算周期管理'),
            createParagraph('• 收入统计报表'),
            
            // 分页
            new Paragraph({ pageBreakBefore: true }),
            
            // 第五章：权限管理
            createHeading('5. 权限管理模块', 1),
            createParagraph('权限管理是系统的核心基础模块，提供完整的RBAC权限控制能力。'),
            
            createHeading('5.1 角色管理', 2),
            createParagraph('【角色创建】'),
            createParagraph('• 选择角色模板或自定义名称'),
            createParagraph('• 角色权限勾选：选择该角色可查看的功能页面'),
            createParagraph('• 角色描述、适用范围设置'),
            
            createParagraph('【角色维护】'),
            createParagraph('• 角色编辑：修改权限配置'),
            createParagraph('• 角色复制：基于现有角色创建新角色'),
            createParagraph('• 角色删除：删除未使用的角色'),
            
            createHeading('5.2 员工管理', 2),
            createParagraph('【新建账号】'),
            createParagraph('• 选择员工类型：非平台员工/平台员工'),
            createParagraph('• 选择部门'),
            createParagraph('• 选择角色'),
            createParagraph('• 填写员工基本信息'),
            createParagraph('• 保存后员工收到激活短信'),
            
            createParagraph('【员工维护】'),
            createParagraph('• 员工信息编辑'),
            createParagraph('• 角色调整'),
            createParagraph('• 账号启用/禁用'),
            createParagraph('• 密码重置'),
            
            createParagraph('【初始化设置】'),
            createParagraph('• 系统升级时给老板账户和员工账户触发短信'),
            createParagraph('• 初始化密码设置'),
            
            createHeading('5.3 部门管理', 2),
            createParagraph('• 部门创建与编辑'),
            createParagraph('• 部门层级管理'),
            createParagraph('• 部门人员统计'),
            
            createHeading('5.4 数据权限', 2),
            createParagraph('• 数据范围控制：全部/本部门/本人'),
            createParagraph('• 敏感数据脱敏配置'),
            createParagraph('• 数据导出权限控制'),
            
            // 分页
            new Paragraph({ pageBreakBefore: true }),
            
            // 第六章：数据监控
            createHeading('6. 数据监控与报表', 1),
            createHeading('6.1 运营数据监控', 2),
            createParagraph('• 房源数据：在线量、新增量、下架量'),
            createParagraph('• 商机数据：总量、转化率、响应时效'),
            createParagraph('• 推广数据：投放金额、曝光量、点击量'),
            createParagraph('• 商家活跃度：登录频次、操作统计'),
            
            createHeading('6.2 考核数据监控', 2),
            createParagraph('• 电话接听率统计'),
            createParagraph('• IM回复效率统计'),
            createParagraph('• 问题房源处理时效'),
            createParagraph('• 客户满意度评分'),
            
            createHeading('6.3 财务报表', 2),
            createParagraph('• 收入统计：推广收入、服务收入'),
            createParagraph('• 结算报表：商家结算、渠道结算'),
            createParagraph('• 资金流水：充值、消费、退款'),
            
            // 分页
            new Paragraph({ pageBreakBefore: true }),
            
            // 第七章：系统集成
            createHeading('7. 系统集成与接口', 1),
            createHeading('7.1 楼盘字典系统', 2),
            createParagraph('• 第三方楼盘字典接入'),
            createParagraph('• 地址数据同步'),
            createParagraph('• 小区信息查询'),
            
            createHeading('7.2 400电话系统', 2),
            createParagraph('• 400号码分配'),
            createParagraph('• 通话记录同步'),
            createParagraph('• 录音文件存储'),
            
            createHeading('7.3 IM聊天系统', 2),
            createParagraph('• 即时通讯服务接入'),
            createParagraph('• 消息记录存储'),
            createParagraph('• 离线消息推送'),
            
            createHeading('7.4 支付系统', 2),
            createParagraph('• 多渠道支付接入'),
            createParagraph('• 虚拟点充值'),
            createParagraph('• 保证金缴纳'),
            
            createHeading('7.5 象滴滴小程序（C端联动）', 2),
            createParagraph('• 房源数据同步：B端发布/下架房源实时同步至小程序展示'),
            createParagraph('• 营销活动同步：置顶推广、特惠房等活动在小程序端生效'),
            createParagraph('• 商机回传：小程序端400来电、IM聊天、预约看房等商机回传至B端'),
            createParagraph('• 用户数据：小程序用户浏览、收藏、预约等行为数据同步'),
            createParagraph('• 消息推送：B端操作（如审核通过、商机分配）触发小程序消息通知'),
            
            // 分页
            new Paragraph({ pageBreakBefore: true }),
            
            // 第八章：非功能性需求
            createHeading('8. 非功能性需求', 1),
            createHeading('8.1 性能需求', 2),
            createParagraph('• 页面加载时间 < 3秒'),
            createParagraph('• 支持1000+并发用户'),
            createParagraph('• 数据查询响应 < 1秒'),
            
            createHeading('8.2 安全需求', 2),
            createParagraph('• 数据加密传输（HTTPS）'),
            createParagraph('• 敏感数据脱敏展示'),
            createParagraph('• 操作日志完整记录'),
            createParagraph('• 权限控制精确到按钮级别'),
            
            createHeading('8.3 可用性需求', 2),
            createParagraph('• 系统可用性 > 99.9%'),
            createParagraph('• 数据备份策略：每日全量+实时增量'),
            createParagraph('• 故障恢复时间 < 30分钟'),
            
            createHeading('8.4 扩展性需求', 2),
            createParagraph('• 支持水平扩展'),
            createParagraph('• 微服务架构便于功能扩展'),
            createParagraph('• 接口标准化便于第三方接入'),
        ],
    }],
});

docx.Packer.toBuffer(doc).then((buffer) => {
    fs.writeFileSync('象滴滴管理系统产品框架设计V1.3.docx', buffer);
    console.log('文档已生成：象滴滴管理系统产品框架设计V1.3.docx');
});
