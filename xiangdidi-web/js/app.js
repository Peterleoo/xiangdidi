// 象滴滴管理系统 - JavaScript

// Polyfill for Element.prototype.closest (IE support)
if (!Element.prototype.closest) {
    Element.prototype.closest = function(s) {
        var el = this;
        do {
            if (el.matches(s)) return el;
            el = el.parentElement || el.parentNode;
        } while (el !== null && el.nodeType === 1);
        return null;
    };
}

// Polyfill for Element.prototype.matches (IE support)
if (!Element.prototype.matches) {
    Element.prototype.matches = Element.prototype.msMatchesSelector || Element.prototype.webkitMatchesSelector;
}

// 房源录入步骤数据
let houseRowCount = 1;
let rentalPlans = {};
let rentalExtraData = {};

// 切换密码显示
function togglePassword(btn) {
    const input = btn.parentElement.querySelector('input');
    const icon = btn.querySelector('i');
    if (input.type === 'password') {
        input.type = 'text';
        icon.classList.remove('fa-eye');
        icon.classList.add('fa-eye-slash');
    } else {
        input.type = 'password';
        icon.classList.remove('fa-eye-slash');
        icon.classList.add('fa-eye');
    }
}

// 登录
function doLogin() {
    // 记录已登录状态，后续不再需要登录
    localStorage.setItem('xdd_logged_in', '1');
    document.getElementById('loginPage').style.display = 'none';
    document.getElementById('appContainer').style.display = 'flex';
    showPage(location.hash ? location.hash.slice(1) : 'dashboard');
}

// 显示注册
function showRegister() {
    alert('申请入驻功能开发中');
}

// 页面导航
function showPage(pageId) {
    document.querySelectorAll('.page').forEach(function(p) { p.classList.remove('active'); });
    var page = document.getElementById('page-' + pageId);
    if (page) page.classList.add('active');
    
    // 清除所有菜单项的激活状态
    document.querySelectorAll('.nav-list .nav-item').forEach(function(item) {
        item.classList.remove('active');
    });
    
    // 高亮当前菜单项
    var activeLi = document.querySelector('.nav-list li[data-page="' + pageId + '"]');
    if (activeLi) {
        activeLi.classList.add('active');
        
        // 如果是子菜单项，展开其父级子菜单并高亮父级
        var parentSubmenu = activeLi.closest('.submenu');
        if (parentSubmenu) {
            parentSubmenu.style.display = 'block';
            var parentHasSubmenu = parentSubmenu.closest('.has-submenu');
            if (parentHasSubmenu) {
                parentHasSubmenu.classList.add('active');
                var arrow = parentHasSubmenu.querySelector('.arrow');
                if (arrow) arrow.classList.add('open');
            }
        }
    }

    if (pageId === 'marketing-coupon' && typeof renderCouponList === 'function') {
        renderCouponList();
    }
}

// 侧边栏菜单切换
function toggleSubmenu(el) {
    const parent = el.parentElement;
    parent.classList.toggle('open');
}

// 房源录入步骤切换
function nextStep(step) {
    if (step === 2) {
        // 验证第一步
        const communityEl = document.querySelector('[name="community"]');
        const community = communityEl ? communityEl.value : '';
        if (!community) {
            alert('请选择小区');
            return;
        }
        // 生成第二步
        buildRentalRows();
    }
    if (step === 3) {
        // 验证第二步
        const payments = document.querySelectorAll('[name^="payment_"]');
        let hasPayment = false;
        payments.forEach(p => {
            if (p.value) hasPayment = true;
        });
        if (!hasPayment) {
            alert('请至少填写一个付款方式');
            return;
        }
        // 生成预览
        buildPreview();
    }
    
    document.querySelectorAll('.step-content').forEach(s => s.classList.remove('active'));
    document.getElementById('step' + step).classList.add('active');
    
    // ★ 修复：HTML中使用的是 .step 类，不是 .step-item
    document.querySelectorAll('.step-indicator .step').forEach((s, idx) => {
        s.classList.remove('active', 'completed');
        if (idx + 1 < step) s.classList.add('completed');
        if (idx + 1 === step) s.classList.add('active');
    });
}

function prevStep(step) {
    nextStep(step);
}

// 添加房源行
function addHouseRow() {
    const container = document.getElementById('houseDetailRows');
    const idx = houseRowCount++;
    const row = document.createElement('div');
    row.className = 'house-detail-item';
    row.innerHTML = `
        <div class="detail-col" style="width:26%;justify-content:flex-start;">
            <div class="addr-search-group">
                <div class="addr-search-box">
                    <input type="text" name="building_${idx}" class="addr-input small" placeholder="楼栋" required autocomplete="off">
                </div>
                <div class="addr-search-box">
                    <input type="text" name="unit_${idx}" class="addr-input tiny" placeholder="单元" autocomplete="off">
                </div>
                <div class="addr-search-box">
                    <input type="text" name="roomNo_${idx}" class="addr-input small" placeholder="门牌号" required autocomplete="off">
                </div>
            </div>
        </div>
        <div class="detail-col" style="width:10%">
            <input type="text" name="roomCode_${idx}" class="addr-input small" placeholder="如101A" required>
        </div>
        <div class="detail-col" style="width:12%">
            <div class="room-inline">
                <input type="number" name="bedroom_${idx}" class="addr-input tiny" placeholder="室" min="0" required>
                <input type="number" name="livingroom_${idx}" class="addr-input tiny" placeholder="厅" min="0" required>
                <input type="number" name="bathroom_${idx}" class="addr-input tiny" placeholder="卫" min="0" required>
            </div>
        </div>
        <div class="detail-col" style="width:8%">
            <input type="number" name="area_${idx}" class="addr-input small" placeholder="面积" step="0.01" required>
        </div>
        <div class="detail-col" style="width:12%">
            <div class="floor-inline">
                <input type="number" name="floor_${idx}" class="addr-input tiny" placeholder="所在" min="1" required>
                <span>/</span>
                <input type="number" name="totalFloor_${idx}" class="addr-input tiny" placeholder="总层" min="1" required>
            </div>
        </div>
        <div class="detail-col" style="width:8%">
            <select name="orientation_${idx}" class="input-xs" required>
                <option value="">朝向</option>
                <option value="east">东</option>
                <option value="south">南</option>
                <option value="west">西</option>
                <option value="north">北</option>
            </select>
        </div>
        <div class="detail-col" style="width:10%">
            <select name="decoration_${idx}" class="input-xs">
                <option value="">装修</option>
                <option value="rough">毛坯</option>
                <option value="simple">简装</option>
                <option value="fine">精装</option>
            </select>
        </div>
        <div class="detail-col" style="width:8%">
            <button type="button" class="btn-icon text-danger" onclick="removeHouseRow(this)"><i class="fas fa-minus-circle"></i></button>
        </div>
    `;
    container.appendChild(row);
}

// 删除房源行
function removeHouseRow(btn) {
    var row = btn.closest('.house-detail-item');
    if (row && row.parentNode) row.parentNode.removeChild(row);
}

// 审核信息数据存储
let auditInfoData = {};
let currentAuditRow = null;

// ★ 从DOM中同步租赁计划数据，防止重建时丢失用户输入
function syncRentalPlansFromDOM() {
    const groups = document.querySelectorAll('.rental-group');
    groups.forEach(function(group) {
        var roomIdx = parseInt(group.getAttribute('data-room-idx'));
        if (isNaN(roomIdx)) return;
        
        var planRows = group.querySelectorAll('.rental-item');
        planRows.forEach(function(row, pIdx) {
            if (!rentalPlans[roomIdx]) rentalPlans[roomIdx] = [];
            if (!rentalPlans[roomIdx][pIdx]) {
                rentalPlans[roomIdx][pIdx] = { payment: '', rent: '', serviceFee: '', deposit: '', availableDate: '', manager: '' };
            }
            var plan = rentalPlans[roomIdx][pIdx];
            
            var paymentEl = row.querySelector('[name="payment_' + roomIdx + '_' + pIdx + '"]');
            var rentEl = row.querySelector('[name="rent_' + roomIdx + '_' + pIdx + '"]');
            var serviceFeeEl = row.querySelector('[name="serviceFee_' + roomIdx + '_' + pIdx + '"]');
            var depositEl = row.querySelector('[name="deposit_' + roomIdx + '_' + pIdx + '"]');
            var availableDateEl = row.querySelector('[name="availableDate_' + roomIdx + '_' + pIdx + '"]');
            var managerEl = row.querySelector('[name="manager_' + roomIdx + '_' + pIdx + '"]');
            
            if (paymentEl) plan.payment = paymentEl.value;
            if (rentEl) plan.rent = rentEl.value;
            if (serviceFeeEl) plan.serviceFee = serviceFeeEl.value;
            if (depositEl) plan.deposit = depositEl.value;
            if (availableDateEl) plan.availableDate = availableDateEl.value;
            if (managerEl) plan.manager = managerEl.value;
        });
    });
}

// 构建租赁信息行 - 以房间号为最小单位
function buildRentalRows() {
    const container = document.getElementById('rentalRows');
    if (!container) return;
    
    // ★ 先从当前DOM中读取用户已填写的值，保存回rentalPlans，防止丢失
    syncRentalPlansFromDOM();
    
    container.innerHTML = '';
    
    const items = document.querySelectorAll('#step1 .house-detail-item');
    let roomIdx = 0;
    let prevAuditInfo = null; // 用于继承上一列的审核信息
    
    items.forEach((item, houseIdx) => {
        const building = (item.querySelector('[name^="building_"]') || {}).value || '-';
        const unit = (item.querySelector('[name^="unit_"]') || {}).value || '';
        const roomNo = (item.querySelector('[name^="roomNo_"]') || {}).value || '-';
        const roomCode = (item.querySelector('[name^="roomCode_"]') || {}).value || '';
        const bedroom = (item.querySelector('[name^="bedroom_"]') || {}).value || '';
        const livingroom = (item.querySelector('[name^="livingroom_"]') || {}).value || '';
        const bathroom = (item.querySelector('[name^="bathroom_"]') || {}).value || '';
        
        // 显示格式：房间号 + 门牌号信息
        const displayRoomCode = roomCode || `${building}${unit}${roomNo}`;
        const addressInfo = `${building}${unit ? unit + '单元' : ''}${roomNo}`;
        const roomType = bedroom && livingroom && bathroom ? `${bedroom}室${livingroom}厅${bathroom}卫` : '';
        const displayLabel = `${displayRoomCode}<br><small style="color:#8c8c8c">${addressInfo} ${roomType}</small>`;
        
        // ★ 不再重置已有的rentalExtraData，保留已保存的配置和备注
        if (!rentalExtraData[roomIdx]) {
            rentalExtraData[roomIdx] = { facility: [], tenantReq: '', desc: '' };
        }
        if (!rentalPlans[roomIdx] || rentalPlans[roomIdx].length === 0) {
            rentalPlans[roomIdx] = [{ payment: '', rent: '', serviceFee: '', deposit: '', availableDate: '', manager: '' }];
        }
        
        // 继承上一列的审核信息（如果当前没有设置）
        if (!auditInfoData[roomIdx] && prevAuditInfo) {
            auditInfoData[roomIdx] = { ...prevAuditInfo };
        }
        
        const facilityCount = rentalExtraData[roomIdx].facility.length;
        const facilityBadge = facilityCount > 0 ? `<span class="mini-badge">${facilityCount}项</span>` : '';
        
        // 备注信息显示
        const remarkInfo = rentalExtraData[roomIdx] || {};
        const hasRemark = remarkInfo.tenantReq || remarkInfo.desc;
        const remarkBadge = hasRemark ? `<span class="mini-badge">已填</span>` : '';
        
        // 审核信息显示
        const auditInfo = auditInfoData[roomIdx] || {};
        const hasAuditInfo = auditInfo.qualificationNo || auditInfo.qualificationUrl;
        const auditBadge = hasAuditInfo ? `<span class="mini-badge">已填</span>` : '';
        
        const plans = rentalPlans[roomIdx];
        const group = document.createElement('div');
        group.className = 'rental-group';
        group.setAttribute('data-room-idx', roomIdx);
        group.setAttribute('data-house-idx', houseIdx);
        
        plans.forEach((plan, pIdx) => {
            const isFirst = pIdx === 0;
            const planRow = document.createElement('div');
            planRow.className = 'rental-item' + (isFirst ? '' : ' rental-item-sub');
            
            const paymentVal = plan.payment || '';
            const rentVal = plan.rent || '';
            const serviceFeeVal = plan.serviceFee || '';
            const depositVal = plan.deposit || (isFirst ? '' : (plans[0].deposit || ''));
            const availableDateVal = plan.availableDate || (isFirst ? '' : (plans[0].availableDate || ''));
            const managerVal = plan.manager || (isFirst ? '' : (plans[0].manager || ''));
            
            planRow.innerHTML = `
                <div class="rental-col" style="width:10%">
                    ${isFirst ? `<span class="room-label">${displayLabel}</span>` : ''}
                </div>
                <div class="rental-col" style="width:10%">
                    <select name="payment_${roomIdx}_${pIdx}" class="input-xs" ${isFirst ? 'required' : ''}>
                        <option value="">方式</option>
                        <option value="1" ${paymentVal==='1'?'selected':''}>押一付一</option>
                        <option value="3" ${paymentVal==='3'?'selected':''}>押一付三</option>
                        <option value="6" ${paymentVal==='6'?'selected':''}>押一付六</option>
                        <option value="12" ${paymentVal==='12'?'selected':''}>年付</option>
                    </select>
                </div>
                <div class="rental-col" style="width:8%">
                    <input type="number" name="rent_${roomIdx}_${pIdx}" class="addr-input small" placeholder="租金" value="${rentVal}" ${isFirst ? 'required' : ''}>
                </div>
                <div class="rental-col" style="width:8%">
                    <input type="number" name="serviceFee_${roomIdx}_${pIdx}" class="addr-input small" placeholder="服务费" value="${serviceFeeVal}">
                </div>
                <div class="rental-col" style="width:8%">
                    <input type="number" name="deposit_${roomIdx}_${pIdx}" class="addr-input small" placeholder="押金" value="${depositVal}" ${isFirst ? 'required' : ''}>
                </div>
                <div class="rental-col" style="width:8%">
                    <input type="date" name="availableDate_${roomIdx}_${pIdx}" class="addr-input small" value="${availableDateVal}" ${isFirst ? 'required' : ''}>
                </div>
                <div class="rental-col" style="width:7%">
                    <select name="manager_${roomIdx}_${pIdx}" class="input-xs" ${isFirst ? 'required' : ''}>
                        <option value="">管家</option>
                        <option value="1" ${managerVal==='1'?'selected':''}>张三</option>
                        <option value="2" ${managerVal==='2'?'selected':''}>李四</option>
                    </select>
                </div>
                <div class="rental-col" style="width:7%">
                    ${isFirst ? `<button type="button" class="btn btn-outline btn-sm" onclick="openFacilityModal(${roomIdx})"><i class="fas fa-cog"></i> ${facilityBadge}</button>` : ''}
                </div>
                <div class="rental-col" style="width:7%">
                    ${isFirst ? `<button type="button" class="btn btn-outline btn-sm" onclick="openRemarkModal(${roomIdx})"><i class="fas fa-edit"></i> ${remarkBadge}</button>` : ''}
                </div>
                <div class="rental-col" style="width:7%">
                    ${isFirst ? `<button type="button" class="btn btn-outline btn-sm" onclick="openAuditModal(${roomIdx})"><i class="fas fa-certificate"></i> ${auditBadge}</button>` : ''}
                </div>
                <div class="rental-col" style="width:10%">
                    ${isFirst ? `
                        <button type="button" class="btn btn-outline btn-sm" onclick="addRentalPlan(${roomIdx})" title="添加租约"><i class="fas fa-plus"></i></button>
                        <button type="button" class="btn-icon text-danger" onclick="removeRentalRow(${roomIdx})"><i class="fas fa-minus-circle"></i></button>
                    ` : `
                        <button type="button" class="btn-icon text-danger" onclick="removeRentalPlan(${roomIdx}, ${pIdx})"><i class="fas fa-minus-circle"></i></button>
                    `}
                </div>
            `;
            group.appendChild(planRow);
        });
        
        container.appendChild(group);
        
        // 保存当前审核信息供下一列继承
        prevAuditInfo = auditInfoData[roomIdx];
        roomIdx++;
    });
}

// 打开审核信息弹窗
function openAuditModal(roomIdx) {
    currentAuditRow = roomIdx;
    const auditInfo = auditInfoData[roomIdx] || {};
    
    document.getElementById('auditQualificationNo').value = auditInfo.qualificationNo || '';
    document.getElementById('auditQualificationUrl').value = auditInfo.qualificationUrl || '';
    document.getElementById('auditModal').style.display = 'flex';
}

// 关闭审核信息弹窗
function closeAuditModal() {
    document.getElementById('auditModal').style.display = 'none';
    currentAuditRow = null;
}

// 保存审核信息
function saveAuditInfo() {
    if (currentAuditRow !== null) {
        auditInfoData[currentAuditRow] = {
            qualificationNo: document.getElementById('auditQualificationNo').value,
            qualificationUrl: document.getElementById('auditQualificationUrl').value
        };
        // 重新渲染以更新徽章
        buildRentalRows();
    }
    closeAuditModal();
}

// 添加租约方案
function addRentalPlan(roomIdx) {
    if (!rentalPlans[roomIdx]) rentalPlans[roomIdx] = [];
    rentalPlans[roomIdx].push({ payment: '', rent: '', serviceFee: '', deposit: '', availableDate: '', manager: '' });
    buildRentalRows();
}

// 删除租约方案
function removeRentalPlan(roomIdx, planIdx) {
    if (rentalPlans[roomIdx] && rentalPlans[roomIdx].length > 1) {
        rentalPlans[roomIdx].splice(planIdx, 1);
        buildRentalRows();
    }
}

// 删除租赁行
function removeRentalRow(roomIdx) {
    if (confirm('确定删除该房间吗？')) {
        delete rentalPlans[roomIdx];
        delete rentalExtraData[roomIdx];
        buildRentalRows();
    }
}

// 设施配置数据
let facilityData = {};
let currentFacilityRow = null;

// 打开设施配置弹窗 - 使用HTML中的facilityModal
function openFacilityModal(roomIdx) {
    currentFacilityRow = roomIdx;
    if (!facilityData[roomIdx]) {
        facilityData[roomIdx] = [];
    }
    
    // 重置所有checkbox
    document.querySelectorAll('#facilityModal .facility-item input[type="checkbox"]').forEach(cb => {
        cb.checked = false;
    });
    
    // 选中已保存的设施
    const selected = facilityData[roomIdx] || [];
    document.querySelectorAll('#facilityModal .facility-item input[type="checkbox"]').forEach(cb => {
        if (selected.indexOf(cb.value) !== -1) {
            cb.checked = true;
        }
    });
    
    // 显示弹窗
    const modal = document.getElementById('facilityModal');
    if (modal) modal.style.display = 'flex';
}

// 保存设施配置
function saveFacility() {
    if (currentFacilityRow !== null) {
        const selected = [];
        document.querySelectorAll('#facilityModal .facility-item input[type="checkbox"]:checked').forEach(cb => {
            selected.push(cb.value);
        });
        
        // 添加自定义配置
        const customFacilityEl = document.getElementById('customFacility');
        const customFacility = customFacilityEl ? customFacilityEl.value.trim() : '';
        if (customFacility) {
            customFacility.split(/[,，]/).forEach(item => {
                const trimmed = item.trim();
                if (trimmed && selected.indexOf(trimmed) === -1) {
                    selected.push(trimmed);
                }
            });
        }
        
        facilityData[currentFacilityRow] = selected;
        
        // 同时更新到rentalExtraData
        if (!rentalExtraData[currentFacilityRow]) {
            rentalExtraData[currentFacilityRow] = {};
        }
        rentalExtraData[currentFacilityRow].facility = selected;
        
        buildRentalRows();
    }
    closeFacilityModal();
}

// 确认设施配置（兼容旧调用）
function confirmFacility() {
    saveFacility();
}

// 备注数据
let remarkData = {};
let currentRemarkRow = null;

// 打开备注弹窗 - 使用HTML中的remarkModal
function openRemarkModal(roomIdx) {
    currentRemarkRow = roomIdx;
    if (!remarkData[roomIdx]) {
        remarkData[roomIdx] = { tenantReq: '', desc: '' };
    }
    
    const data = remarkData[roomIdx];
    
    // 填充数据到HTML弹窗
    const tenantReqInput = document.getElementById('remarkTenantReq');
    const descInput = document.getElementById('remarkDesc');
    if (tenantReqInput) tenantReqInput.value = data.tenantReq || '';
    if (descInput) descInput.value = data.desc || '';
    
    // 显示弹窗
    const modal = document.getElementById('remarkModal');
    if (modal) modal.style.display = 'flex';
}

// 保存备注
function saveRemark() {
    if (currentRemarkRow !== null) {
        remarkData[currentRemarkRow] = {
            tenantReq: (document.getElementById('remarkTenantReq') || {}).value || '',
            desc: (document.getElementById('remarkDesc') || {}).value || ''
        };
        
        // 同时更新到rentalExtraData
        if (!rentalExtraData[currentRemarkRow]) {
            rentalExtraData[currentRemarkRow] = {};
        }
        rentalExtraData[currentRemarkRow].tenantReq = remarkData[currentRemarkRow].tenantReq;
        rentalExtraData[currentRemarkRow].desc = remarkData[currentRemarkRow].desc;
        
        buildRentalRows();
    }
    closeRemarkModal();
}

// 构建预览
function buildPreview() {
    // ★ 先同步DOM中的数据
    syncRentalPlansFromDOM();
    
    // 获取基础信息
    const communityEl = document.querySelector('[name="community"]');
    const community = communityEl ? communityEl.value : '-';
    
    // 获取第一个房间的信息
    const firstItem = document.querySelector('#step1 .house-detail-item');
    let address = community;
    let layout = '-';
    let rent = '-';
    let manager = '-';
    
    if (firstItem) {
        const building = (firstItem.querySelector('[name^="building_"]') || {}).value || '';
        const unit = (firstItem.querySelector('[name^="unit_"]') || {}).value || '';
        const roomNo = (firstItem.querySelector('[name^="roomNo_"]') || {}).value || '';
        const bedroom = (firstItem.querySelector('[name^="bedroom_"]') || {}).value || '';
        const livingroom = (firstItem.querySelector('[name^="livingroom_"]') || {}).value || '';
        const bathroom = (firstItem.querySelector('[name^="bathroom_"]') || {}).value || '';
        const area = (firstItem.querySelector('[name^="area_"]') || {}).value || '';
        
        if (building || roomNo) {
            address = community + ' ' + building + (unit ? unit + '单元' : '') + roomNo;
        }
        if (bedroom || livingroom || bathroom) {
            layout = (bedroom || '0') + '室' + (livingroom || '0') + '厅' + (bathroom || '0') + '卫';
            if (area) layout += ' / ' + area + '㎡';
        }
    }
    
    // 获取第一个租赁计划的租金和管家
    if (rentalPlans[0] && rentalPlans[0][0]) {
        const firstPlan = rentalPlans[0][0];
        rent = firstPlan.rent ? firstPlan.rent + '元/月' : '-';
        const managerMap = { '1': '张三', '2': '李四' };
        manager = firstPlan.manager ? (managerMap[firstPlan.manager] || firstPlan.manager) : '-';
    }
    
    // 填充预览内容
    const previewAddress = document.getElementById('previewAddress');
    const previewLayout = document.getElementById('previewLayout');
    const previewRent = document.getElementById('previewRent');
    const previewManager = document.getElementById('previewManager');
    
    if (previewAddress) previewAddress.textContent = address;
    if (previewLayout) previewLayout.textContent = layout;
    if (previewRent) previewRent.textContent = rent;
    if (previewManager) previewManager.textContent = manager;
}

// 提交房源
function submitHouse() {
    alert('房源提交成功！');
    showPage('house-list');
}

// 保存草稿
function saveDraft() {
    alert('草稿已保存！');
}

// 省市区数据
const regionData = {
    beijing: { name: '北京市', cities: { beijing: { name: '北京市', districts: ['朝阳区', '海淀区', '东城区', '西城区', '丰台区', '石景山区', '门头沟区', '房山区', '通州区', '顺义区', '昌平区', '大兴区', '怀柔区', '平谷区', '密云区', '延庆区'] } } },
    shanghai: { name: '上海市', cities: { shanghai: { name: '上海市', districts: ['黄浦区', '徐汇区', '长宁区', '静安区', '普陀区', '虹口区', '杨浦区', '浦东新区', '闵行区', '宝山区', '嘉定区', '金山区', '松江区', '青浦区', '奉贤区', '崇明区'] } } },
    guangdong: { name: '广东省', cities: { guangzhou: { name: '广州市', districts: ['荔湾区', '越秀区', '海珠区', '天河区', '白云区', '黄埔区', '番禺区', '花都区', '南沙区', '从化区', '增城区'] }, shenzhen: { name: '深圳市', districts: ['罗湖区', '福田区', '南山区', '宝安区', '龙岗区', '盐田区', '龙华区', '坪山区', '光明区'] }, zhuhai: { name: '珠海市', districts: ['香洲区', '斗门区', '金湾区'] } } },
    zhejiang: { name: '浙江省', cities: { hangzhou: { name: '杭州市', districts: ['上城区', '下城区', '江干区', '拱墅区', '西湖区', '滨江区', '萧山区', '余杭区', '富阳区', '临安区', '桐庐县', '淳安县', '建德市'] }, ningbo: { name: '宁波市', districts: ['海曙区', '江北区', '北仑区', '镇海区', '鄞州区', '奉化区', '余姚市', '慈溪市', '象山县', '宁海县'] } } },
    jiangsu: { name: '江苏省', cities: { nanjing: { name: '南京市', districts: ['玄武区', '秦淮区', '建邺区', '鼓楼区', '浦口区', '栖霞区', '雨花台区', '江宁区', '六合区', '溧水区', '高淳区'] }, suzhou: { name: '苏州市', districts: ['虎丘区', '吴中区', '相城区', '姑苏区', '吴江区', '常熟市', '张家港市', '昆山市', '太仓市'] } } },
    sichuan: { name: '四川省', cities: { chengdu: { name: '成都市', districts: ['锦江区', '青羊区', '金牛区', '武侯区', '成华区', '龙泉驿区', '青白江区', '新都区', '温江区', '双流区', '郫都区', '新津区', '金堂县', '大邑县', '蒲江县', '都江堰市', '彭州市', '邛崃市', '崇州市', '简阳市'] } } },
    hubei: { name: '湖北省', cities: { wuhan: { name: '武汉市', districts: ['江岸区', '江汉区', '硚口区', '汉阳区', '武昌区', '青山区', '洪山区', '东西湖区', '汉南区', '蔡甸区', '江夏区', '黄陂区', '新洲区'] } } },
    hunan: { name: '湖南省', cities: { changsha: { name: '长沙市', districts: ['芙蓉区', '天心区', '岳麓区', '开福区', '雨花区', '望城区', '长沙县', '浏阳市', '宁乡市'] } } },
    henan: { name: '河南省', cities: { zhengzhou: { name: '郑州市', districts: ['中原区', '二七区', '管城回族区', '金水区', '上街区', '惠济区', '中牟县', '巩义市', '荥阳市', '新密市', '新郑市', '登封市'] } } },
    shandong: { name: '山东省', cities: { jinan: { name: '济南市', districts: ['历下区', '市中区', '槐荫区', '天桥区', '历城区', '长清区', '章丘区', '济阳区', '莱芜区', '钢城区', '平阴县', '商河县'] }, qingdao: { name: '青岛市', districts: ['市南区', '市北区', '黄岛区', '崂山区', '李沧区', '城阳区', '即墨区', '胶州市', '平度市', '莱西市'] } } },
    shanxi: { name: '陕西省', cities: { xian: { name: '西安市', districts: ['新城区', '碑林区', '莲湖区', '灞桥区', '未央区', '雁塔区', '阎良区', '临潼区', '长安区', '高陵区', '鄠邑区', '蓝田县', '周至县'] } } },
    fujian: { name: '福建省', cities: { fuzhou: { name: '福州市', districts: ['鼓楼区', '台江区', '仓山区', '马尾区', '晋安区', '长乐区', '闽侯县', '连江县', '罗源县', '闽清县', '永泰县', '平潭县', '福清市'] }, xiamen: { name: '厦门市', districts: ['思明区', '海沧区', '湖里区', '集美区', '同安区', '翔安区'] } } },
    anhui: { name: '安徽省', cities: { hefei: { name: '合肥市', districts: ['瑶海区', '庐阳区', '蜀山区', '包河区', '长丰县', '肥东县', '肥西县', '庐江县', '巢湖市'] } } },
    hebei: { name: '河北省', cities: { shijiazhuang: { name: '石家庄市', districts: ['长安区', '桥西区', '新华区', '井陉矿区', '裕华区', '藁城区', '鹿泉区', '栾城区', '井陉县', '正定县', '行唐县', '灵寿县', '高邑县', '深泽县', '赞皇县', '无极县', '平山县', '元氏县', '赵县', '晋州市', '新乐市'] } } },
    chongqing: { name: '重庆市', cities: { chongqing: { name: '重庆市', districts: ['万州区', '涪陵区', '渝中区', '大渡口区', '江北区', '沙坪坝区', '九龙坡区', '南岸区', '北碚区', '綦江区', '大足区', '渝北区', '巴南区', '黔江区', '长寿区', '江津区', '合川区', '永川区', '南川区', '璧山区', '铜梁区', '潼南区', '荣昌区', '开州区', '梁平区', '武隆区'] } } },
    tianjin: { name: '天津市', cities: { tianjin: { name: '天津市', districts: ['和平区', '河东区', '河西区', '南开区', '河北区', '红桥区', '东丽区', '西青区', '津南区', '北辰区', '武清区', '宝坻区', '滨海新区', '宁河区', '静海区', '蓟州区'] } } },
    liaoning: { name: '辽宁省', cities: { shenyang: { name: '沈阳市', districts: ['和平区', '沈河区', '大东区', '皇姑区', '铁西区', '苏家屯区', '浑南区', '沈北新区', '于洪区', '辽中区', '康平县', '法库县', '新民市'] }, dalian: { name: '大连市', districts: ['中山区', '西岗区', '沙河口区', '甘井子区', '旅顺口区', '金州区', '普兰店区', '长海县', '瓦房店市', '庄河市'] } } },
    jilin: { name: '吉林省', cities: { changchun: { name: '长春市', districts: ['南关区', '宽城区', '朝阳区', '二道区', '绿园区', '双阳区', '九台区', '农安县', '榆树市', '德惠市', '公主岭市'] } } },
    heilongjiang: { name: '黑龙江省', cities: { haerbin: { name: '哈尔滨市', districts: ['道里区', '南岗区', '道外区', '平房区', '松北区', '香坊区', '呼兰区', '阿城区', '双城区', '依兰县', '方正县', '宾县', '巴彦县', '木兰县', '通河县', '延寿县', '尚志市', '五常市'] } } },
    jiangxi: { name: '江西省', cities: { nanchang: { name: '南昌市', districts: ['东湖区', '西湖区', '青云谱区', '青山湖区', '新建区', '红谷滩区', '南昌县', '安义县', '进贤县'] } } },
    yunnan: { name: '云南省', cities: { kunming: { name: '昆明市', districts: ['五华区', '盘龙区', '官渡区', '西山区', '东川区', '呈贡区', '晋宁区', '富民县', '宜良县', '石林彝族自治县', '嵩明县', '禄劝彝族苗族自治县', '寻甸回族彝族自治县', '安宁市'] } } },
    guizhou: { name: '贵州省', cities: { guiyang: { name: '贵阳市', districts: ['南明区', '云岩区', '花溪区', '乌当区', '白云区', '观山湖区', '开阳县', '息烽县', '修文县', '清镇市'] } } },
    guangxi: { name: '广西壮族自治区', cities: { nanning: { name: '南宁市', districts: ['兴宁区', '青秀区', '江南区', '西乡塘区', '良庆区', '邕宁区', '武鸣区', '隆安县', '马山县', '上林县', '宾阳县', '横县'] } } },
    hainan: { name: '海南省', cities: { haikou: { name: '海口市', districts: ['秀英区', '龙华区', '琼山区', '美兰区'] }, sanya: { name: '三亚市', districts: ['海棠区', '吉阳区', '天涯区', '崖州区'] } } },
    gansu: { name: '甘肃省', cities: { lanzhou: { name: '兰州市', districts: ['城关区', '七里河区', '西固区', '安宁区', '红古区', '永登县', '皋兰县', '榆中县'] } } },
    qinghai: { name: '青海省', cities: { xining: { name: '西宁市', districts: ['城东区', '城中区', '城西区', '城北区', '湟中区', '大通回族土族自治县', '湟源县'] } } },
    ningxia: { name: '宁夏回族自治区', cities: { yinchuan: { name: '银川市', districts: ['兴庆区', '西夏区', '金凤区', '永宁县', '贺兰县', '灵武市'] } } },
    xinjiang: { name: '新疆维吾尔自治区', cities: { wulumuqi: { name: '乌鲁木齐市', districts: ['天山区', '沙依巴克区', '新市区', '水磨沟区', '头屯河区', '达坂城区', '米东区', '乌鲁木齐县'] } } },
    xizang: { name: '西藏自治区', cities: { lasa: { name: '拉萨市', districts: ['城关区', '堆龙德庆区', '达孜区', '林周县', '当雄县', '尼木县', '曲水县', '墨竹工卡县'] } } },
    neimenggu: { name: '内蒙古自治区', cities: { huhehaote: { name: '呼和浩特市', districts: ['新城区', '回民区', '玉泉区', '赛罕区', '土默特左旗', '托克托县', '和林格尔县', '清水河县', '武川县'] } } }
};

// 小区数据
const communityData = [
    { name: '望京SOHO', address: '北京市朝阳区望京街', province: 'beijing', city: 'beijing', district: '朝阳区' },
    { name: '中关村软件园', address: '北京市海淀区西北旺', province: 'beijing', city: 'beijing', district: '海淀区' },
    { name: '国贸中心', address: '北京市朝阳区建国路', province: 'beijing', city: 'beijing', district: '朝阳区' },
    { name: '陆家嘴金融中心', address: '上海市浦东新区陆家嘴', province: 'shanghai', city: 'shanghai', district: '浦东新区' },
    { name: '西湖国际', address: '杭州市西湖区文三路', province: 'zhejiang', city: 'hangzhou', district: '西湖区' },
    { name: '天河城', address: '广州市天河区天河路', province: 'guangdong', city: 'guangzhou', district: '天河区' },
    { name: '科技园', address: '深圳市南山区科苑路', province: 'guangdong', city: 'shenzhen', district: '南山区' }
];

// 楼栋、单元、门牌号数据
const buildingData = {
    '望京SOHO': { buildings: ['T1', 'T2', 'T3'], units: [''], rooms: ['101', '102', '201', '202', '301', '302', '501', '502', '601', '602'] },
    '中关村软件园': { buildings: ['1号楼', '2号楼', '3号楼'], units: ['1单元', '2单元', '3单元'], rooms: ['101', '102', '201', '202', '301', '302', '501', '502'] },
    '国贸中心': { buildings: ['A座', 'B座', 'C座'], units: [''], rooms: ['101', '102', '201', '202', '301', '302', '1801', '1802'] },
    '陆家嘴金融中心': { buildings: ['A座', 'B座'], units: [''], rooms: ['101', '102', '201', '202', '1201', '1202', '1801', '1802'] }
};

// 省选择变化
function onProvinceChange(province) {
    const citySelect = document.getElementById('citySelect');
    const districtSelect = document.getElementById('districtSelect');
    
    citySelect.innerHTML = '<option value="">市</option>';
    districtSelect.innerHTML = '<option value="">区/县</option>';
    
    if (province && regionData[province]) {
        const cities = regionData[province].cities;
        for (var cityKey in cities) {
            if (cities.hasOwnProperty(cityKey)) {
                citySelect.innerHTML += '<option value="' + cityKey + '">' + cities[cityKey].name + '</option>';
            }
        }
    }
}

// 市选择变化
function onCityChange(city) {
    const provinceEl = document.getElementById('provinceSelect');
    const province = provinceEl ? provinceEl.value : '';
    const districtSelect = document.getElementById('districtSelect');
    
    districtSelect.innerHTML = '<option value="">区/县</option>';
    
    if (province && city && regionData[province] && regionData[province].cities[city]) {
        const districts = regionData[province].cities[city].districts;
        districts.forEach(district => {
            districtSelect.innerHTML += `<option value="${district}">${district}</option>`;
        });
    }
}

// 小区输入搜索
function onCommunityInput(value) {
    const dropdown = document.getElementById('communityDropdown');
    if (!dropdown) return;
    
    const keyword = value ? value.trim().toLowerCase() : '';
    let html = '';
    
    var filtered = keyword 
        ? communityData.filter(function(c) { 
            return c.name.toLowerCase().indexOf(keyword) !== -1 || c.address.toLowerCase().indexOf(keyword) !== -1; 
        })
        : communityData;
    
    filtered.forEach(community => {
        html += `<div class="dropdown-item" onclick="selectCommunity('${community.name}')">${community.name} <span class="dropdown-addr">${community.address}</span></div>`;
    });
    
    dropdown.innerHTML = html || '<div class="dropdown-item">无匹配结果</div>';
    dropdown.style.display = filtered.length > 0 ? 'block' : 'none';
}

// 选择小区
function selectCommunity(name) {
    const input = document.getElementById('communityInput');
    if (input) input.value = name;
    
    const dropdown = document.getElementById('communityDropdown');
    if (dropdown) dropdown.style.display = 'none';
    
    // 自动填充省市区
    var community = null;
    for (var ci = 0; ci < communityData.length; ci++) {
        if (communityData[ci].name === name) {
            community = communityData[ci];
            break;
        }
    }
    if (community) {
        document.getElementById('provinceSelect').value = community.province;
        onProvinceChange(community.province);
        document.getElementById('citySelect').value = community.city;
        onCityChange(community.city);
        document.getElementById('districtSelect').value = community.district;
    }
}

// 楼栋输入搜索
function onBuildingInput(input) {
    const communityEl = document.getElementById('communityInput');
    const community = communityEl ? communityEl.value : '';
    const dropdown = input.parentElement.querySelector('.search-dropdown');
    if (!dropdown) return;
    
    const data = buildingData[community] || { buildings: ['1号楼', '2号楼', '3号楼', 'A栋', 'B栋'], units: ['1单元', '2单元'], rooms: ['101', '102', '201', '202', '301', '302'] };
    
    let options = [];
    if (input.placeholder === '楼栋') {
        options = data.buildings;
    } else if (input.placeholder === '单元') {
        options = data.units;
    } else if (input.placeholder === '门牌号') {
        options = data.rooms;
    }
    
    const keyword = input.value ? input.value.trim().toLowerCase() : '';
    const filtered = keyword ? options.filter(function(o) { return o.toLowerCase().indexOf(keyword) !== -1; }) : options;
    
    let html = '';
    filtered.forEach(opt => {
        html += `<div class="dropdown-item" onclick="selectAddrOption(this, '${opt}')">${opt}</div>`;
    });
    
    dropdown.innerHTML = html || '<div class="dropdown-item">无匹配结果</div>';
    dropdown.style.display = filtered.length > 0 ? 'block' : 'none';
}

// 选择地址选项
function selectAddrOption(el, value) {
    const input = el.closest('.addr-search-box').querySelector('input');
    if (input) input.value = value;
    const dropdown = el.closest('.search-dropdown');
    if (dropdown) dropdown.style.display = 'none';
}

// 初始化
window.onload = function() {
    // 首次使用需要登录，已登录过则直接进入系统
    if (localStorage.getItem('xdd_logged_in')) {
        document.getElementById('loginPage').style.display = 'none';
        document.getElementById('appContainer').style.display = 'flex';
        showPage(location.hash ? location.hash.slice(1) : 'dashboard');
    } else {
        document.getElementById('loginPage').style.display = 'flex';
        document.getElementById('appContainer').style.display = 'none';
    }
    
    // 绑定侧边栏子菜单点击事件
    bindSidebarEvents();
};

// 绑定侧边栏事件
function bindSidebarEvents() {
    // 子菜单展开/折叠
    document.querySelectorAll('.has-submenu > a').forEach(link => {
        link.addEventListener('click', function(e) {
            e.preventDefault();
            const parent = this.parentElement;
            const submenu = parent.querySelector('.submenu');
            const arrow = this.querySelector('.arrow');
            
            if (submenu) {
                const isOpen = submenu.style.display === 'block';
                submenu.style.display = isOpen ? 'none' : 'block';
                if (arrow) {
                    if (!isOpen) arrow.classList.add('open');
                    else arrow.classList.remove('open');
                }
            }
        });
    });
    
    // 子菜单项点击
    document.querySelectorAll('.submenu li a').forEach(link => {
        link.addEventListener('click', function(e) {
            e.stopPropagation();
            const href = this.getAttribute('href');
            const pageId = href ? href.replace('#', '') : '';
            if (pageId) {
                showPage(pageId);
            }
        });
    });
}

// ==================== 模态框函数 ====================

// 显示模态框
function showModal(title, content) {
    const modalOverlay = document.getElementById('modalOverlay');
    const modalTitle = document.getElementById('modalTitle');
    const modalBody = document.getElementById('modalBody');
    
    if (modalTitle) modalTitle.textContent = title;
    if (modalBody) modalBody.innerHTML = content;
    if (modalOverlay) modalOverlay.style.display = 'flex';
}

// 关闭模态框
function closeModal() {
    const modalOverlay = document.getElementById('modalOverlay');
    if (modalOverlay) modalOverlay.style.display = 'none';
}

// 显示子模态框
function showSubModal(title, content) {
    const subModalOverlay = document.getElementById('subModalOverlay');
    const subModalTitle = document.getElementById('subModalTitle');
    const subModalBody = document.getElementById('subModalBody');
    
    if (subModalTitle) subModalTitle.textContent = title;
    if (subModalBody) subModalBody.innerHTML = content;
    if (subModalOverlay) subModalOverlay.style.display = 'flex';
}

// 关闭子模态框
function closeSubModal() {
    const subModalOverlay = document.getElementById('subModalOverlay');
    if (subModalOverlay) subModalOverlay.style.display = 'none';
}

// 点击模态框外部关闭
window.onclick = function(event) {
    const modalOverlay = document.getElementById('modalOverlay');
    const subModalOverlay = document.getElementById('subModalOverlay');
    
    if (event.target === modalOverlay) {
        closeModal();
    }
    if (event.target === subModalOverlay) {
        closeSubModal();
    }
};

// ==================== 页面导航函数 ====================

// 页面导航
function navigateTo(pageId) {
    showPage(pageId);
}

// ==================== Toast提示 ====================

// 显示Toast提示
function showToast(message, type) {
    type = type || 'info';
    // 创建toast元素
    const toast = document.createElement('div');
    toast.className = `toast toast-${type}`;
    toast.innerHTML = `
        <i class="fas fa-${type === 'success' ? 'check-circle' : type === 'error' ? 'times-circle' : 'info-circle'}"></i>
        <span>${message}</span>
    `;
    
    // 添加样式
    toast.style.cssText = `
        position: fixed;
        top: 20px;
        right: 20px;
        padding: 12px 20px;
        background: ${type === 'success' ? '#52c41a' : type === 'error' ? '#ff4d4f' : '#1890ff'};
        color: white;
        border-radius: 4px;
        display: flex;
        align-items: center;
        gap: 8px;
        z-index: 9999;
        box-shadow: 0 4px 12px rgba(0,0,0,0.15);
        animation: slideIn 0.3s ease;
    `;
    
    document.body.appendChild(toast);
    
    // 3秒后自动移除
    setTimeout(function() {
        toast.style.animation = 'slideOut 0.3s ease';
        setTimeout(function() {
            if (toast.parentNode) toast.parentNode.removeChild(toast);
        }, 300);
    }, 3000);
}

// ==================== 角色切换 ====================

// 打开角色切换弹窗
function openRoleSwitchModal() {
    const overlay = document.getElementById('roleSwitchOverlay');
    if (overlay) overlay.style.display = 'flex';
}

// 关闭角色切换弹窗
function closeRoleSwitchModal(event) {
    if (event && event.target.id !== 'roleSwitchOverlay') return;
    const overlay = document.getElementById('roleSwitchOverlay');
    if (overlay) overlay.style.display = 'none';
}

// 选择角色
function selectRole(role) {
    closeRoleSwitchModal();

    // 记录当前角色
    window.__currentRole = role;

    // 清除所有菜单的激活状态
    document.querySelectorAll('.nav-list .nav-item').forEach(function(item) {
        item.classList.remove('active');
    });
    // 收起所有子菜单
    document.querySelectorAll('.nav-list .submenu').forEach(function(sub) {
        sub.style.display = '';
    });
    document.querySelectorAll('.nav-list .arrow').forEach(function(a) {
        a.classList.remove('open');
    });

    // 根据角色权限控制菜单显示
    var allMenus = document.querySelectorAll('.sidebar-nav .nav-item[data-roles]');
    allMenus.forEach(function(item) {
        var roles = item.getAttribute('data-roles') || '';
        if (roles === 'all' || roles.indexOf(role) !== -1) {
            item.style.display = '';
        } else {
            item.style.display = 'none';
        }
    });

    // 高亮首页工作台并跳转
    var dashboard = document.querySelector('.nav-item[data-page="dashboard"]');
    if (dashboard) dashboard.classList.add('active');
    showPage('dashboard');

    // 角色名称映射
    var roleNames = {
        'super_admin': '超级管理员',
        'platform': '平台管理员',
        'merchant': '商家管理员',
        'house_keeper': '房源管家',
        'business_service': '商机客服',
        'vr_photographer': 'VR摄影师'
    };
    var roleName = roleNames[role] || role;

    // 更新左下角角色名称
    var roleLabel = document.getElementById('currentRoleName');
    if (roleLabel) roleLabel.textContent = roleName;

    showToast('已切换到角色: ' + roleName, 'success');
}

// ==================== 房源相关函数 ====================

// 查看房源详情
function viewHouse(id) {
    var house = null;
    if (mockHouses) {
        for (var hi = 0; hi < mockHouses.length; hi++) {
            if (mockHouses[hi].id === id) {
                house = mockHouses[hi];
                break;
            }
        }
    }
    if (!house && mockHouses && mockHouses.length > 0) {
        house = mockHouses[0];
    }
    if (!house) {
        showToast('房源不存在', 'error');
        return;
    }
    
    const content = `
        <div class="house-detail-modal">
            <div class="detail-tabs">
                <div class="detail-tab active" onclick="switchDetailTab(this,'basic')">基本信息</div>
                <div class="detail-tab" onclick="switchDetailTab(this,'room')">房间信息</div>
                <div class="detail-tab" onclick="switchDetailTab(this,'rental')">租赁信息</div>
                <div class="detail-tab" onclick="switchDetailTab(this,'audit')">审核信息</div>
                <div class="detail-tab" onclick="switchDetailTab(this,'images')">房源图片</div>
            </div>
            
            <div class="detail-panel" id="detailPanel-basic">
                <div class="detail-section">
                    <h4 class="section-title"><i class="fas fa-home"></i> 房源信息</h4>
                    <div class="detail-grid">
                        <div class="detail-item"><label>房源ID</label><span>${house.id}</span></div>
                        <div class="detail-item"><label>房源地址</label><span>${house.address}</span></div>
                        <div class="detail-item"><label>户型</label><span>${house.type}</span></div>
                        <div class="detail-item"><label>面积</label><span>${house.area}</span></div>
                        <div class="detail-item"><label>状态</label><span class="status-badge ${house.status}">${getStatusText(house.status)}</span></div>
                        <div class="detail-item"><label>发布时间</label><span>${house.time}</span></div>
                    </div>
                </div>
            </div>
            
            <div class="detail-panel" id="detailPanel-room" style="display:none;">
                <div class="detail-section">
                    <h4 class="section-title"><i class="fas fa-door-open"></i> 房间管理</h4>
                    <div class="room-list">
                        <div class="room-card">
                            <div class="room-header">
                                <span class="room-code">101A</span>
                                <span class="room-id">房源ID: ${house.id}-A</span>
                                <span class="status-badge online">已上架</span>
                            </div>
                        </div>
                    </div>
                </div>
            </div>
            
            <div class="detail-panel" id="detailPanel-rental" style="display:none;">
                <div class="detail-section">
                    <h4 class="section-title"><i class="fas fa-handshake"></i> 租赁方案</h4>
                    <p>租金: ${house.rent}</p>
                </div>
            </div>
            
            <div class="detail-panel" id="detailPanel-audit" style="display:none;">
                <div class="detail-section">
                    <h4 class="section-title"><i class="fas fa-certificate"></i> 审核信息</h4>
                    <div class="detail-grid">
                        <div class="detail-item"><label>审核状态</label><span class="status-badge online">已通过</span></div>
                        <div class="detail-item"><label>资质编号</label><span>BJ-2025-001234</span></div>
                    </div>
                </div>
            </div>
            
            <div class="detail-panel" id="detailPanel-images" style="display:none;">
                <div class="detail-section">
                    <h4 class="section-title"><i class="fas fa-images"></i> 房源图片</h4>
                    <p>图片展示区</p>
                </div>
            </div>
        </div>
    `;
    showModal('房源详情', content);
}

// 切换房源详情页签
function switchDetailTab(btn, tabId) {
    document.querySelectorAll('.detail-tab').forEach(t => t.classList.remove('active'));
    btn.classList.add('active');
    document.querySelectorAll('.detail-panel').forEach(p => p.style.display = 'none');
    const panel = document.getElementById('detailPanel-' + tabId);
    if (panel) panel.style.display = '';
}

// 获取状态文本
function getStatusText(status) {
    const statusMap = {
        'online': '已上架',
        'offline': '已下架',
        'pending': '待审核',
        'draft': '草稿',
        'problem': '问题房源'
    };
    return statusMap[status] || status;
}

// 编辑房源
function editHouse(id) {
    // 查找房源数据
    var house = null;
    if (mockHouses) {
        for (var hi = 0; hi < mockHouses.length; hi++) {
            if (mockHouses[hi].id === id) {
                house = mockHouses[hi];
                break;
            }
        }
    }
    if (!house) {
        showToast('房源不存在', 'error');
        return;
    }
    
    // 记录当前编辑的房源ID
    window.__editingHouseId = id;
    
    // 跳转到房源录入页
    showPage('house-add');
    
    // 重置步骤到第一步
    document.querySelectorAll('.step-content').forEach(function(s) { s.classList.remove('active'); });
    document.getElementById('step1').classList.add('active');
    document.querySelectorAll('.step-indicator .step').forEach(function(s, idx) {
        s.classList.remove('active', 'completed');
        if (idx === 0) s.classList.add('active');
    });
    
    // ★ 回填基础信息
    var rentTypeEl = document.querySelector('[name="rentType"]');
    if (rentTypeEl) rentTypeEl.value = house.rentType || '';
    
    // 回填小区（会联动省市区）
    if (house.community) {
        var communityInput = document.getElementById('communityInput');
        if (communityInput) communityInput.value = house.community;
        // 联动填充省市区
        if (house.province) {
            document.getElementById('provinceSelect').value = house.province;
            onProvinceChange(house.province);
        }
        if (house.city) {
            document.getElementById('citySelect').value = house.city;
            onCityChange(house.city);
        }
        if (house.district) {
            document.getElementById('districtSelect').value = house.district;
        }
    }
    
    // ★ 回填房源明细：先清空默认行，再按数据重建
    var detailBody = document.getElementById('houseDetailRows');
    if (detailBody) detailBody.innerHTML = '';
    houseRowCount = 0;
    
    if (house.rooms) {
        house.rooms.forEach(function(room) {
            addHouseRow();
            var idx = houseRowCount - 1;
            
            var buildingEl = document.querySelector('[name="building_' + idx + '"]');
            var unitEl = document.querySelector('[name="unit_' + idx + '"]');
            var roomNoEl = document.querySelector('[name="roomNo_' + idx + '"]');
            var roomCodeEl = document.querySelector('[name="roomCode_' + idx + '"]');
            var bedroomEl = document.querySelector('[name="bedroom_' + idx + '"]');
            var livingroomEl = document.querySelector('[name="livingroom_' + idx + '"]');
            var bathroomEl = document.querySelector('[name="bathroom_' + idx + '"]');
            var areaEl = document.querySelector('[name="area_' + idx + '"]');
            var floorEl = document.querySelector('[name="floor_' + idx + '"]');
            var totalFloorEl = document.querySelector('[name="totalFloor_' + idx + '"]');
            var orientationEl = document.querySelector('[name="orientation_' + idx + '"]');
            var decorationEl = document.querySelector('[name="decoration_' + idx + '"]');
            
            if (buildingEl) buildingEl.value = room.building || '';
            if (unitEl) unitEl.value = room.unit || '';
            if (roomNoEl) roomNoEl.value = room.roomNo || '';
            if (roomCodeEl) roomCodeEl.value = room.roomCode || '';
            if (bedroomEl) bedroomEl.value = room.bedroom || '';
            if (livingroomEl) livingroomEl.value = room.livingroom || '';
            if (bathroomEl) bathroomEl.value = room.bathroom || '';
            if (areaEl) areaEl.value = room.area || '';
            if (floorEl) floorEl.value = room.floor || '';
            if (totalFloorEl) totalFloorEl.value = room.totalFloor || '';
            if (orientationEl) orientationEl.value = room.orientation || '';
            if (decorationEl) decorationEl.value = room.decoration || '';
        });
    }
    
    // ★ 回填租赁信息数据
    rentalPlans = {};
    if (house.rentalPlans) {
        house.rentalPlans.forEach(function(plan, idx) {
            rentalPlans[idx] = [plan];
        });
    }
    
    showToast('已加载房源数据，可进行编辑', 'success');
}

// 删除房源
function deleteHouse(id) {
    if (confirm('确定删除该房源吗？')) {
        showToast(`房源 ${id} 已删除`, 'success');
    }
}

// 上架房源
function onlineHouse(id) {
    showToast(`房源 ${id} 已上架`, 'success');
}

// 下架房源
function offlineHouse(id) {
    showToast(`房源 ${id} 已下架`, 'success');
}

// 推广房源
function promoteHouse(id) {
    showToast(`推广房源 ${id}`, 'info');
}

// 查看VR
function viewVR(id) {
    var vrLinks = {
        1: 'https://vr.xiangshi.com/room/101',
        2: 'https://vr.xiangshi.com/room/502'
    };
    var vrLink = vrLinks[id] || 'https://vr.xiangshi.com/room/' + id;

    var content = '\
        <div class="vr-preview-panel">\
            <div class="vr-preview-frame">\
                <div class="vr-preview-placeholder">\
                    <i class="fas fa-vr-cardboard"></i>\
                    <p>VR全景预览区域</p>\
                    <span>实际环境中将加载第三方VR全景播放器</span>\
                </div>\
            </div>\
            <div class="vr-preview-info">\
                <div class="vr-preview-link">\
                    <label>VR链接：</label>\
                    <span class="vr-link-text">' + vrLink + '</span>\
                    <button class="btn-icon" title="复制链接" onclick="copyVRLink(' + id + ')"><i class="fas fa-copy"></i></button>\
                </div>\
                <div class="vr-preview-fee">\
                    <i class="fas fa-coins"></i>\
                    <span>展示费用：10象币/月</span>\
                </div>\
            </div>\
        </div>\
        <div class="modal-footer">\
            <button class="btn btn-outline" onclick="closeModal()">关闭</button>\
        </div>';
    showModal('VR预览', content);
}

// 切换VR展示状态
function toggleVRShow(id, isEnable) {
    if (isEnable) {
        // 开启展示：弹出支付象币确认
        var content = '\
            <div class="vr-pay-confirm">\
                <div class="vr-pay-icon"><i class="fas fa-coins"></i></div>\
                <h4>开启VR展示</h4>\
                <p>开启后，该房源的VR全景将在详情页展示</p>\
                <div class="vr-pay-fee">\
                    <span class="fee-label">展示费用</span>\
                    <span class="fee-value"><strong>10</strong> 象币/月</span>\
                </div>\
                <div class="vr-pay-balance">\
                    <span>当前余额：<strong>128</strong> 象币</span>\
                </div>\
            </div>\
            <div class="modal-footer">\
                <button class="btn btn-outline" onclick="closeSubModal()">取消</button>\
                <button class="btn btn-primary" onclick="confirmVREnable(' + id + ')">确认支付并开启</button>\
            </div>';
        showSubModal('支付确认', content);
    } else {
        // 关闭展示：直接关闭
        showToast('VR展示已关闭', 'success');
    }
}

// 确认开启VR展示（支付象币）
function confirmVREnable(id) {
    closeSubModal();
    showToast('VR展示已开启，已扣除10象币', 'success');
}

// ========== VR模块 - 房源录入/编辑集成 ==========

// 打开上传链接弹窗
function openVRLinkModal() {
    var content = '\
        <div class="form-group">\
            <label>VR链接 <span class="required">*</span></label>\
            <input type="text" class="form-control" id="vrLinkInput2" placeholder="粘贴VR全景链接，如：https://vr.xiangshi.com/xxx">\
        </div>\
        <div class="vr-coin-notice" style="margin-top:12px;">\
            <i class="fas fa-coins"></i>\
            <div>\
                <strong>VR展示服务</strong>\
                <p>展示费用为 <strong>10象币/月</strong>，开启展示后从余额自动扣除。</p>\
            </div>\
        </div>\
        <div class="modal-footer">\
            <button class="btn btn-outline" onclick="closeSubModal()">取消</button>\
            <button class="btn btn-primary" onclick="submitVRLink()">保存</button>\
        </div>';
    showSubModal('上传VR链接', content);
}

// 提交VR链接
function submitVRLink() {
    var link = document.getElementById('vrLinkInput2');
    if (!link || !link.value.trim()) {
        showToast('请填写VR链接', 'error');
        return;
    }
    closeSubModal();
    // 切换到已有VR状态
    document.getElementById('vrEmpty').style.display = 'none';
    document.getElementById('vrCard').style.display = 'flex';
    document.getElementById('vrCardLink').textContent = link.value.trim();
    document.getElementById('vrShootType').textContent = '自助拍摄';
    showToast('VR链接已保存', 'success');
}

// 打开预约摄影师弹窗
function openVRShootModal() {
    var content = '\
        <div class="vr-order-panel">\
            <div class="form-group">\
                <label>拍摄套餐</label>\
                <select class="form-control" id="vrPackage2">\
                    <option value="basic">基础套餐 - 299象币（3个全景点位）</option>\
                    <option value="standard">标准套餐 - 499象币（6个全景点位）</option>\
                    <option value="premium">豪华套餐 - 799象币（10个全景点位+精修）</option>\
                </select>\
            </div>\
            <div class="form-group">\
                <label>预约拍摄时间</label>\
                <input type="date" class="form-control" id="vrBookDate2">\
            </div>\
            <div class="form-group">\
                <label>联系电话</label>\
                <input type="text" class="form-control" id="vrBookPhone2" placeholder="请输入联系电话">\
            </div>\
            <div class="form-group">\
                <label>备注</label>\
                <textarea class="form-control" id="vrBookRemark2" rows="2" placeholder="特殊要求请备注"></textarea>\
            </div>\
        </div>\
        <div class="modal-footer">\
            <button class="btn btn-outline" onclick="closeSubModal()">取消</button>\
            <button class="btn btn-primary" onclick="submitVRShootOrder()">提交订单</button>\
        </div>';
    showSubModal('预约摄影师', content);
}

// 提交摄影师预约订单
function submitVRShootOrder() {
    var phone = document.getElementById('vrBookPhone2');
    if (!phone || !phone.value.trim()) {
        showToast('请填写联系电话', 'error');
        return;
    }
    closeSubModal();
    showToast('VR拍摄订单已提交，请等待摄影师联系', 'success');
}

// 预览VR卡片
function previewVRCard() {
    var link = document.getElementById('vrCardLink').textContent;
    var content = '\
        <div class="vr-preview-panel">\
            <div class="vr-preview-frame">\
                <div class="vr-preview-placeholder">\
                    <i class="fas fa-vr-cardboard"></i>\
                    <p>VR全景预览区域</p>\
                    <span>' + link + '</span>\
                </div>\
            </div>\
        </div>\
        <div class="modal-footer">\
            <button class="btn btn-outline" onclick="closeModal()">关闭</button>\
        </div>';
    showModal('VR预览', content);
}

// 编辑VR链接
function editVRLink() {
    var currentLink = document.getElementById('vrCardLink').textContent;
    var content = '\
        <div class="form-group">\
            <label>VR链接</label>\
            <input type="text" class="form-control" id="vrLinkEdit" value="' + currentLink + '">\
        </div>\
        <div class="modal-footer">\
            <button class="btn btn-outline" onclick="closeSubModal()">取消</button>\
            <button class="btn btn-primary" onclick="saveVREdit()">保存</button>\
        </div>';
    showSubModal('编辑VR链接', content);
}

function saveVREdit() {
    var link = document.getElementById('vrLinkEdit');
    if (link && link.value.trim()) {
        document.getElementById('vrCardLink').textContent = link.value.trim();
        closeSubModal();
        showToast('VR链接已更新', 'success');
    }
}

// 删除VR
function deleteVR() {
    if (confirm('确定删除该VR吗？删除后无法恢复。')) {
        document.getElementById('vrCard').style.display = 'none';
        document.getElementById('vrEmpty').style.display = 'block';
        showToast('VR已删除', 'success');
    }
}

// 切换VR展示状态（inline开关）
function toggleVRShowInline(checkbox) {
    var label = document.getElementById('vrToggleLabel');
    var badge = document.getElementById('vrStatusBadge');
    if (checkbox.checked) {
        // 开启展示
        label.textContent = '展示';
        badge.textContent = '展示中';
        badge.className = 'vr-status-badge online';
        showToast('VR展示已开启，已扣除10象币', 'success');
    } else {
        // 关闭展示
        label.textContent = '关闭';
        badge.textContent = '已关闭';
        badge.className = 'vr-status-badge offline';
        showToast('VR展示已关闭', 'success');
    }
}

// ========== VR订单系统 ==========

// 查看VR订单详情
function viewVROrderDetail(id) {
    var statusMap = {
        1: { name: '待接单', color: '#f56c6c' },
        2: { name: '拍摄中', color: '#409eff' },
        3: { name: '拍摄中', color: '#409eff' },
        4: { name: '已完成', color: '#67c23a' },
        5: { name: '已完成', color: '#67c23a' }
    };
    var status = statusMap[id] || { name: '拍摄中', color: '#409eff' };
    var content = '\
        <div class="vr-order-detail">\
            <div class="vr-order-status-bar" style="background:' + status.color + '">\
                <i class="fas fa-info-circle"></i>\
                <span>当前状态：' + status.name + '</span>\
            </div>\
            <div class="vr-order-info">\
                <div class="info-row"><label>订单编号：</label><span>VR2025050800' + id + '</span></div>\
                <div class="info-row"><label>关联房源：</label><span>望京SOHO T1 101室</span></div>\
                <div class="info-row"><label>拍摄套餐：</label><span>基础套餐（3个全景点位）</span></div>\
                <div class="info-row"><label>订单金额：</label><span>299象币</span></div>\
                <div class="info-row"><label>预约时间：</label><span>2025-05-15 14:00</span></div>\
                <div class="info-row"><label>联系电话：</label><span>138****8888</span></div>\
            </div>\
        </div>\
        <div class="modal-footer">\
            <button class="btn btn-outline" onclick="closeSubModal()">关闭</button>\
        </div>';
    showSubModal('订单详情', content);
}

// 联系摄影师
function contactPhotographer(id) {
    var content = '\
        <div class="vr-contact">\
            <div class="vr-contact-avatar"><i class="fas fa-user"></i></div>\
            <h4>摄影师 王师傅</h4>\
            <p>从业5年，专业拍摄VR全景</p>\
            <div class="vr-contact-phone">\
                <i class="fas fa-phone"></i>\
                <span>138-1234-5678</span>\
            </div>\
            <div class="vr-contact-time">\
                <i class="fas fa-clock"></i>\
                <span>预约拍摄时间：2025-05-15 14:00</span>\
            </div>\
        </div>\
        <div class="modal-footer">\
            <button class="btn btn-outline" onclick="closeSubModal()">关闭</button>\
            <button class="btn btn-primary" onclick="closeSubModal();showToast(&apos;已拨打电话&apos;, &apos;success&apos;)">立即联系</button>\
        </div>';
    showSubModal('联系摄影师', content);
}

// ========== 我的VR - 卡片拖拽排序 ==========

// 删除VR房源
function deleteVRHouse(id) {
    if (confirm('确定删除该VR吗？删除后房源详情页将不再展示VR。')) {
        var card = document.querySelector('.vr-house-card[data-id="' + id + '"]');
        if (card) card.remove();
        showToast('VR已删除', 'success');
    }
}

// 初始化拖拽排序（在页面加载后调用）
function initVRCardsDrag() {
    var list = document.getElementById('vrCardsList');
    if (!list) return;

    var draggedItem = null;

    list.addEventListener('dragstart', function(e) {
        draggedItem = e.target.closest('.vr-house-card');
        if (draggedItem) {
            draggedItem.classList.add('dragging');
            e.dataTransfer.effectAllowed = 'move';
        }
    });

    list.addEventListener('dragend', function(e) {
        if (draggedItem) {
            draggedItem.classList.remove('dragging');
            draggedItem = null;
            showToast('排序已更新', 'success');
        }
    });

    list.addEventListener('dragover', function(e) {
        e.preventDefault();
        var afterElement = getDragAfterElement(list, e.clientY);
        if (draggedItem) {
            if (afterElement == null) {
                list.appendChild(draggedItem);
            } else {
                list.insertBefore(draggedItem, afterElement);
            }
        }
    });
}

// 获取拖拽后的位置
function getDragAfterElement(container, y) {
    var draggableElements = [].slice.call(container.querySelectorAll('.vr-house-card:not(.dragging)'));
    return draggableElements.reduce(function(closest, child) {
        var box = child.getBoundingClientRect();
        var offset = y - box.top - box.height / 2;
        if (offset < 0 && offset > closest.offset) {
            return { offset: offset, element: child };
        }
        return closest;
    }, { offset: Number.NEGATIVE_INFINITY }).element;
}

// ========== 摄影师操作函数 ==========

// 摄影师接单
function photographerAcceptOrder(id) {
    var content = '\
        <div class="vr-confirm-replace">\
            <div class="vr-confirm-icon"><i class="fas fa-check-circle"></i></div>\
            <h4>确认接单</h4>\
            <p>接单后请按时上门拍摄，确保VR全景质量。</p>\
            <div class="vr-existing-info">\
                <span>订单编号：VR2025051200' + id + '</span>\
                <span>请在预约时间内完成拍摄并交付VR链接</span>\
            </div>\
        </div>\
        <div class="modal-footer">\
            <button class="btn btn-outline" onclick="closeSubModal()">取消</button>\
            <button class="btn btn-primary" onclick="confirmPhotographerAccept(' + id + ')">确认接单</button>\
        </div>';
    showSubModal('接单确认', content);
}

function confirmPhotographerAccept(id) {
    closeSubModal();
    showToast('接单成功，请按时上门拍摄', 'success');
}

// 摄影师上传VR链接
function photographerUploadVR(id) {
    var content = '\
        <div class="form-group">\
            <label>VR链接 <span class="required">*</span></label>\
            <input type="text" class="form-control" id="photographerVRLink" placeholder="粘贴拍摄完成的VR全景链接">\
        </div>\
        <div class="form-group">\
            <label>备注</label>\
            <textarea class="form-control" id="photographerVRRemark" rows="2" placeholder="如有特殊情况请备注"></textarea>\
        </div>\
        <div class="modal-footer">\
            <button class="btn btn-outline" onclick="closeSubModal()">取消</button>\
            <button class="btn btn-primary" onclick="confirmPhotographerUpload(' + id + ')">提交交付</button>\
        </div>';
    showSubModal('上传VR链接', content);
}

function confirmPhotographerUpload(id) {
    var link = document.getElementById('photographerVRLink');
    if (!link || !link.value.trim()) {
        showToast('请填写VR链接', 'error');
        return;
    }
    closeSubModal();
    showToast('VR已交付，订单状态已更新', 'success');
}

// 批量操作
function batchOnline() { showToast('批量上架', 'success'); }
function batchOffline() { showToast('批量下架', 'success'); }
function batchDelete() { showToast('批量删除', 'success'); }
function batchPromote() { showToast('批量推广', 'success'); }
function exportHouses() { showToast('导出房源', 'success'); }

// Mock数据（如果未定义）
if (typeof mockHouses === 'undefined') {
    var mockHouses = [
        {
            id: 1, code: 'FY20250501001',
            rentType: 'whole', province: 'beijing', city: 'beijing', district: 'chaoyang',
            community: '望京SOHO',
            rooms: [{
                building: 'T1', unit: '', roomNo: '101', roomCode: '101',
                bedroom: '2', livingroom: '1', bathroom: '1', area: '85',
                floor: '10', totalFloor: '28', orientation: 'south', decoration: 'fine'
            }],
            rentalPlans: [{ payment: '3', rent: '6500', serviceFee: '200', deposit: '6500', availableDate: '2025-06-01', manager: '1' }],
            status: 'online', time: '2025-05-01'
        },
        {
            id: 2, code: 'FY20250505002',
            rentType: 'share', province: 'beijing', city: 'beijing', district: 'haidian',
            community: '中关村软件园',
            rooms: [{
                building: '2号楼', unit: '', roomNo: '502', roomCode: '502',
                bedroom: '1', livingroom: '1', bathroom: '1', area: '45',
                floor: '5', totalFloor: '18', orientation: 'east', decoration: 'simple'
            }],
            rentalPlans: [{ payment: '1', rent: '4200', serviceFee: '100', deposit: '4200', availableDate: '2025-05-15', manager: '2' }],
            status: 'pending', time: '2025-05-05'
        },
        {
            id: 3, code: 'FY20250428003',
            rentType: 'whole', province: 'shanghai', city: 'shanghai', district: 'pudong',
            community: '陆家嘴金融中心',
            rooms: [{
                building: 'A座', unit: '', roomNo: '1801', roomCode: '1801',
                bedroom: '3', livingroom: '2', bathroom: '2', area: '120',
                floor: '18', totalFloor: '35', orientation: 'southeast', decoration: 'luxury'
            }],
            rentalPlans: [{ payment: '6', rent: '15000', serviceFee: '500', deposit: '30000', availableDate: '2025-07-01', manager: '1' }],
            status: 'problem', time: '2025-04-28'
        },
        {
            id: 4, code: 'FY20250510004',
            rentType: 'whole', province: 'beijing', city: 'beijing', district: 'chaoyang',
            community: '大望路万达广场',
            rooms: [{
                building: 'B座', unit: '3', roomNo: '1502', roomCode: '1502',
                bedroom: '2', livingroom: '2', bathroom: '1', area: '95',
                floor: '15', totalFloor: '30', orientation: 'south', decoration: 'fine'
            }],
            rentalPlans: [{ payment: '3', rent: '7800', serviceFee: '200', deposit: '7800', availableDate: '2025-06-15', manager: '2' }],
            status: 'online', time: '2025-05-10',
            hasVR: false
        }
    ];
}

// ==================== 通用交互补充 ====================

function initCommonInteractions() {
    if (window.__xddCommonInteractionsInited) return;
    window.__xddCommonInteractionsInited = true;

    document.addEventListener('click', function(e) {
        const tabBtn = e.target.closest('.tab-btn[data-tab]');
        if (tabBtn) {
            e.preventDefault();
            switchScopedTab(tabBtn);
            return;
        }

        const hashLink = e.target.closest('a[href^="#"]');
        if (hashLink) {
            const pageId = hashLink.getAttribute('href').slice(1);
            if (pageId && document.getElementById('page-' + pageId)) {
                e.preventDefault();
                location.hash = pageId;
                showPage(pageId);
            }
        }
    });

    window.addEventListener('hashchange', function() {
        const pageId = location.hash.slice(1);
        if (pageId && document.getElementById('page-' + pageId)) {
            showPage(pageId);
        }
    });
}

function switchScopedTab(btn) {
    const tabName = btn.dataset.tab;
    const scope = btn.closest('.modal, .sub-modal, .page') || document;
    const tabs = btn.closest('.tabs');
    const contents = scope.querySelector('.tab-contents');

    if (tabs) {
        tabs.querySelectorAll('.tab-btn').forEach(item => item.classList.remove('active'));
    }
    btn.classList.add('active');

    if (contents) {
        contents.querySelectorAll('.tab-content').forEach(panel => {
            if (panel.dataset.tab === tabName) panel.classList.add('active');
            else panel.classList.remove('active');
        });
    }
}

function openInfoModal(title, message) {
    showModal(title, `
        <div class="form-section">
            <p>${message}</p>
        </div>
        <div class="modal-footer">
            <button class="btn btn-primary" onclick="closeModal()">确定</button>
        </div>
    `);
}

function openFormModal(title, fields, submitText) {
    submitText = submitText || '保存';
    const fieldHtml = fields.map(field => `
        <div class="form-group">
            <label>${field.label}</label>
            <input class="form-control" placeholder="${field.placeholder || ''}" value="${field.value || ''}">
        </div>
    `).join('');
    showModal(title, `
        <div class="form-section">${fieldHtml}</div>
        <div class="modal-footer">
            <button class="btn btn-outline" onclick="closeModal()">取消</button>
            <button class="btn btn-primary" onclick="closeModal();showToast('${title}已提交','success')">${submitText}</button>
        </div>
    `);
}

function removeCurrentRow(el, message) {
    const row = el && el.closest ? el.closest('tr') : null;
    if (row && row.parentNode) row.parentNode.removeChild(row);
    showToast(message, 'success');
}

function showLogin() {
    document.getElementById('registerPage').style.display = 'none';
    document.getElementById('successPage').style.display = 'none';
    document.getElementById('loginPage').style.display = 'flex';
}

function showRegister() {
    document.getElementById('loginPage').style.display = 'none';
    document.getElementById('successPage').style.display = 'none';
    document.getElementById('registerPage').style.display = 'flex';
}

function submitRegister() {
    document.getElementById('registerPage').style.display = 'none';
    document.getElementById('successPage').style.display = 'flex';
}

function closeFacilityModal() {
    const modal = document.getElementById('facilityModal');
    if (modal) modal.style.display = 'none';
}

function closeRemarkModal() {
    const modal = document.getElementById('remarkModal');
    if (modal) modal.style.display = 'none';
}

function saveRemark() {
    const tenantReqEl = document.getElementById('remarkTenantReq');
    const descEl = document.getElementById('remarkDesc');
    const tenantReq = tenantReqEl ? tenantReqEl.value : '';
    const desc = descEl ? descEl.value : '';
    // 保存到当前行的数据中
    if (typeof currentRemarkRow !== 'undefined' && currentRemarkRow !== null) {
        if (!rentalExtraData[currentRemarkRow]) rentalExtraData[currentRemarkRow] = {};
        rentalExtraData[currentRemarkRow].tenantReq = tenantReq;
        rentalExtraData[currentRemarkRow].desc = desc;
    }
    closeRemarkModal();
    showToast('备注已保存', 'success');
}

function switchFacilityTab(type) {
    const tabMap = { furniture: 'facilityFurniture', appliance: 'facilityAppliance', other: 'facilityOther' };
    document.querySelectorAll('.facility-tab').forEach(tab => tab.classList.remove('active'));
    document.querySelectorAll('.facility-content').forEach(content => content.style.display = 'none');
    var facilityTabs = document.querySelectorAll('.facility-tab');
    var activeTab = null;
    for (var fi = 0; fi < facilityTabs.length; fi++) {
        var onclick = facilityTabs[fi].getAttribute('onclick');
        if (onclick && onclick.indexOf(type) !== -1) {
            activeTab = facilityTabs[fi];
            break;
        }
    }
    const activeContent = document.getElementById(tabMap[type]);
    if (activeTab) activeTab.classList.add('active');
    if (activeContent) activeContent.style.display = '';
}

function confirmFacility() {
    closeFacilityModal();
    showToast('房内配置已保存', 'success');
}

function addAddress() {
    var content = '\
        <div class="address-form">\
            <div class="form-row">\
                <div class="form-group required">\
                    <label>省 <span class="required-mark">*</span></label>\
                    <select class="form-control" id="addrProvince" onchange="updateCityOptions()">\
                        <option value="">请选择省份</option>\
                        <option value="beijing">北京市</option>\
                        <option value="shanghai">上海市</option>\
                        <option value="guangdong">广东省</option>\
                        <option value="zhejiang">浙江省</option>\
                        <option value="jiangsu">江苏省</option>\
                    </select>\
                </div>\
                <div class="form-group required">\
                    <label>市 <span class="required-mark">*</span></label>\
                    <select class="form-control" id="addrCity">\
                        <option value="">请选择城市</option>\
                    </select>\
                </div>\
            </div>\
            <div class="form-row">\
                <div class="form-group required">\
                    <label>楼盘 <span class="required-mark">*</span></label>\
                    <select class="form-control" id="addrBuilding">\
                        <option value="">请选择楼盘</option>\
                        <option value="1">望京SOHO</option>\
                        <option value="2">中关村软件园</option>\
                        <option value="3">国贸中心</option>\
                        <option value="4">大望路万达广场</option>\
                    </select>\
                </div>\
                <div class="form-group required">\
                    <label>栋座 <span class="required-mark">*</span></label>\
                    <input type="text" class="form-control" id="addrBlock" placeholder="如：A座、1号楼">\
                </div>\
            </div>\
            <div class="form-row">\
                <div class="form-group required">\
                    <label>单元 <span class="required-mark">*</span></label>\
                    <input type="text" class="form-control" id="addrUnit" placeholder="如：1单元、2单元">\
                </div>\
                <div class="form-group required">\
                    <label>门牌号 <span class="required-mark">*</span></label>\
                    <input type="text" class="form-control" id="addrDoorNo" placeholder="如：101、202">\
                </div>\
            </div>\
            <div class="form-row">\
                <div class="form-group required">\
                    <label>房屋用途 <span class="required-mark">*</span></label>\
                    <select class="form-control" id="addrUsage">\
                        <option value="">请选择</option>\
                        <option value="residential">住宅</option>\
                        <option value="shop">商铺</option>\
                        <option value="villa">别墅</option>\
                        <option value="apartment">公寓</option>\
                    </select>\
                </div>\
                <div class="form-group required">\
                    <label>房号类型 <span class="required-mark">*</span></label>\
                    <select class="form-control" id="addrRoomType">\
                        <option value="">请选择</option>\
                        <option value="commercial_residential">商住楼</option>\
                        <option value="residential_apartment">住宅公寓</option>\
                        <option value="ordinary_residential">普通住宅</option>\
                        <option value="duplex_residential">复式住宅</option>\
                        <option value="garden_residential">花园洋房式住宅</option>\
                        <option value="small_residential">小户型住宅</option>\
                        <option value="large_flat">大平层</option>\
                    </select>\
                </div>\
            </div>\
            <div class="form-row">\
                <div class="form-group required">\
                    <label>所在楼层 <span class="required-mark">*</span></label>\
                    <input type="number" class="form-control" id="addrFloor" placeholder="如：15">\
                </div>\
                <div class="form-group required">\
                    <label>总楼层 <span class="required-mark">*</span></label>\
                    <input type="number" class="form-control" id="addrTotalFloor" placeholder="如：30">\
                </div>\
            </div>\
            <div class="form-row">\
                <div class="form-group required">\
                    <label>面积 <span class="required-mark">*</span></label>\
                    <div class="input-with-unit">\
                        <input type="number" class="form-control" id="addrArea" placeholder="如：95">\
                        <span class="unit">㎡</span>\
                    </div>\
                </div>\
                <div class="form-group required">\
                    <label>产权地址 <span class="required-mark">*</span></label>\
                    <input type="text" class="form-control" id="addrProperty" placeholder="完整产权地址">\
                </div>\
            </div>\
            <div class="form-row">\
                <div class="form-group required">\
                    <label>联系人 <span class="required-mark">*</span></label>\
                    <input type="text" class="form-control" id="addrContact" placeholder="请输入联系人姓名">\
                </div>\
                <div class="form-group required">\
                    <label>联系电话 <span class="required-mark">*</span></label>\
                    <input type="text" class="form-control" id="addrPhone" placeholder="请输入联系电话">\
                </div>\
            </div>\
        </div>\
        <div class="modal-footer">\
            <button class="btn btn-outline" onclick="closeModal()">取消</button>\
            <button class="btn btn-primary" onclick="submitAddressApply()">提交申请</button>\
        </div>';
    showModal('申请新地址', content);
}

// 省市二级联动
function updateCityOptions() {
    var province = document.getElementById('addrProvince');
    var city = document.getElementById('addrCity');
    if (!province || !city) return;

    var cityMap = {
        'beijing': [{value: 'beijing', text: '北京市'}],
        'shanghai': [{value: 'shanghai', text: '上海市'}],
        'guangdong': [
            {value: 'guangzhou', text: '广州市'},
            {value: 'shenzhen', text: '深圳市'},
            {value: 'dongguan', text: '东莞市'}
        ],
        'zhejiang': [
            {value: 'hangzhou', text: '杭州市'},
            {value: 'ningbo', text: '宁波市'},
            {value: 'wenzhou', text: '温州市'}
        ],
        'jiangsu': [
            {value: 'nanjing', text: '南京市'},
            {value: 'suzhou', text: '苏州市'},
            {value: 'wuxi', text: '无锡市'}
        ]
    };

    var selectedProvince = province.value;
    var cities = cityMap[selectedProvince] || [];

    city.innerHTML = '<option value="">请选择城市</option>';
    for (var i = 0; i < cities.length; i++) {
        var option = document.createElement('option');
        option.value = cities[i].value;
        option.textContent = cities[i].text;
        city.appendChild(option);
    }
}

function submitAddressApply() {
    var province = document.getElementById('addrProvince');
    var city = document.getElementById('addrCity');
    var building = document.getElementById('addrBuilding');
    var block = document.getElementById('addrBlock');
    var unit = document.getElementById('addrUnit');
    var doorNo = document.getElementById('addrDoorNo');
    var usage = document.getElementById('addrUsage');
    var roomType = document.getElementById('addrRoomType');
    var floor = document.getElementById('addrFloor');
    var totalFloor = document.getElementById('addrTotalFloor');
    var area = document.getElementById('addrArea');
    var property = document.getElementById('addrProperty');
    var contact = document.getElementById('addrContact');
    var phone = document.getElementById('addrPhone');

    if (!province || !province.value) { showToast('请选择省份', 'error'); return; }
    if (!city || !city.value) { showToast('请选择城市', 'error'); return; }
    if (!building || !building.value) { showToast('请选择楼盘', 'error'); return; }
    if (!block || !block.value.trim()) { showToast('请填写栋座', 'error'); return; }
    if (!unit || !unit.value.trim()) { showToast('请填写单元', 'error'); return; }
    if (!doorNo || !doorNo.value.trim()) { showToast('请填写门牌号', 'error'); return; }
    if (!usage || !usage.value) { showToast('请选择房屋用途', 'error'); return; }
    if (!roomType || !roomType.value) { showToast('请选择房号类型', 'error'); return; }
    if (!floor || !floor.value) { showToast('请填写所在楼层', 'error'); return; }
    if (!totalFloor || !totalFloor.value) { showToast('请填写总楼层', 'error'); return; }
    if (!area || !area.value) { showToast('请填写面积', 'error'); return; }
    if (!property || !property.value.trim()) { showToast('请填写产权地址', 'error'); return; }
    if (!contact || !contact.value.trim()) { showToast('请填写联系人', 'error'); return; }
    if (!phone || !phone.value.trim()) { showToast('请填写联系电话', 'error'); return; }

    closeModal();
    showToast('地址申请已提交，等待审核', 'success');
}

function editAddress(id) {
    var addressMap = {
        1: {
            code: 'ADR001',
            area: '北京市朝阳区',
            community: '望京花园',
            building: '1号楼',
            unit: '1单元',
            room: '101',
            usage: '住宅',
            roomType: '普通住宅',
            floor: '10 / 28层',
            houseArea: '85㎡',
            propertyAddress: '北京市朝阳区望京花园1号楼1单元101',
            contact: '张经理',
            phone: '138****5678',
            status: '已通过',
            applyTime: '2025-05-01 10:00:00',
            auditTime: '2025-05-02 14:20:00',
            auditRemark: '地址信息完整，产权地址与楼栋门牌匹配。'
        },
        2: {
            code: 'ADR002',
            area: '北京市海淀区',
            community: '中关村软件园',
            building: '2号楼',
            unit: '-',
            room: '502',
            usage: '公寓',
            roomType: '商住楼',
            floor: '5 / 18层',
            houseArea: '45㎡',
            propertyAddress: '北京市海淀区中关村软件园2号楼502',
            contact: '李经理',
            phone: '159****1234',
            status: '待审核',
            applyTime: '2025-05-05 09:30:00',
            auditTime: '-',
            auditRemark: '平台审核中。'
        },
        3: {
            code: 'ADR003',
            area: '上海市浦东新区',
            community: '陆家嘴金融中心',
            building: 'A座',
            unit: '-',
            room: '1801',
            usage: '公寓',
            roomType: '大平层',
            floor: '18 / 32层',
            houseArea: '120㎡',
            propertyAddress: '上海市浦东新区陆家嘴金融中心A座1801',
            contact: '王经理',
            phone: '186****8899',
            status: '已驳回',
            applyTime: '2025-05-06 16:45:00',
            auditTime: '2025-05-08 11:00:00',
            auditRemark: '产权地址与申请门牌号不一致，请核实后重新提交。'
        }
    };
    var address = addressMap[id] || addressMap[1];
    var content = `
        <div class="detail-grid">
            <div class="detail-item"><label>地址ID</label><span>${address.code}</span></div>
            <div class="detail-item"><label>省市区</label><span>${address.area}</span></div>
            <div class="detail-item"><label>小区</label><span>${address.community}</span></div>
            <div class="detail-item"><label>楼栋</label><span>${address.building}</span></div>
            <div class="detail-item"><label>单元</label><span>${address.unit}</span></div>
            <div class="detail-item"><label>门牌号</label><span>${address.room}</span></div>
            <div class="detail-item"><label>房屋用途</label><span>${address.usage}</span></div>
            <div class="detail-item"><label>房号类型</label><span>${address.roomType}</span></div>
            <div class="detail-item"><label>楼层</label><span>${address.floor}</span></div>
            <div class="detail-item"><label>面积</label><span>${address.houseArea}</span></div>
            <div class="detail-item"><label>联系人</label><span>${address.contact}</span></div>
            <div class="detail-item"><label>联系电话</label><span>${address.phone}</span></div>
            <div class="detail-item" style="grid-column: 1 / -1;"><label>产权地址</label><span>${address.propertyAddress}</span></div>
            <div class="detail-item"><label>审核状态</label><span>${address.status}</span></div>
            <div class="detail-item"><label>申请时间</label><span>${address.applyTime}</span></div>
            <div class="detail-item"><label>审核时间</label><span>${address.auditTime}</span></div>
            <div class="detail-item" style="grid-column: 1 / -1;"><label>审核备注</label><span>${address.auditRemark}</span></div>
        </div>
        <div class="modal-footer" style="margin-top: 16px;">
            <button class="btn btn-primary" onclick="closeModal()">关闭</button>
        </div>
    `;
    showModal('地址申请详情', content);
}

function resubmitAddress(id) {
    openInfoModal('重新提交地址', `地址 ADR00${id} 已进入重新提交流程。`);
}

function viewProblemDetail(id) {
    openInfoModal('问题详情', `问题记录 ${id}：请根据平台审核意见补充资料后重新提交。`);
}

function fixProblemHouse(id) {
    editHouse(id);
}

function copyVRLink(id) { showToast(`VR链接 ${id} 已复制`, 'success'); }
function cancelVROrder(id) { showToast(`VR订单 ${id} 已取消`, 'success'); }
function apply400() { openFormModal('申请开通400', [{ label: '联系人', placeholder: '请输入联系人' }, { label: '联系电话', placeholder: '请输入联系电话' }], '提交申请'); }
function playRecording(id) { openInfoModal('播放录音', `正在播放第 ${id} 条通话录音。`); }
function viewCallDetail(id) { openInfoModal('来电详情', `来电记录 ${id} 的客户、房源和跟进信息。`); }
function callback(phone) { showToast(`正在回拨 ${phone}`, 'success'); }
function sendHouse() { showToast('房源卡片已发送', 'success'); }
function markIntention() { showToast('已标记为意向客户', 'success'); }
function confirmAppointment(id) { showToast(`预约 ${id} 已确认`, 'success'); }
function modifyAppointment(id) { openFormModal('修改预约', [{ label: '预约时间', placeholder: '请选择新的预约时间' }, { label: '备注', placeholder: '请输入备注' }]); }
function viewBusinessDetail(id) { openInfoModal('商机详情', `商机 ${id} 的客户画像、咨询房源和跟进记录。`); }
function assignBusiness() { openFormModal('批量分配商机', [{ label: '分配人员', placeholder: '请输入员工姓名' }], '确认分配'); }
function assignSingle(id) { openFormModal('分配商机', [{ label: '分配人员', placeholder: '请输入员工姓名' }], '确认分配'); }
function transferBusiness(id) { openFormModal('转移商机', [{ label: '接收人员', placeholder: '请输入员工姓名' }], '确认转移'); }
function addFollowRecord(id) { openFormModal('新增跟进记录', [{ label: '跟进内容', placeholder: '请输入跟进内容' }, { label: '下次跟进时间', placeholder: '请输入时间' }], '保存记录'); }
function viewFollowHistory(id) { openInfoModal('跟进历史', `商机 ${id} 的历史跟进记录。`); }
function buyProduct(id) { showToast(`推广产品 ${id} 已加入购买流程`, 'success'); }
function showProductGuide() { openInfoModal('推广产品说明', '推广产品支持置顶、商机获取、品牌曝光等形式，可按天数或商机数量购买。'); }
function applyActivity(id) { showToast(`活动 ${id} 已报名`, 'success'); }
function viewPromoEffect(id) { openInfoModal('推广效果', `推广订单 ${id} 的曝光、点击和转化数据。`); }
function exportPromoData() { showToast('推广数据已导出', 'success'); }
function payDeposit() { showToast('保证金缴纳功能已打开', 'success'); }
function refundDeposit() { showToast('退还申请已提交', 'success'); }
function rechargePoints() { openFormModal('象币充值', [{ label: '充值金额', placeholder: '请输入金额' }], '确认充值'); }
function setPointsReminder() { openFormModal('余额提醒', [{ label: '提醒阈值', placeholder: '请输入象币余额阈值' }]); }
function viewSettlementDetail(id) { openInfoModal('结算明细', `结算记录 ${id} 的收入、扣款和到账信息。`); }
function addRole() { openFormModal('新建角色', [{ label: '角色名称', placeholder: '请输入角色名称' }, { label: '角色说明', placeholder: '请输入说明' }]); }
function editRole(id) { openFormModal('编辑角色', [{ label: '角色名称', value: `角色${id}` }]); }
function copyRole(id) { showToast(`角色 ${id} 已复制`, 'success'); }
function configPermission(id) { openInfoModal('权限配置', `正在配置角色 ${id} 的菜单和按钮权限。`); }
function addEmployee() { openFormModal('新增员工', [{ label: '姓名', placeholder: '请输入姓名' }, { label: '手机号', placeholder: '请输入手机号' }]); }
function editEmployee(id) { openFormModal('编辑员工', [{ label: '姓名', value: `员工${id}` }]); }
function disableEmployee(id) { showToast(`员工 ${id} 已停用`, 'success'); }
function resetPassword(id) { showToast(`员工 ${id} 密码已重置`, 'success'); }
function addDepartment() { openFormModal('新增部门', [{ label: '部门名称', placeholder: '请输入部门名称' }]); }
function addSubDepartment(id) { openFormModal('新增子部门', [{ label: '子部门名称', placeholder: '请输入子部门名称' }]); }
function editDepartment(id) { openFormModal('编辑部门', [{ label: '部门名称', value: `部门${id}` }]); }
function deleteDepartment(id) { showToast(`部门 ${id} 已删除`, 'success'); }
function viewUserDetail(id) { openInfoModal('用户详情', `用户 ${id} 的基础信息、认证状态和租房行为。`); }
function showTenantPortrait(id) {
    const modal = document.getElementById('tenantPortraitModal');
    if (modal) modal.style.display = 'flex';
}
function closeTenantPortrait() {
    const modal = document.getElementById('tenantPortraitModal');
    if (modal) modal.style.display = 'none';
}
function searchUsers() { showToast('用户列表已筛选', 'success'); }
function resetUserSearch() { showToast('筛选条件已重置', 'success'); }
function resendSMS(id) { showToast(`已向用户 ${id} 重发短信`, 'success'); }
function viewMerchant(id) { openInfoModal('商家详情', `商家 ${id} 的资质、房源和经营数据。`); }
function editMerchant(id) { openFormModal('编辑商家', [{ label: '商家名称', value: `商家${id}` }]); }
function enableMerchant(id) { showToast(`商家 ${id} 已启用`, 'success'); }
function configMerchantLevel(id) { openFormModal('商家等级配置', [{ label: '商家等级', placeholder: '请输入等级' }]); }
function auditMerchant(id) { showToast(`商家 ${id} 审核已处理`, 'success'); }
function addRule() { openFormModal('新建规则', [{ label: '规则名称', placeholder: '请输入规则名称' }, { label: '规则说明', placeholder: '请输入规则说明' }]); }
function editRule(id) { openFormModal('编辑规则', [{ label: '规则名称', value: `规则${id}` }]); }
function disableRule(id) { showToast(`规则 ${id} 已停用`, 'success'); }
function audit400(id) { showToast(`400号码审核 ${id} 已处理`, 'success'); }
function auditHouse(id) { showToast(`房源审核 ${id} 已处理`, 'success'); }
function auditAddress(id) { showToast(`地址审核 ${id} 已处理`, 'success'); }
function exportData() { showToast('数据已导出', 'success'); }
function savePromoPricing() { showToast('置顶推广定价已保存', 'success'); }
function deleteBizPricing(el) { removeCurrentRow(el, '商圈定价已删除'); }
function deleteStationPricing(el) { removeCurrentRow(el, '地铁站定价已删除'); }
function onBizCityChange(value) {
    const panel = document.getElementById('bizDistrictPanel');
    const tree = document.getElementById('bizDistrictTree');
    if (!panel || !tree) return;
    panel.style.display = value ? 'block' : 'none';
    tree.innerHTML = value ? `
        <div class="tree-group">
            <label><input type="checkbox" checked> 朝阳区</label>
            <div class="tree-children">
                <label><input type="checkbox" checked> 望京商圈</label>
                <label><input type="checkbox"> 国贸商圈</label>
            </div>
        </div>
    ` : '';
}
function onStationCityChange(value) {
    const panel = document.getElementById('stationLinePanel');
    const tree = document.getElementById('stationLineTree');
    if (!panel || !tree) return;
    panel.style.display = value ? 'block' : 'none';
    tree.innerHTML = value ? `
        <div class="tree-group">
            <label><input type="checkbox" checked> 1号线</label>
            <div class="tree-children">
                <label><input type="checkbox" checked> 国贸站</label>
                <label><input type="checkbox"> 望京站</label>
            </div>
        </div>
    ` : '';
}
function previewLicense(input) {
    const preview = document.getElementById('licensePreview');
    const file = input.files && input.files[0];
    if (!preview || !file) return;
    preview.innerHTML = `<div class="preview-item"><i class="fas fa-file-image"></i><span>${file.name}</span></div>`;
}
function switchPricingTab(tab, type) {
    const card = tab.closest('.section-card');
    if (!card) return;
    card.querySelectorAll('.config-tab').forEach(item => item.classList.remove('active'));
    tab.classList.add('active');
    card.querySelectorAll('.pricing-panel').forEach(panel => panel.style.display = 'none');
    const idMap = {
        'biz-city': 'bizCityPanel',
        'biz-list': 'bizListPanel',
        'station-city': 'stationCityPanel',
        'station-list': 'stationListPanel'
    };
    const panel = document.getElementById(idMap[type]);
    if (panel) panel.style.display = '';
}
// 图片分类定义
var imageCategories = [
    { key: 'community', label: '小区图', icon: 'fa-building' },
    { key: 'indoor',    label: '室内图', icon: 'fa-couch' },
    { key: 'floorplan', label: '户型图', icon: 'fa-drafting-compass' },
    { key: 'other',     label: '其他',   icon: 'fa-images' }
];

// 当前图片管理数据（按分类存储）
var houseImagesData = {};

// 当前激活的图片分类
var currentImageCategory = 'community';

// 管理房源图片
function manageHouseImages(id) {
    var house = null;
    if (mockHouses) {
        for (var hi = 0; hi < mockHouses.length; hi++) {
            if (mockHouses[hi].id === id) { house = mockHouses[hi]; break; }
        }
    }
    var houseLabel = house ? (house.code || '房源' + id) : '房源' + id;
    window.__imageHouseId = id;

    // 初始化各分类的mock图片数据
    houseImagesData = {
        community: [
            { name: '小区大门.jpg', isCover: true },
            { name: '小区花园.jpg', isCover: false },
            { name: '周边配套.jpg', isCover: false }
        ],
        indoor: [
            { name: '客厅-全景.jpg', isCover: false },
            { name: '主卧.jpg', isCover: false },
            { name: '厨房.jpg', isCover: false },
            { name: '卫生间.jpg', isCover: false }
        ],
        floorplan: [
            { name: 'A户型平面图.jpg', isCover: false }
        ],
        other: []
    };
    currentImageCategory = 'community';

    // 构建分类Tab
    var tabHtml = '<div class="image-category-tabs">';
    for (var i = 0; i < imageCategories.length; i++) {
        var cat = imageCategories[i];
        var count = houseImagesData[cat.key] ? houseImagesData[cat.key].length : 0;
        var activeClass = i === 0 ? ' active' : '';
        tabHtml += '<button class="img-cat-btn' + activeClass + '" data-cat="' + cat.key + '" onclick="switchImageCategory(\'' + cat.key + '\')">';
        tabHtml += '<i class="fas ' + cat.icon + '"></i> ' + cat.label;
        tabHtml += ' <span class="img-cat-count">' + count + '</span>';
        tabHtml += '</button>';
    }
    tabHtml += '</div>';

    var content = '\
        <div class="image-manager">\
            ' + tabHtml + '\
            <div class="image-upload-area" onclick="triggerImageUpload()">\
                <i class="fas fa-cloud-upload-alt"></i>\
                <p>点击上传<span class="upload-cat-label">小区图</span></p>\
                <span class="upload-hint">支持 JPG、PNG 格式，单张不超过 5MB</span>\
                <input type="file" id="houseImageInput" multiple accept="image/*" style="display:none" onchange="handleImageUpload(this)">\
            </div>\
            <div class="image-list" id="imageList"></div>\
        </div>\
        <div class="modal-footer">\
            <button class="btn btn-outline" onclick="closeModal()">关闭</button>\
            <button class="btn btn-primary" onclick="saveHouseImages(' + id + ')">保存</button>\
        </div>';
    showModal(houseLabel + ' - 图片管理', content);

    // 渲染初始分类的图片列表
    renderImageList();
}

// 切换图片分类
function switchImageCategory(catKey) {
    currentImageCategory = catKey;
    // 更新Tab激活状态
    var btns = document.querySelectorAll('.img-cat-btn');
    for (var i = 0; i < btns.length; i++) {
        if (btns[i].getAttribute('data-cat') === catKey) btns[i].classList.add('active');
        else btns[i].classList.remove('active');
    }
    // 更新上传区域提示文字
    var catLabel = document.querySelector('.upload-cat-label');
    if (catLabel) {
        for (var j = 0; j < imageCategories.length; j++) {
            if (imageCategories[j].key === catKey) {
                catLabel.textContent = imageCategories[j].label;
                break;
            }
        }
    }
    // 渲染对应分类的图片列表
    renderImageList();
}

// 渲染当前分类的图片列表
function renderImageList() {
    var list = document.getElementById('imageList');
    if (!list) return;
    var images = houseImagesData[currentImageCategory] || [];
    if (images.length === 0) {
        list.innerHTML = '<div class="image-empty"><i class="fas fa-inbox"></i><p>暂无图片，请上传</p></div>';
        return;
    }
    var html = '';
    for (var i = 0; i < images.length; i++) {
        var img = images[i];
        var coverHtml = img.isCover ? '<div class="img-cover-badge">封面</div>' : '';
        var coverClass = img.isCover ? ' img-card-cover' : '';
        html += '<div class="img-card' + coverClass + '">';
        html += '<div class="img-card-thumb"><i class="fas fa-image"></i></div>';
        html += coverHtml;
        html += '<div class="img-card-body">';
        html += '<span class="img-card-name" title="' + img.name + '">' + img.name + '</span>';
        html += '</div>';
        html += '<div class="img-card-hover">';
        html += '<button class="img-card-btn" title="查看大图" onclick="previewImage(' + i + ')"><i class="fas fa-search-plus"></i></button>';
        html += '<button class="img-card-btn" title="设为封面" onclick="setImageCover(' + i + ')"><i class="fas fa-crown"></i></button>';
        html += '<button class="img-card-btn img-card-btn-del" title="删除" onclick="removeImageItem(' + i + ')"><i class="fas fa-trash-alt"></i></button>';
        html += '</div>';
        html += '</div>';
    }
    list.innerHTML = html;
}

// 查看大图
var previewScale = 1;
var previewMinScale = 0.3;
var previewMaxScale = 5;

function previewImage(index) {
    var images = houseImagesData[currentImageCategory] || [];
    var img = images[index];
    if (!img) return;
    previewScale = 1;

    // 如果已有预览层则移除
    var old = document.getElementById('previewOverlay');
    if (old) old.parentNode.removeChild(old);

    // 创建全屏预览层
    var overlay = document.createElement('div');
    overlay.id = 'previewOverlay';
    overlay.className = 'preview-overlay';
    overlay.onclick = function(e) { if (e.target === overlay) closePreview(); };

    var content = '<div class="preview-toolbar">';
    content += '<button class="preview-tool-btn" onclick="previewZoom(-0.2)" title="缩小"><i class="fas fa-search-minus"></i></button>';
    content += '<span class="preview-scale-text" id="previewScaleText">100%</span>';
    content += '<button class="preview-tool-btn" onclick="previewZoom(0.2)" title="放大"><i class="fas fa-search-plus"></i></button>';
    content += '<button class="preview-tool-btn" onclick="previewReset()" title="重置"><i class="fas fa-expand"></i></button>';
    content += '<button class="preview-tool-btn" onclick="closePreview()" title="关闭"><i class="fas fa-times"></i></button>';
    content += '</div>';
    content += '<div class="preview-img-wrap" id="previewImgWrap">';
    content += '<div class="preview-img-box" id="previewImgBox"><i class="fas fa-image"></i><p>' + img.name + '</p></div>';
    content += '</div>';

    overlay.innerHTML = content;
    document.body.appendChild(overlay);

    // 绑定滚轮缩放
    var wrap = document.getElementById('previewImgWrap');
    if (wrap) {
        wrap.addEventListener('wheel', function(e) {
            e.preventDefault();
            var delta = e.deltaY > 0 ? -0.15 : 0.15;
            previewZoom(delta);
        }, { passive: false });
    }
}

function previewZoom(delta) {
    previewScale = Math.max(previewMinScale, Math.min(previewMaxScale, previewScale + delta));
    var box = document.getElementById('previewImgBox');
    var text = document.getElementById('previewScaleText');
    if (box) box.style.transform = 'scale(' + previewScale + ')';
    if (text) text.textContent = Math.round(previewScale * 100) + '%';
}

function previewReset() {
    previewScale = 1;
    var box = document.getElementById('previewImgBox');
    var text = document.getElementById('previewScaleText');
    if (box) box.style.transform = 'scale(1)';
    if (text) text.textContent = '100%';
}

function closePreview() {
    var overlay = document.getElementById('previewOverlay');
    if (overlay) overlay.parentNode.removeChild(overlay);
}

// 更新分类Tab上的数量
function updateCategoryCount(catKey) {
    var btns = document.querySelectorAll('.img-cat-btn');
    for (var i = 0; i < btns.length; i++) {
        if (btns[i].getAttribute('data-cat') === catKey) {
            var countEl = btns[i].querySelector('.img-cat-count');
            if (countEl) {
                var count = houseImagesData[catKey] ? houseImagesData[catKey].length : 0;
                countEl.textContent = count;
            }
            break;
        }
    }
}

// 触发图片上传
function triggerImageUpload() {
    var input = document.getElementById('houseImageInput');
    if (input) input.click();
}

// 处理图片上传
function handleImageUpload(input) {
    if (!input.files || input.files.length === 0) return;
    if (!houseImagesData[currentImageCategory]) houseImagesData[currentImageCategory] = [];
    for (var i = 0; i < input.files.length; i++) {
        houseImagesData[currentImageCategory].push({ name: input.files[i].name, isCover: false });
    }
    input.value = '';
    updateCategoryCount(currentImageCategory);
    renderImageList();
    showToast('图片已添加到当前分类', 'success');
}

// 设为封面
function setImageCover(index) {
    // 清除所有分类的封面标记
    for (var catKey in houseImagesData) {
        if (houseImagesData.hasOwnProperty(catKey)) {
            var imgs = houseImagesData[catKey];
            for (var j = 0; j < imgs.length; j++) {
                imgs[j].isCover = false;
            }
        }
    }
    // 设置当前图片为封面
    var images = houseImagesData[currentImageCategory];
    if (images && images[index]) {
        images[index].isCover = true;
    }
    renderImageList();
    showToast('已设为封面', 'success');
}

// 删除图片项
function removeImageItem(index) {
    var images = houseImagesData[currentImageCategory];
    if (images) {
        images.splice(index, 1);
    }
    updateCategoryCount(currentImageCategory);
    renderImageList();
    showToast('图片已移除', 'success');
}

// 保存图片
function saveHouseImages(id) {
    closeModal();
    showToast('房源图片已保存', 'success');
}

// 管理房源VR - 支持自助拍摄和预约摄影师两种模式
function manageHouseVR(id) {
    var house = null;
    if (mockHouses) {
        for (var hi = 0; hi < mockHouses.length; hi++) {
            if (mockHouses[hi].id === id) { house = mockHouses[hi]; break; }
        }
    }
    var houseLabel = house ? (house.code || '房源' + id) : '房源' + id;
    var hasVR = house && house.hasVR !== false;

    var existingHtml = '';
    if (hasVR) {
        existingHtml = '\
        <div class="vr-existing" id="vrExistingList">\
            <div class="vr-existing-title">已有VR</div>\
            <div class="vr-existing-item">\
                <i class="fas fa-vr-cardboard"></i>\
                <span>客厅全景 · 自助拍摄 · 2025-05-10</span>\
                <div class="vr-existing-actions">\
                    <button class="btn-icon" title="查看" onclick="viewVR(' + id + ')"><i class="fas fa-eye"></i></button>\
                    <button class="btn-icon text-danger" title="删除" onclick="deleteVRExisting(' + id + ')"><i class="fas fa-trash-alt"></i></button>\
                </div>\
            </div>\
        </div>';
    }

    var content = '\
        <div class="vr-mode-selector">\
            <div class="vr-mode-card" onclick="checkAndSelectVRMode(&apos;self&apos;, ' + id + ')">\
                <div class="vr-mode-icon"><i class="fas fa-camera"></i></div>\
                <div class="vr-mode-body">\
                    <h4>自助拍摄</h4>\
                    <p>使用"VR象视"等第三方工具自行拍摄，免费</p>\
                </div>\
                <div class="vr-mode-arrow"><i class="fas fa-chevron-right"></i></div>\
            </div>\
            <div class="vr-mode-card" onclick="checkAndSelectVRMode(&apos;order&apos;, ' + id + ')">\
                <div class="vr-mode-icon vr-mode-icon-pro"><i class="fas fa-user-tie"></i></div>\
                <div class="vr-mode-body">\
                    <h4>预约摄影师</h4>\
                    <p>平台指派专业摄影师上门拍摄，299象币/套起</p>\
                </div>\
                <div class="vr-mode-arrow"><i class="fas fa-chevron-right"></i></div>\
            </div>\
        </div>' + existingHtml;
    showModal(houseLabel + ' - VR管理', content);
}

// 检查是否已有VR，提示是否更换
function checkAndSelectVRMode(mode, houseId) {
    var house = null;
    if (mockHouses) {
        for (var hi = 0; hi < mockHouses.length; hi++) {
            if (mockHouses[hi].id === houseId) { house = mockHouses[hi]; break; }
        }
    }
    var hasExistingVR = house && house.hasVR !== false;

    if (hasExistingVR) {
        var confirmContent = '\
            <div class="vr-confirm-replace">\
                <div class="vr-confirm-icon"><i class="fas fa-exclamation-circle"></i></div>\
                <h4>该房源已存在VR</h4>\
                <p>当前房源已关联VR全景，继续操作将<strong>替换</strong>现有VR。</p>\
                <div class="vr-existing-info">\
                    <span>现有VR：客厅全景</span>\
                    <span>拍摄方式：自助拍摄</span>\
                </div>\
            </div>\
            <div class="modal-footer">\
                <button class="btn btn-outline" onclick="closeSubModal()">取消</button>\
                <button class="btn btn-primary" onclick="closeSubModal();selectVRMode(&apos;' + mode + '&apos;, ' + houseId + ')">确认更换</button>\
            </div>';
        showSubModal('更换确认', confirmContent);
    } else {
        selectVRMode(mode, houseId);
    }
}

// 删除已有VR（二次确认）
function deleteVRExisting(id) {
    var confirmContent = '\
        <div class="vr-confirm-delete">\
            <div class="vr-confirm-icon text-danger"><i class="fas fa-trash-alt"></i></div>\
            <h4>确认删除VR</h4>\
            <p>删除后，该房源详情页将不再展示VR全景。</p>\
            <div class="vr-delete-warning">\
                <i class="fas fa-info-circle"></i>\
                <span>此操作不可恢复，已扣除的象币不予退还。</span>\
            </div>\
        </div>\
        <div class="modal-footer">\
            <button class="btn btn-outline" onclick="closeSubModal()">取消</button>\
            <button class="btn btn-danger" onclick="confirmDeleteVR(' + id + ')">确认删除</button>\
        </div>';
    showSubModal('删除确认', confirmContent);
}

function confirmDeleteVR(id) {
    closeSubModal();
    closeModal();
    showToast('VR已删除', 'success');
}

// 选择VR模式
function selectVRMode(mode, houseId) {
    if (mode === 'self') {
        var selfContent = '\
            <div class="vr-self-panel">\
                <div class="info-box" style="margin-bottom:16px;">\
                    <i class="fas fa-lightbulb"></i>\
                    <div>使用<strong>"VR象视"</strong>等第三方工具拍摄全景图，完成后将VR链接粘贴到下方即可。</div>\
                </div>\
                <div class="form-group">\
                    <label>VR链接 <span class="required">*</span></label>\
                    <input type="text" class="form-control" id="vrLinkInput" placeholder="粘贴VR全景链接，如：https://vr.xiangshi.com/xxx">\
                </div>\
                <div class="vr-coin-notice">\
                    <i class="fas fa-coins"></i>\
                    <div>\
                        <strong>VR展示服务</strong>\
                        <p>展示费用为 <strong>10象币/月</strong>，从余额自动扣除。</p>\
                    </div>\
                </div>\
            </div>\
            <div class="modal-footer">\
                <button class="btn btn-outline" onclick="closeSubModal()">取消</button>\
                <button class="btn btn-primary" onclick="submitSelfVR(' + houseId + ')">提交链接</button>\
            </div>';
        showSubModal('自助拍摄', selfContent);
    } else {
        var orderContent = '\
            <div class="vr-order-panel">\
                <div class="form-group">\
                    <label>拍摄套餐</label>\
                    <select class="form-control" id="vrPackage">\
                        <option value="basic">基础套餐 - 299象币（3个全景点位）</option>\
                        <option value="standard">标准套餐 - 499象币（6个全景点位）</option>\
                        <option value="premium">豪华套餐 - 799象币（10个全景点位+精修）</option>\
                    </select>\
                </div>\
                <div class="form-group">\
                    <label>预约拍摄时间</label>\
                    <input type="date" class="form-control" id="vrBookDate">\
                </div>\
                <div class="form-group">\
                    <label>联系电话</label>\
                    <input type="text" class="form-control" id="vrBookPhone" placeholder="请输入联系电话">\
                </div>\
                <div class="form-group">\
                    <label>备注</label>\
                    <textarea class="form-control" id="vrBookRemark" rows="2" placeholder="特殊要求请备注"></textarea>\
                </div>\
            </div>\
            <div class="modal-footer">\
                <button class="btn btn-outline" onclick="closeSubModal()">取消</button>\
                <button class="btn btn-primary" onclick="submitVROrder(' + houseId + ')">提交订单</button>\
            </div>';
        showSubModal('预约摄影师', orderContent);
    }
}

function submitSelfVR(houseId) {
    var link = document.getElementById('vrLinkInput');
    if (link && link.value.trim()) {
        closeSubModal();
        closeModal();
        showToast('VR链接已提交，展示费用10象币/月将从余额扣除', 'success');
    } else {
        showToast('请填写VR链接', 'error');
    }
}

function submitVROrder(houseId) {
    var phone = document.getElementById('vrBookPhone');
    if (!phone || !phone.value.trim()) {
        showToast('请填写联系电话', 'error');
        return;
    }
    closeSubModal();
    closeModal();
    showToast('VR拍摄订单已提交，请等待摄影师联系', 'success');
}

// 管理房源VR - 支持自助拍摄和预约摄影师两种模式
function withdrawHouse(id) { showToast(`房源 ${id} 已撤回`, 'success'); }
function showRoleSwitchModal() { openRoleSwitchModal(); }

document.addEventListener('DOMContentLoaded', initCommonInteractions);

// ==================== 营销推广函数 ====================

// 购买产品
function buyProduct(productId, productName, price, unit) {
    productName = productName || '推广产品';
    price = price || 100;
    unit = unit || '天';
    const content = `
        <div class="buy-product-modal">
            <div class="product-info">
                <div class="info-row">
                    <label>产品名称</label>
                    <span>${productName}</span>
                </div>
                <div class="info-row">
                    <label>单价</label>
                    <span class="text-red">${price}象币/${unit}</span>
                </div>
            </div>
            <div class="form-group">
                <label>购买数量</label>
                <div class="quantity-input">
                    <button type="button" class="qty-btn" onclick="changeQty(-1)">-</button>
                    <input type="number" id="buyQty" value="1" min="1" max="100" class="form-control">
                    <button type="button" class="qty-btn" onclick="changeQty(1)">+</button>
                </div>
            </div>
            <div class="form-group">
                <label>支付方式</label>
                <select id="payMethod" class="form-control">
                    <option value="points">象币支付</option>
                    <option value="wechat">微信支付</option>
                    <option value="alipay">支付宝</option>
                </select>
            </div>
            <div class="total-info">
                <span>合计：</span>
                <span class="text-red" id="totalPrice">${price}象币</span>
            </div>
        </div>
    `;
    showModal('购买' + productName, content + `
        <div class="modal-footer" style="margin-top: 16px;">
            <button class="btn btn-outline" onclick="closeModal()">取消</button>
            <button class="btn btn-primary" onclick="confirmBuy(${productId}, '${productName}', ${price}, '${unit}')">确认购买</button>
        </div>
    `);
    
    // 绑定数量变化事件
    document.getElementById('buyQty').addEventListener('input', function() {
        const qty = parseInt(this.value) || 1;
        document.getElementById('totalPrice').textContent = (price * qty) + '象币';
    });
}

// 改变数量
function changeQty(delta) {
    const input = document.getElementById('buyQty');
    if (input) {
        let val = parseInt(input.value) || 1;
        val = Math.max(1, Math.min(100, val + delta));
        input.value = val;
        var event = document.createEvent('Event');
        event.initEvent('input', true, true);
        input.dispatchEvent(event);
    }
}

// 确认购买
function confirmBuy(productId, productName, price, unit) {
    const buyQtyEl = document.getElementById('buyQty');
    const qty = buyQtyEl ? parseInt(buyQtyEl.value) || 1 : 1;
    const total = price * qty;
    closeModal();
    showToast('成功购买 ' + productName + ' ' + qty + unit + '，消耗 ' + total + ' 象币', 'success');
}

// 查看活动详情
function viewActivity(id) {
    showToast('查看活动详情: ' + id, 'info');
}

// 创建活动
function createActivity() {
    showToast('创建活动', 'info');
}

// 编辑活动
function editActivity(id) {
    showToast('编辑活动: ' + id, 'info');
}

// 删除活动
function deleteActivity(id) {
    if (confirm('确定删除该活动吗？')) {
        showToast('活动已删除', 'success');
    }
}

// ==================== 优惠券管理 ====================

var couponList = [
    {
        id: 1,
        name: '营销产品满100减20',
        type: 'platform_b',
        serviceType: 'marketing',
        discountType: 'amount',
        discountValue: 20,
        discount: '满100减20象币',
        condition: '购买营销产品可用',
        valid: '2025年05月01日 至 2025年12月31日',
        total: 1000,
        claimed: 856,
        used: 356,
        status: 'active',
        scope: '营销产品可用',
        scopeType: 'marketing',
        relatedHouses: [],
        claimTrend: [
            { date: '05-01', count: 120 },
            { date: '05-02', count: 85 },
            { date: '05-03', count: 156 },
            { date: '05-04', count: 92 },
            { date: '05-05', count: 134 },
            { date: '05-06', count: 78 },
            { date: '05-07', count: 191 }
        ],
        useRecords: [
            { user: 'XX公寓', house: '置顶推广订单', time: '2025-05-15 14:30', amount: 20 },
            { user: 'AA公寓', house: '商机获取订单', time: '2025-05-18 09:20', amount: 20 },
            { user: 'BB公寓', house: '首页快车订单', time: '2025-05-20 16:45', amount: 20 }
        ]
    },
    {
        id: 2,
        name: '新人首租立减500',
        type: 'platform_c',
        serviceType: 'first_month_rent',
        discountType: 'amount',
        discountValue: 500,
        discount: '满2000减500元',
        condition: '首租用户可用',
        valid: '2025年05月01日 至 2025年12月31日',
        total: 500,
        claimed: 156,
        used: 89,
        status: 'pending',
        scope: '全平台房源',
        scopeType: 'all',
        relatedHouses: [],
        claimTrend: [
            { date: '06-01', count: 45 },
            { date: '06-02', count: 67 },
            { date: '06-03', count: 44 }
        ],
        useRecords: [
            { user: '赵女士', house: '望京花园 1号楼 101', time: '2025-06-05 10:15', amount: 500 },
            { user: '钱先生', house: '中关村软件园 2号楼 502', time: '2025-06-08 15:30', amount: 500 }
        ]
    },
    {
        id: 5,
        name: '月租9折优惠券',
        type: 'platform_c',
        serviceType: 'monthly_rent',
        discountType: 'discount',
        discountValue: 9,
        discount: '月租9折',
        condition: '满3000元可用',
        valid: '2025年06月01日 至 2025年08月31日',
        total: 500,
        claimed: 156,
        used: 89,
        status: 'pending',
        scope: '指定房源',
        scopeType: 'houses',
        relatedHouses: [1, 2],
        claimTrend: [
            { date: '06-01', count: 45 },
            { date: '06-02', count: 67 },
            { date: '06-03', count: 44 }
        ],
        useRecords: [
            { user: '赵女士', house: '望京花园 1号楼 101', time: '2025-06-05 10:15', amount: 650 },
            { user: '钱先生', house: '中关村软件园 2号楼 502', time: '2025-06-08 15:30', amount: 420 }
        ]
    },
    {
        id: 3,
        name: '品牌公寓专属8折券',
        type: 'merchant',
        serviceType: 'monthly_rent',
        discountType: 'discount',
        discountValue: 8,
        discount: '月租8折',
        condition: '指定商家房源可用',
        valid: '2025年05月01日 至 2025年05月31日',
        total: 200,
        claimed: 120,
        used: 45,
        status: 'active',
        scope: '商家房源',
        scopeType: 'houses',
        relatedHouses: [1, 3],
        claimTrend: [
            { date: '05-01', count: 35 },
            { date: '05-02', count: 28 },
            { date: '05-03', count: 57 }
        ],
        useRecords: [
            { user: '孙先生', house: '望京花园 1号楼 101', time: '2025-05-10 11:20', amount: 1300 },
            { user: '周女士', house: '陆家嘴金融中心 A座 1801', time: '2025-05-15 14:00', amount: 840 }
        ]
    },
    {
        id: 4,
        name: '老客户回馈券',
        type: 'merchant',
        serviceType: 'service_fee',
        discountType: 'amount',
        discountValue: 200,
        discount: '满1500减200元',
        condition: '老用户可用',
        valid: '2025年01月01日 至 2025年03月31日',
        total: 100,
        claimed: 100,
        used: 100,
        status: 'expired',
        scope: '指定房源',
        scopeType: 'houses',
        relatedHouses: [4],
        claimTrend: [],
        useRecords: [
            { user: '吴先生', house: '西湖国际 3号楼 301', time: '2025-01-15 09:30', amount: 200 }
        ]
    }
];

var couponHouseList = [
    { id: 1, address: '望京花园 1号楼 101', type: '2室1厅', area: '85㎡', rent: '6500元/月', status: '已上架' },
    { id: 2, address: '中关村软件园 2号楼 502', type: '1室1厅', area: '45㎡', rent: '4200元/月', status: '已上架' },
    { id: 3, address: '陆家嘴金融中心 A座 1801', type: '3室2厅', area: '120㎡', rent: '15000元/月', status: '待审核' },
    { id: 4, address: '西湖国际 3号楼 301', type: '2室2厅', area: '90㎡', rent: '5800元/月', status: '已上架' }
];

function getCouponOwnerText(type) {
    var map = {
        platform_b: '平台类（B端）',
        platform_c: '平台类（C端）',
        platform: '平台类（C端）',
        merchant: '商家类'
    };
    return map[type] || type;
}

function getCouponServiceTypeText(type) {
    var map = {
        marketing: '营销推广',
        monthly_rent: '月租金',
        first_month_rent: '首月租金',
        service_fee: '服务费',
        other: '其他费用'
    };
    return map[type] || type || '-';
}

function getCouponDiscountTypeText(type) {
    return type === 'discount' ? '折扣' : '固定金额/值';
}

function getCouponDiscountValueLabel(type) {
    return type === 'discount' ? '折扣值' : '固定值';
}

function getCouponDiscountValuePlaceholder(type) {
    return type === 'discount' ? '请输入折扣，如：9' : '请输入金额或象币数，如：500';
}

function buildCouponDiscountText(discountType, discountValue, ownerType) {
    if (discountType === 'discount') {
        return discountValue + '折';
    }
    var unit = ownerType === 'platform_b' ? '象币' : '元';
    return '减' + discountValue + unit;
}

function onCouponDiscountTypeChange(selectId, inputId, labelId) {
    var discountType = document.getElementById(selectId)?.value || 'amount';
    var input = document.getElementById(inputId);
    var label = document.getElementById(labelId);
    if (input) input.placeholder = getCouponDiscountValuePlaceholder(discountType);
    if (label) label.textContent = getCouponDiscountValueLabel(discountType);
}

function formatDateToCn(value) {
    var match = String(value || '').trim().match(/^(\d{4})[-年](\d{1,2})[-月](\d{1,2})日?$/);
    if (!match) return value || '';
    return match[1] + '年' + match[2].padStart(2, '0') + '月' + match[3].padStart(2, '0') + '日';
}

function formatDateRangeToCn(value) {
    var parts = String(value || '').split('至');
    if (parts.length !== 2) return value || '';
    return formatDateToCn(parts[0].trim()) + ' 至 ' + formatDateToCn(parts[1].trim());
}

function getCouponStatus(status) {
    var map = {
        active: { text: '进行中', cls: 'online' },
        pending: { text: '未开始', cls: 'pending' },
        expired: { text: '已过期', cls: 'completed' },
        disabled: { text: '已禁用', cls: 'problem' }
    };
    return map[status] || map.pending;
}

function getFilteredCoupons() {
    var type = document.getElementById('couponTypeFilter')?.value || '';
    var status = document.getElementById('couponStatusFilter')?.value || '';
    return couponList.filter(function(item) {
        return (!type || item.type === type) && (!status || item.status === status);
    });
}

function renderCouponStats(list) {
    var claimed = list.reduce(function(sum, item) { return sum + item.claimed; }, 0);
    var used = list.reduce(function(sum, item) { return sum + item.used; }, 0);
    var totalDiscount = used * 320;
    var rate = claimed ? Math.round(used / claimed * 100) : 0;

    var statClaimed = document.getElementById('statClaimed');
    var statUsed = document.getElementById('statUsed');
    var statUseRate = document.getElementById('statUseRate');
    var statDiscount = document.getElementById('statDiscount');
    if (statClaimed) statClaimed.textContent = claimed;
    if (statUsed) statUsed.textContent = used;
    if (statUseRate) statUseRate.textContent = rate + '%';
    if (statDiscount) statDiscount.textContent = '¥' + totalDiscount.toLocaleString();
}

function renderCouponList() {
    var tbody = document.getElementById('couponTableBody');
    if (!tbody) return;

    var list = getFilteredCoupons();
    renderCouponStats(list);

    if (!list.length) {
        tbody.innerHTML = '<tr><td colspan="9" style="text-align:center;color:#8c8c8c;padding:32px;">暂无优惠券数据</td></tr>';
    } else {
        tbody.innerHTML = list.map(function(item) {
            var status = getCouponStatus(item.status);
            return `
                <tr>
                    <td>${item.name}</td>
                    <td>${getCouponOwnerText(item.type)}</td>
                    <td>${getCouponServiceTypeText(item.serviceType)}</td>
                    <td>${item.discount}</td>
                    <td>${item.valid}</td>
                    <td>${item.claimed}</td>
                    <td><span class="status-badge ${status.cls}">${status.text}</span></td>
                    <td>${item.scope}</td>
                    <td class="action-cell">
                        <button class="btn-icon" title="查看" onclick="viewCoupon(${item.id})"><i class="fas fa-eye"></i></button>
                        <button class="btn-icon" title="编辑" onclick="editCoupon(${item.id})"><i class="fas fa-edit"></i></button>
                        <button class="btn-icon" title="删除" onclick="deleteCoupon(${item.id})"><i class="fas fa-trash"></i></button>
                    </td>
                </tr>
            `;
        }).join('');
    }

    var info = document.getElementById('couponPageInfo');
    var buttons = document.getElementById('couponPageButtons');
    if (info) info.textContent = '共 ' + list.length + ' 条记录';
    if (buttons) {
        buttons.innerHTML = `
            <button class="page-btn" disabled><i class="fas fa-chevron-left"></i></button>
            <button class="page-btn active">1</button>
            <button class="page-btn" disabled><i class="fas fa-chevron-right"></i></button>
        `;
    }
}

function initCouponModule() {
    if (window.__xddCouponInited) return;
    window.__xddCouponInited = true;
    var typeFilter = document.getElementById('couponTypeFilter');
    var statusFilter = document.getElementById('couponStatusFilter');
    if (typeFilter) typeFilter.addEventListener('change', renderCouponList);
    if (statusFilter) statusFilter.addEventListener('change', renderCouponList);
    renderCouponList();
}

function getSelectedCouponHouseIds() {
    return Array.from(document.querySelectorAll('.coupon-house-check:checked')).map(function(input) {
        return parseInt(input.value, 10);
    });
}

function updateCouponHouseCount() {
    var countEl = document.getElementById('couponHouseSelectedCount');
    if (countEl) countEl.textContent = getSelectedCouponHouseIds().length;
}

function renderCouponHousePicker(selectedIds, keyword) {
    selectedIds = selectedIds || [];
    keyword = (keyword || '').trim();
    var wrap = document.getElementById('couponHouseList');
    if (!wrap) return;
    var list = couponHouseList.filter(function(house) {
        return !keyword || house.address.indexOf(keyword) !== -1;
    });
    wrap.innerHTML = list.map(function(house) {
        var checked = selectedIds.indexOf(house.id) !== -1 ? 'checked' : '';
        return `
            <label class="coupon-house-row">
                <input type="checkbox" class="coupon-house-check" value="${house.id}" ${checked} onchange="updateCouponHouseCount()">
                <span class="coupon-house-main">${house.address}</span>
                <span>${house.type}</span>
                <span>${house.area}</span>
                <span>${house.rent}</span>
                <span class="status-badge ${house.status === '已上架' ? 'online' : 'pending'}">${house.status}</span>
            </label>
        `;
    }).join('') || '<div style="padding:16px;color:#8c8c8c;text-align:center;">暂无匹配房源</div>';
    updateCouponHouseCount();
}

function searchCouponHouses() {
    renderCouponHousePicker(getSelectedCouponHouseIds(), document.getElementById('couponHouseSearch')?.value || '');
}

function toggleAllCouponHouses(checked) {
    document.querySelectorAll('.coupon-house-check').forEach(function(input) {
        input.checked = checked;
    });
    updateCouponHouseCount();
}

function onCouponTypeChange() {
    var type = document.getElementById('couponTypeInput')?.value || 'platform_c';
    var scopeSelect = document.getElementById('couponScopeTypeInput');
    var serviceSelect = document.getElementById('couponServiceTypeInput');
    if (!scopeSelect) return;
    Array.from(scopeSelect.options).forEach(function(option) {
        option.disabled = false;
    });
    if (serviceSelect) {
        Array.from(serviceSelect.options).forEach(function(option) {
            option.disabled = false;
        });
    }
    if (type === 'platform_b') {
        scopeSelect.value = 'marketing';
        Array.from(scopeSelect.options).forEach(function(option) {
            option.disabled = option.value !== 'marketing';
        });
        if (serviceSelect) {
            serviceSelect.value = 'marketing';
            Array.from(serviceSelect.options).forEach(function(option) {
                option.disabled = option.value !== 'marketing';
            });
        }
    } else if (type === 'merchant') {
        scopeSelect.value = 'houses';
        Array.from(scopeSelect.options).forEach(function(option) {
            option.disabled = option.value !== 'houses';
        });
        if (serviceSelect && serviceSelect.value === 'marketing') {
            serviceSelect.value = 'monthly_rent';
        }
        if (serviceSelect) {
            Array.from(serviceSelect.options).forEach(function(option) {
                option.disabled = option.value === 'marketing';
            });
        }
    } else if (scopeSelect.value === 'marketing') {
        scopeSelect.value = 'all';
        if (serviceSelect && serviceSelect.value === 'marketing') {
            serviceSelect.value = 'monthly_rent';
        }
    }
    onCouponScopeChange();
}

function onCouponScopeChange() {
    var scope = document.getElementById('couponScopeTypeInput')?.value || 'all';
    var picker = document.getElementById('couponHousePicker');
    if (picker) picker.style.display = scope === 'houses' ? 'block' : 'none';
    updateCouponHouseCount();
}

function buildCouponHousePicker(selectedIds) {
    return `
        <div class="form-group" id="couponHousePicker" style="display:none;">
            <label>关联房源</label>
            <div style="display:flex;gap:8px;margin-bottom:8px;">
                <input type="text" class="form-control" id="couponHouseSearch" placeholder="按地址搜索房源" oninput="searchCouponHouses()">
                <button type="button" class="btn btn-outline" onclick="toggleAllCouponHouses(true)">全选</button>
                <button type="button" class="btn btn-outline" onclick="toggleAllCouponHouses(false)">取消全选</button>
            </div>
            <div style="font-size:12px;color:#595959;margin-bottom:8px;">已选择 <span id="couponHouseSelectedCount">0</span> 套房源</div>
            <div id="couponHouseList" class="coupon-house-list"></div>
        </div>
    `;
}

function addCoupon() {
    var content = `
        <div class="form-section">
            <div class="form-row">
                <div class="form-group">
                    <label>优惠券名称 <span class="required">*</span></label>
                    <input type="text" class="form-control" id="couponNameInput" placeholder="请输入优惠券名称">
                </div>
                <div class="form-group">
                    <label>优惠券归属</label>
                    <select class="form-control" id="couponTypeInput" onchange="onCouponTypeChange()">
                        <option value="platform_b">平台类（B端）</option>
                        <option value="platform_c">平台类（C端）</option>
                        <option value="merchant">商家类</option>
                    </select>
                </div>
            </div>
            <div class="form-row">
                <div class="form-group">
                    <label>优惠券类型</label>
                    <select class="form-control" id="couponServiceTypeInput">
                        <option value="monthly_rent">月租金</option>
                        <option value="first_month_rent">首月租金</option>
                        <option value="service_fee">服务费</option>
                        <option value="marketing">营销推广</option>
                        <option value="other">其他费用</option>
                    </select>
                </div>
                <div class="form-group">
                    <label>优惠方式</label>
                    <select class="form-control" id="couponDiscountTypeInput" onchange="onCouponDiscountTypeChange('couponDiscountTypeInput', 'couponDiscountValueInput', 'couponDiscountValueLabel')">
                        <option value="amount">固定金额/值</option>
                        <option value="discount">折扣</option>
                    </select>
                </div>
            </div>
            <div class="form-row">
                <div class="form-group">
                    <label><span id="couponDiscountValueLabel">固定值</span> <span class="required">*</span></label>
                    <input type="number" class="form-control" id="couponDiscountValueInput" min="0" step="0.01" placeholder="请输入金额或象币数，如：500">
                </div>
                <div class="form-group">
                    <label>优惠内容</label>
                    <input type="text" class="form-control" id="couponDiscountInput" placeholder="可选，不填将按优惠方式自动生成">
                </div>
            </div>
            <div class="form-row">
                <div class="form-group">
                    <label>使用条件</label>
                    <input type="text" class="form-control" id="couponConditionInput" placeholder="如：满2000元可用">
                </div>
                <div class="form-group">
                </div>
            </div>
            <div class="form-row">
                <div class="form-group">
                    <label>有效期开始</label>
                    <input type="date" class="form-control" id="couponValidStartInput">
                </div>
                <div class="form-group">
                    <label>有效期结束</label>
                    <input type="date" class="form-control" id="couponValidEndInput">
                </div>
            </div>
            <div class="form-row">
                <div class="form-group">
                    <label>发放总量</label>
                    <input type="number" class="form-control" id="couponTotalInput" value="100" min="1">
                </div>
                <div class="form-group">
                    <label>使用范围</label>
                    <select class="form-control" id="couponScopeTypeInput" onchange="onCouponScopeChange()">
                        <option value="all">全平台可用</option>
                        <option value="houses">指定房源</option>
                        <option value="marketing">营销产品可用</option>
                    </select>
                </div>
                <div class="form-group"></div>
            </div>
            ${buildCouponHousePicker([])}
        </div>
        <div class="modal-footer">
            <button class="btn btn-outline" onclick="closeModal()">取消</button>
            <button class="btn btn-primary" onclick="createCoupon()">保存</button>
        </div>
    `;
    showModal('新建优惠券', content);
    setTimeout(function() {
        renderCouponHousePicker([]);
        onCouponTypeChange();
        onCouponDiscountTypeChange('couponDiscountTypeInput', 'couponDiscountValueInput', 'couponDiscountValueLabel');
    }, 0);
}

function createCoupon() {
    var name = document.getElementById('couponNameInput')?.value.trim();
    if (!name) {
        showToast('请输入优惠券名称', 'error');
        return;
    }
    var type = document.getElementById('couponTypeInput')?.value || 'platform_c';
    var serviceType = document.getElementById('couponServiceTypeInput')?.value || 'monthly_rent';
    var discountType = document.getElementById('couponDiscountTypeInput')?.value || 'amount';
    var discountValue = parseFloat(document.getElementById('couponDiscountValueInput')?.value);
    if (!discountValue || discountValue <= 0) {
        showToast(discountType === 'discount' ? '请输入折扣值' : '请输入固定值', 'error');
        return;
    }
    var discount = document.getElementById('couponDiscountInput')?.value.trim() || buildCouponDiscountText(discountType, discountValue, type);
    var condition = document.getElementById('couponConditionInput')?.value.trim();
    var validStartRaw = document.getElementById('couponValidStartInput')?.value || '';
    var validEndRaw = document.getElementById('couponValidEndInput')?.value || '';
    var validStart = formatDateToCn(validStartRaw);
    var validEnd = formatDateToCn(validEndRaw);
    if (!condition) {
        showToast('请输入使用条件', 'error');
        return;
    }
    if (!validStartRaw || !validEndRaw) {
        showToast('请选择有效期', 'error');
        return;
    }
    if (validStartRaw > validEndRaw) {
        showToast('有效期开始时间不能晚于结束时间', 'error');
        return;
    }
    var total = parseInt(document.getElementById('couponTotalInput')?.value, 10) || 100;
    var scopeType = document.getElementById('couponScopeTypeInput')?.value || 'all';
    var relatedHouses = scopeType === 'houses' ? getSelectedCouponHouseIds() : [];
    if (scopeType === 'houses' && !relatedHouses.length) {
        showToast('请选择关联房源', 'error');
        return;
    }
    var scope = scopeType === 'marketing' ? '营销产品可用' : (scopeType === 'all' ? '全平台房源' : '指定房源');
    couponList.unshift({
        id: Date.now(),
        name: name,
        type: type,
        serviceType: serviceType,
        discountType: discountType,
        discountValue: discountValue,
        discount: discount,
        condition: condition,
        valid: validStart + ' 至 ' + validEnd,
        total: total,
        claimed: 0,
        used: 0,
        status: 'pending',
        scope: scope,
        scopeType: scopeType,
        relatedHouses: relatedHouses,
        claimTrend: [],
        useRecords: []
    });
    closeModal();
    renderCouponList();
    showToast('优惠券已创建', 'success');
}

function viewCoupon(id) {
    var item = couponList.find(function(coupon) { return coupon.id === id; });
    if (!item) return;
    var status = getCouponStatus(item.status);
    var useRate = item.claimed ? Math.round(item.used / item.claimed * 100) : 0;
    var totalDiscount = item.useRecords.reduce(function(sum, record) { return sum + record.amount; }, 0);
    var trendMax = Math.max.apply(null, item.claimTrend.map(function(point) { return point.count; }).concat([1]));
    var trendHtml = item.claimTrend.length ? item.claimTrend.map(function(point) {
        var height = Math.max(10, Math.round(point.count / trendMax * 96));
        return '<div class="coupon-trend-bar"><div class="bar" style="height:' + height + 'px;"></div><span>' + point.date + '</span><em>' + point.count + '</em></div>';
    }).join('') : '<div style="color:#8c8c8c;padding:16px;text-align:center;">暂无领取趋势数据</div>';
    var recordsHtml = item.useRecords.length ? item.useRecords.map(function(record) {
        return '<tr><td>' + record.user + '</td><td>' + record.house + '</td><td>' + record.time + '</td><td>¥' + record.amount + '</td></tr>';
    }).join('') : '<tr><td colspan="4" style="text-align:center;color:#8c8c8c;">暂无使用明细</td></tr>';
    var relatedText = item.scopeType === 'marketing' ? '营销产品' : (item.scopeType === 'all' ? '全平台房源' : ((item.relatedHouses || []).length + ' 套房源'));
    showModal('优惠券详情', `
        <div class="tabs coupon-detail-tabs">
            <button class="tab-btn active" data-tab="coupon-basic">基础信息</button>
            <button class="tab-btn" data-tab="coupon-stats">领取统计</button>
            <button class="tab-btn" data-tab="coupon-records">使用明细</button>
        </div>
        <div class="tab-contents" style="margin-top:16px;">
            <div class="tab-content active" data-tab="coupon-basic">
                <div class="detail-grid">
                    <div class="detail-item"><label>优惠券名称</label><span>${item.name}</span></div>
                    <div class="detail-item"><label>优惠券归属</label><span>${getCouponOwnerText(item.type)}</span></div>
                    <div class="detail-item"><label>优惠券类型</label><span>${getCouponServiceTypeText(item.serviceType)}</span></div>
                    <div class="detail-item"><label>优惠方式</label><span>${getCouponDiscountTypeText(item.discountType)}</span></div>
                    <div class="detail-item"><label>${getCouponDiscountValueLabel(item.discountType)}</label><span>${item.discountValue || '-'}</span></div>
                    <div class="detail-item"><label>优惠内容</label><span>${item.discount}</span></div>
                    <div class="detail-item"><label>使用条件</label><span>${item.condition}</span></div>
                    <div class="detail-item"><label>有效期</label><span>${item.valid}</span></div>
                    <div class="detail-item"><label>状态</label><span>${status.text}</span></div>
                    <div class="detail-item"><label>发放总量</label><span>${item.total}</span></div>
                    <div class="detail-item"><label>使用范围</label><span>${item.scope}</span></div>
                    <div class="detail-item"><label>关联房源</label><span>${relatedText}</span></div>
                </div>
            </div>
            <div class="tab-content" data-tab="coupon-stats">
                <div class="detail-grid">
                    <div class="detail-item"><label>已领取</label><span>${item.claimed}</span></div>
                    <div class="detail-item"><label>已使用</label><span>${item.used}</span></div>
                    <div class="detail-item"><label>使用率</label><span>${useRate}%</span></div>
                    <div class="detail-item"><label>核销金额</label><span>¥${totalDiscount.toLocaleString()}</span></div>
                </div>
                <div class="section-card" style="margin-top:16px;">
                    <div class="section-header"><h3>领取趋势</h3></div>
                    <div class="coupon-trend-chart">${trendHtml}</div>
                </div>
            </div>
            <div class="tab-content" data-tab="coupon-records">
                <div class="table-container">
                    <table class="data-table">
                        <thead><tr><th>使用用户</th><th>房源</th><th>使用时间</th><th>优惠金额</th></tr></thead>
                        <tbody>${recordsHtml}</tbody>
                    </table>
                </div>
                <div class="pagination" style="margin-top:12px;">
                    <span class="page-info">共 ${item.useRecords.length} 条记录，每页 10 条</span>
                    <div class="page-buttons">
                        <button class="page-btn" disabled><i class="fas fa-chevron-left"></i></button>
                        <button class="page-btn active">1</button>
                        <button class="page-btn" disabled><i class="fas fa-chevron-right"></i></button>
                    </div>
                </div>
            </div>
        </div>
        <div class="modal-footer" style="margin-top: 16px;">
            <button class="btn btn-primary" onclick="closeModal()">关闭</button>
        </div>
    `);
}

function editCoupon(id) {
    var item = couponList.find(function(coupon) { return coupon.id === id; });
    if (!item) return;
    showModal('编辑优惠券', `
        <div class="form-section">
            <div class="form-group">
                <label>优惠券名称</label>
                <input type="text" class="form-control" id="editCouponNameInput" value="${item.name}">
            </div>
            <div class="form-group">
                <label>优惠券类型</label>
                <select class="form-control" id="couponServiceTypeInput">
                    <option value="monthly_rent" ${item.serviceType === 'monthly_rent' ? 'selected' : ''}>月租金</option>
                    <option value="first_month_rent" ${item.serviceType === 'first_month_rent' ? 'selected' : ''}>首月租金</option>
                    <option value="service_fee" ${item.serviceType === 'service_fee' ? 'selected' : ''}>服务费</option>
                    <option value="marketing" ${item.serviceType === 'marketing' ? 'selected' : ''}>营销推广</option>
                    <option value="other" ${item.serviceType === 'other' ? 'selected' : ''}>其他费用</option>
                </select>
            </div>
            <div class="form-group">
                <label>优惠方式</label>
                <select class="form-control" id="editCouponDiscountTypeInput" onchange="onCouponDiscountTypeChange('editCouponDiscountTypeInput', 'editCouponDiscountValueInput', 'editCouponDiscountValueLabel')">
                    <option value="amount" ${item.discountType !== 'discount' ? 'selected' : ''}>固定金额/值</option>
                    <option value="discount" ${item.discountType === 'discount' ? 'selected' : ''}>折扣</option>
                </select>
            </div>
            <div class="form-group">
                <label><span id="editCouponDiscountValueLabel">${getCouponDiscountValueLabel(item.discountType)}</span></label>
                <input type="number" class="form-control" id="editCouponDiscountValueInput" min="0" step="0.01" value="${item.discountValue || ''}">
            </div>
            <div class="form-group">
                <label>优惠内容</label>
                <input type="text" class="form-control" id="editCouponDiscountInput" value="${item.discount}" placeholder="可选，不填将按优惠方式自动生成">
            </div>
            <div class="form-group">
                    <label>使用条件</label>
                    <input type="text" class="form-control" id="couponConditionInput" placeholder="如：满2000元可用">
                </div>
            </div>
            <div class="form-row">
                <div class="form-group">
                    <label>有效期开始</label>
                    <input type="text" class="form-control" id="couponValidStartInput" placeholder="2026年05月12日">
                </div>
                <div class="form-group">
                    <label>有效期结束</label>
                    <input type="text" class="form-control" id="couponValidEndInput" placeholder="2026年12月31日">
                </div>
            </div>
            <div class="form-row">
                <div class="form-group">
                    <label>发放总量</label>
                    <input type="number" class="form-control" id="couponTotalInput" value="100" min="1">
                </div>
                <div class="form-group">
                    <label>使用范围</label>
                    <select class="form-control" id="couponScopeTypeInput" onchange="onCouponScopeChange()">
                        <option value="all">全平台可用</option>
                        <option value="houses">指定房源</option>
                        <option value="marketing">营销产品可用</option>
                    </select>
                </div>
                <div class="form-group"></div>
            </div>
            ${buildCouponHousePicker([])}
        </div>
        <div class="modal-footer">
            <button class="btn btn-outline" onclick="closeModal()">取消</button>
            <button class="btn btn-primary" onclick="createCoupon()">保存</button>
        </div>
    `);
    showModal('新建优惠券', content);
    setTimeout(function() {
        renderCouponHousePicker([]);
        onCouponTypeChange();
    }, 0);
}

function createCoupon() {
    var name = document.getElementById('couponNameInput')?.value.trim();
    if (!name) {
        showToast('请输入优惠券名称', 'error');
        return;
    }
    var type = document.getElementById('couponTypeInput')?.value || 'platform_c';
    var serviceType = document.getElementById('couponServiceTypeInput')?.value || 'monthly_rent';
    var discountType = document.getElementById('couponDiscountTypeInput')?.value || 'amount';
    var discount = document.getElementById('couponDiscountInput')?.value.trim() || '满1000减100元';
    var condition = document.getElementById('couponConditionInput')?.value.trim();
    var validStart = formatDateToCn(document.getElementById('couponValidStartInput')?.value);
    var validEnd = formatDateToCn(document.getElementById('couponValidEndInput')?.value);
    if (!condition) {
        showToast('请输入使用条件', 'error');
        return;
    }
    if (!validStart || !validEnd) {
        showToast('请选择有效期', 'error');
        return;
    }
    if (validStart > validEnd) {
        showToast('有效期开始时间不能晚于结束时间', 'error');
        return;
    }
    var total = parseInt(document.getElementById('couponTotalInput')?.value, 10) || 100;
    var scopeType = document.getElementById('couponScopeTypeInput')?.value || 'all';
    var relatedHouses = scopeType === 'houses' ? getSelectedCouponHouseIds() : [];
    if (scopeType === 'houses' && !relatedHouses.length) {
        showToast('请选择关联房源', 'error');
        return;
    }
    var scope = scopeType === 'marketing' ? '营销产品可用' : (scopeType === 'all' ? '全平台房源' : '指定房源');
    couponList.unshift({
        id: Date.now(),
        name: name,
        type: type,
        serviceType: serviceType,
        discountType: discountType,
        discount: discount,
        condition: condition,
        valid: validStart + ' 至 ' + validEnd,
        total: total,
        claimed: 0,
        used: 0,
        status: 'pending',
        scope: scope,
        scopeType: scopeType,
        relatedHouses: relatedHouses,
        claimTrend: [],
        useRecords: []
    });
    closeModal();
    renderCouponList();
    showToast('优惠券已创建', 'success');
}

function viewCoupon(id) {
    var item = couponList.find(function(coupon) { return coupon.id === id; });
    if (!item) return;
    var status = getCouponStatus(item.status);
    var useRate = item.claimed ? Math.round(item.used / item.claimed * 100) : 0;
    var totalDiscount = item.useRecords.reduce(function(sum, record) { return sum + record.amount; }, 0);
    var trendMax = Math.max.apply(null, item.claimTrend.map(function(point) { return point.count; }).concat([1]));
    var trendHtml = item.claimTrend.length ? item.claimTrend.map(function(point) {
        var height = Math.max(10, Math.round(point.count / trendMax * 96));
        return '<div class="coupon-trend-bar"><div class="bar" style="height:' + height + 'px;"></div><span>' + point.date + '</span><em>' + point.count + '</em></div>';
    }).join('') : '<div style="color:#8c8c8c;padding:16px;text-align:center;">暂无领取趋势数据</div>';
    var recordsHtml = item.useRecords.length ? item.useRecords.map(function(record) {
        return '<tr><td>' + record.user + '</td><td>' + record.house + '</td><td>' + record.time + '</td><td>¥' + record.amount + '</td></tr>';
    }).join('') : '<tr><td colspan="4" style="text-align:center;color:#8c8c8c;">暂无使用明细</td></tr>';
    var relatedText = item.scopeType === 'marketing' ? '营销产品' : (item.scopeType === 'all' ? '全平台房源' : ((item.relatedHouses || []).length + ' 套房源'));
    showModal('优惠券详情', `
        <div class="tabs coupon-detail-tabs">
            <button class="tab-btn active" data-tab="coupon-basic">基础信息</button>
            <button class="tab-btn" data-tab="coupon-stats">领取统计</button>
            <button class="tab-btn" data-tab="coupon-records">使用明细</button>
        </div>
        <div class="tab-contents" style="margin-top:16px;">
            <div class="tab-content active" data-tab="coupon-basic">
                <div class="detail-grid">
                    <div class="detail-item"><label>优惠券名称</label><span>${item.name}</span></div>
                    <div class="detail-item"><label>优惠券归属</label><span>${getCouponOwnerText(item.type)}</span></div>
                    <div class="detail-item"><label>优惠券类型</label><span>${getCouponServiceTypeText(item.serviceType)}</span></div>
                    <div class="detail-item"><label>优惠方式</label><span>${getCouponDiscountTypeText(item.discountType)}</span></div>
                    <div class="detail-item"><label>优惠内容</label><span>${item.discount}</span></div>
                    <div class="detail-item"><label>使用条件</label><span>${item.condition}</span></div>
                    <div class="detail-item"><label>有效期</label><span>${item.valid}</span></div>
                    <div class="detail-item"><label>状态</label><span>${status.text}</span></div>
                    <div class="detail-item"><label>发放总量</label><span>${item.total}</span></div>
                    <div class="detail-item"><label>使用范围</label><span>${item.scope}</span></div>
                    <div class="detail-item"><label>关联房源</label><span>${relatedText}</span></div>
                </div>
            </div>
            <div class="tab-content" data-tab="coupon-stats">
                <div class="detail-grid">
                    <div class="detail-item"><label>已领取</label><span>${item.claimed}</span></div>
                    <div class="detail-item"><label>已使用</label><span>${item.used}</span></div>
                    <div class="detail-item"><label>使用率</label><span>${useRate}%</span></div>
                    <div class="detail-item"><label>核销金额</label><span>¥${totalDiscount.toLocaleString()}</span></div>
                </div>
                <div class="section-card" style="margin-top:16px;">
                    <div class="section-header"><h3>领取趋势</h3></div>
                    <div class="coupon-trend-chart">${trendHtml}</div>
                </div>
            </div>
            <div class="tab-content" data-tab="coupon-records">
                <div class="table-container">
                    <table class="data-table">
                        <thead><tr><th>使用用户</th><th>房源</th><th>使用时间</th><th>优惠金额</th></tr></thead>
                        <tbody>${recordsHtml}</tbody>
                    </table>
                </div>
                <div class="pagination" style="margin-top:12px;">
                    <span class="page-info">共 ${item.useRecords.length} 条记录，每页 10 条</span>
                    <div class="page-buttons">
                        <button class="page-btn" disabled><i class="fas fa-chevron-left"></i></button>
                        <button class="page-btn active">1</button>
                        <button class="page-btn" disabled><i class="fas fa-chevron-right"></i></button>
                    </div>
                </div>
            </div>
        </div>
        <div class="modal-footer" style="margin-top: 16px;">
            <button class="btn btn-primary" onclick="closeModal()">关闭</button>
        </div>
    `);
}

function editCoupon(id) {
    var item = couponList.find(function(coupon) { return coupon.id === id; });
    if (!item) return;
    showModal('编辑优惠券', `
        <div class="form-section">
            <div class="form-group">
                <label>优惠券名称</label>
                <input type="text" class="form-control" id="editCouponNameInput" value="${item.name}">
            </div>
            <div class="form-group">
                <label>优惠券类型</label>
                <select class="form-control" id="couponServiceTypeInput">
                    <option value="monthly_rent" ${item.serviceType === 'monthly_rent' ? 'selected' : ''}>月租金</option>
                    <option value="first_month_rent" ${item.serviceType === 'first_month_rent' ? 'selected' : ''}>首月租金</option>
                    <option value="service_fee" ${item.serviceType === 'service_fee' ? 'selected' : ''}>服务费</option>
                    <option value="marketing" ${item.serviceType === 'marketing' ? 'selected' : ''}>营销推广</option>
                    <option value="other" ${item.serviceType === 'other' ? 'selected' : ''}>其他费用</option>
                </select>
            </div>
            <div class="form-group">
                <label>优惠方式</label>
                <select class="form-control" id="editCouponDiscountTypeInput">
                    <option value="amount" ${item.discountType !== 'discount' ? 'selected' : ''}>固定金额/值</option>
                    <option value="discount" ${item.discountType === 'discount' ? 'selected' : ''}>折扣</option>
                </select>
            </div>
            <div class="form-group">
                <label>优惠内容</label>
                <input type="text" class="form-control" id="editCouponDiscountInput" value="${item.discount}">
            </div>
            <div class="form-group">
                <label>使用条件</label>
                <input type="text" class="form-control" id="editCouponConditionInput" value="${item.condition}">
            </div>
            <div class="form-group">
                <label>有效期</label>
                <input type="text" class="form-control" id="editCouponValidInput" value="${item.valid}" placeholder="2026年05月12日 至 2026年12月31日">
            </div>
            <div class="form-row">
                <div class="form-group">
                    <label>优惠券归属</label>
                    <select class="form-control" id="couponTypeInput" onchange="onCouponTypeChange()">
                        <option value="platform_b" ${item.type === 'platform_b' ? 'selected' : ''}>平台类（B端）</option>
                        <option value="platform_c" ${(item.type === 'platform_c' || item.type === 'platform') ? 'selected' : ''}>平台类（C端）</option>
                        <option value="merchant" ${item.type === 'merchant' ? 'selected' : ''}>商家类</option>
                    </select>
                </div>
                <div class="form-group">
                    <label>使用范围</label>
                    <select class="form-control" id="couponScopeTypeInput" onchange="onCouponScopeChange()">
                        <option value="all" ${item.scopeType === 'all' ? 'selected' : ''}>全平台可用</option>
                        <option value="houses" ${item.scopeType === 'houses' ? 'selected' : ''}>指定房源</option>
                        <option value="marketing" ${item.scopeType === 'marketing' ? 'selected' : ''}>营销产品可用</option>
                    </select>
                </div>
            </div>
            ${buildCouponHousePicker(item.relatedHouses || [])}
        </div>
        <div class="modal-footer">
            <button class="btn btn-outline" onclick="closeModal()">取消</button>
            <button class="btn btn-primary" onclick="saveCoupon(${item.id})">保存</button>
        </div>
    `);
    setTimeout(function() {
        renderCouponHousePicker(item.relatedHouses || []);
        onCouponTypeChange();
    }, 0);
}

function saveCoupon(id) {
    var item = couponList.find(function(coupon) { return coupon.id === id; });
    if (!item) return;
    item.name = document.getElementById('editCouponNameInput')?.value.trim() || item.name;
    item.serviceType = document.getElementById('couponServiceTypeInput')?.value || item.serviceType || 'monthly_rent';
    item.discountType = document.getElementById('editCouponDiscountTypeInput')?.value || item.discountType || 'amount';
    item.discount = document.getElementById('editCouponDiscountInput')?.value.trim() || item.discount;
    item.condition = document.getElementById('editCouponConditionInput')?.value.trim() || item.condition;
    item.valid = formatDateRangeToCn(document.getElementById('editCouponValidInput')?.value.trim()) || item.valid;
    item.type = document.getElementById('couponTypeInput')?.value || item.type;
    item.scopeType = document.getElementById('couponScopeTypeInput')?.value || item.scopeType;
    if (item.type === 'platform_b') item.serviceType = 'marketing';
    if (item.type !== 'platform_b' && item.serviceType === 'marketing') item.serviceType = 'monthly_rent';
    item.relatedHouses = item.scopeType === 'houses' ? getSelectedCouponHouseIds() : [];
    item.scope = item.scopeType === 'marketing' ? '营销产品可用' : (item.scopeType === 'all' ? '全平台房源' : '指定房源');
    closeModal();
    renderCouponList();
    showToast('优惠券已保存', 'success');
}

function deleteCoupon(id) {
    if (confirm('确定删除该优惠券吗？')) {
        couponList = couponList.filter(function(item) { return item.id !== id; });
        renderCouponList();
        showToast('优惠券已删除', 'success');
    }
}

document.addEventListener('DOMContentLoaded', initCouponModule);

// 覆盖优惠券弹窗的最终交互定义，确保新增字段和详情页签按当前方案执行。
function createCoupon() {
    var name = document.getElementById('couponNameInput')?.value.trim();
    if (!name) {
        showToast('请输入优惠券名称', 'error');
        return;
    }
    var type = document.getElementById('couponTypeInput')?.value || 'platform_c';
    var serviceType = document.getElementById('couponServiceTypeInput')?.value || 'monthly_rent';
    var discountType = document.getElementById('couponDiscountTypeInput')?.value || 'amount';
    var discountValue = parseFloat(document.getElementById('couponDiscountValueInput')?.value);
    if (!discountValue || discountValue <= 0) {
        showToast(discountType === 'discount' ? '请输入折扣值' : '请输入固定值', 'error');
        return;
    }
    var discount = document.getElementById('couponDiscountInput')?.value.trim() || buildCouponDiscountText(discountType, discountValue, type);
    var condition = document.getElementById('couponConditionInput')?.value.trim();
    var validStartRaw = document.getElementById('couponValidStartInput')?.value || '';
    var validEndRaw = document.getElementById('couponValidEndInput')?.value || '';
    if (!condition) {
        showToast('请输入使用条件', 'error');
        return;
    }
    if (!validStartRaw || !validEndRaw) {
        showToast('请选择有效期', 'error');
        return;
    }
    if (validStartRaw > validEndRaw) {
        showToast('有效期开始时间不能晚于结束时间', 'error');
        return;
    }
    var total = parseInt(document.getElementById('couponTotalInput')?.value, 10) || 100;
    var scopeType = document.getElementById('couponScopeTypeInput')?.value || 'all';
    var relatedHouses = scopeType === 'houses' ? getSelectedCouponHouseIds() : [];
    if (scopeType === 'houses' && !relatedHouses.length) {
        showToast('请选择关联房源', 'error');
        return;
    }
    couponList.unshift({
        id: Date.now(),
        name: name,
        type: type,
        serviceType: serviceType,
        discountType: discountType,
        discountValue: discountValue,
        discount: discount,
        condition: condition,
        valid: formatDateToCn(validStartRaw) + ' 至 ' + formatDateToCn(validEndRaw),
        total: total,
        claimed: 0,
        used: 0,
        status: 'pending',
        scope: scopeType === 'marketing' ? '营销产品可用' : (scopeType === 'all' ? '全平台房源' : '指定房源'),
        scopeType: scopeType,
        relatedHouses: relatedHouses,
        claimTrend: [],
        useRecords: []
    });
    closeModal();
    renderCouponList();
    showToast('优惠券已创建', 'success');
}

function viewCoupon(id) {
    var item = couponList.find(function(coupon) { return coupon.id === id; });
    if (!item) return;
    var status = getCouponStatus(item.status);
    var useRate = item.claimed ? Math.round(item.used / item.claimed * 100) : 0;
    var totalDiscount = item.useRecords.reduce(function(sum, record) { return sum + record.amount; }, 0);
    var trendMax = Math.max.apply(null, item.claimTrend.map(function(point) { return point.count; }).concat([1]));
    var trendHtml = item.claimTrend.length ? item.claimTrend.map(function(point) {
        var height = Math.max(10, Math.round(point.count / trendMax * 96));
        return '<div class="coupon-trend-bar"><div class="bar" style="height:' + height + 'px;"></div><span>' + point.date + '</span><em>' + point.count + '</em></div>';
    }).join('') : '<div style="color:#8c8c8c;padding:16px;text-align:center;">暂无领取趋势数据</div>';
    var recordsHtml = item.useRecords.length ? item.useRecords.map(function(record) {
        return '<tr><td>' + record.user + '</td><td>' + record.house + '</td><td>' + record.time + '</td><td>¥' + record.amount + '</td></tr>';
    }).join('') : '<tr><td colspan="4" style="text-align:center;color:#8c8c8c;">暂无使用明细</td></tr>';
    var relatedText = item.scopeType === 'marketing' ? '营销产品' : (item.scopeType === 'all' ? '全平台房源' : ((item.relatedHouses || []).length + ' 套房源'));
    showModal('优惠券详情', `
        <div class="tabs coupon-detail-tabs">
            <button class="tab-btn active" data-tab="coupon-basic">基础信息</button>
            <button class="tab-btn" data-tab="coupon-stats">领取统计</button>
            <button class="tab-btn" data-tab="coupon-records">使用明细</button>
        </div>
        <div class="tab-contents" style="margin-top:16px;">
            <div class="tab-content active" data-tab="coupon-basic">
                <div class="detail-grid">
                    <div class="detail-item"><label>优惠券名称</label><span>${item.name}</span></div>
                    <div class="detail-item"><label>优惠券归属</label><span>${getCouponOwnerText(item.type)}</span></div>
                    <div class="detail-item"><label>优惠券类型</label><span>${getCouponServiceTypeText(item.serviceType)}</span></div>
                    <div class="detail-item"><label>优惠方式</label><span>${getCouponDiscountTypeText(item.discountType)}</span></div>
                    <div class="detail-item"><label>${getCouponDiscountValueLabel(item.discountType)}</label><span>${item.discountValue || '-'}</span></div>
                    <div class="detail-item"><label>优惠内容</label><span>${item.discount}</span></div>
                    <div class="detail-item"><label>使用条件</label><span>${item.condition}</span></div>
                    <div class="detail-item"><label>有效期</label><span>${item.valid}</span></div>
                    <div class="detail-item"><label>状态</label><span>${status.text}</span></div>
                    <div class="detail-item"><label>发放总量</label><span>${item.total}</span></div>
                    <div class="detail-item"><label>使用范围</label><span>${item.scope}</span></div>
                    <div class="detail-item"><label>关联房源</label><span>${relatedText}</span></div>
                </div>
            </div>
            <div class="tab-content" data-tab="coupon-stats">
                <div class="detail-grid">
                    <div class="detail-item"><label>已领取</label><span>${item.claimed}</span></div>
                    <div class="detail-item"><label>已使用</label><span>${item.used}</span></div>
                    <div class="detail-item"><label>使用率</label><span>${useRate}%</span></div>
                    <div class="detail-item"><label>核销金额</label><span>¥${totalDiscount.toLocaleString()}</span></div>
                </div>
                <div class="section-card" style="margin-top:16px;">
                    <div class="section-header"><h3>领取趋势</h3></div>
                    <div class="coupon-trend-chart">${trendHtml}</div>
                </div>
            </div>
            <div class="tab-content" data-tab="coupon-records">
                <div class="table-container">
                    <table class="data-table">
                        <thead><tr><th>使用用户</th><th>房源</th><th>使用时间</th><th>优惠金额</th></tr></thead>
                        <tbody>${recordsHtml}</tbody>
                    </table>
                </div>
                <div class="pagination" style="margin-top:12px;">
                    <span class="page-info">共 ${item.useRecords.length} 条记录，每页 10 条</span>
                    <div class="page-buttons">
                        <button class="page-btn" disabled><i class="fas fa-chevron-left"></i></button>
                        <button class="page-btn active">1</button>
                        <button class="page-btn" disabled><i class="fas fa-chevron-right"></i></button>
                    </div>
                </div>
            </div>
        </div>
        <div class="modal-footer" style="margin-top: 16px;">
            <button class="btn btn-primary" onclick="closeModal()">关闭</button>
        </div>
    `);
}

function editCoupon(id) {
    var item = couponList.find(function(coupon) { return coupon.id === id; });
    if (!item) return;
    showModal('编辑优惠券', `
        <div class="form-section">
            <div class="form-group">
                <label>优惠券名称</label>
                <input type="text" class="form-control" id="editCouponNameInput" value="${item.name}">
            </div>
            <div class="form-group">
                <label>优惠券类型</label>
                <select class="form-control" id="couponServiceTypeInput">
                    <option value="monthly_rent" ${item.serviceType === 'monthly_rent' ? 'selected' : ''}>月租金</option>
                    <option value="first_month_rent" ${item.serviceType === 'first_month_rent' ? 'selected' : ''}>首月租金</option>
                    <option value="service_fee" ${item.serviceType === 'service_fee' ? 'selected' : ''}>服务费</option>
                    <option value="marketing" ${item.serviceType === 'marketing' ? 'selected' : ''}>营销推广</option>
                    <option value="other" ${item.serviceType === 'other' ? 'selected' : ''}>其他费用</option>
                </select>
            </div>
            <div class="form-group">
                <label>优惠方式</label>
                <select class="form-control" id="editCouponDiscountTypeInput" onchange="onCouponDiscountTypeChange('editCouponDiscountTypeInput', 'editCouponDiscountValueInput', 'editCouponDiscountValueLabel')">
                    <option value="amount" ${item.discountType !== 'discount' ? 'selected' : ''}>固定金额/值</option>
                    <option value="discount" ${item.discountType === 'discount' ? 'selected' : ''}>折扣</option>
                </select>
            </div>
            <div class="form-group">
                <label><span id="editCouponDiscountValueLabel">${getCouponDiscountValueLabel(item.discountType)}</span></label>
                <input type="number" class="form-control" id="editCouponDiscountValueInput" min="0" step="0.01" value="${item.discountValue || ''}">
            </div>
            <div class="form-group">
                <label>优惠内容</label>
                <input type="text" class="form-control" id="editCouponDiscountInput" value="${item.discount}" placeholder="可选，不填将按优惠方式自动生成">
            </div>
            <div class="form-group">
                <label>使用条件</label>
                <input type="text" class="form-control" id="editCouponConditionInput" value="${item.condition}">
            </div>
            <div class="form-group">
                <label>有效期</label>
                <input type="text" class="form-control" id="editCouponValidInput" value="${item.valid}" placeholder="2026年05月12日 至 2026年12月31日">
            </div>
            <div class="form-row">
                <div class="form-group">
                    <label>优惠券归属</label>
                    <select class="form-control" id="couponTypeInput" onchange="onCouponTypeChange()">
                        <option value="platform_b" ${item.type === 'platform_b' ? 'selected' : ''}>平台类（B端）</option>
                        <option value="platform_c" ${(item.type === 'platform_c' || item.type === 'platform') ? 'selected' : ''}>平台类（C端）</option>
                        <option value="merchant" ${item.type === 'merchant' ? 'selected' : ''}>商家类</option>
                    </select>
                </div>
                <div class="form-group">
                    <label>使用范围</label>
                    <select class="form-control" id="couponScopeTypeInput" onchange="onCouponScopeChange()">
                        <option value="all" ${item.scopeType === 'all' ? 'selected' : ''}>全平台可用</option>
                        <option value="houses" ${item.scopeType === 'houses' ? 'selected' : ''}>指定房源</option>
                        <option value="marketing" ${item.scopeType === 'marketing' ? 'selected' : ''}>营销产品可用</option>
                    </select>
                </div>
            </div>
            ${buildCouponHousePicker(item.relatedHouses || [])}
        </div>
        <div class="modal-footer">
            <button class="btn btn-outline" onclick="closeModal()">取消</button>
            <button class="btn btn-primary" onclick="saveCoupon(${item.id})">保存</button>
        </div>
    `);
    setTimeout(function() {
        renderCouponHousePicker(item.relatedHouses || []);
        onCouponTypeChange();
        onCouponDiscountTypeChange('editCouponDiscountTypeInput', 'editCouponDiscountValueInput', 'editCouponDiscountValueLabel');
    }, 0);
}

function saveCoupon(id) {
    var item = couponList.find(function(coupon) { return coupon.id === id; });
    if (!item) return;
    var discountType = document.getElementById('editCouponDiscountTypeInput')?.value || item.discountType || 'amount';
    var discountValue = parseFloat(document.getElementById('editCouponDiscountValueInput')?.value);
    if (!discountValue || discountValue <= 0) {
        showToast(discountType === 'discount' ? '请输入折扣值' : '请输入固定值', 'error');
        return;
    }
    item.name = document.getElementById('editCouponNameInput')?.value.trim() || item.name;
    item.serviceType = document.getElementById('couponServiceTypeInput')?.value || item.serviceType || 'monthly_rent';
    item.discountType = discountType;
    item.discountValue = discountValue;
    item.type = document.getElementById('couponTypeInput')?.value || item.type;
    item.discount = document.getElementById('editCouponDiscountInput')?.value.trim() || buildCouponDiscountText(discountType, discountValue, item.type);
    item.condition = document.getElementById('editCouponConditionInput')?.value.trim() || item.condition;
    item.valid = formatDateRangeToCn(document.getElementById('editCouponValidInput')?.value.trim()) || item.valid;
    item.scopeType = document.getElementById('couponScopeTypeInput')?.value || item.scopeType;
    if (item.type === 'platform_b') item.serviceType = 'marketing';
    if (item.type !== 'platform_b' && item.serviceType === 'marketing') item.serviceType = 'monthly_rent';
    item.relatedHouses = item.scopeType === 'houses' ? getSelectedCouponHouseIds() : [];
    item.scope = item.scopeType === 'marketing' ? '营销产品可用' : (item.scopeType === 'all' ? '全平台房源' : '指定房源');
    closeModal();
    renderCouponList();
    showToast('优惠券已保存', 'success');
}
