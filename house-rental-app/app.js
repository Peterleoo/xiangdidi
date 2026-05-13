/**
 * 象滴滴
 * 
 * 路由表 (hash-based，方便 ngrok 映射不同端口):
 *   #/home        首页
 *   #/detail/:id  房源详情
 *   #/message     消息列表
 *   #/chat/:id    聊天
 *   #/profile     个人中心
 *   #/login       登录
 *   #/favorites   我的收藏
 *   #/coupons     我的优惠券
 *   #/privacy     隐私协议
 *   #/about       关于
 *   #/settle      产品入驻申请
 */

// ============================================================
// 后端 API 配置（共用后台端口，方便 ngrok 转发）
// ============================================================
const API_CONFIG = {
    // 后端基础地址，部署时改为实际 ngrok 地址
    // 例如: base: 'https://xxxx.ngrok-free.app/api'
    base: '/api',
    // 端口配置（本地开发用）
    port: 3000,
    endpoints: {
        login:      '/auth/login',       // POST { phone, code }
        sendCode:   '/auth/send-code',   // POST { phone }
        houses:     '/houses',           // GET ?cat=&keyword=
        houseDetail: '/houses/',         // GET :id
        favorites:  '/favorites',        // GET / POST / DELETE
        coupons:    '/coupons',          // GET / POST claim coupon
        chatList:   '/chat/list',        // GET
        chatMsg:    '/chat/messages/',   // GET :id
        chatSend:   '/chat/send',        // POST { to, text }
    }
};

// API 请求封装（预留，后端就绪后启用）
async function api(method, path, data) {
    const url = API_CONFIG.base + path;
    const opts = {
        method,
        headers: { 'Content-Type': 'application/json' },
    };
    const token = localStorage.getItem('xdd_token');
    if (token) opts.headers['Authorization'] = 'Bearer ' + token;
    if (data) opts.body = JSON.stringify(data);
    try {
        const res = await fetch(url, opts);
        if (!res.ok) throw new Error(res.status);
        return await res.json();
    } catch (e) {
        console.warn('[API]', method, url, 'failed:', e.message);
        return null;
    }
}

// ============================================================
// 房源数据（本地 mock，后端就绪后从 API 获取）
// ============================================================
const houseData = [
    {
        id: 1, title: '远东公寓 5室1厅', price: 550, originalPrice: 650,
        room: '5室1厅', area: '20㎡', direction: '北', floor: '高/32层',
        image: 'https://picsum.photos/seed/room1/400/280',
        location: '6号线窑岭湘雅二医院站',
        community: '远东公寓',
        district: '芙蓉区',
        tags: ['有电梯', '可月租'], tagStyles: ['', 'green'],
        promo: '租金首月减100元',
        cat: 'apartment', monthly: '700元/月', quarterly: '650元/月', deposit: '650元'
    },
    {
        id: 2, title: '顶湘品牌公寓 精装一居', price: 998, originalPrice: 999,
        room: '1室1厅', area: '35㎡', direction: '南', floor: '中/18层',
        image: 'https://picsum.photos/seed/room2/400/320',
        location: '尖山湖',
        community: '顶湘品牌公寓',
        district: '岳麓区',
        tags: ['精装修', '近地铁'], tagStyles: ['orange', ''],
        promo: '新上架',
        cat: 'apartment', monthly: '999元/月', quarterly: '950元/月', deposit: '950元'
    },
    {
        id: 3, title: '建设医院宿舍 1室0厅', price: 680, originalPrice: 700,
        room: '1室0厅', area: '28㎡', direction: '南', floor: '低/6层',
        image: 'https://picsum.photos/seed/room3/400/250',
        location: '1号线侯家塘站',
        community: '建设医院宿舍',
        district: '天心区',
        tags: ['近地铁'], tagStyles: [''],
        promo: '',
        cat: 'residence', monthly: '680元/月', quarterly: '650元/月', deposit: '650元'
    },
    {
        id: 4, title: '亚华香舍花都 南卧单间', price: 560, originalPrice: 600,
        room: '5室1厅', area: '20㎡', direction: '南', floor: '低/28层',
        image: 'https://picsum.photos/seed/room4/400/300',
        location: '东塘商圈',
        community: '亚华香舍花都',
        district: '雨花区',
        tags: ['可月付'], tagStyles: ['green'],
        promo: '',
        cat: 'garden', monthly: '560元/月', quarterly: '540元/月', deposit: '540元'
    },
    {
        id: 5, title: '阳光100城市广场', price: 1200, originalPrice: 1350,
        room: '1室1厅', area: '42㎡', direction: '东南', floor: '高/25层',
        image: 'https://picsum.photos/seed/room5/400/260',
        location: '梅溪湖商圈',
        community: '阳光100城市广场',
        district: '岳麓区',
        tags: ['精装修', '近地铁', '有电梯'], tagStyles: ['orange', '', ''],
        promo: '新上架立减150元',
        cat: 'residence', monthly: '1200元/月', quarterly: '1150元/月', deposit: '1200元'
    },
    {
        id: 6, title: '八方小区 合租单间', price: 480, originalPrice: 550,
        room: '3室1厅', area: '15㎡', direction: '东', floor: '中/12层',
        image: 'https://picsum.photos/seed/room6/400/340',
        location: '市政府商圈',
        community: '八方小区',
        district: '岳麓区',
        tags: ['可月付', '近地铁'], tagStyles: ['green', ''],
        promo: '',
        cat: 'villa', monthly: '480元/月', quarterly: '460元/月', deposit: '460元'
    },
    {
        id: 7, title: '保利花园 品质两居', price: 1580, originalPrice: 1680,
        room: '2室1厅', area: '55㎡', direction: '南', floor: '中/20层',
        image: 'https://picsum.photos/seed/room7/400/280',
        location: '五一广场商圈',
        community: '保利花园',
        district: '芙蓉区',
        tags: ['精装修', '有电梯', '近地铁'], tagStyles: ['orange', '', ''],
        promo: '押一付一',
        cat: 'flat', monthly: '1580元/月', quarterly: '1500元/月', deposit: '1580元'
    },
    {
        id: 8, title: '湘江世纪城 江景单间', price: 720, originalPrice: 800,
        room: '1室0厅', area: '22㎡', direction: '西', floor: '高/30层',
        image: 'https://picsum.photos/seed/room8/400/310',
        location: '湘江世纪城',
        community: '湘江世纪城',
        district: '开福区',
        tags: ['江景房', '有电梯'], tagStyles: ['orange', ''],
        promo: '首月减80元',
        cat: 'flat', monthly: '720元/月', quarterly: '680元/月', deposit: '720元'
    }
];

// 优惠券数据（映射后台优惠券管理字段，后端就绪后从 /api/coupons 拉取）
const couponData = [
    {
        id: 2,
        name: '新人首租立减500',
        type: 'platform_c',
        serviceType: 'first_month_rent',
        discountType: 'amount',
        discountValue: 500,
        discount: '满2000减500元',
        condition: '首租用户可用',
        valid: '2026年05月01日 至 2026年12月31日',
        total: 500,
        claimed: 156,
        status: 'active',
        scopeType: 'all',
        relatedHouses: []
    },
    {
        id: 5,
        name: '月租9折优惠券',
        type: 'platform_c',
        serviceType: 'monthly_rent',
        discountType: 'discount',
        discountValue: 9,
        discount: '月租9折',
        condition: '满1000元可用',
        valid: '2026年06月01日 至 2026年08月31日',
        total: 500,
        claimed: 156,
        status: 'active',
        scopeType: 'houses',
        relatedHouses: [1, 2, 5]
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
        valid: '2026年05月01日 至 2026年07月31日',
        total: 200,
        claimed: 120,
        status: 'active',
        scopeType: 'houses',
        relatedHouses: [1, 4]
    }
];

// 聊天数据
const chatData = [
    {
        id: 1, name: '长沙鸿威公寓',
        avatar: 'https://picsum.photos/seed/agent1/100/100',
        unread: 3, time: '10:30',
        preview: '您好，远东公寓还有房源，随时可以看房~',
        messages: [
            { type: 'received', text: '您好，欢迎咨询象滴滴公寓！🏠' },
            { type: 'received', text: '远东公寓还有优质房源，550元/首月，近地铁6号线，随时可看房~' },
            { type: 'sent', text: '请问还有独立卫生间的房间吗？' },
            { type: 'received', text: '有的，我们还有几间带独卫的房间，750元/月起，您要看一下吗？' },
            { type: 'house', houseId: 1 }
        ]
    },
    {
        id: 2, name: '顶湘品牌公寓',
        avatar: 'https://picsum.photos/seed/agent2/100/100',
        unread: 0, time: '昨天',
        preview: '好的，我帮您预约明天下午2点看房',
        messages: [
            { type: 'received', text: '您好！顶湘公寓目前有多个优质一居室房源' },
            { type: 'sent', text: '我想预约明天看房' },
            { type: 'received', text: '好的，我帮您预约明天下午2点看房' }
        ]
    },
    {
        id: 3, name: '亚华香舍管家',
        avatar: 'https://picsum.photos/seed/agent3/100/100',
        unread: 1, time: '周一',
        preview: '[图片] 这是房间的实拍图',
        messages: [
            { type: 'received', text: '这是房间的实拍图' },
            { type: 'image', url: 'https://picsum.photos/seed/room5/300/200' }
        ]
    },
    {
        id: 4, name: '系统通知',
        avatar: '', isSystem: true, unread: 0, time: '11-10',
        preview: '您收藏的房源价格已更新，快来看看吧！',
        messages: [{ type: 'received', text: '您收藏的房源价格已更新，快来看看吧！' }]
    }
];

// ============================================================
// 状态管理
// ============================================================
let currentPage = 'home';
let currentChatId = null;
let currentDetailId = null;
let countdownTimer = null;

const categoryLabels = {
    all: '全部',
    apartment: '公寓',
    residence: '住宅',
    flat: '大平层',
    garden: '洋房',
    villa: '别墅'
};

const cityData = {
    hot: ['长沙', '武汉', '广州', '深圳', '杭州', '成都'],
    all: ['长沙', '武汉', '广州', '深圳', '杭州', '成都', '上海', '北京', '南京', '重庆', '西安', '郑州']
};

// 收藏管理（localStorage 持久化）
function getFavorites() {
    try { return JSON.parse(localStorage.getItem('xdd_favs') || '[]'); }
    catch { return []; }
}
function saveFavorites(list) {
    localStorage.setItem('xdd_favs', JSON.stringify(list));
}
function isFavorited(id) {
    return getFavorites().includes(id);
}
function toggleFavorite(id) {
    let favs = getFavorites();
    if (favs.includes(id)) {
        favs = favs.filter(f => f !== id);
        showToast('已取消收藏');
    } else {
        favs.push(id);
        showToast('已收藏');
    }
    saveFavorites(favs);
    updateFavUI();
    return favs.includes(id);
}
function updateFavUI() {
    const count = getFavorites().length;
    const el = document.getElementById('favCount');
    if (el) el.textContent = count;
    // 更新详情页收藏按钮
    if (currentDetailId) {
        const btn = document.getElementById('detailFavBtn');
        if (btn) {
            const fav = isFavorited(currentDetailId);
            btn.querySelector('.icon').textContent = fav ? '❤️' : '🤍';
            btn.classList.toggle('favorited', fav);
        }
    }
}

// 优惠券管理（localStorage 持久化）
function getClaimedCoupons() {
    try { return JSON.parse(localStorage.getItem('xdd_coupons') || '[]'); }
    catch { return []; }
}
function saveClaimedCoupons(list) {
    localStorage.setItem('xdd_coupons', JSON.stringify(list));
}
function isCouponClaimed(id) {
    return getClaimedCoupons().some(item => item.couponId === id);
}
function getCouponsForHouse(houseId) {
    return couponData.filter(coupon => {
        if (coupon.status !== 'active') return false;
        if (coupon.type !== 'platform_c' && coupon.type !== 'merchant') return false;
        if (coupon.scopeType === 'all') return true;
        return (coupon.relatedHouses || []).includes(houseId);
    });
}
function claimCoupon(couponId, houseId) {
    const coupon = couponData.find(item => item.id === couponId);
    if (!coupon) return;
    if (!isLoggedIn()) {
        showToast('请先登录后领券');
        setTimeout(() => navigate('/login'), 500);
        return;
    }
    if (isCouponClaimed(couponId)) {
        showToast('已领取，可在我的优惠券查看');
        return;
    }
    const list = getClaimedCoupons();
    list.unshift({
        couponId,
        houseId,
        status: 'unused',
        claimedAt: new Date().toISOString()
    });
    saveClaimedCoupons(list);
    showToast('领取成功');
    updateCouponUI();
}
function updateCouponUI() {
    const count = getClaimedCoupons().length;
    document.querySelectorAll('[data-coupon-count]').forEach(el => {
        el.textContent = count + '张';
    });
    if (currentDetailId) renderDetailCoupons(currentDetailId);
}

// 登录状态
function isLoggedIn() {
    return !!localStorage.getItem('xdd_user');
}
function getUser() {
    try { return JSON.parse(localStorage.getItem('xdd_user') || '{}'); }
    catch { return {}; }
}
function doLogin(phone) {
    const user = { phone, nickname: phone.replace(/(\d{3})\d{4}(\d{4})/, '$1****$2') };
    localStorage.setItem('xdd_user', JSON.stringify(user));
    localStorage.setItem('xdd_token', 'mock_token_' + Date.now());
}
function doLogout() {
    localStorage.removeItem('xdd_user');
    localStorage.removeItem('xdd_token');
}

// ============================================================
// Hash 路由系统
// ============================================================
function getHash() {
    return location.hash.slice(1) || '/home';
}

function navigate(path) {
    location.hash = path;
}

function getCurrentCity() {
    return localStorage.getItem('xdd_city') || '长沙';
}

function updateCityUI() {
    const city = getCurrentCity();
    document.querySelectorAll('#currentCity').forEach(el => {
        el.textContent = city;
    });
    const cityPageCurrent = document.getElementById('cityPageCurrent');
    if (cityPageCurrent) cityPageCurrent.textContent = city;
}

function selectCity(city) {
    localStorage.setItem('xdd_city', city);
    updateCityUI();
    showToast('已切换到' + city);
    setTimeout(() => history.back(), 300);
}

function route() {
    const hash = getHash();
    const parts = hash.split('/').filter(Boolean);
    const routeName = (parts[0] || 'home').split('?')[0];
    const param = parts[1] || null;

    // 隐藏所有页面
    document.querySelectorAll('.page').forEach(p => p.classList.remove('active'));
    document.body.classList.toggle('home-route', routeName === 'home');
    document.body.classList.toggle('city-enabled', routeName === 'home' || routeName === 'list');

    // 隐藏/显示底部Tab和详情footer
    const tabBar = document.getElementById('tabBar');
    const detailFooter = document.querySelector('.detail-footer');
    tabBar.style.display = '';
    if (detailFooter) detailFooter.style.display = 'none';

    // 路由映射
    switch (routeName) {
        case 'home':
            showPage('homePage');
            updateNav('象滴滴', '', false);
            setActiveTab('home');
            setActiveHomeCategory('all');
            renderHomeList('all');
            break;

        case 'search':
            showPage('searchPage');
            updateNav('搜索', '', true);
            tabBar.style.display = 'none';
            renderSearchHistory();
            setTimeout(() => document.getElementById('spInput')?.focus(), 100);
            break;

        case 'list':
            showPage('listPage');
            updateNav('房源列表', '', true);
            tabBar.style.display = 'none';
            renderList();
            break;

        case 'city':
            showPage('cityPage');
            updateNav('切换城市', '', true);
            tabBar.style.display = 'none';
            renderCityPage();
            break;

        case 'detail':
            showPage('detailPage');
            updateNav('房源详情', '', true);
            if (detailFooter) detailFooter.style.display = 'flex';
            tabBar.style.display = 'none';
            renderDetail(parseInt(param));
            break;

        case 'message':
            showPage('messagePage');
            updateNav('消息', '', false);
            setActiveTab('message');
            renderMessageList();
            break;

        case 'chat':
            showPage('chatPage');
            updateNav('', '', true);
            tabBar.style.display = 'none';
            renderChat(parseInt(param));
            break;

        case 'profile':
            showPage('profilePage');
            updateNav('我的', '', false);
            setActiveTab('profile');
            renderProfile();
            break;

        case 'login':
            showPage('loginPage');
            updateNav('登录', '', true);
            tabBar.style.display = 'none';
            break;

        case 'favorites':
            showPage('favoritesPage');
            updateNav('我的收藏', '', true);
            tabBar.style.display = 'none';
            renderFavorites();
            break;

        case 'coupons':
            showPage('couponsPage');
            updateNav('我的优惠券', '', true);
            tabBar.style.display = 'none';
            renderMyCoupons();
            break;

        case 'privacy':
            showPage('privacyPage');
            updateNav('隐私协议', '', true);
            tabBar.style.display = 'none';
            break;

        case 'about':
            showPage('aboutPage');
            updateNav('关于象滴滴', '', true);
            tabBar.style.display = 'none';
            break;

        case 'settle':
            showPage('settlePage');
            updateNav('产品入驻', '', true);
            tabBar.style.display = 'none';
            initSettlePage();
            break;

        default:
            showPage('homePage');
            updateNav('象滴滴', '', false);
            setActiveTab('home');
            setActiveHomeCategory('all');
            renderHomeList('all');
    }

    currentPage = routeName;
    updateCityUI();
    window.scrollTo(0, 0);
}

function showPage(id) {
    const el = document.getElementById(id);
    if (el) el.classList.add('active');
}

function updateNav(title, subtitle, showBack) {
    document.getElementById('navTitle').textContent = title;
    const sub = document.getElementById('navSubtitle');
    if (subtitle) { sub.textContent = subtitle; sub.style.display = 'inline'; }
    else { sub.style.display = 'none'; }
    document.getElementById('backBtn').style.display = showBack ? 'inline' : 'none';
}

function renderCityPage() {
    const current = getCurrentCity();
    const renderCity = (city, className) =>
        `<div class="${className} ${city === current ? 'active' : ''}" onclick="selectCity('${city}')">${city}</div>`;
    const hotGrid = document.getElementById('hotCityGrid');
    const allList = document.getElementById('allCityList');
    if (hotGrid) hotGrid.innerHTML = cityData.hot.map(city => renderCity(city, 'city-chip')).join('');
    if (allList) allList.innerHTML = cityData.all.map(city => renderCity(city, 'city-row')).join('');
    updateCityUI();
}

function setActiveHomeCategory(cat) {
    document.querySelectorAll('.home-tab').forEach(tab => {
        tab.classList.toggle('active', tab.dataset.cat === cat);
    });
}

function setActiveTab(name) {
    document.querySelectorAll('.tab-item').forEach(t => {
        t.classList.toggle('active', t.dataset.page === name);
    });
}

// ============================================================
// 渲染函数
// ============================================================

// --- 首页瀑布流渲染 ---
function renderHomeList(cat) {
    const activeCat = cat || 'all';
    const filtered = activeCat && activeCat !== 'all'
        ? houseData.filter(h => h.cat === activeCat)
        : houseData;

    const container = document.getElementById('houseWaterfall');
    container.innerHTML = filtered.map(h => {
        const tagHtml = h.tags.map((t, i) => {
            const style = (h.tagStyles && h.tagStyles[i]) ? ' ' + h.tagStyles[i] : '';
            return `<span class="wf-tag${style}">${t}</span>`;
        }).join('');

        const rentType = categoryLabels[h.cat] || '房源';
        const badgeClass = h.promo ? ' orange' : '';
        const coupon = getCouponsForHouse(h.id)[0];

        return `
        <div class="waterfall-card" onclick="navigate('/detail/${h.id}')">
            <div class="wf-image">
                <img src="${h.image}" alt="${h.title}">
                <span class="wf-tag-badge${badgeClass}">${rentType}</span>
            </div>
            <div class="wf-info">
                <div class="wf-title">${h.community} ${h.room}</div>
                <div class="wf-meta">${h.area} | ${h.direction} | ${h.floor}</div>
                <div class="wf-tags">${tagHtml}</div>
                <div class="wf-bottom">
                    <span class="wf-price">${h.price}<small>元/月</small></span>
                    ${coupon ? `<span class="wf-coupon">${coupon.discount}</span>` : ''}
                </div>
            </div>
        </div>`;
    }).join('');
}

// --- 房源详情 ---
function renderDetail(id) {
    const h = houseData.find(x => x.id === id);
    if (!h) { navigate('/home'); return; }
    currentDetailId = id;

    document.getElementById('detailImage').src = h.image;
    document.getElementById('detailPrice').textContent = h.price;
    document.getElementById('detailOriginalPrice').textContent = h.originalPrice + '元/月';
    document.getElementById('detailPromo').textContent = h.promo || '';
    document.getElementById('detailRoom').textContent = h.room;
    document.getElementById('detailRentType').textContent = (categoryLabels[h.cat] || '房源') + '·' + h.direction + '卧';
    document.getElementById('detailArea').textContent = h.area;
    document.getElementById('detailDirection').textContent = h.direction;
    document.getElementById('detailFloor').textContent = h.floor;
    document.getElementById('detailTags').innerHTML =
        `<span class="tag blue">象滴滴合作公寓</span>` +
        getCouponsForHouse(id).map(c => `<span class="tag coupon-tag">${c.discount}</span>`).join('') +
        h.tags.map(t => `<span class="tag">${t}</span>`).join('');
    document.getElementById('detailCommunity').textContent = h.community + ' ›';
    document.getElementById('detailLocation').textContent = h.location;
    document.getElementById('detailMonthly').innerHTML = h.monthly;
    document.getElementById('detailQuarterly').innerHTML = h.quarterly;
    document.getElementById('detailDeposit').textContent = h.deposit;
    document.getElementById('detailBuildingName').textContent = h.community;
    document.getElementById('detailDistrict').innerHTML = h.district;
    renderDetailCoupons(id);

    // 附近推荐
    const nearby = houseData.filter(x => x.id !== id).slice(0, 2);
    document.getElementById('nearbyHouses').innerHTML = nearby.map(n => `
        <div class="nearby-card" onclick="navigate('/detail/${n.id}')">
            <div class="image-wrap">
                <img src="${n.image}" alt="">
                <span class="similar-tag">户型相似</span>
            </div>
            <p class="location">📍 ${n.location.substring(0, 10)}</p>
            <h4>${n.title}</h4>
            <p class="desc">${n.area} · ${n.direction} · ${n.tags[0] || ''}</p>
            <p class="price"><span class="red">${n.price}</span>元/月</p>
        </div>
    `).join('');

    // 收藏按钮状态
    updateFavUI();
}

function renderDetailCoupons(houseId) {
    const box = document.getElementById('detailCouponList');
    if (!box) return;
    const coupons = getCouponsForHouse(houseId);
    if (!coupons.length) {
        box.innerHTML = '<div class="coupon-empty-line">暂无可领取优惠券</div>';
        return;
    }
    box.innerHTML = coupons.map(coupon => {
        const claimed = isCouponClaimed(coupon.id);
        const left = Math.max(0, coupon.total - coupon.claimed);
        return `
            <div class="detail-coupon-card">
                <div class="detail-coupon-main">
                    <div class="detail-coupon-discount">${coupon.discount}</div>
                    <div class="detail-coupon-name">${coupon.name}</div>
                    <div class="detail-coupon-rule">${coupon.condition} · 剩余${left}张</div>
                    <div class="detail-coupon-valid">${coupon.valid}</div>
                </div>
                <button class="detail-coupon-claim ${claimed ? 'claimed' : ''}"
                        onclick="event.stopPropagation();claimCoupon(${coupon.id}, ${houseId})">
                    ${claimed ? '已领' : '领取'}
                </button>
            </div>`;
    }).join('');
}

// --- 消息列表 ---
function renderMessageList() {
    document.getElementById('messageList').innerHTML = chatData.map(c => `
        <div class="message-item" onclick="navigate('/chat/${c.id}')">
            <div class="avatar ${c.isSystem ? 'system' : ''}">
                ${c.isSystem ? '<span>🎉</span>' : `<img src="${c.avatar}" alt="">`}
                ${c.unread > 0 ? `<span class="badge">${c.unread}</span>` : ''}
            </div>
            <div class="message-content">
                <div class="message-top">
                    <h4>${c.name}</h4>
                    <span class="time">${c.time}</span>
                </div>
                <p class="message-text">${c.preview}</p>
            </div>
        </div>
    `).join('');
}

// --- 聊天 ---
function renderChat(id) {
    const chat = chatData.find(c => c.id === id);
    if (!chat) { navigate('/message'); return; }
    currentChatId = id;
    document.getElementById('navTitle').textContent = chat.name;

    const container = document.getElementById('chatContent');
    let html = '<div class="chat-time">今天 10:25</div>';

    chat.messages.forEach(msg => {
        if (msg.type === 'received') {
            html += `<div class="chat-msg received">
                <div class="avatar"><img src="${chat.avatar}" alt=""></div>
                <div class="bubble"><p>${msg.text}</p></div>
            </div>`;
        } else if (msg.type === 'sent') {
            html += `<div class="chat-msg sent">
                <div class="bubble"><p>${msg.text}</p></div>
            </div>`;
        } else if (msg.type === 'house') {
            const h = houseData.find(x => x.id === msg.houseId);
            if (h) {
                html += `<div class="chat-msg received">
                    <div class="avatar"><img src="${chat.avatar}" alt=""></div>
                    <div class="bubble house-bubble">
                        <img src="${h.image}" alt="">
                        <div class="house-bubble-info">
                            <h4>${h.title}</h4>
                            <p>${h.area} · ${h.direction} · ${h.tags[0] || ''}</p>
                            <p class="price">¥${h.price}/月</p>
                        </div>
                    </div>
                </div>`;
            }
        } else if (msg.type === 'image') {
            html += `<div class="chat-msg received">
                <div class="avatar"><img src="${chat.avatar}" alt=""></div>
                <div class="bubble"><img src="${msg.url}" style="max-width:200px;border-radius:8px;"></div>
            </div>`;
        }
    });

    container.innerHTML = html;
    container.scrollTop = container.scrollHeight;
}

// --- 个人中心 ---
function renderProfile() {
    const logged = isLoggedIn();
    document.getElementById('profileLoggedIn').style.display = logged ? '' : 'none';
    document.getElementById('profileNotLogged').style.display = logged ? 'none' : '';
    if (logged) {
        const user = getUser();
        document.getElementById('profileNickname').textContent = user.nickname || '用户';
    }
    updateFavUI();
    updateCouponUI();
}

// --- 收藏页 ---
function renderFavorites() {
    const favs = getFavorites();
    const list = document.getElementById('favList');
    const empty = document.getElementById('favEmpty');
    document.getElementById('favPageCount').textContent = favs.length + '套';

    if (favs.length === 0) {
        list.style.display = 'none';
        empty.style.display = '';
        return;
    }

    list.style.display = '';
    empty.style.display = 'none';

    list.innerHTML = favs.map(id => {
        const h = houseData.find(x => x.id === id);
        if (!h) return '';
        return `
        <div class="fav-card" onclick="navigate('/detail/${h.id}')">
            <div class="fav-image"><img src="${h.image}" alt="${h.title}"></div>
            <div class="fav-info">
                <h4>${h.title}</h4>
                <p class="fav-detail">${h.area} · ${h.direction} · ${h.tags[0] || ''}</p>
                <p class="fav-price"><span class="red">¥${h.price}</span>/月</p>
            </div>
            <div class="fav-remove" onclick="event.stopPropagation();removeFav(${h.id})">✕</div>
        </div>`;
    }).join('');
}

function removeFav(id) {
    toggleFavorite(id);
    renderFavorites();
}

// --- 我的优惠券页 ---
function renderMyCoupons() {
    const claimed = getClaimedCoupons();
    const list = document.getElementById('couponList');
    const empty = document.getElementById('couponEmpty');
    const count = document.getElementById('couponPageCount');
    if (count) count.textContent = claimed.length + '张';

    if (!claimed.length) {
        list.style.display = 'none';
        empty.style.display = '';
        return;
    }

    list.style.display = '';
    empty.style.display = 'none';
    list.innerHTML = claimed.map(record => {
        const coupon = couponData.find(item => item.id === record.couponId);
        if (!coupon) return '';
        const house = houseData.find(item => item.id === record.houseId);
        const scopeText = coupon.scopeType === 'all' ? '全平台房源可用' : (house ? house.community + ' 可用' : '指定房源可用');
        return `
        <div class="my-coupon-card" onclick="${house ? `navigate('/detail/${house.id}')` : `navigate('/home')`}">
            <div class="my-coupon-side">
                <strong>${coupon.discountType === 'discount' ? coupon.discountValue + '折' : coupon.discountValue + '元'}</strong>
                <span>${coupon.serviceType === 'service_fee' ? '服务费' : '租金'}</span>
            </div>
            <div class="my-coupon-info">
                <h4>${coupon.name}</h4>
                <p>${coupon.condition}</p>
                <p>${scopeText}</p>
                <p class="my-coupon-valid">${coupon.valid}</p>
            </div>
            <span class="my-coupon-status">未使用</span>
        </div>`;
    }).join('');
}

// ============================================================
// Toast 提示
// ============================================================
function showToast(msg) {
    const old = document.querySelector('.toast');
    if (old) old.remove();
    const el = document.createElement('div');
    el.className = 'toast';
    el.textContent = msg;
    document.body.appendChild(el);
    setTimeout(() => {
        el.style.animation = 'toastOut 0.3s ease forwards';
        setTimeout(() => el.remove(), 300);
    }, 1800);
}

// ============================================================
// 初始化 & 事件绑定
// ============================================================
document.addEventListener('DOMContentLoaded', () => {
    // 监听 hash 变化
    window.addEventListener('hashchange', route);

    // 首次路由
    if (!location.hash) location.hash = '/home';
    route();

    // --- 事件绑定 ---

    // 返回按钮
    document.getElementById('backBtn').addEventListener('click', () => {
        history.back();
    });

    document.getElementById('cityPicker')?.addEventListener('click', () => {
        navigate('/city');
    });

    // 底部Tab
    document.querySelectorAll('.tab-item').forEach(tab => {
        tab.addEventListener('click', () => {
            navigate('/' + tab.dataset.page);
        });
    });

    // 分类标签
    document.querySelectorAll('.home-tab').forEach(tab => {
        tab.addEventListener('click', function() {
            document.querySelectorAll('.home-tab').forEach(t => t.classList.remove('active'));
            this.classList.add('active');
            renderHomeList(this.dataset.cat);
        });
    });

    // 详情页收藏按钮
    document.getElementById('detailFavBtn').addEventListener('click', () => {
        if (currentDetailId) toggleFavorite(currentDetailId);
    });

    // 咨询按钮
    document.querySelectorAll('.consult-btn, .consult-coupon-btn').forEach(btn => {
        btn.addEventListener('click', () => {
            const coupon = currentDetailId ? getCouponsForHouse(currentDetailId)[0] : null;
            if (coupon && !isCouponClaimed(coupon.id) && isLoggedIn()) {
                claimCoupon(coupon.id, currentDetailId);
            }
            showToast('正在连接客服...');
            setTimeout(() => navigate('/chat/1'), 500);
        });
    });

    document.querySelector('.coupon-btn')?.addEventListener('click', () => {
        const coupon = currentDetailId ? getCouponsForHouse(currentDetailId)[0] : null;
        if (!coupon) {
            showToast('暂无可领取优惠券');
            return;
        }
        claimCoupon(coupon.id, currentDetailId);
    });

    // 电话按钮
    document.querySelectorAll('.phone-btn').forEach(btn => {
        btn.addEventListener('click', () => showToast('拨打电话: 400-888-8888'));
    });

    // 聊天发送
    document.getElementById('chatInput').addEventListener('keypress', function (e) {
        if (e.key === 'Enter' && this.value.trim()) {
            sendChatMessage(this.value.trim());
            this.value = '';
        }
    });

    // 微信授权登录
    document.getElementById('wechatLoginBtn').addEventListener('click', () => {
        const agreed = document.getElementById('agreeCheck').checked;
        if (!agreed) { showToast('请先同意隐私协议'); return; }

        // 模拟微信授权登录（实际接入时调用微信 OAuth）
        // api('POST', API_CONFIG.endpoints.login, { code: 'wx_auth_code' }).then(res => { ... });
        doLogin('wx_user_' + Date.now());
        showToast('登录成功');
        setTimeout(() => navigate('/profile'), 300);
    });

    // 退出登录
    document.getElementById('logoutBtn').addEventListener('click', () => {
        if (confirm('确定要退出登录吗？')) {
            doLogout();
            showToast('已退出登录');
            renderProfile();
        }
    });

    updateCouponUI();

    // 详情页标签切换
    document.querySelectorAll('.detail-tabs .tab, .image-tabs .tab').forEach(tab => {
        tab.addEventListener('click', function () {
            this.parentElement.querySelectorAll('.tab').forEach(t => t.classList.remove('active'));
            this.classList.add('active');
        });
    });
});

// 发送聊天消息
function sendChatMessage(text) {
    if (!currentChatId) return;
    const container = document.getElementById('chatContent');
    container.innerHTML += `
        <div class="chat-msg sent">
            <div class="bubble"><p>${text}</p></div>
        </div>`;
    container.scrollTop = container.scrollHeight;

    // 模拟自动回复
    setTimeout(() => {
        const replies = [
            '收到，我会尽快为您安排！',
            '好的，请问还有其他问题吗？',
            '这个房源很抢手，建议您尽快决定~',
            '您可以先预约看房，不满意不收费',
            '我们有专业的管家为您服务'
        ];
        const chat = chatData.find(c => c.id === currentChatId);
        const reply = replies[Math.floor(Math.random() * replies.length)];
        container.innerHTML += `
            <div class="chat-msg received">
                <div class="avatar"><img src="${chat.avatar}" alt=""></div>
                <div class="bubble"><p>${reply}</p></div>
            </div>`;
        container.scrollTop = container.scrollHeight;
    }, 1000);
}

// ============================================================
// 搜索页逻辑
// ============================================================
let searchHistory = JSON.parse(localStorage.getItem('xdd_search_history') || '[]');

function renderSearchHistory() {
    const container = document.getElementById('spHistoryTags');
    const section = document.getElementById('spHistory');
    if (searchHistory.length === 0) {
        section.style.display = 'none';
        return;
    }
    section.style.display = '';
    container.innerHTML = searchHistory.map(h =>
        `<span class="sp-tag" onclick="doSearch('${h}')">${h}</span>`
    ).join('');
}

function addSearchHistory(keyword) {
    keyword = keyword.trim();
    if (!keyword) return;
    searchHistory = searchHistory.filter(h => h !== keyword);
    searchHistory.unshift(keyword);
    if (searchHistory.length > 10) searchHistory = searchHistory.slice(0, 10);
    localStorage.setItem('xdd_search_history', JSON.stringify(searchHistory));
}

function doSearch(keyword) {
    keyword = (keyword || '').trim();
    if (!keyword) return;
    addSearchHistory(keyword);
    navigate('/list?keyword=' + encodeURIComponent(keyword));
}

// 搜索页事件绑定
document.addEventListener('DOMContentLoaded', () => {
    const spInput = document.getElementById('spInput');
    const spClear = document.getElementById('spClear');

    spInput.addEventListener('input', () => {
        spClear.style.display = spInput.value ? '' : 'none';
    });

    spInput.addEventListener('keypress', (e) => {
        if (e.key === 'Enter') doSearch(spInput.value);
    });

    spClear.addEventListener('click', () => {
        spInput.value = '';
        spClear.style.display = 'none';
        spInput.focus();
    });

    document.getElementById('spSearchBtn').addEventListener('click', () => {
        doSearch(spInput.value);
    });

    document.getElementById('spClearAll').addEventListener('click', () => {
        searchHistory = [];
        localStorage.removeItem('xdd_search_history');
        renderSearchHistory();
    });

    // 首页"查看房源"按钮直接进列表页
    document.getElementById('searchBtn')?.addEventListener('click', () => {
        navigate('/list');
    });
    // 首页搜索框聚焦进搜索页
    document.getElementById('searchInput')?.addEventListener('focus', () => {
        navigate('/search');
    });
});

// ============================================================
// 列表页逻辑
// ============================================================
const filterOptions = {
    area: [
        { label: '不限', value: '' },
        { label: '雨花区', value: '雨花' },
        { label: '天心区', value: '天心' },
        { label: '岳麓区', value: '岳麓' },
        { label: '芙蓉区', value: '芙蓉' },
        { label: '开福区', value: '开福' },
        { label: '望城区', value: '望城' }
    ],
    biz: [
        { label: '不限', value: '' },
        { label: '东塘', value: '东塘' },
        { label: '窑岭', value: '窑岭' },
        { label: '侯家塘', value: '侯家塘' },
        { label: '五一广场', value: '五一广场' },
        { label: '侯家塘', value: '侯家塘' },
        { label: '溁湾镇', value: '溁湾镇' },
        { label: '红星', value: '红星' },
        { label: '高桥', value: '高桥' },
        { label: '梅溪湖', value: '梅溪湖' },
        { label: '尖山湖', value: '尖山湖' }
    ],
    metro: [
        { label: '不限', value: '' },
        { label: '1号线', value: '1号线', children: [
            { label: '开福区政府', value: '开福区政府站' },
            { label: '马厂', value: '马厂站' },
            { label: '北辰三角洲', value: '北辰三角洲站' },
            { label: '开福寺', value: '开福寺站' },
            { label: '培元桥', value: '培元桥站' },
            { label: '五一广场', value: '五一广场站' },
            { label: '黄兴广场', value: '黄兴广场站' },
            { label: '南门口', value: '南门口站' },
            { label: '侯家塘', value: '侯家塘站' },
            { label: '南湖路', value: '南湖路站' }
        ]},
        { label: '2号线', value: '2号线', children: [
            { label: '梅溪湖西', value: '梅溪湖西站' },
            { label: '麓云路', value: '麓云路站' },
            { label: '望城坡', value: '望城坡站' },
            { label: '溁湾镇', value: '溁湾镇站' },
            { label: '橘子洲', value: '橘子洲站' },
            { label: '湘江中路', value: '湘江中路站' },
            { label: '五一广场', value: '五一广场站' },
            { label: '芙蓉广场', value: '芙蓉广场站' },
            { label: '袁家岭', value: '袁家岭站' },
            { label: '长沙火车站', value: '长沙火车站' }
        ]},
        { label: '4号线', value: '4号线', children: [
            { label: '罐子岭', value: '罐子岭站' },
            { label: '月亮岛西', value: '月亮岛西站' },
            { label: '汉王陵公园', value: '汉王陵公园站' },
            { label: '福元大桥西', value: '福元大桥西站' },
            { label: '观沙岭', value: '观沙岭站' },
            { label: '六沟垅', value: '六沟垅站' },
            { label: '望月湖', value: '望月湖站' },
            { label: '溁湾镇', value: '溁湾镇站' }
        ]},
        { label: '6号线', value: '6号线', children: [
            { label: '谢家桥', value: '谢家桥站' },
            { label: '象鼻窝', value: '象鼻窝站' },
            { label: '麓谷公园', value: '麓谷公园站' },
            { label: '麓谷体育公园', value: '麓谷体育公园站' },
            { label: '尖山湖', value: '尖山湖站' },
            { label: '白鸽咀', value: '白鸽咀站' },
            { label: '湘雅三医院', value: '湘雅三医院站' },
            { label: '六沟垅', value: '六沟垅站' },
            { label: '窑岭湘雅二医院', value: '窑岭湘雅二医院站' }
        ]}
    ],
    price: [
        { label: '不限', value: '' },
        { label: '500元以下', value: '0-500' },
        { label: '500-700元', value: '500-700' },
        { label: '700-1000元', value: '700-1000' },
        { label: '1000-1500元', value: '1000-1500' },
        { label: '1500元以上', value: '1500-99999' }
    ],
    room: [
        { label: '不限', value: '' },
        { label: '一居', value: '1室' },
        { label: '两居', value: '2室' },
        { label: '三居及以上', value: '3室' },
        { label: '合租', value: '合租' }
    ],
    sort: [
        { label: '默认排序', value: '' },
        { label: '价格最低', value: 'price_asc' },
        { label: '价格最高', value: 'price_desc' },
        { label: '面积最大', value: 'area_desc' },
        { label: '最新发布', value: 'time_desc' }
    ]
};

let currentFilters = { area: '', biz: '', metro: '', metroStation: '', price: '', room: '', sort: '' };
let currentKeyword = '';
let activeDropdown = null;

function getListParams() {
    const hash = getHash();
    const query = hash.split('?')[1] || '';
    const params = {};
    query.split('&').forEach(p => {
        const [k, v] = p.split('=');
        params[k] = decodeURIComponent(v || '');
    });
    return params;
}

function renderList() {
    const params = getListParams();
    currentKeyword = params.keyword || '';
    currentFilters = {
        area: params.area || '',
        biz: params.biz || '',
        metro: params.metro || '',
        metroStation: params.metroStation || '',
        price: params.price || '',
        room: params.room || '',
        sort: params.sort || ''
    };

    initFilterDropdowns();
    applyFilters();
}

function initFilterDropdowns() {
    ['area', 'biz', 'metro', 'price', 'room', 'sort'].forEach(type => {
        const el = document.getElementById('filter' + type.charAt(0).toUpperCase() + type.slice(1));
        if (!el) return;
        // 移除旧下拉
        const old = el.querySelector('.lp-dropdown');
        if (old) old.remove();

        // 创建下拉
        const dropdown = document.createElement('div');
        dropdown.className = 'lp-dropdown';
        dropdown.id = 'dropdown_' + type;

        // 地铁特殊处理：二级菜单
        if (type === 'metro') {
            dropdown.innerHTML = renderMetroDropdown();
        } else {
            dropdown.innerHTML = filterOptions[type].map(opt =>
                `<div class="lp-dropdown-item ${currentFilters[type] === opt.value ? 'active' : ''}"
                      onclick="selectFilter('${type}', '${opt.value}', '${opt.label}')">${opt.label}</div>`
            ).join('');
        }
        el.appendChild(dropdown);

        // 点击切换
        el.addEventListener('click', (e) => {
            e.stopPropagation();
            if (activeDropdown && activeDropdown !== type) {
                document.getElementById('dropdown_' + activeDropdown)?.classList.remove('show');
            }
            dropdown.classList.toggle('show');
            activeDropdown = dropdown.classList.contains('show') ? type : null;
        });

        // 高亮已选
        if (currentFilters[type] || (type === 'metro' && currentFilters.metroStation)) {
            el.classList.add('active');
            if (type === 'metro' && currentFilters.metroStation) {
                el.querySelector('span:first-child').textContent = currentFilters.metroStation.replace('站', '');
            } else {
                const opt = filterOptions[type].find(o => o.value === currentFilters[type]);
                el.querySelector('span:first-child').textContent = opt ? opt.label : filterOptions[type][0].label;
            }
        } else {
            el.classList.remove('active');
        }
    });

    // 点击外部关闭
    document.addEventListener('click', () => {
        document.querySelectorAll('.lp-dropdown').forEach(d => d.classList.remove('show'));
        activeDropdown = null;
    });
}

function renderMetroDropdown() {
    let html = `<div class="lp-dropdown-item ${!currentFilters.metro ? 'active' : ''}"
                  onclick="selectFilter('metro', '', '不限')">不限</div>`;
    filterOptions.metro.forEach(line => {
        if (!line.children) {
            html += `<div class="lp-dropdown-item ${currentFilters.metro === line.value ? 'active' : ''}"
                      onclick="selectFilter('metro', '${line.value}', '${line.label}')">${line.label}</div>`;
        } else {
            html += `<div class="lp-metro-line">
                <div class="lp-metro-line-head" onclick="toggleMetroLine('${line.value}')">
                    <span>${line.label}</span><span class="lp-metro-arrow">›</span>
                </div>
                <div class="lp-metro-stations" id="metroStations_${line.value.replace(/号线/,'')}" style="display:none;">
                    ${line.children.map(station =>
                        `<div class="lp-dropdown-item lp-station ${currentFilters.metroStation === station.value ? 'active' : ''}"
                              onclick="selectMetroStation('${line.value}', '${station.value}', '${station.label}')">${station.label}</div>`
                    ).join('')}
                </div>
            </div>`;
        }
    });
    return html;
}

function toggleMetroLine(lineValue) {
    const id = 'metroStations_' + lineValue.replace(/号线/, '');
    const el = document.getElementById(id);
    if (el) el.style.display = el.style.display === 'none' ? 'block' : 'none';
}

function selectMetroStation(line, station, label) {
    currentFilters.metro = line;
    currentFilters.metroStation = station;
    document.querySelectorAll('.lp-dropdown').forEach(d => d.classList.remove('show'));
    activeDropdown = null;
    updateListURL();
    applyFilters();
}

function selectFilter(type, value, label) {
    if (type === 'metro') {
        currentFilters.metro = value;
        currentFilters.metroStation = '';
    } else {
        currentFilters[type] = value;
    }
    document.querySelectorAll('.lp-dropdown').forEach(d => d.classList.remove('show'));
    activeDropdown = null;
    updateListURL();
    applyFilters();
}

function removeFilter(type) {
    if (type === 'metroStation') {
        currentFilters.metro = '';
        currentFilters.metroStation = '';
    } else {
        currentFilters[type] = '';
    }
    updateListURL();
    applyFilters();
    initFilterDropdowns();
}

function updateListURL() {
    const params = new URLSearchParams();
    if (currentKeyword) params.set('keyword', currentKeyword);
    ['area', 'biz', 'metro', 'metroStation', 'price', 'room', 'sort'].forEach(t => {
        if (currentFilters[t]) params.set(t, currentFilters[t]);
    });
    const qs = params.toString();
    history.replaceState(null, '', '#/list' + (qs ? '?' + qs : ''));
}

function applyFilters() {
    let results = [...houseData];

    // 关键词搜索
    if (currentKeyword) {
        const kw = currentKeyword.toLowerCase();
        results = results.filter(h =>
            h.title.toLowerCase().includes(kw) ||
            h.location.toLowerCase().includes(kw) ||
            h.community.toLowerCase().includes(kw) ||
            h.tags.some(t => t.toLowerCase().includes(kw))
        );
    }

    // 区域筛选
    if (currentFilters.area) {
        results = results.filter(h => h.district.includes(currentFilters.area) || h.location.includes(currentFilters.area));
    }

    // 商圈筛选
    if (currentFilters.biz) {
        results = results.filter(h => h.location.includes(currentFilters.biz) || h.community.includes(currentFilters.biz));
    }

    // 地铁筛选
    if (currentFilters.metroStation) {
        results = results.filter(h => h.location.includes(currentFilters.metroStation.replace('站', '')));
    } else if (currentFilters.metro) {
        results = results.filter(h => h.location.includes(currentFilters.metro));
    }

    // 价格筛选
    if (currentFilters.price) {
        const [min, max] = currentFilters.price.split('-').map(Number);
        results = results.filter(h => h.price >= min && h.price <= max);
    }

    // 户型筛选
    if (currentFilters.room) {
        if (currentFilters.room === '合租') {
            results = results.filter(h => h.title.includes('合租') || h.tags.includes('可月付'));
        } else {
            results = results.filter(h => h.room.includes(currentFilters.room));
        }
    }

    // 排序
    if (currentFilters.sort === 'price_asc') results.sort((a, b) => a.price - b.price);
    else if (currentFilters.sort === 'price_desc') results.sort((a, b) => b.price - a.price);
    else if (currentFilters.sort === 'area_desc') results.sort((a, b) => {
        const areaA = parseInt(a.area) || 0, areaB = parseInt(b.area) || 0;
        return areaB - areaA;
    });
    else if (currentFilters.sort === 'time_desc') results.sort((a, b) => b.id - a.id);

    // 渲染筛选标签
    renderFilterTags();

    // 渲染结果
    const listEl = document.getElementById('lpList');
    const emptyEl = document.getElementById('lpEmpty');
    const infoEl = document.getElementById('lpResultInfo');

    if (results.length === 0) {
        listEl.innerHTML = '';
        emptyEl.style.display = '';
        infoEl.textContent = '';
        return;
    }

    emptyEl.style.display = 'none';
    infoEl.textContent = `找到 ${results.length} 套房源${currentKeyword ? ' · "' + currentKeyword + '"' : ''}`;

    listEl.innerHTML = results.map(h => `
        <div class="lp-card" onclick="navigate('/detail/${h.id}')">
            <div class="lp-card-img"><img src="${h.image}" alt="${h.title}"></div>
            <div class="lp-card-info">
                <h4>${h.title}</h4>
                <p class="lp-card-desc">${h.location} | ${h.area} · ${h.direction}</p>
                <div class="lp-card-tags">${h.tags.map(t => `<span>${t}</span>`).join('')}</div>
                <div class="lp-card-bottom">
                    <span class="lp-card-price">¥${h.price}<small>/月</small></span>
                    ${getCouponsForHouse(h.id)[0] ? `<span class="lp-card-promo">${getCouponsForHouse(h.id)[0].discount}</span>` : (h.promo ? `<span class="lp-card-promo">${h.promo}</span>` : '')}
                </div>
            </div>
        </div>
    `).join('');
}

function renderFilterTags() {
    const container = document.getElementById('lpFilterTags');
    const tags = [];
    const nameMap = { area: '区域', biz: '商圈', metroStation: '地铁', price: '价格', room: '户型', sort: '排序' };

    ['area', 'biz', 'metroStation', 'price', 'room', 'sort'].forEach(type => {
        if (!currentFilters[type]) return;
        let label = currentFilters[type];
        // 特殊处理地铁站显示
        if (type === 'metroStation') {
            label = currentFilters.metroStation.replace('站', '');
        }
        tags.push(`<span class="lp-filter-tag" onclick="removeFilter('${type}')">
            ${nameMap[type]}：${label}
            <span class="remove">✕</span>
        </span>`);
    });

    if (tags.length === 0) {
        container.style.display = 'none';
    } else {
        container.style.display = 'flex';
        container.innerHTML = tags.join('');
    }
}

// ============================================================
// 产品入驻申请页逻辑
// ============================================================
function initSettlePage() {
    // 单选标签组交互
    document.querySelectorAll('.form-radio-group').forEach(group => {
        group.querySelectorAll('.form-radio').forEach(radio => {
            radio.addEventListener('click', function() {
                this.parentElement.querySelectorAll('.form-radio').forEach(r => r.classList.remove('active'));
                this.classList.add('active');
            });
        });
    });

    // 提交按钮
    const submitBtn = document.getElementById('settleSubmitBtn');
    if (submitBtn) {
        // 移除旧监听器（防止重复绑定）
        submitBtn.replaceWith(submitBtn.cloneNode(true));
        document.getElementById('settleSubmitBtn').addEventListener('click', handleSettleSubmit);
    }
}

function handleSettleSubmit() {
    const name = document.getElementById('settleName').value.trim();
    const phone = document.getElementById('settlePhone').value.trim();
    const city = document.getElementById('settleCity').value.trim();
    const company = document.getElementById('settleCompany').value.trim();
    const agreed = document.getElementById('settleAgree').checked;

    // 表单验证
    if (!name) { showToast('请输入联系人姓名'); return; }
    if (!phone || !/^1\d{10}$/.test(phone)) { showToast('请输入正确的手机号码'); return; }
    if (!company) { showToast('请输入公寓/品牌名称'); return; }
    if (!city) { showToast('请输入房源所在城市'); return; }
    if (!agreed) { showToast('请先同意入驻协议和隐私政策'); return; }

    // 收集表单数据
    const formData = {
        name,
        phone,
        company,
        city,
        remark: document.getElementById('settleRemark').value.trim(),
        submitTime: new Date().toISOString()
    };

    // 模拟提交（实际接入后调用API）
    // api('POST', '/settle/apply', formData).then(res => { ... });
    console.log('[入驻申请]', formData);

    // 提交成功反馈
    const btn = document.getElementById('settleSubmitBtn');
    btn.textContent = '提交中...';
    btn.style.opacity = '0.6';
    btn.style.pointerEvents = 'none';

    setTimeout(() => {
        showToast('入驻申请提交成功，我们将尽快与您联系');
        btn.textContent = '已提交';
        btn.style.background = '#27ae60';

        // 2秒后返回上一页
        setTimeout(() => {
            btn.textContent = '提交入驻申请';
            btn.style.background = '';
            btn.style.opacity = '';
            btn.style.pointerEvents = '';
            history.back();
        }, 2000);
    }, 1500);
}
