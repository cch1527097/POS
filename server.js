require('dotenv').config(); // 載入 .env 環境變數
const express = require('express');
const path = require('path');
const fs = require('fs');
const ExcelJS = require('exceljs');
const { Pool } = require('pg');

const app = express();
const PORT = process.env.PORT || 3000;

// 允許跨網域存取 (CORS) 處理 - 支援 Cloudflare Pages 前端呼叫
app.use((req, res, next) => {
    res.header('Access-Control-Allow-Origin', '*');
    res.header('Access-Control-Allow-Methods', 'GET, POST, PUT, PATCH, DELETE, OPTIONS');
    res.header('Access-Control-Allow-Headers', 'Content-Type, Authorization');
    if (req.method === 'OPTIONS') {
        return res.sendStatus(200);
    }
    next();
});

// 💡 防快取標頭 Middleware：禁止瀏覽器快取 HTML/網頁內容，防登出後按「上一頁」返回舊頁面
app.use((req, res, next) => {
    res.header('Cache-Control', 'no-store, no-cache, must-revalidate, proxy-revalidate');
    res.header('Pragma', 'no-cache');
    res.header('Expires', '0');
    next();
});

app.use(express.json({ limit: '1mb' }));
app.use(express.urlencoded({ extended: true, limit: '1mb' }));
app.use(express.static(path.join(__dirname, 'public')));

// Render 健康檢查探針
app.get('/health', (req, res) => {
    res.status(200).json({ status: 'ok', database: 'Aiven PostgreSQL', timestamp: new Date().toISOString() });
});

// 自動解析並剔除 DATABASE_URL 中的 sslmode 參數（Aiven 連線字串預設帶有 ?sslmode=require）
const rawDbUrl = process.env.DATABASE_URL || '';
let cleanDbUrl = rawDbUrl;

if (rawDbUrl) {
    try {
        const parsedUrl = new URL(rawDbUrl);
        parsedUrl.searchParams.delete('sslmode');
        parsedUrl.searchParams.delete('channel_binding');
        cleanDbUrl = parsedUrl.toString();
    } catch (err) {
        cleanDbUrl = rawDbUrl.replace(/([?&])(sslmode|channel_binding)=[^&]*/g, '');
    }
}

// 判斷是否為本地連線以自動調整 SSL 設定
const isLocalDb = cleanDbUrl && (cleanDbUrl.includes('localhost') || cleanDbUrl.includes('127.0.0.1'));

// 讀取 Aiven CA 憑證（支援環境變數 DB_CA_CERT 或專案根目錄下的 ca.pem）
let aivenCaCert = process.env.DB_CA_CERT ? process.env.DB_CA_CERT.replace(/\\n/g, '\n') : null;
const caFilePath = path.join(__dirname, 'ca.pem');
if (!aivenCaCert && fs.existsSync(caFilePath)) {
    aivenCaCert = fs.readFileSync(caFilePath, 'utf-8');
}

// Aiven PostgreSQL 連線池設定
const pool = new Pool({
    connectionString: cleanDbUrl,
    ssl: isLocalDb ? false : (aivenCaCert ? {
        rejectUnauthorized: true,
        ca: aivenCaCert
    } : {
        rejectUnauthorized: process.env.DB_SSL_REJECT_UNAUTHORIZED === 'true'
    }),
    max: 5, // Aiven 免費版總上限為 20 連線，設為 5 可保留充足餘裕給後台與匯出使用
    idleTimeoutMillis: 30000,
    connectionTimeoutMillis: 10000
});

// 監聽連線池閒置錯誤，避免偶發斷線導致 Node.js 整個崩潰
pool.on('error', (err) => {
    console.error('⚠️ Aiven PostgreSQL 連線池發生非預期錯誤:', err.message);
});

// 預設員工資料
const INITIAL_USER_DB = {
    "4583": "柯惠文", "4860": "呂佳玟", "5018": "施品羽", "5514": "張淑娟",
"5853": "許家綾", "6154": "許庭芬", "6207": "謝佩珊", "6465": "呂盈瑩",
"6492": "陳淑娟", "6513": "李承州", "6745": "謝雯君", "6777": "周雅君",
"6800": "吳修文", "7037": "林佳盈", "7155": "趙曼琦", "7276": "許怡華",
"7410": "黃意喬", "7544": "楊宗憲", "7572": "楊詠貽", "7842": "林珊伊",
"9076": "李如彩", "9844": "許毓芬", "9864": "吳亞亭", "9962": "林京霏",
"10015": "梁怡嵐", "10047": "許博捷", "10069": "許民芳", "10096": "洪宜吟",
"10100": "施盈君", "10199": "陳筱屏", "10371": "蔡宜芳", "10580": "卓佩萱",
"10820": "詹珮琳", "10926": "駱美竹", "11110": "林佳蘭", "11258": "鄭秋燕",
"11400": "陳依汝", "11744": "施名娟", "11770": "楊淑汝", "11772": "黃柔嫚",
"11994": "洪心渝", "12218": "沈佩琪", "12735": "鄭惠珍", "12757": "黃娉娟",
"12996": "鄭雅君", "13118": "梁倍綺", "13228": "宋筱湄", "13266": "梁薾予",
"13742": "林雅筑", "13974": "古芳如", "14253": "李沛珊", "14368": "施佳吟",
"14400": "丁佳慧", "14502": "張雅筑", "14674": "林宜慧", "14778": "施憶宣",
"14854": "林雅婷", "15150": "黃珮瑄", "15440": "施欣玫", "15486": "吳浩廷",
"15582": "潘伊薇", "15774": "傅子薇", "16246": "蔡奕辰", "16294": "梁婧盈",
"16368": "陳琬宜", "16508": "尹語璟", "16661": "陳育倫", "16696": "賴語婕",
"16868": "林雨錚", "16912": "陳佳琳", "16925": "李宜珊", "16948": "施妍溱",
"16984": "梁慧如", "17020": "黃泓耀", "17252": "謝莉葳", "17528": "曾雅琴",
"18445": "李珈豪", "18831": "張熒恩", "601207": "郭勝明", "601471": "陳永育",
"601473": "李羽茹", "TEST": "測試員", "M558": "蕭立偉"
};

// 💡 核心輔助函式：檢查目前是否處於點餐鎖定狀態
async function getLockStatus() {
    try {
        const lockRes = await pool.query("SELECT key, value FROM settings WHERE key IN ('order_lock_time', 'order_lock_date');");
        let lockTime = "";
        let lockDate = "";

        lockRes.rows.forEach(row => {
            if (row.key === 'order_lock_time') lockTime = row.value || "";
            if (row.key === 'order_lock_date') lockDate = row.value || "";
        });

        if (!lockTime && !lockDate) {
            return { isLocked: false, lockDate: "", lockTime: "", lockDisplay: "" };
        }

        const now = new Date();
        const taipeiFormatter = new Intl.DateTimeFormat('zh-TW', {
            timeZone: 'Asia/Taipei',
            year: 'numeric',
            month: '2-digit',
            day: '2-digit',
            hour: '2-digit',
            minute: '2-digit',
            hourCycle: 'h23'
        });
        const parts = taipeiFormatter.formatToParts(now);
        const year = parts.find(p => p.type === 'year').value;
        const month = parts.find(p => p.type === 'month').value;
        const day = parts.find(p => p.type === 'day').value;
        const currentDateStr = `${year}-${month}-${day}`;

        const hourPart = parts.find(p => p.type === 'hour');
        const minutePart = parts.find(p => p.type === 'minute');
        const currentH = hourPart ? Number(hourPart.value) : now.getHours();
        const currentM = minutePart ? Number(minutePart.value) : now.getMinutes();
        const currentTotalMinutes = currentH * 60 + currentM;

        let lockTotalMinutes = 24 * 60;
        if (lockTime && lockTime.includes(':')) {
            const [lockH, lockM] = lockTime.split(':').map(Number);
            lockTotalMinutes = lockH * 60 + lockM;
        }

        let isLocked = false;

        if (lockDate) {
            if (currentDateStr > lockDate) {
                isLocked = true;
            } else if (currentDateStr === lockDate) {
                if (currentTotalMinutes >= lockTotalMinutes) {
                    isLocked = true;
                }
            }
        } else if (lockTime) {
            if (currentTotalMinutes >= lockTotalMinutes) {
                isLocked = true;
            }
        }

        const lockDisplay = (lockDate && lockTime) ? `${lockDate} ${lockTime}` : (lockTime || lockDate);

        return { isLocked, lockDate, lockTime, lockDisplay };
    } catch (err) {
        console.error('判斷鎖定狀態失敗:', err);
        return { isLocked: false, lockDate: "", lockTime: "", lockDisplay: "" };
    }
}

// 💡 核心輔助函式：檢查取消/修改訂單功能是否開放
async function checkIsCancelAllowed() {
    try {
        const checkAllow = await pool.query("SELECT value FROM settings WHERE key = 'allow_order_cancel';");
        if (checkAllow.rows.length > 0 && checkAllow.rows[0].value === 'false') {
            return { allowed: false, message: '管理員已關閉取消與修改訂單功能！' };
        }

        const lockStatus = await getLockStatus();
        if (lockStatus.isLocked) {
            return { 
                allowed: false, 
                message: `⏰ 已過點餐截止時間 (${lockStatus.lockDisplay})，前台已自動鎖定禁止取消與修改訂單！` 
            };
        }

        return { allowed: true, message: '' };
    } catch (err) {
        console.error('檢查取消權限狀態失敗:', err);
        return { allowed: true, message: '' };
    }
}

// 💡 核心輔助函式：智慧比對點餐店家
function findMatchedStore(stores, reqStoreId, reqStoreName, cleanMeal) {
    if (!Array.isArray(stores) || stores.length === 0) return null;

    if (reqStoreId) {
        const found = stores.find(s => s && s.id === reqStoreId);
        if (found) return found;
    }

    const normalizeText = (str) => (str || '').replace(/滷/g, '魯').replace(/\s+/g, '').trim();

    const rawReqName = normalizeText(reqStoreName);
    const rawMeal = normalizeText(cleanMeal);
    const combinedText = `${rawReqName}${rawMeal}`.trim();
    if (!combinedText) return null;

    for (const store of stores) {
        if (!store || !store.name) continue;
        const cleanName = normalizeText(store.name.replace(/\s*\([^)]*\)/g, ''));
        if (!cleanName) continue;

        if (rawReqName && (rawReqName.includes(cleanName) || cleanName.includes(rawReqName))) {
            return store;
        }
        if (rawMeal.includes(cleanName)) {
            return store;
        }
    }

    const getBrandName = (str) => normalizeText(str)
        .replace(/(牛排|專賣|鍋|館|店|小吃|便當|快餐|餐盒|傳統|料理|食事處|排餐|飲料|茶飲|食堂|丼飯|麵館|炒飯|煲仔飯|滷味|魯味|\s)/g, '')
        .trim();

    for (const store of stores) {
        if (!store || !store.name) continue;
        const cleanName = store.name.replace(/\s*\([^)]*\)/g, '').trim();
        const brand = getBrandName(cleanName);

        if (brand.length >= 2 && combinedText.includes(brand)) {
            return store;
        }
    }

    return null;
}

// 💡 核心輔助函式：判斷訂單是否屬於「喝涼涼」飲品類（與前端規則同步）
function isDrinkOrderRecord(order, matchedStore) {
    if (matchedStore && matchedStore.category) {
        return matchedStore.category === '喝涼涼';
    }

    const mealStr = (order.meal || '').toLowerCase();
    const foodExceptions = [
        '老聃飲食', '沙茶', '茶碗蒸', '烏龍麵', '竑食泰式拌飯', '一鳴', '五路鍋聖',
        '江滬湯包', '食光飯糰', '秋本家', '得利牛排', '名家大餛飩', '小宸義大利麵',
        '阿香師油飯', '熱浪小島', '小妞魯味', '李王麻辣專賣', '美味牛排', '麵匡匡',
        '統元豆花', '偶鵝嚐嚐鵝肉專賣店'
    ];
    if (foodExceptions.some(ex => mealStr.includes(ex))) return false;

    const drinkKeywords = [
        '50嵐', 'tea top', '得正', '尚淳草本茶', '烏弄', '奶茶', '綠茶', '紅茶',
        '青茶', '烏龍', '飲品', '李記', '可不可熟成紅茶', '鹿兒角', '八曜和茶',
        '一沐日', '粉圓伯', '旅人阿宏', '茗沏', '迷客夏', '青山', '有茶',
        '吳家紅茶冰', '先喝道', '麻古茶坊', '樂法', '春耕', '李珍心綠豆沙專門店'
    ];
    return drinkKeywords.some(kw => mealStr.includes(kw));
}

// 同步寫入 public/orders.json（安全包覆機制）
async function syncOrdersJsonFile() {
    try {
        const publicDir = path.join(__dirname, 'public');
        if (!fs.existsSync(publicDir)) {
            await fs.promises.mkdir(publicDir, { recursive: true });
        }

        const result = await pool.query(`
            SELECT 
                o.order_id AS "orderId", 
                o.card_id AS "cardId", 
                o.name, 
                o.meal, 
                o.spicy, 
                o.note, 
                o.total, 
                o.timestamp,
                o.group_id AS "groupId",
                COALESCE(o.is_paid, false) AS "isPaid",
                COALESCE(u.department, '未劃分') AS "department"
            FROM orders o
            LEFT JOIN users u ON o.card_id = u.card_id
            ORDER BY o.order_id DESC;
        `);

        const formattedRows = result.rows.map(row => ({
            ...row,
            orderId: Number(row.orderId) || row.orderId,
            total: Number(row.total) || 0
        }));

        const jsonPath = path.join(publicDir, 'orders.json');
        await fs.promises.writeFile(jsonPath, JSON.stringify(formattedRows, null, 2), 'utf-8');
    } catch (err) {
        console.warn('⚠️ 警告：同步 orders.json 失敗:', err.message);
    }
}

function generateSafeOrderId() {
    const timestamp = Date.now();
    const randomSuffix = Math.floor(Math.random() * 900) + 100;
    return Number(`${timestamp}${randomSuffix}`);
}

// 初始化 Aiven PostgreSQL 資料庫
async function initDatabase() {
    try {
        if (!cleanDbUrl) {
            throw new Error('環境變數 DATABASE_URL 未設定，請填入 Aiven PostgreSQL 連線字串！');
        }

        // 驗證 Aiven 連線是否暢通
        await pool.query('SELECT 1;');

        await pool.query(`
            CREATE TABLE IF NOT EXISTS orders (
                id SERIAL PRIMARY KEY,
                order_id BIGINT UNIQUE NOT NULL,
                card_id VARCHAR(50) NOT NULL,
                name VARCHAR(100) NOT NULL,
                meal TEXT NOT NULL,
                spicy VARCHAR(50),
                note TEXT,
                total NUMERIC(10, 2),
                timestamp VARCHAR(100),
                group_id VARCHAR(100),
                is_paid BOOLEAN DEFAULT FALSE,
                created_at TIMESTAMP WITH TIME ZONE DEFAULT CURRENT_TIMESTAMP
            );
        `);

        await pool.query(`ALTER TABLE orders ADD COLUMN IF NOT EXISTS is_paid BOOLEAN DEFAULT FALSE;`);
        await pool.query(`ALTER TABLE orders ADD COLUMN IF NOT EXISTS group_id VARCHAR(100);`);

        await pool.query(`
            CREATE TABLE IF NOT EXISTS groups (
                id SERIAL PRIMARY KEY,
                group_id VARCHAR(100) UNIQUE NOT NULL,
                card_id VARCHAR(50) NOT NULL,
                created_at TIMESTAMP WITH TIME ZONE DEFAULT CURRENT_TIMESTAMP
            );
        `);

        await pool.query(`
            CREATE TABLE IF NOT EXISTS users (
                card_id VARCHAR(50) PRIMARY KEY,
                name VARCHAR(100) NOT NULL,
                is_paid BOOLEAN DEFAULT FALSE,
                department VARCHAR(100) DEFAULT '未劃分'
            );
        `);

        await pool.query(`
            CREATE TABLE IF NOT EXISTS settings (
                key VARCHAR(50) PRIMARY KEY,
                value TEXT NOT NULL
            );
        `);

        await pool.query(`
            INSERT INTO settings (key, value)
            VALUES ('order_lock_time', '10:30')
            ON CONFLICT (key) DO NOTHING;
        `);

        await pool.query(`
            INSERT INTO settings (key, value)
            VALUES ('order_lock_date', '')
            ON CONFLICT (key) DO NOTHING;
        `);

        await pool.query(`
            INSERT INTO settings (key, value)
            VALUES ('active_store', '老聃飲食')
            ON CONFLICT (key) DO NOTHING;
        `);

        await pool.query(`
            INSERT INTO settings (key, value)
            VALUES ('allow_order_cancel', 'true')
            ON CONFLICT (key) DO NOTHING;
        `);

        const DEFAULT_STORES = [
            { id: 'store_1', name: '八方雲集', category: '美味餐點', isOpen: true },
            { id: 'store_2', name: '飯大廚', category: '美味餐點', isOpen: false },
            { id: 'store_3', name: '鼎森泰式料理', category: '美味餐點', isOpen: false },
            { id: 'store_4', name: '榮郁香廣式燒臘', category: '美味餐點', isOpen: false },
            { id: 'store_5', name: '顏舍關東煮', category: '美味餐點', isOpen: true },
            { id: 'store_6', name: '羹香鴨肉羹', category: '美味餐點', isOpen: false },
            { id: 'store_7', name: '徊香麵線糊', category: '美味餐點', isOpen: false },
            { id: 'store_8', name: '四海遊龍', category: '美味餐點', isOpen: false },
            { id: 'store_9', name: '北斗賓肉圓', category: '美味餐點', isOpen: true },
            { id: 'store_10', name: '老聃飲食', category: '美味餐點', isOpen: false },
            { id: 'store_11', name: '八廚職人弁当', category: '美味餐點', isOpen: false },
            { id: 'store_12', name: '嵐 爌肉・豬腳飯', category: '美味餐點', isOpen: true },
            { id: 'store_13', name: '旺春豐傳統小吃', category: '美味餐點', isOpen: false },
            { id: 'store_14', name: '咕雞鹽水雞', category: '美味餐點', isOpen: false },
            { id: 'store_15', name: '家灶傳統爌肉豬腳專賣', category: '美味餐點', isOpen: false },
            { id: 'store_16', name: '丼滋丼滋', category: '美味餐點', isOpen: true },
            { id: 'store_17', name: '老蕭土魠魚羹麵館', category: '美味餐點', isOpen: false },
            { id: 'store_18', name: '小松丼丼食事處', category: '美味餐點', isOpen: false },
            { id: 'store_19', name: '滿座燒肉丼飯屋', category: '美味餐點', isOpen: false },
            { id: 'store_20', name: '陳家祖傳', category: '美味餐點', isOpen: true },
            { id: 'store_21', name: '八鮮雲吞', category: '美味餐點', isOpen: false },
            { id: 'store_22', name: '明美快餐', category: '美味餐點', isOpen: false },
            { id: 'store_23', name: '森晴餐盒製所', category: '美味餐點', isOpen: false },
            { id: 'store_24', name: '廈門沙茶麵', category: '美味餐點', isOpen: true },
            { id: 'store_25', name: '員湘園', category: '美味餐點', isOpen: false },
            { id: 'store_26', name: '志氣雞飯', category: '美味餐點', isOpen: false },
            { id: 'store_27', name: '竑食泰式拌飯', category: '美味餐點', isOpen: true },
            { id: 'store_28', name: '50嵐', category: '喝涼涼', isOpen: false },
            { id: 'store_29', name: 'TEA TOP', category: '喝涼涼', isOpen: false },
            { id: 'store_30', name: '得正', category: '喝涼涼', isOpen: false },
            { id: 'store_31', name: '尚淳草本茶', category: '喝涼涼', isOpen: false },
            { id: 'store_32', name: '烏弄', category: '喝涼涼', isOpen: false },
            { id: 'store_33', name: '可不可熟成紅茶', category: '喝涼涼', isOpen: false },
            { id: 'store_34', name: '鹿兒角', category: '喝涼涼', isOpen: false },
            { id: 'store_35', name: '八曜和茶', category: '喝涼涼', isOpen: false },
            { id: 'store_36', name: '一沐日', category: '喝涼涼', isOpen: false },
            { id: 'store_37', name: '粉圓伯', category: '喝涼涼', isOpen: false },
            { id: 'store_38', name: '先喝道', category: '喝涼涼', isOpen: false },
            { id: 'store_39', name: '李珍心綠豆沙專門店', category: '喝涼涼', isOpen: false },
            { id: 'store_40', name: '吳家紅茶冰', category: '喝涼涼', isOpen: false },
            { id: 'store_41', name: '有茶', category: '喝涼涼', isOpen: false },
            { id: 'store_42', name: '青山', category: '喝涼涼', isOpen: false },
            { id: 'store_43', name: '迷客夏', category: '喝涼涼', isOpen: false },
            { id: 'store_44', name: '茗沏', category: '喝涼涼', isOpen: false },
            { id: 'store_45', name: '李記紅茶冰', category: '喝涼涼', isOpen: false },
            { id: 'store_46', name: '旅人阿宏', category: '喝涼涼', isOpen: false },
            { id: 'store_47', name: '麻古茶坊', category: '喝涼涼', isOpen: false },
            { id: 'store_48', name: '茶湯會', category: '喝涼涼', isOpen: false },
            { id: 'store_49', name: '樂法', category: '喝涼涼', isOpen: false },
            { id: 'store_50', name: '一鳴', category: '美味餐點', isOpen: false },
            { id: 'store_51', name: '五路鍋聖', category: '美味餐點', isOpen: false },
            { id: 'store_52', name: '秈鋤料理廚房', category: '美味餐點', isOpen: false },
            { id: 'store_53', name: '江滬上海小籠湯包', category: '美味餐點', isOpen: false },
            { id: 'store_54', name: '食光飯糰', category: '美味餐點', isOpen: false },
            { id: 'store_55', name: '春耕', category: '喝涼涼', isOpen: false },
            { id: 'store_56', name: '秋本家', category: '美味餐點', isOpen: false },
            { id: 'store_57', name: '名家大餛飩', category: '美味餐點', isOpen: false },
            { id: 'store_58', name: '小宸義大利麵', category: '美味餐點', isOpen: false },
            { id: 'store_59', name: '阿香師油飯', category: '美味餐點', isOpen: false },
            { id: 'store_60', name: '熱浪小島', category: '美味餐點', isOpen: false },
            { id: 'store_61', name: '小妞魯味', category: '美味餐點', isOpen: false },
            { id: 'store_62', name: '得利牛排', category: '美味餐點', isOpen: false },
            { id: 'store_63', name: '李王麻辣專賣', category: '美味餐點', isOpen: false },
            { id: 'store_64', name: '麵匡匡', category: '美味餐點', isOpen: false },
            { id: 'store_65', name: '統元豆花', category: '喝涼涼', isOpen: false },
            { id: 'store_66', name: '偶鵝嚐嚐鵝肉專賣店', category: '美味餐點', isOpen: false },
            { id: 'store_67', name: '米米煎', category: '美味餐點', isOpen: false },
            { id: 'store_68', name: '美川越南', category: '美味餐點', isOpen: false },
            { id: 'store_69', name: '紘鐵板燒', category: '美味餐點', isOpen: false },
            { id: 'store_70', name: '阿龍排骨便當', category: '美味餐點', isOpen: false },
            { id: 'store_71', name: '和可咖喱', category: '美味餐點', isOpen: false },
            { id: 'store_72', name: '龍藥膳排骨', category: '美味餐點', isOpen: false }
        ];

        const currentStoreRes = await pool.query("SELECT value FROM settings WHERE key = 'store_list';");
        if (currentStoreRes.rows.length === 0) {
            await pool.query(`
                INSERT INTO settings (key, value)
                VALUES ('store_list', $1);
            `, [JSON.stringify(DEFAULT_STORES)]);
        } else {
            try {
                let existingStores = JSON.parse(currentStoreRes.rows[0].value) || [];
                if (!Array.isArray(existingStores)) existingStores = [];
                
                const existingIds = new Set(existingStores.map(s => s && s.id).filter(Boolean));
                const missingDefaults = DEFAULT_STORES.filter(def => !existingIds.has(def.id));
                const syncedStores = [...existingStores, ...missingDefaults];

                await pool.query(`
                    INSERT INTO settings (key, value)
                    VALUES ('store_list', $1)
                    ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value;
                `, [JSON.stringify(syncedStores)]);
            } catch (e) {
                console.error('解析現有店家清單失敗，重新寫入預設店家:', e);
                await pool.query(`
                    INSERT INTO settings (key, value)
                    VALUES ('store_list', $1)
                    ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value;
                `, [JSON.stringify(DEFAULT_STORES)]);
            }
        }

        await pool.query(`
            ALTER TABLE users ADD COLUMN IF NOT EXISTS is_paid BOOLEAN DEFAULT FALSE;
            ALTER TABLE users ADD COLUMN IF NOT EXISTS department VARCHAR(100) DEFAULT '未劃分';
        `);

        const userCheck = await pool.query('SELECT COUNT(*) FROM users;');
        if (parseInt(userCheck.rows[0].count, 10) === 0) {
            console.log('[系統提示] 正在初始化預設員工名單至 Aiven PostgreSQL...');
            const cardIds = Object.keys(INITIAL_USER_DB);
            const names = Object.values(INITIAL_USER_DB);

            await pool.query(`
                INSERT INTO users (card_id, name, is_paid, department)
                SELECT * FROM UNNEST($1::text[], $2::text[]) AS t(card_id, name)
                CROSS JOIN (SELECT false AS is_paid, '未劃分' AS department) d
                ON CONFLICT (card_id) DO NOTHING;
            `, [cardIds, names]);
        }

        console.log(`[系統提示] Aiven PostgreSQL 資料表與員工資料檢查完成！`);
        await syncOrdersJsonFile();
    } catch (err) {
        console.error(`❌ 初始化 Aiven PostgreSQL 資料庫失敗：`, err.message);
        throw err;
    }
}

// ------------------ API 路由定義 ------------------

const handleGetOrders = async (req, res) => {
    try {
        const { cardId, all } = req.query;
        let queryStr = `
            SELECT 
                o.order_id AS "orderId", 
                o.card_id AS "cardId", 
                o.name, 
                o.meal, 
                o.spicy, 
                o.note, 
                o.total, 
                o.timestamp,
                o.group_id AS "groupId",
                COALESCE(o.is_paid, false) AS "isPaid",
                COALESCE(u.department, '未劃分') AS "department"
            FROM orders o
            LEFT JOIN users u ON o.card_id = u.card_id
        `;
        const queryParams = [];

        if (cardId && all !== 'true') {
            queryStr += ` WHERE o.card_id = $1`;
            queryParams.push(String(cardId).trim());
        }

        queryStr += ` ORDER BY o.order_id DESC;`;

        const result = await pool.query(queryStr, queryParams);

        const formattedRows = result.rows.map(row => ({
            ...row,
            orderId: Number(row.orderId) || row.orderId,
            total: Number(row.total) || 0
        }));

        res.json(formattedRows);
    } catch (err) {
        console.error('獲取訂單失敗:', err.message);
        res.status(500).json({ success: false, message: '無法取得訂單資料' });
    }
};

app.get('/api/orders', handleGetOrders);
app.get('/api/order', handleGetOrders);

app.post('/api/groups', async (req, res) => {
    try {
        const { groupId, cardId } = req.body;
        const cleanGroupId = groupId ? String(groupId).trim().slice(0, 100) : '';
        const cleanCardId = cardId ? String(cardId).trim().slice(0, 50) : '';

        if (!cleanGroupId || !cleanCardId) {
            return res.status(400).json({ success: false, message: '缺少揪團編號或卡號參數！' });
        }

        await pool.query(`
            INSERT INTO groups (group_id, card_id)
            VALUES ($1, $2)
            ON CONFLICT (group_id) DO UPDATE SET card_id = EXCLUDED.card_id;
        `, [cleanGroupId, cleanCardId]);

        res.json({ success: true, message: '揪團發起人登記成功！' });
    } catch (err) {
        console.error('儲存揪團資料失敗:', err);
        res.status(500).json({ success: false, message: '伺服器寫入揪團發生錯誤。' });
    }
});

app.post('/api/orders/cancel', async (req, res) => {
    try {
        const cancelCheck = await checkIsCancelAllowed();
        if (!cancelCheck.allowed) {
            return res.status(403).json({ success: false, message: cancelCheck.message });
        }
        
        const { cardId, orderId, timestamp } = req.body;
        const cleanCardId = cardId ? String(cardId).trim().slice(0, 50) : '';
        const cleanOrderId = orderId ? String(orderId).trim().slice(0, 50) : '';
        const cleanTimestamp = timestamp ? String(timestamp).trim().slice(0, 100) : '';

        if (!cleanCardId) {
            return res.status(400).json({ success: false, message: '缺少員工卡號參數！' });
        }

        if (!cleanOrderId && !cleanTimestamp) {
            return res.status(400).json({ success: false, message: '缺少訂單編號或時間戳記！' });
        }

        let result;
        if (cleanOrderId) {
            result = await pool.query(
                'DELETE FROM orders WHERE order_id = $1 AND card_id = $2 RETURNING *;',
                [cleanOrderId, cleanCardId]
            );
        } else if (cleanTimestamp) {
            result = await pool.query(
                'DELETE FROM orders WHERE card_id = $1 AND timestamp = $2 RETURNING *;',
                [cleanCardId, cleanTimestamp]
            );
        }

        if (!result || result.rowCount === 0) {
            return res.status(404).json({ success: false, message: '找不到對應訂單，或該訂單無權限刪除！' });
        }

        syncOrdersJsonFile().catch(() => {});
        res.json({ success: true, message: '訂單已成功取消並刪除！' });
    } catch (error) {
        console.error('後端取消訂單失敗:', error);
        res.status(500).json({ success: false, message: '伺服器取消訂單發生錯誤。' });
    }
});

app.get('/api/allow-cancel', async (req, res) => {
    try {
        const cancelCheck = await checkIsCancelAllowed();
        const allowCancel = cancelCheck.allowed;
        
        res.json({ 
            success: true, 
            allowCancel: allowCancel,
            allow_cancel: allowCancel,
            allowOrderCancel: allowCancel,
            allow_order_cancel: allowCancel,
            data: { allowCancel, allow_cancel: allowCancel, allowOrderCancel: allowCancel, allow_order_cancel: allowCancel }
        });
    } catch (err) {
        console.error('讀取取消訂單開關失敗:', err.message);
        res.status(500).json({ success: false, allowCancel: false, allow_cancel: false });
    }
});

const handleAllowCancelUpdate = async (req, res) => {
    const rawVal = req.body.allowCancel ?? req.body.allow_cancel ?? req.body.allow_order_cancel ?? req.body.allowOrderCancel ?? req.body.enabled ?? req.body.allow ?? req.body.status ?? req.body.value;
    const valStr = (rawVal === true || rawVal === 'true' || rawVal === 1 || rawVal === '1') ? 'true' : 'false';

    try {
        await pool.query(`
            INSERT INTO settings (key, value) 
            VALUES ('allow_order_cancel', $1)
            ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value;
        `, [valStr]);

        const cancelCheck = await checkIsCancelAllowed();
        const isAllowed = cancelCheck.allowed;

        return res.json({ 
            success: true, 
            message: isAllowed ? '已成功【開放】前台取消與修改訂單功能！' : '已設定變更（若已過點餐截止時間將自動維持鎖定）！',
            allowCancel: isAllowed,
            allow_cancel: isAllowed
        });
    } catch (err) {
        console.error('更新取消訂單開關失敗:', err.message);
        res.status(500).json({ success: false, message: '設定取消訂單開關失敗' });
    }
};

app.post('/api/allow-cancel', handleAllowCancelUpdate);
app.put('/api/allow-cancel', handleAllowCancelUpdate);

app.get('/api/cutoff-time', async (req, res) => {
    try {
        const lockStatus = await getLockStatus();
        res.json({ 
            success: true, 
            cutoffTime: lockStatus.lockTime, 
            time: lockStatus.lockTime, 
            lockTime: lockStatus.lockTime,
            lockDate: lockStatus.lockDate
        });
    } catch (err) {
        console.error('讀取截止時間失敗:', err.message);
        res.status(500).json({ success: false, message: '無法取得截止時間' });
    }
});

app.post('/api/cutoff-time', async (req, res) => {
    const { cutoffTime, lockTime, time, lockDate } = req.body;
    const newTime = (cutoffTime || lockTime || time || "").trim().slice(0, 10);
    const newDate = (lockDate !== undefined) ? String(lockDate).trim().slice(0, 20) : null;

    if (!newTime && newDate === null) {
        return res.status(400).json({ success: false, message: '請選擇有效的截止時間！' });
    }

    try {
        if (newTime) {
            await pool.query(`
                INSERT INTO settings (key, value) 
                VALUES ('order_lock_time', $1)
                ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value;
            `, [newTime]);
        }

        if (newDate !== null) {
            await pool.query(`
                INSERT INTO settings (key, value) 
                VALUES ('order_lock_date', $1)
                ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value;
            `, [newDate]);
        }

        const displayStr = newDate ? `${newDate} ${newTime}` : newTime;

        return res.json({ 
            success: true, 
            message: `已成功將點餐截止時間設定為 ${displayStr}`,
            cutoffTime: newTime,
            lockTime: newTime,
            lockDate: newDate ?? ''
        });
    } catch (err) {
        console.error('更新截止時間失敗:', err.message);
        res.status(500).json({ success: false, message: '設定截止時間失敗' });
    }
});

app.get('/api/settings', async (req, res) => {
    try {
        const result = await pool.query('SELECT key, value FROM settings;');
        const settingsMap = {};
        result.rows.forEach(row => {
            settingsMap[row.key] = row.value;
        });

        const cancelCheck = await checkIsCancelAllowed();
        const allowCancel = cancelCheck.allowed;
        const lockTimeVal = settingsMap['order_lock_time'] || '10:30';
        const lockDateVal = settingsMap['order_lock_date'] || '';

        res.json({
            success: true,
            allow_order_cancel: allowCancel,
            allowCancel: allowCancel,
            allowOrderCancel: allowCancel,
            allow_cancel: allowCancel,
            order_lock_time: lockTimeVal,
            order_lock_date: lockDateVal,
            cutoffTime: lockTimeVal,
            lockDate: lockDateVal,
            active_store: settingsMap['active_store'] || '',
            settings: settingsMap,
            data: settingsMap
        });
    } catch (err) {
        console.error('讀取 settings 失敗:', err.message);
        res.status(500).json({ success: false, message: '無法取得系統設定' });
    }
});

const handleSettingsUpdate = async (req, res) => {
    try {
        const body = req.body || {};
        const rawCancel = body.allowCancel ?? body.allow_cancel ?? body.allow_order_cancel ?? body.allowOrderCancel;
        
        if (rawCancel !== undefined) {
            const valStr = (rawCancel === true || rawCancel === 'true' || rawCancel === 1 || rawCancel === '1') ? 'true' : 'false';
            await pool.query(`
                INSERT INTO settings (key, value) 
                VALUES ('allow_order_cancel', $1)
                ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value;
            `, [valStr]);
        }

        if (body.lockTime !== undefined || body.order_lock_time !== undefined || body.cutoffTime !== undefined) {
            const lockTimeVal = body.lockTime ?? body.order_lock_time ?? body.cutoffTime;
            await pool.query(`
                INSERT INTO settings (key, value) 
                VALUES ('order_lock_time', $1)
                ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value;
            `, [String(lockTimeVal)]);
        }

        if (body.lockDate !== undefined || body.order_lock_date !== undefined) {
            const lockDateVal = body.lockDate ?? body.order_lock_date;
            await pool.query(`
                INSERT INTO settings (key, value) 
                VALUES ('order_lock_date', $1)
                ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value;
            `, [String(lockDateVal)]);
        }

        res.json({ success: true, message: '系統設定已成功更新！' });
    } catch (err) {
        console.error('更新 settings 失敗:', err.message);
        res.status(500).json({ success: false, message: '更新設定失敗' });
    }
};

app.post('/api/settings', handleSettingsUpdate);
app.put('/api/settings', handleSettingsUpdate);

app.get('/api/lock-time', async (req, res) => {
    try {
        const lockStatus = await getLockStatus();
        res.json({ 
            success: true, 
            lockTime: lockStatus.lockTime, 
            cutoffTime: lockStatus.lockTime,
            lockDate: lockStatus.lockDate
        });
    } catch (err) {
        console.error('讀取鎖定時間失敗:', err.message);
        res.status(500).json({ success: false, message: '無法取得鎖定時間' });
    }
});

app.post('/api/lock-time', async (req, res) => {
    const { lockTime, cutoffTime, lockDate } = req.body;
    const targetTime = lockTime || cutoffTime;
    const newLockTime = targetTime ? String(targetTime).trim().slice(0, 10) : "";
    const newLockDate = (lockDate !== undefined) ? String(lockDate).trim().slice(0, 20) : null;

    if (!newLockTime && newLockDate === null) {
        return res.status(400).json({ 
            success: false, 
            message: '請提供有效的截止時間！' 
        });
    }

    try {
        if (newLockTime) {
            await pool.query(`
                INSERT INTO settings (key, value) 
                VALUES ('order_lock_time', $1)
                ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value;
            `, [newLockTime]);
        }

        if (newLockDate !== null) {
            await pool.query(`
                INSERT INTO settings (key, value) 
                VALUES ('order_lock_date', $1)
                ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value;
            `, [newLockDate]);
        }

        const displayStr = newLockDate ? `${newLockDate} ${newLockTime}` : newLockTime;

        return res.json({ 
            success: true, 
            message: `已成功將點餐截止時間設定為 ${displayStr}`,
            lockTime: newLockTime,
            cutoffTime: newLockTime,
            lockDate: newLockDate ?? ''
        });
    } catch (err) {
        console.error('更新鎖定時間失敗:', err.message);
        res.status(500).json({ success: false, message: '設定鎖定時間失敗' });
    }
});

app.get('/api/stores', async (req, res) => {
    try {
        const result = await pool.query("SELECT value FROM settings WHERE key = 'store_list';");
        if (result.rows.length > 0) {
            let stores = [];
            try { stores = JSON.parse(result.rows[0].value); } catch(e) { stores = []; }
            res.json({ success: true, stores });
        } else {
            res.json({ success: true, stores: [] });
        }
    } catch (err) {
        console.error('讀取店家設定失敗:', err.message);
        res.status(500).json({ success: false, message: '無法取得店家設定' });
    }
});

app.post('/api/stores', async (req, res) => {
    const { stores } = req.body;
    
    if (!Array.isArray(stores)) {
        return res.status(400).json({ success: false, message: '店家資料格式不正確！' });
    }

    try {
        await pool.query(`
            INSERT INTO settings (key, value) 
            VALUES ('store_list', $1)
            ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value;
        `, [JSON.stringify(stores)]);

        const activeStores = stores.filter(s => s && s.isOpen);
        const activeStoreNames = activeStores
            .map(s => String(s.name || '').replace(/\s*\([^)]*\)/g, '').trim())
            .filter(Boolean)
            .join('、');

        await pool.query(`
            INSERT INTO settings (key, value) 
            VALUES ('active_store', $1)
            ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value;
        `, [activeStoreNames]);

        return res.json({ 
            success: true, 
            message: activeStoreNames ? `已成功將開放店家設定為：${activeStoreNames}` : '已變更店家設定，目前無開放店家！',
            activeStore: activeStoreNames,
            stores: stores
        });
    } catch (err) {
        console.error('更新開放店家失敗:', err.message);
        res.status(500).json({ success: false, message: '設定開放店家失敗' });
    }
});

app.get('/api/active-store', async (req, res) => {
    try {
        const result = await pool.query("SELECT value FROM settings WHERE key = 'active_store';");
        const activeStore = result.rows.length > 0 ? result.rows[0].value : "";
        res.json({ success: true, activeStore });
    } catch (err) {
        console.error('讀取開放店家失敗:', err.message);
        res.status(500).json({ success: false, message: '無法取得開放店家設定' });
    }
});

app.post('/api/active-store', async (req, res) => {
    const { activeStore } = req.body;
    const storeName = activeStore ? String(activeStore).trim().slice(0, 100) : "";
    const cleanStoreName = storeName.replace(/\s*\([^)]*\)/g, '').trim();

    try {
        await pool.query(`
            INSERT INTO settings (key, value) 
            VALUES ('active_store', $1)
            ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value;
        `, [cleanStoreName]);

        return res.json({ 
            success: true, 
            message: cleanStoreName ? `已成功將開放店家設定為：${cleanStoreName}` : '已解除店家限制！',
            activeStore: cleanStoreName
        });
    } catch (err) {
        console.error('更新開放店家失敗:', err.message);
        res.status(500).json({ success: false, message: '設定開放店家失敗' });
    }
});

app.patch('/api/orders/:orderId/payment', async (req, res) => {
    const { orderId } = req.params;
    const { isPaid } = req.body;
    const targetOrderIdStr = orderId ? String(orderId).trim().slice(0, 50) : '';
    const paidBool = isPaid === true || isPaid === 'true';

    if (!targetOrderIdStr) {
        return res.status(400).json({ success: false, message: '無效的訂單編號！' });
    }

    try {
        const result = await pool.query(
            'UPDATE orders SET is_paid = $1 WHERE order_id = $2 RETURNING *;',
            [paidBool, targetOrderIdStr]
        );
        
        if (result.rowCount === 0) {
            return res.status(404).json({ success: false, message: `找不到訂單編號: ${targetOrderIdStr}` });
        }

        syncOrdersJsonFile().catch(() => {});
        res.json({ success: true, message: '訂單繳費狀態更新成功！' });
    } catch (err) {
        console.error('更新訂單繳費狀態失敗:', err.message);
        res.status(500).json({ success: false, message: '伺服器更新繳費狀態失敗。' });
    }
});

app.get('/api/employees', async (req, res) => {
    try {
        const result = await pool.query('SELECT card_id, name, COALESCE(is_paid, false) AS is_paid, COALESCE(department, \'未劃分\') AS department FROM users;');
        const dbMap = {};
        result.rows.forEach(row => {
            dbMap[row.card_id] = {
                name: row.name,
                isPaid: row.is_paid,
                department: row.department
            };
        });
        res.json(dbMap);
    } catch (err) {
        console.error('讀取員工資料失敗:', err.message);
        res.status(500).json({ success: false, message: '無法取得員工資料' });
    }
});

app.patch('/api/employees/:cardId/payment', async (req, res) => {
    const { cardId } = req.params;
    const { isPaid } = req.body;
    const cleanCardId = cardId ? String(cardId).trim().slice(0, 50) : '';
    const paidBool = isPaid === true || isPaid === 'true';

    try {
        const result = await pool.query(
            'UPDATE users SET is_paid = $1 WHERE card_id = $2 RETURNING *;',
            [paidBool, cleanCardId]
        );

        if (result.rowCount === 0) {
            return res.status(404).json({ success: false, message: '找不到該卡號的員工' });
        }

        syncOrdersJsonFile().catch(() => {});
        res.json({ success: true, message: '繳費狀態更新成功' });
    } catch (err) {
        console.error('更新員工繳費狀態失敗:', err.message);
        res.status(500).json({ success: false, message: '更新失敗' });
    }
});

app.put('/api/employees/:cardId', async (req, res) => {
    const { cardId } = req.params;
    const { name, department } = req.body;
    
    const cleanCardId = cardId ? String(cardId).trim().slice(0, 50) : '';
    const cleanName = name ? String(name).trim().slice(0, 100) : '';
    const cleanDept = department ? String(department).trim().slice(0, 100) : '未劃分';

    if (!cleanCardId || !cleanName) {
        return res.status(400).json({ success: false, message: '員工卡號與姓名不可為空！' });
    }

    try {
        const result = await pool.query(
            'UPDATE users SET name = $1, department = $2 WHERE card_id = $3 RETURNING *;',
            [cleanName, cleanDept, cleanCardId]
        );

        if (result.rowCount === 0) {
            return res.status(404).json({ success: false, message: '找不到該卡號的員工' });
        }

        await pool.query('UPDATE orders SET name = $1 WHERE card_id = $2;', [cleanName, cleanCardId]);
        
        syncOrdersJsonFile().catch(() => {});
        res.json({ success: true, message: '員工資料更新成功' });
    } catch (err) {
        console.error('更新員工資料失敗:', err.message);
        res.status(500).json({ success: false, message: '更新員工資料失敗' });
    }
});

app.post('/api/employees', async (req, res) => {
    const { cardId, name, department, isPaid } = req.body;
    const cleanCardId = cardId ? String(cardId).trim().slice(0, 50) : '';
    const cleanName = name ? String(name).trim().slice(0, 100) : '';
    const cleanDept = department ? String(department).trim().slice(0, 100) : '未劃分';
    const paidBool = isPaid === true || isPaid === 'true';

    if (!cleanCardId || !cleanName) {
        return res.status(400).json({ success: false, message: '卡號與姓名不可為空！' });
    }

    try {
        const check = await pool.query('SELECT card_id FROM users WHERE card_id = $1;', [cleanCardId]);
        if (check.rows.length > 0) {
            return res.status(400).json({ success: false, message: '此卡號已經存在！' });
        }

        await pool.query(
            'INSERT INTO users (card_id, name, is_paid, department) VALUES ($1, $2, $3, $4);', 
            [cleanCardId, cleanName, paidBool, cleanDept]
        );
        res.json({ success: true, message: '新增成功' });
    } catch (err) {
        console.error('新增員工失敗:', err.message);
        res.status(500).json({ success: false, message: '新增員工失敗' });
    }
});

app.delete('/api/employees/:cardId', async (req, res) => {
    const { cardId } = req.params;
    const cleanCardId = cardId ? String(cardId).trim().slice(0, 50) : '';

    try {
        const result = await pool.query('DELETE FROM users WHERE card_id = $1 RETURNING *;', [cleanCardId]);
        if (result.rowCount === 0) {
            return res.status(404).json({ success: false, message: '找不到該卡號的員工' });
        }
        res.json({ success: true, message: '刪除成功' });
    } catch (err) {
        console.error('刪除員工失敗:', err.message);
        res.status(500).json({ success: false, message: '刪除員工失敗' });
    }
});

app.delete('/api/orders/:orderId', async (req, res) => {
    const { orderId } = req.params;
    const targetOrderIdStr = orderId ? String(orderId).trim().slice(0, 50) : '';

    if (!targetOrderIdStr) {
        return res.status(400).json({ success: false, message: '無效的訂單編號！' });
    }

    try {
        const result = await pool.query('DELETE FROM orders WHERE order_id = $1 RETURNING *;', [targetOrderIdStr]);
        if (result.rowCount === 0) {
            return res.status(404).json({ success: false, message: `找不到訂單編號: ${targetOrderIdStr}` });
        }

        syncOrdersJsonFile().catch(() => {});
        res.json({ success: true, message: `訂單 ${targetOrderIdStr} 已成功刪除。` });
    } catch (error) {
        console.error('後端處理刪除訂單發生錯誤:', error);
        res.status(500).json({ success: false, message: '伺服器刪除資料失敗。' });
    }
});

app.post('/api/login', async (req, res) => {
    const { cardId } = req.body;
    const cleanCardId = cardId ? String(cardId).trim().slice(0, 50) : '';
    
    if (!cleanCardId) {
        return res.status(400).json({ success: false, message: '請提供卡號' });
    }

    try {
        const result = await pool.query('SELECT card_id, name FROM users WHERE card_id = $1;', [cleanCardId]);
        if (result.rows.length > 0) {
            const cancelCheck = await checkIsCancelAllowed();
            const allowCancel = cancelCheck.allowed;

            res.json({ 
                success: true, 
                message: '登入成功', 
                empName: result.rows[0].name,
                allowCancel: allowCancel,
                allow_cancel: allowCancel,
                allowOrderCancel: allowCancel,
                allow_order_cancel: allowCancel,
                data: { allowCancel, allow_cancel: allowCancel, allowOrderCancel: allowCancel, allow_order_cancel: allowCancel }
            });
        } else {
            res.json({ success: false, message: '卡號無效，拒絕存取' });
        }
    } catch (err) {
        console.error('登入驗證錯誤:', err.message);
        res.status(500).json({ success: false, message: '系統錯誤' });
    }
});

app.post('/api/order', async (req, res) => {
    try {
        const { cardId, meal, storeId, storeName, note, spicy, total, groupId } = req.body;
        const cleanMeal = meal ? String(meal).trim().slice(0, 300) : "";
        const reqStoreId = storeId ? String(storeId).trim().slice(0, 50) : "";
        const reqStoreName = storeName ? String(storeName).trim().slice(0, 100) : "";
        const cleanSpicy = spicy ? String(spicy).trim().slice(0, 50) : "無";
        const cleanNote = note ? String(note).trim().slice(0, 300) : "無";
        const cleanGroupId = groupId ? String(groupId).trim().slice(0, 100) : null;

        const numTotal = Number(total);
        if (isNaN(numTotal) || numTotal < 0) {
            return res.status(400).json({ success: false, message: '訂單金額格式無效或不可為負數！' });
        }

        const storeListRes = await pool.query("SELECT value FROM settings WHERE key = 'store_list';");
        
        if (storeListRes.rows.length > 0 && storeListRes.rows[0].value) {
            let stores = [];
            try { stores = JSON.parse(storeListRes.rows[0].value) || []; } catch(e) { stores = []; }
            
            let matchedStore = findMatchedStore(stores, reqStoreId, reqStoreName, cleanMeal);

            if (!matchedStore) {
                return res.status(403).json({
                    success: false,
                    message: `⚠️ 下單失敗！系統無法辨識餐點所屬店家，或該店家目前未開放點餐。`
                });
            }

            if (!matchedStore.isOpen) {
                const displayStoreName = matchedStore.name.replace(/\s*\([^)]*\)/g, '').trim();
                return res.status(403).json({
                    success: false,
                    message: `⚠️ 店家「${displayStoreName}」目前尚未開放點餐！`
                });
            }
        }

        const lockStatus = await getLockStatus();
        if (lockStatus.isLocked) {
            return res.status(403).json({
                success: false,
                message: `⏰ 點餐已截止！點餐時間限制至 ${lockStatus.lockDisplay}，系統目前已鎖定無法再下單。`
            });
        }

        const cleanCardId = cardId ? String(cardId).trim().slice(0, 50) : '';
        const userRes = await pool.query('SELECT name FROM users WHERE card_id = $1;', [cleanCardId]);
        if (!cleanCardId || userRes.rows.length === 0) {
            return res.status(400).json({ success: false, message: '卡號無效或未授權，拒絕下單！' });
        }

        const empName = userRes.rows[0].name;
        const orderIdVal = generateSafeOrderId();
        const timestampStr = new Date().toLocaleString('zh-TW', { timeZone: 'Asia/Taipei' });

        const insertQuery = `
            INSERT INTO orders (order_id, card_id, name, meal, spicy, note, total, timestamp, group_id, is_paid)
            VALUES ($1, $2, $3, $4, $5, $6, $7, $8, $9, false);
        `;
        const values = [
            orderIdVal,
            cleanCardId,
            empName,
            cleanMeal || "未知餐點",
            cleanSpicy,
            cleanNote,
            numTotal,
            timestampStr,
            cleanGroupId
        ];

        await pool.query(insertQuery, values);
        syncOrdersJsonFile().catch(() => {});

        res.json({ success: true, message: `🎉 訂單送出成功！` });
    } catch (error) {
        console.error('後端處理訂單發生錯誤:', error);
        res.status(500).json({ success: false, message: '伺服器寫入資料庫失敗。' });
    }
});

app.get('/api/order-history', async (req, res) => {
    const { cardId } = req.query;
    const cleanCardId = cardId ? String(cardId).trim().slice(0, 50) : '';

    if (!cleanCardId) {
        return res.json({ success: false, message: '缺少員工卡號', orders: [], isOrganizer: false });
    }

    try {
        const result = await pool.query(
            `SELECT order_id, meal, spicy, note, total, timestamp, group_id 
             FROM orders 
             WHERE card_id = $1 
               AND created_at >= ((date_trunc('day', NOW() AT TIME ZONE 'Asia/Taipei') - INTERVAL '1 day') AT TIME ZONE 'Asia/Taipei')
               AND created_at < ((date_trunc('day', NOW() AT TIME ZONE 'Asia/Taipei') + INTERVAL '1 day') AT TIME ZONE 'Asia/Taipei')
             ORDER BY order_id DESC;`,
            [cleanCardId]
        );

        const groupCheck = await pool.query(
            `SELECT 1 FROM groups 
             WHERE card_id = $1 
               AND created_at >= ((date_trunc('day', NOW() AT TIME ZONE 'Asia/Taipei') - INTERVAL '1 day') AT TIME ZONE 'Asia/Taipei')
             LIMIT 1;`,
            [cleanCardId]
        );

        const isOrganizer = groupCheck.rows.length > 0;

        const userOrders = result.rows.map(order => ({
            time: order.timestamp ? String(order.timestamp) : '-',
            meal: order.meal,
            note: `醬料辣度: ${order.spicy} | 備註: ${order.note} | 金額: $${order.total}`,
            groupId: order.group_id
        }));

        res.json({ success: true, orders: userOrders, isOrganizer });
    } catch (error) {
        console.error('讀取紀錄失敗:', error);
        res.json({ success: false, message: '讀取歷史紀錄失敗', orders: [], isOrganizer: false });
    }
});

// 📊 匯出 Excel (.xlsx)：支援日期區間與類別篩選，含「訂單明細」與「店家點餐統計表」雙工作表
app.get('/api/export-excel', async (req, res) => {
    try {
        const { startDate, endDate, category, allowAll } = req.query;

        // 防呆：若未指定任何日期且未明確允許全部匯出，直接阻擋
        if (!startDate && !endDate && allowAll !== 'true') {
            return res.status(400).json({
                success: false,
                message: '請先選擇要匯出的日期（或日期區間），禁止一次匯出全部歷史訂單！'
            });
        }

        let sDate = '';
        let eDate = '';
        if (startDate || endDate) {
            sDate = String(startDate || endDate).trim();
            eDate = String(endDate || startDate).trim();

            if (!/^\d{4}-\d{2}-\d{2}$/.test(sDate) || !/^\d{4}-\d{2}-\d{2}$/.test(eDate)) {
                return res.status(400).json({
                    success: false,
                    message: '日期格式不正確，請使用 YYYY-MM-DD 格式！'
                });
            }

            if (sDate > eDate) {
                return res.status(400).json({
                    success: false,
                    message: '開始日期不能晚於結束日期，請重新選擇！'
                });
            }
        }

        // 讀取店家設定清單，作為智慧匹配來源
        const storeListRes = await pool.query("SELECT value FROM settings WHERE key = 'store_list';");
        let stores = [];
        if (storeListRes.rows.length > 0 && storeListRes.rows[0].value) {
            try { stores = JSON.parse(storeListRes.rows[0].value) || []; } catch(e) { stores = []; }
        }

        let sqlQuery = `
            SELECT 
                o.order_id, o.timestamp, o.card_id, o.name, o.meal, o.spicy, o.note, o.total, o.group_id,
                COALESCE(o.is_paid, false) AS is_paid,
                COALESCE(u.department, '未劃分') AS department
            FROM orders o
            LEFT JOIN users u ON o.card_id = u.card_id
        `;
        const queryParams = [];

        if (sDate && eDate) {
            sqlQuery += `
                WHERE COALESCE((o.created_at AT TIME ZONE 'Asia/Taipei')::date, CURRENT_DATE) >= $1::date
                  AND COALESCE((o.created_at AT TIME ZONE 'Asia/Taipei')::date, CURRENT_DATE) <= $2::date
            `;
            queryParams.push(sDate, eDate);
        }

        sqlQuery += ` ORDER BY o.order_id ASC;`;

        const result = await pool.query(sqlQuery, queryParams);

        // 依類別（drink / food / all）篩選資料
        const targetCategory = (category || 'all').toLowerCase();
        const filteredRows = result.rows.filter(row => {
            const matchedStore = findMatchedStore(stores, '', '', row.meal || '');
            const isDrink = isDrinkOrderRecord(row, matchedStore);
            if (targetCategory === 'drink') return isDrink;
            if (targetCategory === 'food') return !isDrink;
            return true;
        });

        if (filteredRows.length === 0) {
            return res.status(404).json({
                success: false,
                message: '所選日期區間內無符合條件的訂餐資料！'
            });
        }

        const workbook = new ExcelJS.Workbook();
        workbook.creator = '醫鹿管理系統';
        workbook.created = new Date();

        // 工作表 1：訂單明細
        const sheet1 = workbook.addWorksheet('訂單明細');
        sheet1.columns = [
            { header: '訂單編號', key: 'orderId', width: 22 },
            { header: '類別', key: 'categoryLabel', width: 12 },
            { header: '點餐時間', key: 'timestamp', width: 24 },
            { header: '部門', key: 'department', width: 15 },
            { header: '員工卡號', key: 'cardId', width: 14 },
            { header: '員工姓名', key: 'name', width: 14 },
            { header: '店家名稱', key: 'storeName', width: 20 },
            { header: '餐點內容', key: 'mealContent', width: 38 },
            { header: '甜冰/客製', key: 'spicy', width: 16 },
            { header: '備註', key: 'note', width: 24 },
            { header: '金額', key: 'total', width: 12 },
            { header: '繳費狀態', key: 'isPaid', width: 12 }
        ];

        // 工作表 2：店家點餐統計表
        const sheet2 = workbook.addWorksheet('店家點餐統計表');
        sheet2.columns = [
            { header: '店家名稱', key: 'storeName', width: 22 },
            { header: '品項明細', key: 'mealContent', width: 42 },
            { header: '訂購數量', key: 'count', width: 14 },
            { header: '小計金額', key: 'amount', width: 14 }
        ];

        const statistics = {};
        let grandTotalAmount = 0;

        filteredRows.forEach(row => {
            const rawMeal = (row.meal || '').trim();
            const matchedStore = findMatchedStore(stores, '', '', rawMeal);
            const isDrink = isDrinkOrderRecord(row, matchedStore);
            let storeName = '';
            let mealContent = rawMeal;

            // 1. 優先從全形冒號「：」或半形冒號「:」拆分店家名稱與餐點內容
            if (rawMeal.includes('：')) {
                const parts = rawMeal.split('：');
                storeName = parts[0].trim();
                mealContent = parts.slice(1).join('：').trim();
            } else if (rawMeal.includes(':')) {
                const parts = rawMeal.split(':');
                storeName = parts[0].trim();
                mealContent = parts.slice(1).join(':').trim();
            } else if (matchedStore && matchedStore.name) {
                storeName = matchedStore.name.replace(/\s*\([^)]*\)/g, '').trim();
            } else {
                storeName = '未指定店家';
            }

            const rowAmount = !isNaN(Number(row.total)) ? Number(row.total) : 0;
            grandTotalAmount += rowAmount;

            sheet1.addRow({
                orderId: String(row.order_id),
                categoryLabel: isDrink ? '喝涼涼' : '美味餐點',
                timestamp: row.timestamp || '-',
                department: row.department || '未劃分',
                cardId: row.card_id,
                name: row.name || '未知',
                storeName: storeName,
                mealContent: mealContent,
                spicy: row.spicy || '無',
                note: row.note || '無',
                total: rowAmount,
                isPaid: row.is_paid ? '已繳費' : '未繳費'
            });

            // 解析品項數量（支援 *2 或 x2 格式，預設 1）
            if (mealContent) {
                let itemQty = 1;
                let cleanItemName = mealContent;
                const qtyMatch = mealContent.match(/[*xX×]\s*(\d+)\s*$/);
                if (qtyMatch) {
                    itemQty = parseInt(qtyMatch[1], 10) || 1;
                    cleanItemName = mealContent.replace(/[*xX×]\s*\d+\s*$/, '').trim();
                }

                const statKey = `${storeName}__${cleanItemName}`;
                if (!statistics[statKey]) {
                    statistics[statKey] = { storeName, mealContent: cleanItemName, count: 0, amount: 0 };
                }
                statistics[statKey].count += itemQty;
                statistics[statKey].amount += rowAmount;
            }
        });

        // 工作表 1 底部加總列
        const summaryRow1 = sheet1.addRow({
            orderId: '總計',
            categoryLabel: `共 ${filteredRows.length} 筆`,
            timestamp: '',
            department: '',
            cardId: '',
            name: '',
            storeName: '',
            mealContent: '',
            spicy: '',
            note: '',
            total: grandTotalAmount,
            isPaid: ''
        });
        summaryRow1.font = { bold: true, size: 11 };
        summaryRow1.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'ECFDF5' } };

        // 工作表 2 依店家排序並寫入統計列
        const sortedStats = Object.values(statistics).sort((a, b) => a.storeName.localeCompare(b.storeName, 'zh-Hant'));
        let totalItemCount = 0;
        let totalStatAmount = 0;

        sortedStats.forEach(stat => {
            totalItemCount += stat.count;
            totalStatAmount += stat.amount;
            sheet2.addRow({
                storeName: stat.storeName,
                mealContent: stat.mealContent,
                count: stat.count,
                amount: stat.amount
            });
        });

        const summaryRow2 = sheet2.addRow({
            storeName: '總計',
            mealContent: '',
            count: totalItemCount,
            amount: totalStatAmount
        });
        summaryRow2.font = { bold: true, size: 11 };
        summaryRow2.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'ECFDF5' } };

        // 統一樣式美化
        [sheet1, sheet2].forEach((sheet, idx) => {
            const headerRow = sheet.getRow(1);
            headerRow.height = 26;
            headerRow.font = { bold: true, color: { argb: 'FFFFFF' }, size: 11 };
            headerRow.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: '047857' } };

            sheet.eachRow((row, rowNumber) => {
                if (rowNumber > 1) row.height = 22;
                row.eachCell((cell, colNumber) => {
                    const isLeftAlignCol = (idx === 0 && (colNumber === 8 || colNumber === 10)) || (idx === 1 && colNumber === 2);
                    cell.alignment = {
                        vertical: 'middle',
                        horizontal: isLeftAlignCol ? 'left' : 'center',
                        wrapText: true
                    };
                    cell.border = {
                        top: { style: 'thin', color: { argb: 'E2E8F0' } },
                        bottom: { style: 'thin', color: { argb: 'E2E8F0' } },
                        left: { style: 'thin', color: { argb: 'E2E8F0' } },
                        right: { style: 'thin', color: { argb: 'E2E8F0' } }
                    };
                });
            });
        });

        // 金額欄位套用千分位格式
        sheet1.getColumn('total').numFmt = '#,##0';
        sheet2.getColumn('amount').numFmt = '#,##0';

        const catName = targetCategory === 'drink' ? 'drink' : (targetCategory === 'food' ? 'food' : 'all');
        const dateTag = sDate ? (sDate === eDate ? sDate : `${sDate}_to_${eDate}`) : Date.now();

        res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        res.setHeader('Content-Disposition', `attachment; filename=orders_${catName}_${dateTag}.xlsx`);

        await workbook.xlsx.write(res);
        res.end();
    } catch (err) {
        console.error('導出 Excel 失敗:', err.message);
        res.status(500).json({ success: false, message: '無法產生 Excel 報表' });
    }
});

// 啟動伺服器
async function startServer() {
    try {
        await initDatabase();
        app.listen(PORT, () => {
            console.log(`================================================================`);
            console.log(` 🚀 訂餐系統後端已啟動 (Aiven PostgreSQL)！Port: ${PORT}`);
            console.log(`================================================================`);
        });
    } catch (err) {
        console.error('❌ 伺服器啟動失敗，無法連線至 Aiven PostgreSQL:', err);
        process.exit(1);
    }
}

startServer();
