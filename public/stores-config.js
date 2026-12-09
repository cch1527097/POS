// stores-config.js
window.STORE_CONFIG = {
    // 只有檔名「不等於」店名的特例才需要寫在這裡！
    customUrls: {
        '八方雲集': 'bafang.html',
        '飯大廚': 'aafang.html',
        '鼎森泰式料理': 'cafang.html',
        // ... 其他早期英文命名的店家
        '烏弄原茶': '烏弄.html',
        '一鳴 義式料理': '一鳴.html',
        '春耕仙草茶': '春耕.html'
    },
    // 取得網址的共用函式：有特例就用特例，沒有特例就自動回傳「店名.html」
    getShopUrl(shopName) {
        if (!shopName) return null;
        const cleanName = shopName.trim();
        if (this.customUrls[cleanName]) return this.customUrls[cleanName];

        // 模糊比對特例
        const matchedKey = Object.keys(this.customUrls).find(k =>
            cleanName.includes(k) || k.includes(cleanName)
        );
        if (matchedKey) return this.customUrls[matchedKey];

        // ★ 關鍵：你後期的店家檔名都直接叫「店名.html」，直接自動組出來即可！
        return `${cleanName}.html`;
    }
};
