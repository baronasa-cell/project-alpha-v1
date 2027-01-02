document.addEventListener('DOMContentLoaded', async () => {
    const APP_VERSION = '2027.01.02.2'; // version.jsonからbuild.ps1で同期
    console.log('System initialization started... (' + APP_VERSION + ')');

    // ---- API Configuration ----
    const GAS_URL = 'https://script.google.com/macros/s/AKfycbzY_IuQn_5tG_bGBP459xIPoekQoeEdxEo5nfIO3yeC8chmyHicQNzjgseGXtlol2q0SA/exec';
    let currentAuthKey = '';
    let sessionToken = '';
    const rememberedLoginKey = 'inventory_login_session';
    const rememberLoginOption = document.getElementById('remember-login-option');
    const rememberLogin = document.getElementById('remember-login');
    const logout = document.getElementById('logout-btn');
    const supportsRememberedLogin = !window.google?.script?.run &&
        Boolean(rememberLoginOption && rememberLogin && logout);
    localStorage.removeItem('inventory_auth_key');

    // Global state
    let currentMasters = {};
    let lastHistoryData = {}; // 帳簿表示用などにデータを保持
    let lastRawData = {};    // サーバーから届いた生データを保持（マージ用）
    let transactionConfirmationState_ = null;
    const transactionSubmissionLocks_ = new Set();
    let ledgerYear = new Date().getFullYear();
    let ledgerPeriod = String(new Date().getMonth() + 1).padStart(2, '0'); // デフォルトは「今月」
    let ledgerYearAutoFallback = false;
    let ledgerIncludePersonal = false; // 月次明細の個人合算フラグ（デフォルト: 事業のみ）
    let dashboardSelectedMonth = null; // グラフ内の選択月。共通期間・帳票とは独立

    let isStocktakeMode = false;
    let stocktakeData = Object.create(null); // { itemName: { actual: number, diff: number } }
    const STOCKTAKE_CYCLE_DAYS = 30; // サイクルカウントの基準日数

    let qaStockSettingsSaving = false;
    const pendingStockChanges = {thresholds:Object.create(null), statuses:Object.create(null)};

    let html5QrCode = null; // Scanner instance

    // 買い物カゴ (Proposal 38)
    window.registrationBasket = [];

    // 買い物カゴ (Proposal 38)
    window.registrationBasket = [];

    // マスタ編集用スキーマ定義 (提案7・マスター管理強化)
    const MASTER_SCHEMAS = {
        'M_商品': {
            key: '商品ID',
            fields: [
                { name: '商品ID', type: 'text', visible: true, editable: false, required: true, auto: true },
                { name: '表示順', type: 'number', visible: true, editable: true, required: true },
                { name: '品名', type: 'text', visible: true, editable: true, required: true },
                { name: 'カテゴリ', type: 'select', visible: true, editable: true, options: ['パーツ', 'パーツ2', '単体商品', '商品', '経費'], required: true },
                { name: '説明', type: 'textarea', visible: true, editable: true, required: false },
                { name: '使用FLG', type: 'switch', visible: true, editable: true, required: true },
                { name: '画像URL', visible: false, required: false },
                { name: '保管場所', type: 'locations', options: ['1_棚上：メイン', '2_棚中：サブ1', '3_棚下：梱包1', '4_押入上1：部品1', '5_押入上2：部品2', '6_押入上3：梱包2', '7_押入下1：サブ2', '8_押入下2：部品箱'], visible: true, editable: true, required: false },
                { name: 'QR/バーコード', type: 'text', visible: true, editable: true, required: false },
                { name: '販売単価', type: 'number', visible: true, editable: true, required: false }
            ]
        },
        'M_仕入先': {
            key: '仕入先',
            fields: [
                { name: '表示順', type: 'number', visible: true, editable: true, required: true },
                { name: '仕入先', type: 'text', visible: true, editable: false, required: true },
                { name: '用途区分', type: 'select', visible: true, editable: true, options: [{ v: 1, l: '1:仕入のみ' }, { v: 2, l: '2:経費のみ' }, { v: 3, l: '3:両方' }], required: true },
                { name: '説明', type: 'textarea', visible: true, editable: true, required: false },
                { name: '使用FLG', type: 'switch', visible: true, editable: true, required: true }
            ]
        },
        'M_売先': {
            key: '売先',
            fields: [
                { name: '表示順', type: 'number', visible: true, editable: true, required: true },
                { name: '売先', type: 'text', visible: true, editable: false, required: true },
                { name: '手数料率', type: 'number', visible: true, editable: true, required: true },
                { name: '使用FLG', type: 'switch', visible: true, editable: true, required: true }
            ]
        },
        'M_発送': {
            key: '発送方法',
            fields: [
                { name: '表示順', type: 'number', visible: true, editable: true, required: true },
                { name: '発送方法', type: 'text', visible: true, editable: false, required: true },
                { name: '送料', type: 'number', visible: true, editable: true, required: true },
                { name: '使用FLG', type: 'switch', visible: true, editable: true, required: true }
            ]
        },
        'M_発送送料': {
            key: '送料設定ID',
            fields: [
                { name: '送料設定ID', type: 'text', visible: true, editable: false, auto: true, required: false },
                { name: '表示順', type: 'number', visible: true, editable: true, required: true },
                { name: '売先', type: 'select', visible: true, editable: true, refMaster: 'M_売先', refKey: '売先', required: true },
                { name: '発送方法', type: 'select', visible: true, editable: true, refMaster: 'M_発送', refKey: '発送方法', required: true },
                { name: '送料', type: 'number', visible: true, editable: true, required: true },
                { name: '使用FLG', type: 'switch', visible: true, editable: true, required: true }
            ]
        },
        'M_BOM': {
            key: '品名',
            fields: [
                { name: '品名', type: 'select', visible: true, editable: false, refMaster: 'M_商品', filter: (r) => ['商品', 'パーツ2'].includes(r['カテゴリ']), required: true },
                { name: '部品', type: 'select', visible: true, editable: false, refMaster: 'M_商品', filter: (r) => ['パーツ', '単体商品'].includes(r['カテゴリ']), required: true },
                { name: '数量', type: 'number', visible: true, editable: true, required: true },
                { name: '説明', type: 'textarea', visible: true, editable: true, required: false }
            ]
        },
        'M_経費品名': {
            key: '品名',
            fields: [
                { name: '表示順', type: 'number', visible: true, editable: true, required: true },
                { name: '品名', type: 'text', visible: true, editable: true, required: true },
                { name: 'デフォルト仕訳', type: 'select', visible: true, editable: true, refMaster: 'M_仕訳', required: false },
                { name: '使用FLG', type: 'switch', visible: true, editable: true, required: true }
            ]
        },
        'T_在庫集計': {
            key: '商品ID',
            fields: [
                { name: '優先度', type: 'number', visible: true, editable: true, required: true },
                { name: '表示順', type: 'number', visible: true, editable: true, required: true },
                { name: '品名', type: 'text', visible: true, editable: true, required: true },
                { name: 'カテゴリ', type: 'text', visible: true, editable: false, required: true },
                { name: '現在庫数', type: 'number', visible: true, editable: false, required: true },
                { name: '閾値', type: 'number', visible: true, editable: true, required: true },
                { name: '最終更新日', visible: false, required: false },
                { name: '使用FLG', type: 'switch', visible: true, editable: true, required: true },
                { name: '最終棚卸日', type: 'text', visible: true, editable: false, required: false },
                { name: '商品ID', type: 'text', visible: true, editable: false, required: true },
                { name: '保管場所', type: 'select', options: ['1_棚上：メイン', '2_棚中：サブ1', '3_棚下：梱包1', '4_押入上1：部品1', '5_押入上2：部品2', '6_押入上3：梱包2', '7_押入下1：サブ2', '8_押入下2：部品箱'], visible: true, editable: false, required: false },
                { name: 'QR/バーコード', type: 'text', visible: true, editable: false, required: false }
            ]
        },
        'M_支払': {
            key: '支払方法',
            fields: [
                { name: '表示順', type: 'number', visible: true, editable: true, required: true },
                { name: '支払方法', type: 'text', visible: true, editable: false, required: true },
                { name: '使用FLG', type: 'switch', visible: true, editable: true, required: true }
            ]
        },
        'M_ステータス': {
            key: 'ステータス名称',
            fields: [
                { name: '表示順', type: 'number', visible: true, editable: true, required: true },
                { name: '対象機能', type: 'text', visible: true, editable: true, required: true },
                { name: '画面名称', type: 'text', visible: true, editable: true, required: true },
                { name: 'ステータス名称', type: 'text', visible: true, editable: true, required: true },
                { name: '確認表示', type: 'text', visible: true, editable: false, required: false },
                { name: '使用FLG', type: 'switch', visible: true, editable: true, required: true }
            ]
        },
        'M_画面制御': {
            key: '要素ID',
            fields: [
                { name: '対象機能', type: 'text', visible: true, editable: true, required: true },
                { name: '画面名称', type: 'text', visible: true, editable: true, required: true },
                { name: '要素ID', type: 'text', visible: true, editable: true, required: true },
                { name: '画面上の項目名', type: 'text', visible: true, editable: true, required: true },
                { name: 'タイプ', type: 'text', visible: true, editable: true, required: true },
                { name: '参照マスタ', type: 'text', visible: true, editable: true, required: true },
                { name: '固定値の内容', type: 'text', visible: true, editable: true, required: false },
                { name: '説明', type: 'textarea', visible: true, editable: true, required: false },
                { name: '抽出条件', type: 'textarea', visible: true, editable: true, required: false },
                { name: '使用FLG', type: 'switch', visible: true, editable: true, required: true }
            ]
        }
    };

    // 棚卸管理用の状態
    let stocktakeSession = {
        verifiedItems: new Set(), // 現在のセッションで「済」にした品名
        uncheckedOnly: false      // フィルタ状態
    };

    const historyBulkState = new Map();
    const historyFilters = new Map();
    const historyRenderIds = new Map();
    const historySheets = { purchase: "T_仕入", expense: "T_経費", manufacturing: "T_製造", sales: "T_販売" };
    let historySearchSequence = 0;
    const historySearchCache_ = new Map();
    let historySearchView_ = null;
    let transactionDetailSequence = 0;
    let transactionDetailOpener = null;
    let shippingChangeState = { id: '', record: null, options: [], preview: null, pending: null, busy: false, sequence: 0 };
    let purchaseCorrectionState = { id: '', record: null, preview: null, pending: null, busy: false, sequence: 0 };
    const shortageTrail_ = [];
    let displayRequestSequence_ = 0, displayAcceptedSequence_ = 0;
    let displayCacheQueued_ = false, displayCacheWarning_ = false;
    let notices;

    try {
        // ---- 1. Event Listener Registrations (Essential UI) ----
        setupNavigation();
        setupToggleLogics();
        setupSettingsListeners();
        if (document.getElementById('notice-manager')) notices = createNoticePanel_();
        setupAnalysisAndSearchListeners();
        setupHistoryFilters();
        setupHistoryBulkStatus();
        setupShippingChange_();
        setupManufacturing_();
        setupPurchaseCorrection_();
        setupScrollTopStockBar();
        setupScannerListeners(); // スキャナーはデータロードを待たずに即座に有効化
        setupInventoryCheckListeners();

        // ---- 2. System Initialization (Data Fetching) ----
        // 認証チェック (GAS環境以外の場合)
        // クイック検索モーダルのイベント設定
        const qsCloseBtn = document.getElementById('quick-search-close-btn');
        if (qsCloseBtn) qsCloseBtn.onclick = closeQuickSearch;

        const qsInput = document.getElementById('quick-search-input');
        if (qsInput) qsInput.oninput = () => { if (typeof window.applyQuickSearchFilter === 'function') window.applyQuickSearchFilter(); };

        // クイック検索モーダル外クリックで閉じる
        window.onclick = function (event) {
            const modal = document.getElementById('quick-search-modal');
            if (event.target == modal) {
                closeQuickSearch();
            }
        };

        // 初期化完了後に検索ボタンを配置
        initQuickSearchButtons();
        if (supportsRememberedLogin) {
            rememberLoginOption.hidden = false;
            logout.style.display = '';
            logout.onclick = async () => {
                logout.disabled = true;
                try {
                    if (sessionToken) {
                        const result = await fetchAPI('endSession');
                        if (result.status !== 'success' && result.message !== 'Unauthorized') {
                            throw new Error('Logout failed');
                        }
                    }
                    clearLoginSession();
                    window.location.reload();
                } catch {
                    showToast('ログアウトできませんでした。通信状況を確認してください。', 'error');
                } finally {
                    logout.disabled = false;
                }
            };
        }
        if (await restoreLoginSession()) {
            setupLoginHandlers(null);
        } else {
            await new Promise(resolve => {
                setupLoginHandlers(resolve);
                showLoginModal();
            });
        }
        // 認証済みの場合、即座にコンテナを表示 (読み込み中アニメーションを表示させるため)
        const appContainer = document.querySelector('.app-container');
        if (appContainer) {
            appContainer.style.display = 'flex';
        }

        // 1. まずキャッシュからマスタと履歴を読み込んで即座にUIを構築
        loadMastersFromCache();
        loadHistoryFromCache();

        // 2. 最新データをバックグラウンドで非同期に取得してサイレント更新
        initSystem('all').then(() => {
            console.log("Background data load completed.");
        }).catch(err => {
            console.warn("Background load failed:", err);
        });

        // ---- 3. Image Feature Initializations ----
        setupImagePreviewListeners();
        setupStockUpdateListeners();
        setupStockFilters();

        console.log("System initialization completed successfully.");
    } catch (error) {
        console.error("Critical System Error:", error);

        // 認証エラー(401)の場合はアラートを出さずhandleUnauthorizedに任せる
        if (error.message.includes("Unauthorized") || error.message.includes("401")) {
            handleUnauthorized();
        } else {
            alert("システムの起動中に致命的なエラーが発生しました。\n\nエラー内容: " + error.message);
        }

        // エラー時はコンテナを隠したままにする
        const appContainer = document.querySelector('.app-container');
        if (appContainer) appContainer.style.display = 'none';

        setupNavigation();
    }

    //* --- 利益・進捗バッジ --- */

    function isQaStockProductId_(value) {
        return typeof value === 'string' && value !== '' && value === value.trim();
    }

    function uniqueQaStockMatch_(rows, field, value) {
        const matches = rows.filter(row => row[field] === value);
        return matches.length === 1 ? matches[0] : undefined;
    }

    function qaStockProductForRow_(products, row) {
        const id = row['商品ID'];
        return isQaStockProductId_(id) ? uniqueQaStockMatch_(products, '商品ID', id) : undefined;
    }

    function qaStockWithProductInfo_(row, products) {
        const product = qaStockProductForRow_(products, row);
        return product ? {
            ...row, '保管場所': product['保管場所'] || '', 'QR/バーコード': product['QR/バーコード'] || ''
        } : row;
    }

    function readQaStockById_(products, stocks, name, explicitId = '') {
        let id = explicitId;
        if (id === '') {
            const matches = products.filter(product => product['品名'] === name);
            if (!matches.length) return { known: false };
            if (matches.length !== 1 || !qaStockProductForRow_(products, matches[0])) return { known: true };
            id = matches[0]['商品ID'];
        }
        if (!isQaStockProductId_(id)) return { known: true };
        const row = uniqueQaStockMatch_(stocks, '商品ID', id);
        const amount = row?.['現在庫数'];
        const numeric = (typeof amount === 'number' || (typeof amount === 'string' && amount.trim() !== '')) &&
            Number.isFinite(Number(amount)) && Number(amount) >= 0;
        return { known: true, row: numeric ? row : undefined };
    }

    function readQaFormStock_(name, id) {
        return readQaStockById_(currentMasters['M_商品'] || [], currentMasters['T_在庫集計'] || [], name, id ?? '');
    }

    async function initSystem(scope = 'all', options = {}) {
        const requestSequence = ++displayRequestSequence_;
        console.log(`Fetching system init data (scope: ${scope}, skipMasters: ${options.skipMasters})...`);
        try {
            const response = await fetchAPI('getInitData', { scope: scope, skipMasters: options.skipMasters });
            if (response.status === 'success') {
                if (requestSequence < displayAcceptedSequence_) {
                    return { historyData: { isRaw: true, rawData: lastRawData } };
                }
                displayAcceptedSequence_ = requestSequence;
                updateVersionDisplay_(response.data.version);
                notices?.init(response.data.notices);
                // マスタの処理（二次元配列をオブジェクトに変換）
                const masters = {};
                for (const key in response.data.masters) {
                    let records = convertRawToObjects(response.data.masters[key]);
                    // 使用FLGと表示順の適用
                    if (key !== 'T_在庫集計' && records.length > 0 && records[0].hasOwnProperty('使用FLG')) {
                        records = records.filter(r => r['使用FLG'] == 1 || r['使用FLG'] === true);
                    }
                    if (records.length > 0 && records[0].hasOwnProperty('表示順')) {
                        records.sort((a, b) => (parseInt(a['表示順']) || 0) - (parseInt(b['表示順']) || 0));
                    }
                    masters[key] = records;
                }
                currentMasters = Object.assign({}, currentMasters, masters);

                if (currentMasters['T_在庫集計'] && currentMasters['M_商品']) {
                    currentMasters['T_在庫集計'] = currentMasters['T_在庫集計']
                        .map(row => qaStockWithProductInfo_(row, currentMasters['M_商品']));
                }

                // 全体取得時の新しい在庫を、以前の部分取得の在庫で上書きしない。
                if (response.data.masters?.['T_在庫集計']) lastRawData['T_在庫集計'] = response.data.masters['T_在庫集計'];
                saveMastersToCache(currentMasters, true);
                buildDynamicUI(currentMasters);

                // 履歴データの処理（二次元配列をオブジェクトに変換し、フロント側で集計）
                if (response.data.historyData && response.data.historyData.isRaw) {
                    // 生データをキャッシュに保持（マージ用）
                    lastRawData = Object.assign({}, lastRawData, response.data.historyData.rawData);
                    if (response.data.historyData.rawData?.['T_在庫集計']) refreshInventoryUI();
                    saveHistoryToCache(lastRawData, true);

                    const processed = processClientData(lastRawData, scope);
                    lastHistoryData = processed;
                } else {
                    // フォールバック（旧形式の場合）
                    if (scope === 'essential') {
                        lastHistoryData = response.data.historyData;
                    } else {
                        if (response.data.historyData.history) {
                            lastHistoryData.history = Object.assign({}, lastHistoryData.history, response.data.historyData.history);
                        }
                    }
                }

                renderAllHistory(lastHistoryData);

                const activeTab = document.querySelector('.nav-item.active');
                if (activeTab && activeTab.getAttribute('data-target') === 'ledger') {
                    renderLedger();
                }

                attachHistoryListeners();
                return response.data;
            } else {
                throw new Error(response.message || "API側からエラーが返されました");
            }
        } catch (e) {
            console.error("Failed to init system:", e);
            alert("データの取得中にエラーが発生しました。\nスコープ: " + scope + "\n詳細: " + e.message);
            throw e; // 上位のcatchに渡す
        }
    }


    /**
     * 二次元配列をオブジェクトに変換する
     */
    function convertRawToObjects(raw) {
        if (!Array.isArray(raw) || raw.length < 1 || !Array.isArray(raw[0])) {
            console.warn("Invalid raw data format for conversion:", raw);
            return [];
        }
        const headers = raw[0].map(h => (h ? h.toString().trim() : ""));
        // 有効なヘッダーがない場合は空を返す
        if (headers.every(h => h === "")) return [];

        return raw.slice(1).filter(r => Array.isArray(r) && r.some(v => v !== "" && v !== null && v !== undefined)).map(r => {
            const obj = {};
            headers.forEach((h, i) => { if (h) obj[h] = r[i]; });
            return obj;
        });
    }

    /**
     * クライアント側でのデータ集計とフィルタリング
     */
    function parseRecentActivityDate_(value) {
      if (Object.prototype.toString.call(value) === '[object Date]') {
        return Number.isFinite(value.getTime()) ? new Date(value.getTime()) : null;
      }
      if (typeof value !== 'string') return null;
      const match = value.trim().match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2})(?:\.(\d{1,3}))?)?(Z|[+-]\d{2}:\d{2})?)?$/);
      if (!match) return null;
      const [, year, month, day, hour = '0', minute = '0', second = '0', fraction = '', zone] = match;
      const values = [Number(year), Number(month) - 1, Number(day), Number(hour), Number(minute), Number(second), Number(fraction.padEnd(3, '0'))];
      const check = new Date(Date.UTC(...values));
      const actual = [check.getUTCFullYear(), check.getUTCMonth(), check.getUTCDate(), check.getUTCHours(), check.getUTCMinutes(), check.getUTCSeconds(), check.getUTCMilliseconds()];
      if (values.some((value, index) => value !== actual[index])) return null;
      if (!zone) return new Date(check.getTime() - 9 * 60 * 60 * 1000);
      const iso = year + '-' + month.padStart(2, '0') + '-' + day.padStart(2, '0') + 'T' + hour.padStart(2, '0') + ':' + minute + ':' + second + '.' + fraction.padEnd(3, '0') + zone;
      const result = new Date(iso);
      return Number.isFinite(result.getTime()) ? result : null;
    }

    function createRecentAction(sheetName, row, now = new Date()) {
        const info = { 'T_仕入': ['purchase', '仕入ID'], 'T_経費': ['expense', '経費ID'],
            'T_製造': ['manufacturing', '製造ID'], 'T_販売': ['sales', '販売ID'] }[sheetName];
        if (!info || !row[info[1]]) return null;
        let date = parseRecentActivityDate_(row['最終更新日']);
        const isUpdated = Boolean(date);
        if (!date) {
            for (const key of Object.keys(row)) {
                if (key === '最終更新日' || !key.includes('日')) continue;
                const candidate = parseRecentActivityDate_(row[key]);
                if (candidate && candidate <= now && (!date || candidate > date)) date = candidate;
            }
        }
        if (!date) return null;
        const japan = new Date(date.getTime() + 9 * 60 * 60 * 1000);
        const pad = value => String(value).padStart(2, '0');
        const day = pad(japan.getUTCMonth() + 1) + '/' + pad(japan.getUTCDate());
        const dateStr = isUpdated ? '更新：' + day + ' ' + pad(japan.getUTCHours()) + ':' + pad(japan.getUTCMinutes()) : '取引日：' + day;
        const price = parseFloat(row['価格'] || row['合計金額'] || row['販売価格'] || 0);
        return { type: info[0], id: row[info[1]], date, dateStr, isUpdated,
            itemName: row['品名'], amount: sheetName === 'T_製造' ? 0 : sheetName === 'T_販売' ? price : -price,
            status: String(row['ステータス'] || '').trim(), quantity: row['数量'] || row['製造数量'],
            buyer: sheetName === 'T_販売' ? row['売先'] : null };
    }

    function processClientData(rawData, scope) {
        console.time('Client:processClientData');
        const history = {};
        const summary = { purchase: 0, expense: 0, sales: 0, businessSales: 0, personalSales: 0, expectedSales: 0, completedSalesCount: 0 };
        const recentAll = [];
        const personalSalesByMonth = {};

        const now = new Date();
        const thisYear = now.getFullYear();
        const thisMonth = now.getMonth();
        const thresholdDate = new Date(); thresholdDate.setDate(now.getDate() - 40);
        const mThresholdDate = new Date(); mThresholdDate.setDate(now.getDate() - 180);

        // ステータスの優先度マップ作成 (シート名 -> ステータス名 -> 表示順)
        const statusPriorityMap = {};
        if (currentMasters['M_ステータス']) {
            currentMasters['M_ステータス'].forEach(s => {
                const func = s['対象機能'];
                const name = s['ステータス名称'];
                const order = parseInt(s['表示順']) || 999;
                if (!statusPriorityMap[func]) statusPriorityMap[func] = {};
                statusPriorityMap[func][name] = order;
            });
        }

        const tables = {
            'T_仕入': ['返品完了', '入庫済み', '入庫済', 'キャンセル'],
            'T_経費': ['完了', '返品完了', 'キャンセル'],
            'T_製造': ['完了', 'キャンセル'],
            'T_販売': ['完了', 'キャンセル']
        };

        for (const sheetName in rawData) {
            if (sheetName === 'T_帳簿') continue;

            const records = convertRawToObjects(rawData[sheetName]);
            const excludeList = tables[sheetName] || [];

            // 最新履歴は通常一覧の期間や統計用の日付の有無に依存させない。
            if (tables[sheetName]) records.forEach(row => {
                const action = createRecentAction(sheetName, row, now);
                if (action) recentAll.push(action);
            });

            // 履歴の期間フィルタに依存しない全体集計（個人用売上の全期間集計用）
            if (sheetName === 'T_販売') {
                records.forEach(r => {
                    const status = (r['ステータス'] || "").toString().trim();
                    if (status === '完了' && (r['管理区分'] == 1 || r['管理対象外'] == 1)) {
                        const price = parseFloat(r['価格'] || r['合計金額'] || r['販売価格'] || 0);
                        const cDateStr = r['取引完了日'] || r['販売開始日'] || "";
                        const cDate = new Date(cDateStr);
                        if (!isNaN(cDate.getTime())) {
                            const ym = `${cDate.getFullYear()}-${String(cDate.getMonth() + 1).padStart(2, '0')}`;
                            personalSalesByMonth[ym] = (personalSalesByMonth[ym] || 0) + price;
                        }
                    }
                });
            }

            // フィルタリング（期間とステータス）
            const filtered = records.filter(r => {
                const status = (r['ステータス'] || "").toString().trim();

                // 終了済みステータスの判定
                let isFinished = excludeList.includes(status);

                // 未完了（進行中）の案件は、期間に関わらずすべて表示する
                if (!isFinished) return true;

                // 完了済みのものは、完了日等の日付ベースで期間チェック
                const dateVal = r['入庫日'] || r['完了日'] || r['取引完了日'] || r['仕入日'] || r['製造完了日'] || r['販売開始日'] || r['製造開始日'] || "";
                const d = new Date(dateVal);
                if (isNaN(d.getTime())) return true;

                if (sheetName === 'T_製造') {
                    return d >= mThresholdDate; // 製造の完了分は180日
                }
                return d >= thresholdDate; // その他は40日
            });

            // 統計計算（今月の集計用）
            filtered.forEach(r => {
                const status = (r['ステータス'] || "").toString().trim();
                // 集計用には、完了日よりも「発生日（注文日や登録日）」を優先する（今月の活動として計上するため）
                const dateVal = r['注文日'] || r['登録日'] || r['日付'] || r['仕入日'] || r['開始日'] || r['製造開始日'] || r['販売開始日'] || r['完了日'] || "";
                const d = new Date(dateVal);
                if (isNaN(d.getTime())) return;

                const isThisMonth = d.getFullYear() === thisYear && d.getMonth() === thisMonth;
                const price = parseFloat(r['価格'] || r['合計金額'] || r['販売価格'] || 0);

                if (sheetName === 'T_販売' && status === '完了') {
                    // 販売は「取引完了日」ベースで今月かどうかを判定（開始日が先月でも完了が今月なら今月の売上）
                    const compDate = new Date(r['取引完了日'] || dateVal);
                    if (!isNaN(compDate.getTime()) && compDate.getFullYear() === thisYear && compDate.getMonth() === thisMonth) {
                        const isPersonal = (r['管理区分'] == 1 || r['管理対象外'] == 1);
                        if (isPersonal) summary.personalSales += price;
                        else summary.businessSales += price;
                        summary.sales += price;
                        summary.completedSalesCount++;
                    }
                } else if (isThisMonth) {
                    // 仕入と経費は発生日（dateVal）ベース
                    if (sheetName === 'T_仕入' && (status === '入庫済み' || status === '入庫済')) {
                        summary.purchase += price;
                    } else if (sheetName === 'T_経費' && status === '完了') {
                        summary.expense += price;
                    }
                }

                // 売上見込みの計算（進行中の販売、または今月完了した販売）
                if (sheetName === 'T_販売' && status !== 'キャンセル') {
                    if (status !== '完了') {
                        summary.expectedSales += price; // 進行中
                    } else {
                        // 完了の場合は今月の売上のみを見込みに含める
                        const compDate = new Date(r['取引完了日'] || "");
                        if (!isNaN(compDate.getTime()) && compDate.getFullYear() === thisYear && compDate.getMonth() === thisMonth) {
                            summary.expectedSales += price;
                        }
                    }
                }

            });

            const funcMap = { 'T_仕入': '仕入', 'T_経費': '経費', 'T_製造': '製造', 'T_販売': '販売' };
            const priorities = statusPriorityMap[funcMap[sheetName]] || {};

            history[sheetName] = filtered
                .filter(r => !excludeList.includes((r['ステータス'] || "").toString().trim()))
                .sort((a, b) => {
                    // 1. ステータス優先度 (昇順: マスタの表示順)
                    const pA = priorities[(a['ステータス'] || "").toString().trim()] || 999;
                    const pB = priorities[(b['ステータス'] || "").toString().trim()] || 999;
                    if (pA !== pB) return pA - pB;

                    // 2. 日付 (昇順: 古い順)
                    const dA = new Date(a['入庫日'] || a['完了日'] || a['取引完了日'] || a['仕入日'] || a['製造完了日'] || a['販売開始日'] || a['製造開始日'] || 0);
                    const dB = new Date(b['入庫日'] || b['完了日'] || b['取引完了日'] || b['仕入日'] || b['製造完了日'] || b['販売開始日'] || b['製造開始日'] || 0);
                    return dA - dB;
                });
        }

        const recentActions = recentAll
            .sort((a, b) => b.date - a.date)
            .slice(0, 5);

        // T_帳簿の個人レコード（事業/個人 == 1）をpersonalSalesByMonthにマージ集計
        if (rawData['T_帳簿']) {
            const ledgerList = convertRawToObjects(rawData['T_帳簿']);
            const ledgerPersonalByMonth = {};
            ledgerList.forEach(r => {
                if (String(r['事業/個人']).trim() === '1') {
                    const price = parseFloat(r['売上'] || 0);
                    const d = new Date(r['日付']);
                    if (!isNaN(d.getTime())) {
                        const ym = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
                        ledgerPersonalByMonth[ym] = (ledgerPersonalByMonth[ym] || 0) + price;
                    }
                }
            });
            // T_帳簿に個人データがある月はT_帳簿の値を優先採用
            for (const ym in ledgerPersonalByMonth) {
                personalSalesByMonth[ym] = ledgerPersonalByMonth[ym];
            }
        }

        console.timeEnd('Client:processClientData');
        return {
            history: history,
            summary: summary,
            ledger: convertRawToObjects(rawData['T_帳簿']),
            recentActions: recentActions,
            personalSalesByMonth: personalSalesByMonth
        };
    }

    function formatDate(date) {
        const y = date.getFullYear();
        const m = String(date.getMonth() + 1).padStart(2, '0');
        const d = String(date.getDate()).padStart(2, '0');
        return `${y}/${m}/${d}`;
    }

    /**
     * マスタデータのキャッシュ処理
     */
    function loadMastersFromCache() {
        try {
            if (localStorage.getItem('inventory_cache_state') === 'pending') return;
            const cached = localStorage.getItem('inventory_masters_id_lookup_cache');
            if (cached) {
                currentMasters = JSON.parse(cached);
                console.log("Masters loaded from cache.");
                buildDynamicUI(currentMasters);
            }
        } catch (e) {
            console.warn("Failed to load cache:", e);
        }
    }

    function saveMastersToCache(masters, fromRead = false) {
        scheduleDisplayCache_(fromRead);
    }

    /**
     * 履歴データのキャッシュ処理 (Proposal 43)
     */
    function loadHistoryFromCache() {
        try {
            if (localStorage.getItem('inventory_cache_state') === 'pending') return false;
            const cached = localStorage.getItem('inventory_history_id_lookup_cache');
            if (cached) {
                lastRawData = JSON.parse(cached);
                console.log("History loaded from cache.");
                lastHistoryData = processClientData(lastRawData, 'all');
                renderAllHistory(lastHistoryData);
                
                const activeTab = document.querySelector('.nav-item.active');
                if (activeTab && activeTab.getAttribute('data-target') === 'ledger') {
                    if (typeof renderLedger === 'function') renderLedger();
                }
                const cachedNotices = localStorage.getItem('inventory_notices_cache');
                if (cachedNotices) {
                    try { notices?.init(JSON.parse(cachedNotices)); } catch (_) {}
                }
                return true;
            }
        } catch (e) {
            console.warn("Failed to load history cache:", e);
        }
        return false;
    }

    function saveHistoryToCache(rawData, fromRead = false) {
        scheduleDisplayCache_(fromRead);
    }

    // 同じ応答内の履歴・在庫・マスタ保存を一度にまとめる。業務入力は保存しない。
    function scheduleDisplayCache_(fromRead = false) {
        if (!fromRead) displayAcceptedSequence_ = ++displayRequestSequence_;
        if (displayCacheQueued_) return;
        displayCacheQueued_ = true;
        queueMicrotask(() => {
            displayCacheQueued_ = false;
            persistDisplayCache_();
        });
    }

    function persistDisplayCache_() {
        try {
            // 画面用の在庫を正とし、次回の履歴再取得で古い在庫へ戻らないよう揃える。
            const stocks = currentMasters['T_在庫集計'];
            if (Array.isArray(stocks)) {
                const previousHeaders = lastRawData['T_在庫集計']?.[0];
                const headers = [...new Set([...(Array.isArray(previousHeaders) ? previousHeaders : []), ...stocks.flatMap(row => Object.keys(row))])];
                lastRawData['T_在庫集計'] = [headers, ...stocks.map(row => headers.map(key => row[key] ?? ''))];
            }
            const masters = JSON.stringify(currentMasters), history = JSON.stringify(lastRawData);
            const masterChanged = localStorage.getItem('inventory_masters_id_lookup_cache') !== masters;
            const historyChanged = localStorage.getItem('inventory_history_id_lookup_cache') !== history;
            if (!masterChanged && !historyChanged && localStorage.getItem('inventory_cache_state') !== 'pending') return;
            // 一方だけ保存できた場合は、次回起動で不整合な組を表示しない。
            localStorage.setItem('inventory_cache_state', 'pending');
            if (masterChanged) localStorage.setItem('inventory_masters_id_lookup_cache', masters);
            if (historyChanged) localStorage.setItem('inventory_history_id_lookup_cache', history);
            localStorage.setItem('inventory_cache_state', 'ready');
        } catch (e) {
            console.warn('Failed to save display cache:', e);
            if (!displayCacheWarning_) {
                displayCacheWarning_ = true;
                showToast('画面は更新されましたが、次回起動用の保存ができませんでした。次回は同期後の情報を確認してください。', 'error');
            }
        }
    }

    function renderAllHistory(data) {
        console.time('Client:renderAllHistory');
        const history = data.history || {};
        const summary = data.summary || {};

        // サマリー金額の更新
        const pTotal = document.getElementById('purchase-monthly-total');
        if (pTotal) pTotal.textContent = `¥${Math.round(summary.purchase || 0).toLocaleString()}`;
        const eTotal = document.getElementById('expense-monthly-total');
        if (eTotal) eTotal.textContent = `¥${Math.round(summary.expense || 0).toLocaleString()}`;
        const sTotal = document.getElementById('sales-monthly-total');
        if (sTotal) {
            const businessSales = summary.businessSales || 0;
            const totalSales = summary.sales || 0;
            const personalSales = summary.personalSales || 0;
            if (personalSales > 0) {
                sTotal.innerHTML = `¥${Math.round(businessSales).toLocaleString()}<span style="font-size:0.75em;color:var(--text-muted);margin-left:4px;">(¥${Math.round(totalSales).toLocaleString()})</span>`;
            } else {
                sTotal.textContent = `¥${Math.round(businessSales).toLocaleString()}`;
            }
        }

        const sExpected = document.getElementById('sales-expected-total');
        if (sExpected) sExpected.textContent = `¥${Math.round(summary.expectedSales || 0).toLocaleString()}`;

        const sCompleted = document.getElementById('sales-completed-count');
        if (sCompleted) sCompleted.textContent = (summary.completedSalesCount || 0);

        renderHistoryCards('purchase', history['T_仕入']);
        renderHistoryCards('expense', history['T_経費']);
        renderHistoryCards('manufacturing', history['T_製造']);
        renderHistoryCards('sales', history['T_販売']);

        // ナビゲーションバッジの更新
        updateNavBadges();

        // 帳簿(ダッシュボード)がアクティブなら再描画し、在庫アラートの状態(製造中/仕入中)を最新にする
        const activeTab = document.querySelector('.nav-item.active');
        if (activeTab && activeTab.getAttribute('data-target') === 'ledger') {
            renderLedger();
        }
        // 履歴の更新後、通常の現在庫カードにも最新の進行中数量を反映する。
        // 棚卸入力中のカードは再生成せず、入力内容と操作位置を維持する。
        if (activeTab?.getAttribute('data-target') === 'inventory' && !isStocktakeMode) applyStockFilters();
    }

    function setupHistoryFilters() {
        for (const [tab, sheet] of Object.entries(historySheets)) {
            const panel = document.getElementById(tab + "-history-filter");
            const clear = document.querySelector(".history-filter-clear[data-history-tab=" + tab + "]");
            if (!panel || !clear) continue;
            const fields = [...panel.querySelectorAll("input, select")];
            const redraw = () => renderHistoryCards(tab, lastHistoryData?.history?.[sheet]);
            panel.querySelector(".history-filter-apply").onclick = () => {
                const filter = Object.fromEntries(fields.map(field => [field.name, field.value.trim()]));
                if (filter.from && filter.to && filter.from > filter.to) {
                    alert("終了日は開始日以降を指定してください。");
                    return;
                }
                historyFilters.set(tab, filter);
                panel.open = false;
                redraw();
            };
            clear.onclick = () => {
                historyFilters.delete(tab);
                fields.forEach(field => { field.value = ""; });
                panel.open = false;
                redraw();
            };
        }
    }

    function bulkStatusSpec_(scope) {
      const specs = {
        purchase: { sheet: 'T_仕入', id: '仕入ID', prefix: 'P', feature: '仕入',
          ranks: { '購入予定': 0, '注文済み': 1, '仕入中': 1, '入庫済み': 2, '入庫済': 2 },
          targets: ['注文済み', '入庫済み', '入庫済'], dates: { '注文済み': '仕入日', '入庫済み': '入庫日', '入庫済': '入庫日' } },
        manufacturing: { sheet: 'T_製造', id: '製造ID', prefix: 'M', feature: '製造',
          ranks: { '製造開始': 0, '製造中': 1, 'テスト中': 2, '梱包中': 3, '完了': 4 },
          targets: ['製造中', 'テスト中', '梱包中', '完了'], dates: { '製造中': '製造着手日', 'テスト中': 'テスト開始日', '梱包中': '梱包開始日', '完了': '製造完了日' } },
        sales: { sheet: 'T_販売', id: '販売ID', prefix: 'S', feature: '販売',
          ranks: { '入金待ち': 0, '取引開始': 1, '受注': 1, '開始': 1, '発送済み': 2, '受取済み': 3, '完了': 4 },
          targets: ['取引開始', '受注', '発送済み', '受取済み', '完了'], dates: { '発送済み': '発送日', '受取済み': '受取日', '完了': '取引完了日' } },
        expense: { sheet: 'T_経費', id: '経費ID', prefix: 'E', feature: '経費',
          ranks: { '購入予定': 0, '注文済み': 1, '完了': 2 },
          targets: ['注文済み', '完了'], dates: { '完了': '完了日' } }
      };
      return specs[scope] || null;
    }

    function prepareBulkStatusChange_(scope, row, target, date) {
      const spec = bulkStatusSpec_(scope);
      if (!spec || !spec.targets.includes(target)) throw new Error('対象外の変更先です。');
      if (!/^\d{4}-\d{2}-\d{2}$/.test(date || '') || !Number.isFinite(Date.parse(date)) || new Date(date).toISOString().slice(0, 10) !== date) throw new Error('日付を正しく指定してください。');
      const old = String(row['ステータス'] || '').trim();
      if (!Number.isFinite(spec.ranks[old]) || ['完了', '入庫済み', '入庫済'].includes(old)) throw new Error('完了済み・取消済み等の履歴は対象外です。');
      if (spec.ranks[target] <= spec.ranks[old]) throw new Error('同じ状態・前の状態への変更は対象外です。');
      if (scope === 'purchase' && old === '購入予定' && target !== '注文済み') throw new Error('購入予定は先に実購入日を指定して注文済みへ変更してください。');
      if (scope === 'sales' && target === '完了' && old !== '受取済み') throw new Error('販売の完了は受取済みの履歴が対象です。');
      if (scope === 'sales' && old === '入金待ち' && !['取引開始', '受注'].includes(target)) throw new Error('入金待ちは先に取引開始へ変更してください。');
      const required = fields => fields.forEach(field => {
        if (row[field] === undefined || row[field] === null || String(row[field]).trim() === '') throw new Error(field + 'が未入力です。個別に保存してください。');
      });
      required(['品名', '数量']);
      if (!Number.isFinite(Number(row['数量'])) || Number(row['数量']) < 1) throw new Error('数量を確認してください。');
      const money = (value, label, positive = false) => {
        if (value === '' || value === null || value === undefined || !Number.isFinite(Number(value)) || (positive ? Number(value) <= 0 : Number(value) < 0)) throw new Error(label + 'を確認してください。');
      };
      if (scope === 'purchase') {
        required(['仕入先', '支払方法', '区分']);
        money(row['価格'], '価格', true);
        if (!(old === '購入予定' && target === '注文済み')) required(['仕入日']);
      } else if (scope === 'expense') {
        required(['注文日', '購入先', '支払方法', '仕訳']);
        money(row['合計金額'], '合計金額', true);
      } else if (scope === 'manufacturing') {
        required(['製造開始日']);
        money(row['単価'], '単価');
      } else {
        required(['売先', '発送方法']);
        money(row['価格'] ?? row['販売価格'], '販売価格');
        money(row['送料'], '送料');
      }
      const dates = {};
      const field = spec.dates[target];
      const replacePurchaseDate = scope === 'purchase' && old === '購入予定' && target === '注文済み';
      if (field && (replacePurchaseDate || !row[field])) dates[field] = date;
      return { status: target, dates };
    }


    function getHistoryBulkState(tab) {
        if (!historyBulkState.has(tab)) historyBulkState.set(tab, {
            mode: false, selected: new Set(), busy: false, target: '',
            date: new Date().toLocaleDateString('sv-SE'), pending: null, results: [], preview: ''
        });
        return historyBulkState.get(tab);
    }

    function historyBulkStorageKey(tab) {
        return 'inventory_status_batch_v1_' + GAS_URL.split('/').slice(-2, -1)[0] + '_' + tab;
    }

    function getHistoryBulkReason(tab, row) {
        if (tab === 'manufacturing' && row['工程別数量']) {
            const s = mfClientState_(row);
            if (s.invalid || row['処理中情報'] || !s.started) return '工程数量・処理結果を確認してください。';
            if (['製造開始','製造中','テスト中','梱包中'].filter(k => s.counts[k] > 0).length > 1) return '工程が分かれています。個別に変更してください。';
        }
        const spec = bulkStatusSpec_(tab);
        const state = getHistoryBulkState(tab);
        const id = String(row[spec.id] || '');
        if (!new RegExp('^' + spec.prefix + '[0-9]+$').test(id)) return 'IDを確認してください。';
        if (state.results.some(result => result.id === id && ['review', 'blocked'].includes(result.state))) return '以前の更新結果を照合してください。';
        const status = String(row['ステータス'] || '').trim();
        if (!Number.isFinite(spec.ranks[status]) || ['完了', '入庫済み', '入庫済'].includes(status)) return '完了済み・取消済み等の履歴は対象外です。';
        if (state.target) {
            try { prepareBulkStatusChange_(tab, row, state.target, state.date); }
            catch (error) { return error.message; }
        }
        return '';
    }

    function updateHistoryBulkControls(tab) {
        const root = document.getElementById(tab + '-bulk-controls');
        if (!root) return;
        const state = getHistoryBulkState(tab);
        const spec = bulkStatusSpec_(tab);
        const query = name => root.querySelector('[data-bulk="' + name + '"]');
        const savedTarget = state.target;
        const active = (currentMasters['M_ステータス'] || []).filter(row => row['使用FLG'] == 1 && row['対象機能'] === spec.feature).map(row => row['ステータス名称']);
        const targets = spec.targets.filter(value => active.includes(value));
        query('target').replaceChildren(new Option('変更先を選択', ''), ...targets.map(value => new Option(value, value)));
        if (savedTarget && !targets.includes(savedTarget)) query('target').appendChild(new Option(savedTarget, savedTarget));
        query('target').value = savedTarget;
        query('date').value = state.date;
        const field = spec.dates[state.target];
        query('date-label').textContent = tab === 'purchase' && state.target === '注文済み' ? '実購入日（仕入日を置換）' : field ? field + '（空欄のみ設定）' : state.target ? '日付の変更なし' : '変更日';
        query('enter').hidden = state.mode;
        query('body').hidden = !state.mode;
        query('count').textContent = '選択：' + state.selected.size + '件 ／ 最大20件';
        query('check').textContent = state.selected.size + '件の変更内容を確認する';
        for (const button of root.querySelectorAll('button')) button.disabled = state.busy || Boolean(state.pending);
        query('target').disabled = query('date').disabled = state.busy || Boolean(state.pending);
        query('date').disabled ||= Boolean(state.target && !field);
        query('check').disabled ||= !state.selected.size || !state.target;
        query('retry').hidden = !state.pending;
        query('retry').disabled = state.busy;
    }

    function showHistoryBulkResults(tab, message = '') {
        const root = document.getElementById(tab + '-bulk-controls');
        const state = getHistoryBulkState(tab);
        const resultBox = root.querySelector('[data-bulk="result"]');
        resultBox.textContent = message;
        const labels = { updated: '更新済み', skipped: '対象外', blocked: '要確認', review: '要確認', waiting: '未実行' };
        for (const result of state.results) {
            const item = document.createElement('div');
            item.textContent = result.id + '：' + (labels[result.state] || '要確認') + (result.reason ? ' — ' + result.reason : '');
            resultBox.appendChild(item);
        }
    }

    function setupHistoryBulkStatus() {
        for (const tab of ['purchase', 'manufacturing', 'sales', 'expense']) {
            const root = document.getElementById(tab + '-bulk-controls');
            if (!root) continue;
            const state = getHistoryBulkState(tab);
            try {
                const saved = JSON.parse(localStorage.getItem(historyBulkStorageKey(tab)) || 'null');
                if (saved?.scope === tab && Array.isArray(saved.items) && saved.items.length <= 20) {
                    state.pending = saved; state.mode = true; state.target = saved.target; state.date = saved.date;
                }
            } catch (_) {}
            root.innerHTML = `
                <button type="button" data-bulk="enter" class="history-bulk-button">一括選択</button>
                <div data-bulk="body" hidden>
                    <div class="history-bulk-actions"><button type="button" data-bulk="all" class="history-bulk-button">表示中から選択</button><button type="button" data-bulk="exit" class="history-bulk-button">選択を終了</button></div>
                    <p data-bulk="count" class="history-bulk-count"></p>
                    <div class="history-inputs-grid">
                        <div class="input-group mini"><label for="${tab}-bulk-target">変更先</label><select id="${tab}-bulk-target" data-bulk="target"></select></div>
                        <div class="input-group mini"><label for="${tab}-bulk-date" data-bulk="date-label">変更日</label><input id="${tab}-bulk-date" data-bulk="date" type="date"></div>
                    </div>
                    <p class="history-bulk-hint">同じ日付で変更する履歴を選択してください。既存の日付は維持します。購入予定から注文済みへ変更する仕入日は置き換えます。</p>
                    <button type="button" data-bulk="check" class="history-bulk-button history-bulk-primary">変更内容を確認する</button>
                    <div data-bulk="preview" class="history-bulk-preview" hidden></div>
                    <button type="button" data-bulk="retry" class="history-bulk-button" hidden>送信済みの更新結果を確認する</button>
                </div>
                <div data-bulk="result" class="history-bulk-result" role="status"></div>`;
            const query = name => root.querySelector('[data-bulk="' + name + '"]');
            const redraw = () => renderHistoryCards(tab, lastHistoryData?.history?.[historySheets[tab]]);
            const invalidate = () => { state.preview = ''; query('preview').hidden = true; };
            query('enter').onclick = () => { if (state.busy || state.pending) return; state.mode = true; state.selected.clear(); invalidate(); redraw(); };
            query('exit').onclick = () => { if (state.busy || state.pending) return; state.mode = false; state.selected.clear(); invalidate(); redraw(); };
            query('all').onclick = () => {
                if (state.busy || state.pending) return;
                for (const row of filterHistoryRows(tab, lastHistoryData?.history?.[historySheets[tab]] || [], historyFilters.get(tab) || {})) {
                    if (state.selected.size >= 20) break;
                    if (!getHistoryBulkReason(tab, row)) state.selected.add(String(row[bulkStatusSpec_(tab).id]));
                }
                invalidate(); redraw();
            };
            query('target').onchange = () => { state.target = query('target').value; invalidate(); redraw(); };
            query('date').onchange = () => { state.date = query('date').value; invalidate(); redraw(); };
            const makeBatch = () => {
                const spec = bulkStatusSpec_(tab);
                const rows = filterHistoryRows(tab, lastHistoryData?.history?.[spec.sheet] || [], historyFilters.get(tab) || {});
                return { scope: tab, target: state.target, date: state.date, items: rows.filter(row => state.selected.has(String(row[spec.id])))
                    .map(row => ({ id: String(row[spec.id]), status: String(row['ステータス'] || '').trim(), ...(tab === 'manufacturing' && row['工程別数量'] ? {rev:mfClientState_(row).rev} : {}) })) };
            };
            query('check').onclick = () => {
                if (state.busy || state.pending || !state.target || !state.selected.size) return;
                const batch = makeBatch();
                const rows = lastHistoryData?.history?.[historySheets[tab]] || [];
                const spec = bulkStatusSpec_(tab);
                try {
                    if (tab === 'manufacturing') {
                        const modes=batch.items.map(item => Boolean(rows.find(row=>String(row[spec.id])===item.id)?.['工程別数量']));
                        if(modes.some(Boolean)&&!modes.every(Boolean)) throw Error('従来方式と新方式を分けて選択してください。');
                    }
                    const changes = batch.items.map(item => {
                        const row = rows.find(row => String(row[spec.id]) === item.id);
                        const updates = prepareBulkStatusChange_(tab, row, batch.target, batch.date);
                        return { row, item, updates };
                    });
                    state.preview = JSON.stringify(batch);
                    query('preview').replaceChildren();
                    for (const change of changes) {
                        const line = document.createElement('p');
                        const dates = Object.entries(change.updates.dates).map(([field, value]) => field + '：' + value).join(' ／ ');
                        line.textContent = change.item.id + ' ' + change.row['品名'] + '：' + change.item.status + ' → ' + batch.target + (dates ? ' ／ ' + dates : ' ／ 既存の日付を維持');
                        query('preview').appendChild(line);
                    }
                    const execute = document.createElement('button');
                    execute.type = 'button'; execute.className = 'history-bulk-button history-bulk-primary';
                    execute.textContent = 'この内容で' + batch.items.length + '件を更新する';
                    execute.onclick = () => {
                        if (state.busy || state.pending || state.preview !== JSON.stringify(makeBatch())) return;
                        batch.requestId = Array.from(crypto.getRandomValues(new Uint8Array(16)), value => value.toString(16).padStart(2, '0')).join('');
                        try { localStorage.setItem(historyBulkStorageKey(tab), JSON.stringify(batch)); }
                        catch (_) { showHistoryBulkResults(tab, '端末に更新内容を保存できないため、送信を中止しました。'); return; }
                        state.pending = batch;
                        send();
                    };
                    query('preview').appendChild(execute);
                    query('preview').hidden = false;
                } catch (error) { showHistoryBulkResults(tab, error.message); }
            };
            async function send() {
                if (state.busy || !state.pending) return;
                state.busy = true; invalidate(); updateHistoryBulkControls(tab); redraw();
                setButtonBusy_(query('retry'), true, '保存中…');
                try {
                    const response = await fetchAPI('updateStatusesBulk', { batch: state.pending });
                    if (response.status === 'rejected' && response.safeToEdit) {
                        localStorage.removeItem(historyBulkStorageKey(tab));
                        state.pending = null; state.target = ''; state.selected.clear();
                        showHistoryBulkResults(tab, response.message);
                        return;
                    }
                    if (response.status !== 'success') throw new Error(response.message || '更新結果が不明です。');
                    state.results = response.results;
                    // 保存済み送信内容を削除できるまでは、新しいバッチを作らない。
                    localStorage.removeItem(historyBulkStorageKey(tab));
                    state.pending = null; state.selected.clear();
                    showHistoryBulkResults(tab, '更新結果');
                    const updated=state.results.filter(result=>result.state==='updated').length;
                    if(state.results.every(result=>result.state==='updated'))showToast(updated+'件のステータスを変更しました');
                } catch (error) {
                    showHistoryBulkResults(tab, error.message + ' 同じ送信内容で結果を確認してください。在庫・帳簿の確認が必要な履歴は再実行しません。');
                } finally {
                    try { await initSystem('all'); } catch (_) { showToast('履歴の更新に失敗しました。同期してください。', 'error'); }
                    state.busy = false; redraw(); updateHistoryBulkControls(tab);
                    setButtonBusy_(query('retry'), false);updateHistoryBulkControls(tab);
                }
            }
            query('retry').onclick = send;
            updateHistoryBulkControls(tab);
            if (state.pending) showHistoryBulkResults(tab, '送信済みの更新があります。同じ内容で結果を確認してください。');
        }
    }

    function filterHistoryRows(tab, data, filter) {
        const text = value => String(value ?? "").trim();
        const normalize = value => text(value).normalize("NFKC").toLowerCase();
        const keyword = normalize(filter.keyword);
        return data.filter(row => {
            if (filter.status && text(row["ステータス"]) !== filter.status && !(tab === 'manufacturing' && row['工程別数量'] && mfClientState_(row)?.counts?.[filter.status] > 0)) return false;
            const name = row["品名"] || row["完成品名"];
            if (filter.item && text(name) !== filter.item) return false;
            if (filter.buyer && text(row["売先"]) !== filter.buyer) return false;
            const vendor = tab === "purchase" ? row["仕入先"] : row["購入先"];
            if (keyword && ![name, vendor].some(value => normalize(value).includes(keyword))) return false;
            if (!filter.from && !filter.to) return true;
            const dates = { purchase: row["仕入日"] || row["発注日"], expense: row["登録日"] || row["注文日"],
                manufacturing: row["製造開始日"], sales: row["販売開始日"] || row["取引開始日"] };
            const date = formatISODate(dates[tab]);
            return Boolean(date) && (!filter.from || date >= filter.from) && (!filter.to || date <= filter.to);
        });
    }

    function updateHistoryFilterOptions(tab, data, filter) {
        const panel = document.getElementById(tab + "-history-filter");
        if (!panel) return;
        const columns = { status: row => row["ステータス"], item: row => row["品名"] || row["完成品名"], buyer: row => row["売先"] };
        for (const select of panel.querySelectorAll("select")) {
            const selected = panel.open ? select.value : filter[select.name] || "";
            const values = new Set(data.map(row => String(columns[select.name](row) ?? "").trim()).filter(Boolean));
            if (tab === 'manufacturing' && select.name === 'status') {
                for (const row of data) if (row['工程別数量']) {
                    const state = mfClientState_(row);
                    for (const [stage,quantity] of Object.entries(state.counts || {})) if (quantity > 0) values.add(stage);
                }
            }
            if (selected) values.add(selected);
            select.replaceChildren(new Option("すべて", ""), ...[...values].sort().map(value => new Option(value, value)));
            select.value = selected;
        }
    }

    function updateNavBadges() {
        if (!lastHistoryData) return;

        const history = lastHistoryData.history || {};

        // 各タブの未完了カウント定義
        const counts = {
            purchase: (history['T_仕入'] || []).filter(r =>
                !['入庫済み', '返金済み', '返品完了', 'キャンセル'].includes(r['ステータス'])
            ).length,
            expense: (history['T_経費'] || []).filter(r =>
                !['完了', '返金済み', '返品完了', 'キャンセル'].includes(r['ステータス'])
            ).length,
            manufacturing: (history['T_製造'] || []).filter(r =>
                !['完了', 'キャンセル'].includes(r['ステータス'])
            ).length,
            sales: (history['T_販売'] || []).filter(r =>
                !['完了', 'キャンセル'].includes(r['ステータス'])
            ).length
        };

        // 帳簿（在庫アラート）のカウント
        if (currentMasters && currentMasters['T_在庫集計']) {
            counts.ledger = currentMasters['T_在庫集計'].filter(p => {
                const stock = parseFloat(p['現在庫数']) || 0;
                const threshold = parseFloat(p['閾値']) || 0;
                const useFlag = parseInt(p['使用FLG']) !== 0; // 0以外（1や空）は有効
                // 閾値が0のものはアラート対象外とする（表示側のロジックに合わせる）
                return threshold > 0 && useFlag && stock <= threshold;
            }).length;
        }

        // DOMに反映
        const navItems = document.querySelectorAll('.nav-item');
        navItems.forEach(item => {
            const target = item.getAttribute('data-target');
            const badge = item.querySelector('.nav-badge');
            if (!badge) return;

            const count = counts[target] || 0;
            if (count > 0) {
                badge.textContent = count > 99 ? '99+' : count;
                badge.classList.add('visible');
            } else {
                badge.classList.remove('visible');
                // アニメーション完了後にテキストをクリア
                setTimeout(() => { if (!badge.classList.contains('visible')) badge.textContent = ''; }, 200);
            }
        });
        console.timeEnd('Client:renderAllHistory');
    }

    /**
     * API通信の共通処理 (GAS本番環境とローカル環境を自動判別)
     */
    async function fetchAPI(action, payload = {}) {
        // 更新開始時と終了時に破棄し、処理中の古い検索応答も採用しない。
        const invalidate = action === 'getInitData' || (!/^(get|preview)/.test(action) && !['checkAuth','startSession','searchHistory','searchHistoryPage','exportLedgerReport'].includes(action));
        if (invalidate) invalidateHistorySearch_();
        try { return await sendAPIRequest_(action, payload); }
        finally { if (invalidate) invalidateHistorySearch_(); }
    }

    async function sendAPIRequest_(action, payload = {}) {
        const bodyData = Object.assign({ action, key: currentAuthKey, sessionToken }, payload);

        if (!bodyData.key && !bodyData.sessionToken && action !== 'getInitData') {
            console.warn(`[fetchAPI] Warning: No auth key for action: ${action}`);
        }

        // GAS本番環境 (google.script.run が存在する場合)
        if (typeof google !== 'undefined' && google.script && google.script.run) {
            return new Promise((resolve, reject) => {
                google.script.run
                    .withSuccessHandler(res => {
                        if (!res) reject(new Error("Server returned null response"));
                        else if (action !== 'checkAuth' && res.status === 'error' && res.message.includes('Unauthorized')) {
                            handleUnauthorized();
                            reject(new Error(res.message));
                        }
                        else resolve(res);
                    })
                    .withFailureHandler(err => reject(new Error(err.message || "Server connection failed")))
                    .apiEntryPoint(bodyData);
            });
        }

        // ローカル環境 or フォールバック (fetch を使用)
        try {
            const response = await fetch(GAS_URL, {
                method: 'POST',
                body: JSON.stringify(bodyData)
            });

            if (!response.ok) {
                if (response.status === 401) {
                    handleUnauthorized();
                }
                throw new Error("Network response was not ok: " + response.status);
            }

            const result = await response.json();
            if (!['checkAuth', 'startSession', 'endSession'].includes(action) && result.status === 'error' && result.message.includes('Unauthorized')) {
                console.error(`[fetchAPI] Unauthorized error for action: ${action}`, result);
                handleUnauthorized();
            }
            return result;
        } catch (error) {
            console.error("Fetch Error:", error);
            throw error;
        }
    }

    /**
     * 認証エラー時の処理
     */
    function clearLoginSession() {
        notices?.reset();
        invalidateHistorySearch_();
        currentAuthKey = '';
        sessionToken = '';
        try {
            localStorage.removeItem(rememberedLoginKey);
        } catch {
            // 保存領域を使えない場合もメモリ上の認証情報は破棄する。
        }
    }

    async function restoreLoginSession() {
        if (!supportsRememberedLogin) return false;
        try {
            const saved = JSON.parse(localStorage.getItem(rememberedLoginKey));
            if (!saved || typeof saved.token !== 'string' || !(saved.expiresAt > Date.now())) {
                clearLoginSession();
                return false;
            }
            const result = await fetchAPI('checkAuth', { sessionToken: saved.token });
            if (result.status !== 'success') {
                if (result.message === 'Unauthorized') clearLoginSession();
                return false;
            }
            sessionToken = saved.token;
            return true;
        } catch {
            return false;
        }
    }

    function handleUnauthorized() {
        clearLoginSession();
        const appContainer = document.querySelector('.app-container');
        if (appContainer) appContainer.style.display = 'none';
        showLoginModal();
    }

    /**
     * ログインモーダルの表示
     */
    function showLoginModal() {
        const modal = document.getElementById('login-modal');
        if (modal) {
            modal.style.display = 'block';
            document.getElementById('login-password').focus();
        }
    }

    /**
     * ログイン関連のイベントハンドラ設定
     */
    function setupLoginHandlers(onFirstLogin) {
        const submitBtn = document.getElementById('login-submit-btn');
        const passwordInput = document.getElementById('login-password');
        const errorMsg = document.getElementById('login-error');

        if (!submitBtn || !passwordInput) return;

        const handleLogin = async () => {
            const password = passwordInput.value;
            if (!password || submitBtn.disabled) return;

            submitBtn.disabled = true;
            submitBtn.textContent = '認証中...';
            errorMsg.style.display = 'none';

            try {
                const remember = supportsRememberedLogin && rememberLogin.checked;
                const token = remember
                    ? Array.from(crypto.getRandomValues(new Uint8Array(32)), byte => byte.toString(16).padStart(2, '0')).join('')
                    : '';
                const result = await fetchAPI(remember ? 'startSession' : 'checkAuth', { key: password, sessionToken: token });

                if (result.status === 'success') {
                    // 認証成功
                    clearLoginSession();
                    if (remember) {
                        sessionToken = token;
                        try {
                            localStorage.setItem(rememberedLoginKey, JSON.stringify({ token, expiresAt: result.expiresAt }));
                        } catch {
                            showToast('この端末ではログイン状態を保存できません。', 'error');
                        }
                    } else {
                        currentAuthKey = password;
                    }
                    passwordInput.value = '';
                    document.getElementById('login-modal').style.display = 'none';

                    if (onFirstLogin) {
                        onFirstLogin();
                        onFirstLogin = null;
                    } else {
                        const appContainer = document.querySelector('.app-container');
                        if (appContainer) appContainer.style.display = 'flex';
                        await initSystem('all');
                    }
                } else {
                    errorMsg.textContent = result.message || 'パスワードが正しくありません';
                    errorMsg.style.display = 'block';
                }
            } catch (e) {
                console.error("Login error:", e);
                errorMsg.textContent = '通信エラーが発生しました';
                errorMsg.style.display = 'block';
            } finally {
                submitBtn.disabled = false;
                submitBtn.textContent = 'ログイン';
            }
        };

        if (submitBtn) submitBtn.onclick = handleLogin;
        if (passwordInput) {
            passwordInput.onkeypress = (e) => {
                if (e.key === 'Enter') handleLogin();
            };
        }
    }

    function setSideMenuOpen_(open, focusTarget) {
        const sideMenu = document.getElementById('side-menu');
        const openButton = document.getElementById('menu-open-btn');
        if (!sideMenu || !openButton) return;
        sideMenu.inert = !open;
        sideMenu.classList.toggle('open', open);
        document.getElementById('menu-overlay')?.classList.toggle('visible', open);
        openButton.setAttribute('aria-expanded', String(open));
        const target = focusTarget || (open ? document.getElementById('menu-close-btn') : openButton);
        target?.focus({ preventScroll: true });
    }

    function setupNavigation() {
        const navItems = document.querySelectorAll('.nav-item');
        const tabContents = document.querySelectorAll('.tab-content');

        if (navItems.length === 0) console.warn("No nav-items found");

        navItems.forEach(item => {
            item.addEventListener('click', () => {
                // Remove active classes
                navItems.forEach(nav => nav.classList.remove('active'));
                tabContents.forEach(tab => tab.classList.remove('active'));

                // Add active classes
                item.classList.add('active');
                const targetId = item.getAttribute('data-target');
                const targetTab = document.getElementById(`tab-${targetId}`);
                if (targetTab) {
                    targetTab.classList.add('active');
                }

                // 帳簿タブがアクティブになった際のレンダリング
                if (targetId === 'ledger') {
                    notices?.refresh();
                    renderLedger();
                }

                // 棚卸モード中に他タブへ移動したらモードを終了する
                if (targetId !== 'inventory' && isStocktakeMode) {
                    isStocktakeMode = false;
                    stocktakeData = Object.create(null);
                    const stocktakeBar = document.getElementById('stocktake-bar');
                    if (stocktakeBar) stocktakeBar.style.display = 'none';
                    const stocktakeToggle = document.getElementById('stocktake-mode-toggle');
                    if (stocktakeToggle) {
                        stocktakeToggle.classList.remove('active');
                        stocktakeToggle.innerHTML = '<ion-icon name="checkbox-outline"></ion-icon> 棚卸開始';
                    }
                }

                // Scroll to top
                const contentArea = document.getElementById('content-area');
                if (contentArea) contentArea.scrollTo({ top: 0, behavior: 'smooth' });
            });
        });
    }

    function setupToggleLogics() {
        // Sales Type Toggle
        const salesTypeRadios = document.querySelectorAll('input[name="sales-type"]');
        const productNameLabel = document.getElementById('product-name-label');
        const personalHint = document.querySelector('.personal-only');

        salesTypeRadios.forEach(radio => {
            radio.addEventListener('change', (e) => {
                const isPersonal = e.target.value === 'personal';
                const modeText = document.getElementById('sale-item-mode-text');
                if (modeText) {
                    modeText.textContent = isPersonal ?
                        '(個人用: 自由入力可能)' :
                        '(事業用: リストから選択のみ)';
                }
                if (personalHint) personalHint.style.display = isPersonal ? 'block' : 'none';
                toggleSaleItemInput(isPersonal);
            });
        });

        // Side Menu Logic (提案32)
        const sideMenu = document.getElementById('side-menu');
        const menuOverlay = document.getElementById('menu-overlay');
        const menuOpenBtn = document.getElementById('menu-open-btn');
        const menuCloseBtn = document.getElementById('menu-close-btn');

        menuOpenBtn?.addEventListener('click', () => setSideMenuOpen_(true));
        menuCloseBtn?.addEventListener('click', () => setSideMenuOpen_(false));
        menuOverlay?.addEventListener('click', () => setSideMenuOpen_(false));
        sideMenu?.addEventListener('keydown', (event) => {
            if (event.key === 'Escape') {
                event.preventDefault();
                event.stopPropagation();
                setSideMenuOpen_(false);
            } else if (event.key === 'Tab') {
                const buttons = [...sideMenu.querySelectorAll('button:not(:disabled)')]
                    .filter(button => button.getClientRects().length);
                const first = buttons[0];
                const last = buttons[buttons.length - 1];
                const boundary = event.shiftKey ? first : last;
                if (event.target === boundary) {
                    event.preventDefault();
                    (event.shiftKey ? last : first).focus();
                }
            }
        });

        // メニュー内アイテムのクリック処理
        const menuSettingsBtn = document.getElementById('menu-settings-btn');
        const menuMasterBtn = document.getElementById('menu-master-btn');
        const settingsModal = document.getElementById('settings-modal');

        if (menuSettingsBtn) {
            menuSettingsBtn.addEventListener('click', () => {
                if (settingsModal) {
                    settingsModal.classList.add('active');
                    renderMasterList('system');
                }
                setSideMenuOpen_(false, document.getElementById('settings-close-btn'));
            });
        }

        if (menuMasterBtn) {
            menuMasterBtn.addEventListener('click', () => {
                if (settingsModal) {
                    settingsModal.classList.add('active');
                    renderMasterList('master');
                }
                setSideMenuOpen_(false, document.getElementById('settings-close-btn'));
            });
        }

        const menuRebuildStockBtn = document.getElementById('menu-rebuild-stock-btn');
        if (menuRebuildStockBtn) {
            menuRebuildStockBtn.addEventListener('click', async () => {
                setSideMenuOpen_(false);

                if (!confirm('在庫の全再集計を実行しますか？\n(スプレッドシートの手修正内容が在庫合計に反映されます)')) return;

                setLoading(true, '在庫データを再計算中...');
                try {
                    const res = await fetchAPI('rebuildInventorySummary');
                    if (res.status === 'success') {
                        showToast(res.message, 'success');
                        // 再集計後に最新データを取得
                        await initSystem();
                    } else {
                        throw new Error(res.message);
                    }
                } catch (e) {
                    console.error("Rebuild error:", e);
                    showToast('再集計に失敗しました: ' + e.message, 'error');
                } finally {
                    setLoading(false);
                }
            });
        }

        // Sync Button
        const syncBtn = document.getElementById('sync-btn');
        if (syncBtn) {
            syncBtn.addEventListener('click', () => {
                const icon = syncBtn.querySelector('ion-icon');
                if (icon) icon.classList.add('spinning');
                setLoading(true, 'システムデータを同期中...');
                initSystem().then(() => {
                    if (icon) icon.classList.remove('spinning');
                    setLoading(false);
                }).catch(e => {
                    if (icon) icon.classList.remove('spinning');
                    setLoading(false);
                    showToast('同期に失敗しました', 'error');
                });
            });
        }

        // Ledger Switcher
        const switcherItems = document.querySelectorAll('.switcher-item');
        const dashboardView = document.getElementById('ledger-dashboard-view');
        const detailsView = document.getElementById('ledger-details-view');
        const inventoryAlerts = document.getElementById('inventory-alerts-container');

        switcherItems.forEach(item => {
            item.addEventListener('click', () => {
                switcherItems.forEach(si => si.classList.remove('active'));
                item.classList.add('active');

                const view = item.getAttribute('data-view');
                if (dashboardView && detailsView) {
                    dashboardView.style.display = (view === 'dashboard') ? 'block' : 'none';
                    detailsView.style.display = (view === 'dashboard') ? 'none' : 'block';
                }
                // 在庫アラートの表示切り替え（ダッシュボード時のみ）
                if (inventoryAlerts) {
                    inventoryAlerts.style.display = (view === 'dashboard') ? 'block' : 'none';
                }
                notices?.render();
                renderLedger(); // 切り替え時に再描画
            });
        });

        // Period Filters
        const dashboardsPeriod = document.getElementById('dashboard-period-select');
        const detailsPeriod = document.getElementById('details-period-select');
        [dashboardsPeriod, detailsPeriod].forEach(p => {
            if (p) p.addEventListener('change', () => renderLedger());
        });

        // Date & Quantity Defaults
        const todayStr = new Date().toISOString().split('T')[0];
        const dateInputs = ['purchase-date', 'expense-date', 'manufacturing-date', 'sales-date'];
        dateInputs.forEach(id => {
            const el = document.getElementById(id);
            if (el) el.value = todayStr;
        });

        const qtyInputs = ['buy-quantity', 'exp-quantity', 'make-quantity', 'sale-quantity'];
        qtyInputs.forEach(id => {
            const el = document.getElementById(id);
            if (el) el.value = id === 'sale-quantity' ? '1' : '';
        });

        // Inventory Search & Filter Logic
        const stockSearchInput = document.getElementById('stock-search-input');
        const stockSearchClear = document.getElementById('stock-search-clear');


        if (stockSearchInput && stockSearchClear) {
            stockSearchInput.addEventListener('input', (e) => {
                const term = e.target.value.trim();
                stockSearchClear.classList.toggle('visible', term.length > 0);
                applyStockFilters();
            });

            stockSearchClear.addEventListener('click', () => {
                stockSearchInput.value = '';
                stockSearchClear.classList.remove('visible');
                applyStockFilters();
            });
        }

        // All filter chip logic is in setupStockFilters

        // Transaction Buttons
        setupTransactionSubmitters();
        setupAutocompleteListeners();

        // Stocktake Mode Toggle
        const stocktakeToggle = document.getElementById('stocktake-mode-toggle');
        const stocktakeBar = document.getElementById('stocktake-bar');

        if (stocktakeToggle) {
            stocktakeToggle.addEventListener('click', () => {
                isStocktakeMode = !isStocktakeMode;
                stocktakeToggle.classList.toggle('active', isStocktakeMode);
                stocktakeToggle.innerHTML = isStocktakeMode ?
                    '<ion-icon name="close-outline"></ion-icon> 棚卸を終了' :
                    '<ion-icon name="checkbox-outline"></ion-icon> 棚卸開始';

                if (stocktakeBar) stocktakeBar.style.display = isStocktakeMode ? 'flex' : 'none';

                // 棚卸モード開始時にセッション状態をリセット
                stocktakeData = Object.create(null);
                stocktakeSession.verifiedItems.clear();

                // 再描画
                applyStockFilters();
                updateStocktakeSummary();
            });
        }

        // Add Material Modal Listeners (Proposal 15)
        const addMatClose = document.getElementById('add-material-close-btn');
        const addMatCancel = document.getElementById('add-material-cancel');
        const addMatSubmit = document.getElementById('add-material-submit');
        const addMatModal = document.getElementById('add-material-modal');

        if (addMatClose) addMatClose.addEventListener('click', () => addMatModal.classList.remove('active'));
        if (addMatCancel) addMatCancel.addEventListener('click', () => addMatModal.classList.remove('active'));
        if (addMatSubmit) {
            addMatSubmit.addEventListener('click', () => handleMaterialSubmission());
        }

        // Stocktake Submit
        const stocktakeSubmit = document.getElementById('stocktake-submit');
        if (stocktakeSubmit) {
            stocktakeSubmit.addEventListener('click', async () => {
                const verifiedIds = Array.from(stocktakeSession.verifiedItems);
                if (verifiedIds.length === 0) return alert("確認済みの品目がありません。品目横のチェックアイコンを押して確認済みにしてください。");
                if (!confirm(`${verifiedIds.length}件の棚卸を確定します。よろしいですか？`)) return;

                stocktakeSubmit.disabled = true;
                const originalHTML = stocktakeSubmit.innerHTML;
                stocktakeSubmit.innerHTML = '<ion-icon name="sync-outline" class="spinning"></ion-icon> 登録中...';
                try {
                    const targets = qaStocktakeTargets_(verifiedIds, stocktakeData);
                    const res = await fetchAPI('registerStocktake', { stocktakeData: targets, note: document.getElementById('stocktake-note').value });
                    if (res.status === 'success') {
                        showToast("棚卸が完了しました。");
                        isStocktakeMode = false;
                        const noteInput = document.getElementById('stocktake-note');
                        if (noteInput) noteInput.value = '';
                        if (stocktakeToggle) {
                            stocktakeToggle.classList.remove('active');
                            stocktakeToggle.innerHTML = '<ion-icon name="checkbox-outline"></ion-icon> 棚卸開始';
                        }
                        if (stocktakeBar) stocktakeBar.style.display = 'none';

                        // セッションリセット
                        stocktakeData = Object.create(null);
                        stocktakeSession.verifiedItems.clear();

                        await initSystem();
                    } else throw new Error(res.message);
                } catch (e) {
                    alert("エラー: " + e.message);
                } finally {
                    stocktakeSubmit.disabled = false;
                    stocktakeSubmit.innerHTML = originalHTML;
                }
            });
        }
    }

    function buildDynamicUI(masters) {
        const controls = masters['M_画面制御'] || [];
        document.querySelectorAll('[data-quantity-select="true"]').forEach(input => {
            if (!controls.some(control => control['要素ID'] === input.id && control['タイプ'] === 'quantity-select')) {
                removeQuantitySelect_(input);
                delete input.dataset.quantitySelect;
            }
        });
        controls.forEach(ctrl => {
            const elmId = ctrl['要素ID'];
            if (ctrl['タイプ'] === 'quantity-select') {
                setupQuantitySelect_(ctrl);
                return;
            }
            let elm = document.getElementById(elmId);
            if (!elm) return;

            const type = ctrl['タイプ'];
            const masterName = ctrl['参照マスタ'];

            // サジェスト形式（suggest/suggest-strict）が指定されているのに HTML が SELECT の場合、INPUT に置換する
            if ((type === 'suggest' || type === 'suggest-strict') && elm.tagName === 'SELECT') {
                const input = document.createElement('input');
                input.type = 'text';
                input.id = elmId;
                const listId = elmId + '-list';
                input.setAttribute('list', listId);
                input.placeholder = (ctrl['画面上の項目名'] || '品名') + 'を検索・入力';

                // datalistがない場合は作成
                if (!document.getElementById(listId)) {
                    const dl = document.createElement('datalist');
                    dl.id = listId;
                    elm.parentNode.appendChild(dl);
                }

                // プレビュー用のIDなどを保持している可能性を考慮し、元の要素のクラスなども一部引き継ぐ
                input.className = elm.className;

                elm.parentNode.replaceChild(input, elm);
                // 変数 elm を新しい要素に更新して以降の処理へ
                elm = input;
            }

            // タイプが select/fixed なのに HTML が INPUT の場合、SELECT に置換する
            if ((type === 'select' || type === 'fixed') && elm.tagName === 'INPUT') {
                const select = document.createElement('select');
                select.id = elmId;
                select.className = elm.className;
                if (elm.value) {
                    const opt = document.createElement('option');
                    opt.value = elm.value;
                    opt.textContent = elm.value;
                    opt.selected = true;
                    select.appendChild(opt);
                }
                elm.parentNode.replaceChild(select, elm);
                elm = select;
            }

            if (type === 'fixed') {
                const options = (ctrl['固定値の内容'] || "").split(',').map(s => s.trim());
                populateElement(elm, type, options);
            }
            else if (type === 'select' || type === 'suggest' || type === 'suggest-strict') {
                let options = [];
                if (masterName) {
                    if (masterName === 'M_ステータス') {
                        const statuses = (masters['M_ステータス'] || [])
                            .filter(s => (parseInt(s['使用FLG']) === 1 || s['使用FLG'] == 1) && s['対象機能'] === ctrl['対象機能'] && s['画面名称'] === ctrl['画面名称'])
                            .sort((a, b) => (a['表示順'] || 0) - (b['表示順'] || 0));
                        options = statuses.map(s => s['ステータス名称']);
                    } else {
                        let masterData = masters[masterName] || [];
                        const filterCondition = ctrl['抽出条件'] || (elm.id === 'make-item' ? 'カテゴリ:商品,パーツ2' : '');
                        if (filterCondition) {
                            masterData = parseAndApplyFilter(masterData, filterCondition, masters);
                        }
                        if (masterData && masterData.length > 0) {
                            const excludeFields = ['表示順', '使用FLG', 'カテゴリ', '手数料率', '送料', '用途区分', '説明', 'デフォルト仕訳', '役割（タイプ）', '対象機能', '画面名称', '商品ID', '仕入先ID', '売先ID', '発送ID', '仕訳ID', '画像URL'];
                            const priorityFields = ['品名', '完成品名', '名称', 'ステータス名称', '仕入先', '売先', '発送方法', '仕訳名'];

                            let keyField = priorityFields.find(k => masterData[0].hasOwnProperty(k));
                            if (!keyField) {
                                keyField = Object.keys(masterData[0]).find(k => !excludeFields.includes(k));
                            }

                            if (keyField) options = masterData.map(r => r[keyField]);
                        }
                    }
                } else if (ctrl['固定値の内容']) {
                    options = ctrl['固定値の内容'].split(',').map(s => s.trim());
                }

                if (options.length > 0) {
                    if (elm.tagName === 'INPUT' && (type === 'suggest' || type === 'suggest-strict')) {
                        elm.type = 'text'; // サジェストの表示安定性を優先してテキスト型に変更
                        if (!elm.hasAttribute('list')) {
                            const listId = elmId + '-list';
                            elm.setAttribute('list', listId);
                            if (!document.getElementById(listId)) {
                                const dl = document.createElement('datalist');
                                dl.id = listId;
                                elm.parentNode.appendChild(dl);
                            }
                        }
                    }
                    populateElement(elm, type, options);
                }

                if (type === 'suggest' || type === 'suggest-strict') {
                    addClearButton(elm);
                    elm.dataset.type = type;
                    elm.dataset.master = masterName || "";
                }
            }
        });

        // 在庫一覧の初期描画: フィルタ設定を考慮して描画
        applyStockFilters();

        // 動的生成・差し替え後の要素にリスナーを再設定 (提案対応)
        setupAutocompleteListeners();
        setupInventoryCheckListeners();
    }

    function quantityOptions_(control) {
        if (!control || control['タイプ'] !== 'quantity-select') return [];
        return [...new Set(String(control['固定値の内容'] || '').split(',').map(value => value.trim())
            .filter(value => /^\d+$/.test(value) && Number.isSafeInteger(Number(value)) && Number(value) >= 1)
            .map(value => String(Number(value))))];
    }

    function removeQuantitySelect_(input) {
        const wrapper = document.getElementById(input.id + '-quantity-control');
        if (wrapper) wrapper.replaceWith(input);
        input.hidden = false; input.style.marginTop = '';
        if (input.dataset.quantityPadding !== undefined) input.style.setProperty('padding-right', input.dataset.quantityPadding, input.dataset.quantityPaddingPriority || '');
        delete input.dataset.quantityMode; delete input.dataset.quantityCustomValue;
        delete input.dataset.quantityPadding;
        delete input.dataset.quantityPaddingPriority;
    }

    function setQuantityMode_(input, custom) {
        const choice = document.getElementById(input.id + '-choice');
        const back = document.getElementById(input.id + '-quantity-back');
        if (!choice || !back) return;
        choice.hidden = custom; input.hidden = !custom; back.hidden = !custom;
        input.dataset.quantityMode = custom ? 'input' : 'select';
        input.style.marginTop = '';
        input.style.setProperty('padding-right', custom ? '40px' : (input.dataset.quantityPadding || ''), custom ? 'important' : (input.dataset.quantityPaddingPriority || ''));
    }

    function syncQuantityChoice_(input, resetMode = false) {
        const choice = input && document.getElementById(input.id + '-choice');
        if (!input || !choice) return;
        const listed = Array.from(choice.options).some(option => option.value === input.value);
        choice.value = listed ? input.value : 'other';
        setQuantityMode_(input, (!resetMode && input.dataset.quantityMode === 'input') || !listed);
    }

    function setupQuantitySelect_(control) {
        let input = document.getElementById(control['要素ID']);
        if (!input || !['INPUT', 'SELECT'].includes(input.tagName)) return;
        if (input.tagName === 'SELECT') {
            const previous = input;
            input = document.createElement('input'); input.id = previous.id; input.className = previous.className;
            input.type = 'number'; input.value = previous.value; input.disabled = previous.disabled;
            previous.replaceWith(input);
        }
        input.type = 'number'; input.min = '1'; input.step = '1'; input.inputMode = 'numeric';
        input.dataset.quantitySelect = 'true';
        const label = control['画面上の項目名'] || '数量';
        input.setAttribute('aria-label', label + 'の直接入力');
        const options = quantityOptions_(control);
        let choice = document.getElementById(input.id + '-choice');
        if (!options.length) {
            removeQuantitySelect_(input);
            return;
        }
        if (!choice) {
            const wrapper = document.createElement('div');
            wrapper.id = input.id + '-quantity-control';
            wrapper.style.cssText = 'position:relative;width:100%;min-width:0';
            input.before(wrapper); wrapper.appendChild(input);
            input.dataset.quantityPadding = input.style.paddingRight;
            input.dataset.quantityPaddingPriority = input.style.getPropertyPriority('padding-right');
            choice = document.createElement('select');
            choice.id = input.id + '-choice';
            choice.style.cssText = 'width:100%;min-width:0;max-width:100%;box-sizing:border-box';
            input.before(choice);
            const back = document.createElement('button');
            back.id = input.id + '-quantity-back'; back.type = 'button';
            back.textContent = '▼'; back.title = '数量候補を選ぶ'; back.setAttribute('aria-label', '数量候補を選ぶ');
            back.setAttribute('aria-controls', choice.id);
            back.style.cssText = 'position:absolute;right:0;top:0;bottom:0;width:36px;min-height:0;margin:0;padding:0;border:0;background:transparent;color:inherit;font-size:13px;cursor:pointer';
            wrapper.appendChild(back);
            back.addEventListener('click', () => {
                input.dataset.quantityCustomValue = input.value;
                input.value = ''; choice.value = '';
                setQuantityMode_(input, false);
                input.dispatchEvent(new Event('input', { bubbles: true }));
                choice.focus();
            });
            choice.addEventListener('change', () => {
                const custom = choice.value === 'other';
                input.value = custom ? (input.dataset.quantityCustomValue || '') : choice.value;
                setQuantityMode_(input, custom);
                input.dispatchEvent(new Event('input', { bubbles: true }));
                if (custom) input.focus();
            });
        }
        choice.setAttribute('aria-label', label);
        input.placeholder = '数量を入力';
        choice.replaceChildren(new Option('数量を選択', ''), ...options.map(value => new Option(value, value)), new Option('その他（直接入力）', 'other'));
        syncQuantityChoice_(input);
    }

    /**
     * 在庫一覧のフィルタを適用して再描画する
     */
    function applyStockFilters() {
        const stockSearchInput = document.getElementById('stock-search-input');
        const showHiddenChip = document.querySelector('.filter-chip[data-filter="hidden"]');
        const thresholdZeroChip = document.querySelector('.filter-chip[data-filter="threshold-zero"]');
        const uncheckedOnlyChip = document.querySelector('.filter-chip[data-filter="unchecked"]');
        const inStockOnlyChip = document.querySelector('.filter-chip[data-filter="in-stock"]');
        const noStockOnlyChip = document.querySelector('.filter-chip[data-filter="no-stock"]');
        const stockAlertChip = document.querySelector('.filter-chip[data-filter="stock-alert"]');

        const term = (stockSearchInput ? stockSearchInput.value : "").toLowerCase().trim();
        const showHidden = showHiddenChip ? showHiddenChip.classList.contains('active') : false;
        const thresholdZeroOnly = thresholdZeroChip ? thresholdZeroChip.classList.contains('active') : false;
        const uncheckedOnly = uncheckedOnlyChip ? uncheckedOnlyChip.classList.contains('active') : false;
        const inStockOnly = inStockOnlyChip ? inStockOnlyChip.classList.contains('active') : false;
        const noStockOnly = noStockOnlyChip ? noStockOnlyChip.classList.contains('active') : false;
        const stockAlertOnly = stockAlertChip ? stockAlertChip.classList.contains('active') : false;

        // カテゴリチップの選択状態を取得
        const activeCategoryChips = document.querySelectorAll('.dynamic-chips-wrapper .filter-chip.active');
        const activeCategories = Array.from(activeCategoryChips).map(c => c.getAttribute('data-category'));

        const allStockProducts = currentMasters['T_在庫集計'] || [];

        // カテゴリチップの動的生成 (フィルタ適用前に現在のマスタから抽出)
        generateCategoryChips(allStockProducts);

        const filtered = allStockProducts.filter(p => {
            const name = String(p['品名'] || "").toLowerCase();
            const category = String(p['カテゴリ'] || p['商品区分'] || "").toLowerCase();

            // マスタからJANコードとIDを補完して検索対象にする
            const itemInMaster = qaStockProductForRow_(currentMasters['M_商品'] || [], p);
            const id = String(p['商品ID'] || "").toLowerCase();
            const barcode = String((itemInMaster && itemInMaster['QR/バーコード']) || p['QR/バーコード'] || "").toLowerCase();
            const location = String(p['保管場所'] || (itemInMaster && itemInMaster['保管場所']) || "").toLowerCase();

            const useFlag = parseInt(p['使用FLG']) !== 0;
            const threshold = parseFloat(p['閾値']) || 0;
            const stock = parseFloat(p['現在庫数']) || 0;
            const isUnchecked = !p['最終棚卸日'];

            const matchesSearch = name.includes(term) || category.includes(term) || id.includes(term) || barcode.includes(term) || location.includes(term);
            const matchesVisibility = showHidden || useFlag;
            const matchesThreshold = !thresholdZeroOnly || threshold === 0;
            const matchesUnchecked = !uncheckedOnly || isUnchecked;
            const matchesInStock = !inStockOnly || stock > 0;
            const matchesNoStock = !noStockOnly || stock === 0;
            const matchesStockAlert = !stockAlertOnly || (stock <= threshold && threshold > 0);

            // カテゴリフィルタ (複数選択時はOR条件)
            const matchesCategory = activeCategories.length === 0 || activeCategories.some(ac => category.includes(ac.toLowerCase()));

            return matchesSearch && matchesVisibility && matchesThreshold && matchesUnchecked && matchesInStock && matchesNoStock && matchesStockAlert && matchesCategory;
        });

        // 優先度と表示順によるソート (提案10)
        filtered.sort((a, b) => {
            const prioA = parseInt(a['優先度']) || 999;
            const prioB = parseInt(b['優先度']) || 999;

            if (prioA !== prioB) {
                return prioA - prioB; // 優先度が小さい(1に近い)ものを上に
            }

            // 優先度が同じなら表示順
            const orderA = parseInt(a['表示順']) || 999;
            const orderB = parseInt(b['表示順']) || 999;
            if (orderA !== orderB) {
                return orderA - orderB; // 表示順が小さい(1に近い)ものを上に
            }

            // 表示順も同じなら品名順
            return (a['品名'] || "").localeCompare(b['品名'] || "", 'ja');
        });

        renderStockList(filtered);
    }

    /**
     * 在庫データからカテゴリを抽出し、フィルタチップを生成する
     */
    function generateCategoryChips(allStock) {
        const container = document.getElementById('dynamic-category-chips');
        if (!container) return;

        // すでに選択されているカテゴリを記憶
        const activeCats = Array.from(container.querySelectorAll('.filter-chip.active')).map(c => c.getAttribute('data-category'));

        // ユニークなカテゴリを抽出 (空文字は除外)
        const categories = [...new Set(allStock.map(p => p['カテゴリ'] || p['商品区分'] || '').filter(c => c))].sort();

        // チップのHTML生成
        container.innerHTML = categories.map(cat => `
            <button class="filter-chip ${activeCats.includes(cat) ? 'active' : ''}" data-category="${cat}">
                ${cat}
            </button>
        `).join('');

        // イベントリスナーの再設定
        container.querySelectorAll('.filter-chip').forEach(chip => {
            chip.addEventListener('click', () => {
                chip.classList.toggle('active');
                applyStockFilters();
            });
        });
    }

    /**
     * 最新の生データから在庫マスタを同期し、UIをリフレッシュする
     */
    function refreshInventoryUI() {
        if (lastRawData['T_在庫集計']) {
            console.log("Syncing inventory masters from raw data...");
            currentMasters['T_在庫集計'] = convertRawToObjects(lastRawData['T_在庫集計']);
            applyStockFilters();
        }
    }

    function populateElement(elm, type, options) {
        if (elm.tagName === 'SELECT') {
            const currentVal = elm.value;
            elm.innerHTML = '<option value="">--- 選択してください ---</option>';
            options.forEach(opt => {
                const o = document.createElement('option');
                o.value = opt;
                o.textContent = opt;
                elm.appendChild(o);
            });
            if (currentVal) elm.value = currentVal;
        } else if (elm.tagName === 'DATALIST') {
            elm.innerHTML = '';
            options.forEach(opt => {
                const o = document.createElement('option');
                o.value = opt;
                elm.appendChild(o);
            });
        } else if (elm.hasAttribute('list')) {
            const listId = elm.getAttribute('list');
            if (listId) {
                const datalist = document.getElementById(listId);
                if (datalist) {
                    datalist.innerHTML = '';
                    options.forEach(opt => {
                        const o = document.createElement('option');
                        o.value = opt;
                        datalist.appendChild(o);
                    });
                }
            }
        }
    }

    /**
     * クイック検索モーダルを開く (Proposal 37)
     */
    window.openQuickSearch = function (inputId) {
        const input = document.getElementById(inputId);
        if (!input) return;

        let options = [];
        if (input.tagName === 'SELECT') {
            options = Array.from(input.options)
                .map(o => o.value)
                .filter(val => val !== "");
        } else {
            const listId = input.getAttribute('list');
            const datalist = document.getElementById(listId);
            if (datalist) {
                options = Array.from(datalist.options).map(o => o.value);
            }
        }

        if (options.length === 0) return;

        const title = input.previousElementSibling ? input.previousElementSibling.textContent : "項目を選択";

        document.getElementById('quick-search-title').textContent = title;
        document.getElementById('quick-search-input').value = "";
        window.currentQuickSearchInputId = inputId;
        window.currentQuickSearchOptions = options;

        renderQuickSearchList(options);
        document.getElementById('quick-search-modal').classList.add('active');
        setTimeout(() => document.getElementById('quick-search-input').focus(), 100);
    };

    /**
     * クイック検索リストをレンダリング
     */
    function renderQuickSearchList(options) {
        const container = document.getElementById('quick-search-list');
        if (window.currentQuickSearchInputId === 'exp-item') {
            // 手入力由来の文字をHTMLやイベント属性に展開しない。
            container.replaceChildren();
            for (const name of options) {
                const row = document.createElement('div');
                row.className = 'quick-search-item';
                const label = document.createElement('span');
                label.textContent = name;
                const arrow = document.createElement('ion-icon');
                arrow.setAttribute('name', 'chevron-forward-outline');
                row.append(label, arrow);
                row.onclick = () => window.selectQuickSearchItem(name);
                container.appendChild(row);
            }
            return;
        }
        container.innerHTML = options.map(opt => `
            <div class="quick-search-item" onclick="selectQuickSearchItem('${opt.replace(/'/g, "\\'")}')">
                <span>${opt}</span>
                <ion-icon name="chevron-forward-outline"></ion-icon>
            </div>
        `).join('');
    }

    /**
     * クイック検索のフィルタリング
     */
    window.applyQuickSearchFilter = function () {
        const keyword = document.getElementById('quick-search-input').value.toLowerCase();
        const filtered = window.currentQuickSearchOptions.filter(opt =>
            opt.toLowerCase().includes(keyword)
        );
        renderQuickSearchList(filtered);
    };

    /**
     * 項目選択
     */
    window.selectQuickSearchItem = function (value) {
        const input = document.getElementById(window.currentQuickSearchInputId);
        if (input) {
            input.value = value;
            // イベントを発火させて変更を通知
            input.dispatchEvent(new Event('input', { bubbles: true }));
            input.dispatchEvent(new Event('change', { bubbles: true }));
        }
        closeQuickSearch();
    };

    function closeQuickSearch() {
        document.getElementById('quick-search-modal').classList.remove('active');
    }

    /**
     * 全てのサジェスト入力欄に検索ボタンを付与
     */
    function initQuickSearchButtons(root = document) {
        root.querySelectorAll('input[list]').forEach(input => {
            // 既にボタンがあるか、特定の除外対象（マスタ編集用など）でなければ追加
            if (input.parentElement.classList.contains('input-with-icon')) return;
            if (input.id.startsWith('master-')) return;

            const wrapper = document.createElement('div');
            wrapper.className = 'input-with-icon';
            input.parentNode.insertBefore(wrapper, input);
            wrapper.appendChild(input);

            const btn = document.createElement('button');
            btn.type = 'button';
            btn.className = 'icon-input-btn mini-search-btn';
            btn.innerHTML = '<ion-icon name="search-outline"></ion-icon>';
            btn.onclick = () => window.openQuickSearch(input.id);
            wrapper.appendChild(btn);
        });
    }

    function toggleSaleItemInput(isPersonal) {
        let saleItemField = document.getElementById('sale-item');
        if (!saleItemField) return;

        const container = saleItemField.closest('.input-with-icon');
        if (!container) return;

        const currentVal = saleItemField.value;
        const modeText = document.getElementById('sale-item-mode-text');

        if (isPersonal && saleItemField.tagName === 'SELECT') {
            const input = document.createElement('input');
            input.type = 'text';
            input.id = 'sale-item';
            input.placeholder = '品名を自由入力';
            input.value = currentVal;

            container.replaceChild(input, saleItemField);
            if (modeText) modeText.textContent = '(個人用: 自由入力可)';
        } else if (!isPersonal && saleItemField.tagName === 'INPUT') {
            const masters = currentMasters['M_画面制御'] || [];
            const ctrl = masters.find(m => m['要素ID'] === 'sale-item');
            const type = ctrl ? ctrl['タイプ'] : 'select';

            if (type === 'select') {
                const select = document.createElement('select');
                select.id = 'sale-item';
                const productMaster = (currentMasters['M_商品'] || [])
                    .filter(p => p['カテゴリ'] === '商品' || p['カテゴリ'] === '単体商品');
                select.innerHTML = '<option value="">--- 選択してください ---</option>';
                productMaster.forEach(p => {
                    const o = document.createElement('option');
                    o.value = p['品名'];
                    o.textContent = p['品名'];
                    select.appendChild(o);
                });
                select.value = currentVal;

                container.replaceChild(select, saleItemField);
                if (modeText) modeText.textContent = '(事業用: リストから選択のみ)';
            } else {
                saleItemField.placeholder = '品名を入力または検索';
                if (modeText) modeText.textContent = '(事業用: リストから選択のみ)';
            }
        }

        setupImagePreviewListeners();
    }

    /**
     * 入力欄にクリアボタン（×）を追加するヘルパー
     */
    function addClearButton(elm) {
        if (!elm || elm.dataset.hasClear === "true") return;

        const wrapper = document.createElement('div');
        wrapper.className = 'input-clear-wrapper';

        const parent = elm.parentElement;
        if (!parent) return;

        parent.insertBefore(wrapper, elm);
        wrapper.appendChild(elm);

        const btn = document.createElement('button');
        btn.className = 'input-clear-btn';
        btn.innerHTML = '<ion-icon name="close-outline"></ion-icon>';
        btn.setAttribute('type', 'button'); // 送信防止
        btn.setAttribute('tabindex', '-1'); // タブ移動でスキップ
        wrapper.appendChild(btn);

        const toggleBtn = () => {
            btn.classList.toggle('visible', elm.value.length > 0);
        };

        elm.addEventListener('input', toggleBtn);
        btn.addEventListener('click', (e) => {
            e.preventDefault();
            e.stopPropagation();
            elm.value = '';
            toggleBtn();
            elm.focus();
            // 入力イベントを発火させて連動するロジックを動かす
            elm.dispatchEvent(new Event('input'));
        });

        elm.dataset.hasClear = "true";
        toggleBtn(); // 初回表示判定
    }

    // 経費品名は在庫を持たない。商品マスタの候補を先に並べ、同一品名だけをまとめる。
    function expenseItemNames_(masters, stock) {
        const names = new Set();
        const add = row => {
            const name = row['品名'];
            if ((row['使用FLG'] == 1 || row['使用FLG'] === true) && typeof name === 'string' && name.trim()) names.add(name);
        };
        for (const row of masters['M_商品'] || []) {
            if (String(row['カテゴリ'] || '').trim() === '経費') add(row);
        }
        if (!stock) for (const row of masters['M_経費品名'] || []) add(row);
        return [...names];
    }

    function refreshExpenseItemNames_() {
        const field = document.getElementById('exp-item');
        if (!field || !field.hasAttribute('list')) return;
        const stock = document.getElementById('exp-is-stock')?.checked;
        populateElement(field, 'suggest', expenseItemNames_(currentMasters, stock));
    }

    function confirmNewExpenseProducts_(lines) {
        const products = new Set((currentMasters['M_商品'] || []).map(row => row['品名']));
        const additions = new Set();
        for (const line of lines) {
            const name = String(line.item || '').trim();
            if (line.isStock == 1 && name && !products.has(name)) additions.add(name);
        }
        if (!additions.size) return true;
        return confirm('次の品名は商品一覧にありません。\n' +
            [...additions].map(name => '・' + name).join('\n') +
            '\n\n未登録の場合は新しい在庫管理商品として登録します。続けますか？\n在庫管理が不要な場合はキャンセルしてチェックを外してください。');
    }

    function setupAutocompleteListeners() {
        const expItem = document.getElementById('exp-item');
        const stock = document.getElementById('exp-is-stock');
        if (stock) stock.addEventListener('change', refreshExpenseItemNames_);
        refreshExpenseItemNames_();
        if (expItem && !expItem.dataset.acBound) {
            expItem.dataset.acBound = "true";
            expItem.addEventListener('input', (e) => {
                const val = e.target.value;
                if (!currentMasters || !currentMasters['M_経費品名']) return;
                const expenses = currentMasters['M_経費品名'];
                const match = expenses.find(r => r['品名'] === val);
                if (match && match['デフォルト仕訳']) {
                    const descInput = document.getElementById('exp-account');
                    if (descInput) descInput.value = match['デフォルト仕訳'];
                }
            });
        }

        setupSaleShippingFee_();
    }

    function shippingFeeCandidate_(masters, buyer, shipping) {
        const text = value => String(value ?? '').trim();
        const valid = value => value !== '' && value !== null && value !== undefined &&
            /^(?:0|[1-9]\d*)(?:\.\d{1,2})?$/.test(String(value)) && Number.isSafeInteger(Math.round(Number(value) * 100));
        if (!text(shipping)) return { fee: null };
        const matches = (masters['M_発送送料'] || []).filter(row => row['使用FLG'] == 1 &&
            text(row['売先']) === text(buyer) && text(row['発送方法']) === text(shipping) && text(buyer));
        if (matches.length > 1) return { fee: null, error: '同じ売先・発送方法の送料設定が重複しています。マスタを確認してください。' };
        const standards = (masters['M_発送'] || []).filter(row => row['使用FLG'] == 1 && text(row['発送方法']) === text(shipping));
        const rows = matches.length ? matches : standards;
        if (rows.length > 1) return { fee: null, error: '発送方法の標準送料設定が重複しています。マスタを確認してください。' };
        if (!rows.length) return { fee: null };
        return valid(rows[0]['送料']) ? { fee: Number(rows[0]['送料']) } : { fee: null, error: '送料設定が不正です。マスタを確認するか、実際の送料を入力してください。' };
    }

    function setupSaleShippingFee_() {
        const el = id => document.getElementById(id);
        const update = () => {
            const fee = el('sale-shipping-cost');
            if (!fee) return;
            const buyer = el('sale-buyer')?.value || '', shipping = el('sale-shipping')?.value || '';
            const signature = JSON.stringify([buyer, shipping]);
            if (fee.dataset.feeSelection === signature && (fee.value !== '' || !fee.dataset.feeAuto)) return;
            fee.dataset.feeSelection = signature;
            const result = shippingFeeCandidate_(currentMasters || {}, buyer, shipping);
            if (result.error) showToast(result.error, 'warning');
            const candidate = result.fee === null ? '' : String(result.fee);
            const manual = fee.value !== '' && (fee.dataset.feeManual === 'true' || fee.value !== fee.dataset.feeAuto);
            if (manual && fee.value === candidate) { fee.dataset.feeManual = 'true'; return; }
            if (manual && fee.value !== candidate && !confirm('送料が手入力されています。選択した売先・発送方法の送料候補' + (candidate === '' ? '（未設定）' : '（' + candidate + '円）') + 'へ置き換えますか？\nキャンセルすると入力した送料を維持します。')) return;
            fee.value = candidate; fee.dataset.feeAuto = candidate; fee.dataset.feeManual = 'false';
        };
        for (const id of ['sale-buyer', 'sale-shipping']) {
            const field = el(id);
            if (!field || field.dataset.feeBound) continue;
            field.dataset.feeBound = 'true'; field.addEventListener('change', update);
            if (id === 'sale-buyer') field.addEventListener('input', () => {
                if (!field.value || (currentMasters['M_売先'] || []).some(row => row['売先'] === field.value)) update();
            });
        }
        const fee = el('sale-shipping-cost');
        if (fee && !fee.dataset.feeBound) {
            fee.dataset.feeBound = 'true'; fee.addEventListener('input', () => { fee.dataset.feeManual = 'true'; });
        }
    }

    /**
     * 製造・販売：入力変更時に在庫チェックを走らせるリスナー群
     */
    function setupInventoryCheckListeners() {
        // 製造：BOM在庫チェック
        const makeItem = document.getElementById('make-item');
        const makeQty = document.getElementById('make-quantity');

        if (makeItem && !makeItem.dataset.bomBound) {
            makeItem.dataset.bomBound = "true";
            const bomCheckUpdate = () => {
                if (typeof updateBOMCheck === 'function') {
                    updateBOMCheck(makeItem.value, document.getElementById('make-quantity')?.value || '');
                }
            };
            makeItem.addEventListener(makeItem.tagName === 'INPUT' ? 'input' : 'change', bomCheckUpdate);
        }
        if (makeQty && !makeQty.dataset.quantityBomBound) {
            makeQty.dataset.quantityBomBound = 'true';
            const update = () => updateBOMCheck(document.getElementById('make-item')?.value || '', makeQty.value);
            makeQty.addEventListener('input', update);
            makeQty.addEventListener('change', update);
        }

        // 販売：単品在庫チェック
        const saleItem = document.getElementById('sale-item');
        const saleQty = document.getElementById('sale-quantity');

        if (saleItem && !saleItem.dataset.stockBound) {
            saleItem.dataset.stockBound = "true";
            const saleCheckUpdate = () => {
                const itemName = saleItem.value;
                if (typeof updateSaleStockCheck === 'function') {
                    updateSaleStockCheck(itemName, document.getElementById('sale-quantity')?.value || '');
                }

                // 価格の自動補完 (提案35対応 & バグ修正)
                if (itemName) {
                    const priceInput = document.getElementById('sale-price');
                    if (priceInput) {
                        // 品名が変更された、または価格が空の場合に補完を実行
                        const isItemChanged = itemName !== saleItem.dataset.lastAutoItem;
                        const isPriceEmpty = !priceInput.value;
                        const isAutoPrice = priceInput.value === priceInput.dataset.lastAutoPrice;

                        if (isItemChanged || isPriceEmpty || isAutoPrice) {
                            let suggestedPrice = null;

                            // 1. 直近の販売履歴から検索
                            const salesHistory = lastRawData ? lastRawData['T_販売'] : null;
                            if (salesHistory && salesHistory.length > 1) {
                                const headers = salesHistory[0];
                                const nameIdx = headers.indexOf('品名');
                                const priceIdx = headers.indexOf('販売価格') !== -1 ? headers.indexOf('販売価格') : headers.indexOf('価格');
                                const statusIdx = headers.indexOf('ステータス');

                                for (let i = salesHistory.length - 1; i >= 1; i--) {
                                    const row = salesHistory[i];
                                    if (row[nameIdx] === itemName && row[statusIdx] === '完了' && row[priceIdx]) {
                                        suggestedPrice = row[priceIdx];
                                        break;
                                    }
                                }
                            }

                            // 2. 履歴になければ商品マスタから取得
                            if (!suggestedPrice && currentMasters && currentMasters['M_商品']) {
                                const product = currentMasters['M_商品'].find(p => p['品名'] === itemName);
                                if (product && product['販売単価']) {
                                    suggestedPrice = product['販売単価'];
                                }
                            }

                            if (suggestedPrice) {
                                priceInput.value = suggestedPrice;
                                priceInput.dataset.lastAutoPrice = suggestedPrice; // 自動入力値を記憶
                                saleItem.dataset.lastAutoItem = itemName; // 補完時の品名を記憶
                                priceInput.dispatchEvent(new Event('change'));
                            }
                        }
                    }
                }
            };
            saleItem.addEventListener(saleItem.tagName === 'INPUT' ? 'input' : 'change', saleCheckUpdate);
        }
        // 品名の再生成に影響されず、数量リスナーは同じINPUTへ一度だけ登録する。
        if (saleQty && !saleQty.dataset.quantityStockBound) {
            saleQty.dataset.quantityStockBound = 'true';
            const update = () => updateSaleStockCheck(document.getElementById('sale-item')?.value || '', saleQty.value);
            saleQty.addEventListener('input', update);
            saleQty.addEventListener('change', update);
        }
    }

    /**
     * 販売時の在庫チェック (提案対応)
     */
    function updateSaleStockCheck(itemName, quantity) {
        const container = document.getElementById('sale-stock-check-container');
        const resultDiv = document.getElementById('sale-stock-check-result');
        if (!container || !resultDiv) return;

        if (!itemName || !quantity) {
            container.style.display = 'none';
            return;
        }

        const qty = parseFloat(quantity) || 0;
        const {row: stockItem, known} = readQaFormStock_(itemName);

        if (!stockItem) {
            container.style.display = known ? 'block' : 'none';
            resultDiv.textContent = known ? '商品IDで在庫を確認できません。' : '';
            return;
        }

        container.style.display = 'block';
        const currentQty = parseFloat(stockItem['現在庫数']) || 0;
        const remaining = currentQty - qty;
        const isOk = remaining >= 0;

        // 案1: 品名を除外したコンパクトな表示
        resultDiv.innerHTML = `
            <div class="bom-item-status" style="font-weight: 600;">
                <span class="bom-item-qty ${isOk ? 'ok' : 'ng'}" style="flex: none; min-width: auto; padding: 2px 6px;">
                    <ion-icon name="${isOk ? 'checkmark-circle' : 'warning'}" style="vertical-align: middle; margin-right: 4px;"></ion-icon>
                    ${isOk ? '在庫OK' : '在庫不足'}
                </span>
                <span style="font-size: 11px; color: var(--text-muted); margin-left: 8px;">
                    (現在庫: ${currentQty} → ${isOk ? '残り' : '不足'}: ${Math.abs(remaining)})
                </span>
            </div>
        `;
    }

    function transactionConfirmationSpec_(sheet) {
        return {
            'T_仕入': { action: '仕入', entry: '新規仕入', history: '進行中の仕入状況', statusId: 'buy-status-entry' },
            'T_経費': { action: '経費', entry: '経費登録', history: '最近の経費', statusId: 'exp-status-entry' },
            'T_製造': { action: '製造', entry: '新規製造', history: '製造中プロジェクト', statusId: 'make-status-entry' },
            'T_販売': { action: '販売', entry: '販売登録', history: '発送・取引待ち', statusId: 'sale-status-entry' }
        }[sheet];
    }

    function shouldConfirmTransaction_(masters, sheet, mode, status, oldStatus = '') {
        const next = String(status || '').trim(), previous = String(oldStatus || '').trim();
        if (mode === 'update' && next === previous) return false;
        const fallback = mode === 'update' && ['完了', 'キャンセル', '入庫済み', '発送済み'].includes(next);
        const spec = transactionConfirmationSpec_(sheet);
        if (!spec) return fallback;
        const control = (masters['M_画面制御'] || []).find(row => row['対象機能'] === spec.action && row['参照マスタ'] === 'M_ステータス' &&
            (mode === 'new' ? row['要素ID'] === spec.statusId : String(row['要素ID'] || '').endsWith('-status-')));
        const screen = control?.['画面名称'] || (mode === 'new' ? spec.entry : spec.history);
        const rows = (masters['M_ステータス'] || []).filter(row => row['対象機能'] === spec.action && row['画面名称'] === screen &&
            String(row['ステータス名称'] || '').trim() === next && (row['使用FLG'] == 1 || row['使用FLG'] === true));
        // 重複や未設定を推測で適用せず、従来の判断へ戻す。
        if (rows.length !== 1) return fallback;
        const flag = rows[0]['確認表示'];
        if (flag === 1 || (typeof flag === 'string' && flag.trim() === '1')) return true;
        if (flag === 0 || (typeof flag === 'string' && flag.trim() === '0')) return false;
        return fallback;
    }

    function transactionConfirmationDetails_(sheet, mode, data, oldStatus, id) {
        const text = value => value === undefined || value === null || value === '' || (typeof value === 'number' && !Number.isFinite(value)) ? '未入力' : String(value);
        const money = value => text(value) === '未入力' ? '未入力' : Number(value).toLocaleString('ja-JP', { maximumFractionDigits: 20 }) + '円';
        const fields = [];
        if (id) fields.push(['取引ID', String(id)]);
        if (sheet === 'T_製造' && mode === 'update' && data.mfDateOnly) {
            fields.push(['品名', text(data.item)]);
            for (const change of data.mfDateChanges) fields.push([change.label+'（変更前）',change.before||'未設定'],[change.label+'（変更後）',change.after||'未設定']);
            if (data.noteChanged) fields.push(['備考', text(data.note)]);
            return { title:'製造日付の訂正', fields, notice:'工程日付'+(data.noteChanged?'と備考':'')+'を訂正します。数量・工程・在庫・単価・帳簿は変更しません。', submit:'この内容で訂正' };
        }
        fields.push(['品名', text(data.item)], ['数量', text(data.quantity) === '未入力' ? '未入力' : text(data.quantity) + '個']);
        fields.push([({ 'T_仕入': '仕入日', 'T_経費': '注文日', 'T_製造': '製造開始日', 'T_販売': '販売開始日' })[sheet] || '日付', text(data.date)]);
        if (sheet !== 'T_製造') fields.push([sheet === 'T_販売' ? '販売総額' : '合計金額', money(data.price)]);
        if (sheet === 'T_仕入' || sheet === 'T_経費') fields.push([sheet === 'T_仕入' ? '仕入先' : '購入先', text(data.vendor)]);
        if (sheet === 'T_経費') {
            fields.push(['仕訳', text(data.account)]);
            const stock = data['管理対象'] ?? data.isStock;
            if (stock !== undefined) fields.push(['在庫管理', stock == 1 ? '在庫対象' : '対象外']);
        }
        if (sheet === 'T_販売') fields.push(['売先', text(data.buyer)], ['発送方法', text(data.shipping)], ['送料', mode==='update'&&data.shippingCost===undefined?'未確認':money(data.shippingCost)]);
        fields.push([mode === 'new' ? 'ステータス' : 'ステータス変更', mode === 'new' ? text(data.status) : text(oldStatus) + ' → ' + text(data.status)]);
        for (const change of data.mfDateChanges || []) fields.push([change.label, (change.before||'未設定')+' → '+(change.after||'未設定')]);
        let notice = '確定すると、この内容を送信します。';
        if (sheet === 'T_製造' && data.mfStageOnly) notice = '工程別の数量だけを変更します。部材・在庫・原価は変更しません。';
        else if (data.status === 'キャンセル') notice = '関連する在庫の取消処理を行います。';
        else if (sheet === 'T_仕入' && ['入庫済み', '入庫済', '完了'].includes(data.status)) notice = '入庫対象の場合、仕入数量を在庫へ反映します。';
        else if (sheet === 'T_製造' && data.status === '製造開始') notice = '製造予定数に必要な部品の引当処理を行います。';
        else if (sheet === 'T_製造' && data.status === '完了') notice = '完成品の入庫処理を行います。';
        else if ((sheet === 'T_販売' || sheet === 'T_経費') && data.status === '完了') {
            notice = '帳簿への記録処理を行います。';
            if (sheet === 'T_経費' && (data.isStock == 1 || data['管理対象'] == 1)) notice += '管理対象の数量を在庫へ反映します。';
        }
        else if (sheet === 'T_販売' && ['取引開始', '入金待ち', '受注', '開始'].includes(data.status)) notice = '対象となる商品・発送資材の引当処理を行います。';
        return { title: (transactionConfirmationSpec_(sheet)?.action || '取引') + (mode === 'new' ? '内容の確認' : '変更内容の確認'),
            fields, notice, submit: mode === 'new' ? 'この内容で登録' : 'この内容で更新' };
    }

    function confirmTransaction_(sheet, mode, data, oldStatus = '', id = '') {
        if (transactionConfirmationState_) return false;
        if (!(sheet === 'T_製造' && mode === 'update' && data.mfDateChanges?.length) && !shouldConfirmTransaction_(currentMasters, sheet, mode, data.status, oldStatus)) return true;
        const details = transactionConfirmationDetails_(sheet, mode, data, oldStatus, id);
        const modal = document.getElementById?.('transaction-confirm-modal');
        const get = key => document.getElementById('transaction-confirm-' + key);
        // 古いHTMLが端末に残っている場合も、重要な確認を省略しない。
        if (!modal || !get('fields') || !get('submit') || !get('back') || !get('close') || !get('title') || !get('notice')) {
            return confirm(details.title + '\n\n' + details.fields.map(([label, value]) => label + '：' + value).join('\n') + '\n\n' + details.notice);
        }
        const previousFocus = document.activeElement;
        get('title').textContent = details.title;
        get('fields').replaceChildren();
        for (const [label, value] of details.fields) {
            const term = document.createElement('dt'), description = document.createElement('dd');
            term.textContent = label; description.textContent = value;
            get('fields').append(term, description);
        }
        get('notice').textContent = details.notice;
        get('submit').textContent = details.submit;
        get('submit').disabled = false;
        return new Promise(resolve => {
            transactionConfirmationState_ = { resolve };
            const finish = accepted => {
                if (!transactionConfirmationState_) return;
                get('submit').disabled = true;
                transactionConfirmationState_ = null;
                modal.classList.remove('active');
                modal.onclick = null;
                for (const name of ['back', 'close', 'submit']) get(name).onclick = null;
                document.removeEventListener('keydown', keydown, true);
                if (previousFocus?.isConnected) previousFocus.focus();
                resolve(accepted);
            };
            const keydown = event => {
                if (event.key === 'Escape') { event.preventDefault(); event.stopImmediatePropagation(); finish(false); }
                if (event.key === 'Tab') {
                    const controls = [get('close'), get('back'), get('submit')];
                    const index = controls.indexOf(document.activeElement);
                    if (event.shiftKey && index <= 0) { event.preventDefault(); controls.at(-1).focus(); }
                    else if (!event.shiftKey && (index === controls.length - 1 || index < 0)) { event.preventDefault(); controls[0].focus(); }
                }
            };
            get('submit').onclick = () => finish(true);
            get('back').onclick = get('close').onclick = () => finish(false);
            modal.onclick = event => { if (event.target === modal) finish(false); };
            document.addEventListener('keydown', keydown, true);
            modal.classList.add('active');
            modal.querySelector('.modal-content').scrollTop = 0;
            get('back').focus();
        });
    }

    function setupTransactionSubmitters() {
        const configs = [
            { btnId: 'buy-submit', sheet: 'T_仕入', fields: { date: 'purchase-date', status: 'buy-status-entry', vendor: 'buy-vendor', item: 'buy-item', price: 'buy-price', quantity: 'buy-quantity', payment: 'buy-payment', category: 'buy-category', note: 'buy-note' } },
            { btnId: 'exp-submit', sheet: 'T_経費', fields: { date: 'expense-date', status: 'exp-status-entry', account: 'exp-account', vendor: 'exp-vendor', item: 'exp-item', price: 'exp-price', quantity: 'exp-quantity', payment: 'exp-payment', note: 'exp-note' } },
            { btnId: 'make-submit', sheet: 'T_製造', fields: { date: 'manufacturing-date', item: 'make-item', quantity: 'make-quantity', note: 'make-note' }, extra: { status: '製造開始' } },
            { btnId: 'sale-submit', sheet: 'T_販売', fields: { date: 'sales-date', buyer: 'sale-buyer', item: 'sale-item', quantity: 'sale-quantity', price: 'sale-price', shipping: 'sale-shipping', shippingCost: 'sale-shipping-cost', trackingNumber: 'sale-tracking-number', note: 'sale-note' }, extra: { status: '取引開始' } }
        ];

        configs.forEach(conf => {
            const btns = [document.getElementById(conf.btnId)];

            // 販売登録の場合は「入金待ち」ボタンも対象に含める
            if (conf.btnId === 'sale-submit') {
                const pendingBtn = document.getElementById('sale-submit-pending');
                if (pendingBtn) btns.push(pendingBtn);
            }

            btns.forEach(btn => {
                if (!btn || btn.dataset.bound) return;
                btn.dataset.bound = "true";
                btn.addEventListener('click', async () => {
                    if (btn.disabled || transactionSubmissionLocks_.has(conf.sheet)) return;
                    transactionSubmissionLocks_.add(conf.sheet);
                    try {
                    // ボタンIDによってステータスを上書き
                    const statusOverride = (btn.id === 'sale-submit-pending') ? { status: '入金待ち' } : {};
                    const payload = conf.extra ? { ...conf.extra, ...statusOverride } : { ...statusOverride };

                    for (const key in conf.fields) {
                        const el = document.getElementById(conf.fields[key]);
                        if (el) {
                            let val = el.value;
                            if (key === 'quantity') {
                                val = val.trim() === '' ? NaN : Number(val);
                            } else if (el.type === 'number') {
                                // 数値項目が空の場合は NaN を維持（バリデーションで検知するため）
                                val = val === '' ? NaN : parseFloat(val);
                            } else if (typeof val === 'string') {
                                val = val.trim();
                            }
                            payload[key] = val;
                        }
                    }

                    // 経費タブの特別なフラグ取得
                    if (conf.btnId === 'exp-submit') {
                        const stockCb = document.getElementById('exp-is-stock');
                        payload.isStock = (stockCb && stockCb.checked) ? 1 : 0;
                        const rctCb = document.getElementById('exp-receipt');
                        payload.receipt = (rctCb && rctCb.checked) ? 1 : 0;
                    }

                    // Add Sale Type and Shipping Payer for sales
                    if (conf.btnId === 'sale-submit') {
                        const typeRadio = document.querySelector('input[name="sales-type"]:checked');
                        payload.type = typeRadio ? typeRadio.value : 'business';

                        const payerRadio = document.querySelector('input[name="sale-shipping-payer"]:checked');
                        payload.shippingPayer = payerRadio ? payerRadio.value : '出品者';
                    }

                    // --- 登録前バリデーション ---
                    const error = validateData(conf.sheet, payload);
                    if (error) {
                        alert(`入力エラー:\n${error}`);
                        return;
                    }

                    if (conf.sheet === 'T_製造' && (true /* QA_MANUFACTURING_BOM_IDS */)) {
                        try {
                            payload.qaBomSignature = (await loadQaFormBom_(payload.item)).signature;
                        } catch (error) {
                            showToast(error.message, 'error');
                            return;
                        }
                        if (document.getElementById('make-item').value !== payload.item ||
                            Number(document.getElementById('make-quantity').value) !== payload.quantity) return;
                    }
                    const confirmation = confirmTransaction_(conf.sheet, 'new', payload);
                    if (confirmation === false || (confirmation !== true && !await confirmation)) return;
                    if (conf.sheet === 'T_経費' && !confirmNewExpenseProducts_([payload])) return;
                    await handleSubmission(btn, conf.sheet, payload);
                    } finally {
                        transactionSubmissionLocks_.delete(conf.sheet);
                    }
                });
            });
        });
    }

    /**
     * 共通バリデーションロジック
     */
    function validateData(sheet, data, isUpdate = false) {
        const configs = [
            { btnId: 'buy-submit', sheet: 'T_仕入', fields: { date: 'purchase-date', status: 'buy-status-entry', vendor: 'buy-vendor', item: 'buy-item', price: 'buy-price', quantity: 'buy-quantity', payment: 'buy-payment', category: 'buy-category', note: 'buy-note' } },
            { btnId: 'exp-submit', sheet: 'T_経費', fields: { date: 'expense-date', status: 'exp-status-entry', account: 'exp-account', vendor: 'exp-vendor', item: 'exp-item', price: 'exp-price', quantity: 'exp-quantity', payment: 'exp-payment', note: 'exp-note' } },
            { btnId: 'make-submit', sheet: 'T_製造', fields: { date: 'manufacturing-date', item: 'make-item', quantity: 'make-quantity', note: 'make-note' } },
            { btnId: 'sale-submit', sheet: 'T_販売', fields: { date: 'sales-date', buyer: 'sale-buyer', item: 'sale-item', quantity: 'sale-quantity', price: 'sale-price', shipping: 'sale-shipping', shippingCost: 'sale-shipping-cost', trackingNumber: 'sale-tracking-number', note: 'sale-note' } }
        ];
        const confFields = (configs.find(c => c.sheet === sheet) || {}).fields || {};

        const rules = {
            'T_仕入': [
                { key: 'date', label: '仕入日', required: true },
                { key: 'status', label: 'ステータス', required: true },
                { key: 'vendor', label: '仕入先', required: true },
                { key: 'item', label: '品名', required: true },
                { key: 'price', label: '価格', required: true, min: 0 },
                { key: 'quantity', label: '数量', required: true, min: 1 },
                { key: 'payment', label: '支払方法', required: true },
                { key: 'category', label: '区分', required: true }
            ],
            'T_経費': [
                { key: 'date', label: '注文日', required: true },
                { key: 'status', label: 'ステータス', required: true },
                { key: 'account', label: '仕訳', required: true },
                { key: 'vendor', label: '購入先', required: true },
                { key: 'item', label: '品名・内容', required: true },
                { key: 'price', label: '価格', required: true, min: 0 },
                { key: 'quantity', label: '数量', required: true, min: 1 },
                { key: 'payment', label: '支払方法', required: true }
            ],
            'T_製造': [
                { key: 'date', label: '製造開始日', required: true },
                { key: 'item', label: '品名', required: true },
                { key: 'quantity', label: '製造数量', required: true, min: 1 }
            ],
            'T_販売': [
                { key: 'date', label: '販売開始日', required: true },
                { key: 'buyer', label: '売先', required: true },
                { key: 'item', label: '販売品名', required: true },
                { key: 'quantity', label: '数量', required: true, min: 1 },
                { key: 'price', label: '販売価格', required: true, min: 0 },
                { key: 'shipping', label: '発送方法', required: true },
                { key: 'shippingCost', label: '送料合計', required: true, min: 0 }
            ]
        };

        const sheetRules = rules[sheet];
        if (!sheetRules) return null;
        if (sheet === 'T_仕入' && !isUpdate && (typeof data.item !== 'string' || !data.item.trim())) {
            return '「品名」を入力してください。';
        }
        const quantityControl = document.getElementById(confFields.quantity);
        const plannedEmpty = data.status === '購入予定' && Number.isNaN(data.quantity);
        if (!isUpdate && (sheet === 'T_販売' || quantityControl?.dataset.quantitySelect === 'true') && !plannedEmpty && (!Number.isSafeInteger(data.quantity) || data.quantity < 1)) {
            return '数量は1以上の整数で入力してください。';
        }

        for (const rule of sheetRules) {
            const val = data[rule.key];

            // 必須チェック
            if (rule.required) {
                // 購入予定の必須チェックを緩和する。新規仕入の品名は上で確認済み。
                const isPlanned = (data.status === '購入予定');

                if (!isPlanned) {
                    if (val === undefined || val === null || val === '' || (typeof val === 'number' && isNaN(val))) {
                        return `「${rule.label}」を入力してください。`;
                    }
                }
            }

            // 数値チェック（最小値）
            if (rule.min !== undefined && typeof val === 'number') {
                // 購入予定の場合は数値の最小値チェックをスキップ
                const isPlanned = (data.status === '購入予定');

                if (!isPlanned) {
                    if (val < rule.min) {
                        return `「${rule.label}」は ${rule.min} 以上の数値を入力してください。`;
                    }
                }
            }

            // suggest-strict のバリデーション (新規登録時のみ実行)
            const el = document.getElementById(confFields[rule.key]);
            if (el && el.dataset.type === 'suggest-strict' && !isUpdate) {
                // 販売タブで「個人用」が選択されている場合は、マスタチェックをスキップする
                const isPersonalSales = (sheet === 'T_販売' && data.type === 'personal');
                if (!isPersonalSales) {
                    const masterName = el.dataset.master;
                    const masterData = currentMasters[masterName] || [];

                    // 除外フィールドを考慮して品名などのキーフィールドを特定
                    const excludeFields = ['表示順', '使用FLG', 'カテゴリ', '手数料率', '送料', '用途区分', '説明', 'デフォルト仕訳', '役割（タイプ）', '対象機能', '画面名称', '商品ID', '仕入先ID', '売先ID', '発送ID', '仕訳ID', '画像URL'];
                    const priorityFields = ['品名', '完成品名', '名称', 'ステータス名称', '仕入先', '売先', '発送方法', '仕訳名'];

                    let keyField = priorityFields.find(k => masterData.length > 0 && masterData[0].hasOwnProperty(k));
                    if (!keyField && masterData.length > 0) {
                        keyField = Object.keys(masterData[0]).find(k => !excludeFields.includes(k));
                    }

                    if (keyField) {
                        const exists = masterData.some(r => String(r[keyField]) === String(val));
                        if (!exists) {
                            return `「${rule.label}」にリスト外の値（${val}）が入力されています。マスタに登録済みの名称を選択してください。`;
                        }
                    }
                }
            }
        }

        // 特別なビジネスルール: 販売時の在庫チェック（簡易版 - フロントにある最新データで確認）
        // 履歴更新時は既に引当済みのためスキップ
        if (sheet === 'T_販売' && !isUpdate) {
            const isPersonal = data.type === 'personal';
            const productName = data.item;
            const qty = data.quantity;

            // マスタに存在する商品のみチェック（個人用の新規品名はスルー）
            const stockItem = (currentMasters['T_在庫集計'] || []).find(s => s['品名'] === productName);
            if (stockItem) {
                const currentQty = parseFloat(stockItem['現在庫数']) || 0;
                if (qty > currentQty) {
                    return `在庫不足です。「${productName}」の現在庫は ${currentQty} です。`;
                }
            }
        }

        return null;
    }

    // valueの代入ではinputイベントが発火しないため、補完処理を起動せず×だけを同期する。
    function syncEntryClearButtons_(entry) {
        entry?.querySelectorAll('.input-clear-wrapper').forEach(wrapper => {
            const input = wrapper.querySelector('input');
            const button = wrapper.querySelector('.input-clear-btn');
            if (button) button.classList.toggle('visible', Boolean(input?.value));
        });
    }

    function resetEntryItemDisplays_(entry) {
        if (!entry) return;
        entry.querySelectorAll('[data-quantity-select="true"]').forEach(input => {
            delete input.dataset.quantityCustomValue;
            syncQuantityChoice_(input, true);
        });
        entry.querySelectorAll('.input-image-preview').forEach(preview => {
            preview.innerHTML = '';
            preview.classList.remove('visible');
        });
        syncEntryClearButtons_(entry);
    }

    async function handleSubmission(btn, sheet, data) {
        if (btn.disabled) return;
        let mfStorageKey = '';
        if (sheet === 'T_製造') {
            mfStorageKey = 'inventory_mf_start_' + GAS_URL;
            // BOMの再照合で証明値が変わっても、再送には同じ処理番号を使う。
            const { qaBomSignature, ...requestFields } = data;
            const signature = JSON.stringify(requestFields);
            let saved;
            try { saved = JSON.parse(localStorage.getItem(mfStorageKey) || 'null'); } catch (_) {}
            data.requestId = saved?.signature === signature ? saved.id : mfRequestId_();
            try { localStorage.setItem(mfStorageKey, JSON.stringify({ signature, id: data.requestId })); } catch (_) {}
        }
        const originalHTML = btn.innerHTML;
        setButtonBusy_(btn, true, '登録中…');

        const refreshScope = (sheet === 'T_仕入') ? 'purchase' :
            (sheet === 'T_経費') ? 'expense' :
                (sheet === 'T_製造') ? 'manufacturing' :
                    (sheet === 'T_販売') ? 'sales' : 'all';

        try {
            const response = await fetchAPI('registerTransaction', { sheet: sheet, data: data, scope: refreshScope });
            if (sheet === 'T_製造' && response.status === 'review') {
                mfSync_(response);
                if (response.id) await mfOpen_(response.id,'recover');
                return;
            }
            if (response.status === 'success') {
                if (mfStorageKey) { try { localStorage.removeItem(mfStorageKey); } catch (_) {} }

                // 入力フォームの初期化
                // 履歴の絞り込み欄や編集中の履歴まで消さず、新規登録カードだけを対象にする。
                const tabContent = btn.closest('.card');
                if (tabContent) {
                    const inputs = tabContent.querySelectorAll('input:not([type="radio"]):not([type="checkbox"]), select, textarea');
                    inputs.forEach(input => {
                        input.value = '';
                    });

                    // 販売タブの場合は数量を1にリセット (提案35)
                    if (sheet === 'T_販売') {
                        const qtyInput = document.getElementById('sale-quantity');
                        if (qtyInput) qtyInput.value = '1';

                        updateSaleStockCheck('', '');
                    }
                    if (sheet === 'T_製造') updateBOMCheck('', '');
                    if (sheet === 'T_経費') {
                        const receipt = tabContent.querySelector('#exp-receipt');
                        if (receipt) receipt.checked = false;
                    }

                    // 日付等の初期値再セット
                    const defaultDates = tabContent.querySelectorAll('input[type="date"]');
                    const d = new Date();
                    const ymd = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
                    defaultDates.forEach(el => el.value = ymd);

                    const defaultQtys = tabContent.querySelectorAll('input[type="number"]');
                    defaultQtys.forEach(el => { if (el.id.includes('quantity') && el.id !== 'sale-quantity') el.value = ''; });
                    resetEntryItemDisplays_(tabContent);
                }
                // 履歴と在庫状況を即時更新してUIに反映 (高速化対応)
                if (response.newRecord && response.sheetName) {
                    console.time('Client:IncrementalUpdate(New)');

                    // 1. 履歴データの生データを更新
                    if (!lastRawData[response.sheetName]) lastRawData[response.sheetName] = [];
                    lastRawData[response.sheetName].push(response.newRecord);

                    // 2. 在庫集計が同梱されている場合は更新
                    if (response.inventorySummary) {
                        currentMasters['T_在庫集計'] = response.inventorySummary;
                    }

                    // 3. 全データを再集計・再描画
                    const processed = processClientData(lastRawData);
                    lastHistoryData = processed;
                    renderAllHistory(processed);

                    console.timeEnd('Client:IncrementalUpdate(New)');
                    saveHistoryToCache(lastRawData);
                } else if ((response.data && response.data.historyData) || response.historyData) {
                    // 履歴データが含まれている場合の処理
                    const hData = response.historyData || response.data.historyData;
                    lastRawData = Object.assign({}, lastRawData, hData.rawData);
                    const processed = processClientData(lastRawData);
                    lastHistoryData = processed;
                    renderAllHistory(processed);
                    if ((sheet === 'T_仕入' || sheet === 'T_製造') && hData.rawData?.['T_在庫集計']) {
                        syncShippingInventory_(hData.rawData['T_在庫集計']);
                    } else {
                        refreshInventoryUI(); // 在庫一覧も更新
                    }
                    saveHistoryToCache(lastRawData);
                } else {
                    // 最終手段
                    await fetchHistory(refreshScope);
                }

                // マスタ情報の更新（新規マスタ追加があった時のみ）
                if (response.masterAdded) {
                    console.log("Master added, refreshing system data...");
                    initSystem();
                }

                showToast('登録しました');
            } else {
                throw new Error(response.message);
            }
        } catch (e) {
            console.error(e);
            showToast("登録失敗: " + e.message, 'error');
            if (sheet === 'T_製造' && data.qaBomSignature) {
                qaFormBomRequest_ = null;
                updateBOMCheck(document.getElementById('make-item').value, document.getElementById('make-quantity').value);
            }
            btn.innerHTML = originalHTML;
            btn.disabled = false;
        } finally {
            setButtonBusy_(btn, false);
        }
    }

    function collectInventoryProgress(history = {}) {
        const totals = new Map();
        const add = (row, field, quantity) => {
            const name = String(row['品名'] || row['完成品名'] || row['商品名'] || '').trim();
            const value = Number(quantity);
            if (!name || !Number.isFinite(value) || value <= 0) return;
            if (!totals.has(name)) totals.set(name, { purchase: 0, manufacturing: 0, expense: 0, planned: 0 });
            totals.get(name)[field] += value;
        };
        for (const row of history['T_仕入'] || []) {
            const status = String(row['ステータス'] || '').trim();
            if (status === '注文済み') add(row, 'purchase', row['数量']);
            if (status === '購入予定') add(row, 'planned', row['数量']);
        }
        for (const row of history['T_製造'] || []) {
            if (['製造開始', '製造中', 'テスト中', '梱包中'].includes(String(row['ステータス'] || '').trim())) {
                const state = typeof mfClientState_ === 'function' ? mfClientState_(row) : null;
                add(row, 'manufacturing', state ? ['製造開始','製造中','テスト中','梱包中'].reduce((n,k) => n + (state.counts?.[k] || 0),0) : row['数量'] ?? row['製造数量']);
            }
        }
        for (const row of history['T_経費'] || []) {
            const status = String(row['ステータス'] || '').trim();
            if (status === '注文済み' && Number(row['管理対象']) === 1) add(row, 'expense', row['数量']);
            // 購入予定は既存アラートと同じく、仕入・経費を合算する。
            if (status === '購入予定') add(row, 'planned', row['数量']);
        }
        return totals;
    }

    function inventoryProgressBadges(progress) {
        if (!progress) return '';
        const badges = [
            ['purchase', 'pur', 'cart-outline', '仕入中'],
            ['manufacturing', 'mfg', 'hammer-outline', '製造中'],
            ['expense', 'exp', 'receipt-outline', '経費注文中'],
            ['planned', 'planned', 'calendar-outline', '購入予定']
        ];
        return badges.filter(([field]) => progress[field] > 0).map(([field, cls, icon, title]) => {
            const label = title + ' ' + progress[field].toLocaleString() + '個';
            return `<span class="alert-processing-badge ${cls}" title="${escapeHtml(label)}"><ion-icon name="${icon}"></ion-icon><span class="inventory-progress-text">${escapeHtml(label)}</span></span>`;
        }).join('');
    }

    function qaStocktakeTargets_(ids, counted) {
        return ids.map(productId => {
            const snapshot = counted[productId];
            if (!isQaStockProductId_(productId) || !snapshot) throw new Error('棚卸した商品IDと数量を確認してください。');
            const {itemName, logicalQty, actualQty, diff} = snapshot;
            return {itemName, productId, logicalQty, actualQty, diffQty:diff};
        });
    }

    function renderStockList(stockData) {
        const container = document.getElementById('stock-list-body');
        const badge = document.querySelector('.count-badge');
        if (!container) return;

        container.innerHTML = '';
        let safeData = stockData || [];

        // フィルタ適用：未確認のみ（サイクルカウント基準）
        if (stocktakeSession.uncheckedOnly) {
            const now = new Date();
            const cycleDays = 30; // 30日を基準とする

            safeData = safeData.filter(row => {
                const lastDateVal = row['最終棚卸日'];
                let isRecent = false;
                if (lastDateVal) {
                    const d = new Date(lastDateVal);
                    const diffTime = Math.abs(now - d);
                    const diffDays = Math.ceil(diffTime / (1000 * 60 * 60 * 24));
                    isRecent = diffDays <= cycleDays;
                }
                const isVerifiedInSession = stocktakeSession.verifiedItems.has(row['商品ID']);
                return !isRecent && !isVerifiedInSession;
            });
        }

        if (badge) badge.textContent = safeData.length + '点';

        if (safeData.length === 0) {
            const msg = isStocktakeMode ? (stocktakeSession.uncheckedOnly ? 'サイクル期間内の未確認品目はありません' : '対象品目なし') : (currentMasters['T_在庫集計'] ? '表示できる在庫はありません' : '在庫データを取得できませんでした。');
            container.innerHTML = `<div style="text-align:center; padding: 40px; color: var(--text-secondary);">${msg}</div>`;
            return;
        }

        const now = new Date();

        const progressByItem = isStocktakeMode ? new Map() : collectInventoryProgress(lastHistoryData?.history);
        safeData.forEach(row => {
            const itemName = row['品名'];
            const productId = row['商品ID'];
            const category = row['カテゴリ'] || row['商品区分'] || '';
            const rawQty = parseFloat(row['現在庫数']);
            const stockQty = isNaN(rawQty) ? 0 : rawQty;

            const rawThreshold = parseFloat(row['閾値']);
            const threshold = isNaN(rawThreshold) ? 10 : rawThreshold;
            const useFlag = parseInt(row['使用FLG']) !== 0;

            const lastStocktakeDate = row['最終棚卸日'] ? new Date(row['最終棚卸日']) : null;
            const isRecent = lastStocktakeDate && (Math.abs(now - lastStocktakeDate) / (1000 * 60 * 60 * 24) <= 30);
            const isVerified = isRecent || stocktakeSession.verifiedItems.has(productId);

            const card = document.createElement('div');
            card.className = 'stock-item-card';
            if (!useFlag) card.classList.add('inactive-row');
            if (isVerified && isStocktakeMode) card.classList.add('verified-row');

            const itemInMaster = qaStockProductForRow_(currentMasters['M_商品'] || [], row);
            const imageUrl = safeHttpsUrl(itemInMaster?.['画像URL']);
            const itemID = row['商品ID'] || '';
            const location = row['保管場所'] || (itemInMaster && itemInMaster['保管場所']) || '';
            const barcode = (itemInMaster && itemInMaster['QR/バーコード']) || row['QR/バーコード'] || '';

            card.setAttribute('data-item-name', itemName);
            card.setAttribute('data-item-id', itemID);
            card.setAttribute('data-barcode', barcode);
            card.setAttribute('data-location', location);

            if (isStocktakeMode) {
                // ---- 棚卸モードのカード ----
                const saved = stocktakeData[productId];
                const currentActual = saved ? saved.actualQty : stockQty;
                const currentDiff = saved ? saved.diff : 0;

                let diffText = currentDiff > 0 ? '+' + currentDiff : String(currentDiff);
                let diffClass = currentDiff > 0 ? 'diff-plus' : (currentDiff < 0 ? 'diff-minus' : 'diff-zero');

                card.innerHTML = `
                    <div class="card-header">
                        <div class="product-thumb-container">
                            ${imageUrl ? `<img src="${escapeHtml(productThumbnailUrl_(imageUrl))}" data-full-image-url="${escapeHtml(imageUrl)}" loading="lazy">` : `<ion-icon name="image-outline"></ion-icon>`}
                        </div>
                        <div class="card-main-info">
                            <div class="card-product-name">${escapeHtml(itemName)}</div>
                            <div class="card-category-badge">${escapeHtml(category)}</div>
                            <div class="card-sub-info">
                                ${itemID ? `<span class="id-badge">${escapeHtml(itemID)}</span>` : ''}
                                ${barcode ? `<span class="barcode-badge"><ion-icon name="barcode-outline"></ion-icon>${escapeHtml(barcode)}</span>` : ''}
                                ${location ? parseStorageLocations_(location).map(loc => `<span class="location-badge"><ion-icon name="location-outline"></ion-icon>${escapeHtml(loc)}</span>`).join('') : ''}
                                ${lastStocktakeDate ? `前回: ${lastStocktakeDate.toLocaleDateString()} ` : ''}
                                ${isRecent ? `<span class="stocktake-done-badge"><ion-icon name="checkmark"></ion-icon>完了</span>` : ''}
                            </div>
                        </div>
                        <button class="verify-btn ${isVerified ? 'verified' : ''}" title="${isVerified ? '未確認に戻す' : '確認済みにする'}">
                            <ion-icon name="${isVerified ? 'checkmark-done' : 'checkmark'}"></ion-icon>
                        </button>
                    </div>
                    <div class="card-controls">
                        <div class="control-group">
                            <span class="control-label">現在庫</span>
                            <span class="control-value">${stockQty}</span>
                        </div>
                        <div class="control-group" style="align-items: center;">
                            <span class="control-label">実在庫入力</span>
                            <div class="stepper-placeholder"></div>
                        </div>
                        <div class="control-group" style="align-items: flex-end;">
                            <span class="control-label">差異</span>
                            <span class="diff-badge ${diffClass}">${diffText}</span>
                        </div>
                    </div>
                `;

                const stepperPlaceholder = card.querySelector('.stepper-placeholder');
                const verifyBtn = card.querySelector('.verify-btn');
                const validId = isQaStockProductId_(productId) &&
                    Boolean(uniqueQaStockMatch_(currentMasters['T_在庫集計'], '商品ID', productId));

                const stepper = createStepper(currentActual, (newVal) => {
                    const diff = newVal - stockQty;
                    stocktakeData[productId] = { itemName, logicalQty:stockQty, actualQty:newVal, diff };

                    if (!stocktakeSession.verifiedItems.has(productId)) {
                        stocktakeSession.verifiedItems.add(productId);
                        verifyBtn.classList.add('verified');
                        card.classList.add('verified-row');
                        verifyBtn.querySelector('ion-icon').setAttribute('name', 'checkmark-done');
                    }

                    const diffBadge = card.querySelector('.diff-badge');
                    diffBadge.textContent = diff > 0 ? '+' + diff : String(diff);
                    diffBadge.className = 'diff-badge ' + (diff > 0 ? 'diff-plus' : (diff < 0 ? 'diff-minus' : 'diff-zero'));

                    updateStocktakeSummary();
                });
                stepperPlaceholder.appendChild(stepper);

                if (!validId) {
                    verifyBtn.disabled = true;
                    verifyBtn.title = '在庫集計の商品IDを確認してください';
                    stepper.querySelectorAll('input, button').forEach(control => { control.disabled = true; });
                }
                verifyBtn.addEventListener('click', () => {
                    const currentlyVerified = stocktakeSession.verifiedItems.has(productId);
                    if (currentlyVerified) {
                        stocktakeSession.verifiedItems.delete(productId);
                        verifyBtn.classList.remove('verified');
                        card.classList.remove('verified-row');
                        verifyBtn.querySelector('ion-icon').setAttribute('name', 'checkmark');
                        const input = stepper.querySelector('input');
                        input.value = stockQty;
                        delete stocktakeData[productId];
                        const diffBadge = card.querySelector('.diff-badge');
                        diffBadge.textContent = '0';
                        diffBadge.className = 'diff-badge diff-zero';
                    } else {
                        stocktakeSession.verifiedItems.add(productId);
                        verifyBtn.classList.add('verified');
                        card.classList.add('verified-row');
                        verifyBtn.querySelector('ion-icon').setAttribute('name', 'checkmark-done');
                        if (!stocktakeData[productId]) {
                            stocktakeData[productId] = { itemName, logicalQty:stockQty, actualQty:stockQty, diff:0 };
                        }
                    }
                    updateStocktakeSummary();
                });

            } else {
                // ---- 通常モードのカード ----
                const isDanger = stockQty < threshold;
                const pendingThreshold = pendingStockChanges.thresholds[productId];
                const displayThreshold = (pendingThreshold !== undefined) ? pendingThreshold : threshold;
                const pendingStatus = pendingStockChanges.statuses[productId];
                const currentUseFlag = (pendingStatus !== undefined) ? (pendingStatus !== 0) : useFlag;

                const isThresholdDirty = pendingThreshold !== undefined;
                const isStatusDirty = pendingStatus !== undefined;
                const isRowDirty = isThresholdDirty || isStatusDirty;

                card.innerHTML = `
                    <div class="card-header">
                        <div class="product-thumb-container">
                            ${imageUrl ? `<img src="${escapeHtml(productThumbnailUrl_(imageUrl))}" data-full-image-url="${escapeHtml(imageUrl)}" loading="lazy">` : `<ion-icon name="image-outline"></ion-icon>`}
                        </div>
                        <div class="card-main-info">
                            <div class="card-product-name clickable" data-name="${escapeHtml(itemName)}" data-category="${escapeHtml(category)}" onclick="navigateToTransactionForm(this.dataset.name, this.dataset.category)">${escapeHtml(itemName)}</div>
                            <div class="card-category-badge">${escapeHtml(category)}</div>
                            <div class="card-sub-info">
                                ${itemID ? `<span class="id-badge">${escapeHtml(itemID)}</span>` : ''}
                                ${barcode ? `<span class="barcode-badge"><ion-icon name="barcode-outline"></ion-icon>${escapeHtml(barcode)}</span>` : ''}
                                ${location ? parseStorageLocations_(location).map(loc => `<span class="location-badge"><ion-icon name="location-outline"></ion-icon>${escapeHtml(loc)}</span>`).join('') : ''}
                            </div>
                        </div>
                        <div class="status-icon-wrap">
                            <ion-icon name="${isDanger ? 'alert-circle' : 'checkmark-circle'}" 
                                        class="status-icon ${isDanger ? 'danger' : 'success'}"
                                        title="${isDanger ? '在庫不足' : '在庫あり'}"></ion-icon>
                        </div>
                    </div>
                    <div class="card-controls">
                        <div class="control-group">
                            <span class="control-label">現在庫</span>
                            <span class="control-value" style="color: ${isDanger ? '#ef4444' : 'var(--accent-green)'}">${stockQty}</span>
                        </div>
                        <div class="control-group" style="align-items: center;">
                            <span class="control-label">アラート閾値</span>
                            <div class="stepper-placeholder"></div>
                        </div>
                        <div class="card-actions action-col" style="margin-top: 4px;">
                            <button class="camera-btn" data-name="${escapeHtml(itemName)}" onclick="triggerPhotoUpload(this.dataset.name)" title="写真を登録/変更" style="margin-left:0;">
                                <ion-icon name="camera-outline"></ion-icon>
                            </button>
                            <button class="update-mini-btn no-text btn-save-threshold ${isThresholdDirty ? 'is-dirty' : ''}" title="閾値の変更を取り消す" aria-label="閾値の変更を取り消す">
                                <ion-icon name="arrow-undo-outline"></ion-icon>
                            </button>
                            <button class="update-mini-btn no-text secondary-action btn-archive-item ${isStatusDirty ? 'is-dirty' : ''}" title="${currentUseFlag ? '廃盤にする' : '復活させる'}">
                                <ion-icon name="${currentUseFlag ? 'archive-outline' : 'refresh-outline'}"></ion-icon>
                            </button>
                        </div>
                    </div>
                `;

                const progressBadges = inventoryProgressBadges(progressByItem.get(String(itemName || '').trim()));
                if (progressBadges) {
                    const progressRow = document.createElement('div');
                    progressRow.className = 'inventory-progress-badges';
                    progressRow.setAttribute('aria-label', '進行中の数量（現在庫には含みません）');
                    progressRow.innerHTML = progressBadges;
                    card.appendChild(progressRow);
                }

                if (isRowDirty) card.classList.add('is-dirty-row');

                const stepperPlaceholder = card.querySelector('.stepper-placeholder');
                const statusIconWrap = card.querySelector('.status-icon-wrap');
                const stockValCell = card.querySelector('.control-value');
                const saveBtn = card.querySelector('.btn-save-threshold');
                const archiveBtn = card.querySelector('.btn-archive-item');

                const stepper = createStepper(displayThreshold, (newThreshold) => {
                    const original = threshold;
                    if (!isNaN(newThreshold) && newThreshold !== original) {
                        pendingStockChanges.thresholds[productId] = newThreshold;
                    } else {
                        delete pendingStockChanges.thresholds[productId];
                    }
                    const danger = stockQty < (isNaN(newThreshold) ? threshold : newThreshold);
                    statusIconWrap.innerHTML = `
                        <ion-icon name="${danger ? 'alert-circle' : 'checkmark-circle'}" 
                                   class="status-icon ${danger ? 'danger' : 'success'}"
                                   title="${danger ? '在庫不足' : '在庫あり'}"></ion-icon>
                    `;
                    stockValCell.style.color = danger ? '#ef4444' : 'var(--accent-green)';
                    updateStockUpdateBar();
                    const isDirty = pendingStockChanges.thresholds[productId] !== undefined || pendingStockChanges.statuses[productId] !== undefined;
                    card.classList.toggle('is-dirty-row', isDirty);
                    saveBtn.classList.toggle('is-dirty', pendingStockChanges.thresholds[productId] !== undefined);
                });
                stepperPlaceholder.appendChild(stepper);

                saveBtn.addEventListener('click', () => {
                    if (pendingStockChanges.thresholds[productId] !== undefined) {
                        const original = threshold;
                        stepper.querySelector('input').value = original;
                        delete pendingStockChanges.thresholds[productId];
                        const danger = stockQty < original;
                        statusIconWrap.innerHTML = `
                            <ion-icon name="${danger ? 'alert-circle' : 'checkmark-circle'}" 
                                       class="status-icon ${danger ? 'danger' : 'success'}"
                                       title="${danger ? '在庫不足' : '在庫あり'}"></ion-icon>
                        `;
                        stockValCell.style.color = danger ? '#ef4444' : 'var(--accent-green)';
                        const isDirty = pendingStockChanges.statuses[productId] !== undefined;
                        card.classList.toggle('is-dirty-row', isDirty);
                        saveBtn.classList.toggle('is-dirty', false);
                        updateStockUpdateBar();
                    }
                });

                if (!isQaStockProductId_(productId) ||
                    !uniqueQaStockMatch_(currentMasters['T_在庫集計'], '商品ID', productId)) {
                    stepper.querySelectorAll('input, button').forEach(control => { control.disabled = true; });
                    saveBtn.disabled = true;
                    archiveBtn.disabled = true;
                    archiveBtn.title = '在庫集計の商品IDを確認してください';
                }
                archiveBtn.addEventListener('click', () => {
                    const currentStatus = (pendingStockChanges.statuses[productId] !== undefined) ? pendingStockChanges.statuses[productId] : (useFlag ? 1 : 0);
                    const newStatus = currentStatus === 1 ? 0 : 1;
                    if (newStatus === (useFlag ? 1 : 0)) {
                        delete pendingStockChanges.statuses[productId];
                    } else {
                        pendingStockChanges.statuses[productId] = newStatus;
                    }
                    const isNowActive = newStatus === 1;
                    archiveBtn.querySelector('ion-icon').setAttribute('name', isNowActive ? 'archive-outline' : 'refresh-outline');
                    archiveBtn.title = isNowActive ? '廃盤にする' : '復活させる';
                    const isDirty = pendingStockChanges.thresholds[productId] !== undefined || pendingStockChanges.statuses[productId] !== undefined;
                    card.classList.toggle('is-dirty-row', isDirty);
                    archiveBtn.classList.toggle('is-dirty', pendingStockChanges.statuses[productId] !== undefined);
                    updateStockUpdateBar();
                });
            }
            container.appendChild(card);
        });
    }


    /**
     * ▲▼ボタン付きのステッパーUIを作成する
     */
    function createStepper(initialValue, onChange) {
        // ... (existing createStepper implementation)
        const container = document.createElement('div');
        container.className = 'stepper-container';

        const btnMinus = document.createElement('button');
        btnMinus.className = 'stepper-btn';
        btnMinus.innerHTML = '<ion-icon name="remove-outline"></ion-icon>';

        const input = document.createElement('input');
        input.type = 'number';
        input.className = 'stepper-input';
        input.value = initialValue;

        const btnPlus = document.createElement('button');
        btnPlus.className = 'stepper-btn';
        btnPlus.innerHTML = '<ion-icon name="add-outline"></ion-icon>';

        const update = () => {
            let val = parseFloat(input.value) || 0;
            if (val < 0) val = 0;
            input.value = val;
            onChange(val);
        };

        btnMinus.addEventListener('click', (e) => {
            e.stopPropagation();
            input.value = (parseFloat(input.value) || 0) - 1;
            update();
        });

        btnPlus.addEventListener('click', (e) => {
            e.stopPropagation();
            input.value = (parseFloat(input.value) || 0) + 1;
            update();
        });

        input.addEventListener('change', update);
        input.addEventListener('click', (e) => e.stopPropagation());

        container.appendChild(btnMinus);
        container.appendChild(input);
        container.appendChild(btnPlus);

        return container;
    }

    function updateStocktakeSummary() {
        const verifiedCountElm = document.getElementById('stocktake-verified-count');
        const diffCountElm = document.getElementById('stocktake-diff-count');

        // セッションで「済」にした品目数
        const verifiedCount = stocktakeSession.verifiedItems.size;

        // 差異がある品目数（stocktakeDataに登録されているもののうち、差異が0でないもの）
        const diffCount = Object.keys(stocktakeData).filter(n => stocktakeData[n].diff !== 0).length;

        if (verifiedCountElm) verifiedCountElm.textContent = verifiedCount;
        if (diffCountElm) diffCountElm.textContent = diffCount;

        const submitBtn = document.getElementById('stocktake-submit');
        if (submitBtn) submitBtn.disabled = (verifiedCount === 0);
    }

    /**
     * ---- スキャン機能のロジック ----
     */
    function setupScannerListeners() {
        const topScanBtn = document.getElementById('stock-scan-btn-top');
        const bottomScanBtn = document.getElementById('stocktake-scan-btn');
        const closeBtn = document.getElementById('scanner-close-btn');
        const fileBtn = document.getElementById('scanner-file-btn');
        const fileInput = document.getElementById('qr-file-input');

        if (topScanBtn) topScanBtn.addEventListener('click', () => startScanner());
        if (bottomScanBtn) bottomScanBtn.addEventListener('click', () => startScanner());
        if (closeBtn) closeBtn.addEventListener('click', () => stopScanner());

        if (fileBtn) fileBtn.addEventListener('click', () => fileInput.click());
        if (fileInput) {
            fileInput.addEventListener('change', e => {
                if (e.target.files.length === 0) return;
                const file = e.target.files[0];
                if (!html5QrCode) html5QrCode = new Html5Qrcode("reader");

                showToast('画像を解析中...', 'info');
                html5QrCode.scanFile(file, true)
                    .then(decodedText => {
                        onScanSuccess(decodedText);
                        stopScanner();
                    })
                    .catch(err => {
                        alert("QRコードを認識できませんでした。別の角度から撮影してください。");
                        console.error("Scan file error:", err);
                    });
            });
        }
    }

    function startScanner() {
        const overlay = document.getElementById('scanner-overlay');
        overlay.style.display = 'flex';

        if (typeof showToast === 'function') showToast('カメラを起動しています...', 'info');

        if (!html5QrCode) {
            html5QrCode = new Html5Qrcode("reader");
        }

        const config = { fps: 10, qrbox: { width: 250, height: 250 } };

        html5QrCode.start({ facingMode: "environment" }, config, onScanSuccess)
            .then(() => {
                if (typeof showToast === 'function') showToast('スキャナーが起動しました', 'success');
            })
            .catch(err => {
                console.error("Scanner start error:", err);
                const errorName = err.name || "";
                let msg = "カメラの起動に失敗しました。";
                if (errorName === "NotAllowedError") msg += "\nカメラの使用許可を確認してください。";
                else if (errorName === "NotFoundError") msg += "\nカメラが見つかりません。";
                else msg += "\n詳細: " + err;

                alert(msg);
                overlay.style.display = 'none';
            });
    }

    function stopScanner() {
        const overlay = document.getElementById('scanner-overlay');
        overlay.style.display = 'none';

        if (html5QrCode && html5QrCode.isScanning) {
            html5QrCode.stop().catch(err => console.error("Scanner stop error:", err));
        }
    }

    function onScanSuccess(decodedText, decodedResult) {
        console.log(`Scan Result: ${decodedText}`);
        stopScanner();

        // 1. 場所QRコードの判定 (LOC-XXXX, LOC:XXXX, または名称そのまま)
        const locationOptions = [
            '1_棚上：メイン', '2_棚中：サブ1', '3_棚下：梱包1',
            '4_押入上1：部品1', '5_押入上2：部品2', '6_押入上3：梱包2',
            '7_押入下1：サブ2', '8_押入下2：部品箱'
        ];

        let targetLoc = null;
        if (decodedText.startsWith('LOC-')) {
            targetLoc = decodedText.replace('LOC-', '');
        } else if (decodedText.startsWith('LOC:')) {
            targetLoc = decodedText.replace('LOC:', '');
        } else if (locationOptions.includes(decodedText)) {
            targetLoc = decodedText;
        }

        if (targetLoc) {
            const searchInput = document.getElementById('stock-search-input');
            if (searchInput) {
                // 在庫タブを表示
                const invTabBtn = document.querySelector('.nav-item[data-target="inventory"]');
                if (invTabBtn) invTabBtn.click();

                // 検索窓に値をセット
                searchInput.value = targetLoc;
                searchInput.dispatchEvent(new Event('input')); // 検索実行

                if (typeof showToast === 'function') showToast(`場所「${targetLoc}」で絞り込みました`, 'success');
            }
            return;
        }

        // 2. JANコードまたは商品IDを検索窓に入力して「在庫タブ」を表示
        const searchInput = document.getElementById('stock-search-input');
        if (searchInput) {
            // 在庫タブに切り替え
            const invTabBtn = document.querySelector('.nav-item[data-target="inventory"]');
            if (invTabBtn) invTabBtn.click();

            // 検索窓に値をセット
            searchInput.value = decodedText;
            searchInput.dispatchEvent(new Event('input')); // 検索実行

            if (typeof showToast === 'function') showToast(`スキャン結果: ${decodedText} で検索しました`, 'success');
        }
    }

    function setupStockUpdateListeners() {
        const thresholdBtn = document.getElementById('bulk-update-threshold');
        const statusBtn = document.getElementById('bulk-update-status');

        if (thresholdBtn) {
            thresholdBtn.addEventListener('click', () => handleBulkUpdate('thresholds'));
        }
        if (statusBtn) {
            statusBtn.addEventListener('click', () => handleBulkUpdate('statuses'));
        }
    }

    function updateStockUpdateBar() {
        const bar = document.getElementById('stock-update-bar');
        if (!bar) return;

        const countBadge = document.getElementById('pending-update-count');
        const thresholdBtn = document.getElementById('bulk-update-threshold');
        const statusBtn = document.getElementById('bulk-update-status');

        const thresholdCount = Object.keys(pendingStockChanges.thresholds).length;
        const statusCount = Object.keys(pendingStockChanges.statuses).length;
        const totalCount = new Set([...Object.keys(pendingStockChanges.thresholds), ...Object.keys(pendingStockChanges.statuses)]).size;

        if (totalCount > 0) {
            bar.style.display = 'flex';
            if (countBadge) countBadge.textContent = totalCount;
            if (thresholdBtn) thresholdBtn.disabled = (thresholdCount === 0);
            if (statusBtn) statusBtn.disabled = (statusCount === 0);
        } else {
            bar.style.display = 'none';
        }
        syncScrollTopStockBar();
    }

    function syncScrollTopStockBar() {
        const bar = document.getElementById('stock-update-bar');
        const button = document.getElementById('scroll-to-top-btn');
        if (!button) return;
        if (!bar || getComputedStyle(bar).display === 'none' || bar.offsetHeight === 0) {
            button.style.removeProperty('--stock-update-button-bottom');
            return;
        }
        // offsetHeightを使い、操作欄の登場アニメーション中のtransformは測定に含めない。
        const bottom = parseFloat(getComputedStyle(bar).bottom) || 0;
        button.style.setProperty('--stock-update-button-bottom', (bottom + bar.offsetHeight + 12) + 'px');
    }

    function setupScrollTopStockBar() {
        const bar = document.getElementById('stock-update-bar');
        if (!bar || !document.getElementById('scroll-to-top-btn')) return;
        if (typeof ResizeObserver !== 'undefined') {
            const observer = new ResizeObserver(syncScrollTopStockBar);
            observer.observe(bar, { box: 'border-box' });
        }
        window.addEventListener('resize', syncScrollTopStockBar);
        syncScrollTopStockBar();
    }

    async function handleBulkUpdate(type) {
        if (qaStockSettingsSaving) return;
        const updates = {...pendingStockChanges[type]};
        const count = Object.keys(updates).length;
        if (count === 0) return;

        const confirmMsg = type === 'thresholds'
            ? `${count}件の閾値変更を確定しますか？`
            : `${count}件の廃盤/復活設定を確定しますか？`;

        if (!confirm(confirmMsg)) return;
        qaStockSettingsSaving = true;

        const btn = document.getElementById(type === 'thresholds' ? 'bulk-update-threshold' : 'bulk-update-status');
        const originalHTML = btn.innerHTML;
        btn.innerHTML = '<ion-icon name="sync-outline" class="spinning"></ion-icon> 処理中...';
        btn.disabled = true;

        try {
            const payload = {
                byProductId: true,
                thresholdUpdates: type === 'thresholds' ? updates : null,
                statusUpdates: type === 'statuses' ? updates : null
            };

            const res = await fetchAPI('updateStockBulk', payload);
            if (res.status === 'success') {
                showToast(`${count}件の更新を完了しました`);

                qaSyncProductSettings_(res.data);
                for (const [id,value] of Object.entries(updates)) {
                    if (pendingStockChanges[type][id] === value) delete pendingStockChanges[type][id];
                }
                updateStockUpdateBar();
                updateNavBadges();

                // 再描画（検索条件を維持するためinputイベントを発火）
                const searchInput = document.getElementById('stock-search-input');
                if (searchInput) searchInput.dispatchEvent(new Event('input'));
            } else {
                throw new Error(res.message);
            }
        } catch (e) {
            alert('一括更新に失敗しました: ' + e.message);
        } finally {
            qaStockSettingsSaving = false;
            btn.innerHTML = originalHTML;
            btn.disabled = false;
        }
    }

    // ---- History Management ----
    /**
     * 履歴データの更新
     * @param {string} scope 'all', 'purchase', 'expense', 'manufacturing', 'sales', 'inventory', 'ledger'
     */
    async function fetchHistory(scope = 'all') {
        const requestSequence = ++displayRequestSequence_;
        try {
            const response = await fetchAPI('getHistory', { scope: scope });
            if (response.status === 'success') {
                if (requestSequence < displayAcceptedSequence_) return;
                displayAcceptedSequence_ = requestSequence;
                if (response.data.isRaw) {
                    console.time('Client:MergeAndRender');
                    // 取得した部分的なデータを既存の生データにマージ
                    lastRawData = Object.assign({}, lastRawData, response.data.rawData);

                    // マージ後の全データを使用して、フィルタリングと集計を再実行
                    const processed = processClientData(lastRawData);
                    lastHistoryData = processed;
                    renderAllHistory(processed);
                    refreshInventoryUI(); // 在庫一覧も更新
                    saveHistoryToCache(lastRawData, true);
                    console.timeEnd('Client:MergeAndRender');
                } else {
                    // フォールバック（旧形式）
                    const processed = processClientData(response.data.rawData || response.data);
                    lastHistoryData = processed;
                    renderAllHistory(processed);
                    refreshInventoryUI(); // 在庫一覧も更新
                }
            }
        } catch (e) {
            console.error("Failed to fetch history:", e);
        }
    }

    /**
     * 発送方法と追跡番号から運送会社の追跡URLを生成する
     */
    function getTrackingUrl(method, number) {
        if (!number) return null;
        const numberStr = String(number);
        const cleanNumber = numberStr.replace(/[^0-9A-Za-z]/g, '');
        if (!cleanNumber) return null;

        const m = (method || "").toLowerCase();

        // ヤマト運輸判定
        if (m.includes('らくらく') || m.includes('宅急便') || m.includes('ヤマト') || m.includes('クロネコ')) {
            return 'https://toi.kuronekoyamato.co.jp/cgi-bin/tneko?init&number1=' + cleanNumber;
        }

        // 日本郵便判定
        if (m.includes('ゆうゆう') || m.includes('ゆうパケット') || m.includes('郵便') || m.includes('レターパック') || m.includes('定形') || m.includes('クリックポスト') || m.includes('特定記録')) {
            return 'https://trackings.post.japanpost.jp/services/srv/search/direct?searchKind=S004&locale=ja&reqCodeNo1=' + cleanNumber;
        }

        // 判別できない場合は、一般的な桁数から推測（12桁はヤマト・郵便どちらもあり得るが、一旦ヤマトへ）
        if (cleanNumber.length === 12) {
            return 'https://toi.kuronekoyamato.co.jp/cgi-bin/tneko?init&number1=' + cleanNumber;
        }

        return null;
    }

    function renderHistoryCards(tab, data) {
        const container = document.getElementById(`${tab}-history-list`);
        if (!container) return;
        const renderId = (historyRenderIds.get(tab) || 0) + 1;
        historyRenderIds.set(tab, renderId);

        // データ読み込み中
        if (data === undefined) {
            container.innerHTML = `
                <div class="empty-history" style="padding: 40px; text-align: center; color: var(--text-muted);">
                    <ion-icon name="sync-outline" class="spinning" style="font-size: 24px; margin-bottom: 8px;"></ion-icon>
                    <div>履歴データを読み込み中...</div>
                </div>
            `;
            return;
        }

        container.innerHTML = '';

        // サマリーカードの件数バッジを更新
        const countEl = document.getElementById(`${tab}-history-count`);
        const count = (data && data.length) ? data.length : 0;
        if (countEl) countEl.textContent = `${count}件`;

        // 進行中集計の更新
        if (tab === 'manufacturing' || tab === 'sales') {
            const statusEl = document.getElementById(`${tab}-history-status`);
            if (statusEl && data && data.length > 0) {
                const statusCounts = {};
                data.forEach(item => {
                    const s = item['ステータス'] || '不明';
                    statusCounts[s] = (statusCounts[s] || 0) + 1;
                });
                const statusStr = Object.entries(statusCounts).map(([s, n]) => `${s}:${n}件`).join(' / ');
                statusEl.textContent = tab === 'sales' ? `${data.length}件(${statusStr})` : statusStr;
            } else if (statusEl) {
                statusEl.textContent = tab === 'sales' ? '発送・取引待ちはありません' : '進行中の製造はありません';
            }
        }

        const filter = historyFilters.get(tab) || {};
        const renderData = filterHistoryRows(tab, data || [], filter);
        const activeCount = Object.values(filter).filter(Boolean).length;
        const filterCount = document.getElementById(tab + "-history-filter-count");
        const clear = document.querySelector(".history-filter-clear[data-history-tab=" + tab + "]");
        if (filterCount) filterCount.textContent = renderData.length + "件 / 全" + count + "件" + (activeCount ? " ・ 条件" + activeCount + "件" : "");
        if (clear) clear.hidden = !activeCount;
        updateHistoryFilterOptions(tab, data || [], filter);
        const bulk = getHistoryBulkState(tab);
        {
            const visibleIds = new Set(renderData.filter(row => !getHistoryBulkReason(tab, row)).map(row => String(row[bulkStatusSpec_(tab).id])));
            for (const id of bulk.selected) {
                if (!visibleIds.has(id)) bulk.selected.delete(id);
            }
            // 同期・絞り込みによる再描画後は古い確認画面を再利用しない。
            bulk.preview = '';
            const preview = document.querySelector('#' + tab + '-bulk-controls [data-bulk="preview"]');
            if (preview) preview.hidden = true;
            updateHistoryBulkControls(tab);
        }

        if (!data || data.length === 0) {
            container.innerHTML = '<p class="empty-msg">現在進行中の履歴はありません</p>';
            return;
        }

        if (!renderData || renderData.length === 0) {
            container.innerHTML = '<p class="empty-msg">条件に一致する履歴はありません</p>';
            return;
        }

        // --- 描画最適化ロジック ---
        const CHUNK_SIZE = 50; // 1回あたりに描画する件数
        let index = 0;

        function renderChunk() {
            if (historyRenderIds.get(tab) !== renderId) return;
            const fragment = document.createDocumentFragment();
            const limit = Math.min(index + CHUNK_SIZE, renderData.length);

            for (; index < limit; index++) {
                const item = renderData[index];
                const card = createHistoryCardElement(tab, item);
                if (bulk.mode) {
                    const id = String(item[bulkStatusSpec_(tab).id]);
                    const reason = getHistoryBulkReason(tab, item);
                    const label = document.createElement('label');
                    label.className = 'history-bulk-selection';
                    const checkbox = document.createElement('input');
                    checkbox.type = 'checkbox';
                    checkbox.checked = bulk.selected.has(id);
                    checkbox.disabled = bulk.busy || Boolean(bulk.pending) || Boolean(reason);
                    checkbox.onchange = () => {
                        if (!checkbox.checked) bulk.selected.delete(id);
                        else if (bulk.selected.size < 20) bulk.selected.add(id);
                        else checkbox.checked = false;
                        bulk.preview = '';
                        const preview = document.querySelector('#' + tab + '-bulk-controls [data-bulk="preview"]');
                        if (preview) preview.hidden = true;
                        updateHistoryBulkControls(tab);
                    };
                    label.append(checkbox, reason ? '対象外：' + reason : ' 一括変更の対象にする');
                    card.prepend(label);
                }
                fragment.appendChild(card);
            }

            container.appendChild(fragment);

            if (index < renderData.length) {
                requestAnimationFrame(renderChunk);
            }
        }

        // 最初のチャンクを即座に描画し、残りをアニメーションフレームで行う
        renderChunk();
    }

    function isFinalizedStatus_(tab, status) {
        const finalized = {
            purchase: ['入庫済み', '入庫済', '完了', 'キャンセル', '返品完了', '返金済み'],
            expense: ['完了', 'キャンセル', '返品完了'],
            manufacturing: ['完了', 'キャンセル'],
            sales: ['完了', 'キャンセル']
        };
        return Boolean(finalized[tab]?.includes(String(status || '').trim()));
    }

    /**
     * 履歴カード単体要素の生成
     */
    function createHistoryCardElement(tab, item) {
        if (tab === 'manufacturing' && item['工程別数量']) return mfCard_(item);
        const card = document.createElement('div');
        card.className = 'history-card glass-card';

        const idKey = Object.keys(item).find(k => k.endsWith('ID')) || 'ID';
        const id = item[idKey];
        const isFinalized = isFinalizedStatus_(tab, item['ステータス']);
        const itemName = item['品名'] || item['完成品名'] || '';
        const price = item['合計金額'] || item['価格'] || item['販売価格'] || item['小計'] || item['売上'] || 0;
        const formattedPrice = typeof price === 'number' ? price.toLocaleString() : price;

        // M_画面制御の設定を取得するヘルパー
        const getFieldSetting = (logicalId) => {
            const masters = currentMasters['M_画面制御'] || [];
            return masters.find(m => m['要素ID'] === logicalId) || {};
        };

        // 入力フィールド生成ヘルパー
        const createInputHtml = (label, header, value, logicalId, typeOverride = null, isReadOnly = false) => {
            const setting = getFieldSetting(logicalId);
            const type = typeOverride || setting['タイプ'] || 'text';

            if (isReadOnly) {
                const displayVal = (type === 'number' && typeof value === 'number') ? value.toLocaleString() : (value || '-');
                return `<div class="input-group mini"><label>${label}</label><div class="static-value">${escapeHtml(displayVal)}</div></div>`;
            }

            // datalist ID の解決 (index.html の定義に合わせる)
            let listId = '';
            if (logicalId === 'buy-vendor') listId = 'supplier-list';
            else if (logicalId === 'buy-payment') listId = 'payment-list';
            else if (logicalId === 'exp-vendor') listId = 'vendor-list';
            else if (logicalId === 'exp-account') listId = 'expense-category-list';
            else if (logicalId === 'exp-payment') listId = 'expense-payment-list';
            else if (setting['要素ID']) listId = setting['要素ID'] + '-list';

            if (type === 'number') {
                // 0 の場合は空にして placeholder で 0 を出すことで 0999 問題を回避
                const valAttr = (value === 0 || value === '0' || !value) ? '' : value;
                return `<div class="input-group mini"><label>${label}</label><input type="number" class="note-input" data-header="${header}" value="${escapeHtml(valAttr)}" placeholder="0" step="any"></div>`;
            } else if (type === 'date') {
                return `<div class="input-group mini"><label>${label}</label><input type="date" class="date-input" data-header="${header}" value="${formatISODate(value)}"></div>`;
            } else {
                const listAttr = listId ? `list="${escapeHtml(listId)}"` : '';
                return `<div class="input-group mini"><label>${label}</label><input type="text" class="note-input" data-header="${header}" value="${escapeHtml(value)}" ${listAttr}></div>`;
            }
        };

        let innerHTML = `
            <div class="history-card-header">
                <div class="header-left">
                    <span class="history-id">${id}</span>
                    ${tab === 'manufacturing' ? '<span class="badge badge-secondary">従来方式</span>' : ''}
                    ${(tab === 'sales' && item['売先']) ? `<span class="badge badge-buyer">${escapeHtml(item['売先'])}</span>` : ''}
                    ${(tab === 'sales' && item['送料負担区分'] == 1) ? '<span class="badge badge-warning">落札者負担</span>' : ''}
                    ${tab === 'expense' ? '<span class="badge badge-info">' + (item['管理対象'] == 1 ? '在庫対象' : '対象外') + '</span>' : ''}
                    ${(tab === 'expense' && item['レシート'] == 1) ? '<span class="badge badge-secondary"><ion-icon name="receipt-outline"></ion-icon> レシート有</span>' : ''}
                    ${item['ステータス'] === '購入予定' ? '<span class="badge badge-planned">購入予定</span>' : ''}
                    ${(tab === 'manufacturing' && !['完了', 'キャンセル'].includes(item['ステータス'])) ? '<span class="badge badge-info">パーツ引当済</span>' : ''}
                    ${(tab === 'manufacturing' && (item['備考'] || '').includes('追加部材:')) ? '<span class="badge badge-added">部材追加あり</span>' : ''}
                    ${(tab === 'sales' && (item['管理対象外'] == 1 || item['管理区分'] == 1)) ? '<span class="badge badge-personal">個人利用</span>' : ''}
                    ${(tab === 'sales' && item['管理対象外'] != 1 && item['管理区分'] != 1 && !['キャンセル'].includes(item['ステータス'])) ? '<span class="badge badge-info">在庫引当済</span>' : ''}
                </div>
                <div class="header-right" style="display: flex; gap: 8px;">
                    ${(tab === 'manufacturing' && !['完了', 'キャンセル'].includes(item['ステータス'])) ? `
                        <button class="add-material-btn" data-id="${escapeHtml(id)}" title="部材を追加消費する">
                            <ion-icon name="add-circle-outline"></ion-icon>
                            <span>部材追加</span>
                        </button>
                    ` : ''}
                    <button class="update-mini-btn" data-id="${escapeHtml(id)}" data-tab="${tab}" data-item="${escapeHtml(itemName)}"
                        data-finalized="${isFinalized ? 'true' : 'false'}"
                        data-category="${escapeHtml(item['区分'] || '')}" data-account="${escapeHtml(item['仕訳'] || '')}"
                        data-current-status="${escapeHtml(item['ステータス'] || '')}"
                        data-quantity="${escapeHtml(item['数量'] || item['製造数量'] || 0)}"
                        data-price="${escapeHtml(item['価格'] || item['合計金額'] || item['販売価格'] || 0)}"
                        data-vendor="${escapeHtml(item['仕入先'] || item['購入先'] || '')}"
                        data-payment="${escapeHtml(item['支払方法'] || '')}"
                        data-buyer="${escapeHtml(item['売先'] || '')}"
                        data-shipping="${escapeHtml(item['発送方法'] || '')}"
                        data-is-personal="${(item['管理対象外'] == 1 || item['管理区分'] == 1) ? 'true' : 'false'}"
                        title="${isFinalized ? '補足情報を保存' : '変更を保存'}">
                        <span>保存</span>
                        <ion-icon name="save-outline"></ion-icon>
                    </button>
                </div>
            </div>
        `;


        const itemInMaster = (currentMasters['M_商品'] || []).find(m => m['品名'] === itemName);
        const imageUrl = safeHttpsUrl(itemInMaster?.['画像URL']);
        const thumbHtml = imageUrl ? `<div class="product-thumb-container" style="width:30px; height:30px; margin-right:8px; border-radius:4px;"><img src="${escapeHtml(productThumbnailUrl_(imageUrl))}" data-full-image-url="${escapeHtml(imageUrl)}" loading="lazy"></div>` : '';

        if (tab === 'purchase') {
            const isPlanned = (item['ステータス'] === '購入予定');
            const isPending = (isPlanned && (!item['価格'] || !item['数量']));
            innerHTML += `
                <div class="history-product-info" style="display: flex; align-items: center;">
                    ${thumbHtml}${escapeHtml(itemName)}
                    ${isPending ? '<span class="badge badge-pending" style="margin-left:8px; font-size:10px;">情報未確定</span>' : ''}
                </div>
                <div class="history-inputs-grid">
                    ${createInputHtml('仕入日', '仕入日', item['仕入日'] || item['発注日'], 'buy-date', 'date', isFinalized)}
                    ${createInputHtml('入庫日', '入庫日', item['入庫日'], 'buy-date', 'date', isFinalized)}
                    <div class="purchase-amounts">
                    ${createInputHtml('価格', '価格', item['価格'], 'buy-price', 'number', !isPlanned || isFinalized)}
                    ${createInputHtml('数量', '数量', item['数量'], 'buy-quantity', 'number', !isPlanned || isFinalized)}
                    ${createInputHtml('単価', '単価', item['単価'], '', 'number', true)}
                    </div>
                    ${!isPlanned && !isFinalized ? `
                    <details class="purchase-refund" data-quantity="${escapeHtml(item['数量'])}" data-price="${escapeHtml(item['価格'])}">
                        <summary>不足分の返金を反映する</summary>
                        <div class="history-inputs-grid">
                            <label>実入荷数 <input type="number" min="1" step="1"></label>
                            <label>返金額（円） <input type="number" min="0.01" step="0.01"></label>
                        </div>
                        <output>実入荷数と返金額を入力してください。</output>
                    </details>` : ''}
                    ${createInputHtml('仕入先', '仕入先', item['仕入先'], 'buy-vendor', null, !isPlanned || isFinalized)}
                    ${createInputHtml('支払方法', '支払方法', item['支払方法'], 'buy-payment', null, !isPlanned || isFinalized)}
                    ${generateCategorySelect('区分', '仕入', item['区分'], !isPlanned || isFinalized)}
                    <div class="input-group mini">${isFinalized ? `<label>ステータス</label><div class="static-value">${escapeHtml(item['ステータス'] || '-')}</div>` : generateStatusSelect(id, '仕入', item['ステータス'])}</div>
                </div>
                <div class="history-note" style="margin-top: 10px; padding-top: 8px; border-top: 1px dashed rgba(0,0,0,0.1); font-size: 0.85em; color: var(--text-muted);">
                    <textarea class="note-input" data-header="備考" rows="2" maxlength="44000" style="width:100%; background:rgba(0,0,0,0.05); border:1px solid rgba(0,0,0,0.1); border-radius:4px; padding:4px;">${escapeHtml(item['備考'] || item['note'] || '')}</textarea>
                </div>
            `;
        } else if (tab === 'expense') {
            const isPlanned = (item['ステータス'] === '購入予定');
            const isPending = (isPlanned && (!item['合計金額'] || !item['数量']));
            innerHTML += `
                <div class="history-product-info" style="display: flex; align-items: center;">
                    ${thumbHtml}${escapeHtml(itemName)}
                    ${isPending ? '<span class="badge badge-pending" style="margin-left:8px; font-size:10px;">情報未確定</span>' : ''}
                </div>
                <div class="history-inputs-grid">
                    ${createInputHtml('注文日', '注文日', item['注文日'] || item['登録日'], 'expense-date', 'date', isFinalized)}
                    ${createInputHtml('完了日', '完了日', item['完了日'], 'expense-date', 'date', isFinalized)}
                    ${createInputHtml('金額', '合計金額', item['合計金額'], 'exp-price', 'number', !isPlanned || isFinalized)}
                    ${createInputHtml('数量', '数量', item['数量'], 'exp-quantity', 'number', !isPlanned || isFinalized)}
                    ${createInputHtml('購入先', '購入先', item['購入先'], 'exp-vendor', null, !isPlanned || isFinalized)}
                    ${createInputHtml('仕訳', '仕訳', item['仕訳'], 'exp-account', null, !isPlanned || isFinalized)}
                    ${createInputHtml('支払方法', '支払方法', item['支払方法'], 'exp-payment', null, !isPlanned || isFinalized)}
                    <div class="input-group mini">${isFinalized ? `<label>ステータス</label><div class="static-value">${escapeHtml(item['ステータス'] || '-')}</div>` : generateStatusSelect(id, '経費', item['ステータス'])}</div>
                    ${['購入予定', '注文済み'].includes(String(item['ステータス'] || '').trim()) && !item['完了日'] ?
                        '<label class="input-group mini"><span>在庫管理</span><select class="qa-expense-stock" data-current="' +
                        (item['管理対象'] == 1 ? 1 : 0) + '"><option value="0"' + (item['管理対象'] == 1 ? '' : ' selected') +
                        '>対象外</option><option value="1"' + (item['管理対象'] == 1 ? ' selected' : '') + '>在庫対象</option></select></label>' : ''}
                </div>
                <div class="history-inputs-grid" style="grid-template-columns: 1fr; margin-top: 5px;">
                    <label style="display: flex; align-items: center; gap: 8px; font-size: 0.9em; color: var(--text-secondary); cursor: pointer;">
                        <input type="checkbox" class="chk-input" data-header="レシート" ${item['レシート'] == 1 ? 'checked' : ''} style="width:auto; transform:scale(1.1);">
                        レシート提出済みにする
                    </label>
                </div>
                <div class="history-note" style="margin-top: 10px; padding-top: 8px; border-top: 1px dashed rgba(0,0,0,0.1); font-size: 0.85em; color: var(--text-muted);">
                    <textarea class="note-input" data-header="備考" rows="2" maxlength="44000" style="width:100%; background:rgba(0,0,0,0.05); border:1px solid rgba(0,0,0,0.1); border-radius:4px; padding:4px;">${escapeHtml(item['備考'] || item['note'] || '')}</textarea>
                </div>
            `;
        } else if (tab === 'manufacturing') {
            innerHTML += `
                <div class="history-product-info" style="display: flex; align-items: center;">${thumbHtml}<button type="button" class="history-detail-link">${escapeHtml(itemName)}</button> 数量:${escapeHtml(item['数量'] || item['製造数量'])} 単価:${escapeHtml(item['単価'] || 0)}</div>
                <div class="process-steps-container">
                    <label class="group-label">工程進捗管理</label>
                    <div class="process-dates-grid">
                        <div class="date-input-mini"><label>開始</label>${isFinalized ? `<div class="static-value">${escapeHtml(formatDate(item['製造開始日'], 'full'))}</div>` : `<input type="date" class="date-input" data-header="製造開始日" value="${formatISODate(item['製造開始日'])}">`}</div>
                        <div class="date-input-mini"><label>着手</label>${isFinalized ? `<div class="static-value">${escapeHtml(formatDate(item['製造着手日'], 'full'))}</div>` : `<input type="date" class="date-input" data-header="製造着手日" value="${formatISODate(item['製造着手日'])}">`}</div>
                        <div class="date-input-mini"><label>テスト</label>${isFinalized ? `<div class="static-value">${escapeHtml(formatDate(item['テスト開始日'], 'full'))}</div>` : `<input type="date" class="date-input" data-header="テスト開始日" value="${formatISODate(item['テスト開始日'])}">`}</div>
                        <div class="date-input-mini"><label>梱包</label>${isFinalized ? `<div class="static-value">${escapeHtml(formatDate(item['梱包開始日'], 'full'))}</div>` : `<input type="date" class="date-input" data-header="梱包開始日" value="${formatISODate(item['梱包開始日'])}">`}</div>
                        <div class="date-input-mini"><label>完了</label>${isFinalized ? `<div class="static-value">${escapeHtml(formatDate(item['製造完了日'], 'full'))}</div>` : `<input type="date" class="date-input" data-header="製造完了日" value="${formatISODate(item['製造完了日'])}">`}</div>
                        <div class="date-input-mini">${isFinalized ? `<label>ステータス</label><div class="static-value">${escapeHtml(item['ステータス'] || '-')}</div>` : generateStatusSelect(id, '製造', item['ステータス'])}</div>
                    </div>
                </div>
                <div class="history-note" style="margin-top: 10px; padding-top: 8px; border-top: 1px dashed rgba(0,0,0,0.12); font-size: 0.85em; color: var(--text-muted);">
                    <textarea class="note-input" data-header="備考" rows="2" maxlength="44000" style="width:100%; background:rgba(0,0,0,0.05); border:1px solid rgba(0,0,0,0.1); border-radius:4px; padding:4px;">${escapeHtml(item['備考'] || item['note'] || item['メモ'] || '')}</textarea>
                </div>
            `;
        } else if (tab === 'sales') {
            const unitPrice = item['合計単価'] || item['単価'] || 0;
            const totalPrice = item['販売価格'] || item['価格'] || item['合計金額'] || 0;
            const formattedUnit = typeof unitPrice === 'number' ? unitPrice.toLocaleString() : unitPrice;
            const formattedTotal = typeof totalPrice === 'number' ? totalPrice.toLocaleString() : totalPrice;
            const trackingUrl = getTrackingUrl(item['発送方法'], item['追跡番号']);
            innerHTML += `
                <div class="history-product-info" style="display: flex; align-items: center;">${thumbHtml}${escapeHtml(itemName)} 数量:${escapeHtml(item['数量'])} 価格:¥${escapeHtml(formattedTotal)}(単価:¥${escapeHtml(formattedUnit)}) 送料:¥${escapeHtml((item['送料'] || 0).toLocaleString())}</div>
                <div class="history-inputs-grid" style="margin-bottom: 8px;">
                    ${createInputHtml('販売開始日', '販売開始日', item['販売開始日'], 'sales-date', 'date', isFinalized)}
                    <div class="input-group mini"><label>発送方法</label><div class="static-value">${escapeHtml(item['発送方法'] || '-')}</div></div>
                </div>
                ${['入金待ち', '取引開始', '受注', '開始'].includes(String(item['ステータス'] || '').trim()) && !item['発送日'] && !item['受取日'] && !item['取引完了日'] ? '<button type="button" class="shipping-change-open history-detail-link">発送方法を変更</button>' : ''}
                <div class="process-steps-container">
                    <label class="group-label">取引工程日付</label>
                    <div class="process-dates-grid" style="grid-template-columns: repeat(2, 1fr);">
                        <div class="date-input-mini"><label>発送日</label>${isFinalized ? `<div class="static-value">${escapeHtml(formatDate(item['発送日'], 'full'))}</div>` : `<input type="date" class="date-input" data-header="発送日" value="${formatISODate(item['発送日'])}">`}</div>
                        <div class="date-input-mini"><label>受取日</label>${isFinalized ? `<div class="static-value">${escapeHtml(formatDate(item['受取日'], 'full'))}</div>` : `<input type="date" class="date-input" data-header="受取日" value="${formatISODate(item['受取日'])}">`}</div>
                        <div class="date-input-mini"><label>完了</label>${isFinalized ? `<div class="static-value">${escapeHtml(formatDate(item['取引完了日'], 'full'))}</div>` : `<input type="date" class="date-input" data-header="取引完了日" value="${formatISODate(item['取引完了日'])}">`}</div>
                        <div class="date-input-mini">${isFinalized ? `<label>ステータス</label><div class="static-value">${escapeHtml(item['ステータス'] || '-')}</div>` : generateStatusSelect(id, '販売', item['ステータス'])}</div>
                    </div>
                </div>
                <div class="history-inputs-grid" style="grid-template-columns: 1fr; margin-top: 8px;">
                    <div class="input-group mini">
                        <label>追跡番号</label>
                        <div style="display: flex; gap: 4px; align-items: center;">
                            <input type="text" class="note-input" data-header="追跡番号" maxlength="100" value="${escapeHtml(item['追跡番号'] || '')}" placeholder="追跡番号" style="flex: 1;">
                            ${trackingUrl ? `<a href="${trackingUrl}" target="_blank" class="mini-icon-link" title="配送状況を確認"><ion-icon name="navigate-circle-outline"></ion-icon></a>` : ''}
                        </div>
                    </div>
                </div>
                <div class="history-note" style="margin-top: 10px; padding-top: 8px; border-top: 1px dashed rgba(0,0,0,0.12); font-size: 0.85em; color: var(--text-muted);">
                    <textarea class="note-input" data-header="備考" rows="2" maxlength="44000" style="width:100%; background:rgba(0,0,0,0.05); border:1px solid rgba(0,0,0,0.1); border-radius:4px; padding:4px;">${escapeHtml(item['備考'] || item['note'] || '')}</textarea>
                </div>
            `;
        }

        card.innerHTML = innerHTML;
        if (isFinalized) {
            card._finalizedOriginal = {
                '備考': String(item['備考'] ?? item['note'] ?? (tab === 'manufacturing' ? (item['メモ'] ?? '') : '')),
                'レシート': item['レシート'] == 1 ? 1 : 0,
                '追跡番号': String(item['追跡番号'] ?? '')
            };
        }
        const refund = card.querySelector('.purchase-refund');
        refund?.addEventListener('input', () => {
            const values = readPurchaseRefund(refund);
            refund.querySelector('output').textContent = values
                ? `返金後の価格 ${(values.cents / 100).toFixed(2)}円 ／ 入庫単価 ${(Math.round(values.cents / values.quantity) / 100).toFixed(2)}円`
                : '実入荷数と返金額を確認してください。';
        });

        const detailLink = card.querySelector('.history-detail-link');
        if (tab === 'manufacturing' && detailLink) detailLink.addEventListener('click', () => openTransactionDetail_('manufacturing', id, detailLink));
        card.querySelector('.shipping-change-open')?.addEventListener('click', () => openShippingChange_(String(id)));

        // クリアボタンの適用
        const textInputs = card.querySelectorAll('input[type="text"], input[type="number"]');
        textInputs.forEach(input => addClearButton(input));

        // 保存ボタンにイベントをバインド
        const saveBtn = card.querySelector('.update-mini-btn');
        if (saveBtn) {
            saveBtn.addEventListener('click', () => handleHistorySave(saveBtn));
        }

        // 部材追加ボタンにイベントをバインド (Proposal 15)
        const addMatBtn = card.querySelector('.add-material-btn');
        if (addMatBtn) {
            addMatBtn.addEventListener('click', () => showAddMaterialModal(id));
        }

        return card;
    }

    /**
     * 部材追加モーダルの表示 (Proposal 15)
     */
    let currentManufacturingIdForAdd = null;
    function showAddMaterialModal(id) {
        const row = lastHistoryData?.history?.['T_製造']?.find(r => String(r['製造ID']) === String(id));
        if (row?.['工程別数量']) return mfOpen_(String(id), 'add');
        currentManufacturingIdForAdd = id;
        const modal = document.getElementById('add-material-modal');
        if (!modal) return;

        // 初期化
        document.getElementById('add-material-item').value = '';
        document.getElementById('add-material-quantity').value = '1';
        document.getElementById('add-material-reason').value = '';

        modal.classList.add('active');
    }

    async function handleMaterialSubmission() {
        const id = currentManufacturingIdForAdd;
        const item = document.getElementById('add-material-item').value.trim();
        const quantity = parseFloat(document.getElementById('add-material-quantity').value);
        const reason = document.getElementById('add-material-reason').value.trim();

        if (!item) return alert("部材名を入力してください。");
        if (isNaN(quantity) || quantity <= 0) return alert("有効な数量を入力してください。");

        if (!confirm(`${item} を ${quantity} 個、追加で引き当てます。よろしいですか？\n(この操作により製造単価が再計算されます)`)) return;

        const btn = document.getElementById('add-material-submit');
        const originalHTML = btn.innerHTML;
        setButtonBusy_(btn, true, '登録中…');

        try {
            const res = await fetchAPI('addMaterialToManufacturing', {
                manufacturingId: id,
                item: item,
                quantity: quantity,
                reason: reason
            });

            if (res.status === 'success') {
                showToast("部材を追加し、単価を再計算しました。");
                document.getElementById('add-material-modal').classList.remove('active');

                // 履歴データを更新して再描画
                if (res.historyData && res.historyData.rawData) {
                    lastRawData = Object.assign({}, lastRawData, res.historyData.rawData);
                    const processed = processClientData(lastRawData);
                    lastHistoryData = processed;
                    renderAllHistory(processed);
                    refreshInventoryUI();
                    saveHistoryToCache(lastRawData);
                } else {
                    await fetchHistory('manufacturing');
                }
            } else {
                throw new Error(res.message);
            }
        } catch (e) {
            alert("エラー: " + e.message);
        } finally {
            setButtonBusy_(btn, false);
        }
    }

    function generateStatusSelect(id, actionName, currentStatus) {
        // M_画面制御から該当機能の履歴用ステータス設定を探す
        const screenCtrl = (currentMasters['M_画面制御'] || []).find(c =>
            c['対象機能'] === actionName &&
            c['要素ID'].endsWith('-status-') &&
            c['参照マスタ'] === 'M_ステータス'
        );
        const targetScreen = screenCtrl ? screenCtrl['画面名称'] : '';

        const statuses = (currentMasters['M_ステータス'] || [])
            .filter(s => s['対象機能'] === actionName && s['画面名称'] === targetScreen && parseInt(s['使用FLG']) === 1)
            .sort((a, b) => (a['表示順'] || 0) - (b['表示順'] || 0));

        let options = statuses.map(s => {
            const selected = s['ステータス名称'] === currentStatus ? 'selected' : '';
            return `<option value="${escapeHtml(s['ステータス名称'])}" ${selected}>${escapeHtml(s['ステータス名称'])}</option>`;
        }).join('');

        return `<label>ステータス</label><select class="status-select">${options}</select>`;
    }

    /**
     * 区分（M_区分）のプルダウンを生成する
     */
    function generateCategorySelect(label, actionName, currentValue, isReadOnly) {
        if (isReadOnly) {
            return `<div class="input-group mini"><label>${label}</label><div class="static-value">${escapeHtml(currentValue || '-')}</div></div>`;
        }

        // M_画面制御から設定を取得を試みる
        const masters = currentMasters['M_画面制御'] || [];
        const ctrl = masters.find(m =>
            (m['画面名称'] === actionName || m['対象機能'] === actionName) &&
            (m['画面上の項目名'] === label || m['項目名'] === label)
        );

        let options = '<option value="">選択してください</option>';

        if (ctrl && (ctrl['タイプ'] === 'fixed' || ctrl['型'] === 'fixed')) {
            const fixedStr = ctrl['固定値'] || ctrl['固定値の内容'] || '';
            const fixedValues = fixedStr.split(',').map(v => v.trim()).filter(v => v);
            options += fixedValues.map(val => {
                const selected = val === currentValue ? 'selected' : '';
                return `<option value="${escapeHtml(val)}" ${selected}>${escapeHtml(val)}</option>`;
            }).join('');
        } else {
            const refMasterName = ctrl ? ctrl['参照マスタ'] : 'M_区分';
            const masterData = currentMasters[refMasterName] || currentMasters['M_カテゴリ'] || currentMasters['M_区分'] || [];

            const categories = masterData
                .filter(c => {
                    // 使用FLGが1のもののみ
                    if (parseInt(c['使用FLG']) === 0) return false;
                    // 対象機能列があれば絞り込み、なければすべて通す
                    if (c['対象機能'] && c['対象機能'] !== actionName) return false;
                    return true;
                })
                .sort((a, b) => (a['表示順'] || 0) - (b['表示順'] || 0));

            options += categories.map(c => {
                // カラム名の揺れに対応 (区分名 / 区分名称 / 項目名 / カテゴリ)
                const val = c['区分名'] || c['区分名称'] || c['項目名'] || c['仕訳名'] || c['カテゴリ'] || Object.values(c)[1];
                if (!val) return '';
                const selected = val === currentValue ? 'selected' : '';
                return `<option value="${escapeHtml(val)}" ${selected}>${escapeHtml(val)}</option>`;
            }).join('');
        }

        return `<div class="input-group mini"><label>${label}</label><select class="note-input" data-header="${label}">${options}</select></div>`;
    }

    function readPurchaseRefund(refund) {
        const [quantityInput, amountInput] = refund.querySelectorAll('input');
        const quantity = Number(quantityInput.value);
        const amount = Number(amountInput.value);
        const originalQuantity = Number(refund.dataset.quantity);
        const originalPrice = Number(refund.dataset.price);
        const cents = Math.round(originalPrice * 100) - Math.round(amount * 100);
        if (!quantityInput.checkValidity() || !amountInput.checkValidity() ||
            !Number.isInteger(quantity) || quantity < 1 || !(quantity < originalQuantity) ||
            !(amount > 0) || !(cents > 0)) return null;
        return { quantity, amount, originalQuantity, originalPrice, cents };
    }

    async function handleHistorySave(btn) {
        if (btn.disabled || btn.dataset.confirming === 'true') return;
        btn.dataset.confirming = 'true';
        try {
        const originalHTML = btn.innerHTML;
        const id = btn.getAttribute('data-id');
        const card = btn.closest('.history-card');
        if (btn.getAttribute('data-finalized') === 'true') {
            const tab = btn.getAttribute('data-tab');
            const original = card._finalizedOriginal || {};
            const allowedUpdates = {};
            const expectedFields = {};
            const noteInput = card.querySelector('.note-input[data-header="備考"]');
            if (noteInput) {
                const noteVal = noteInput.value;
                if (noteVal.length > 44000) {
                    alert('備考は44,000文字以内で入力してください。');
                    return;
                }
                const origNote = String(original['備考'] ?? '');
                if (noteVal !== origNote) {
                    allowedUpdates['備考'] = noteVal;
                    expectedFields['備考'] = origNote;
                }
            }
            if (tab === 'expense') {
                const rctChk = card.querySelector('.chk-input[data-header="レシート"]');
                if (rctChk) {
                    const rctVal = rctChk.checked ? 1 : 0;
                    const origRct = original['レシート'] == 1 ? 1 : 0;
                    if (rctVal !== origRct) {
                        allowedUpdates['レシート'] = rctVal;
                        expectedFields['レシート'] = origRct;
                    }
                }
            }
            if (tab === 'sales') {
                const trackInput = card.querySelector('.note-input[data-header="追跡番号"]');
                if (trackInput) {
                    const trackVal = trackInput.value;
                    if (trackVal.length > 100 || /[\r\n]/.test(trackVal)) {
                        alert('追跡番号は改行なしの100文字以内で入力してください。');
                        return;
                    }
                    const origTrack = String(original['追跡番号'] ?? '');
                    if (trackVal !== origTrack) {
                        allowedUpdates['追跡番号'] = trackVal;
                        expectedFields['追跡番号'] = origTrack;
                    }
                }
            }
            if (Object.keys(allowedUpdates).length === 0) {
                showToast('変更がありません。');
                return;
            }
            const refreshScope = (id.startsWith('P') || id.startsWith('A')) ? 'purchase' :
                id.startsWith('E') ? 'expense' :
                    id.startsWith('M') ? 'manufacturing' :
                        id.startsWith('S') ? 'sales' : 'all';
            setButtonBusy_(btn, true, '保存中…');
            try {
                const response = await fetchAPI('updateTransaction', {
                    id: id,
                    updates: { dates: allowedUpdates, expectedFields },
                    scope: refreshScope
                });
                if (response.status === 'success') {
                    showToast('補足情報を保存しました');
                    const hData = response.historyData || response.data?.historyData;
                    if (hData?.rawData) {
                        lastRawData = Object.assign({}, lastRawData, hData.rawData);
                        const processed = processClientData(lastRawData);
                        lastHistoryData = processed;
                        renderAllHistory(processed);
                        saveHistoryToCache(lastRawData);
                    } else {
                        await fetchHistory(refreshScope);
                    }
                } else {
                    throw new Error(response.message);
                }
            } catch (e) {
                console.error(e);
                showToast("更新失敗: " + e.message, 'error');
                btn.innerHTML = originalHTML;
                btn.disabled = false;
            } finally {
                setButtonBusy_(btn, false);
            }
            return;
        }
        const statusSelect = card.querySelector('.status-select');
        const newStatus = statusSelect ? statusSelect.value : '';
        const oldStatus = btn.getAttribute('data-current-status') || '';

        // 追加: カード内の日付入力も取得
        const dateUpdates = {};
        card.querySelectorAll('.date-input').forEach(input => {
            const header = input.getAttribute('data-header');
            if (header) {
                dateUpdates[header] = input.value;
            }
        });

        // 備考・追跡番号等のテキスト入力の取得
        card.querySelectorAll('.note-input').forEach(input => {
            const header = input.getAttribute('data-header');
            if (header) {
                let val = input.value;
                // 数値項目は数値化
                if (['価格', '数量', '合計金額'].includes(header)) {
                    val = parseFloat(val) || 0;
                }
                dateUpdates[header] = val;
            }
        });

        // 静的表示テキストも取得（非編集モード時の値を保持するため）
        card.querySelectorAll('.static-value').forEach(div => {
            const label = div.previousElementSibling;
            if (label && label.tagName === 'LABEL') {
                const header = label.textContent;
                if (header && dateUpdates[header] === undefined) {
                    let val = div.textContent;
                    if (val === '-') val = '';
                    // 通貨記号やカンマを除去して数値化
                    if (['価格', '数量', '合計金額'].includes(header)) {
                        val = parseFloat(val.replace(/[¥,]/g, '')) || 0;
                    }
                    dateUpdates[header] = val;
                }
            }
        });

        const refund = card.querySelector('.purchase-refund[open]');
        const purchaseRefund = refund ? readPurchaseRefund(refund) : null;
        if (refund && (!purchaseRefund || newStatus !== '入庫済み')) {
            alert('実入荷数と返金額を確認し、入庫済みを選んでください。');
            return;
        }

        // 保存前のバリデーション (提案30)
        const currentTab = btn.getAttribute('data-tab');
        const sheetNameMap = {
            'purchase': 'T_仕入',
            'expense': 'T_経費',
            'manufacturing': 'T_製造',
            'sales': 'T_販売'
        };
        const sheetName = sheetNameMap[currentTab];
        let confirmationData = { item: btn.getAttribute('data-item'), quantity: btn.getAttribute('data-quantity'),
            price: btn.getAttribute('data-price'), status: newStatus };

        if (sheetName) {
            const isPlanned = (newStatus === '購入予定');
            // 基礎データの構築
            const finalData = {
                status: newStatus,
                item: btn.getAttribute('data-item'),
                ...dateUpdates,
                note: dateUpdates['備考'],
                receipt: dateUpdates['レシート']
            };

            // シートごとの内部キーマッピング (validateData 用)
            if (currentTab === 'purchase') {
                finalData.date = dateUpdates['仕入日'] || dateUpdates['発注日'];
                finalData.vendor = dateUpdates['仕入先'];
                finalData.price = (isPlanned && (dateUpdates['価格'] === '' || dateUpdates['価格'] === undefined)) ? 0 : (parseFloat(dateUpdates['価格']) || 0);
                finalData.quantity = (isPlanned && (dateUpdates['数量'] === '' || dateUpdates['数量'] === undefined)) ? 1 : (parseFloat(dateUpdates['数量']) || 0);
                if (purchaseRefund) {
                    finalData.price = purchaseRefund.cents / 100;
                    finalData.quantity = purchaseRefund.quantity;
                }
                finalData.payment = dateUpdates['支払方法'];
                finalData.category = dateUpdates['区分'] || btn.getAttribute('data-category');
            } else if (currentTab === 'expense') {
                finalData.date = dateUpdates['注文日'] || dateUpdates['登録日'];
                finalData.vendor = dateUpdates['購入先'];
                // 読み取り専用の表示ラベルや書式付き文字列を保存金額として扱わない。
                delete dateUpdates['金額'];
                const amountInput = card.querySelector('input.note-input[data-header="合計金額"]');
                const savedExpense = lastHistoryData?.history?.['T_経費']?.find(row => String(row['経費ID']) === String(id));
                const rawAmount = amountInput ? amountInput.value : savedExpense?.['合計金額'];
                const amountText = String(rawAmount ?? '').trim();
                const amount = amountText === '' ? NaN : Number(amountText);
                finalData.price = Number.isFinite(amount) ? amount : NaN;
                if (amountInput?.validity.badInput || (newStatus === '完了' && !Number.isFinite(finalData.price))) {
                    alert(amountInput ? '合計金額を入力してください。' : '保存済みの合計金額を確認できません。同期して再確認してください。');
                    return;
                }
                if (amountInput) dateUpdates['合計金額'] = Number.isFinite(finalData.price) ? finalData.price : '';
                else delete dateUpdates['合計金額'];
                finalData.quantity = (isPlanned && (dateUpdates['数量'] === '' || dateUpdates['数量'] === undefined)) ? 1 : (parseFloat(dateUpdates['数量']) || 0);
                finalData.payment = dateUpdates['支払方法'];
                finalData.account = dateUpdates['仕訳'] || btn.getAttribute('data-account');
            } else if (currentTab === 'manufacturing') {
                finalData.date = dateUpdates['製造開始日'];
                finalData.quantity = parseFloat(btn.getAttribute('data-quantity')) || 0;
            } else if (currentTab === 'sales') {
                finalData.date = dateUpdates['販売開始日'];
                finalData.buyer = dateUpdates['売先'] || btn.getAttribute('data-buyer');
                finalData.shipping = dateUpdates['発送方法'] || btn.getAttribute('data-shipping');
                // 送料はカード本文の表示であり、通常は入力欄から収集されない。
                // 確認用だけ登録済み値を使い、未取得を0円として案内しない。
                const savedSale=lastHistoryData?.history?.['T_販売']?.find(row=>String(row['販売ID'])===String(id));
                const shippingValue=dateUpdates['送料']??savedSale?.['送料'];
                const shippingAmount=shippingValue===undefined||shippingValue===null||String(shippingValue).trim()===''?NaN:Number(shippingValue);
                finalData.shippingCost=Number.isFinite(shippingAmount)?shippingAmount:undefined;
                finalData.quantity = parseFloat(btn.getAttribute('data-quantity')) || 0;
                finalData.price = parseFloat(btn.getAttribute('data-price')) || 0;
                finalData.type = btn.getAttribute('data-is-personal') === 'true' ? 'personal' : 'business';
            }

            // 完了以外は、未確定の金額でも従来どおりステータス等を更新できる。
            const validationData = currentTab === 'expense' && Number.isNaN(finalData.price) ? {...finalData, price:0} : finalData;
            const error = validateData(sheetName, validationData, true);
            if (error) {
                alert(error);
                btn.innerHTML = originalHTML;
                btn.disabled = false;
                setLoading(false);
                return;
            }
            confirmationData = finalData;
        }

        // チェックボックスの取得
        card.querySelectorAll('.chk-input').forEach(chk => {
            const header = chk.getAttribute('data-header');
            if (header) {
                dateUpdates[header] = chk.checked ? 1 : 0;
            }
        });

        const expenseStockControl = currentTab === 'expense' ? card.querySelector('.qa-expense-stock') : null;
        let expenseStock;
        if (expenseStockControl) {
            const from = Number(expenseStockControl.dataset.current);
            const to = Number(expenseStockControl.value);
            confirmationData['管理対象'] = to;
            if (from !== to) expenseStock = { from, to, status: oldStatus };
        }
        const confirmation = confirmTransaction_(sheetName, 'update', confirmationData, oldStatus, id);
        if (confirmation === false || (confirmation !== true && !await confirmation)) return;

        setButtonBusy_(btn, true, '保存中…');

        const refreshScope = (id.startsWith('P') || id.startsWith('A')) ? 'purchase' :
            id.startsWith('E') ? 'expense' :
                id.startsWith('M') ? 'manufacturing' :
                    id.startsWith('S') ? 'sales' : 'all';

        try {
            const response = await fetchAPI('updateTransaction', {
                id: id,
                updates: {
                    status: newStatus,
                    dates: dateUpdates,
                    ...(purchaseRefund ? { purchaseRefund } : {}),
                    ...(expenseStock ? { expenseStock } : {})
                },
                scope: refreshScope
            });

            if (response.status === 'success') {
                showToast('変更を保存しました');

                // 応答に同梱された差分データで即時更新
                if (response.newRecord && response.sheetName) {
                    console.time('Client:IncrementalUpdate(Update)');

                    // 1. 該当レコードの生データを特定して置換
                    const sheetData = lastRawData[response.sheetName] || [];
                    const idNameMap = { 'T_仕入': '仕入ID', 'T_経費': '経費ID', 'T_製造': '製造ID', 'T_販売': '販売ID' };
                    const sheetHeaders = Array.isArray(sheetData[0]) ? sheetData[0].map(h => String(h || '').trim()) : [];
                    const foundIdIdx = idNameMap[response.sheetName] ? sheetHeaders.indexOf(idNameMap[response.sheetName]) : -1;
                    const idColIdx = foundIdIdx !== -1 ? foundIdIdx : 0;
                    const targetId = id;
                    const rowIndex = sheetData.findIndex((r, idx) => idx > 0 && r[idColIdx] == targetId);

                    if (rowIndex !== -1) {
                        sheetData[rowIndex] = response.newRecord;
                    } else {
                        sheetData.push(response.newRecord);
                    }

                    // 2. 在庫集計が同梱されている場合は更新
                    if (response.inventorySummary) {
                        currentMasters['T_在庫集計'] = response.inventorySummary;
                    }

                    // 3. 全データを再集計・再描画
                    const processed = processClientData(lastRawData);
                    lastHistoryData = processed;
                    renderAllHistory(processed);

                    console.timeEnd('Client:IncrementalUpdate(Update)');
                    saveHistoryToCache(lastRawData);
                } else if ((response.data && response.data.historyData) || response.historyData) {
                    // 履歴データが含まれている場合の処理
                    const hData = response.historyData || response.data.historyData;
                    lastRawData = Object.assign({}, lastRawData, hData.rawData);
                    const processed = processClientData(lastRawData);
                    lastHistoryData = processed;
                    renderAllHistory(processed);
                    if ((id.startsWith('P') || id.startsWith('A') || id.startsWith('E')) && hData.rawData?.['T_在庫集計']) {
                        syncShippingInventory_(hData.rawData['T_在庫集計']);
                    } else {
                        refreshInventoryUI(); // 在庫一覧も更新
                    }
                    saveHistoryToCache(lastRawData);
                } else {
                    // フォールバック（少し待ってから再読み込み）
                    setTimeout(() => fetchHistory(refreshScope), 1000);
                }
            } else {
                throw new Error(response.message);
            }
        } catch (e) {
            console.error(e);
            showToast("更新失敗: " + e.message, 'error');
            btn.innerHTML = originalHTML;
            btn.disabled = false;
        } finally {
            setButtonBusy_(btn, false);
        }
        } finally {
            delete btn.dataset.confirming;
        }
    }

    async function updateStatus(btn, id, newStatus, currentItem) {
        // ... (existing updateStatus body, keeping it same but just for context if needed)
    }

    /**
     * Ledger (帳簿) タブのレンダリング
     */
    function renderLedger() {
        if (!lastHistoryData || !lastHistoryData.ledger) return;

        const ledger = lastHistoryData.ledger;
        const availableYears = new Set();
        const availableMonths = [];
        ledger.forEach(row => {
            const d = new Date(row['日付']);
            if (isNaN(d.getTime())) return;
            availableYears.add(d.getFullYear());
            availableMonths.push(`${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`);
        });
        const currentCalYear = new Date().getFullYear();
        if (ledgerYearAutoFallback && availableYears.has(currentCalYear)) {
            ledgerYear = currentCalYear;
            ledgerPeriod = String(new Date().getMonth() + 1).padStart(2, '0');
            ledgerYearAutoFallback = false;
        }
        if (availableYears.size > 0 && !availableYears.has(ledgerYear)) {
            ledgerYear = Array.from(availableYears).sort((a, b) => b - a)[0];
            ledgerYearAutoFallback = true;
            const yearMonths = availableMonths.filter(ym => ym.startsWith(`${ledgerYear}-`)).sort();
            if (/^\d{2}$/.test(ledgerPeriod) && yearMonths.length > 0) {
                ledgerPeriod = yearMonths[yearMonths.length - 1].slice(5);
            }
        }

        // 共通フィルタの描画/更新
        updateLedgerPeriodFilters(ledger);

        // 在庫アラートの表示
        renderInventoryAlerts();

        const personalSalesByMonth = ledgerIncludePersonal ? (lastHistoryData.personalSalesByMonth || {}) : {};
        const recentActions = lastHistoryData.recentActions || [];

        // 選択されている期間文字列 (例: "2026-04", "2026-FY", "2026-Q1")
        const selectedMonth = `${ledgerYear}-${ledgerPeriod}`;

        // 1. 集計用ヘルパー関数
        function getTotalsFor(targetY, targetP) {
            const res = { sales: 0, cost: 0, profit: 0, personalSales: 0 };
            ledger.forEach(row => {
                const d = new Date(row['日付']);
                if (isNaN(d.getTime())) return;
                const y = d.getFullYear();
                const m = d.getMonth() + 1;

                let match = false;
                if (String(y) === String(targetY)) {
                    if (targetP === 'FY') match = true;
                    else if (targetP === 'Q1') match = (m >= 1 && m <= 3);
                    else if (targetP === 'Q2') match = (m >= 4 && m <= 6);
                    else if (targetP === 'Q3') match = (m >= 7 && m <= 9);
                    else if (targetP === 'Q4') match = (m >= 10 && m <= 12);
                    else if (String(m).padStart(2, '0') === targetP) match = true;
                }
                if (match) {
                    const isPersonal = String(row['事業/個人']).trim() === '1';
                    if (isPersonal) return; // 事業用集計のため個人はスキップ
                    const s = parseNumber(row['売上']);
                    const cost = parseNumber(row['仕入']) + parseNumber(row['通信費']) + parseNumber(row['修繕費']) +
                        parseNumber(row['消耗品費']) + parseNumber(row['諸会費']) + parseNumber(row['支払手数料']) + parseNumber(row['雑費']);
                    res.sales += s;
                    res.cost += cost;
                    res.profit += (s - cost);
                }
            });

            // 個人用売上の集計
            for (const ym in personalSalesByMonth) {
                const [y, m] = ym.split('-');
                if (String(y) === String(targetY)) {
                    let match = false;
                    if (targetP === 'FY') match = true;
                    else if (targetP === 'Q1') match = (parseInt(m) >= 1 && parseInt(m) <= 3);
                    else if (targetP === 'Q2') match = (parseInt(m) >= 4 && parseInt(m) <= 6);
                    else if (targetP === 'Q3') match = (parseInt(m) >= 7 && parseInt(m) <= 9);
                    else if (targetP === 'Q4') match = (parseInt(m) >= 10 && parseInt(m) <= 12);
                    else if (m === targetP) match = true;

                    if (match) res.personalSales += personalSalesByMonth[ym];
                }
            }
            return res;
        }

        // ホームの月選択だけを集計カードに適用。グラフと月次明細の期間は維持する。
        const [summaryYear, summaryPeriod] = dashboardSelectedMonth
            ? dashboardSelectedMonth.split('-') : [ledgerYear, ledgerPeriod];
        // 現在・前月・前年の特定
        const current = getTotalsFor(summaryYear, summaryPeriod);

        let prevY = summaryYear, prevP = summaryPeriod;
        if (summaryPeriod === 'FY') { prevY = parseInt(summaryYear) - 1; prevP = 'FY'; }
        else if (summaryPeriod === 'Q1') { prevY = parseInt(summaryYear) - 1; prevP = 'Q4'; }
        else if (summaryPeriod.startsWith('Q')) { prevP = 'Q' + (parseInt(summaryPeriod[1]) - 1); }
        else {
            let m = parseInt(summaryPeriod);
            if (m === 1) { prevY = parseInt(summaryYear) - 1; prevP = '12'; }
            else { prevP = String(m - 1).padStart(2, '0'); }
        }
        const prev = getTotalsFor(prevY, prevP);
        const lastYear = getTotalsFor(parseInt(summaryYear) - 1, summaryPeriod);

        // 成長率計算
        function calcRate(curr, base) {
            if (!base || base === 0) return null;
            return ((curr - base) / Math.abs(base)) * 100;
        }

        function getGrowthHTML(rate, label) {
            if (rate === null) return `<span class="growth-badge"><span class="growth-label">${label}:</span><span class="growth-val">---</span></span>`;
            const isUp = rate > 0;
            const icon = isUp ? '↑' : (rate < 0 ? '↓' : '');
            const cls = isUp ? 'up' : (rate < 0 ? 'down' : '');
            return `<span class="growth-badge ${cls}"><span class="growth-label">${label}:</span><span class="growth-val">${icon}${Math.abs(rate).toFixed(1)}%</span></span>`;
        }

        // 2. DOM反映：サマリーカード
        const summaryCards = document.querySelector('.ledger-top-summary');
        if (summaryCards) {
            const isFY = (summaryPeriod === 'FY');
            const prevLabel = isFY ? '前年比' : (summaryPeriod.startsWith('Q') ? '前期比' : '前月比');
            const yearLabel = '前年比';

            const salesPrevHTML = getGrowthHTML(calcRate(current.sales, prev.sales), prevLabel);
            const salesYearHTML = isFY ? '' : getGrowthHTML(calcRate(current.sales, lastYear.sales), yearLabel);

            const profitPrevHTML = getGrowthHTML(calcRate(current.profit, prev.profit), prevLabel);
            const profitYearHTML = isFY ? '' : getGrowthHTML(calcRate(current.profit, lastYear.profit), yearLabel);

            const pSales = current.personalSales || 0;
            const salesTotalHTML = `¥${current.sales.toLocaleString('ja-JP',{maximumFractionDigits:2})}${pSales > 0 ? `<br><span style="font-size:12px;color:var(--text-muted);">(¥${(current.sales + pSales).toLocaleString('ja-JP',{maximumFractionDigits:2})})</span>` : ''}`;
            const profitTotalHTML = `¥${current.profit.toLocaleString('ja-JP',{maximumFractionDigits:2})}${pSales > 0 ? `<br><span style="font-size:12px;color:var(--text-muted);">(¥${(current.profit + pSales).toLocaleString('ja-JP',{maximumFractionDigits:2})})</span>` : ''}`;

            summaryCards.innerHTML = `
                <div class="dashboard-summary-period" aria-live="polite">集計対象：${summaryYear}年${isFY ? '通期' : (summaryPeriod.startsWith('Q') ? '第' + summaryPeriod[1] + '四半期' : Number(summaryPeriod) + '月')}</div>
                <div class="mini-summary-card income">
                    <label>売上合計</label>
                    <div class="val">${salesTotalHTML}</div>
                    <div class="growth-container">${salesPrevHTML}${salesYearHTML}</div>
                </div>
                <div class="mini-summary-card expense">
                    <label>経費合計</label>
                    <div class="val">¥${current.cost.toLocaleString('ja-JP',{maximumFractionDigits:2})}</div>
                </div>
                <div class="mini-summary-card profit">
                    <label>純利益</label>
                    <div class="val">${profitTotalHTML}</div>
                    <div class="growth-container">${profitPrevHTML}${profitYearHTML}</div>
                </div>
            `;
        }

        // 3. グラフ用の月次データ集計
        const monthlySum = {};
        ledger.forEach(row => {
            const d = new Date(row['日付']);
            if (isNaN(d.getTime())) return;
            const ym = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
            if (!monthlySum[ym]) monthlySum[ym] = { sales: 0, cost: 0 };
            const isPersonal = String(row['事業/個人']).trim() === '1';
            const s = parseNumber(row['売上']);
            const cost = parseNumber(row['仕入']) + parseNumber(row['通信費']) + parseNumber(row['修繕費']) +
                parseNumber(row['消耗品費']) + parseNumber(row['諸会費']) + parseNumber(row['支払手数料']) + parseNumber(row['雑費']);
            if (!isPersonal) {
                // 事業のみグラフの売上・費用に計上（個人売上はpersonalSalesByMonthから積み上げ描画）
                monthlySum[ym].sales += s;
                monthlySum[ym].cost += cost;
            }
        });

        // フィルタリング対象の明細（月次明細用）
        const filteredLedger = [];
        ledger.forEach(row => {
            const isPersonal = String(row['事業/個人']).trim() === '1';
            // 個人チェックOFF（デフォルト）の場合は個人レコードを除外
            if (!ledgerIncludePersonal && isPersonal) return;

            const d = new Date(row['日付']);
            if (isNaN(d.getTime())) return;
            const y = d.getFullYear();
            const m = d.getMonth() + 1;
            if (String(y) === String(ledgerYear)) {
                let match = false;
                if (ledgerPeriod === 'FY') match = true;
                else if (ledgerPeriod === 'Q1') match = (m >= 1 && m <= 3);
                else if (ledgerPeriod === 'Q2') match = (m >= 4 && m <= 6);
                else if (ledgerPeriod === 'Q3') match = (m >= 7 && m <= 9);
                else if (ledgerPeriod === 'Q4') match = (m >= 10 && m <= 12);
                else if (String(m).padStart(2, '0') === ledgerPeriod) match = true;
                if (match) filteredLedger.push(row);
            }
        });

        // グラフ描画：トレンドの決定
        const chartBars = document.querySelector('.chart-bars');
        const legend = document.querySelector('.chart-legend');
        legend?.querySelector('.dot.personal')?.closest('.legend-item')?.remove();
        if (chartBars && Object.keys(monthlySum).length > 0) {
            const allMonths = Object.keys(monthlySum).sort();
            let monthsToShow = [];

            if (ledgerPeriod === 'FY') {
                monthsToShow = allMonths.filter(k => k.startsWith(ledgerYear));
            } else if (ledgerPeriod.startsWith('Q')) {
                const q = parseInt(ledgerPeriod[1]);
                const startM = (q - 1) * 3 + 1;
                const endM = q * 3;
                monthsToShow = allMonths.filter(k => {
                    const [y, m] = k.split('-').map(Number);
                    return y === parseInt(ledgerYear) && m >= startM && m <= endM;
                });
            } else {
                // 月次選択時：直近6ヶ月トレンド表示
                const targetYM = `${ledgerYear}-${ledgerPeriod}`;
                const idx = allMonths.indexOf(targetYM);
                if (idx !== -1) {
                    monthsToShow = allMonths.slice(Math.max(0, idx - 5), idx + 1);
                } else {
                    // データがない場合は直近6ヶ月
                    monthsToShow = allMonths.slice(-6);
                }
            }

            // 個人用売上を含めたmaxValの計算
            const maxVal = Math.max(...monthsToShow.map(m => {
                const totalSales = monthlySum[m].sales + (personalSalesByMonth[m] || 0);
                return Math.max(totalSales, monthlySum[m].cost);
            }), 10000);

            const yAxis = document.querySelector('.chart-y-axis');
            if (yAxis) {
                const spans = yAxis.querySelectorAll('span');
                if (spans.length >= 3) {
                    const topVal = maxVal >= 1000 ? (maxVal / 1000).toFixed(0) + 'k' : maxVal.toString();
                    const midVal = (maxVal / 2) >= 1000 ? (maxVal / 2000).toFixed(0) + 'k' : (maxVal / 2).toString();
                    spans[0].textContent = topVal;
                    spans[1].textContent = midVal;
                    spans[2].textContent = '0';
                }
            }

            chartBars.innerHTML = monthsToShow.map(m => {
                const businessSales = monthlySum[m].sales;
                const personalSales = personalSalesByMonth[m] || 0;
                const totalSales = businessSales + personalSales;
                const totalSalesHeight = (totalSales / maxVal) * 100;
                const businessPct = totalSales > 0 ? (businessSales / totalSales) * 100 : 0;
                const personalPct = totalSales > 0 ? (personalSales / totalSales) * 100 : 0;
                const businessHeight = (businessSales / maxVal) * 100;
                const cHeight = Math.max(0,monthlySum[m].cost / maxVal) * 100;
                const label = m.split('-')[1] + '月' + (monthlySum[m].cost < 0 ? '<br>費用減額' : '');
                const selected = m === (dashboardSelectedMonth || selectedMonth);
                const groupAttrs = `class="bar-group dashboard-month-option ${selected ? 'is-selected' : ''}" data-month="${m}" role="button" tabindex="0" aria-label="${m.split('-')[0]}年${Number(m.split('-')[1])}月の集計を表示" aria-pressed="${selected}"`;
                // バグ報告11修正: バー2本構成（1本目: 売上+個人積み上げ、2本目: 費用）
                if (personalSales > 0) {
                    return `
                    <div ${groupAttrs}>
                        <div class="bar-stack" style="height: ${totalSalesHeight}%;">
                            <div class="bar-segment income" style="height: ${businessPct}%;"></div>
                            <div class="bar-segment personal" style="height: ${personalPct}%;"></div>
                        </div>
                        <div class="bar expense" style="height: ${cHeight}%;"></div>
                        <span class="bar-label" style="font-size:0.75em;">${label}</span>
                    </div>
                `;
                } else {
                    return `
                    <div ${groupAttrs}>
                        <div class="bar income" style="height: ${businessHeight}%;"></div>
                        <div class="bar expense" style="height: ${cHeight}%;"></div>
                        <span class="bar-label" style="font-size:0.75em;">${label}</span>
                    </div>
                `;
                }
            }).join('');

            chartBars.querySelectorAll('[data-month]').forEach(group => {
                const selectMonth = () => {
                    if (!monthsToShow.includes(group.dataset.month)) return;
                    dashboardSelectedMonth = group.dataset.month;
                    renderLedger();
                };
                group.onclick = selectMonth;
                group.onkeydown = event => {
                    if (event.key === 'Enter' || event.key === ' ') {
                        event.preventDefault();
                        const month = group.dataset.month;
                        selectMonth();
                        chartBars.querySelector('[data-month="' + month + '"]')?.focus();
                    }
                };
            });

            // 凡例に「個人」を追加（個人用データがある場合）
            const hasPersonalData = monthsToShow.some(m => personalSalesByMonth[m] > 0);
            if (legend && hasPersonalData) {
                const personalLegend = document.createElement('div');
                personalLegend.className = 'legend-item';
                personalLegend.innerHTML = '<div class="dot personal"></div>個人';
                legend.appendChild(personalLegend);
            }
        } else if (chartBars) {
            chartBars.innerHTML = ''; // データが空になった際に古い月選択を残さない
        }

        // 最新取引履歴 (Dashboard専用)
        const recentDashboard = document.getElementById('ledger-dashboard-view');
        if (recentDashboard && recentDashboard.style.display !== 'none') {
            const listCard = recentDashboard.querySelector('.ledger-list');
            if (listCard) {
                listCard.querySelectorAll('.transaction-item, .empty-history').forEach(el => el.remove());
                const reportBtn = listCard.querySelector('button');
                recentActions.forEach(action => {
                    const itemDiv = document.createElement('div');
                    itemDiv.className = 'transaction-item';
                    const isIncome = action.type === 'sales';
                    const isExpense = ['purchase', 'expense'].includes(action.type);

                    // CSSのクラス名に合わせる (income, purchase, expense, manufacturing)
                    const colorClass = action.type === 'sales' ? 'income' : action.type;

                    const symbol = isIncome ? '+' : (isExpense ? '-' : '');
                    const iconName = action.type === 'sales' ? 'pricetags-outline' :
                        (action.type === 'purchase' ? 'cart-outline' :
                            (action.type === 'expense' ? 'cash-outline' : 'hammer-outline'));

                    const isCompleted = ['完了', '入庫済み', '入庫済'].includes(action.status);

                    itemDiv.innerHTML = `
                        <div class="type-icon ${colorClass}">
                            <ion-icon name="${iconName}"></ion-icon>
                        </div>
                        <div class="item-info">
                            <div class="item-header-meta">
                                <span class="item-type-badge">${getLabelPrefix(action.type)}</span>
                                <span class="item-status-badge ${isCompleted ? 'completed' : ''}">${action.status || '取引中'}</span>
                                ${isIncome && action.buyer ? `<span class="badge badge-buyer">${action.buyer}</span>` : ''}
                            </div>
                            <h4 class="item-name-text clickable" onclick="scrollToTransaction('${action.type}', '${action.id}')">${action.itemName}</h4>
                            <div class="item-sub-meta">
                                <span>${action.dateStr}</span>
                                <span>数量: ${action.quantity || '-'}</span>
                                <span>ID: ${action.id || '-'}</span>
                            </div>
                        </div>
                        <div class="item-amount ${isIncome ? 'positive' : (action.type === 'manufacturing' ? 'neutral' : 'negative')}">
                            ${action.type === 'manufacturing' ? '<span class="no-amount">-</span>' : symbol + '¥' + Math.abs(action.amount).toLocaleString()}
                        </div>
                    `;
                    if (reportBtn) listCard.insertBefore(itemDiv, reportBtn);
                    else listCard.appendChild(itemDiv);
                });
            }
        }

        // 明細リスト (Details用)
        const ledgerBody = document.getElementById('ledger-list-body');
        if (ledgerBody) {
            let tableSalesTotal = 0;
            let tablePurchaseTotal = 0;
            let tableCommTotal = 0;
            let tableRepairTotal = 0;
            let tableSuppliesTotal = 0;
            let tableDuesTotal = 0;
            let tableFeeTotal = 0;
            let tableMiscTotal = 0;
            let tableCostTotal = 0;
            let tableProfitTotal = 0;

            ledgerBody.innerHTML = filteredLedger.length > 0 ? filteredLedger.map(row => {
                const s = parseNumber(row['売上']);
                const p = parseNumber(row['仕入']);
                const c = parseNumber(row['通信費']);
                const r = parseNumber(row['修繕費']);
                const sp = parseNumber(row['消耗品費']);
                const d = parseNumber(row['諸会費']);
                const f = parseNumber(row['支払手数料']);
                const ms = parseNumber(row['雑費']);

                const rowCost = p + c + r + sp + d + f + ms;
                const rowProfit = s - rowCost;

                tableSalesTotal += s;
                tablePurchaseTotal += p;
                tableCommTotal += c;
                tableRepairTotal += r;
                tableSuppliesTotal += sp;
                tableDuesTotal += d;
                tableFeeTotal += f;
                tableMiscTotal += ms;
                tableCostTotal += rowCost;
                tableProfitTotal += rowProfit;

                const itemName = row['品名'] || "-";

                return `
                    <tr>
                        <td class="sticky-col first">${formatDate(row['日付'], 'short')}</td>
                        <td class="sticky-col second" title="${escapeHtml(itemName)}" onclick="this.classList.toggle('expanded')">${escapeHtml(itemName)}</td>
                        <td>${s > 0 ? '¥' + s.toLocaleString() : "-"}</td>
                        <td>${p > 0 ? '¥' + p.toLocaleString() : "-"}</td>
                        <td>${c > 0 ? '¥' + c.toLocaleString() : "-"}</td>
                        <td>${r > 0 ? '¥' + r.toLocaleString() : "-"}</td>
                        <td>${sp > 0 ? '¥' + sp.toLocaleString() : "-"}</td>
                        <td>${d > 0 ? '¥' + d.toLocaleString() : "-"}</td>
                        <td>${f > 0 ? '¥' + f.toLocaleString() : "-"}</td>
                        <td>${ms !== 0 ? '¥' + ms.toLocaleString() : "-"}</td>
                        <td class="profit-col">¥${rowProfit.toLocaleString()}</td>
                    </tr>
                `;
            }).join('') : `<tr><td colspan="11" style="text-align:center; padding:20px;">選択された期間のデータはありません。</td></tr>`;

            const updateEl = (id, val) => {
                const el = document.getElementById(id);
                const rounded = Math.round(Number(val || 0) * 100) / 100;
                if (el) el.textContent = rounded > 0 ? '¥' + rounded.toLocaleString() : (rounded < 0 ? '-¥' + Math.abs(rounded).toLocaleString() : '0');
            };

            // 明細表のフッターは、各項目の合計値と正確に一致させる (バグ報告15対応)
            updateEl('ledger-total-sales', tableSalesTotal);
            updateEl('ledger-total-purchase', tablePurchaseTotal);
            updateEl('ledger-total-comm', tableCommTotal);
            updateEl('ledger-total-repair', tableRepairTotal);
            updateEl('ledger-total-supplies', tableSuppliesTotal);
            updateEl('ledger-total-dues', tableDuesTotal);
            updateEl('ledger-total-fee', tableFeeTotal);
            updateEl('ledger-total-misc', tableMiscTotal);
            updateEl('ledger-total-profit', tableProfitTotal);
        }

        if (!window.ledgerInitialized) {
            const exportBtn = document.getElementById('export-ledger-btn');
            if (exportBtn) {
                exportBtn.addEventListener('click', handleLedgerExport);
            }
            window.ledgerInitialized = true;
        }
    }

    /**
     * 統一期間フィルタの描画
     */
    function updateLedgerPeriodFilters(ledger) {
        const container = document.getElementById('unified-ledger-filter');
        if (!container) return;

        // 年の抽出
        const years = new Set();
        ledger.forEach(row => {
            const d = new Date(row['日付']);
            if (!isNaN(d.getTime())) years.add(d.getFullYear());
        });
        if (years.size === 0) years.add(new Date().getFullYear());
        const sortedYears = Array.from(years).sort((a, b) => b - a);

        // コンテンツ生成
        let html = `
            <div class="filter-group">
                <div class="filter-row">
                    <span class="filter-label">対象年:</span>
                    <div class="segment-group">
                        ${sortedYears.map(y => `
                            <button class="segment-btn ${ledgerYear == y ? 'active' : ''}" data-year="${y}">${y}</button>
                        `).join('')}
                    </div>
                </div>
                <div class="filter-row">
                    <span class="filter-label">期間:</span>
                    <div class="segment-group">
                        <button class="segment-btn ${ledgerPeriod == 'FY' ? 'active' : ''}" data-period="FY">通期</button>
                        <button class="segment-btn ${ledgerPeriod == 'Q1' ? 'active' : ''}" data-period="Q1">Q1</button>
                        <button class="segment-btn ${ledgerPeriod == 'Q2' ? 'active' : ''}" data-period="Q2">Q2</button>
                        <button class="segment-btn ${ledgerPeriod == 'Q3' ? 'active' : ''}" data-period="Q3">Q3</button>
                        <button class="segment-btn ${ledgerPeriod == 'Q4' ? 'active' : ''}" data-period="Q4">Q4</button>
                    </div>
                    <select class="mini-month-select" id="ledger-month-picker">
                        <option value="">月を選択...</option>
                        ${[...Array(12)].map((_, i) => {
            const val = String(i + 1).padStart(2, '0');
            return `<option value="${val}" ${ledgerPeriod == val ? 'selected' : ''}>${i + 1}月</option>`;
        }).join('')}
                    </select>
                    <label class="ledger-personal-check-label" title="チェックを入れると月次明細に個人取引も合算します">
                        <input type="checkbox" id="ledger-include-personal-check" ${ledgerIncludePersonal ? 'checked' : ''}>
                        <span>個人</span>
                    </label>
                </div>
            </div>
        `;

        container.innerHTML = html;

        // イベントバインド
        container.querySelectorAll('[data-year]').forEach(btn => {
            btn.onclick = () => {
                ledgerYear = parseInt(btn.dataset.year);
                ledgerYearAutoFallback = false;
                if (/^\d{2}$/.test(ledgerPeriod)) {
                    const yearMonths = [];
                    ledger.forEach(row => {
                        const d = new Date(row['日付']);
                        if (!isNaN(d.getTime()) && d.getFullYear() === ledgerYear) {
                            yearMonths.push(String(d.getMonth() + 1).padStart(2, '0'));
                        }
                    });
                    if (yearMonths.length > 0 && !yearMonths.includes(ledgerPeriod)) {
                        yearMonths.sort();
                        ledgerPeriod = yearMonths[yearMonths.length - 1];
                    }
                }
                dashboardSelectedMonth = null;
                renderLedger();
            };
        });
        container.querySelectorAll('[data-period]').forEach(btn => {
            btn.onclick = () => {
                ledgerPeriod = btn.dataset.period;
                ledgerYearAutoFallback = false;
                dashboardSelectedMonth = null;
                renderLedger();
            };
        });
        const monthPicker = document.getElementById('ledger-month-picker');
        if (monthPicker) {
            monthPicker.onchange = () => {
                if (monthPicker.value) {
                    ledgerYearAutoFallback = false;
                    ledgerPeriod = monthPicker.value;
                    dashboardSelectedMonth = null;
                    renderLedger();
                }
            };
        }
        const personalCheck = document.getElementById('ledger-include-personal-check');
        if (personalCheck) {
            personalCheck.onchange = (e) => {
                ledgerIncludePersonal = e.target.checked;
                renderLedger();
            };
        }
    }

    /**
     * 帳簿データをエクスポート
     */
    async function handleLedgerExport() {
        const typeText = ledgerIncludePersonal ? '（事業＋個人）' : '（事業のみ）';
        if (!confirm(`${ledgerYear}年${ledgerPeriod}の帳簿レポート${typeText}をスプレッドシートに出力しますか？`)) return;

        const statusArea = document.getElementById('ledger-export-status');
        if (!statusArea) return;

        const period = `${ledgerYear}-${ledgerPeriod}`;
        const btn = document.getElementById('export-ledger-btn');
        const originalContent = btn.innerHTML;

        try {
            // ローディング表示
            btn.disabled = true;
            btn.innerHTML = '<ion-icon name="refresh-outline" class="spin"></ion-icon>';
            setLoading(true, '帳簿レポートを生成中...');
            statusArea.style.display = 'block';
            statusArea.className = 'export-status-area info';
            statusArea.innerHTML = `<p>出力中... (${period} ${typeText})</p>`;

            const response = await fetchAPI('exportLedgerReport', { period: period, includePersonal: !!ledgerIncludePersonal });

            if (response.status === 'success') {
                const reportUrl = safeHttpsUrl(response.url);
                if (!reportUrl) throw new Error('帳票の出力先URLが無効です。');
                showToast('レポート出力が完了しました');
                statusArea.className = 'export-status-area success';
                statusArea.innerHTML = `
                    <p>出力完了: ${escapeHtml(response.fileName)}</p>
                    <a href="${escapeHtml(reportUrl)}" target="_blank" rel="noopener noreferrer" class="download-link">
                        <ion-icon name="open-outline"></ion-icon> スプレッドシートを開く
                    </a>
                `;
            } else {
                throw new Error(response.message);
            }
        } catch (e) {
            showToast('エクスポート失敗: ' + e.message, 'error');
            statusArea.className = 'export-status-area error';
            statusArea.innerHTML = `<p>出力エラー: ${escapeHtml(e.message)}</p>`;
        } finally {
            btn.disabled = false;
            btn.innerHTML = originalContent;
            setLoading(false);
        }
    }

    function getLabelPrefix(type) {
        const map = { 'purchase': '仕入', 'expense': '経費', 'sales': '販売', 'manufacturing': '製造' };
        return map[type] || '不明';
    }

    function formatDate(date, formatType = "full") {
        if (!date) return "-";
        const d = new Date(date);
        if (isNaN(d.getTime())) return date;

        const year = d.getFullYear();
        const month = String(d.getMonth() + 1).padStart(2, '0');
        const day = String(d.getDate()).padStart(2, '0');

        if (formatType === "short") {
            return `${month}/${day}`;
        }
        return `${year}/${month}/${day}`;
    }

    function formatISODate(date) {
        if (!date) return "";
        const d = new Date(date);
        if (isNaN(d.getTime())) return "";

        const year = d.getFullYear();
        const month = String(d.getMonth() + 1).padStart(2, '0');
        const day = String(d.getDate()).padStart(2, '0');
        return `${year}-${month}-${day}`;
    }

    function parseNumber(val) {
        if (val === undefined || val === null || val === "") return 0;
        if (typeof val === 'number') return val;
        // ¥記号、カンマ、全角数字などを除去・変換して数値化
        const cleaned = String(val).replace(/[^0-9.-]+/g, "")
            .replace(/[０-９]/g, s => String.fromCharCode(s.charCodeAt(0) - 0xFEE0));
        const num = parseFloat(cleaned);
        return isNaN(num) ? 0 : num;
    }

    function attachHistoryListeners() {
        // 在庫一覧の保存ボタンなどは既存のままでOK
    }

    // --- Image Features Helpers ---

    let currentUploadItemName = null;

    /**
     * 各タブの品名選択リスナーを設定
     */
    function setupImagePreviewListeners() {
        const itemMappings = [
            { id: 'buy-item', preview: 'buy-item-preview' },
            { id: 'exp-item', preview: 'exp-item-preview' },
            { id: 'make-item', preview: 'make-item-preview' },
            { id: 'sale-item', preview: 'sale-item-preview' }
        ];

        itemMappings.forEach(map => {
            const elm = document.getElementById(map.id);
            if (!elm || elm.dataset.hasPreviewListener === "true") return;

            const handler = () => updateProductImagePreview(map.preview, elm.value);
            elm.addEventListener('input', handler);
            elm.addEventListener('change', handler);
            elm.dataset.hasPreviewListener = "true";
        });
    }

    /**
     * 入力された品名に基づいて画像をプレビュー表示
     */
    function updateProductImagePreview(previewId, itemName) {
        const previewElm = document.getElementById(previewId);
        if (!previewElm || !currentMasters['M_商品']) return;

        const product = currentMasters['M_商品'].find(r => r['品名'] === itemName);
        const imageUrl = safeHttpsUrl(product?.['画像URL']);

        if (imageUrl) {
            const image = document.createElement('img');
            image.src = productThumbnailUrl_(imageUrl);
            image.dataset.fullImageUrl = imageUrl;
            image.addEventListener('click', () => window.showImageModal(imageUrl));
            previewElm.replaceChildren(image);
            previewElm.classList.add('visible');
        } else {
            previewElm.innerHTML = '';
            previewElm.classList.remove('visible');
        }
    }

    /**
     * 写真アップロードのトリガー
     */
    window.triggerPhotoUpload = function (itemName) {
        currentUploadItemName = itemName;
        document.getElementById('hidden-photo-input').click();
    };

    /**
     * ファイルが選択された時の処理
     */
    window.handlePhotoSelected = async function (event) {
        const file = event.target.files[0];
        if (!file || !currentUploadItemName) return;

        try {
            setLoading(true, '画像をアップロード中...');
            const resizedBase64 = await resizeImage(file, 800, 800);

            // UI上のフィードバック（ボタンを無効化するなど）
            const syncBtn = document.getElementById('sync-btn');
            if (syncBtn) syncBtn.classList.add('spinning');

            const response = await fetchAPI('uploadProductImage', {
                itemName: currentUploadItemName,
                base64: resizedBase64
            });

            if (response.status === 'success') {
                console.log("Photo uploaded successfully:", response.url);
                // マスタデータをローカルで更新
                const product = currentMasters['M_商品'].find(r => r['品名'] === currentUploadItemName);
                if (product) product['画像URL'] = response.url;

                // フィルタを適用した状態で表示を更新
                applyStockFilters();
                // プレビュー表示中のものがあれば更新
                setupImagePreviewListeners(); // 再描画は不要だがキャッシュ更新の意味で

                showToast(`「${currentUploadItemName}」の写真を登録しました`);
            } else {
                throw new Error(response.message);
            }
        } catch (e) {
            showToast("写真のアップロードに失敗しました: " + e.message, 'error');
        } finally {
            if (document.getElementById('sync-btn')) {
                document.getElementById('sync-btn').classList.remove('spinning');
            }
            setLoading(false);
            event.target.value = ''; // Inputをリセット
        }
    };

    /**
     * ブラウザ側での画像リサイズ（Canvas使用）
     */
    function resizeImage(file, maxWidth, maxHeight) {
        return new Promise((resolve, reject) => {
            const reader = new FileReader();
            reader.onload = (e) => {
                const img = new Image();
                img.onload = () => {
                    let width = img.width;
                    let height = img.height;

                    if (width > height) {
                        if (width > maxWidth) {
                            height *= maxWidth / width;
                            width = maxWidth;
                        }
                    } else {
                        if (height > maxHeight) {
                            width *= maxHeight / height;
                            height = maxHeight;
                        }
                    }

                    const canvas = document.createElement('canvas');
                    canvas.width = width;
                    canvas.height = height;
                    const ctx = canvas.getContext('2d');
                    ctx.drawImage(img, 0, 0, width, height);
                    resolve(canvas.toDataURL('image/jpeg', 0.8)); // 画質0.8でJPEG圧縮
                };
                img.src = e.target.result;
            };
            reader.readAsDataURL(file);
        });
    }

    /**
     * 大画面プレビューの表示/非表示
     */
    function escapeHtml(value) {
        const entities = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' };
        return String(value ?? '').replace(/[&<>"']/g, char => entities[char]);
    }

    function safeHttpsUrl(value) {
        try {
            const url = new URL(value);
            return url.protocol === 'https:' && !url.username && !url.password ? url.href : '';
        } catch {
            return '';
        }
    }

    // 画像本体・マスタURLは変えず、既知のDriveサムネイルだけ一覧用の幅にする。
    function productThumbnailUrl_(value) {
        const original = safeHttpsUrl(value);
        if (!original) return '';
        const url = new URL(original);
        const size = url.searchParams.get('sz');
        if (url.hostname !== 'drive.google.com' || url.port || url.pathname !== '/thumbnail' ||
            !/^[-\w]{10,}$/.test(url.searchParams.get('id') || '') || (size && !/^w\d+$/.test(size))) return original;
        url.searchParams.set('sz', 'w240');
        return url.href;
    }

    // サムネイル取得に失敗した場合だけ元URLへ戻す。元画像の失敗では再試行しない。
    document.addEventListener('error', event => {
        const image = event.target;
        if (!(image instanceof HTMLImageElement)) return;
        const original = safeHttpsUrl(image.dataset.fullImageUrl);
        if (original && image.src !== original && image.dataset.imageFallback !== 'true') {
            image.dataset.imageFallback = 'true';
            image.src = original;
        }
    }, true);

    document.addEventListener('click', event => {
        const thumbnail = event.target.closest?.('.product-thumb-container img');
        if (thumbnail) window.showImageModal(thumbnail.dataset.fullImageUrl || thumbnail.src);
    });

    window.showImageModal = function (url) {
        url = safeHttpsUrl(url);
        if (!url) return;
        const modal = document.getElementById('image-modal');
        const content = document.getElementById('image-modal-content');
        content.src = url;
        modal.classList.add('active');
    };

    window.closeImageModal = function () {
        document.getElementById('image-modal').classList.remove('active');
    };

    /**
     * 発送前と確認できる販売数量を品名ごとに集計する（表示用）。
     */
    function collectPendingSales_(sales = []) {
        const totals = new Map();
        if (!Array.isArray(sales)) return totals;
        sales.forEach(sale => {
            const status = String(sale['ステータス'] || '').trim();
            if (!['入金待ち', '取引開始', '受注', '開始'].includes(status)) return;
            if (['発送日', '受取日', '取引完了日'].some(key => sale[key] !== undefined && sale[key] !== null && String(sale[key]).trim() !== '')) return;
            const name = String(sale['品名'] || '').trim();
            const rawQuantity = sale['数量'];
            const quantity = typeof rawQuantity === 'number' || typeof rawQuantity === 'string' ? Number(rawQuantity) : NaN;
            if (!name || !Number.isFinite(quantity) || quantity <= 0) return;
            totals.set(name, (totals.get(name) || 0) + quantity);
        });
        return totals;
    }

    // 在庫アラートダッシュボードの描画
    function renderInventoryAlerts() {
        const container = document.getElementById('inventory-alerts-container');
        if (!container) return;

        const stockData = currentMasters['T_在庫集計'] || [];
        const alerts = stockData.filter(row => {
            const qty = parseFloat(row['現在庫数']) || 0;
            const threshold = parseFloat(row['閾値']) || 0;
            // 閾値が0のものはアラート対象外とする
            if (threshold === 0) return false;
            // 廃盤(使用FLG=0)以外で、在庫が閾値以下のものを抽出
            return qty <= threshold && (parseInt(row['使用FLG']) !== 0);
        });

        if (alerts.length === 0) {
            container.innerHTML = `
                <div class="no-alerts-msg">
                    <ion-icon name="checkmark-circle-outline" style="font-size:24px; color:var(--accent-green); margin-bottom:8px; display:block; margin-left:auto; margin-right:auto;"></ion-icon>
                    現在、在庫不足の品目はありません。
                </div>
            `;
            return;
        }

        // 重要度順（在庫切れ > 閾値以下）にソート
        alerts.sort((a, b) => {
            const qtyA = parseFloat(a['現在庫数']) || 0;
            const qtyB = parseFloat(b['現在庫数']) || 0;
            return qtyA - qtyB;
        });

        let html = `
            <div class="alert-heading">
                <h3><ion-icon name="alert-circle"></ion-icon> 在庫アラート (${alerts.length})</h3>
            </div>
            <div class="alert-cards-container">
        `;

        const progressByItem = collectInventoryProgress(lastHistoryData?.history);
        const pendingSalesByItem = collectPendingSales_(lastHistoryData?.history?.['T_販売']);

        alerts.forEach(item => {
            const itemName = item['品名'];
            const qty = parseFloat(item['現在庫数']) || 0;
            const threshold = parseFloat(item['閾値']) || 0;
            const isCritical = qty === 0;
            const cardClass = isCritical ? 'critical' : 'warning';

            // 在庫は動かさず、発送前と確認できる販売の数量だけを表示する。
            const salesTotal = pendingSalesByItem.get(String(itemName || '').trim()) || 0;

            const progressBadges = inventoryProgressBadges(progressByItem.get(String(itemName || '').trim()));
            const salesBadge = salesTotal > 0 ? `<span class="alert-processing-badge sales"><ion-icon name="send-outline"></ion-icon>発送待(${salesTotal})</span>` : '';
            const statusBadge = progressBadges + salesBadge;

            // M_商品からカテゴリ情報を取得
            const product = (currentMasters['M_商品'] || []).find(m => {
                const name = (m['品名'] || '').toString().trim();
                return name === itemName.trim();
            });
            const category = product ? product['カテゴリ'] : "";

            const isMade = (category === '商品' || category === 'パーツ2');
            const isExpense = (category === '経費');

            let actionBtn = '';
            if (isMade) {
                actionBtn = `<button class="alert-btn make" data-name="${escapeHtml(itemName)}" onclick="jumpToTab('manufacturing', this.dataset.name)"><ion-icon name="hammer-outline"></ion-icon>製造へ</button>`;
            } else if (isExpense) {
                actionBtn = `<button class="alert-btn expense" data-name="${escapeHtml(itemName)}" onclick="jumpToTab('expense', this.dataset.name)"><ion-icon name="cash-outline"></ion-icon>経費へ</button>`;
            } else {
                actionBtn = `<button class="alert-btn purchase" data-name="${escapeHtml(itemName)}" onclick="jumpToTab('purchase', this.dataset.name)"><ion-icon name="cart-outline"></ion-icon>仕入へ</button>`;
            }

            html += `
                <div class="alert-card ${cardClass}">
                    <div class="alert-info">
                        <h4>${escapeHtml(itemName)}</h4>
                        <div class="alert-status-row">
                            <span class="alert-current-qty">現在: <b>${qty}</b></span>
                            <span class="alert-threshold">閾値: ${threshold}</span>
                            <span class="alert-category">${category}</span>
                        </div>
                        ${statusBadge ? `<div class="inventory-progress-badges" aria-label="進行中の数量（現在庫には含みません）">${statusBadge}</div>` : ''}
                    </div>
                    <div class="alert-actions">
                        ${actionBtn}
                    </div>
                </div>
            `;
        });

        html += `</div>`;
        container.innerHTML = html;
    }

    /**
     * 特定のタブへ遷移し、品目を選択済みにする (Proposal 36 拡張)
     */
    window.jumpToTab = function (tabId, itemName) {
        const navItem = document.querySelector(`.nav-item[data-target="${tabId}"]`);
        if (navItem) {
            navItem.click(); // タブ切り替え

            // タブ切り替えのアニメーション待ち
            setTimeout(() => {
                const map = { purchase: 'buy-item', manufacturing: 'make-item', expense: 'exp-item' };
                const inputId = map[tabId];
                const el = document.getElementById(inputId);
                if (el) {
                    el.value = itemName;

                    // 履歴から詳細データを自動セット (Proposal 36)
                    autoPopulateFromHistory(tabId, itemName);

                    // 入力イベントを発火させて連動するロジック（プレビュー表示など）を動かす
                    el.dispatchEvent(new Event('input'));
                    el.dispatchEvent(new Event('change'));

                    // スムーズにスクロールして目立たせる
                    el.scrollIntoView({ behavior: 'smooth', block: 'center' });
                    el.focus();
                }
            }, 150);
        }
    };

    /**
     * 履歴から最新の値を自動補完する (Proposal 36共通)
     */
    function autoPopulateFromHistory(tabId, itemName) {
        if (tabId === 'purchase' || tabId === 'expense') {
            const historyKey = tabId === 'purchase' ? 'T_仕入' : 'T_経費';
            const historyData = (window.lastHistoryData && window.lastHistoryData.history) ? window.lastHistoryData.history[historyKey] : [];
            const latest = historyData.find(r => r['品名'] === itemName);

            if (latest) {
                if (tabId === 'purchase') {
                    setElementValue('buy-vendor', latest['仕入先']);
                    setElementValue('buy-price', latest['価格']);
                    setElementValue('buy-quantity', latest['数量']);
                    setElementValue('buy-payment', latest['支払方法']);
                    setElementValue('buy-category', latest['区分']);
                } else if (tabId === 'expense') {
                    setElementValue('exp-account', latest['仕訳']);
                    setElementValue('exp-vendor', latest['購入先']);
                    setElementValue('exp-price', latest['合計金額']);
                    setElementValue('exp-quantity', latest['数量']);
                    setElementValue('exp-payment', latest['支払方法']);
                    const manageFlag = document.getElementById('exp-is-stock');
                    if (manageFlag) {
                        manageFlag.checked = (latest['管理対象'] == 1);
                        refreshExpenseItemNames_();
                    }
                }
            }
        } else if (tabId === 'manufacturing') {
            setElementValue('make-quantity', "1");
        }
    }

    // ヘルパー: 要素が存在する場合のみ値をセットしてイベントを発火
    function setElementValue(id, value) {
        const el = document.getElementById(id);
        if (el && value !== undefined && value !== null) {
            el.value = value;
            syncQuantityChoice_(el, true);
            el.dispatchEvent(new Event('input'));
            el.dispatchEvent(new Event('change'));
        }
    }

    /**
     * マスタの抽出条件を解析してデータをフィルタリングする (Proposal 5)
     * @param {Array} data フィルタリング対象の配列
     * @param {string} filterStr 抽出条件文字列 (例: カテゴリ:商品,パーツ & 在庫:1以上)
     * @param {Object} allMasters 全マスタデータ (在庫参照用)
     */
    function parseAndApplyFilter(data, filterStr, allMasters) {
        if (!filterStr || !data || data.length === 0) return data;

        // & で AND 条件を分割
        const conditions = filterStr.split('&').map(s => s.trim());
        let filteredData = [...data];

        conditions.forEach(cond => {
            const parts = cond.split(':');
            if (parts.length < 2) return;

            const key = parts[0].trim();
            const valStr = parts[1].trim();

            if (key === '在庫' || key === '現在庫数') {
                // 在庫数によるフィルタリング (T_在庫集計を参照)
                const stockData = allMasters['T_在庫集計'] || [];
                const match = valStr.match(/([<>=]+|以上|以下|超|未満)?\s*(\d+)/);
                if (match) {
                    const op = match[1] || '>=';
                    const targetVal = parseFloat(match[2]);

                    const inStockItems = stockData.filter(stock => {
                        const currentVal = parseFloat(stock['現在庫数']) || 0;
                        if (op === '>=' || op === '以上') return currentVal >= targetVal;
                        if (op === '<=' || op === '以下') return currentVal <= targetVal;
                        if (op === '>' || op === '超') return currentVal > targetVal;
                        if (op === '<' || op === '未満') return currentVal < targetVal;
                        return currentVal === targetVal;
                    }).map(stock => stock['品名']);

                    filteredData = filteredData.filter(item => {
                        const itemName = item['品名'] || item['商品名'] || item['完成品名'];
                        return inStockItems.includes(itemName);
                    });
                }
            } else if (key === 'マスタ統合') {
                // 特殊処理: 指定された別マスタをマージする
                const otherMasterName = valStr;
                const otherData = (allMasters[otherMasterName] || []).filter(r => (parseInt(r['使用FLG']) || 0) === 1);
                filteredData = [...filteredData, ...otherData];
            } else {
                // 通常の列名によるフィルタリング
                const allowedValues = valStr.split(',').map(v => v.trim());
                filteredData = filteredData.filter(item => {
                    const itemVal = (item[key] || '').toString().trim();
                    return allowedValues.includes(itemVal);
                });
            }
        });

        return filteredData;
    }

    /**
     * 在庫一覧のフィルタ設定
     */
    function setupStockFilters() {
        const chips = document.querySelectorAll('.filter-chip');
        chips.forEach(chip => {
            chip.addEventListener('click', () => {
                chip.classList.toggle('active');

                if (chip.getAttribute('data-filter') === 'unchecked') {
                    stocktakeSession.uncheckedOnly = chip.classList.contains('active');
                }

                applyStockFilters();
            });
        });
    }

    /**
     * ---- 設定モーダル・マスタ管理ロジック ----
     */
    // PROP-080 連絡事項。キャッシュ済みの取引データとは独立して更新する。
    function createNoticePanel_() {
        const el = id => document.getElementById(id);
        const home = el('home-notices'), dialog = el('notice-manager'), form = el('notice-form');
        const browser = el('notice-browser'), filter = el('notice-filter'), message = el('notice-message');
        const day = () => new Intl.DateTimeFormat('sv-SE', {timeZone:'Asia/Tokyo'}).format(new Date());
        let all = [], active = [], editing = null, busy = false, seq = 0, timer, ready = false;
        const group = item => ['終了','停止'].includes(item.state) ? '終了・停止' : item.state;
        function node(tag, text, cls) {
            const n = document.createElement(tag);
            if (cls) n.className = cls;
            n.textContent = text;
            return n;
        }
        function card(item, manage) {
            const box = node('article', '', 'notice-card');
            box.dataset.level = item.priority;
            const label = ['','重要','注意','お知らせ'][item.priority];
            const dates = item.start || item.end ? (item.start || '') + ' ～ ' + (item.end || '') : '常時';
            box.append(node('h3', '【' + label + '】' + item.title),
                node('small', (manage ? item.state + '　' : '') + dates), node('p', item.body));
            if (manage) {
                const actions = node('div','','notice-actions');
                const edit = node('button','編集'), toggle = node('button',item.enabled ? '停止' : '再開');
                edit.onclick = () => editItem(item);
                toggle.onclick = () => save({...item,enabled:item.enabled ? 0 : 1});
                actions.append(edit,toggle);
                box.append(actions);
            }
            return box;
        }
        function render() {
            const today = day();
            const visible = active.filter(v => (!v.start || today >= v.start) && (!v.end || today <= v.end));
            home.hidden = !visible.length || !document.querySelector('#tab-ledger .switcher-item.active[data-view="dashboard"]');
            home.replaceChildren();
            if (!home.hidden) home.append(node('h2','連絡事項'), ...visible.map(v => card(v,false)));
        }
        function list() {
            const items = all.filter(v => group(v) === filter.value);
            el('notice-list').replaceChildren(...items.map(v => card(v,true)));
            if (!items.length) el('notice-list').textContent = '該当する連絡事項はありません。';
        }
        function accept(items) {
            ready = true;
            active = Array.isArray(items) ? items.filter(v => v.state === '表示中') : [];
            if (Array.isArray(items)) {
                try { localStorage.setItem('inventory_notices_cache', JSON.stringify(active)); } catch (_) {}
            }
            render();
            clearTimeout(timer);
            const midnight = Date.parse(day() + 'T00:00:00+09:00') + 86400000;
            timer = setTimeout(refresh, Math.max(1000,midnight - Date.now() + 100));
        }
        async function refresh() {
            if (!ready || busy) return;
            render();
            const token = ++seq;
            try {
                const res = await fetchAPI('getNotices');
                if (token === seq && res.status === 'success') accept(res.data);
            } catch (_) { /* 連絡の通信失敗時にも既存業務を継続 */ }
        }
        function editItem(v) {
            if (busy) return;
            editing = v;
            message.textContent = '';
            browser.hidden = true;
            form.hidden = false;
            const f = form.elements;
            f.titleText.value = v.title;
            f.bodyText.value = v.body;
            f.priority.value = v.priority;
            f.start.value = v.start;
            f.end.value = v.end;
            f.enabled.checked = !!v.enabled;
            f.titleText.focus();
        }
        function showList() {
            form.hidden = true;
            browser.hidden = false;
            message.textContent = '';
            list();
        }
        function setBusy(value) {
            busy = value;
            dialog.querySelectorAll('button,input,select,textarea').forEach(n => n.disabled = value);
        }
        async function request(item) {
            if (busy) return;
            setBusy(true);
            const token = ++seq;
            message.textContent = item ? '保存中…' : '読み込み中…';
            try {
                const res = await fetchAPI(item ? 'saveNotice' : 'getNoticeManagement',item ? {notice:item} : {});
                if (token !== seq) return;
                if (res.status !== 'success') throw Error(res.message || '連絡事項を確認してください。');
                all = res.data;
                accept(all);
                if (item) filter.value = group(all.find(v => v.id === res.id));
                showList();
            } catch (e) {
                if (token === seq) message.textContent = e.message || '通信に失敗しました。開き直して確認してください。';
            } finally {
                if (token === seq) setBusy(false);
            }
        }
        function save(item) { return request(item); }
        el('notice-close').onclick = () => dialog.close();
        dialog.oncancel = event => { if (busy) event.preventDefault(); };
        el('notice-new').onclick = () => editItem({id:'',title:'',body:'',start:'',end:'',priority:3,enabled:1});
        el('notice-back').onclick = showList;
        filter.onchange = list;
        form.onsubmit = event => {
            event.preventDefault();
            const f = form.elements;
            const start = f.start.value, end = f.end.value;
            if (start && end && end < start) {
                message.textContent = '終了日は開始日以降にしてください。';
                return;
            }
            save({id:editing.id,revision:editing.revision,title:f.titleText.value.trim(),body:f.bodyText.value.trim(),
                priority:Number(f.priority.value),start,end,enabled:Number(f.enabled.checked)});
        };
        document.addEventListener('visibilitychange', () => { if (!document.hidden) refresh(); });
        return {
            open() {
                if (busy) return;
                filter.value = '表示中';
                all = [];
                showList();
                dialog.showModal();
                request();
            },
            init(items) { if (!busy) { ++seq; accept(items); } },
            render, refresh,
            reset() {
                ++seq;
                clearTimeout(timer);
                ready = false;
                active = all = [];
                editing = null;
                setBusy(false);
                form.reset();
                dialog.close();
                el('notice-list').replaceChildren();
                home.replaceChildren();
                home.hidden = true;
            }
        };
    }

    function setupSettingsListeners() {
        const modal = document.getElementById('settings-modal');
        const settingsBtn = document.getElementById('settings-btn');
        const closeBtn = document.getElementById('settings-close-btn');
        const backBtn = document.getElementById('settings-back-btn');
        const selectView = document.getElementById('master-select-view');
        const editorView = document.getElementById('master-editor-view');
        const title = document.getElementById('settings-title');

        if (settingsBtn) {
            settingsBtn.addEventListener('click', () => {
                modal.classList.add('active');
                renderMasterList();
            });
        }

        if (closeBtn) {
            closeBtn.addEventListener('click', () => {
                modal.classList.remove('active');
            });
        }

        if (backBtn) {
            backBtn.addEventListener('click', () => {
                editorView.style.display = 'none';
                selectView.style.display = 'block';
                backBtn.style.display = 'none';
                title.textContent = 'システム設定・マスタ管理';
            });
        }

        // モーダル外クリックで閉じる
        modal.addEventListener('click', (e) => {
            if (e.target === modal) modal.classList.remove('active');
        });

        // 二重モーダルの閉じる制御
        const editModal = document.getElementById('master-edit-modal');
        document.getElementById('master-edit-close-btn').addEventListener('click', () => editModal.classList.remove('active'));
        document.getElementById('master-edit-cancel').addEventListener('click', () => editModal.classList.remove('active'));
    }

    function renderMasterList(mode = 'all') {
        const container = document.querySelector('.master-list-grid');
        const title = document.getElementById('settings-title');
        if (!container) return;

        if (title) {
            title.textContent = (mode === 'master') ? 'マスタ管理' :
                (mode === 'system') ? 'システム設定' : '設定・マスタ管理';
        }

        const masterConfig = {
            'M_連絡事項': { title: '連絡事項管理', icon: 'megaphone-outline', type: 'system' },
            'M_商品': { title: '商品・パーツ', icon: 'cube-outline', type: 'master' },
            'M_仕入先': { title: '仕入先・購入先', icon: 'business-outline', type: 'master' },
            'M_売先': { title: '販売先(顧客)', icon: 'people-outline', type: 'master' },
            'M_BOM': { title: '製造レシピ(BOM)', icon: 'construct-outline', type: 'master' },
            'M_発送': { title: '配送・送料', icon: 'bus-outline', type: 'master' },
            'M_発送送料': { title: '売先別送料', icon: 'bus-outline', type: 'master' },
            'M_経費品名': { title: '経費科目名', icon: 'receipt-outline', type: 'master' },
            'M_支払': { title: '支払方法', icon: 'wallet-outline', type: 'master' },
            'M_ステータス': { title: 'ステータス定義', icon: 'flag-outline', type: 'system' },
            'M_画面制御': { title: '画面入力制御', icon: 'options-outline', type: 'system' },
            'T_在庫集計': { title: 'アラート設定(在庫閾値)', icon: 'notifications-outline', type: 'system' }
        };

        container.innerHTML = '';
        Object.keys(masterConfig).forEach(mkey => {
            const conf = masterConfig[mkey];

            // モードによるフィルタリング
            if (mode !== 'all' && conf.type !== mode) return;

            const card = document.createElement('div');
            card.className = 'master-card';
            card.innerHTML = `
                <ion-icon name="${conf.icon}"></ion-icon>
                <span>${conf.title}</span>
            `;
            card.addEventListener('click', () => mkey === 'M_連絡事項' ? notices?.open() : openMasterEditor(mkey, conf.title));
            container.appendChild(card);
        });
    }

    async function openMasterEditor(masterKey, masterTitle, refreshLocations = false, refreshStock = false) {
        const selectView = document.getElementById('master-select-view');
        const editorView = document.getElementById('master-editor-view');
        const backBtn = document.getElementById('settings-back-btn');
        const title = document.getElementById('settings-title');
        const head = document.getElementById('master-table-head');
        const body = document.getElementById('master-table-body');

        selectView.style.display = 'none';
        editorView.style.display = 'block';
        backBtn.style.display = 'block';
        title.textContent = masterTitle;
        title.dataset.currentKey = masterKey;

        // 読み込み開始時にヘッダーとボディをクリア
        head.innerHTML = '';
        body.innerHTML = `<tr><td colspan="5" style="text-align:center; padding: 20px;">読み込み中...</td></tr>`;
        const masterAddButton = document.getElementById('master-add-btn');
        masterAddButton.disabled = true; masterAddButton.onclick = null;

        try {
            // 全データを取得するためにAPIを叩く（無効データも含める）
            const res = await fetchAPI('getMasters', { includeInactive: true });
            const rawData = res.data[masterKey] || [];
            if (masterKey === 'M_発送送料') {
                for (const key of ['M_発送送料', 'M_売先', 'M_発送']) {
                    currentMasters[key] = convertRawToObjects(res.data[key] || []).filter(row => row['使用FLG'] == 1);
                }
                saveMastersToCache(currentMasters);
            }
            if (rawData.length < 1) {
                body.innerHTML = `<tr><td colspan="5" style="text-align:center; padding: 20px;">データがありません</td></tr>`;
                return;
            }

            const headers = rawData[0];
            const data = rawData.slice(1).map(row => {
                const obj = {};
                headers.forEach((h, i) => obj[h] = row[i]);
                return obj;
            });
            if (masterKey === 'M_BOM') {
                currentMasters['M_BOM'] = data;
                currentMasters['M_商品'] = convertRawToObjects(res.data['M_商品'] || []).filter(row => row['使用FLG'] == 1);
                saveMastersToCache(currentMasters);
            }
            if (['M_商品','T_在庫集計'].includes(masterKey) && (refreshLocations || refreshStock)) {
                qaSyncProductSettings_(res.data);
                if (!isStocktakeMode) applyStockFilters();
                updateNavBadges();
            }

            // ヘッダー生成
            const schema = MASTER_SCHEMAS[masterKey];
            const rawKeys = (data.length ? Object.keys(data[0]) : headers).filter(k => k !== '最終更新日' && k.trim() !== "");
            let keys = [];

            if (schema) {
                console.log(`Applying schema for ${masterKey}:`, schema);
                // 1. シートにある列のうち、表示すべきものだけを抽出 (トリムして比較)
                keys = rawKeys.filter(rk => {
                    const cleanRK = rk.trim();
                    const f = schema.fields.find(field => field.name.trim() === cleanRK);
                    return f ? f.visible !== false : true;
                });

                // 2. スキーマの定義順に従って並び替え
                keys.sort((a, b) => {
                    const idxA = schema.fields.findIndex(f => f.name.trim() === a.trim());
                    const idxB = schema.fields.findIndex(f => f.name.trim() === b.trim());
                    if (idxA !== -1 && idxB !== -1) return idxA - idxB;
                    if (idxA !== -1) return -1;
                    if (idxB !== -1) return 1;
                    return 0;
                });
            } else {
                console.warn(`No schema found for ${masterKey}`);
                keys = rawKeys;
            }

            head.innerHTML = `<tr><th class="sticky-col">操作</th>${keys.map(k => `<th>${k}</th>`).join('')}</tr>`;

            // ボディ生成
            renderMasterTableBody(data, keys, masterKey);

            // 検索・追加ボタンのイベント再設定
            const searchInput = document.getElementById('master-search-input');
            searchInput.value = '';
            searchInput.oninput = (e) => {
                const term = e.target.value.toLowerCase();
                const filtered = data.filter(row =>
                    Object.values(row).some(v => String(v).toLowerCase().includes(term))
                );
                renderMasterTableBody(filtered, keys, masterKey);
            };

            const addBtn = document.getElementById('master-add-btn');
            addBtn.disabled = false;
            addBtn.onclick = () => showMasterEntryModal(masterKey, keys, null,
                ['M_発送送料', 'M_商品'].includes(masterKey) ? { '表示順': nextShippingFeeOrder_(data) } : {});

        } catch (e) {
            body.innerHTML = `<tr><td colspan="5" style="color:red; text-align:center; padding: 20px;">取得エラー: ${escapeHtml(e.message)}</td></tr>`;
        }
    }

    function renderMasterTableBody(data, keys, masterKey) {
        const body = document.getElementById('master-table-body');
        const activeMasterKey = masterKey || Object.keys(currentMasters).find(k => k === document.getElementById('settings-title').dataset.currentKey) || "";
        const schema = MASTER_SCHEMAS[activeMasterKey];

        body.innerHTML = '';
        data.forEach((row, idx) => {
            const tr = document.createElement('tr');
            const isActive = row['使用FLG'] == 1 || row['使用FLG'] === true;
            if (!isActive) tr.classList.add('master-row-inactive');

            let html = keys.map(k => {
                let val = escapeHtml(row[k] !== undefined ? row[k] : '');
                // スイッチ項目の場合は表示を工夫
                const f = schema ? schema.fields.find(field => field.name.trim() === k.trim()) : null;
                if (f && f.type === 'switch') {
                    val = val == 1 ? '<span class="status-badge success">有効</span>' : '<span class="status-badge danger">無効</span>';
                }
                return `<td>${val}</td>`;
            }).join('');

            // アクションボタン（ステータス切替 ＆ 編集）
            const tdActions = document.createElement('td');
            tdActions.className = 'action-cell';

            // 更新用キーの取得
            const keyCol = schema ? schema.key : keys[0];
            const useProductId = ['M_商品','T_在庫集計'].includes(activeMasterKey);
            const rowId = useProductId ? {productId:row[keyCol]} : row[keyCol];

            const btnStatus = document.createElement('button');
            btnStatus.className = 'btn-edit-master';
            btnStatus.style.color = isActive ? 'var(--accent-green)' : 'var(--text-muted)';
            btnStatus.title = isActive ? '無効にする' : '有効にする';
            btnStatus.innerHTML = `<ion-icon name="${isActive ? 'eye-outline' : 'eye-off-outline'}"></ion-icon>`;
            btnStatus.onclick = () => toggleMasterStatus(activeMasterKey, rowId, !isActive);

            const btnEdit = document.createElement('button');
            btnEdit.className = 'btn-edit-master';
            btnEdit.innerHTML = `<ion-icon name="create-outline"></ion-icon>`;
            btnEdit.onclick = () => showMasterEntryModal(activeMasterKey, keys, row);
            if (useProductId && !isQaStockProductId_(row[keyCol])) {
                btnStatus.disabled = true;
                btnEdit.disabled = true;
                btnEdit.title = '商品IDを確認してください';
            }

            tdActions.classList.add('sticky-col');
            tdActions.appendChild(btnStatus);
            tdActions.appendChild(btnEdit);

            tr.appendChild(tdActions);
            tr.insertAdjacentHTML('beforeend', html);
            body.appendChild(tr);
        });
    }

    async function toggleMasterStatus(masterKey, id, newStatus) {
        if (!confirm(`この項目のステータスを変更しますか？`)) return;
        setLoading(true, 'マスタを更新中...');
        try {
            const targetId = ['M_商品', 'T_在庫集計'].includes(masterKey) && typeof id === 'string'
                ? { productId: id } : id;
            const res = await fetchAPI('updateMasterRecord', {
                masterName: masterKey,
                id: targetId,
                updates: { '使用FLG': newStatus ? 1 : 0 }
            });
            if (res.status === 'success') {
                showToast('マスタを更新しました');
                await openMasterEditor(masterKey, document.getElementById('settings-title').textContent, ['M_商品','T_在庫集計'].includes(masterKey));
            } else throw new Error(res.message);
        } catch (e) {
            showToast('更新失敗: ' + e.message, 'error');
        } finally {
            setLoading(false);
        }
    }

    function parseStorageLocations_(value, options = []) {
        if (!options.length && typeof MASTER_SCHEMAS !== 'undefined') {
            options = MASTER_SCHEMAS['M_商品'].fields.find(field => field.name === '保管場所').options;
        }
        const chunks = String(value ?? '').split(/[／/，,、\r\n]+/).map(part => part.trim()).filter(Boolean);
        return [...new Set(chunks.flatMap(part => {
            const words = part.split(/\s+/);
            // 既存の空白区切り候補も読み取る。候補外の名前に含まれる空白は保持する。
            return words.length > 1 && words.every(word => options.includes(word)) ? words : [part];
        }))];
    }

    function qaSyncProductSettings_(raw) {
        for (const key of ['M_商品','T_在庫集計']) {
            const headers = raw?.[key]?.[0];
            if (!Array.isArray(headers) || !headers.some(header => String(header).trim() === '商品ID')) {
                throw new Error('保存後のマスタと在庫集計を同期できませんでした。');
            }
        }
        const products = convertRawToObjects(raw['M_商品']);
        const activeProducts = products.filter(row => row['使用FLG'] == 1 || row['使用FLG'] === true);
        activeProducts.sort((a,b) => (parseInt(a['表示順']) || 0) - (parseInt(b['表示順']) || 0));
        currentMasters['M_商品'] = activeProducts;
        currentMasters['T_在庫集計'] = convertRawToObjects(raw['T_在庫集計'])
            .map(row => qaStockWithProductInfo_(row, products));
        lastRawData['T_在庫集計'] = raw['T_在庫集計'];
        saveMastersToCache(currentMasters);
    }

    function nextShippingFeeOrder_(rows) {
        const maximum = rows.reduce((max, row) => {
            const value = Number(row['表示順']);
            return Number.isFinite(value) ? Math.max(max, value) : max;
        }, 0);
        return (Math.floor(maximum / 10) + 1) * 10;
    }

    function showMasterEntryModal(masterKey, keys, rowData, defaults = {}) {
        if (masterKey === 'M_BOM' && !rowData) return showBomEntryModal_();
        document.getElementById('master-edit-submit').textContent = '保存する';
        document.getElementById('master-edit-submit').disabled = false;
        const modal = document.getElementById('master-edit-modal');
        const fields = document.getElementById('master-edit-fields');
        const form = document.getElementById('master-edit-form');
        const title = document.getElementById('master-edit-title');
        const schema = MASTER_SCHEMAS[masterKey];

        title.textContent = rowData ? `${masterKey} の編集` : `${masterKey} への新規追加`;
        fields.innerHTML = '';
        modal.classList.add('active');

        // 表示対象の列を取得
        let targetKeys = keys;
        if (schema) {
            targetKeys = keys.filter(k => {
                const f = schema.fields.find(field => field.name === k);
                if (masterKey === 'M_BOM' && !f) return false;
                return f ? f.visible !== false : true;
            });
        }

        targetKeys.forEach((key) => {
            const group = document.createElement('div');
            group.className = 'input-group';

            const fieldConfig = schema ? schema.fields.find(f => f.name === key) : null;
            const value = rowData ? rowData[key] : (defaults[key] ?? (['M_発送送料', 'M_商品'].includes(masterKey) && key === '使用FLG' ? 1 : ''));
            const isId = fieldConfig ? (schema.key === key) : (keys.indexOf(key) === 0);
            const isEditable = fieldConfig ? (fieldConfig.auto ? false : (rowData ? fieldConfig.editable : true)) : true;

            let inputHtml = '';
            const type = fieldConfig ? fieldConfig.type : (typeof value === 'number' ? 'number' : 'text');

            if (type === 'locations') {
                const options = fieldConfig.options || [];
                const selected = parseStorageLocations_(value, options);
                const choices = [...new Set([...options, ...selected])];
                inputHtml = `<div role="group" aria-label="${escapeHtml(key)}" style="min-width:0;">${choices.map(location => `
                    <label style="display:flex; align-items:center; gap:10px; padding:8px 0; margin:0; font-size:inherit; overflow-wrap:anywhere;">
                        <input type="checkbox" name="${escapeHtml(key)}" value="${escapeHtml(location)}" ${selected.includes(location) ? 'checked' : ''} ${!isEditable ? 'disabled' : ''} style="width:20px; min-width:20px; height:20px; margin:0; flex:0 0 20px;">
                        <span>${escapeHtml(location)}${options.includes(location) ? '' : '（現在の登録値）'}</span>
                    </label>`).join('')}</div>`;
            } else if (type === 'switch') {
                const checked = (value == 1 || value === true) ? 'checked' : '';
                inputHtml = `
                    <div style="display:flex; align-items:center; gap:10px; padding:10px 0;">
                        <span style="font-size:14px;">${value == 1 ? '有効' : '無効'}</span>
                        <label class="switch-ui">
                            <input type="checkbox" name="${key}" ${checked} onchange="this.previousElementSibling.textContent = this.checked ? '有効' : '無効'">
                            <span class="slider round"></span>
                        </label>
                    </div>
                `;
            } else if (type === 'select') {
                let options = [];
                if (fieldConfig.options) {
                    options = fieldConfig.options;
                } else if (fieldConfig.refMaster) {
                    const refData = currentMasters[fieldConfig.refMaster] || [];
                    const filteredRef = fieldConfig.filter ? refData.filter(fieldConfig.filter) : refData;
                    options = filteredRef.map(r => fieldConfig.refKey ? r[fieldConfig.refKey] : (r['品名'] || r[Object.keys(r)[0]]));
                    if ((fieldConfig.refKey || masterKey === 'M_BOM') && value && !options.includes(value)) options.push(value);
                }

                inputHtml = `
                    <select name="${key}" ${!isEditable ? 'disabled class="readonly-field"' : ''}>
                        <option value="">選択してください</option>
                        ${options.map(opt => {
                    const val = typeof opt === 'object' ? opt.v : opt;
                    const lbl = typeof opt === 'object' ? opt.l : opt;
                    return `<option value="${escapeHtml(val)}" ${val == value ? 'selected' : ''}>${escapeHtml(lbl)}</option>`;
                }).join('')}
                    </select>
                `;
            } else if (type === 'textarea') {
                inputHtml = `<textarea name="${key}" ${!isEditable ? 'readonly class="readonly-field"' : ''}>${escapeHtml(value !== undefined ? value : '')}</textarea>`;
            } else if (key === 'QR/バーコード') {
                inputHtml = `
                    <div class="input-with-icon">
                        <input type="text" 
                               name="${key}" 
                               value="${value !== undefined ? value : ''}"
                               ${!isEditable ? 'readonly class="readonly-field"' : ''}>
                        <button type="button" class="icon-input-btn" onclick="triggerMasterScanner(this)" title="スキャン">
                            <ion-icon name="camera-outline"></ion-icon>
                        </button>
                    </div>
                `;
            } else {
                inputHtml = `
                    <input type="${type}" 
                           name="${key}" 
                           value="${escapeHtml(value !== undefined ? value : '')}"
                           ${fieldConfig?.auto && !rowData ? 'placeholder="保存時に自動採番"' : ''}
                           ${masterKey === 'M_発送送料' && key === '送料' ? 'min="0" step="0.01"' : ''}
                           ${!isEditable ? 'readonly class="readonly-field"' : ''}
                           ${key === '使用FLG' ? 'placeholder="1:有効, 0:無効"' : ''}>
                `;
            }

            const labelSuffix = fieldConfig && fieldConfig.required === false ? ' <span style="font-size:10px; color:#999;">(任意)</span>' : '';
            group.innerHTML = `<label>${key}${labelSuffix}</label>${inputHtml}`;
            if (masterKey === 'M_商品' && key === '表示順') {
                const help = document.createElement('small');
                help.textContent = '数字が小さい順に表示します。同じ数字も使用できます。';
                group.appendChild(help);
            }
            fields.appendChild(group);
        });

        const useBomKey = masterKey === 'M_BOM' && rowData && (true /* QA_BOM_MASTER_KEY */) &&
            ('完成品商品ID' in rowData || '部材商品ID' in rowData);
        const useProductId = rowData && ['M_商品','T_在庫集計'].includes(masterKey);
        form.onsubmit = async (e) => {
            e.preventDefault();
            const formData = new FormData(form);
            const updates = {};
            let hasError = false;

            // スキーマの定義に従って値を収集
            targetKeys.forEach(key => {
                if (useBomKey && !['数量', '説明'].includes(key)) return;
                const fieldConfig = schema ? schema.fields.find(f => f.name === key) : null;
                if ((useProductId && fieldConfig?.editable !== true) || (fieldConfig?.auto && !rowData)) return;
                const type = fieldConfig ? fieldConfig.type : 'text';
                let value = '';

                if (type === 'locations') {
                    value = [...new Set(Array.from(form.querySelectorAll(`input[name="${key}"]:checked`), input => input.value))].join(',');
                } else if (type === 'switch') {
                    const checkbox = form.querySelector(`input[name="${key}"]`);
                    value = checkbox.checked ? 1 : 0;
                } else {
                    const element = form.querySelector(`[name="${key}"]`);
                    value = element ? element.value.trim() : '';
                }

                const isRequired = fieldConfig ? fieldConfig.required !== false : true;
                if (isRequired && value === "" && type !== 'switch') {
                    if (!hasError) showToast(`「${key}」を入力してください。`, 'error');
                    hasError = true;
                }

                // 型の変換
                if (masterKey === 'M_商品' && key === '販売単価' && value === '') {
                    updates[key] = ''; return;
                }
                if (type === 'number' || key === '表示順' || key === '使用FLG' || key === '手数料率') {
                    const num = parseFloat(value);
                    if (isNaN(num)) {
                        if (!hasError) showToast(`「${key}」には数値を入力してください。`, 'error');
                        hasError = true;
                    }
                    updates[key] = num;
                } else {
                    updates[key] = value;
                }
            });

            if (hasError) return;

            // 編集モードならキーを取得
            let rowId = rowData ? rowData[schema ? schema.key : keys[0]] : null;
            if (useProductId) rowId = {productId:rowId};
            if (useBomKey) {
                const productId = rowData['完成品商品ID'] ?? '';
                const partId = rowData['部材商品ID'] ?? '';
                rowId = productId === '' && partId === '' ?
                    { productName: rowData['品名'], partName: rowData['部品'] } : { productId, partId };
            }
            const btn = document.getElementById('master-edit-submit');
            const originalText = btn.textContent;
            btn.disabled = true;
            btn.textContent = '保存中...';
            setLoading(true, 'マスタデータを保存中...');

            try {
                let res;
                if (rowData) {
                    res = await fetchAPI('updateMasterRecord', {
                        masterName: masterKey,
                        id: rowId,
                        updates: updates
                    });
                } else {
                    res = await fetchAPI('addMasterRecord', {
                        masterName: masterKey,
                        updates: updates
                    });
                }

                if (res.status === 'success') {
                    if (useBomKey) qaFormBomRequest_ = null;
                    showToast('保存しました');
                    modal.classList.remove('active');
                    await openMasterEditor(masterKey, document.getElementById('settings-title').textContent, ['M_商品','T_在庫集計'].includes(masterKey));
                } else throw new Error(res.message);
            } catch (err) {
                showToast('保存失敗: ' + err.message, 'error');
            } finally {
                btn.disabled = false;
                btn.textContent = originalText;
                setLoading(false);
            }
        };
    }

    // 新規BOM専用。既存の1部材編集は従来の共通フォームを維持する。
    function showBomEntryModal_() {
        const modal = document.getElementById('master-edit-modal'), fields = document.getElementById('master-edit-fields');
        const form = document.getElementById('master-edit-form'), submit = document.getElementById('master-edit-submit');
        const schema = MASTER_SCHEMAS['M_BOM'], products = currentMasters['M_商品'] || [];
        const useBomKey = true /* QA_BOM_MASTER_KEY */;
        const existingRows = currentMasters['M_BOM'] || [];
        const configured = new Set(existingRows.filter(row => !useBomKey || !row['完成品商品ID']).map(row => row['品名']));
        const configuredIds = new Set(useBomKey ? existingRows.map(row => row['完成品商品ID']).filter(Boolean) : []);
        for (const product of products) {
            if (configuredIds.has(product['商品ID'])) configured.add(product['品名']);
        }
        const names = key => [...new Set(products.filter(row => row['使用FLG'] == 1 && schema.fields.find(field => field.name === key).filter(row))
            .sort((a,b) => (Number(a['表示順']) || 0) - (Number(b['表示順']) || 0)).map(row => row['品名']))];
        const parents = names('品名').filter(name => !configured.has(name)), parts = names('部品');
        let serial = 0, busy = false;
        fields.replaceChildren(); form.onsubmit = null; modal.classList.add('active');
        document.getElementById('master-edit-title').textContent = 'BOMをまとめて新規登録';
        submit.textContent = 'まとめて保存'; submit.disabled = !parents.length || !parts.length;
        const picker = (labelText, id, options) => {
            const group = document.createElement('div'); group.className = 'input-group'; group.style.minWidth = '0';
            const label = document.createElement('label'); label.htmlFor = id; label.textContent = labelText;
            const wrapper = document.createElement('div'); wrapper.className = 'input-with-icon'; wrapper.style.minWidth = '0';
            const select = document.createElement('select'); select.id = id; select.style.minWidth = '0'; select.style.width = '100%';
            select.replaceChildren(new Option('選択してください', ''), ...options.map(name => new Option(name, name)));
            const search = document.createElement('button'); search.type = 'button'; search.className = 'icon-input-btn'; search.title = labelText + 'を検索';
            search.setAttribute('aria-label', search.title); search.innerHTML = '<ion-icon name="search-outline"></ion-icon>';
            search.onclick = () => window.openQuickSearch(id);
            wrapper.append(select, search); group.append(label, wrapper);
            return { group, select };
        };
        const parent = picker('製造対象の品名', 'master-bom-product', parents); fields.append(parent.group);
        const notice = document.createElement('p'); notice.textContent = !parents.length ? '新規登録できる商品がありません。BOM登録済みの商品は既存の構成を確認してください。'
            : !parts.length ? '選択できる有効な部材がありません。商品マスタを確認してください。' : '製造1個あたりの部材と必要数量を登録します。既存のBOMは変更しません。';
        fields.append(notice);
        const list = document.createElement('div'); list.id = 'master-bom-components'; list.style.minWidth = '0'; fields.append(list);
        const add = document.createElement('button'); add.type = 'button'; add.id = 'master-bom-add-row'; add.className = 'primary-btn outline-btn'; add.textContent = '部材を追加'; add.style.padding = '10px 12px';
        add.disabled = submit.disabled;
        const append = () => {
            const number = ++serial, row = document.createElement('fieldset'); row.className = 'input-group'; row.dataset.bomRow = String(number);
            row.style.minWidth = '0'; row.style.border = '1px solid var(--glass-border)'; row.style.borderRadius = '12px'; row.style.padding = '12px';
            const legend = document.createElement('legend'); legend.textContent = '部材 ' + number;
            const component = picker('部材名', 'master-bom-item-' + number, parts); component.select.dataset.bomItem = '';
            const controls = document.createElement('div'); controls.style.display = 'grid'; controls.style.gridTemplateColumns = 'minmax(0,1fr) auto'; controls.style.gap = '12px';
            const quantityGroup = document.createElement('div'); quantityGroup.className = 'input-group'; quantityGroup.style.minWidth = '0';
            const quantityLabel = document.createElement('label'); quantityLabel.textContent = '必要数量'; quantityLabel.htmlFor = 'master-bom-quantity-' + number;
            const quantity = document.createElement('input'); quantity.id = quantityLabel.htmlFor; quantity.type = 'number'; quantity.min = '1'; quantity.step = '1'; quantity.value = '1'; quantity.dataset.bomQuantity = ''; quantity.style.minWidth = '0';
            quantityGroup.append(quantityLabel, quantity);
            const remove = document.createElement('button'); remove.type = 'button'; remove.className = 'primary-btn outline-btn'; remove.style.padding = '8px 12px'; remove.style.fontSize = '14px'; remove.style.alignSelf = 'center'; remove.textContent = '行を削除'; remove.setAttribute('aria-label', '部材' + number + 'の入力行を削除');
            remove.onclick = () => { if (!busy) row.remove(); };
            controls.append(quantityGroup, remove);
            const descriptionGroup = document.createElement('details'), descriptionLabel = document.createElement('summary'); descriptionLabel.textContent = '説明（任意）';
            const description = document.createElement('textarea'); description.id = 'master-bom-description-' + number; description.rows = 2; description.dataset.bomDescription = ''; description.setAttribute('aria-label', '部材' + number + 'の説明');
            descriptionGroup.append(descriptionLabel, description);
            row.append(legend, component.group, controls, descriptionGroup); list.append(row);
        };
        add.onclick = () => { if (!busy) append(); }; append(); fields.append(add);
        const error = document.createElement('p'); error.setAttribute('role','alert'); error.style.color = 'var(--danger, #c62828)'; fields.append(error);
        form.onsubmit = async event => {
            event.preventDefault(); if (busy) return; error.textContent = '';
            const components = [...list.querySelectorAll('[data-bom-row]')].map(row => ({ item:row.querySelector('[data-bom-item]').value,
                quantity:Number(row.querySelector('[data-bom-quantity]').value), description:row.querySelector('[data-bom-description]').value.trim() }));
            if (!parents.includes(parent.select.value) || !components.length || components.some(part => !parts.includes(part.item) || !Number.isSafeInteger(part.quantity) || part.quantity <= 0)) {
                error.textContent = '製造対象の品名、各部材と1以上の整数の必要数量を指定してください。'; return;
            }
            if (new Set(components.map(part => part.item)).size !== components.length) { error.textContent = '同じ部材が重複しています。1行にまとめてください。'; return; }
            busy = true;
            const disabled = [...modal.querySelectorAll('button,input,select,textarea')].map(element => [element, element.disabled]);
            disabled.forEach(([element]) => { element.disabled = true; }); setLoading(true,'BOMを保存中...');
            try {
                const result = await fetchAPI('addBomMaster', { product:parent.select.value, components });
                if (result.status !== 'success') throw new Error(result.message || 'BOMを保存できませんでした。');
                if (useBomKey) qaFormBomRequest_ = null;
                showToast('BOMを登録しました'); modal.classList.remove('active');
                await openMasterEditor('M_BOM', document.getElementById('settings-title').textContent);
            } catch (failure) {
                error.textContent = failure.message; showToast('保存失敗: ' + failure.message, 'error');
            } finally {
                busy = false; disabled.forEach(([element, value]) => { element.disabled = value; }); setLoading(false);
            }
        };
    }

    // マスタ編集用スキャナー起動
    window.triggerMasterScanner = function (btn) {
        const input = btn.previousElementSibling;
        const originalOnScanSuccess = window.onScanSuccess;

        // 一時的なスキャン成功時処理
        window.onScanSuccess = function (decodedText) {
            input.value = decodedText;
            stopScanner();
            showToast('バーコードを読み取りました', 'success');
            // 元の処理に戻す
            window.onScanSuccess = originalOnScanSuccess;
        };

        startScanner();
    };

    /**
     * トースト通知を表示する
     */
    function setButtonBusy_(button, busy, label = '保存中…') {
        if (!button) return;
        if (busy) {
            if (button.dataset.feedbackHtml !== undefined) return;
            button.dataset.feedbackHtml = button.innerHTML;
            button.dataset.feedbackDisabled = String(button.disabled);
            button.disabled = true;
            button.setAttribute('aria-busy', 'true');
            button.classList.add('feedback-busy');
            button.innerHTML = '<ion-icon name="sync-outline" class="spinning" aria-hidden="true"></ion-icon><span></span>';
            button.querySelector('span').textContent = label;
        } else if (button.dataset.feedbackHtml !== undefined) {
            button.innerHTML = button.dataset.feedbackHtml;
            button.disabled = button.dataset.feedbackDisabled === 'true';
            button.removeAttribute('aria-busy');
            button.classList.remove('feedback-busy');
            delete button.dataset.feedbackHtml;
            delete button.dataset.feedbackDisabled;
        }
    }

    function showToast(message, type = 'success') {
        const container = document.getElementById('toast-container');
        if (!container) return;
        const persistent = type === 'error' || type === 'warning';
        // 短い成功・案内通知は積み重ねず、最新の結果を表示する。
        if (!persistent) container.querySelectorAll('.toast:not(.toast-persistent)').forEach(node => node.remove());
        const toast = document.createElement('div');
        toast.className = 'toast ' + (['success','error','warning','info'].includes(type) ? type : 'info') + (persistent ? ' toast-persistent' : '');
        toast.setAttribute('role', persistent ? 'alert' : 'status');
        const icon = document.createElement('ion-icon');
        icon.setAttribute('name', type === 'success' ? 'checkmark-circle-outline' : type === 'info' ? 'information-circle-outline' : 'alert-circle-outline');
        icon.setAttribute('aria-hidden', 'true');
        const text = document.createElement('span');
        text.textContent = String(message);
        toast.append(icon, text);
        if (persistent) {
            const close = document.createElement('button');
            close.type = 'button'; close.className = 'toast-close'; close.textContent = '×';
            close.setAttribute('aria-label', '通知を閉じる');
            close.onclick = () => toast.remove();
            toast.appendChild(close);
        }
        container.appendChild(toast);
        if (!persistent) setTimeout(() => toast.remove(), 3000);
    }

    /**
     * グローバルローダーの表示/非表示
     */
    function setLoading(isLoading, message = '処理中...') {
        const loader = document.getElementById('global-loader');
        const text = document.getElementById('loader-text');
        if (!loader || !text) return;

        if (isLoading) {
            text.textContent = message;
            loader.classList.add('active');
        } else {
            loader.classList.remove('active');
        }
    }

    /**
     * 特定の取引レコードまでスクロールし、ハイライト表示する
     */
    window.scrollToTransaction = (type, id) => {
        // 通常一覧の表示期間外にある最近更新された履歴は、既存検索で参照する。
        const idKey = { purchase: '仕入ID', expense: '経費ID', manufacturing: '製造ID', sales: '販売ID' }[type];
        const rows = lastHistoryData.history?.[historySheets[type]] || [];
        if (idKey && !rows.some(row => String(row[idKey]) === String(id))) {
            const modal = document.getElementById('history-search-modal');
            if (modal) {
                document.getElementById('history-search-target').value = type;
                document.getElementById('history-search-keyword').value = id;
                document.getElementById('history-search-from').value = '';
                document.getElementById('history-search-to').value = '';
                for (const key of ['partner', 'amount-min', 'amount-max', 'year', 'month']) {
                    const input = document.getElementById('history-search-' + key);
                    if (input) input.value = '';
                }
                updateHistorySearchExtra_();
                modal.classList.add('active');
                executeHistorySearch(String(id));
                return;
            }
        }
        // 1. タブの切り替え
        const navItem = document.querySelector(`.nav-item[data-target="${type}"]`);
        if (navItem) navItem.click();

        // 2. カードの特定とスクロール
        // 履歴カードの描画完了を少し待つ
        setTimeout(() => {
            const container = document.getElementById('content-area');
            const idBadges = document.querySelectorAll('.history-id');
            let targetCard = null;
            for (const badge of idBadges) {
                if (badge.textContent.trim() === id) {
                    targetCard = badge.closest('.history-card');
                    break;
                }
            }

            if (targetCard && container) {
                // スムーズスクロール
                targetCard.scrollIntoView({ behavior: 'smooth', block: 'center' });
                // ハイライト効果
                targetCard.classList.add('highlight-flash');
                setTimeout(() => targetCard.classList.remove('highlight-flash'), 3000);
            } else {
                console.warn(`Target card with ID ${id} not found.`);
            }
        }, 300); // 描画時間を考慮して少し長めに待機
    };

    /**
     * 在庫一覧からカテゴリに応じた取引画面へ遷移し、対象品目を選択する (提案11改)
     */
    /**
     * 在庫一覧からカテゴリに応じた取引画面へ遷移し、対象品目を選択する (提案11改)
     */
    window.navigateToTransactionForm = (itemName, category) => {
        const cleanCategory = (category || "").toString().trim();

        // カテゴリが「商品」または「単体商品」の場合は選択モーダルを表示 (提案18/25 B案・提案49)
        if (cleanCategory === '商品' || cleanCategory === '単体商品') {
            showActionSelectionModal(itemName, cleanCategory);
            return;
        }

        // それ以外は従来通り直接遷移
        let targetTab = 'purchase';
        let inputId = 'buy-item';

        if (cleanCategory === 'パーツ2') {
            targetTab = 'manufacturing';
            inputId = 'make-item';
        } else if (cleanCategory === '経費') {
            targetTab = 'expense';
            inputId = 'exp-item';
        } else if (cleanCategory === 'パーツ') {
            targetTab = 'purchase';
            inputId = 'buy-item';
        }

        executeNavigation(targetTab, inputId, itemName);
    };

    /**
     * 実際の遷移処理を実行する
     */
    function executeNavigation(targetTab, inputId, itemName) {
        // 1. タブを切り替える
        const navItem = document.querySelector(`.nav-item[data-target="${targetTab}"]`);
        if (navItem) navItem.click();

        // 2. 品目を選択する
        const input = document.getElementById(inputId);
        if (input) {
            input.value = itemName;

            // 履歴から詳細データを自動セット (Proposal 36)
            autoPopulateFromHistory(targetTab, itemName);

            input.dispatchEvent(new Event('change'));
            input.dispatchEvent(new Event('input')); // datalist用
        }

        // 3. 入力フォームまでスクロールして強調
        setTimeout(() => {
            const form = document.querySelector(`#tab-${targetTab} .card`);
            if (form) {
                form.scrollIntoView({ behavior: 'smooth', block: 'start' });
                form.style.transition = 'box-shadow 0.5s';
                form.style.boxShadow = '0 0 20px var(--primary-color)';
                setTimeout(() => form.style.boxShadow = '', 1500);
            }
        }, 100);
    }

    /**
     * 遷移先選択モーダルを表示する (提案18/25 B案)
     */
    function showActionSelectionModal(itemName, category = '商品') {
        let overlay = document.getElementById('action-selection-overlay');
        if (!overlay) {
            overlay = document.createElement('div');
            overlay.id = 'action-selection-overlay';
            overlay.className = 'action-selection-overlay';
            overlay.innerHTML = `
                <div class="action-selection-card">
                    <div class="action-selection-title">取引の登録</div>
                    <div class="action-selection-item-name" id="action-selection-item-name"></div>
                    <div class="action-btn-group">
                        <button class="action-select-btn manufacturing" id="action-btn-primary">
                            <ion-icon name="hammer-outline"></ion-icon>製造登録へ
                        </button>
                        <button class="action-select-btn sales" id="action-btn-sales">
                            <ion-icon name="cart-outline"></ion-icon>販売登録へ
                        </button>
                        <button class="action-select-btn cancel" id="action-btn-cancel">キャンセル</button>
                    </div>
                </div>
            `;
            document.body.appendChild(overlay);
        }

        const nameEl = document.getElementById('action-selection-item-name');
        if (nameEl) nameEl.textContent = itemName;

        const primaryBtn = document.getElementById('action-btn-primary');
        const salesBtn = document.getElementById('action-btn-sales');
        
        // 提案49: カテゴリに応じたボタン表示の切り替え
        if (category === '単体商品') {
            primaryBtn.innerHTML = '<ion-icon name="cart-outline"></ion-icon>仕入登録へ';
            primaryBtn.className = 'action-select-btn purchase';
        } else {
            primaryBtn.innerHTML = '<ion-icon name="hammer-outline"></ion-icon>製造登録へ';
            primaryBtn.className = 'action-select-btn manufacturing';
        }

        const close = () => overlay.classList.remove('active');

        primaryBtn.onclick = () => {
            close();
            if (category === '単体商品') {
                executeNavigation('purchase', 'buy-item', itemName);
            } else {
                executeNavigation('manufacturing', 'make-item', itemName);
            }
        };
        salesBtn.onclick = () => {
            close();
            executeNavigation('sales', 'sale-item', itemName);
        };
        document.getElementById('action-btn-cancel').onclick = close;
        overlay.onclick = (e) => { if (e.target === overlay) close(); };

        setTimeout(() => overlay.classList.add('active'), 10);
    }

    /**
     * 製造開始画面でのBOM在庫チェック (提案対応)
     */
    // PROP-075: フォームだけをメモリ上に退避。タップでは通信・業務登録をしない。
    function shortageForm_(tab) {
        return document.getElementById(tab === 'manufacturing' ? 'make-item' : 'buy-item')?.closest('.card');
    }
    function shortageSnapshot_(tab) {
        return Array.from(shortageForm_(tab)?.querySelectorAll('input[id],select[id],textarea[id]') || [])
            .filter(el => !el.id.endsWith('-choice') && el.type !== 'file')
            .map(el => ({ id: el.id, value: el.value, checked: el.checked,
                mode: el.dataset.quantityMode, custom: el.dataset.quantityCustomValue }));
    }
    function shortageRestore_(tab, fields) {
        // 値をすべて戻してからイベントを発火し、数量と品名の途中状態で判定しない。
        for (const field of fields) {
            const el = document.getElementById(field.id);
            if (!el) continue;
            if (el.tagName === 'SELECT' && field.value && !Array.from(el.options).some(option => option.value === field.value)) el.add(new Option(field.value, field.value));
            el.value = field.value;
            if (el.type === 'checkbox' || el.type === 'radio') el.checked = field.checked;
            for (const [key, value] of [['quantityMode', field.mode], ['quantityCustomValue', field.custom]]) {
                if (value === undefined) delete el.dataset[key]; else el.dataset[key] = value;
            }
            syncQuantityChoice_(el);
        }
        for (const field of fields) {
            const el = document.getElementById(field.id);
            if (!el || el.id.includes('quantity')) continue;
            el.dispatchEvent(new Event('input'));
            el.dispatchEvent(new Event('change'));
        }
        if (tab === 'manufacturing') updateBOMCheck(document.getElementById('make-item').value, document.getElementById('make-quantity').value);
    }
    function shortageBusy_() {
        return ['make-submit', 'buy-submit'].some(id => document.getElementById(id)?.disabled);
    }
    function shortageNotices_() {
        document.querySelectorAll('.shortage-return').forEach(el => el.remove());
        const frame = shortageTrail_.at(-1);
        if (!frame) return;
        for (const tab of ['manufacturing', 'purchase']) {
            const card = shortageForm_(tab);
            if (!card) continue;
            const box = document.createElement('div'); box.className = 'shortage-return';
            const text = document.createElement('span'); text.textContent = '元の製造入力を保持中：' + frame.item;
            const button = document.createElement('button'); button.type = 'button'; button.textContent = '元の製造に戻る';
            button.addEventListener('click', () => {
                if (shortageBusy_()) return showToast('登録処理が終わってから戻ってください。', 'error');
                if (!confirm('補充画面を閉じ、元の製造入力に戻ります。未登録の補充入力は残りません。戻りますか？')) return;
                shortageTrail_.pop();
                if (frame.target !== 'manufacturing') shortageRestore_(frame.target, frame.destination);
                shortageRestore_('manufacturing', frame.source);
                document.querySelector('.nav-item[data-target="manufacturing"]')?.click();
                shortageNotices_();
                shortageForm_('manufacturing')?.scrollIntoView({ block: 'start' });
            });
            box.append(text, button); card.prepend(box);
        }
    }
    let qaFormBomRequest_ = null;
    let qaFormBomRender_ = 0;

    async function fetchQaFormBom_(name) {
        const response = await fetchAPI('getQaManufacturingFormBom', { name });
        if (response.status !== 'success') throw new Error(response.message || 'BOMを取得できません。');
        return response.data;
    }

    function loadQaFormBom_(name) {
        if (qaFormBomRequest_?.name !== name) {
            const request = { name };
            request.result = fetchQaFormBom_(name).catch(error => {
                if (qaFormBomRequest_ === request) qaFormBomRequest_ = null;
                throw error;
            });
            qaFormBomRequest_ = request;
        }
        return qaFormBomRequest_.result;
    }

    async function openShortage_(componentName) {
        if (shortageBusy_()) return showToast('登録処理が終わってから操作してください。', 'error');
        const item = document.getElementById('make-item').value;
        const qty = Number(document.getElementById('make-quantity').value);
        const useIds = true /* QA_MANUFACTURING_BOM_IDS */;
        const selectedFormIsCurrent = () => document.getElementById('make-item').value === item &&
            Number(document.getElementById('make-quantity').value) === qty && !shortageBusy_();
        let bomRows;
        try {
            bomRows = useIds ? (await loadQaFormBom_(item)).rows :
                (currentMasters['M_BOM'] || []).filter(row => row['品名'] === item);
        } catch (error) {
            showToast(error.message, 'error');
            return;
        }
        if (useIds && !selectedFormIsCurrent()) return;
        const bom = bomRows.find(row => row['部品'] === componentName);
        const stock = readQaFormStock_(componentName, bom?.['部材商品ID']).row;
        if (bom && !stock) {
            updateBOMCheck(item, String(qty));
            return showToast('部材の商品IDで在庫を確認できません。', 'error');
        }
        const missing = Number(bom?.['数量']) * qty - (Number(stock?.['現在庫数']) || 0);
        if (!bom || !Number.isFinite(missing) || missing <= 0) {
            updateBOMCheck(item, String(qty));
            return showToast('不足状況が変わりました。表示を確認してください。');
        }
        const partId = useIds && bom['部材商品ID'];
        const product = (currentMasters['M_商品'] || []).find(row => partId ? row['商品ID'] === partId : row['品名'] === componentName);
        const category = String(product?.['カテゴリ'] || '').trim();
        const target = ['商品', 'パーツ2'].includes(category) ? 'manufacturing' : ['パーツ', '単体商品'].includes(category) ? 'purchase' : null;
        if (!target) return showToast('この部材の補充先を判定できません。商品マスタを確認してください。', 'error');
        if (target === 'manufacturing') {
            if (useIds) {
                try {
                    await fetchQaFormBom_(componentName);
                } catch (error) {
                    return showToast(error.message, 'error');
                }
                if (!selectedFormIsCurrent()) return;
            } else if (!(currentMasters['M_BOM'] || []).some(row => row['品名'] === componentName)) {
                return showToast('この部材のBOMが未設定です。商品マスタ・BOMを確認してください。', 'error');
            }
        }
        const quantity = Math.ceil(missing);
        if (!Number.isSafeInteger(quantity) || quantity < 1) return showToast('不足数量を確認してください。', 'error');
        const destination = shortageSnapshot_(target);
        if (target !== 'manufacturing' && destination.some(field => /^(buy-item|buy-note|buy-vendor|buy-price|buy-payment|buy-quantity)$/.test(field.id) && field.value && field.value !== '0')) {
            if (!confirm('仕入画面の入力を一時退避して補充入力を開きます。元の製造に戻ると仕入画面の元の入力も復元します。続けますか？')) return;
        }
        shortageTrail_.push({ item, target, source: shortageSnapshot_('manufacturing'), destination });
        // 仕入先・価格など、別商品の入力を補充登録へ流用しない。
        if (target === 'purchase') {
            shortageForm_(target).querySelectorAll('input,select,textarea').forEach(el => {
                if (el.type === 'date' || el.type === 'button' || el.type === 'file') return;
                if (el.type === 'radio' || el.type === 'checkbox') return;
                el.value = ''; if (el.dataset.quantitySelect) syncQuantityChoice_(el, true);
            });
        } else {
            document.getElementById('make-note').value = '';
        }
        // 履歴自動補完は使用せず、確実に不足部材と不足数だけを引き継ぐ。
        const id = target === 'manufacturing' ? 'make-item' : 'buy-item';
        document.querySelector('.nav-item[data-target="' + target + '"]')?.click();
        const itemInput = document.getElementById(id);
        if (itemInput?.tagName === 'SELECT' && !Array.from(itemInput.options).some(option => option.value === componentName)) itemInput.add(new Option(componentName, componentName));
        setElementValue(id, componentName);
        setElementValue(target === 'manufacturing' ? 'make-quantity' : 'buy-quantity', String(quantity));
        shortageNotices_(); shortageForm_(target)?.scrollIntoView({ block: 'start' });
    }

    function appendQaManufacturingBomComparison_(parent, name) {
        const area = document.createElement('div');
        const button = document.createElement('button');
        const status = document.createElement('p');
        button.type = 'button';
        button.textContent = 'QA BOM照合';
        status.setAttribute('role', 'status');
        button.addEventListener('click', async () => {
            if (button.disabled) return;
            button.disabled = true;
            status.textContent = 'BOM照合中…';
            try {
                const response = await fetchAPI('getQaManufacturingBomComparison', { name });
                if (response.status !== 'success') throw new Error('BOM照合に失敗しました。');
                const data = response.data;
                status.textContent = (data.matches ? '品名参照と商品ID参照は一致' : '品名参照と商品ID参照に要確認') +
                    '（品名 ' + data.nameRows + '行、ID ' + data.idRows + '行、旧形式 ' + data.fallbackRows + '行）' +
                    '。BOM全体のID組み合わせ重複 ' + data.duplicatePairs + '組、ID記入不備 ' + data.incompleteRows + '行。' +
                    (data.warning ? ' 選択品のID照合または数量に不備があります。' : '');
            } catch (_) {
                status.textContent = 'BOM照合に失敗しました。画面を確認して再試行してください。';
            } finally {
                button.disabled = false;
            }
        });
        area.append(button, status);
        parent.appendChild(area);
    }

    async function updateBOMCheck(itemName, targetQtyStr) {
        const container = document.getElementById('bom-check-container');
        const resultList = document.getElementById('bom-check-result');
        if (!container || !resultList) return;

        const useIds = true /* QA_MANUFACTURING_BOM_IDS */;
        const renderToken = ++qaFormBomRender_;
        const targetQty = parseFloat(targetQtyStr);
        if (!itemName || !Number.isFinite(targetQty) || targetQty <= 0) {
            if (useIds && !itemName) qaFormBomRequest_ = null;
            container.style.display = 'none';
            resultList.innerHTML = '';
            return;
        }

        const compareInQa = false /* QA_BOM_COMPARISON */;
        let bomData;
        if (useIds) {
            container.style.display = 'block';
            resultList.textContent = 'BOMを確認中…';
            try {
                bomData = (await loadQaFormBom_(itemName)).rows;
            } catch (error) {
                if (renderToken === qaFormBomRender_) {
                    resultList.textContent = error.message;
                    const retry = document.createElement('button');
                    retry.type = 'button';
                    retry.textContent = 'BOMを再読み込み';
                    retry.addEventListener('click', () => updateBOMCheck(itemName, targetQtyStr));
                    resultList.appendChild(retry);
                    if (compareInQa) appendQaManufacturingBomComparison_(resultList, itemName);
                }
                return;
            }
            if (renderToken !== qaFormBomRender_) return;
        } else {
            bomData = (currentMasters['M_BOM'] || []).filter(b => b['品名'] === itemName);
        }
        if (bomData.length === 0) {
            container.style.display = compareInQa ? 'block' : 'none';
            resultList.innerHTML = '';
            if (compareInQa) appendQaManufacturingBomComparison_(resultList, itemName);
            return;
        }

        container.style.display = 'block';
        resultList.innerHTML = '';
        let allOk = true, unmatchedStock = false;

        bomData.forEach(bom => {
            const componentName = bom['部品'];
            const neededPerOne = parseFloat(bom['数量']) || 0;
            const totalNeeded = neededPerOne * targetQty;

            // 現在庫の取得 (T_在庫集計)
            const stockItem = readQaFormStock_(componentName, bom['部材商品ID']).row;
            if (!stockItem) {
                allOk = false;
                unmatchedStock = true;
                const warning = document.createElement('div');
                warning.className = 'bom-item-status';
                warning.textContent = componentName + '：商品IDで在庫を確認できません。';
                resultList.appendChild(warning);
                return;
            }
            const currentStock = Number(stockItem['現在庫数']);

            const isOk = currentStock >= totalNeeded;
            if (!isOk) allOk = false;

            const itemDiv = document.createElement('div');
            itemDiv.className = 'bom-item-status';
            itemDiv.innerHTML = `
                <span class="bom-item-name">${escapeHtml(componentName)}</span>
                <span class="bom-item-qty ${isOk ? 'ok' : 'ng'}">
                    ${totalNeeded} / 在庫:${currentStock}
                </span>
            `;
            if (!isOk) {
                const name = itemDiv.querySelector('.bom-item-name');
                const button = document.createElement('button');
                button.type = 'button'; button.className = 'bom-shortage-link';
                button.textContent = componentName + ' ›';
                button.setAttribute('aria-label', componentName + 'の不足を補充する');
                button.addEventListener('click', () => openShortage_(componentName));
                name.replaceWith(button);
            }
            resultList.appendChild(itemDiv);
        });

        const summary = document.createElement('div');
        summary.className = `bom-status-summary ${allOk ? 'ok' : 'ng'}`;
        summary.innerHTML = allOk ?
            '<ion-icon name="checkmark-circle" style="vertical-align: middle; margin-right: 4px;"></ion-icon> 在庫はすべて足りています' :
            '<ion-icon name="warning-outline" style="vertical-align: middle; margin-right: 4px;"></ion-icon> 不足部材名をタップして補充できます';
        if (unmatchedStock) summary.textContent = '在庫を照合できない部材があります。商品IDを確認してください。';
        resultList.appendChild(summary);
        if (compareInQa) appendQaManufacturingBomComparison_(resultList, itemName);
    }

    function fxMoneyUnits_(value, decimals) {
      const text = String(value ?? '').trim();
      const pattern = decimals === 2 ? /^\d+(?:\.\d{1,2})?$/ : /^\d+$/;
      if (!pattern.test(text)) throw new Error(decimals === 2 ? 'USDは小数第2位まで入力してください。' : '円金額は0以上の整数で入力してください。');
      const units = Math.round(Number(text) * (decimals === 2 ? 100 : 1));
      if (!Number.isSafeInteger(units) || units > 1000000000) throw new Error('金額が入力可能な範囲を超えています。');
      return units;
    }

    function calculateFxAmounts_(group) {
      if (!group || !Array.isArray(group.lines) || group.lines.length < 1 || group.lines.length > 20) throw new Error('明細は1〜20件で入力してください。');
      const usdTotal = fxMoneyUnits_(group.usdTotal, 2);
      const yenTotal = fxMoneyUnits_(group.yenTotal, 0);
      if (usdTotal <= 0 || yenTotal <= 0) throw new Error('決済総額は0より大きい金額を入力してください。');
      const cents = group.lines.map(line => fxMoneyUnits_(line.usd, 2));
      if (cents.some(value => value <= 0)) throw new Error('商品合計USDは0より大きい金額を入力してください。');
      const sum = cents.reduce((a, b) => a + b, 0);
      if (sum !== usdTotal) throw new Error('商品合計USDと決済総額USDが一致しません。差額（決済−商品）：' + ((usdTotal - sum) / 100).toFixed(2) + ' USD');
      const products = cents.map(value => value * yenTotal);
      if (products.some(value => !Number.isSafeInteger(value))) throw new Error('計算可能な金額の範囲を超えています。');
      const automatic = products.map(value => (value - value % usdTotal) / usdTotal);
      const order = products.map((value, index) => ({ index, remainder: value % usdTotal }))
        .sort((a, b) => b.remainder - a.remainder || a.index - b.index);
      const remaining = yenTotal - automatic.reduce((a, b) => a + b, 0);
      for (let i = 0; i < remaining; i++) automatic[order[i].index]++;
      const prices = group.lines.map((line, index) => line.yen === '' || line.yen === undefined || line.yen === null ? automatic[index] : fxMoneyUnits_(line.yen, 0));
      if (prices.reduce((a, b) => a + b, 0) !== yenTotal) throw new Error('商品合計円と決済総額円が一致しません。円の修正額を確認してください。');
      return { usdTotal, yenTotal, cents, automatic, prices };
    }


    // PROP-062: 通常の円登録・買い物カゴとは独立した外貨決済画面
    function setupForeignPurchase() {
        const modal = document.getElementById('fx-purchase-modal');
        if (!modal) return;
        const el = id => document.getElementById('fx-' + id);
        const storageKey = 'inventory_fx_draft_v1_' + GAS_URL.split('/').slice(-2, -1)[0];
        const blank = () => ({ date: new Date().toLocaleDateString('sv-SE'), vendor: 'AliExpress', payment: 'Revolut', usdTotal: '', yenTotal: '', lines: [] });
        let state = { group: blank(), locked: false, done: false, results: [] };
        let previewSignature = '';
        let busy = false;
        let opener = null;
        try {
            const saved = JSON.parse(localStorage.getItem(storageKey) || 'null');
            if (saved && Array.isArray(saved.group?.lines) && saved.group.lines.length <= 20) state = saved;
        } catch (_) { /* 保存が使えない場合は、送信前の保存でエラーとして案内する */ }
        const persist = () => localStorage.setItem(storageKey, JSON.stringify(state));
        const optionsFrom = id => Array.from(document.getElementById(id)?.options || [])
            .filter(option => option.value).map(option => option.value);
        const selectField = (name, title, value, options) => `<label>${title}<select data-field="${name}"><option value="">選択してください</option>${options.map(option => `<option value="${escapeHtml(option)}" ${option === value ? 'selected' : ''}>${escapeHtml(option)}</option>`).join('')}</select></label>`;
        const inputField = (name, title, value, attributes = '') => `<label>${title}<input data-field="${name}" type="text" value="${escapeHtml(value ?? '')}" ${attributes}></label>`;
        const invalidatePreview = () => {
            previewSignature = '';
            el('preview').hidden = true;
            if (!state.locked) el('confirm').textContent = '登録内容を確認する';
        };
        function showResults(message = '') {
            el('results').textContent = message;
            (state.results || []).forEach((result, index) => {
                const item = document.createElement('div');
                const label = { completed: '登録済み', pending: '要確認（処理結果未確定）', review: '要確認', waiting: '未処理' }[result.state] || '要確認';
                item.textContent = `${index + 1}. ${state.group.lines[index]?.item || ''}：${label}${result.id ? ' (' + result.id + ')' : ''}`;
                el('results').appendChild(item);
            });
        }
        function updateControls() {
            el('inputs').disabled = state.locked || busy;
            el('confirm').disabled = state.done || busy;
            el('new').disabled = busy || (state.locked && !state.done);
            el('close').disabled = busy;
            if (state.locked) el('confirm').textContent = state.done ? '登録完了' : '同じ決済の結果を確認する';
            el('new').textContent = state.done ? '次の決済を入力' : '入力を破棄して新しい決済を入力';
        }
        function updateCalculation() {
            try {
                const auto = calculateFxAmounts_({ ...state.group, lines: state.group.lines.map(line => ({ ...line, yen: '' })) });
                el('rate').textContent = formatFxRate_(auto);
                el('lines').querySelectorAll('.fx-line').forEach((card, index) => {
                    const line = state.group.lines[index];
                    const yen = line.yen === '' ? auto.automatic[index] : fxMoneyUnits_(line.yen, 0);
                    const unit = Number(line.quantity) > 0 ? (yen / Number(line.quantity)).toFixed(2) : '—';
                    card.querySelector('.fx-line-total').textContent = `円換算合計：${yen.toLocaleString()}円 ／ 単価：${unit}円`;
                });
                const amounts = calculateFxAmounts_(state.group);
                el('check').textContent = `USD合計 ${(amounts.usdTotal / 100).toFixed(2)} ／ 円合計 ${amounts.yenTotal.toLocaleString()}円：決済額と一致（円未満は自動調整）`;
            } catch (error) {
                el('check').textContent = error.message;
                el('rate').textContent = '';
                el('lines').querySelectorAll('.fx-line-total').forEach(item => { item.textContent = '合計が一致すると円換算額を表示します'; });
            }
        }
        function renderLines() {
            const expenseOptions = stock => expenseItemNames_(currentMasters, stock)
                .map(name => '<option value="' + escapeHtml(name) + '"></option>').join('');
            const expenseLists = '<datalist id="fx-exp-names">' + expenseOptions(false) + '</datalist>' +
                '<datalist id="fx-stock-names">' + expenseOptions(true) + '</datalist>';
            el('lines').innerHTML = expenseLists + state.group.lines.map((line, index) => {
                const purchase = line.type === 'purchase';
                return `<section class="fx-line" data-index="${index}">
                    <h3 class="fx-section-title">商品${index + 1}</h3>
                    <div class="fx-grid">
                        ${selectField('type', '登録先', line.type, ['purchase', 'expense']).replace('>purchase<', '>仕入<').replace('>expense<', '>経費<')}
                        ${selectField('status', 'ステータス', line.status, optionsFrom(purchase ? 'buy-status-entry' : 'exp-status-entry'))}
                        ${inputField('item', '品名', line.item, 'list="' + (purchase ? 'fx-item-list' : line.isStock ? 'fx-stock-names' : 'fx-exp-names') + '" maxlength="200"')}
                        ${inputField('quantity', '数量', line.quantity, 'inputmode="numeric"')}
                        ${inputField('usd', '商品合計（USD）', line.usd, 'inputmode="decimal"')}
                        ${inputField('yen', '円合計の修正（空欄は自動計算）', line.yen, 'inputmode="numeric"')}
                        ${purchase ? selectField('category', '区分', line.category, optionsFrom('buy-category')) : inputField('account', '仕訳', line.account, 'list="expense-category-list" maxlength="200"')}
                    </div>
                    ${purchase ? '' : `<div class="fx-check-row"><label><input data-field="isStock" type="checkbox" ${line.isStock ? 'checked' : ''}>在庫管理対象</label><label><input data-field="receipt" type="checkbox" ${line.receipt ? 'checked' : ''}>レシートあり</label></div>`}
                    <label>備考<textarea data-field="note" maxlength="2000">${escapeHtml(line.note || '')}</textarea></label>
                    <div class="fx-line-total"></div>
                    <button type="button" class="primary-btn secondary-btn fx-remove" data-remove="${index}">明細を削除</button>
                </section>`;
            }).join('');
            el('add').disabled = state.group.lines.length >= 20;
            updateCalculation();
            updateControls();
        }
        function addLine() {
            if (state.locked || state.group.lines.length >= 20) return;
            const defaults = optionsFrom('buy-status-entry');
            state.group.lines.push({ type: 'purchase', item: '', quantity: '', usd: '', yen: '', status: defaults[0] || '',
                category: document.getElementById('buy-category')?.value || '', account: '', isStock: 0, receipt: 0, note: '' });
            invalidatePreview();
            renderLines();
        }
        function readCommon() {
            for (const [field, id] of [['date', 'date'], ['vendor', 'vendor'], ['payment', 'payment'], ['usdTotal', 'usd-total'], ['yenTotal', 'yen-total']]) state.group[field] = el(id).value.trim();
        }
        function validateGroup() {
            readCommon();
            const amounts = calculateFxAmounts_(state.group);
            if (!/^\d{4}-\d{2}-\d{2}$/.test(state.group.date) || !state.group.vendor || !state.group.payment) throw new Error('購入日・購入先・支払方法を入力してください。');
            state.group.lines.forEach((line, index) => {
                if (!Number.isSafeInteger(Number(line.quantity)) || Number(line.quantity) < 1) throw new Error(`商品${index + 1}の数量は1以上の整数で入力してください。`);
                const data = { ...line, date: state.group.date, vendor: state.group.vendor, payment: state.group.payment, quantity: Number(line.quantity), price: amounts.prices[index] };
                const error = validateData(line.type === 'purchase' ? 'T_仕入' : 'T_経費', data);
                if (error) throw new Error(`商品${index + 1}：${error}`);
            });
            return amounts;
        }
        async function submit() {
            if (busy || state.done) return;
            const previouslyLocked = state.locked;
            try {
                if (!state.locked) {
                    const amounts = validateGroup();
                    const signature = JSON.stringify(state.group);
                    if (previewSignature !== signature) {
                        el('preview').innerHTML = '<h3 class="fx-section-title">登録内容の確認</h3>' + state.group.lines.map((line, index) => `<p>${index + 1}. ${escapeHtml(line.item)} ／ ${line.type === 'purchase' ? '仕入' : '経費'} ／ ${escapeHtml(line.status)} ／ ${line.quantity}個 ／ ${amounts.prices[index].toLocaleString()}円</p>`).join('') + `<p>合計：${amounts.yenTotal.toLocaleString()}円</p>`;
                        el('preview').hidden = false;
                        el('confirm').textContent = 'この内容でまとめて登録';
                        previewSignature = signature;
                        return;
                    }
                    if (!confirmNewExpenseProducts_(state.group.lines.filter(line => line.type === 'expense'))) return;
                    if (!state.group.id) state.group.id = Array.from(crypto.getRandomValues(new Uint8Array(16)), value => value.toString(16).padStart(2, '0')).join('');
                    state.locked = true;
                }
                // 保存失敗時は送信しない。通信切断後も同じ番号・同じ内容で結果を確認する。
                try { persist(); } catch (_) { state.locked = previouslyLocked; throw new Error('入力内容を端末に保存できないため登録を中止しました。ブラウザの保存設定を確認してください。'); }
                busy = true;
                updateControls();
                setButtonBusy_(el('confirm'), true, '登録中…');
                showResults('決済番号：' + state.group.id + '　登録結果を確認中…');
                const response = await fetchAPI('registerForeignPurchase', { group: state.group });
                if (response.status === 'rejected') {
                    if (response.safeToEdit) { state.locked = false; delete state.group.id; invalidatePreview(); }
                    showResults(response.message);
                } else if (response.status === 'success' || response.status === 'review') {
                    state.done = response.status === 'success';
                    state.results = response.results;
                    showResults(state.done ? 'すべて登録しました。' : '要確認の明細があります。仕入・経費の履歴と備考の決済番号を照合してください。登録済み明細は再送しません。');
                    if(state.done)showToast(state.group.lines.length+'件を登録しました');
                } else throw new Error(response.message || '登録結果を取得できませんでした。');
                try { persist(); } catch (_) { /* 送信前の決済番号・内容は保存済み */ }
                if (state.done || response.status === 'review') {
                    try { await initSystem(); } catch (_) { showToast('履歴の更新に失敗しました。同期ボタンで再取得してください。', 'error'); }
                }
            } catch (error) {
                showResults(error.message + (state.locked ? '　同じ決済の結果を確認してください。新しい番号で登録し直さないでください。' : ''));
            } finally {
                busy = false;
                setButtonBusy_(el('confirm'), false);
                updateControls();
            }
        }
        document.querySelectorAll('.fx-open-btn').forEach(button => button.addEventListener('click', () => {
            opener = button;
            for (const [field, id] of [['date', 'date'], ['vendor', 'vendor'], ['payment', 'payment'], ['usdTotal', 'usd-total'], ['yenTotal', 'yen-total']]) el(id).value = state.group[field] || '';
            const names = [...(currentMasters['M_商品'] || []), ...(currentMasters['M_経費品名'] || [])].map(row => row['品名']).filter(Boolean);
            el('item-list').innerHTML = [...new Set(names)].map(name => `<option value="${escapeHtml(name)}"></option>`).join('');
            if (!state.group.lines.length && !state.locked) addLine();
            renderLines();
            showResults(state.done ? '登録済みの決済です。' : (state.locked ? '送信済みの決済です。同じ決済の結果を確認できます。' : ''));
            modal.classList.add('active');
            el('close').focus();
        }));
        el('close').onclick = () => { if (!busy) { modal.classList.remove('active'); opener?.focus(); } };
        el('add').onclick = () => { addLine(); try { persist(); } catch (_) {} };
        el('lines').addEventListener('click', event => {
            const button = event.target.closest('[data-remove]');
            if (!button || state.locked) return;
            state.group.lines.splice(Number(button.dataset.remove), 1);
            invalidatePreview(); renderLines(); try { persist(); } catch (_) {}
        });
        el('inputs').addEventListener('input', event => {
            if (state.locked) return;
            const card = event.target.closest('[data-index]');
            if (card && event.target.dataset.field) {
                const line = state.group.lines[Number(card.dataset.index)];
                line[event.target.dataset.field] = event.target.type === 'checkbox' ? (event.target.checked ? 1 : 0) : event.target.value;
                if (event.target.dataset.field === 'isStock') {
                    card.querySelector('[data-field="item"]').setAttribute('list', line.isStock ? 'fx-stock-names' : 'fx-exp-names');
                }
                if (event.target.dataset.field === 'type') {
                    line.status = optionsFrom(line.type === 'purchase' ? 'buy-status-entry' : 'exp-status-entry')[0] || '';
                    renderLines();
                }
            } else readCommon();
            invalidatePreview(); updateCalculation(); showResults(); try { persist(); } catch (_) {}
        });
        el('confirm').onclick = submit;
        el('new').onclick = () => {
            if (busy || (state.locked && !state.done) || !confirm(state.done ? '次の決済を入力しますか？' : '入力内容を破棄しますか？')) return;
            try { localStorage.removeItem(storageKey); } catch (_) { showResults('保存済み入力を削除できません。'); return; }
            state = { group: blank(), locked: false, done: false, results: [] };
            invalidatePreview();
            for (const [field, id] of [['date', 'date'], ['vendor', 'vendor'], ['payment', 'payment'], ['usdTotal', 'usd-total'], ['yenTotal', 'yen-total']]) el(id).value = state.group[field];
            addLine(); showResults();
        };
    }
    setupForeignPurchase();

    // --- Registration Basket Logic (Proposal 38) ---

    /**
     * 現在の入力内容を買い物カゴに追加
     */
    window.addItemToBasket = function (type) {
        if (qaBasketSubmission) {
            showToast('送信済みの一括登録結果を先に確認してください。', 'error');
            return;
        }
        const prefix = type === 'purchase' ? 'buy' : 'exp';
        const data = {};

        // 共通・個別項目の取得
        if (type === 'purchase') {
            data.date = document.getElementById('purchase-date').value;
            data.status = document.getElementById('buy-status-entry').value;
            data.vendor = document.getElementById('buy-vendor').value;
            data.item = document.getElementById('buy-item').value.trim();
            data.price = parseFloat(document.getElementById('buy-price').value) || 0;
            data.quantity = parseFloat(document.getElementById('buy-quantity').value) || 0;
            data.payment = document.getElementById('buy-payment').value;
            data.category = document.getElementById('buy-category').value;
            data.note = document.getElementById('buy-note').value;
        } else {
            data.date = document.getElementById('expense-date').value;
            data.status = document.getElementById('exp-status-entry').value;
            data.account = document.getElementById('exp-account').value;
            data.vendor = document.getElementById('exp-vendor').value;
            data.item = document.getElementById('exp-item').value.trim();
            data.price = parseFloat(document.getElementById('exp-price').value) || 0;
            data.quantity = parseFloat(document.getElementById('exp-quantity').value) || 0;
            data.payment = document.getElementById('exp-payment').value;
            data.receipt = document.getElementById('exp-receipt').checked ? 1 : 0;
            data.isStock = document.getElementById('exp-is-stock').checked ? 1 : 0;
            data.note = document.getElementById('exp-note').value;
        }

        // 基本バリデーション
        if (!data.item || data.price <= 0 || data.quantity <= 0) {
            alert("品名、価格、数量を正しく入力してください。");
            return;
        }

        // カゴに追加
        window.registrationBasket.push({ type, data });

        // 入力欄のクリア（共通項目以外）
        document.getElementById(`${prefix}-item`).value = "";
        document.getElementById(`${prefix}-price`).value = "";
        document.getElementById(`${prefix}-quantity`).value = "";
        document.getElementById(`${prefix}-note`).value = "";
        resetEntryItemDisplays_(document.getElementById(`${prefix}-item`).closest('.card'));

        renderBasket();

        // フィードバック
        const btn = document.getElementById(`${prefix}-add-basket`);
        if (btn) {
            const originalText = btn.innerHTML;
            btn.innerHTML = '<ion-icon name="checkmark-done-outline"></ion-icon> 追加しました';
            setTimeout(() => { btn.innerHTML = originalText; }, 1500);
        }
    };

    /**
     * 買い物カゴの内容をレンダリング
     */
    function renderBasket() {
        const sections = ['purchase', 'expense'];
        const basket = window.registrationBasket;
        const total = basket.reduce((sum, item) => sum + item.data.price, 0);

        sections.forEach(tab => {
            const container = document.getElementById(`basket-section-${tab}`);
            const list = document.getElementById(`basket-list-${tab}`);
            const totalEl = document.getElementById(`basket-total-${tab}`);
            if (!container || !list || !totalEl) return;

            if (basket.length === 0) {
                container.classList.remove('active');
                return;
            }

            container.classList.add('active');
            totalEl.textContent = `¥${total.toLocaleString()}`;

            list.innerHTML = basket.map((item, index) => `
                <div class="basket-item">
                    <div class="basket-item-info">
                        <div class="basket-item-name">
                            <span class="basket-badge ${item.type}">${item.type === 'purchase' ? '仕入' : '経費'}</span>
                            ${item.data.item}
                        </div>
                        <div class="basket-item-details">
                            <span>単価: ¥${Math.round(item.data.price / item.data.quantity).toLocaleString()}</span>
                            <span>数量: ${item.data.quantity}</span>
                        </div>
                    </div>
                    <div class="basket-item-price">¥${item.data.price.toLocaleString()}</div>
                    <div class="basket-item-remove" onclick="removeFromBasket(${index})">
                        <ion-icon name="close-circle-outline"></ion-icon>
                    </div>
                </div>
            `).join('');
        });
    }

    /**
     * カゴからアイテムを削除
     */
    window.removeFromBasket = function (index) {
        if (qaBasketSubmission) {
            showToast('送信済みの一括登録結果を先に確認してください。', 'error');
            return;
        }
        window.registrationBasket.splice(index, 1);
        renderBasket();
    };

    /**
     * カゴを空にする
     */
    window.clearBasket = function () {
        if (qaBasketSubmission) {
            showToast('送信済みの一括登録結果を先に確認してください。', 'error');
            return;
        }
        if (!confirm("リストの内容をすべて破棄しますか？")) return;
        window.registrationBasket = [];
        renderBasket();
    };

    /**
     * 一括登録を実行
     */
    let qaBasketSubmission = null;
    window.submitBulkRegistration = async function () {
        if (window.registrationBasket.length === 0 || window.bulkRegistrationBusy) return;

        const signature = JSON.stringify(window.registrationBasket);
        if (qaBasketSubmission && qaBasketSubmission.signature !== signature) {
            showToast('送信済みの一括登録結果を先に確認してください。', 'error');
            return;
        }
        const total = window.registrationBasket.reduce((sum, item) => sum + item.data.price, 0);
        if (!confirm(`${window.registrationBasket.length}件の明細（合計 ¥${total.toLocaleString()}）を一括登録しますか？`)) return;

        if (!qaBasketSubmission && !confirmNewExpenseProducts_(
            window.registrationBasket.filter(tx => tx.type === 'expense').map(tx => tx.data))) return;
        window.bulkRegistrationBusy = true;
        const submitButtons = [...document.querySelectorAll('.bulk-submit-btn')];
        const count = window.registrationBasket.length;
        const includesExpense = window.registrationBasket.some(item => item.type === 'expense');
        submitButtons.forEach(button=>setButtonBusy_(button,true,'登録中…'));
        try {
            if (!qaBasketSubmission) {
                const id = Array.from(crypto.getRandomValues(new Uint8Array(16)), byte => byte.toString(16).padStart(2,'0')).join('');
                qaBasketSubmission = {signature,id};
            }
            const result = await fetchAPI('registerBulk', {
                requestId: qaBasketSubmission.id,
                transactions: JSON.parse(signature),
                scope: 'all'
            });

            if (result.safeToEdit || result.status === 'success') qaBasketSubmission = null;
            if (result.status === 'success') {
                showToast(count+'件を登録しました');
                window.registrationBasket = [];
                renderBasket();

                // 履歴・在庫データの更新フローを既存処理(handleSubmission)と同期
                if (result.historyData && result.historyData.rawData) {
                    // 生データをマージ
                    lastRawData = Object.assign({}, lastRawData, result.historyData.rawData);
                    // データを加工・再集計
                    const processed = processClientData(lastRawData);
                    lastHistoryData = processed;
                    // 各履歴画面を描画
                    renderAllHistory(processed);
                    // 在庫一覧UIを更新
                    refreshInventoryUI();
                    saveHistoryToCache(lastRawData);
                }

                // 新規マスタ追加があった場合
                if (result.masterAdded) {
                    initSystem();
                }

                // フォームをリセット（共通項目も含む）
                const buyVendor = document.getElementById('buy-vendor');
                if (buyVendor) buyVendor.value = "";
                const expVendor = document.getElementById('exp-vendor');
                if (expVendor) expVendor.value = "";
                for (const vendor of [buyVendor, expVendor]) syncEntryClearButtons_(vendor?.closest('.card'));
                if (includesExpense) {
                    const receipt = document.getElementById('exp-receipt');
                    if (receipt) receipt.checked = false;
                }

            } else {
                showToast("登録エラー: " + result.message, 'error');
            }
        } catch (e) {
            console.error(e);
            showToast("通信エラー: " + e.toString(), 'error');
        } finally {
            window.bulkRegistrationBusy = false;
            submitButtons.forEach(button=>setButtonBusy_(button,false));
            renderBasket();
        }
    };

    // イベントリスナーの設定
    const buyAddBtn = document.getElementById('buy-add-basket');
    if (buyAddBtn) buyAddBtn.onclick = () => window.addItemToBasket('purchase');

    const expAddBtn = document.getElementById('exp-add-basket');
    if (expAddBtn) expAddBtn.onclick = () => window.addItemToBasket('expense');

    document.querySelectorAll('.bulk-submit-btn').forEach(btn => {
        btn.onclick = window.submitBulkRegistration;
    });
    document.querySelectorAll('.bulk-clear-btn').forEach(btn => {
        btn.onclick = window.clearBasket;
    });

    /**
     * ---- スクロール位置に応じたトップへ戻るボタンの制御 (提案42) ----
     */
    const contentArea = document.getElementById('content-area');
    const scrollBtn = document.getElementById('scroll-to-top-btn');

    if (contentArea && scrollBtn) {
        contentArea.addEventListener('scroll', () => {
            if (contentArea.scrollTop > 300) {
                scrollBtn.classList.add('visible');
            } else {
                scrollBtn.classList.remove('visible');
            }
        });

        scrollBtn.addEventListener('click', () => {
            contentArea.scrollTo({
                top: 0,
                behavior: 'smooth'
            });
        });
    }

    function historyDay_(date) {
        const jst = new Date(date.getTime() + 9 * 60 * 60 * 1000);
        return jst.getUTCFullYear() + '/' + String(jst.getUTCMonth() + 1).padStart(2, '0') + '/' + String(jst.getUTCDate()).padStart(2, '0');
    }

    function historyDateInfo_(type, row) {
        const specs = {
            purchase: [['仕入', ['仕入日']], ['入庫', ['入庫日']]],
            expense: [['注文', ['注文日']], ['完了', ['完了日']]],
            manufacturing: [['開始', ['製造開始日']], ['完了', ['製造完了日']]],
            sales: [['開始', ['販売開始日', '取引開始日']], ['完了', ['取引完了日', '完了日']]]
        };
        const dates = (specs[type] || []).map(([label, keys]) => {
            for (const key of keys) {
                const date = parseRecentActivityDate_(row[key]);
                if (date) return { label, value: historyDay_(date) };
            }
            return { label, value: '' };
        });
        return { dates, searchDay: dates[1]?.value || dates[0]?.value || '' };
    }

    function purchaseCorrectionNotice_(response, id) {
        const inputIssue = ['INVALID_INPUT', 'NO_CHANGE', 'OUT_OF_RANGE', 'STALE_PREVIEW'].includes(response?.code);
        const expected = response?.status === 'rejected' && response?.code && response.code !== 'INFO_UNAVAILABLE' && response?.unchanged === true;
        const title = expected ? (inputIssue ? '訂正内容を確認してください。' : 'この仕入は訂正できません。') : '仕入情報を取得できませんでした。';
        const message = expected ? response.message : '画面を開き直してください。';
        return title + '\n' + message + '\n仕入ID：' + id + '\nこの操作ではデータを変更していません。';
    }

    function renderPurchaseCorrection_() {
        const state = purchaseCorrectionState;
        const el = key => document.getElementById('purchase-correction-' + key);
        if (!el('modal')) return;
        const locked = state.busy || Boolean(state.pending) || Boolean(state.done) || !state.record;
        for (const key of ['quantity', 'price', 'reason', 'preview']) el(key).disabled = locked;
        el('save').hidden = !state.preview && !state.pending;
        el('save').disabled = state.busy || Boolean(state.done);
        el('save').textContent = state.pending ? '送信済みの訂正結果を確認' : 'この内容で訂正する';
        el('resume').hidden = !state.pending && !state.storageError;
    }

    function closePurchaseCorrection_() {
        purchaseCorrectionState.sequence++;
        document.getElementById('purchase-correction-modal')?.classList.remove('active');
    }

    async function openPurchaseCorrection_(id) {
        const state = purchaseCorrectionState;
        if (state.busy) return;
        const el = key => document.getElementById('purchase-correction-' + key);
        const sequence = ++state.sequence;
        state.id = state.pending?.id || id; state.record = null; state.preview = null; state.done = false;
        el('modal').classList.add('active'); el('close').focus();
        el('current').textContent = '仕入ID：' + state.id;
        el('message').textContent = ''; el('preview-content').hidden = true;
        for (const key of ['quantity', 'price', 'reason']) el(key).value = '';
        if (state.pending) {
            for (const key of ['quantity', 'price', 'reason']) el(key).value = state.pending[key];
            el('message').textContent = '送信済みの訂正を確認してください。訂正番号：' + state.pending.requestId;
            renderPurchaseCorrection_(); return;
        }
        if (state.storageError) {
            el('message').textContent = '保存された訂正情報を読み出せません。新しい訂正を送らず、仕入・入庫と在庫を確認してください。';
            renderPurchaseCorrection_(); return;
        }
        state.busy = true; el('message').textContent = '入庫ロットが未使用か確認中...'; renderPurchaseCorrection_();
        try {
            const response = await fetchAPI('getPurchaseCorrectionContext', { id: state.id });
            if (sequence !== state.sequence) return;
            if (response.status !== 'success') {
                el('message').textContent = purchaseCorrectionNotice_(response, state.id); return;
            }
            state.record = response.data.record;
            el('quantity').value = response.data.quantity; el('price').value = response.data.price;
            el('current').textContent = '仕入ID：' + state.id + ' ／ ' + state.record['品名'] + ' ／ 入庫ID：' + response.data.lotId;
            el('message').textContent = '';
        } catch (_) { if (sequence === state.sequence) el('message').textContent = purchaseCorrectionNotice_(null, state.id); }
        finally { state.busy = false; renderPurchaseCorrection_(); }
    }

    async function previewPurchaseCorrection_() {
        const state = purchaseCorrectionState;
        if (state.busy || state.pending || !state.record || state.done) return;
        const el = key => document.getElementById('purchase-correction-' + key);
        const correction = { id: state.id, quantity: el('quantity').value, price: el('price').value, reason: el('reason').value };
        const sequence = ++state.sequence;
        state.preview = null; state.busy = true; el('preview-content').hidden = true; el('message').textContent = '訂正内容と未使用状態を確認中...'; renderPurchaseCorrection_();
        try {
            const response = await fetchAPI('previewPurchaseCorrection', { correction });
            if (sequence !== state.sequence) return;
            if (response.status !== 'success') {
                el('message').textContent = purchaseCorrectionNotice_(response, state.id);
                if (response.status === 'rejected' && !['INVALID_INPUT', 'NO_CHANGE', 'OUT_OF_RANGE', 'STALE_PREVIEW'].includes(response.code)) state.record = null;
                return;
            }
            state.preview = response.data;
            const preview = state.preview;
            const diff = preview.after.quantity - preview.before.quantity;
            const lines = [ '対象ロット：' + preview.lotId,
                '数量・対象ロットの在庫：' + preview.before.quantity + ' → ' + preview.after.quantity + '（差分 ' + (diff > 0 ? '+' : '') + diff + '）',
                'この品名の現在庫合計：' + Number(preview.stockBefore).toLocaleString('ja-JP', { maximumFractionDigits: 10 }) + ' → ' + Number(preview.stockAfter).toLocaleString('ja-JP', { maximumFractionDigits: 10 }),
                '仕入総額：' + historyMoney_(preview.before.price) + ' → ' + historyMoney_(preview.after.price),
                '単価：' + historyMoney_(preview.before.unit) + ' → ' + historyMoney_(preview.after.unit),
                '理由：' + (preview.reason || '未記入') ];
            el('preview-content').innerHTML = '<ul>' + lines.map(line => '<li>' + escapeHtml(line) + '</li>').join('') + '</ul><p>訂正前後の値を備考へ追記します。元の備考と入庫IDは維持します。</p>';
            el('preview-content').hidden = false; el('message').textContent = '';
        } catch (_) { if (sequence === state.sequence) el('message').textContent = purchaseCorrectionNotice_(null, state.id); }
        finally { state.busy = false; renderPurchaseCorrection_(); }
    }

    async function savePurchaseCorrection_() {
        const state = purchaseCorrectionState;
        if (state.busy || state.done || (!state.pending && !state.preview)) return;
        const el = key => document.getElementById('purchase-correction-' + key);
        if (!state.pending) {
            const preview = state.preview;
            const pending = { requestId: Array.from(crypto.getRandomValues(new Uint8Array(16)), byte => byte.toString(16).padStart(2, '0')).join(''),
                id: state.id, quantity: String(preview.after.quantity), price: String(preview.after.price), reason: preview.reason, token: preview.token };
            try { localStorage.setItem('inventory_purchase_correction_pending', JSON.stringify(pending)); }
            catch (_) { el('message').textContent = '送信内容を端末に保存できないため訂正していません。'; return; }
            state.pending = pending;
        }
        state.busy = true; el('message').textContent = '訂正結果を確認中...'; renderPurchaseCorrection_();
        setButtonBusy_(el('save'),true,'保存中…');
        const sequence = ++state.sequence;
        try {
            const response = await fetchAPI('correctPurchase', { correction: state.pending });
            if (response.status === 'success' || (response.status === 'rejected' && response.safeToEdit === true)) {
                try { localStorage.removeItem('inventory_purchase_correction_pending'); } catch (_) { /* 同じ番号での再確認は再更新しない */ }
                state.pending = null; state.preview = null; el('preview-content').hidden = true;
                if (response.status === 'success') {
                    state.done = true; el('message').textContent = '数量・仕入総額と在庫を訂正しました。';
                    showToast('仕入内容を訂正しました');
                    document.getElementById('transaction-detail-modal')?.classList.remove('active');
                    try {
                        if (!Array.isArray(response.inventorySummary)) throw Error('在庫集計がありません。');
                        lastRawData['T_在庫集計'] = response.inventorySummary;
                        saveHistoryToCache(lastRawData);
                        syncShippingInventory_(response.inventorySummary);
                        const data = await initSystem('purchase', { skipMasters: true });
                        if (!data?.historyData) throw Error('仕入履歴がありません。');
                        if (document.getElementById('history-search-modal')?.classList.contains('active')) await executeHistorySearch();
                    } catch (_) { el('message').textContent = '訂正は完了しました。画面の再取得に失敗したため、再読み込みしてください。'; }
                } else {
                    el('message').textContent = purchaseCorrectionNotice_(response, state.id);
                    if (response.status === 'rejected' && !['INVALID_INPUT', 'NO_CHANGE', 'OUT_OF_RANGE', 'STALE_PREVIEW'].includes(response.code)) state.record = null;
                }
            } else if (sequence === state.sequence) {
                const message = response.status === 'review' ? response.message : '訂正結果を確認できませんでした。新しい番号で訂正せず、同じ番号の結果を確認してください。';
                el('message').textContent = message + '\n仕入ID：' + state.id + '\n訂正番号：' + state.pending.requestId;
            }
        } catch (_) {
            el('message').textContent = '通信が途切れました。新しい番号で訂正せず「送信済みの訂正結果を確認」を押してください。訂正番号：' + state.pending.requestId;
        } finally { state.busy = false; setButtonBusy_(el('save'),false); renderPurchaseCorrection_(); }
    }

    function setupPurchaseCorrection_() {
        const el = key => document.getElementById('purchase-correction-' + key);
        if (!el('modal')) return;
        try {
            const saved = localStorage.getItem('inventory_purchase_correction_pending');
            if (saved) {
                const pending = JSON.parse(saved);
                if (!/^[a-f0-9]{32}$/.test(pending?.requestId || '') || !/^P[0-9]+$/.test(pending?.id || '') || typeof pending.token !== 'string' || typeof pending.reason !== 'string') throw Error('invalid');
                purchaseCorrectionState.pending = pending;
            }
        } catch (_) { purchaseCorrectionState.storageError = true; }
        for (const key of ['quantity', 'price', 'reason']) el(key).addEventListener('input', () => {
            if (purchaseCorrectionState.busy || purchaseCorrectionState.pending) return;
            purchaseCorrectionState.preview = null; el('preview-content').hidden = true; el('message').textContent = ''; renderPurchaseCorrection_();
        });
        el('preview').addEventListener('click', previewPurchaseCorrection_);
        el('save').addEventListener('click', savePurchaseCorrection_);
        el('close').addEventListener('click', closePurchaseCorrection_);
        el('resume').addEventListener('click', () => openPurchaseCorrection_(purchaseCorrectionState.pending?.id || ''));
        el('modal').addEventListener('click', event => { if (event.target === el('modal')) closePurchaseCorrection_(); });
        renderPurchaseCorrection_();
    }

    function renderShippingChange_() {
        const state = shippingChangeState;
        const el = key => document.getElementById('shipping-change-' + key);
        if (!el('method')) return;
        el('method').disabled = el('fee').disabled = state.busy || Boolean(state.pending) || Boolean(state.done) || !state.record;
        el('preview').disabled = state.busy || Boolean(state.pending) || Boolean(state.done) || !state.record;
        el('save').hidden = !state.preview && !state.pending;
        el('save').disabled = state.busy || Boolean(state.done);
        el('save').textContent = state.pending ? '送信済みの変更結果を確認' : 'この内容で変更する';
        el('resume').hidden = !state.pending && !state.storageError;
    }

    function closeShippingChange_() {
        shippingChangeState.sequence++;
        document.getElementById('shipping-change-modal')?.classList.remove('active');
    }

    async function openShippingChange_(id) {
        const state = shippingChangeState;
        if (state.busy) return;
        const el = key => document.getElementById('shipping-change-' + key);
        state.id = state.pending?.id || id;
        state.record = null; state.preview = null; state.done = false;
        const sequence = ++state.sequence;
        el('modal').classList.add('active');
        el('preview-content').hidden = true;
        el('method').replaceChildren(); el('fee').value = '';
        el('current').textContent = '販売ID：' + state.id;
        el('message').textContent = '';
        el('close').focus();
        if (state.pending) {
            if (state.pending.shipping.trim()) el('method').appendChild(new Option(state.pending.shipping, state.pending.shipping));
            el('fee').value = state.pending.fee;
            el('message').textContent = '送信済みの変更を確認してください。変更番号：' + state.pending.requestId;
            renderShippingChange_(); return;
        }
        if (state.storageError) {
            el('message').textContent = '保存された変更情報を読み出せません。新しい変更を送らず、販売と在庫の状態を確認してください。';
            renderShippingChange_(); return;
        }
        state.busy = true; el('message').textContent = '現在の販売情報を確認中...'; renderShippingChange_();
        try {
            const response = await fetchAPI('getShippingChangeOptions', { id: state.id });
            if (sequence !== state.sequence) return;
            if (response.status !== 'success') throw Error(response.message || '販売情報を取得できませんでした。');
            state.record = response.data.record; state.options = response.data.options;
            const old = state.record['発送方法'] || '';
            const names = [...new Set([old, ...state.options.map(option => option.shipping)].filter(name => typeof name === 'string' && name.trim()))];
            el('method').replaceChildren(...names.map(name => new Option(name, name)));
            el('method').value = old; el('fee').value = state.record['送料'] ?? 0;
            el('fee').dataset.feeAuto = el('fee').value; el('fee').dataset.feeManual = 'false';
            el('current').textContent = '販売ID：' + state.id + ' ／ 現在：' + (old || '未指定') + ' ／ 送料：' + historyMoney_(state.record['送料']);
            el('message').textContent = '';
        } catch (error) {
            if (sequence === state.sequence) el('message').textContent = error.message;
        } finally { state.busy = false; renderShippingChange_(); }
    }

    async function previewShippingChange_() {
        const state = shippingChangeState;
        if (state.busy || state.pending || !state.record || state.done) return;
        const el = key => document.getElementById('shipping-change-' + key);
        if (!el('method').value.trim()) { el('message').textContent = '発送方法を選択してください。'; return; }
        const sequence = ++state.sequence;
        state.busy = true; state.preview = null;
        el('preview-content').hidden = true; el('message').textContent = '在庫と変更内容を確認中...'; renderShippingChange_();
        try {
            const response = await fetchAPI('previewShippingChange', { id: state.id, shipping: el('method').value, fee: el('fee').value });
            if (sequence !== state.sequence) return;
            if (response.status !== 'success') throw Error(response.message || '変更内容を確認できませんでした。');
            state.preview = response.data;
            const preview = state.preview;
            const lines = [ '発送方法：' + (preview.oldShipping || '未指定') + ' → ' + (preview.shipping || '未指定'),
                '送料：' + historyMoney_(preview.oldFee) + ' → ' + historyMoney_(preview.fee) ];
            for (const [label, entries] of [['返却', preview.returns], ['引当', preview.consumes]]) {
                for (const entry of entries) lines.push(label + '：' + entry.name + ' × ' + entry.quantity + '個（元ロット：' + entry.lot + '）');
            }
            if (!preview.returns.length && !preview.consumes.length) lines.push('発送資材の在庫増減はありません。');
            el('preview-content').innerHTML = '<ul>' + lines.map(line => '<li>' + escapeHtml(line) + '</li>').join('') + '</ul><p>販売商品自体の引当と帳簿は変更しません。</p>';
            el('preview-content').hidden = false; el('message').textContent = '';
        } catch (error) { if (sequence === state.sequence) el('message').textContent = error.message; }
        finally { state.busy = false; renderShippingChange_(); }
    }

    function syncShippingInventory_(raw) {
        if (!Array.isArray(raw) || !Array.isArray(raw[0])) throw Error('最新の在庫集計を取得できませんでした。');
        const previous = currentMasters['T_在庫集計'] || [];
        const products = currentMasters['M_商品'] || [];
        currentMasters['T_在庫集計'] = convertRawToObjects(raw).map(row => {
            const id = row['商品ID'];
            const original = isQaStockProductId_(id) ? uniqueQaStockMatch_(previous, '商品ID', id) : undefined;
            return qaStockWithProductInfo_({ ...original, ...row }, products);
        });
        saveMastersToCache(currentMasters);
        // 保存中に棚卸へ移動していても、入力中のカードを作り直さない。
        if (!isStocktakeMode) applyStockFilters();
        if (document.querySelector('.nav-item.active')?.getAttribute('data-target') === 'ledger') renderLedger();
        else renderInventoryAlerts();
    }

    async function saveShippingChange_() {
        const state = shippingChangeState;
        if (state.busy || state.done || (!state.preview && !state.pending)) return;
        const el = key => document.getElementById('shipping-change-' + key);
        if (!state.pending) {
            const preview = state.preview;
            const requestId = Array.from(crypto.getRandomValues(new Uint8Array(16)), byte => byte.toString(16).padStart(2, '0')).join('');
            const pending = { requestId, id: state.id, shipping: preview.shipping, fee: String(preview.fee), token: preview.token };
            try { localStorage.setItem('inventory_shipping_change_pending', JSON.stringify(pending)); }
            catch (_) { el('message').textContent = '送信情報を端末に保存できないため、変更していません。'; return; }
            state.pending = pending;
        }
        state.busy = true; el('message').textContent = '変更結果を確認中...'; renderShippingChange_();
        setButtonBusy_(el('save'),true,'保存中…');
        const sequence = ++state.sequence;
        try {
            const response = await fetchAPI('changeShipping', { change: state.pending });
            if (response.status === 'success' || (response.status === 'rejected' && response.safeToEdit === true)) {
                try { localStorage.removeItem('inventory_shipping_change_pending'); } catch (_) { /* 同じ番号なら再確認しても再更新しない */ }
                state.pending = null; state.preview = null;
                if (response.status === 'success') {
                    state.done = true;
                    el('message').textContent = '発送方法と送料を変更しました。';
                    showToast('発送方法と送料を変更しました');
                    try {
                        const data = await initSystem('sales', { skipMasters: true });
                        syncShippingInventory_(data?.historyData?.rawData?.['T_在庫集計']);
                    }
                    catch (_) { el('message').textContent = '変更は完了しました。履歴の再取得に失敗したため、画面を再読み込みしてください。'; }
                } else el('message').textContent = response.message;
                el('preview-content').hidden = true;
            } else if (sequence === state.sequence) {
                el('message').textContent = (response.message || '結果が要確認です。') + ' 変更番号：' + state.pending.requestId;
            }
        } catch (_) {
            el('message').textContent = '通信が途切れました。新しい変更を送らず「送信済みの変更結果を確認」を押してください。変更番号：' + state.pending.requestId;
        } finally { state.busy = false; setButtonBusy_(el('save'),false); renderShippingChange_(); }
    }

    function setupShippingChange_() {
        const el = key => document.getElementById('shipping-change-' + key);
        if (!el('modal')) return;
        try {
            const saved = localStorage.getItem('inventory_shipping_change_pending');
            if (saved) {
                const pending = JSON.parse(saved);
                if (!/^[a-f0-9]{32}$/.test(pending?.requestId || '') || !/^S[0-9]+$/.test(pending?.id || '') || typeof pending.shipping !== 'string' || typeof pending.token !== 'string') throw Error('invalid');
                shippingChangeState.pending = pending;
            }
        } catch (_) { shippingChangeState.storageError = true; }
        const invalidate = () => {
            if (shippingChangeState.busy || shippingChangeState.pending) return;
            shippingChangeState.preview = null; el('preview-content').hidden = true; el('message').textContent = ''; renderShippingChange_();
        };
        el('method').addEventListener('change', () => {
            const state = shippingChangeState;
            if (!state.record || state.pending || state.busy) return;
            const option = state.options.find(option => option.shipping === el('method').value);
            const field = el('fee');
            const candidate = String(el('method').value === (state.record['発送方法'] || '') ? (state.record['送料'] ?? '') : (option?.fee ?? ''));
            const manual = field.value !== '' && (field.dataset.feeManual === 'true' || field.value !== field.dataset.feeAuto);
            if (manual && field.value === candidate) { field.dataset.feeManual = 'true'; invalidate(); return; }
            if (!manual || field.value === candidate || confirm('送料が手入力されています。選択した発送方法の送料候補' + (candidate === '' ? '（未設定）' : '（' + candidate + '円）') + 'へ置き換えますか？\nキャンセルすると入力した送料を維持します。')) {
                field.value = candidate; field.dataset.feeAuto = candidate; field.dataset.feeManual = 'false';
            }
            invalidate();
        });
        el('fee').addEventListener('input', () => { el('fee').dataset.feeManual = 'true'; invalidate(); });
        el('preview').addEventListener('click', previewShippingChange_);
        el('save').addEventListener('click', saveShippingChange_);
        el('close').addEventListener('click', closeShippingChange_);
        el('resume').addEventListener('click', () => openShippingChange_(shippingChangeState.pending?.id || ''));
        el('modal').addEventListener('click', event => { if (event.target === el('modal')) closeShippingChange_(); });
        renderShippingChange_();
    }

    function updateVersionDisplay_(backendVersion) {
        const el = document.getElementById('app-version');
        if (!el) return;
        el.textContent = '画面 ' + APP_VERSION + ' ／ GAS ' + (backendVersion || '未確認');
        el.title = backendVersion && backendVersion !== APP_VERSION ? '画面とGASのバージョンが異なります。反映状況を確認してください。' : '';
    }

    function formatFxRate_(amounts) {
        // 整数の円・セントから表示を作り、1.005等の浮動小数点の丸め誤差を避ける。
        const numerator = BigInt(amounts.yenTotal) * 10000n;
        const denominator = BigInt(amounts.usdTotal);
        const rounded = (2n * numerator + denominator) / (2n * denominator);
        const rate = String(rounded / 100n) + '.' + String(rounded % 100n).padStart(2, '0');
        return '参考レート：1 USD ≈ ' + rate + '円（表示のみ四捨五入）';
    }

    function mfRequestId_() {
        return 'MF-' + crypto.randomUUID();
    }

    function mfClientState_(row) {
        if (!row['工程別数量']) return null;
        try {
            const s = JSON.parse(row['工程別数量']);
            if (s.v !== 1 || !s.counts || Object.values(s.counts).some(n => !Number.isSafeInteger(n) || n < 0) ||
                Object.values(s.counts).reduce((a,b) => a+b,0) !== Number(row['数量'])) throw Error();
            return s;
        } catch (_) { return { invalid:true }; }
    }

    function mfStartDay_(value) {
        if (!value) return '';
        const plain = String(value).match(/^(\d{4})[-/](\d{2})[-/](\d{2})$/);
        if (plain) return plain.slice(1).join('-');
        const time = new Date(value).getTime();
        return Number.isFinite(time) ? new Date(time + 9*60*60*1000).toISOString().slice(0,10) : '';
    }

    function mfCard_(row) {
        const card = document.createElement('div');
        card.className = 'history-card glass-card mf-card';
        const s = mfClientState_(row), id = String(row['製造ID']);
        const pending = Boolean(row['処理中情報']) || !s.started;
        const stages = ['製造開始','製造中','テスト中','梱包中'];
        const groups = stages.filter(k=>s.counts?.[k]>0), counts=Object.entries(s.counts||{}).filter(([,n])=>n>0);
        const completedUnit=s.counts?.['完了']?(s.finances?.completed||0)/100/s.counts['完了']:null;
        const mixedPrice=groups.length&&completedUnit!==null&&Math.round(completedUnit*100)!==Math.round(Number(row['単価'])*100);
        const itemInMaster=(currentMasters['M_商品']||[]).find(item=>item['品名']===row['品名']);
        const imageUrl=safeHttpsUrl(itemInMaster?.['画像URL']);
        const thumbHtml=imageUrl?'<div class="product-thumb-container" style="width:30px; height:30px; margin-right:8px; border-radius:4px;"><img src="'+escapeHtml(productThumbnailUrl_(imageUrl))+'" data-full-image-url="'+escapeHtml(imageUrl)+'" loading="lazy" alt=""></div>':'';
        const dateFields=[['開始','製造開始日'],['着手','製造着手日'],['テスト','テスト開始日'],['梱包','梱包開始日'],['完了','製造完了日']];
        card.innerHTML = '<div class="history-card-header"><div class="header-left"><span class="history-id">'+escapeHtml(id)+'</span></div><div class="header-right">'+
            (!s.invalid&&!pending ? (groups.length?'<button type="button" class="add-material-btn mf-add" title="部材を追加消費する"><ion-icon name="add-circle-outline"></ion-icon><span>部材追加</span></button>':'')+
                '<button type="button" class="update-mini-btn mf-save" title="変更を保存" aria-label="変更を保存"><ion-icon name="save-outline"></ion-icon><span>保存</span></button>':'')+'</div></div>'+
            '<div class="history-product-info">'+thumbHtml+'<span style="flex:1; min-width:0;"><button type="button" class="history-detail-link">'+escapeHtml(row['品名'])+'</button> 数量:'+escapeHtml(String(row['数量']))+
            ' '+(mixedPrice?'予定単価':'単価')+':'+escapeHtml(row['単価']||0)+'</span></div>'+
            (s.invalid?'<p role="alert">工程別数量が不正です。製造IDを添えて報告してください。</p>':
                (counts.length>1?'<div class="mf-counts">'+counts.map(([k,n])=>'<span>'+escapeHtml(k)+' '+n+'個</span>').join('')+'</div>':'')+
                (mixedPrice?'<p class="mf-cost">完成済み平均単価：'+escapeHtml(historyMoney_(completedUnit))+'</p>':'')+
                '<div class="process-dates-grid mf-dates">'+dateFields.map(([label,key])=>'<div class="date-input-mini"><label>'+label+'</label>'+(['製造着手日','テスト開始日','梱包開始日','製造完了日'].includes(key)&&!pending?'<input type="date" class="mf-date-input'+(key==='製造着手日'?' mf-start-date':'')+'" data-field="'+key+'" aria-label="'+label+'日" value="'+escapeHtml(mfStartDay_(row[key]))+'">':'<div class="static-value">'+escapeHtml(formatDate(row[key],'full'))+'</div>')+'</div>').join('')+'</div>'+
                (groups.length&&!pending?'<div class="mf-inline-controls'+(groups.length>1?' has-source':'')+'"><label'+(groups.length>1?'':' hidden')+'>対象の工程<select class="mf-card-from">'+groups.map(k=>'<option>'+k+'</option>').join('')+'</select></label><label>ステータス<select class="mf-card-to"></select></label><label>数量<input class="mf-card-quantity" type="number" min="1" step="1" inputmode="numeric"></label></div>':'<p>'+escapeHtml(row['ステータス'])+'</p>')+
                (pending?'<p>処理結果の確認が必要です。同じ操作を新しく登録しないでください。</p>':'')+
                '<button type="button" class="history-detail-link mf-recover"'+(pending?'':' hidden')+'>処理結果を確認</button>'+
                '<div class="history-note mf-inline-note"><label>備考<textarea class="note-input mf-note" rows="2" maxlength="44000"'+(pending?' disabled':'')+'>'+escapeHtml(row['備考']||'')+'</textarea></label></div>')+
            '<p class="mf-card-message" role="status"></p>';
        card.querySelector('.history-detail-link').onclick = event => openTransactionDetail_('manufacturing',id,event.currentTarget);
        if (!s.invalid) {
            card.querySelector('.mf-recover').onclick = () => mfOpen_(id,'recover');
            const add = card.querySelector('.mf-add'); if (add) add.onclick = () => mfOpen_(id,'add');
            const from=card.querySelector('.mf-card-from');
            if(from){
                const target=card.querySelector('.mf-card-to'),qty=card.querySelector('.mf-card-quantity');
                const update=()=>{
                    const all=[...stages,'完了','キャンセル'],active=currentMasters['M_ステータス']||[];
                    target.innerHTML=all.filter(k=>k===from.value||active.some(r=>r['対象機能']==='製造'&&r['ステータス名称']===k&&r['使用FLG']==1)).map(k=>'<option>'+k+'</option>').join('');
                    target.value=from.value;qty.value=s.counts[from.value];qty.max=s.counts[from.value];
                };
                from.onchange=update;update();
            }
            const save=card.querySelector('.mf-save');if(save)save.onclick=()=>mfCardSave_(card,row);
        }
        return card;
    }

    async function mfCardSave_(card,row) {
        const save=card.querySelector('.mf-save'),message=card.querySelector('.mf-card-message');
        if(save.disabled||mfUi_.busy||mfUi_.inlineBusy)return;
        setButtonBusy_(save,true,'保存中…');mfUi_.inlineBusy=true;
        let submitted=false, dateCorrectionSent=false;
        try{
            const s=mfClientState_(row),from=card.querySelector('.mf-card-from')?.value,to=card.querySelector('.mf-card-to')?.value,
                quantity=Number(card.querySelector('.mf-card-quantity')?.value),note=card.querySelector('.mf-note').value,id=String(row['製造ID']);
            const dateChanges=[...card.querySelectorAll('.mf-date-input')].filter(input=>input.value!==mfStartDay_(row[input.dataset.field]))
                .map(input=>({field:input.dataset.field,label:input.getAttribute('aria-label'),before:mfStartDay_(row[input.dataset.field]),after:input.value}));
            const dates=Object.fromEntries(dateChanges.map(change=>[change.field,change.after]));
            if(dateChanges.length&&(!from||to===from)){
                const confirmation=confirmTransaction_('T_製造','update',{item:row['品名'],mfDateOnly:true,mfDateChanges:dateChanges,note,noteChanged:note!==String(row['備考']||'')},row['ステータス'],id);
                if(!(typeof confirmation==='boolean'?confirmation:await confirmation))return;
                dateCorrectionSent=true;
                const r=await fetchAPI('updateTransaction',{id,scope:'manufacturing',updates:{manufacturingRevision:s.rev,dates:{...dates,'備考':note}}});
                if(r.status!=='success')throw Error(r.message||'保存できませんでした。');
                mfSync_(r);showToast('日付を訂正しました');return;
            }
            if(!from||to===from){
                if(note===String(row['備考']||'')){message.textContent='変更がありません。';return;}
                message.textContent='保存中...';submitted=true;
                const r=await fetchAPI('updateTransaction',{id,scope:'manufacturing',updates:{dates:{'備考':note}}});
                if(r.status!=='success')throw Error(r.message||'保存できませんでした。');mfSync_(r);showToast('変更を保存しました');return;
            }
            if(!Number.isSafeInteger(quantity)||quantity<1||quantity>s.counts[from]){message.textContent='数量は1～'+s.counts[from]+'個で指定してください。';return;}
            if(to==='キャンセル'){await mfOpen_(id,'move',{from,to,quantity,note,rev:s.rev,...(dateChanges.length?{dates}:{})});return;}
            const request={id,rev:s.rev,requestId:mfRequestId_(),kind:'move',from,to,quantity,reason:'',note,...(dateChanges.length?{dates}:{})};
            if(to==='完了'){
                message.textContent='入庫内容を確認中...';
                const r=await fetchAPI('previewManufacturing',{change:request});
                if(r.status!=='success')throw Error(r.message||'確認できませんでした。');
                mfShowReceipt_(request,r.data,row,save);message.textContent='';return;
            }
            const confirmed=confirmTransaction_('T_製造','update',{item:row['品名'],quantity,status:to,date:formatISODate(new Date()),mfStageOnly:true,mfDateChanges:dateChanges},from,id);
            if(!(typeof confirmed==='boolean'?confirmed:await confirmed))return;
            message.textContent='保存中...';submitted=true;
            const r=await fetchAPI('changeManufacturing',{change:request});
            if(r.status==='rejected'){message.textContent=mfErrorText_(r.message)+' この操作はまだ保存していません。';return;}
            mfSync_(r);
            if(r.status!=='success'){mfCardReview_(card,r.message||'処理結果を確認してください。');return;}
            showToast('変更を保存しました');
        }catch(error){
            if(dateCorrectionSent){const text=mfErrorText_(error.message);message.textContent=text+(text.includes('同期')?'':' 同期して日付を確認してください。');}
            else if(submitted)mfCardReview_(card,mfErrorText_(error.message));
            else message.textContent=mfErrorText_(error.message);
        }finally{mfUi_.inlineBusy=false;setButtonBusy_(save,false);save.disabled=!card.querySelector('.mf-recover').hidden;}
    }

    function mfErrorText_(message) {
        return String(message||'処理できませんでした。').replace(/^(?:Server Exception:\s*)?(?:Error:\s*)?/,'');
    }

    function mfCardReview_(card,message) {
        card.querySelector('.mf-card-message').textContent=mfErrorText_(message);
        card.querySelector('.mf-recover').hidden=false;
        for(const input of card.querySelectorAll('select,input,textarea,.mf-save,.mf-add'))input.disabled=true;
    }

    function mfShowReceipt_(request,preview,row,opener) {
        document.getElementById('mf-content').classList.remove('mf-add-content');
        mfUi_.context={id:request.id,item:row['品名'],state:mfClientState_(row)};
        mfUi_.request=request;mfUi_.preview=preview;mfUi_.opener=opener;
        document.getElementById('mf-title').textContent='製造完了の確認';
        const modal=document.getElementById('manufacturing-modal');modal.classList.add('active');
        document.getElementById('mf-content').innerHTML='<p></p><div id="mf-preview" aria-live="polite"></div><p id="mf-message" role="status"></p><div class="mf-card-actions"><button type="button" class="primary-btn outline-btn" id="mf-edit">戻る</button><button type="button" class="primary-btn" id="mf-submit">完了にする</button></div>';
        document.querySelector('#mf-content > p').textContent=row['品名']+' '+request.quantity+'個を完成品在庫へ入庫します。';
        document.getElementById('mf-preview').textContent=mfPreviewText_(preview);
        document.getElementById('mf-submit').onclick=mfSubmit_;document.getElementById('mf-edit').onclick=mfClose_;
        document.getElementById('mf-edit').focus();
    }

    let mfUi_ = { sequence:0, busy:false, context:null, preview:null, request:null, opener:null };

    function mfSync_(response) {
        if (response.historyData?.rawData) {
            lastRawData = Object.assign({},lastRawData,response.historyData.rawData);
            lastHistoryData = processClientData(lastRawData);
            if (typeof syncShippingInventory_ === 'function' && response.historyData.rawData['T_在庫集計']) syncShippingInventory_(response.historyData.rawData['T_在庫集計']);
            renderAllHistory(lastHistoryData);
            saveHistoryToCache(lastRawData);
            renderLedger();
        }
    }

    async function mfOpen_(id, mode='move', preset=null) {
        if (mfUi_.busy) return;
        const sequence = ++mfUi_.sequence;
        mfUi_.opener = document.activeElement;
        mfUi_.preview = null; mfUi_.request = null;
        mfUi_.preset=preset;
        document.getElementById('mf-content').classList.remove('mf-add-content');
        document.getElementById('mf-title').textContent=mode==='add'?'部材追加':mode==='return-extra'?'追加部材の取消・返却':mode==='recover'?'製造の処理結果確認':preset?.to==='キャンセル'?'製造キャンセル':'製造の変更';
        const modal = document.getElementById('manufacturing-modal');
        if (!modal) return alert('画面を最新版へ更新してください。');
        modal.classList.add('active');
        document.getElementById('mf-content').textContent = '処理状況を確認中...';
        document.getElementById('mf-close').focus();
        // 部材入力は取得済みの履歴で直ちに開く。最新の版・在庫・原価は
        // previewManufacturing と確定APIが毎回サーバーで検証する。
        if (mode === 'add') {
            const row = lastHistoryData?.history?.['T_製造']?.find(r => String(r['製造ID']) === String(id));
            const state = row && mfClientState_(row);
            if (state && !state.invalid && state.started && !row['処理中情報']) {
                mfUi_.context = {id:String(id),item:row['品名'],state,remaining:['製造開始','製造中','テスト中','梱包中'].reduce((n,k)=>n+(state.counts[k]||0),0)};
                mfUi_.mode=mode;mfRenderEditor_();return;
            }
        }
        try {
            const response = await fetchAPI('getManufacturingContext',{id});
            if (sequence !== mfUi_.sequence) return;
            if (response.status !== 'success') throw Error(response.message || '製造を確認できませんでした。');
            if(preset?.rev!==undefined&&preset.rev!==response.data.state.rev)throw Error('製造が更新されています。カードを同期してから確認し直してください。まだ保存していません。');
            mfUi_.context = response.data; mfUi_.mode = mode;
            if (mode === 'recover' || response.data.needsReview) {
                const result = await fetchAPI('resumeManufacturing',{id,execute:false});
                if (sequence !== mfUi_.sequence) return;
                if (result.status === 'success') { mfSync_(result); mfRenderRecovery_(result.message,false); }
                else if (result.status === 'pending') mfRenderRecovery_(result.message,true,result.data);
                else if (result.status === 'review') mfRenderRecovery_(mfErrorText_(result.message),false,undefined,true);
                else throw Error(result.message || '処理結果を確認できませんでした。');
            } else mfRenderEditor_();
        } catch (error) { if (sequence === mfUi_.sequence) document.getElementById('mf-content').textContent = mfErrorText_(error.message); }
    }

    function mfRenderEditor_() {
        if(mfUi_.mode==='return-extra'){mfRenderExtraReturn_();return;}
        const c = mfUi_.context, mode = mfUi_.mode, s = c.state;
        const stages = ['製造開始','製造中','テスト中','梱包中'];
        const options = stages.filter(k => s.counts[k] > 0).map(k => '<option>' + k + '</option>').join('');
        document.getElementById('mf-content').classList.toggle('mf-add-content',mode==='add');
        document.getElementById('mf-content').innerHTML = '<p>' + escapeHtml(c.id + ' ' + c.item) + '</p>' +
            (mode==='add'?'<button type="button" id="mf-return-open" class="history-detail-link mf-material-switch">追加した部材の取消・返却</button>':'')+
            '<fieldset id="mf-fields"><div class="'+(mode==='add'?'input-grid-single':'mf-form')+'">' + (mode === 'add' ?
                '<div class="input-group"><label for="mf-item">部材名</label><input id="mf-item" list="product-list" autocomplete="off" placeholder="部材名を検索・入力"></div>' :
                '<label>移動元<select id="mf-from">' + options + '</select></label><label>移動先<select id="mf-to"></select></label>') +
            (mode==='add'?'<div class="input-group"><label for="mf-quantity">数量</label>':'<label>今回移動する数量') + '<input id="mf-quantity" type="number" inputmode="decimal" min="1" step="' + (mode === 'add' ? 'any' : '1') + '" value="1">'+(mode==='add'?'</div>':'</label>')+'</div>' +
            '<div id="mf-returns"></div>'+(mode==='add'?'<div class="input-group mf-add-reason"><label for="mf-reason">理由／備考</label><input id="mf-reason" maxlength="500" placeholder="追加の理由を入力してください"></div>':'<label class="mf-label">理由・返却できない部材の説明<textarea id="mf-reason" maxlength="500" rows="3" placeholder="キャンセル時は入力してください。後日、製造詳細から確認できます。"></textarea></label>')+'</fieldset>' +
            '<div id="mf-preview" aria-live="polite"></div><p id="mf-message" role="status"></p>' +
            '<div class="mf-card-actions"><button class="primary-btn" id="mf-preview-button" type="button">変更内容を確認</button><button class="primary-btn" id="mf-submit" type="button" hidden>この内容で確定</button><button class="primary-btn outline-btn" id="mf-edit" type="button" hidden>入力へ戻る</button></div>';
        if(mode==='add')initQuickSearchButtons(document.getElementById('mf-fields'));
        if (mode !== 'add') {
            const updateTarget = () => {
                const from = document.getElementById('mf-from').value;
                const all = [...stages,'完了'];
                const active = currentMasters['M_ステータス'] || [];
                document.getElementById('mf-to').innerHTML = [...all.filter(k=>k!==from),'キャンセル']
                    .filter(k => active.some(r => r['対象機能'] === '製造' && r['ステータス名称'] === k && r['使用FLG'] == 1))
                    .map(k => '<option>' + k + '</option>').join('');
                document.getElementById('mf-quantity').value = s.counts[from];
                mfRenderReturns_();
            };
            document.getElementById('mf-from').onchange = updateTarget;
            document.getElementById('mf-to').onchange = mfRenderReturns_;
            document.getElementById('mf-quantity').oninput = mfRenderReturns_;
            updateTarget();
            if(mfUi_.preset){
                const p=mfUi_.preset;
                if([...document.getElementById('mf-from').options].some(o=>o.value===p.from))document.getElementById('mf-from').value=p.from;
                updateTarget();document.getElementById('mf-to').value=p.to;document.getElementById('mf-quantity').value=p.quantity;mfRenderReturns_();
                document.getElementById('mf-from').parentElement.hidden=true;document.getElementById('mf-to').parentElement.hidden=true;
                document.querySelector('#mf-content > p').textContent=c.item+' ／ 対象の工程：'+p.from;
            }
        }
        mfBindEditor_();
    }

    function mfRenderExtraReturn_() {
        const c=mfUi_.context,root=document.getElementById('mf-content');
        const options=(c.extraReturns||[]).filter(row=>row.available>0);
        root.classList.add('mf-add-content');
        root.innerHTML='<p>'+escapeHtml(c.id+' '+c.item)+'</p><button type="button" id="mf-add-open" class="history-detail-link mf-material-switch">部材追加へ戻る</button>';
        if(!c.remaining||!options.length){
            const message=document.createElement('p');message.textContent=!c.remaining?'全数の処理が終了した製造は対象外です。':'返却できる追加部材はありません。';root.appendChild(message);
            document.getElementById('mf-add-open').hidden=!c.remaining;
            document.getElementById('mf-add-open').onclick=()=>{mfUi_.mode='add';document.getElementById('mf-title').textContent='部材追加';mfRenderEditor_();};return;
        }
        root.insertAdjacentHTML('beforeend','<p class="mf-return-help">製造数量と工程は変えず、選んだ追加部材だけを在庫へ戻します。</p><fieldset id="mf-fields"><div class="input-grid-single"><div class="input-group"><label for="mf-extra-output">取消・返却する追加履歴</label><select id="mf-extra-output">'+options.map(row=>'<option value="'+escapeHtml(row.id)+'">'+escapeHtml(formatDate(row.date,'short')+' '+row.item+' ／ 返却可能 '+row.available+'個 ／ 単価 '+historyMoney_(row.unit))+'</option>').join('')+'</select><p id="mf-extra-reason" class="mf-return-help"></p></div><div class="input-group"><label for="mf-quantity">返却数量</label><input type="number" id="mf-quantity" min="0" step="any" inputmode="decimal"></div><div class="input-group"><label for="mf-reason">取消・返却の理由</label><input id="mf-reason" maxlength="500" placeholder="誤って追加したため、など"></div><label class="mf-unused"><input type="checkbox" id="mf-unused"><span>未使用で、在庫へ戻せる部材です。使用済み・破損した部材は返却しません。</span></label></div></fieldset><div id="mf-preview" aria-live="polite"></div><p id="mf-message" role="status"></p><div class="mf-card-actions"><button type="button" class="primary-btn" id="mf-preview-button">返却内容を確認</button><button type="button" class="primary-btn" id="mf-submit" hidden>この内容で返却</button><button type="button" class="primary-btn outline-btn" id="mf-edit" hidden>入力へ戻る</button></div>');
        const select=document.getElementById('mf-extra-output');
        const update=()=>{const row=options.find(row=>row.id===select.value);document.getElementById('mf-quantity').value=row.available;document.getElementById('mf-quantity').max=row.available;document.getElementById('mf-extra-reason').textContent='追加時の理由：'+(row.reason||'記録なし');};
        select.onchange=update;update();mfBindEditor_();
    }

    function mfBindEditor_() {
        const returnButton=document.getElementById('mf-return-open'),addButton=document.getElementById('mf-add-open');
        if(returnButton)returnButton.onclick=()=>{if(!mfUi_.busy)mfOpen_(mfUi_.context.id,'return-extra');};
        if(addButton)addButton.onclick=()=>{if(!mfUi_.busy){mfUi_.mode='add';document.getElementById('mf-title').textContent='部材追加';mfUi_.preview=null;mfUi_.request=null;mfRenderEditor_();}};
        document.getElementById('mf-preview-button').onclick = mfPreviewChange_;
        document.getElementById('mf-submit').onclick = mfSubmit_;
        document.getElementById('mf-edit').onclick = () => {
            if (mfUi_.busy) return;
            mfUi_.preview=null; mfUi_.request=null;
            document.getElementById('mf-fields').disabled=false;
            document.getElementById('mf-preview').textContent='';
            document.getElementById('mf-preview-button').hidden=false;
            document.getElementById('mf-submit').hidden=true;
            document.getElementById('mf-edit').hidden=true;
        };
    }

    function mfRenderReturns_() {
        const target = document.getElementById('mf-returns');
        if (document.getElementById('mf-to')?.value !== 'キャンセル') { target.textContent=''; return; }
        const qty = Number(document.getElementById('mf-quantity').value);
        target.innerHTML = '<p>未使用で在庫へ戻せる数量だけを確認してください。加工・破損した分は戻しません。追加部材は初期値0です。</p>' +
            mfUi_.context.parts.map(p => '<label class="mf-return-label">' + escapeHtml(p.item) + '（返却可能 ' + escapeHtml(String(p.available)) + '）' +
                '<input type="number" class="mf-return" min="0" step="any" max="' + escapeHtml(String(p.available)) + '" data-item="' + escapeHtml(p.item) + '" value="' +
                Math.max(0,Math.min(p.available-p.extra, p.perUnit*(Number.isFinite(qty)?qty:0))) + '"></label>').join('');
    }

    async function mfPreviewChange_() {
        if (mfUi_.busy) return;
        mfUi_.busy=true;
        const button=document.getElementById('mf-preview-button'); setButtonBusy_(button,true,'確認中…');
        const msg=document.getElementById('mf-message'); msg.textContent='計算中...';
        try {
            const c=mfUi_.context, quantity=Number(document.getElementById('mf-quantity').value), reason=document.getElementById('mf-reason').value.trim();
            const request={id:c.id,rev:c.state.rev,requestId:mfRequestId_(),kind:mfUi_.mode,quantity,reason};
            if(mfUi_.preset?.note!==undefined)request.note=mfUi_.preset.note;
            if(mfUi_.preset?.dates)request.dates=mfUi_.preset.dates;
            if(mfUi_.mode==='add') request.item=document.getElementById('mf-item').value.trim();
            else if(mfUi_.mode==='return-extra'){
                request.outputId=document.getElementById('mf-extra-output').value;
                request.unusedConfirmed=document.getElementById('mf-unused').checked;
            }
            else {
                request.from=document.getElementById('mf-from').value;request.to=document.getElementById('mf-to').value;
                request.returns=[...document.querySelectorAll('#mf-returns .mf-return')].map(el=>({item:el.dataset.item,quantity:Number(el.value)}));
            }
            const response=await fetchAPI('previewManufacturing',{change:request});
            if(response.status!=='success')throw Error(response.message||'変更内容を計算できませんでした。');
            mfUi_.request=request;mfUi_.preview=response.data;
            document.getElementById('mf-preview').textContent=mfPreviewText_(response.data);
            document.getElementById('mf-fields').disabled=true;
            button.hidden=true;document.getElementById('mf-submit').hidden=false;document.getElementById('mf-edit').hidden=false;
            msg.textContent='まだ保存していません。数量・原価への影響を確認してください。';
        }catch(error){msg.textContent=mfErrorText_(error.message);}finally{mfUi_.busy=false;setButtonBusy_(button,false);}
    }

    function mfPreviewText_(p) {
        return p.label + '\n' + Object.entries(p.counts).filter(([,n])=>n>0).map(([k,n])=>k+' '+n+'個').join(' ／ ') +
            (p.receipts?.length?'\n'+p.receipts.map(r=>'入庫：'+r.quantity+'個 ／ 単価：'+historyMoney_(r.unit)+(r.amount!==undefined?' ／ 原価合計：'+historyMoney_(r.amount):'')).join('\n'):p.label==='部材追加'?'\n追加後の予定単価：'+historyMoney_(p.unit):p.kind==='return-extra'?'\n未完成'+p.remaining+'個の予定単価：'+historyMoney_(p.previousUnit)+' → '+historyMoney_(p.unit)+'\n完成済みの入庫単価は変更しません。':'') + (p.returns?.length ? '\n返却：'+p.returns.map(r=>r.item+' '+r.quantity+'個（'+historyMoney_(r.amount)+'）').join('、'):'')+
            (p.adjustment ? '\n帳簿の雑費へ'+historyMoney_(p.adjustment)+'を記録します。'+(p.adjustment<0?'費用の減額です。':'製造ロス・端数等の調整です。'):'')+
            (p.balance<0?'\n完成済み単価を維持し、負の残額は原価調整として扱います。':'')+(p.reason?'\n理由：'+p.reason:'')+
            (p.dates?.length?'\n'+p.dates.map(change=>change.field+'：'+(mfStartDay_(change.before)||'未設定')+' → '+(mfStartDay_(change.after)||'未設定')).join('\n'):'');
    }

    async function mfSubmit_() {
        if(mfUi_.busy||!mfUi_.request||!mfUi_.preview)return;
        mfUi_.busy=true;
        const button=document.getElementById('mf-submit');setButtonBusy_(button,true,'保存中…');
        try{
            const r=await fetchAPI('changeManufacturing',{change:mfUi_.request,confirmation:mfUi_.preview.confirmation});
            if(r.status==='rejected'){
                mfUi_.request=null;mfUi_.preview=null;
                if(document.getElementById('mf-fields')){
                    document.getElementById('mf-fields').disabled=false;
                    document.getElementById('mf-preview-button').hidden=false;
                    document.getElementById('mf-preview').textContent='';document.getElementById('mf-edit').hidden=true;
                }
                document.getElementById('mf-submit').hidden=true;
                document.getElementById('mf-message').textContent=mfErrorText_(r.message)+' この操作はまだ保存していません。';
                return;
            }
            mfSync_(r);
            if(r.status!=='success'&&r.status!=='review')throw Error(r.message||'更新できませんでした。');
            if(r.status==='success'){
                const message=mfUi_.request.kind==='add'?'部材を追加しました':mfUi_.request.kind==='return-extra'?'追加部材を返却しました':'変更を保存しました';
                mfUi_.busy=false;mfClose_();showToast(message);
            }else mfRenderRecovery_(r.message,true);
        }catch(error){mfRenderRecovery_('通信結果を確認できません。'+error.message,true);}
        finally{mfUi_.busy=false;setButtonBusy_(button,false);}
    }

    function mfCanTimestampRepair_() {
        const c=mfUi_.context,s=c?.state;
        return c?.id==='M0214' && c.pending===true && s?.rev===1 && s.started===true &&
            s.origin==='MF-fc70fc66-3792-434b-b1cf-3490076d13e5' && s.last?.id===s.origin;
    }

    async function mfTimestampRepairPreview_(message) {
        if(mfUi_.busy || !mfCanTimestampRepair_())return;
        const id=mfUi_.context.id,sequence=mfUi_.sequence,button=document.getElementById('mf-repair-preview');
        mfUi_.busy=true;setButtonBusy_(button,true,'確認中…');
        try{
            const r=await fetchAPI('repairManufacturingTimestamp',{id,execute:false});
            if(sequence!==mfUi_.sequence)return;
            if(r.status!=='pending' || r.data?.id!==id || !/^[0-9a-f]{64}$/.test(r.data.confirmation||'') ||
                !Array.isArray(r.data.repairs) || r.data.repairs.length>5)throw Error(r.message||'復旧内容を確認できませんでした。');
            mfRenderTimestampRepair_(r.data,message);
        }catch(error){
            if(sequence===mfUi_.sequence)mfRenderRecovery_('復旧内容を確認できませんでした。'+mfErrorText_(error.message),false,undefined,true);
        }finally{mfUi_.busy=false;setButtonBusy_(button,false);}
    }

    function mfRenderTimestampRepair_(data,backMessage) {
        const root=document.getElementById('mf-content');
        document.getElementById('mf-title').textContent='更新日時の復旧確認';
        root.innerHTML='<p role="status" tabindex="-1"></p><p>数量・単価・引当記録は保存計画と一致しています。数量の再引当は行いません。</p>'+
            '<p>最終更新日を、今回の製造開始処理時の日時に修復し、在庫集計と保存結果を確認します。まだ変更していません。</p>'+
            (data.repairs.length?'<details><summary></summary><pre class="mf-preview-text"></pre></details>':'<p>更新日時は反映済みです。集計と保存結果を確認します。</p>')+
            '<div class="mf-card-actions"><button type="button" id="mf-repair-submit" class="primary-btn"></button><button type="button" id="mf-repair-back" class="primary-btn outline-btn">戻る</button></div>';
        const status=root.querySelector('[role="status"]');
        status.textContent=data.id+'：更新日時の修復対象 '+data.repairs.length+'件';status.focus();
        if(data.repairs.length){
            root.querySelector('summary').textContent='対象の更新日時を表示（'+data.repairs.length+'件・日本時間）';
            const dateText=value=>{
                const date=new Date(value);
                if(!Number.isFinite(date.getTime()))return '確認できない日時';
                return date.toLocaleString('ja-JP',{timeZone:'Asia/Tokyo',year:'numeric',month:'2-digit',day:'2-digit',hour:'2-digit',minute:'2-digit',second:'2-digit',hour12:false});
            };
            root.querySelector('pre').textContent=data.repairs.map(row=>row.id+'\n'+dateText(row.before)+' → '+dateText(row.after)).join('\n\n');
        }
        const submit=root.querySelector('#mf-repair-submit');
        submit.textContent=data.repairs.length?'更新日時を修復して再開':'集計を確認して再開';
        root.querySelector('#mf-repair-back').onclick=()=>{if(!mfUi_.busy)mfRenderRecovery_(backMessage,false,undefined,true);};
        submit.onclick=async()=>{
            if(mfUi_.busy)return;
            mfUi_.busy=true;setButtonBusy_(submit,true,'保存中…');
            const sequence=mfUi_.sequence;
            try{
                const r=await fetchAPI('repairManufacturingTimestamp',{id:data.id,execute:true,confirmation:data.confirmation});
                if(sequence!==mfUi_.sequence)return;
                if(r.status!=='success')throw Error(r.message||'復旧結果を確認できませんでした。');
                mfSync_(r);
                mfUi_.context.pending=false;mfUi_.context.needsReview=false;
                mfRenderRecovery_('M0214の復旧が完了しました。更新日時と在庫集計を確認しました。',false);
                showToast('製造の復旧が完了しました');
            }catch(error){
                if(sequence===mfUi_.sequence)mfRenderRecovery_('復旧結果を確認できませんでした。同じ製造を新しく登録せず、処理結果を再確認してください。'+mfErrorText_(error.message),false,undefined,true);
            }finally{mfUi_.busy=false;setButtonBusy_(submit,false);}
        };
    }

    function mfRenderRecovery_(message,canResume,preview,offerTimestampRepair=false) {
        const root=document.getElementById('mf-content');
        const repair=offerTimestampRepair && !canResume && mfCanTimestampRepair_();
        document.getElementById('mf-title').textContent='製造の処理結果確認';
        root.innerHTML='<p role="status"></p>'+(preview?'<pre class="mf-preview-text"></pre>':'')+
            (canResume?'<p>同じ操作を新しく登録しないでください。未処理部分だけを照合して再開します。</p><button type="button" id="mf-resume" class="primary-btn">再開する</button>':'')+
            (repair?'<details><summary>不一致の詳細</summary><pre class="mf-preview-text"></pre></details><div class="mf-card-actions"><button type="button" id="mf-repair-preview" class="primary-btn">復旧内容を確認</button><button type="button" id="mf-repair-recheck" class="primary-btn outline-btn">処理結果を再確認</button></div>':'');
        const repairError=/^復旧(?:内容|結果)を確認できませんでした。/.test(message||'');
        root.querySelector('[role="status"]').textContent=repair&&!repairError?'M0214の保存結果に不一致が残っています。復旧内容の確認では、数量・単価・引当記録を照合します。確認だけではデータは変わりません。':message||'更新しました。';
        root.querySelector('[role="status"]').tabIndex=-1;
        root.querySelector('[role="status"]').focus();
        if(preview)root.querySelector('pre').textContent=mfPreviewText_(preview);
        if(repair){
            root.querySelector('details pre').textContent=message||'';
            root.querySelector('#mf-repair-preview').onclick=()=>mfTimestampRepairPreview_(message);
            root.querySelector('#mf-repair-recheck').onclick=()=>{if(!mfUi_.busy)mfOpen_(mfUi_.context.id,'recover');};
        }
        if(canResume)root.querySelector('#mf-resume').onclick=async()=>{
            if(mfUi_.busy)return;mfUi_.busy=true;const button=root.querySelector('#mf-resume');setButtonBusy_(button,true,'確認中…');
            try{
                const r=await fetchAPI('resumeManufacturing',{id:mfUi_.context.id,execute:true});mfSync_(r);
                mfRenderRecovery_(r.message,r.status==='pending',r.data,r.status==='review');
                if(r.status==='success')showToast('処理結果を確認しました');
            }catch(error){mfRenderRecovery_('確認できませんでした。数量・金額を再入力せず、製造ID '+mfUi_.context.id+' とこの内容を報告してください：'+error.message,false);}
            finally{mfUi_.busy=false;setButtonBusy_(button,false);}
        };
    }

    function mfClose_() {
        if(mfUi_.busy)return;
        ++mfUi_.sequence;
        mfUi_.preview=null;mfUi_.request=null;
        document.getElementById('manufacturing-modal')?.classList.remove('active');
        if(mfUi_.opener?.isConnected)mfUi_.opener.focus();
    }

    function setupManufacturing_() {
        const modal=document.getElementById('manufacturing-modal');if(!modal)return;
        document.getElementById('mf-close').onclick=mfClose_;
        modal.addEventListener('click',event=>{if(event.target===modal)mfClose_();});
        modal.addEventListener('keydown',event=>{
            if(event.key==='Escape'){event.preventDefault();event.stopPropagation();mfClose_();}
            if(event.key==='Tab'){
                const nodes=[...modal.querySelectorAll('button,input,select,textarea')].filter(el=>!el.disabled&&!el.closest('[hidden]')&&el.getClientRects().length);
                if(!nodes.length)return;
                const first=nodes[0],last=nodes[nodes.length-1];
                if(event.shiftKey&&document.activeElement===first){event.preventDefault();last.focus();}
                else if(!event.shiftKey&&document.activeElement===last){event.preventDefault();first.focus();}
            }
        });
    }

    function historyMoney_(value) {
        if (value === '' || value === undefined || value === null || !Number.isFinite(Number(value))) return '未記録';
        return '¥' + Number(value).toLocaleString('ja-JP', { minimumFractionDigits: 0, maximumFractionDigits: 2 });
    }

    function historySummary_(type, row) {
        const quantity = Number(row['数量']);
        const lines = [];
        if (type === 'purchase') lines.push('仕入単価：' + historyMoney_(row['単価']));
        if (type === 'sales') {
            const price = row['販売価格'] ?? row['価格'] ?? row['合計金額'];
            lines.push('販売単価：' + historyMoney_(price !== '' && price != null && quantity > 0 ? Number(price) / quantity : null));
            lines.push('発送方法：' + (row['発送方法'] || '未記録'), '送料：' + historyMoney_(row['送料']));
        }
        if (type === 'manufacturing') {
            const s = row['工程別数量'] && typeof mfClientState_ === 'function' ? mfClientState_(row) : null;
            if (s) {
                if (s.invalid) return ['工程別数量：要確認'];
                lines.push('工程内訳：' + Object.entries(s.counts).filter(([,n]) => n > 0).map(([k,n]) => k + ' ' + n + '個').join('／'));
                const remain = ['製造開始','製造中','テスト中','梱包中'].reduce((n,k) => n+(s.counts[k] || 0),0);
                if (remain) lines.push('未完成分の予定単価：' + historyMoney_(row['単価']));
                if (s.counts['完了']) lines.push('完成済み平均単価：' + historyMoney_((s.finances?.completed || 0) / 100 / s.counts['完了']));
                if (s.costVersion===2 && s.counts['完了']) lines.push('完成済み原価総額：' + historyMoney_((s.finances?.completed || 0)/100));
                if (s.finances?.adjustment) lines.push('製造ロス・原価調整：' + historyMoney_(s.finances.adjustment / 100));
                return lines;
            }
            lines.push('製造単価：' + historyMoney_(row['単価']));
            lines.push('製造原価合計：' + historyMoney_(row['単価'] !== '' && row['単価'] != null && quantity > 0 ? Number(row['単価']) * quantity : null));
        }
        return lines;
    }

    function clearHistorySearch_() {
        historySearchSequence++;
        historySearchView_ = null;
        const more = document.getElementById('history-search-more-btn');
        if (more) { more.hidden = true; more.disabled = false; }
        for (const key of ['keyword', 'from', 'to']) document.getElementById('history-search-' + key).value = '';
        for (const key of ['partner', 'amount-min', 'amount-max', 'year', 'month']) {
            const input = document.getElementById('history-search-' + key);
            if (input) input.value = '';
        }
        document.getElementById('history-search-target').value = 'all';
        const extra = document.getElementById('history-search-extra');
        if (extra) extra.open = false;
        if (typeof updateHistorySearchExtra_ === 'function') updateHistorySearchExtra_();
        document.getElementById('history-search-results').innerHTML = '<div class="empty-history">条件を指定して検索してください</div>';
        document.getElementById('history-search-results').scrollTop = 0;
        const count = document.getElementById('history-search-count');
        if (count) count.textContent = '';
    }

    function closeTransactionDetail_() {
        transactionDetailSequence++;
        document.getElementById('transaction-detail-modal')?.classList.remove('active');
        transactionDetailOpener?.focus();
    }

    async function openTransactionDetail_(type, id, opener = document.activeElement) {
        const modal = document.getElementById('transaction-detail-modal');
        const content = document.getElementById('transaction-detail-content');
        if (!modal || !content) return;
        const sequence = ++transactionDetailSequence;
        transactionDetailOpener = opener;
        modal.classList.add('active');
        content.textContent = '読み込み中...';
        document.getElementById('transaction-detail-close-btn')?.focus();
        try {
            const response = await fetchAPI('getTransactionDetail', { type, id: String(id) });
            if (sequence !== transactionDetailSequence) return;
            if (response.status !== 'success') throw new Error(response.message || '詳細を取得できませんでした。');
            const data = response.data;
            const row = data.record;
            const info = historyDateInfo_(type, row);
            const field = (label, value) => '<div><dt>' + escapeHtml(label) + '</dt><dd>' + escapeHtml(value === '' || value == null ? '未記録' : String(value)) + '</dd></div>';
            let html = '<h3>' + escapeHtml(row['品名'] || row['摘要'] || '') + '</h3><p>閲覧専用</p><dl class="transaction-detail-fields">';
            html += field('ID', id) + field('ステータス', row['ステータス']) + field('数量', row['数量']);
            if (type === 'expense') html += field('在庫管理', row['管理対象'] == 1 ? '在庫対象' : '対象外');
            for (const date of info.dates) html += field(date.label, date.value || '未記録');
            for (const text of historySummary_(type, row)) {
                const split = text.indexOf('：'); html += field(text.slice(0, split), text.slice(split + 1));
            }
            for (const key of ['価格', '合計金額', '合計単価', '仕入先', '購入先', '売先', '支払方法', '勘定科目', '区分', '管理区分', '追跡番号', '備考']) {
                if (Object.hasOwn(row, key)) html += field(key === '合計単価' ? '原価（総額）' : key, row[key]);
            }
            if (type === 'manufacturing') {
                for (const key of ['製造着手日', 'テスト開始日', '梱包開始日']) {
                    const parsed = parseRecentActivityDate_(row[key]);
                    html += field(key, parsed ? historyDay_(parsed) : '未記録');
                }
            }
            html += '</dl>';
            if (type === 'purchase' && ['入庫済み', '入庫済', '完了'].includes(String(row['ステータス'] || '').trim())) {
                html += '<button type="button" class="history-detail-link" id="purchase-correction-open">数量・仕入総額を訂正</button><p>未使用の入庫か確認してから訂正します。</p>';
            }
            if (type === 'manufacturing') {
                if (data.manufacturing) {
                    const m=data.manufacturing;
                    html += '<h3>原価の配分と帳簿記録</h3><p>引当部材費：'+escapeHtml(historyMoney_(m.input))+' ／ 返却部材費：'+escapeHtml(historyMoney_(m.returned))+
                        '<br>完成品へ配分済み：'+escapeHtml(historyMoney_(m.completed))+' ／ '+(m.remaining?'未完成分の残額：':'終了時の差額：')+escapeHtml(historyMoney_(m.balance))+
                        '<br>製造ロス・原価調整：'+escapeHtml(historyMoney_((m.state.adjustment||0)/100))+'</p>'+
                        '<p>追加部材費は未完成分で平均配分します。破損・加工済みの部材は返却しません。完成品に配分済みの原価は入庫時点で確定しています。</p>'+
                        (m.state.costVersion===2?'<p>原価は合計額で管理しています。表示単価を数量倍した金額とは、端数分が異なる場合があります。</p>':'');
                    if(m.pending)html+='<p role="status">処理結果の確認が必要です。製造カードから確認してください。</p>';
                    html += '<h3>開始時のBOM</h3><ul>'+m.state.bom.map(b=>'<li>'+escapeHtml(b.item)+'：1個あたり '+escapeHtml(String(b.quantity))+'</li>').join('')+'</ul>';
                }
                html += '<h3>実際の部材引当・取消記録</h3><p>出庫はマイナス、返却はプラスで表示します。現在のBOMとは別の記録です。</p>';
                html += data.materials.length ? '<div class="detail-table-wrap"><table><thead><tr><th>部材・区分</th><th>数量</th><th>単価</th><th>元ロット</th></tr></thead><tbody>' + data.materials.map(material => '<tr><td>' + escapeHtml(material['品名']) + '<br>' + escapeHtml(material['区分']) + '</td><td>' + escapeHtml(String(material['数量'])) + '</td><td>' + escapeHtml(historyMoney_(material['単価'])) + '</td><td>' + escapeHtml(material['引当元管理ID'] || '未記録') + '</td></tr>').join('') + '</tbody></table></div>' : '<p>引当記録が見つかりません。未使用と断定するものではありません。</p>';
                if(data.manufacturing)html+='<h3>部材追加・返却の理由</h3>'+data.materials.filter(r=>r['備考']).map(r=>'<p>'+escapeHtml(formatDate(r['入出庫日'],'short'))+' '+escapeHtml(r['品名'])+' '+escapeHtml(String(r['数量']))+'個：'+escapeHtml(String(r['備考']).replace(/^MF_RETURN:[^\n]*\n/,''))+'</p>').join('');
                html += '<h3>現在のBOM（当時の構成を保証しません）</h3>';
                html += data.bom.length ? '<ul>' + data.bom.map(part => '<li>' + escapeHtml(part['部品']) + '：製品1個あたり ' + escapeHtml(String(part['数量'])) + '個</li>').join('') + '</ul>' : '';
                if (data.bomIdWarning) html += '<p>商品IDを照合できない構成は表示を省略しています。</p>';
                else if (!data.bom.length) html += '<p>現在のBOMに登録がありません。</p>';
            }
            content.innerHTML = html;
            document.getElementById('purchase-correction-open')?.addEventListener('click', () => openPurchaseCorrection_(String(id)));
        } catch (error) {
            if (sequence === transactionDetailSequence) content.textContent = '詳細を表示できませんでした。' + error.message;
        }
    }

    function setupAnalysisAndSearchListeners() {
        updateVersionDisplay_();
        document.getElementById('history-search-set-period')?.addEventListener('click', setHistorySearchPeriod_);
        document.getElementById('history-search-target')?.addEventListener('change', updateHistorySearchExtra_);
        for (const key of ['partner', 'amount-min', 'amount-max']) {
            document.getElementById('history-search-' + key)?.addEventListener('input', updateHistorySearchExtra_);
        }
        for (const key of ['from', 'to']) {
            document.getElementById('history-search-' + key)?.addEventListener('input', () => {
                document.getElementById('history-search-year').value = '';
                document.getElementById('history-search-month').value = '';
            });
        }
        updateHistorySearchExtra_();
        document.getElementById('history-search-clear-btn')?.addEventListener('click', clearHistorySearch_);
        document.getElementById('history-search-more-btn')?.addEventListener('click', () => executeHistorySearch(null, true));
        document.getElementById('transaction-detail-close-btn')?.addEventListener('click', closeTransactionDetail_);
        document.getElementById('transaction-detail-modal')?.addEventListener('click', event => {
            if (event.target.id === 'transaction-detail-modal') closeTransactionDetail_();
        });
        const salesBtn = document.getElementById('menu-sales-analysis-btn');
        const historyBtn = document.getElementById('menu-history-search-btn');
        const salesModal = document.getElementById('sales-analysis-modal');
        const historyModal = document.getElementById('history-search-modal');
        const salesCloseBtn = document.getElementById('sales-analysis-close-btn');
        const historyCloseBtn = document.getElementById('history-search-close-btn');
        let historyOpenedFromMenu = false;

        function closeHistorySearch() {
            historyModal.classList.remove('active');
            if (historyOpenedFromMenu) document.getElementById('menu-open-btn')?.focus({ preventScroll: true });
            historyOpenedFromMenu = false;
        }

        document.addEventListener('keydown', event => {
            if (event.key !== 'Escape') return;
            if (document.getElementById('transaction-detail-modal')?.classList.contains('active')) {
                closeTransactionDetail_();
            } else if (historyModal?.classList.contains('active')) {
                event.preventDefault();
                closeHistorySearch();
            }
        });

        if (salesBtn && salesModal) {
            salesBtn.addEventListener('click', () => {
                salesModal.classList.add('active');
                setSideMenuOpen_(false, salesCloseBtn);
                renderSalesAnalysis();
            });
        }
        if (historyBtn && historyModal) {
            historyBtn.addEventListener('click', () => {
                historyOpenedFromMenu = true;
                historyModal.classList.add('active');
                setSideMenuOpen_(false, historyCloseBtn);
            });
        }

        if (salesCloseBtn && salesModal) salesCloseBtn.addEventListener('click', () => salesModal.classList.remove('active'));

        if (historyCloseBtn && historyModal) historyCloseBtn.addEventListener('click', closeHistorySearch);

        const salesPeriodSelect = document.getElementById('sales-analysis-period-select');
        if (salesPeriodSelect) {
            salesPeriodSelect.addEventListener('change', () => {
                renderSalesAnalysis();
            });
        }

        const salesTypeSelect = document.getElementById('sales-analysis-type-select');
        if (salesTypeSelect) {
            salesTypeSelect.addEventListener('change', () => {
                renderSalesAnalysis();
            });
        }

        const executeSearchBtn = document.getElementById('history-search-execute-btn');
        if (executeSearchBtn) {
            executeSearchBtn.addEventListener('click', executeHistorySearch);
        }
        
        window.addEventListener('click', (event) => {
            if (salesModal && event.target === salesModal) salesModal.classList.remove('active');
            if (historyModal && event.target === historyModal) closeHistorySearch();
        });
    }

    function renderSalesAnalysis() {
        if (!lastHistoryData || !lastHistoryData.ledger) {
            if (typeof showToast === 'function') showToast('データを読み込んでいます...', 'info');
            return;
        }

        const period = document.getElementById('sales-analysis-period-select').value;
        const typeSelect = document.getElementById('sales-analysis-type-select');
        const targetType = typeSelect ? typeSelect.value : 'business';
        const ledger = lastHistoryData.ledger;

        let targetData = [];
        const now = new Date();
        const currentY = now.getFullYear();
        const currentM = now.getMonth() + 1;

        ledger.forEach(row => {
            const isPersonal = String(row['事業/個人']).trim() === '1';
            if (targetType === 'business' && isPersonal) return;
            if (targetType === 'personal' && !isPersonal) return;

            const d = new Date(row['日付']);
            if (isNaN(d.getTime())) return;
            const y = d.getFullYear();
            const m = d.getMonth() + 1;

            if (period === 'current_month') {
                if (y === currentY && m === currentM) targetData.push(row);
            } else if (period === 'last_month') {
                const prevM = currentM === 1 ? 12 : currentM - 1;
                const prevY = currentM === 1 ? currentY - 1 : currentY;
                if (y === prevY && m === prevM) targetData.push(row);
            } else if (period === 'current_year') {
                if (y === currentY) targetData.push(row);
            } else {
                targetData.push(row);
            }
        });

        // 1. 商品別ランキング
        const productMap = {};
        targetData.forEach(row => {
            let itemName = row['品名'] || '不明';
            const parts = itemName.split(' ');
            if (parts.length > 1) {
                itemName = parts.slice(1).join(' ');
            }
            if (!productMap[itemName]) productMap[itemName] = { sales: 0, count: 0 };
            const s = parseNumber(row['売上']);
            if (s > 0) {
                productMap[itemName].sales += s;
                productMap[itemName].count++;
            }
        });

        const productRank = Object.entries(productMap)
            .sort((a, b) => b[1].sales - a[1].sales)
            .slice(0, 10);

        const prodContainer = document.getElementById('analysis-product-ranking');
        if (prodContainer) {
            prodContainer.innerHTML = productRank.length > 0 ? productRank.map((item, idx) => `
                <div class="analysis-item">
                    <div class="analysis-item-rank">${idx + 1}</div>
                    <div class="analysis-item-name" title="${escapeHtml(item[0])}">${escapeHtml(item[0])}</div>
                    <div class="analysis-item-value">
                        <div class="analysis-item-amount">¥${Math.round(item[1].sales).toLocaleString()}</div>
                        <div class="analysis-item-sub">${item[1].count}件</div>
                    </div>
                </div>
            `).join('') : '<p class="empty-msg" style="text-align:center; padding: 10px;">データがありません</p>';
        }

        // 2. 売先別ランキング
        const buyerMap = {};
        targetData.forEach(row => {
            let buyerName = 'その他';
            const fullName = row['品名'] || '';
            const parts = fullName.split(' ');
            if (parts.length > 1) {
                buyerName = parts[0];
            }
            if (!buyerMap[buyerName]) buyerMap[buyerName] = { sales: 0, count: 0 };
            const s = parseNumber(row['売上']);
            if (s > 0) {
                buyerMap[buyerName].sales += s;
                buyerMap[buyerName].count++;
            }
        });

        const buyerRank = Object.entries(buyerMap)
            .sort((a, b) => b[1].sales - a[1].sales)
            .slice(0, 5);

        const buyerContainer = document.getElementById('analysis-buyer-ranking');
        if (buyerContainer) {
            buyerContainer.innerHTML = buyerRank.length > 0 ? buyerRank.map((item, idx) => `
                <div class="analysis-item">
                    <div class="analysis-item-rank">${idx + 1}</div>
                    <div class="analysis-item-name" title="${escapeHtml(item[0])}">${escapeHtml(item[0])}</div>
                    <div class="analysis-item-value">
                        <div class="analysis-item-amount">¥${Math.round(item[1].sales).toLocaleString()}</div>
                        <div class="analysis-item-sub">${item[1].count}件</div>
                    </div>
                </div>
            `).join('') : '<p class="empty-msg" style="text-align:center; padding: 10px;">データがありません</p>';
        }

        // 3. 利益率推移 と 4. 年間俯瞰 (月ごとの集計)
        const monthlySum = {};
        targetData.forEach(row => {
            const d = new Date(row['日付']);
            if (isNaN(d.getTime())) return;
            const y = d.getFullYear();
            const m = d.getMonth() + 1;
            const ym = `${y}年${m}月`;

            if (!monthlySum[ym]) monthlySum[ym] = { sales: 0, cost: 0, dateObj: new Date(y, m - 1, 1) };

            const s = parseNumber(row['売上']);
            const c = parseNumber(row['仕入']) + parseNumber(row['通信費']) + parseNumber(row['修繕費']) +
                      parseNumber(row['消耗品費']) + parseNumber(row['諸会費']) + parseNumber(row['支払手数料']) + parseNumber(row['雑費']);

            monthlySum[ym].sales += s;
            monthlySum[ym].cost += c;
        });

        const monthlyArr = Object.entries(monthlySum)
            .sort((a, b) => b[1].dateObj - a[1].dateObj);

        const profitContainer = document.getElementById('analysis-profit-margin');
        const yearlyContainer = document.getElementById('analysis-yearly-summary');

        if (profitContainer) {
            profitContainer.innerHTML = monthlyArr.length > 0 ? monthlyArr.map(item => {
                const s = item[1].sales;
                const c = item[1].cost;
                const p = s - c;
                const margin = s > 0 ? ((p / s) * 100).toFixed(1) : '0.0';
                return `
                    <div class="analysis-item">
                        <div class="analysis-item-name" style="width: 80px; flex: none;">${item[0]}</div>
                        <div class="analysis-item-value" style="flex: 1; display:flex; justify-content:space-between; align-items:center;">
                            <div style="font-size:12px; color:var(--text-muted);">粗利: ¥${Math.round(p).toLocaleString()}</div>
                            <div class="analysis-item-amount" style="color: ${margin >= 0 ? 'var(--accent-green)' : '#ef4444'};">${margin}%</div>
                        </div>
                    </div>
                `;
            }).join('') : '<p class="empty-msg" style="text-align:center; padding: 10px;">データがありません</p>';
        }

        if (yearlyContainer) {
            yearlyContainer.innerHTML = monthlyArr.length > 0 ? monthlyArr.map(item => {
                const s = item[1].sales;
                const c = item[1].cost;
                const p = s - c;
                return `
                    <tr>
                        <td style="font-size:11px;">${item[0]}</td>
                        <td>¥${Math.round(s).toLocaleString()}</td>
                        <td>¥${Math.round(c).toLocaleString()}</td>
                        <td style="color: ${p >= 0 ? 'inherit' : '#ef4444'}">¥${Math.round(p).toLocaleString()}</td>
                    </tr>
                `;
            }).join('') : '<tr><td colspan="4" style="text-align:center; padding: 10px;">データがありません</td></tr>';
        }
    }

    function invalidateHistorySearch_() {
        historySearchCache_.clear();
        historySearchSequence++;
        const results = document.getElementById('history-search-results');
        const loading = Boolean(results?.querySelector('[role="status"]'));
        if (historySearchView_ || loading) {
            const count = document.getElementById('history-search-count');
            if (count) count.textContent = 'データが更新されました。再検索してください。';
            if (loading) results.textContent = 'データが更新されました。再検索してください。';
        }
        historySearchView_ = null;
        const more = document.getElementById('history-search-more-btn');
        if (more) { more.hidden = true; more.disabled = false; }
    }

    function setHistorySearchPeriod_() {
        const year = document.getElementById('history-search-year'), month = document.getElementById('history-search-month');
        if (year.validity.badInput || !/^\d{4}$/.test(year.value) || Number(year.value) < 1900 || Number(year.value) > 9999) {
            showToast('年は1900～9999の4桁で入力してください。', 'warning'); return;
        }
        const y = year.value, m = month.value;
        if (m && (!/^\d{1,2}$/.test(m) || Number(m) < 1 || Number(m) > 12)) return;
        const lastDay = m ? new Date(Date.UTC(Number(y), Number(m), 0)).getUTCDate() : 31;
        document.getElementById('history-search-from').value = y + '-' + (m ? m.padStart(2, '0') : '01') + '-01';
        document.getElementById('history-search-to').value = y + '-' + (m ? m.padStart(2, '0') : '12') + '-' + lastDay;
        showToast('期間欄に設定しました。「検索実行」で検索してください。', 'info');
    }

    function updateHistorySearchExtra_() {
        const manufacturing = document.getElementById('history-search-target')?.value === 'manufacturing';
        const tradeFields = document.getElementById('history-search-trade-fields');
        if (tradeFields) tradeFields.hidden = manufacturing;
        let active = false;
        for (const key of ['partner', 'amount-min', 'amount-max']) {
            const input = document.getElementById('history-search-' + key);
            if (!input) continue;
            if (manufacturing) input.value = '';
            input.disabled = manufacturing;
            active = active || Boolean(input.value.trim());
        }
        const summary = document.getElementById('history-search-extra-summary');
        if (summary) summary.textContent = active ? '（条件あり）' : '';
        const note = document.getElementById('history-search-filter-note');
        if (note) note.textContent = manufacturing ? ' 製造では取引先・金額の条件は使用しません。' :
            active && document.getElementById('history-search-target').value === 'all' ? ' 取引先・金額指定中のため、製造は対象外です。' : '';
    }

    function historySearchCriteria_(exactId = null) {
        const criteria = { target: document.getElementById('history-search-target').value, keyword: document.getElementById('history-search-keyword').value,
            dateFrom: document.getElementById('history-search-from').value, dateTo: document.getElementById('history-search-to').value };
        if (criteria.target !== 'manufacturing') {
            const partner = document.getElementById('history-search-partner')?.value.trim() || '';
            const amountMin = document.getElementById('history-search-amount-min')?.value || '';
            const amountMax = document.getElementById('history-search-amount-max')?.value || '';
            if (partner) criteria.partner = partner;
            if (amountMin !== '') criteria.amountMin = amountMin;
            if (amountMax !== '') criteria.amountMax = amountMax;
        }
        if (typeof exactId === 'string' && exactId) criteria.exactId = exactId;
        return criteria;
    }

    function storeHistorySearchPage_(key, page) {
        const now = Date.now();
        for (const [k,entry] of historySearchCache_) if (now-entry.created >= 60000) historySearchCache_.delete(k);
        let entry = historySearchCache_.get(key);
        if (!entry || page.offset === 0 || entry.snapshot !== page.snapshot) entry = { created: now, snapshot: page.snapshot, pages: new Map() };
        entry.pages.set(page.offset, page);
        historySearchCache_.delete(key); historySearchCache_.set(key, entry);
        const size = () => Array.from(historySearchCache_.values()).reduce((n,e) => n+Array.from(e.pages.values()).reduce((m,p) => m+p.items.length,0),0);
        while (historySearchCache_.size > 5 || size() > 500) historySearchCache_.delete(historySearchCache_.keys().next().value);
    }

    function renderHistorySearchItems_(items, append) {
        const resultsContainer = document.getElementById('history-search-results');
        if (!append) resultsContainer.innerHTML = '';
                items.forEach(action => {
                    const itemDiv = document.createElement('div');
                    itemDiv.className = 'transaction-item';
                    
                    const isIncome = action.type === 'sales';
                    const isExpense = ['purchase', 'expense'].includes(action.type);
                    const colorClass = action.type === 'sales' ? 'income' : action.type;
                    const symbol = isIncome ? '+' : (isExpense ? '-' : '');
                    const iconName = action.type === 'sales' ? 'pricetags-outline' :
                        (action.type === 'purchase' ? 'cart-outline' :
                            (action.type === 'expense' ? 'cash-outline' : 'hammer-outline'));

                    const status = action['ステータス'] || '不明';
                    const isCompleted = ['完了', '入庫済み', '入庫済'].includes(status);
                    
                    const itemName = action['品名'] || action['摘要'] || action['完成品名'] || '不明';
                    const id = action['販売ID'] || action['仕入ID'] || action['経費ID'] || action['製造ID'] || '-';
                    const qty = action['数量'] || action['製造数量'] || '-';
                    const amount = parseNumber(action['価格']) || parseNumber(action['合計金額']) || parseNumber(action['売上']) || parseNumber(action['仕入']) || 0;
                    
                    const dateStr = historyDateInfo_(action.type, action).dates.map(date => date.label + '：' + (date.value || '未記録')).join(' ／ ');
                    
                    const buyer = action['売先'] || '';
                    
                    const labelPrefix = action.type === 'purchase' ? '仕入' : (action.type === 'expense' ? '経費' : (action.type === 'manufacturing' ? '製造' : '販売'));

                    itemDiv.innerHTML = `
                        <div class="type-icon ${colorClass}">
                            <ion-icon name="${iconName}"></ion-icon>
                        </div>
                        <div class="item-info">
                            <div class="item-header-meta">
                                <span class="item-type-badge">${labelPrefix}</span>
                                <span class="item-status-badge ${isCompleted ? 'completed' : ''}">${escapeHtml(status)}</span>
                                ${isIncome && buyer ? `<span class="badge badge-buyer">${escapeHtml(buyer)}</span>` : ''}
                            </div>
                            <h4><button type="button" class="history-detail-link item-name-text">${escapeHtml(itemName)}</button></h4>
                            <div class="item-sub-meta">
                                <span>${escapeHtml(dateStr)}</span>
                                <span>数量: ${escapeHtml(qty)}</span>
                                <span>ID: ${escapeHtml(id)}</span>
                            </div>
                            <div class="history-search-summary">${historySummary_(action.type, action).map(line => '<span>' + escapeHtml(line) + '</span>').join('')}</div>
                        </div>
                        <div class="item-amount ${isIncome ? 'positive' : (action.type === 'manufacturing' ? 'neutral' : 'negative')}">
                            ${action.type === 'manufacturing' ? '<span class="no-amount">-</span>' : symbol + '¥' + Math.abs(amount).toLocaleString()}
                        </div>
                    `;
                    const detailLink = itemDiv.querySelector('.history-detail-link');
                    detailLink.addEventListener('click', () => openTransactionDetail_(action.type, id, detailLink));
                    resultsContainer.appendChild(itemDiv);
                });
        if (!append) resultsContainer.scrollTop = 0;
    }

    async function executeHistorySearch(exactId = null, append = false) {
        const results = document.getElementById('history-search-results'), count = document.getElementById('history-search-count'), more = document.getElementById('history-search-more-btn');
        const criteria = historySearchCriteria_(append ? historySearchView_?.criteria.exactId : exactId), key = JSON.stringify(criteria);
        if (append && (!historySearchView_ || historySearchView_.key !== key || !historySearchView_.nextCursor)) {
            if (count) count.textContent = '条件を確認して再検索してください。';
            return;
        }
        if (append && more?.disabled) return;
        const sequence = ++historySearchSequence;
        let conditionError = '';
        if (criteria.target !== 'manufacturing') {
            for (const [key, value] of [['min', criteria.amountMin], ['max', criteria.amountMax]]) {
                const input = document.getElementById('history-search-amount-' + key);
                if (input?.validity?.badInput || (value !== undefined && (!/^\d+(?:\.\d{1,2})?$/.test(value) || !Number.isFinite(Number(value)) || Number(value) > Number.MAX_SAFE_INTEGER / 100))) conditionError = '金額は0以上・小数2桁までで指定してください。';
            }
            if (!conditionError && criteria.amountMin !== undefined && criteria.amountMax !== undefined && Number(criteria.amountMin) > Number(criteria.amountMax)) conditionError = '金額の下限は上限以下を指定してください。';
        }
        if (conditionError) {
            historySearchView_ = null;
            if (more) more.hidden = true;
            if (count) count.textContent = '';
            results.textContent = conditionError; return;
        }
        if (criteria.dateFrom && criteria.dateTo && criteria.dateFrom > criteria.dateTo) {
            historySearchView_ = null;
            if (more) more.hidden = true;
            if (count) count.textContent = '';
            results.textContent = '開始日は終了日以前を指定してください。'; return;
        }
        const cursor = append ? historySearchView_.nextCursor : null;
        if (!append) {
            historySearchView_ = null;
            if (count) count.textContent = '';
            if (more) more.hidden = true;
            results.innerHTML = '<div class="empty-history" role="status"><ion-icon name="sync-outline" class="spinning"></ion-icon><div>検索中...</div></div>';
        }
        if (more) { more.disabled = true; more.textContent = '読み込み中...'; }
        try {
            const cached = historySearchCache_.get(key);
            let page = cached && Date.now()-cached.created < 60000 && (!cursor || cached.snapshot === cursor.snapshot) ? cached.pages.get(cursor?.offset || 0) : null;
            if (!page) {
                const response = await fetchAPI('searchHistoryPage', { ...criteria, ...(cursor ? { cursor } : {}) });
                if (sequence !== historySearchSequence) return;
                if (response.status !== 'success') throw new Error(response.message || '検索に失敗しました。');
                page = response.data;
                if (page?.changed) {
                    historySearchCache_.delete(key); historySearchView_ = null;
                    if (more) more.hidden = true;
                    if (count) count.textContent = page.message || '検索結果が更新されています。再検索してください。';
                    return;
                }
                if (!Array.isArray(page?.items) || !Number.isSafeInteger(page.total) || page.total < 0 || page.items.length > 50 || page.offset !== (cursor?.offset || 0)) throw new Error('検索結果の形式を確認できません。');
                storeHistorySearchPage_(key, page);
            }
            if (sequence !== historySearchSequence) return;
            const loaded = (append ? historySearchView_.loaded : 0)+page.items.length;
            renderHistorySearchItems_(page.items, append);
            if (page.total === 0) results.innerHTML = '<div class="empty-history">該当する履歴が見つかりませんでした。</div>';
            historySearchView_ = { key, criteria, loaded, nextCursor: page.nextCursor };
            if (count) count.textContent = '該当 '+page.total+'件 ／ '+loaded+'件表示';
            if (more) more.hidden = !page.hasMore;
        } catch (error) {
            if (sequence !== historySearchSequence) return;
            if (append) { if (count) count.textContent = '続きの取得に失敗しました。「さらに50件表示」で再試行できます。'; }
            else results.textContent = '検索エラーが発生しました。再度検索してください。';
            if (typeof showToast === 'function') showToast('検索に失敗しました。通信状況を確認して再度お試しください。', 'error');
            console.error(error);
        } finally {
            if (sequence === historySearchSequence && more) { more.disabled = false; more.textContent = 'さらに50件表示'; }
        }
    }

});
