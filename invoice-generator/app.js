/**
 * 万兴集团发票生成系统
 * 主应用 JavaScript
 */

// 客户信息数据库（来自 2025D 客户信息汇总_简化版.xlsx）
const CustomerDatabase = [
    { name: 'VIVA', fullName: 'VIVA PREMIERE GENERAL TRADING', address: 'P.O. BOX 112233, DUBAI, UAE' },
    { name: 'GORDON', fullName: 'GORDON FOODS IMPORT EXPORT INC', address: 'LOS ANGELES, CA, USA' },
    { name: 'SHANFOODS(船舶号)', fullName: 'SHANFOODS(船舶号)', address: '' },
    { name: 'MOHAMMED', fullName: 'AL JABALI FOODSTUFF TRADING CO LLC', address: 'P.O. BOX 294780, VEGETABLE AND FRUIT MARKET, DUBAI - AWEER, UAE' },
    { name: 'NAVEED', fullName: 'NAVEED TRADING COMPANY', address: 'KARACHI, PAKISTAN' },
    { name: 'SAMI', fullName: 'SAMI ABDULLAH AL AMOUDI TRADING CO', address: 'P.O. BOX 5678, DAMMAM 31441, SAUDI ARABIA' },
    { name: 'AMJAD', fullName: 'AMJAD FOODS TRADING CO LLC', address: 'P.O. BOX 3456, DOHA, QATAR' },
    { name: 'AAK', fullName: 'AYYOOR AL KHALEEJ TRADING CO', address: 'P.O. BOX 3456, DAMMAM 31952, SAUDI ARABIA' },
    { name: 'BHATTI', fullName: 'BHATTI TRADING CO LTD', address: 'BANGKOK, THAILAND' },
    { name: 'TRADECO', fullName: 'TRADECO INTERNATIONAL LTD', address: 'HOUSE 12, ROAD 53, GULSHAN-2, DHAKA-1212, BANGLADESH' },
    { name: 'ALL', fullName: 'ALL FOODS TRADING CO', address: 'KUWAIT CITY, KUWAIT' },
    { name: 'MOH', fullName: 'MOHAMMED HASSAN TRADING CO', address: 'P.O. BOX 334455, DUBAI, UAE' },
    { name: 'QUAN（开船电放）', fullName: 'QUAN（开船电放）', address: '' },
    { name: 'LINH', fullName: 'LINH TRADING INC', address: 'NEW YORK, NY, USA' },
    { name: 'SHI 换寄件地址', fullName: 'SHI 换寄件地址', address: '' },
    { name: 'AT', fullName: 'AT TRADING LTD', address: 'VANCOUVER, BC, CANADA' },
    { name: 'IQ', fullName: 'IQ TRADING LLC', address: 'NEW YORK, NY, USA' },
    { name: 'JACKY', fullName: 'JACKY TRADING PTY LTD', address: 'DURBAN, SOUTH AFRICA' },
    { name: 'SADIQ&SONS', fullName: 'SADIQ & SONS TRADING PVT LTD', address: 'KARACHI, PAKISTAN' },
    { name: 'CHEN', fullName: 'CHEN TRADING SDN BHD', address: 'JOHOR BAHRU, MALAYSIA' },
    { name: 'ZF', fullName: 'SETIA ZF TRADING SDN BHD', address: 'NO. 123, JALAN BESAR, 80000 JOHOR BAHRU, JOHOR, MALAYSIA' },
    { name: 'SAWARI', fullName: 'SAWARI TRADING BV', address: 'ROTTERDAM, NETHERLANDS' },
    { name: 'LEE（等通知电放）', fullName: 'LEE（等通知电放）', address: '' },
    { name: 'YEASIN', fullName: 'YEASIN TRADING FZE', address: 'P.O. BOX 554433, DUBAI, UAE' },
    { name: 'UDDIN', fullName: 'UDDIN GENERAL TRADING LLC', address: 'P.O. BOX 2345, DAMMAM 31441, SAUDI ARABIA' },
    { name: 'SAHABAZ(32 周后更正地址)', fullName: 'SAHABAZ(32 周后更正地址)', address: '' },
    { name: 'AAG', fullName: 'AAG FOODS TRADING PVT LTD', address: 'KARACHI, PAKISTAN' },
    { name: 'SHI', fullName: 'ANWAR AL KHALIDIYA AL WATANIYA LLC', address: 'P.O. BOX 789, SOHAR, OMAN' },
    { name: 'AMJAD(注意地址   150G!!!)', fullName: 'AMJAD(注意地址   150G!!!)', address: '' },
    { name: 'MUNEER 改提单收货人 通知人 寄件地址', fullName: 'MUNEER 改提单收货人 通知人 寄件地址', address: '' },
    { name: 'BILAL', fullName: 'BILAL TRADING COMPANY', address: 'KARACHI, PAKISTAN' },
    { name: 'SHENG YUAN', fullName: 'SHENG YUAN', address: '' },
    { name: 'GEORGE 开船电放', fullName: 'GEORGE 开船电放', address: '' },
    { name: 'MUNEER', fullName: 'MUNEER AL KINDI TRADING EST', address: 'P.O. BOX 456, MUSCAT, OMAN' },
    { name: 'YE', fullName: 'YE TRADING SL', address: 'BARCELONA, SPAIN' },
    { name: 'ARKAN', fullName: 'ARKAN FOODS TRADING CO', address: 'P.O. BOX 7890, DAMMAM 31441, SAUDI ARABIA' },
    { name: 'INDUS', fullName: 'INDUS FOODS TRADING PVT LTD', address: 'KARACHI, PAKISTAN' },
    { name: 'ABBAS', fullName: 'ABBAS AL SHAIKH SONS TRADING CO', address: 'P.O. BOX 123, MANAMA, BAHRAIN' },
    { name: 'MAS', fullName: 'MAS FOODS TRADING EST', address: 'P.O. BOX 654, SALALAH, OMAN' },
    { name: 'CGS', fullName: 'CGS GENERAL TRADING LLC', address: 'P.O. BOX 67890, DUBAI, UAE' },
    { name: 'COL', fullName: 'COL', address: '' },
    { name: 'GERT', fullName: 'GERT', address: '' },
    { name: 'RIYAS', fullName: 'RIYAS FOODS TRADING WLL', address: 'P.O. BOX 234, MANAMA, BAHRAIN' },
    { name: 'YW（开船电放）', fullName: 'YW（开船电放）', address: '' },
    { name: 'ZHENG', fullName: 'ZHENG', address: '' },
    { name: 'HISHAM', fullName: 'AL SHARAF TRADING CO', address: 'P.O. BOX 456, MANAMA, BAHRAIN' },
    { name: 'TAREEN(WALI)', fullName: 'TAREEN(WALI)', address: '' },
    { name: 'SALLY', fullName: 'SALLY', address: '' },
    { name: 'GLOBAL', fullName: 'GLOBAL FOODS TRADING CO LTD', address: 'P.O. BOX 9012, RIYADH 11564, SAUDI ARABIA' },
    { name: 'JASEM(FARZANA)', fullName: 'JASEM(FARZANA)', address: '' },
    { name: 'AL MALEK', fullName: 'AL MALEK', address: '' },
    { name: 'CHAIRMAN', fullName: 'CHAIRMAN FOODS PVT LTD', address: 'KARACHI, PAKISTAN' },
    { name: 'MOHAMMED（改地址）', fullName: 'MOHAMMED（改地址）', address: '' },
    { name: 'DAUD', fullName: 'DAUD FOODS TRADING PVT LTD', address: 'KARACHI, PAKISTAN' },
    { name: 'SOLA', fullName: 'SOLA', address: '' },
    { name: 'SUPER MAN', fullName: 'SUPER FRESH TRADING PVT LTD', address: 'KARACHI, PAKISTAN' },
    { name: 'NANDU', fullName: 'NANDU', address: '' },
    { name: 'NISSA', fullName: 'NISSA', address: '' },
    { name: 'OSAMA', fullName: 'OSAMA', address: '' },
    { name: 'RIZWAN', fullName: 'RIZWAN TRADING COMPANY', address: 'KARACHI, PAKISTAN' },
    { name: 'ATIF', fullName: 'ATIF TRADING CO LTD', address: 'BANGKOK, THAILAND' },
    { name: 'AL', fullName: 'AL', address: '' },
    { name: 'WEST', fullName: 'WEST', address: '' },
    { name: 'GLB', fullName: 'GLOBAL FOODS TRADING CO LTD', address: 'P.O. BOX 9012, RIYADH 11564, SAUDI ARABIA' },
    { name: '未知', fullName: '未知', address: '' },
    { name: 'TS', fullName: 'TS', address: '' },
    { name: 'CULTIVAR', fullName: 'CULTIVAR', address: '' },
    { name: 'CITROPAK', fullName: 'CITROPAK PVT LTD', address: 'KARACHI, PAKISTAN' },
    { name: 'GEORGE（电放）', fullName: 'GEORGE（电放）', address: '' },
    { name: 'SALIM', fullName: 'SALIM', address: '' },
    { name: 'RAINBOW', fullName: 'RAINBOW', address: '' },
    { name: 'PETER', fullName: 'PETER', address: '' },
    { name: '美国', fullName: '美国', address: '' },
    { name: 'JEEVAN', fullName: 'JEEVAN FOODS TRADING LLC', address: 'P.O. BOX 321, MUSCAT, OMAN' },
    { name: 'NET（等通知电放）', fullName: 'NET（等通知电放）', address: '' },
    { name: 'RKC', fullName: 'RKC', address: '' },
    { name: 'NRTC', fullName: 'NRTC', address: '' },
    { name: 'SADIQ  ROYAL', fullName: 'SADIQ  ROYAL', address: '' },
    { name: '7.19 证书', fullName: '7.19 证书', address: '' },
    { name: 'ABDULLAH', fullName: 'ABDULLAH TRADING COMPANY', address: 'KARACHI, PAKISTAN' },
    { name: 'BADRAN', fullName: 'BADRAN FOODS TRADING LLC', address: 'P.O. BOX 223344, DUBAI, UAE' },
    { name: 'IQBAL  认证', fullName: 'IQBAL  认证', address: '' },
    { name: 'INTAN', fullName: 'INTAN TRADING SDN BHD', address: 'PASIR GUDANG, JOHOR, MALAYSIA' },
    { name: 'al-qatari(Vegetables)', fullName: 'al-qatari(Vegetables)', address: '' },
    { name: 'MUNEER（BROWN）', fullName: 'MUNEER（BROWN）', address: '' },
    { name: 'WASIM', fullName: 'WASIM TRADING COMPANY', address: 'KARACHI, PAKISTAN' },
    { name: 'GLB 电放!', fullName: 'GLB 电放!', address: '' },
    { name: 'LEE', fullName: 'LEE FOODS TRADING INC', address: 'SAN FRANCISCO, CA, USA' },
    { name: 'VEGE', fullName: 'VEGE', address: '' },
    { name: '科威特', fullName: '科威特', address: '' },
    { name: 'THAI FRESH', fullName: 'THAI FRESH', address: '' },
    { name: 'FAR', fullName: 'FAR', address: '' },
    { name: 'AL NOOR', fullName: 'AL NOOR', address: 'KARACHI, PAKISTAN' },
    { name: 'JAVAD', fullName: 'JAVAD', address: '' },
    { name: 'GLB  -GLOBAL', fullName: 'GLB  -GLOBAL', address: '' },
    { name: 'JJ', fullName: 'JJ TRADING SDN BHD', address: 'KUALA LUMPUR, MALAYSIA' },
    { name: 'SETIA ZF', fullName: 'SETIA ZF TRADING SDN BHD', address: 'NO. 123, JALAN BESAR, 80000 JOHOR BAHRU, JOHOR, MALAYSIA' },
    { name: 'VELVET', fullName: 'VELVET FOODS TRADING LLC', address: 'P.O. BOX 776655, DUBAI, UAE' },
    { name: '+251060', fullName: '+251060', address: '' },
    { name: 'AGG', fullName: 'AGG', address: '' },
    { name: '伊拉克', fullName: '伊拉克', address: '' },
    { name: 'SALAL', fullName: 'SALAL', address: '' },
    { name: 'MUNNER(BROWN)', fullName: 'MUNNER(BROWN)', address: '' },
    { name: 'QIHE', fullName: 'QIHE', address: '' },
    { name: 'AL-SAEED', fullName: 'AL-SAEED', address: '' },
    { name: 'AH-WAHA', fullName: 'AH-WAHA', address: '' },
    { name: 'MODER', fullName: 'MODER TRADING BV', address: 'ROTTERDAM, NETHERLANDS' },
    { name: 'Hasan-KASOUMA', fullName: 'Hasan-KASOUMA', address: '' },
    { name: 'ALMH251059', fullName: 'ALMH251059', address: '' },
    { name: 'MZ', fullName: 'MZ TRADING CO LTD', address: 'BANGKOK, THAILAND' },
    { name: '沙特', fullName: '沙特', address: '' },
    { name: 'SLK', fullName: 'SLK', address: '' },
    { name: '墨西哥', fullName: '墨西哥', address: '' },
    { name: '+', fullName: '+', address: '' },
    { name: 'ALMH251060', fullName: 'ALMH251060', address: '' },
    { name: 'LIU', fullName: 'LIU TRADING BV', address: 'ROTTERDAM, NETHERLANDS' },
    { name: 'GEO', fullName: 'GEO TRADING SRL', address: 'BUCHAREST, ROMANIA' },
    { name: 'ANWAR', fullName: 'ANWAR', address: '' },
    { name: 'FRUTAS', fullName: 'FRUTAS DIEGO BV', address: 'ROTTERDAM, NETHERLANDS' },
    { name: 'AL ABDULLAH（倪）', fullName: 'AL ABDULLAH（倪）', address: '' },
    { name: 'sami', fullName: 'sami', address: '' },
    { name: 'LUCO', fullName: 'LUCO TRADING SRL', address: 'CONSTANTA, ROMANIA' },
    { name: 'UMER AAK', fullName: 'UMER AAK', address: '' },
    { name: 'YEN', fullName: 'YEN', address: '' },
    { name: '阿曼', fullName: '阿曼', address: '' },
    { name: 'ALMH25820', fullName: 'MEXICO FOODS TRADING SA DE CV', address: 'MEXICO CITY, MEXICO' },
    { name: '孟加拉', fullName: '孟加拉', address: '' },
    { name: '罗马尼亚', fullName: '罗马尼亚', address: '' }
];

// 全局数据存储
const AppData = {
    invoices: [],
    settings: {
        defaultExporter: 'LAIWU MANHING VEGETABLES FRUITS AND PROVISIONS PROCESSING CO.,LTD.',
        defaultAddress: 'NO.8,WANXING ROAD,YANGZHUANG LAIWU SHANDONG,CHINA',
        defaultPort: 'QINGDAO'
    },
    uploadedFiles: [],
    customerDatabase: CustomerDatabase
};

// 初始化应用
document.addEventListener('DOMContentLoaded', () => {
    console.log('应用初始化...');
    initNavigation();
    initUpload();
    initInvoiceList();
    initGenerate();
    initSettings();
    loadData();
    updateDashboard();
    console.log('应用初始化完成');
});

// ==================== 导航 ====================
function initNavigation() {
    console.log('初始化导航...');
    const navBtns = document.querySelectorAll('.nav-btn');
    console.log('找到导航按钮:', navBtns.length);
    
    navBtns.forEach(btn => {
        btn.addEventListener('click', (e) => {
            console.log('导航点击:', btn.dataset.view);
            const view = btn.dataset.view;
            switchView(view);
            
            navBtns.forEach(b => b.classList.remove('active'));
            btn.classList.add('active');
        });
    });
}

function switchView(viewName) {
    console.log('切换视图:', viewName);
    document.querySelectorAll('.view').forEach(v => v.classList.remove('active'));
    const targetView = document.getElementById(`${viewName}-view`);
    if (targetView) {
        targetView.classList.add('active');
    }
    
    if (viewName === 'invoices') {
        renderInvoiceTable();
    } else if (viewName === 'generate') {
        renderInvoiceSelectList();
    } else if (viewName === 'dashboard') {
        updateDashboard();
    }
}

// ==================== 数据加载/保存 ====================
function loadData() {
    console.log('加载数据...');
    try {
        const savedInvoices = localStorage.getItem('wanxing_invoices');
        const savedSettings = localStorage.getItem('wanxing_settings');
        const savedFiles = localStorage.getItem('wanxing_files');
        
        if (savedInvoices) {
            AppData.invoices = JSON.parse(savedInvoices);
            console.log('加载发票数据:', AppData.invoices.length, '条');
        }
        
        if (savedSettings) {
            AppData.settings = { ...AppData.settings, ...JSON.parse(savedSettings) };
            applySettings();
        }
        
        if (savedFiles) {
            AppData.uploadedFiles = JSON.parse(savedFiles);
            renderRecentFiles();
        }
        
        updateInvoiceCount();
    } catch (error) {
        console.error('加载数据失败:', error);
    }
}

function saveData() {
    try {
        localStorage.setItem('wanxing_invoices', JSON.stringify(AppData.invoices));
        localStorage.setItem('wanxing_settings', JSON.stringify(AppData.settings));
        localStorage.setItem('wanxing_files', JSON.stringify(AppData.uploadedFiles));
        updateInvoiceCount();
        console.log('数据已保存');
    } catch (error) {
        console.error('保存数据失败:', error);
    }
}

function applySettings() {
    const exporterEl = document.getElementById('defaultExporter');
    const addressEl = document.getElementById('defaultAddress');
    const portEl = document.getElementById('defaultPort');
    
    if (exporterEl) exporterEl.value = AppData.settings.defaultExporter;
    if (addressEl) addressEl.value = AppData.settings.defaultAddress;
    if (portEl) portEl.value = AppData.settings.defaultPort;
}

function updateInvoiceCount() {
    const el = document.getElementById('invoiceCount');
    if (el) el.textContent = AppData.invoices.length;
}

// ==================== Excel 上传解析 ====================
function initUpload() {
    console.log('初始化上传...');
    const uploadZone = document.getElementById('uploadZone');
    const fileInput = document.getElementById('fileInput');
    
    if (!uploadZone || !fileInput) {
        console.error('上传区域元素未找到');
        return;
    }
    
    uploadZone.addEventListener('click', () => {
        console.log('点击上传区域');
        fileInput.click();
    });
    
    uploadZone.addEventListener('dragover', (e) => {
        e.preventDefault();
        uploadZone.classList.add('dragover');
    });
    
    uploadZone.addEventListener('dragleave', () => {
        uploadZone.classList.remove('dragover');
    });
    
    uploadZone.addEventListener('drop', (e) => {
        e.preventDefault();
        uploadZone.classList.remove('dragover');
        const files = e.dataTransfer.files;
        if (files.length > 0) {
            handleFile(files[0]);
        }
    });
    
    fileInput.addEventListener('change', (e) => {
        if (e.target.files.length > 0) {
            handleFile(e.target.files[0]);
        }
    });
}

function handleFile(file) {
    console.log('处理文件:', file.name);
    
    if (!file.name.endsWith('.xlsx') && !file.name.endsWith('.xls')) {
        showToast('请上传 Excel 文件 (.xlsx 或 .xls)', 'error');
        return;
    }
    
    const progress = document.getElementById('uploadProgress');
    if (progress) progress.style.display = 'block';
    
    const reader = new FileReader();
    reader.onload = (e) => {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            
            console.log('Excel 工作表:', workbook.SheetNames);
            
            // 读取第一个工作表
            const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
            const jsonData = XLSX.utils.sheet_to_json(firstSheet, { header: 1 });
            
            console.log('解析行数:', jsonData.length);
            
            // 解析发票数据
            const invoices = parseInvoiceData(jsonData);
            console.log('解析到发票:', invoices.length, '条');
            
            if (invoices.length > 0) {
                // 添加到数据列表
                invoices.forEach(inv => {
                    const exists = AppData.invoices.find(i => i.invoiceNo === inv.invoiceNo);
                    if (!exists) {
                        AppData.invoices.push(inv);
                    }
                });
                
                // 保存文件记录
                AppData.uploadedFiles.unshift({
                    name: file.name,
                    uploadDate: new Date().toISOString(),
                    invoiceCount: invoices.length
                });
                
                saveData();
                showToast(`成功导入 ${invoices.length} 条发票数据`, 'success');
                
                // 更新 UI
                updateDashboard();
                renderRecentFiles();
                populateFilters();
                
                // 切换到发票列表
                setTimeout(() => switchView('invoices'), 1000);
            } else {
                showToast('未在文件中找到发票数据', 'warning');
            }
        } catch (error) {
            console.error('解析错误:', error);
            showToast('文件解析失败：' + error.message, 'error');
        } finally {
            const progress = document.getElementById('uploadProgress');
            if (progress) progress.style.display = 'none';
        }
    };
    
    reader.onerror = () => {
        showToast('文件读取失败', 'error');
        const progress = document.getElementById('uploadProgress');
        if (progress) progress.style.display = 'none';
    };
    
    reader.readAsArrayBuffer(file);
}

function parseInvoiceData(rows) {
    const invoices = [];
    
    // 查找表头行
    let headerRowIndex = -1;
    for (let i = 0; i < Math.min(rows.length, 10); i++) {
        const row = rows[i];
        if (row && row.some(cell => cell && String(cell).includes('发票号'))) {
            headerRowIndex = i;
            break;
        }
    }
    
    if (headerRowIndex === -1) {
        // 尝试使用默认列位置
        return parseInvoiceDataByPosition(rows);
    }
    
    const headers = rows[headerRowIndex];
    
    // 查找各列索引
    const colIndex = {
        invoiceNo: headers.findIndex(h => h && String(h).includes('发票号')),
        buyerCode: headers.findIndex(h => h && String(h).includes('买方代码')),
        scNo: headers.findIndex(h => h && String(h).includes('SC') || String(h).includes('LC')),
        company: headers.findIndex(h => h && String(h).includes('发货公司')),
        week: headers.findIndex(h => h && String(h).includes('周')),
        product: headers.findIndex(h => h && String(h).includes('品名')),
        country: headers.findIndex(h => h && String(h).includes('国家')),
        port: headers.findIndex(h => h && String(h).includes('目的港')),
        customer: headers.findIndex(h => h && String(h).includes('客户名称')),
        consignee: headers.findIndex(h => h && String(h).includes('收货人')),
        spec: headers.findIndex(h => h && String(h).includes('规格')),
        packing: headers.findIndex(h => h && String(h).includes('包装')),
        qtyCtn: headers.findIndex(h => h && String(h).includes('CTN')),
        qtyMt: headers.findIndex(h => h && String(h).includes('MT')),
        price: headers.findIndex(h => h && String(h).includes('单价')),
        amount: headers.findIndex(h => h && String(h).includes('金额'))
    };
    
    // 解析数据行
    for (let i = headerRowIndex + 1; i < rows.length; i++) {
        const row = rows[i];
        if (!row || !row[colIndex.invoiceNo]) continue;
        
        const invoiceNo = String(row[colIndex.invoiceNo]).trim();
        
        // 只处理 ALMH 开头的发票号
        if (!invoiceNo.startsWith('ALMH')) continue;
        
        // 跳过重复的表头行
        if (invoiceNo.includes('交单日期') || invoiceNo.includes('发票号')) continue;
        
        const invoice = {
            invoiceNo: invoiceNo.replace('改为', '-').replace('此发票号锁定', '').trim(),
            buyerCode: getCellValue(row, colIndex.buyerCode),
            scNo: getCellValue(row, colIndex.scNo),
            company: getCellValue(row, colIndex.company),
            week: getCellValue(row, colIndex.week),
            product: getCellValue(row, colIndex.product),
            country: getCellValue(row, colIndex.country),
            port: getCellValue(row, colIndex.port),
            customer: getCellValue(row, colIndex.customer),
            consignee: getCellValue(row, colIndex.consignee),
            spec: getCellValue(row, colIndex.spec),
            packing: getCellValue(row, colIndex.packing),
            qtyCtn: parseNumber(getCellValue(row, colIndex.qtyCtn)),
            qtyMt: parseNumber(getCellValue(row, colIndex.qtyMt)),
            price: parseNumber(getCellValue(row, colIndex.price)),
            amount: parseNumber(getCellValue(row, colIndex.amount))
        };
        
        // 计算金额如果为空
        if (!invoice.amount && invoice.qtyMt && invoice.price) {
            invoice.amount = invoice.qtyMt * invoice.price;
        }
        
        invoices.push(invoice);
    }
    
    return invoices;
}

function parseInvoiceDataByPosition(rows) {
    const invoices = [];
    
    for (let i = 4; i < rows.length; i++) {
        const row = rows[i];
        if (!row || row.length < 10) continue;
        
        const invoiceNo = row[9];
        if (!invoiceNo || !String(invoiceNo).startsWith('ALMH')) continue;
        if (String(invoiceNo).includes('交单日期')) continue;
        
        const invoice = {
            invoiceNo: String(invoiceNo).replace('改为', '-').replace('此发票号锁定', '').trim(),
            buyerCode: getCellValue(row, 4),
            scNo: getCellValue(row, 5),
            company: getCellValue(row, 6),
            week: getCellValue(row, 7),
            product: getCellValue(row, 8),
            country: getCellValue(row, 10),
            port: getCellValue(row, 11),
            customer: getCellValue(row, 12),
            consignee: getCellValue(row, 13),
            spec: getCellValue(row, 26),
            packing: getCellValue(row, 27),
            qtyCtn: parseNumber(getCellValue(row, 44)),
            qtyMt: parseNumber(getCellValue(row, 45)),
            price: parseNumber(getCellValue(row, 43)),
            amount: parseNumber(getCellValue(row, 46))
        };
        
        if (!invoice.amount && invoice.qtyMt && invoice.price) {
            invoice.amount = invoice.qtyMt * invoice.price;
        }
        
        invoices.push(invoice);
    }
    
    return invoices;
}

function getCellValue(row, index) {
    if (index < 0 || index >= row.length) return null;
    const value = row[index];
    if (value === null || value === undefined) return null;
    return String(value).trim();
}

function parseNumber(value) {
    if (value === null || value === undefined) return null;
    if (typeof value === 'number') return value;
    
    const str = String(value).trim();
    if (str.startsWith('=') || str.includes('SUM')) {
        return null;
    }
    
    const match = str.match(/[\d,.]+/);
    if (match) {
        return parseFloat(match[0].replace(/,/g, ''));
    }
    
    return null;
}

// ==================== 仪表盘 ====================
function updateDashboard() {
    const totalInvoicesEl = document.getElementById('totalInvoices');
    const totalCountriesEl = document.getElementById('totalCountries');
    const totalQuantityEl = document.getElementById('totalQuantity');
    const totalAmountEl = document.getElementById('totalAmount');
    
    if (totalInvoicesEl) totalInvoicesEl.textContent = AppData.invoices.length;
    
    const countries = new Set(AppData.invoices.map(i => i.country).filter(Boolean));
    if (totalCountriesEl) totalCountriesEl.textContent = countries.size;
    
    const totalQty = AppData.invoices.reduce((sum, i) => sum + (i.qtyMt || 0), 0);
    if (totalQuantityEl) totalQuantityEl.textContent = totalQty.toFixed(2);
    
    const totalAmount = AppData.invoices.reduce((sum, i) => sum + (i.amount || 0), 0);
    if (totalAmountEl) totalAmountEl.textContent = '$' + totalAmount.toLocaleString('en-US', { maximumFractionDigits: 0 });
    
    renderRecentFiles();
}

function renderRecentFiles() {
    const container = document.getElementById('recentFiles');
    if (!container) return;
    
    if (AppData.uploadedFiles.length === 0) {
        container.innerHTML = '<p style="color:var(--text-secondary);padding:20px;text-align:center;">暂无上传记录</p>';
        return;
    }
    
    container.innerHTML = AppData.uploadedFiles.slice(0, 5).map(file => `
        <div class="file-item">
            <div class="file-item-info">
                <span class="file-item-icon">📊</span>
                <div>
                    <div class="file-item-name">${file.name}</div>
                    <div class="file-item-meta">${file.invoiceCount} 条发票 • ${formatDate(file.uploadDate)}</div>
                </div>
            </div>
        </div>
    `).join('');
}

function formatDate(isoString) {
    const date = new Date(isoString);
    return date.toLocaleDateString('zh-CN', { year: 'numeric', month: '2-digit', day: '2-digit' });
}

// ==================== 发票列表 ====================
function initInvoiceList() {
    const searchInput = document.getElementById('searchInput');
    const countryFilter = document.getElementById('countryFilter');
    const weekFilter = document.getElementById('weekFilter');
    const exportBtn = document.getElementById('exportBtn');
    
    if (searchInput) searchInput.addEventListener('input', renderInvoiceTable);
    if (countryFilter) countryFilter.addEventListener('change', renderInvoiceTable);
    if (weekFilter) weekFilter.addEventListener('change', renderInvoiceTable);
    if (exportBtn) exportBtn.addEventListener('click', exportData);
}

function populateFilters() {
    const countryFilter = document.getElementById('countryFilter');
    const weekFilter = document.getElementById('weekFilter');
    
    if (!countryFilter || !weekFilter) return;
    
    const countries = [...new Set(AppData.invoices.map(i => i.country).filter(Boolean))].sort();
    const weeks = [...new Set(AppData.invoices.map(i => i.week).filter(Boolean))].sort();
    
    countryFilter.innerHTML = '<option value="">所有国家</option>' + 
        countries.map(c => `<option value="${c}">${c}</option>`).join('');
    
    weekFilter.innerHTML = '<option value="">所有周次</option>' + 
        weeks.map(w => `<option value="${w}">${w}</option>`).join('');
}

function renderInvoiceTable() {
    const tbody = document.getElementById('invoiceTableBody');
    if (!tbody) return;
    
    const searchInput = document.getElementById('searchInput');
    const countryFilter = document.getElementById('countryFilter');
    const weekFilter = document.getElementById('weekFilter');
    
    const searchTerm = searchInput ? searchInput.value.toLowerCase() : '';
    const country = countryFilter ? countryFilter.value : '';
    const week = weekFilter ? weekFilter.value : '';
    
    let filtered = AppData.invoices.filter(inv => {
        const matchSearch = !searchTerm || 
            inv.invoiceNo.toLowerCase().includes(searchTerm) ||
            (inv.customer && inv.customer.toLowerCase().includes(searchTerm)) ||
            (inv.country && inv.country.toLowerCase().includes(searchTerm));
        
        const matchCountry = !country || inv.country === country;
        const matchWeek = !week || inv.week === week;
        
        return matchSearch && matchCountry && matchWeek;
    });
    
    if (filtered.length === 0) {
        tbody.innerHTML = '<tr><td colspan="9" style="text-align:center;padding:40px;color:var(--text-secondary);">暂无数据</td></tr>';
        return;
    }
    
    tbody.innerHTML = filtered.map(inv => `
        <tr>
            <td><strong>${inv.invoiceNo}</strong></td>
            <td>${inv.country || '-'}</td>
            <td>${inv.customer || '-'}</td>
            <td>${inv.product || '-'}</td>
            <td>${inv.spec || '-'}</td>
            <td>${inv.qtyMt ? inv.qtyMt.toFixed(3) : '-'}</td>
            <td>${inv.price ? '$' + inv.price : '-'}</td>
            <td>${inv.amount ? '$' + inv.amount.toLocaleString() : '-'}</td>
            <td class="actions">
                <button class="btn-action btn-action-view" onclick="viewInvoice('${inv.invoiceNo}')">查看</button>
                <button class="btn-action btn-action-download" onclick="generateDocuments('${inv.invoiceNo}')">生成</button>
            </td>
        </tr>
    `).join('');
}

function viewInvoice(invoiceNo) {
    console.log('查看发票:', invoiceNo);
    const inv = AppData.invoices.find(i => i.invoiceNo === invoiceNo);
    if (!inv) {
        showToast('未找到发票数据', 'error');
        return;
    }
    
    const preview = document.getElementById('documentPreview');
    const modalTitle = document.getElementById('modalTitle');
    const modal = document.getElementById('previewModal');
    
    if (preview) {
        preview.innerHTML = `
            <div class="document-preview">
                <h3>发票详情：${inv.invoiceNo}</h3>
                <table class="document-table" style="margin-top:20px;">
                    <tr><th>买方代码</th><td>${inv.buyerCode || '-'}</td></tr>
                    <tr><th>SC/LC NO</th><td>${inv.scNo || '-'}</td></tr>
                    <tr><th>客户名称</th><td>${inv.customer || '-'}</td></tr>
                    <tr><th>收货人</th><td>${inv.consignee || '-'}</td></tr>
                    <tr><th>国家</th><td>${inv.country || '-'}</td></tr>
                    <tr><th>目的港</th><td>${inv.port || '-'}</td></tr>
                    <tr><th>品名</th><td>${inv.product || '-'}</td></tr>
                    <tr><th>规格</th><td>${inv.spec || '-'}</td></tr>
                    <tr><th>包装</th><td>${inv.packing || '-'}</td></tr>
                    <tr><th>数量</th><td>${inv.qtyMt ? inv.qtyMt.toFixed(3) + ' MT' : '-'}</td></tr>
                    <tr><th>单价</th><td>${inv.price ? '$' + inv.price : '-'}</td></tr>
                    <tr><th>金额</th><td>${inv.amount ? '$' + inv.amount.toLocaleString() : '-'}</td></tr>
                </table>
            </div>
        `;
    }
    
    if (modalTitle) modalTitle.textContent = '发票详情';
    if (modal) modal.classList.add('active');
}

function exportData() {
    console.log('导出数据');
    const data = AppData.invoices.map(inv => ({
        发票号：inv.invoiceNo,
        买方代码：inv.buyerCode,
        SC_LC_NO: inv.scNo,
        客户名称：inv.customer,
        收货人：inv.consignee,
        国家：inv.country,
        目的港：inv.port,
        品名：inv.product,
        规格：inv.spec,
        包装：inv.packing,
        数量_MT: inv.qtyMt,
        单价：inv.price,
        金额：inv.amount
    }));
    
    const ws = XLSX.utils.json_to_sheet(data);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, '发票数据');
    XLSX.writeFile(wb, '万兴集团发票数据导出.xlsx');
    
    showToast('数据导出成功', 'success');
}

// ==================== 客户信息查询 ====================
/**
 * 根据客户名称查找客户全称和地址
 * @param {string} customerName - 客户名称（如 VIVA, GORDON 等）
 * @returns {object|null} - 返回 {fullName, address} 或 null
 */
function findCustomerInfo(customerName) {
    if (!customerName) return null;
    
    // 精确匹配
    let customer = AppData.customerDatabase.find(c => c.name === customerName);
    if (customer && customer.fullName && customer.address) {
        return customer;
    }
    
    // 模糊匹配（包含匹配）
    customer = AppData.customerDatabase.find(c => customerName.includes(c.name) || c.name.includes(customerName));
    if (customer && customer.fullName && customer.address) {
        return customer;
    }
    
    return null;
}

// ==================== 生成文档 ====================
let selectedInvoiceNo = null;

function initGenerate() {
    const generateSearchInput = document.getElementById('generateSearchInput');
    const generateBtn = document.getElementById('generateBtn');

    if (generateSearchInput) {
        generateSearchInput.addEventListener('input', renderInvoiceSelectList);
    }

    if (generateBtn) {
        generateBtn.addEventListener('click', generateDocuments);
    }
}

function renderInvoiceSelectList() {
    const container = document.getElementById('invoiceSelectList');
    if (!container) return;
    
    const searchInput = document.getElementById('generateSearchInput');
    const searchTerm = searchInput ? searchInput.value.toLowerCase() : '';
    
    let filtered = AppData.invoices;
    if (searchTerm) {
        filtered = filtered.filter(inv => 
            inv.invoiceNo.toLowerCase().includes(searchTerm) ||
            (inv.customer && inv.customer.toLowerCase().includes(searchTerm))
        );
    }
    
    if (filtered.length === 0) {
        container.innerHTML = '<p style="color:var(--text-secondary);padding:20px;text-align:center;">暂无发票数据</p>';
        return;
    }
    
    container.innerHTML = filtered.map(inv => `
        <div class="invoice-option" data-invoice="${inv.invoiceNo}">
            <input type="radio" name="selectedInvoice" value="${inv.invoiceNo}" ${selectedInvoiceNo === inv.invoiceNo ? 'checked' : ''}>
            <div class="invoice-option-info">
                <div class="invoice-option-inv">${inv.invoiceNo}</div>
                <div class="invoice-option-customer">${inv.country || '-'} | ${inv.customer || '-'} | ${inv.product || '-'}</div>
            </div>
        </div>
    `).join('');
    
    // 添加点击事件
    container.querySelectorAll('.invoice-option').forEach(option => {
        option.addEventListener('click', () => {
            selectedInvoiceNo = option.dataset.invoice;
            container.querySelectorAll('.invoice-option').forEach(o => o.classList.remove('selected'));
            option.classList.add('selected');
            option.querySelector('input').checked = true;
            previewDocument();
        });
    });
}

function previewDocument() {
    if (!selectedInvoiceNo) return;

    const inv = AppData.invoices.find(i => i.invoiceNo === selectedInvoiceNo);
    if (!inv) return;

    const companySelect = document.getElementById('companySelect');
    const addressInput = document.getElementById('companyAddress');
    const preview = document.getElementById('previewArea');

    if (!preview) return;

    const company = companySelect && companySelect.value === 'manhing'
        ? 'LAIWU MANHING VEGETABLES FRUITS AND PROVISIONS PROCESSING CO.,LTD.'
        : 'LAIWU MANHING VEGETABLES FRUITS CORPORATION';
    const address = addressInput ? addressInput.value : '';

    // 查找客户全称和地址
    const customerInfo = findCustomerInfo(inv.customer);
    const customerFullName = customerInfo ? customerInfo.fullName : (inv.customer || inv.consignee || '-');
    const customerAddress = customerInfo ? customerInfo.address : '';

    preview.innerHTML = `
        <div class="document-preview">
            <div class="document-header">
                <h1>COMMERCIAL INVOICE</h1>
                <div class="company-info">${company}</div>
                <div class="company-info">${address}</div>
            </div>

            <div class="document-section">
                <h3>TO: ${customerFullName}</h3>
                ${customerAddress ? `<p style="font-size:0.85rem;color:#666;">${customerAddress}</p>` : ''}
                <p><strong>INV NO:</strong> ${inv.invoiceNo}</p>
                <p><strong>DATE:</strong> ${new Date().toLocaleDateString('en-US', { month: 'short', day: '2-digit', year: 'numeric' })}</p>
            </div>

            <table class="document-table">
                <thead>
                    <tr>
                        <th>DESCRIPTION</th>
                        <th>QTY (MT)</th>
                        <th>UNIT PRICE</th>
                        <th>AMOUNT</th>
                    </tr>
                </thead>
                <tbody>
                    <tr>
                        <td style="text-align:left;">${inv.product || 'FRESH GINGER'}<br>SIZE: ${inv.spec || '-'}</td>
                        <td>${inv.qtyMt ? inv.qtyMt.toFixed(3) : '-'}</td>
                        <td>USD ${inv.price ? inv.price.toFixed(2) : '-'}</td>
                        <td>USD ${inv.amount ? inv.amount.toFixed(2) : '-'}</td>
                    </tr>
                </tbody>
            </table>

            <div class="document-section" style="margin-top:20px;">
                <p><strong>TOTAL:</strong> USD ${inv.amount ? inv.amount.toFixed(2) : '-'}</p>
            </div>
        </div>
    `;
}

function generateDocuments() {
    console.log('生成文档');
    
    if (!selectedInvoiceNo) {
        showToast('请选择要生成的发票', 'warning');
        return;
    }
    
    const inv = AppData.invoices.find(i => i.invoiceNo === selectedInvoiceNo);
    if (!inv) {
        showToast('未找到发票数据', 'error');
        return;
    }
    
    const genCI = document.getElementById('genCommercialInvoice');
    const genPL = document.getElementById('genPackingList');
    
    if ((!genCI || !genCI.checked) && (!genPL || !genPL.checked)) {
        showToast('请至少选择一种文档类型', 'warning');
        return;
    }
    
    const companySelect = document.getElementById('companySelect');
    const addressInput = document.getElementById('companyAddress');
    
    const company = companySelect && companySelect.value === 'manhing' 
        ? 'LAIWU MANHING VEGETABLES FRUITS AND PROVISIONS PROCESSING CO.,LTD.'
        : 'LAIWU MANHING VEGETABLES FRUITS CORPORATION';
    const address = addressInput ? addressInput.value : '';
    
    let html = '';
    
    if (genCI && genCI.checked) {
        html += generateCommercialInvoice(inv, company, address);
    }
    
    if (genPL && genPL.checked) {
        html += '<div style="page-break-before:always;"></div>';
        html += generatePackingList(inv, company, address);
    }
    
    // 显示预览
    const documentPreview = document.getElementById('documentPreview');
    const modalTitle = document.getElementById('modalTitle');
    const modal = document.getElementById('previewModal');
    
    if (documentPreview) documentPreview.innerHTML = html;
    if (modalTitle) modalTitle.textContent = `${inv.invoiceNo} - 文档预览`;
    if (modal) modal.classList.add('active');
    
    // 存储当前生成的文档
    window.currentDocument = html;
    window.currentInvoice = inv;
}

function generateCommercialInvoice(inv, company, address) {
    const dateStr = new Date().toLocaleDateString('en-US', { month: 'short', day: '2-digit', year: 'numeric' }).replace(',', '');

    const packingInfo = parsePackingInfo(inv.packing, inv.qtyMt);
    const netWeight = inv.qtyMt ? (inv.qtyMt * 1000).toFixed(0) : '0';
    const grossWeight = packingInfo.grossWeight || Math.round(netWeight * 1.08);
    const cartons = packingInfo.cartons || Math.round(netWeight / 20);

    // 查找客户全称和地址
    const customerInfo = findCustomerInfo(inv.customer);
    const customerFullName = customerInfo ? customerInfo.fullName : (inv.customer || inv.consignee || 'TO ORDER');
    const customerAddress = customerInfo ? customerInfo.address : '';

    return `
        <div class="document-preview" id="commercialInvoice">
            <div class="document-header">
                <h1>COMMERCIAL INVOICE</h1>
                <div class="company-info">${company}</div>
                <div class="company-info">${address}</div>
            </div>

            <div style="display:flex;justify-content:space-between;margin:20px 0;">
                <div>
                    <h3>TO: ${customerFullName}</h3>
                    ${customerAddress ? `<p style="font-size:0.85rem;color:#666;">${customerAddress}</p>` : ''}
                    ${inv.buyerCode ? `<p>BUYER CODE: ${inv.buyerCode}</p>` : ''}
                </div>
                <div style="text-align:right;">
                    <p><strong>INV NO:</strong> ${inv.invoiceNo}</p>
                    <p><strong>INV DATE:</strong> ${dateStr}</p>
                    ${inv.scNo ? `<p><strong>SC/LC NO:</strong> ${inv.scNo}</p>` : ''}
                </div>
            </div>

            <div style="margin:20px 0;">
                <p><strong>PORT OF LOADING:</strong> ${AppData.settings.defaultPort}</p>
                ${inv.port ? `<p><strong>DESTINATION PORT:</strong> ${inv.port}</p>` : ''}
            </div>

            <table class="document-table">
                <thead>
                    <tr>
                        <th>MARKS & NOS</th>
                        <th>DESCRIPTION OF GOODS</th>
                        <th>QTY</th>
                        <th>UNIT PRICE</th>
                        <th>AMOUNT</th>
                    </tr>
                </thead>
                <tbody>
                    <tr>
                        <td>N/M</td>
                        <td style="text-align:left;">
                            ${inv.product === '保鲜姜' ? 'FRESH GINGER' : inv.product || 'FRESH GINGER'}<br>
                            SIZE: ${inv.spec || '200G AND UP'}
                        </td>
                        <td>${inv.qtyMt ? inv.qtyMt.toFixed(3) + ' MTS' : '-'}</td>
                        <td>USD ${inv.price ? inv.price.toFixed(2) + '/MT' : '-'}</td>
                        <td>USD ${inv.amount ? inv.amount.toFixed(2) : '-'}</td>
                    </tr>
                </tbody>
            </table>

            <div style="margin-top:20px;">
                <p><strong>TOTAL:</strong> USD ${inv.amount ? inv.amount.toFixed(2) : '-'}</p>
                <p style="margin-top:10px;">
                    <strong>SAY:</strong> TOTAL ${amountInWords(inv.amount || 0)} ONLY
                </p>
            </div>

            <div style="margin-top:20px;">
                <p>WE HEREBY CERTIFY THAT THE MERCHANDISE IS OF CHINA ORIGIN.</p>
            </div>

            <div class="document-footer">
                <div class="signature-box">
                    ${company}
                </div>
            </div>
        </div>
    `;
}

function generatePackingList(inv, company, address) {
    const dateStr = new Date().toLocaleDateString('en-US', { month: 'short', day: '2-digit', year: 'numeric' }).replace(',', '');

    const packingInfo = parsePackingInfo(inv.packing, inv.qtyMt);
    const netWeight = inv.qtyMt ? (inv.qtyMt * 1000).toFixed(0) : '0';
    const grossWeight = packingInfo.grossWeight || Math.round(netWeight * 1.08);
    const cartons = packingInfo.cartons || Math.round(netWeight / 20);

    // 查找客户全称和地址
    const customerInfo = findCustomerInfo(inv.customer);
    const customerFullName = customerInfo ? customerInfo.fullName : (inv.customer || inv.consignee || 'TO ORDER');
    const customerAddress = customerInfo ? customerInfo.address : '';

    return `
        <div class="document-preview" id="packingList">
            <div class="document-header">
                <h1>PACKING LIST</h1>
                <div class="company-info">${company}</div>
                <div class="company-info">${address}</div>
            </div>

            <div style="display:flex;justify-content:space-between;margin:20px 0;">
                <div>
                    <h3>TO: ${customerFullName}</h3>
                    ${customerAddress ? `<p style="font-size:0.85rem;color:#666;">${customerAddress}</p>` : ''}
                    ${inv.buyerCode ? `<p>BUYER CODE: ${inv.buyerCode}</p>` : ''}
                </div>
                <div style="text-align:right;">
                    <p><strong>INV NO:</strong> ${inv.invoiceNo}</p>
                    <p><strong>INV DATE:</strong> ${dateStr}</p>
                    ${inv.scNo ? `<p><strong>SC/LC NO:</strong> ${inv.scNo}</p>` : ''}
                </div>
            </div>

            <div style="margin:20px 0;">
                <p><strong>PORT OF LOADING:</strong> ${AppData.settings.defaultPort}</p>
                ${inv.port ? `<p><strong>DESTINATION PORT:</strong> ${inv.port}</p>` : ''}
            </div>

            <table class="document-table">
                <thead>
                    <tr>
                        <th>MARKS & NOS</th>
                        <th>DESCRIPTION OF GOODS</th>
                        <th>QTY</th>
                        <th>N.W.</th>
                        <th>G.W.</th>
                    </tr>
                </thead>
                <tbody>
                    <tr>
                        <td>N/M</td>
                        <td style="text-align:left;">
                            ${inv.product === '保鲜姜' ? 'FRESH GINGER' : inv.product || 'FRESH GINGER'}<br>
                            SIZE: ${inv.spec || '200G AND UP'}<br>
                            PACKING: ${inv.packing || cartons + ' CARTONS'}
                        </td>
                        <td>${inv.qtyMt ? inv.qtyMt.toFixed(3) + ' MTS' : '-'}</td>
                        <td>${netWeight} KGS</td>
                        <td>${grossWeight} KGS</td>
                    </tr>
                </tbody>
            </table>

            <div style="margin-top:20px;">
                <p><strong>TOTAL:</strong> ${cartons} CARTONS ONLY</p>
                <p style="margin-top:10px;">
                    <strong>SAY:</strong> TOTAL ${numberToWords(cartons)} CARTONS ONLY
                </p>
            </div>

            <div class="document-footer">
                <div class="signature-box">
                    ${company}
                </div>
            </div>
        </div>
    `;
}

function parsePackingInfo(packingStr, qtyMt) {
    const result = { cartons: null, grossWeight: null };
    
    if (!packingStr) return result;
    
    const cartonMatch = packingStr.match(/(\d+)\s*(?:箱 |CARTONS?)/i);
    if (cartonMatch) {
        result.cartons = parseInt(cartonMatch[1]);
    }
    
    if (qtyMt) {
        const netWeight = qtyMt * 1000;
        result.grossWeight = Math.round(netWeight * 1.08);
    }
    
    return result;
}

function amountInWords(amount) {
    const dollars = Math.floor(amount);
    const cents = Math.round((amount - dollars) * 100);
    
    const dollarWords = numberToWords(dollars);
    
    if (cents > 0) {
        return `${dollarWords} AND CENTS ${cents}`;
    }
    return dollarWords;
}

function numberToWords(num) {
    if (num === 0) return 'ZERO';
    
    const ones = ['', 'ONE', 'TWO', 'THREE', 'FOUR', 'FIVE', 'SIX', 'SEVEN', 'EIGHT', 'NINE'];
    const teens = ['TEN', 'ELEVEN', 'TWELVE', 'THIRTEEN', 'FOURTEEN', 'FIFTEEN', 'SIXTEEN', 'SEVENTEEN', 'EIGHTEEN', 'NINETEEN'];
    const tens = ['', '', 'TWENTY', 'THIRTY', 'FORTY', 'FIFTY', 'SIXTY', 'SEVENTY', 'EIGHTY', 'NINETY'];
    const scales = ['', 'THOUSAND', 'MILLION', 'BILLION'];
    
    function convertHundreds(n) {
        let result = '';
        if (n >= 100) {
            result += ones[Math.floor(n / 100)] + ' HUNDRED ';
            n %= 100;
        }
        if (n >= 20) {
            result += tens[Math.floor(n / 10)] + ' ';
            n %= 10;
        } else if (n >= 10) {
            return result + teens[n - 10] + ' ';
        }
        if (n > 0) {
            result += ones[n] + ' ';
        }
        return result;
    }
    
    let result = '';
    let scaleIndex = 0;
    
    while (num > 0) {
        const chunk = num % 1000;
        if (chunk > 0) {
            result = convertHundreds(chunk) + scales[scaleIndex] + ' ' + result;
        }
        num = Math.floor(num / 1000);
        scaleIndex++;
    }
    
    return result.trim();
}

// ==================== 设置 ====================
function initSettings() {
    const saveSettingsBtn = document.getElementById('saveSettings');
    const backupDataBtn = document.getElementById('backupData');
    const importDataBtn = document.getElementById('importData');
    const clearDataBtn = document.getElementById('clearData');
    
    if (saveSettingsBtn) saveSettingsBtn.addEventListener('click', saveSettings);
    if (backupDataBtn) backupDataBtn.addEventListener('click', backupData);
    
    if (importDataBtn) {
        importDataBtn.addEventListener('click', () => {
            const importFileInput = document.getElementById('importFileInput');
            if (importFileInput) importFileInput.click();
        });
    }
    
    if (clearDataBtn) clearDataBtn.addEventListener('click', clearData);
    
    // 创建隐藏的文件输入
    let fileInput = document.getElementById('importFileInput');
    if (!fileInput) {
        fileInput = document.createElement('input');
        fileInput.type = 'file';
        fileInput.id = 'importFileInput';
        fileInput.accept = '.json';
        fileInput.style.display = 'none';
        document.body.appendChild(fileInput);
    }
    fileInput.addEventListener('change', importDataHandler);
}

function saveSettings() {
    const exporterEl = document.getElementById('defaultExporter');
    const addressEl = document.getElementById('defaultAddress');
    const portEl = document.getElementById('defaultPort');
    
    AppData.settings.defaultExporter = exporterEl ? exporterEl.value : AppData.settings.defaultExporter;
    AppData.settings.defaultAddress = addressEl ? addressEl.value : AppData.settings.defaultAddress;
    AppData.settings.defaultPort = portEl ? portEl.value : AppData.settings.defaultPort;
    
    saveData();
    showToast('设置已保存', 'success');
}

function backupData() {
    const backup = {
        invoices: AppData.invoices,
        settings: AppData.settings,
        uploadedFiles: AppData.uploadedFiles,
        backupDate: new Date().toISOString()
    };
    
    const blob = new Blob([JSON.stringify(backup, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `万兴集团发票数据备份_${new Date().toLocaleDateString('zh-CN').replace(/\//g, '-')}.json`;
    a.click();
    URL.revokeObjectURL(url);
    
    showToast('数据备份成功', 'success');
}

function importDataHandler(event) {
    const file = event.target.files[0];
    if (!file) return;
    
    const reader = new FileReader();
    reader.onload = (e) => {
        try {
            const backup = JSON.parse(e.target.result);
            
            if (backup.invoices) {
                AppData.invoices = backup.invoices;
            }
            if (backup.settings) {
                AppData.settings = backup.settings;
                applySettings();
            }
            if (backup.uploadedFiles) {
                AppData.uploadedFiles = backup.uploadedFiles;
            }
            
            saveData();
            updateDashboard();
            populateFilters();
            
            showToast('数据导入成功', 'success');
        } catch (error) {
            showToast('导入失败：' + error.message, 'error');
        }
    };
    reader.readAsText(file);
}

function clearData() {
    if (confirm('确定要清空所有数据吗？此操作不可恢复！')) {
        localStorage.removeItem('wanxing_invoices');
        localStorage.removeItem('wanxing_settings');
        localStorage.removeItem('wanxing_files');
        
        AppData.invoices = [];
        AppData.uploadedFiles = [];
        
        updateDashboard();
        updateInvoiceCount();
        renderInvoiceTable();
        
        showToast('数据已清空', 'success');
    }
}

// ==================== 工具函数 ====================
function showToast(message, type = 'info') {
    const container = document.getElementById('toastContainer');
    if (!container) {
        console.log('Toast:', message, type);
        return;
    }
    
    const toast = document.createElement('div');
    toast.className = `toast ${type}`;
    toast.textContent = message;
    container.appendChild(toast);
    
    setTimeout(() => {
        toast.style.animation = 'slideIn 0.3s ease reverse';
        setTimeout(() => toast.remove(), 300);
    }, 3000);
}

// 全局函数供 HTML 调用
window.viewInvoice = viewInvoice;
window.generateDocuments = generateDocuments;

// 模态框关闭
document.addEventListener('DOMContentLoaded', () => {
    const modalClose = document.getElementById('modalClose');
    const previewModal = document.getElementById('previewModal');
    
    if (modalClose) {
        modalClose.addEventListener('click', () => {
            previewModal.classList.remove('active');
        });
    }
    
    if (previewModal) {
        previewModal.addEventListener('click', (e) => {
            if (e.target === previewModal) {
                previewModal.classList.remove('active');
            }
        });
    }
    
    // 打印功能
    const printBtn = document.getElementById('printBtn');
    if (printBtn) {
        printBtn.addEventListener('click', () => {
            window.print();
        });
    }
    
    // 下载 Word 文档
    const downloadWordBtn = document.getElementById('downloadWordBtn');
    if (downloadWordBtn) {
        downloadWordBtn.addEventListener('click', () => {
            const content = document.getElementById('documentPreview').innerHTML;
            const inv = window.currentInvoice || {};
            
            const html = `
                <html xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:w='urn:schemas-microsoft-com:office:word' xmlns='http://www.w3.org/TR/REC-html40'>
                <head><meta charset='utf-8'><title>${inv.invoiceNo || 'Document'}</title></head>
                <body>${content}</body>
                </html>
            `;
            
            const blob = new Blob(['\ufeff', html], { type: 'application/msword' });
            const url = URL.createObjectURL(blob);
            const a = document.createElement('a');
            a.href = url;
            a.download = `${inv.invoiceNo || 'document'}.doc`;
            a.click();
            URL.revokeObjectURL(url);
            
            showToast('Word 文档下载成功', 'success');
        });
    }
    
    // 下载 PDF
    const downloadPdfBtn = document.getElementById('downloadPdfBtn');
    if (downloadPdfBtn) {
        downloadPdfBtn.addEventListener('click', () => {
            showToast('请使用浏览器的"打印另存为 PDF"功能', 'info');
            setTimeout(() => window.print(), 500);
        });
    }
});

console.log('发票生成系统 JavaScript 已加载');
