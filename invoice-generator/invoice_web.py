#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
万兴集团发票生成系统 - 简化版
使用 Flask 提供 Web 界面
"""

import json
import os
import sys
from datetime import datetime
from pathlib import Path

# 检查 Flask
try:
    from flask import Flask, render_template_string, request, jsonify, send_file
    HAS_FLASK = True
except ImportError:
    HAS_FLASK = False
    print("错误：未安装 Flask，请运行：pip3 install flask")
    sys.exit(1)

# 检查 openpyxl
try:
    import openpyxl
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False
    print("错误：未安装 openpyxl，请运行：pip3 install openpyxl")
    sys.exit(1)

app = Flask(__name__)

# 数据目录
DATA_DIR = Path.home() / ".wanxing_invoice"
DATA_DIR.mkdir(exist_ok=True)
DATA_FILE = DATA_DIR / "invoices.json"
SETTINGS_FILE = DATA_DIR / "settings.json"

# 全局数据
invoices = []
settings = {
    'default_exporter': 'LAIWU MANHING VEGETABLES FRUITS AND PROVISIONS PROCESSING CO.,LTD.',
    'default_address': 'NO.8,WANXING ROAD,YANGZHUANG LAIWU SHANDONG,CHINA',
    'default_port': 'QINGDAO'
}
uploaded_files = []

def load_data():
    """加载数据"""
    global invoices, settings, uploaded_files
    try:
        if DATA_FILE.exists():
            with open(DATA_FILE, 'r', encoding='utf-8') as f:
                invoices = json.load(f)
        if SETTINGS_FILE.exists():
            with open(SETTINGS_FILE, 'r', encoding='utf-8') as f:
                settings = json.load(f)
        print(f"已加载 {len(invoices)} 条发票数据")
    except Exception as e:
        print(f"加载数据失败：{e}")

def save_data():
    """保存数据"""
    try:
        with open(DATA_FILE, 'w', encoding='utf-8') as f:
            json.dump(invoices, f, ensure_ascii=False, indent=2)
        with open(SETTINGS_FILE, 'w', encoding='utf-8') as f:
            json.dump(settings, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"保存数据失败：{e}")

HTML_TEMPLATE = '''
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>万兴集团 - 发票生成系统</title>
    <style>
        * { margin: 0; padding: 0; box-sizing: border-box; }
        body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; background: #f5f5f5; }
        .container { display: flex; min-height: 100vh; }
        .sidebar { width: 200px; background: #1a1a2e; color: white; padding: 20px; }
        .sidebar h2 { font-size: 1.2rem; margin-bottom: 20px; }
        .nav-btn { display: block; width: 100%; padding: 12px; margin: 5px 0; background: #16213e; color: white; border: none; border-radius: 5px; cursor: pointer; text-align: left; }
        .nav-btn:hover, .nav-btn.active { background: #0f3460; }
        .main { flex: 1; padding: 30px; }
        .view { display: none; }
        .view.active { display: block; }
        .card { background: white; border-radius: 10px; padding: 20px; margin: 10px 0; box-shadow: 0 2px 5px rgba(0,0,0,0.1); }
        .stats { display: grid; grid-template-columns: repeat(4, 1fr); gap: 20px; margin-bottom: 20px; }
        .stat-card { background: white; border-radius: 10px; padding: 20px; text-align: center; box-shadow: 0 2px 5px rgba(0,0,0,0.1); }
        .stat-card h3 { font-size: 2rem; color: #0f3460; }
        .stat-card p { color: #666; margin-top: 5px; }
        .btn { padding: 10px 20px; border: none; border-radius: 5px; cursor: pointer; margin: 5px; }
        .btn-primary { background: #0f3460; color: white; }
        .btn-success { background: #10b981; color: white; }
        .btn-danger { background: #ef4444; color: white; }
        table { width: 100%; border-collapse: collapse; }
        th, td { padding: 12px; text-align: left; border-bottom: 1px solid #ddd; }
        th { background: #f0f0f0; }
        tr:hover { background: #f5f5f5; }
        input, select { padding: 10px; border: 1px solid #ddd; border-radius: 5px; margin: 5px; }
        .upload-area { border: 2px dashed #0f3460; border-radius: 10px; padding: 40px; text-align: center; cursor: pointer; }
        .upload-area:hover { background: #f0f0f0; }
        .toast { position: fixed; top: 20px; right: 20px; padding: 15px 25px; border-radius: 5px; color: white; z-index: 1000; }
        .toast.success { background: #10b981; }
        .toast.error { background: #ef4444; }
        .preview { background: white; padding: 20px; border-radius: 10px; max-height: 500px; overflow: auto; font-family: "Times New Roman", serif; }
        .doc-header { text-align: center; border-bottom: 2px solid #000; padding-bottom: 20px; margin-bottom: 20px; }
        .doc-table { width: 100%; border-collapse: collapse; }
        .doc-table th, .doc-table td { border: 1px solid #000; padding: 8px; }
    </style>
</head>
<body>
    <div class="container">
        <div class="sidebar">
            <h2>📋 发票生成系统</h2>
            <button class="nav-btn active" onclick="showView('dashboard')">📊 仪表盘</button>
            <button class="nav-btn" onclick="showView('upload')">📁 上传文件</button>
            <button class="nav-btn" onclick="showView('invoices')">📄 发票列表</button>
            <button class="nav-btn" onclick="showView('generate')">✏️ 生成文档</button>
            <button class="nav-btn" onclick="showView('settings')">⚙️ 设置</button>
        </div>
        <div class="main">
            <!-- 仪表盘 -->
            <div id="dashboard" class="view active">
                <h1>仪表盘</h1>
                <div class="stats">
                    <div class="stat-card">
                        <h3 id="stat-total">0</h3>
                        <p>总发票数</p>
                    </div>
                    <div class="stat-card">
                        <h3 id="stat-countries">0</h3>
                        <p>出口国家</p>
                    </div>
                    <div class="stat-card">
                        <h3 id="stat-quantity">0</h3>
                        <p>总数量 (MT)</p>
                    </div>
                    <div class="stat-card">
                        <h3 id="stat-amount">$0</h3>
                        <p>总金额</p>
                    </div>
                </div>
                <div class="card">
                    <h3>最近上传</h3>
                    <div id="recent-files"></div>
                </div>
            </div>
            
            <!-- 上传 -->
            <div id="upload" class="view">
                <h1>上传计划表</h1>
                <div class="card">
                    <div class="upload-area" onclick="document.getElementById('file-input').click()">
                        <p style="font-size: 3rem;">📂</p>
                        <h3>点击选择 Excel 文件</h3>
                        <p>支持 .xlsx 格式</p>
                    </div>
                    <input type="file" id="file-input" accept=".xlsx" style="display:none" onchange="handleFile(this.files)">
                    <div id="file-path" style="margin: 10px 0; color: #666;"></div>
                    <button class="btn btn-primary" onclick="uploadFile()">上传并解析</button>
                </div>
            </div>
            
            <!-- 发票列表 -->
            <div id="invoices" class="view">
                <h1>发票列表</h1>
                <div class="card">
                    <input type="text" id="search-input" placeholder="搜索发票号、客户..." oninput="filterInvoices()" style="width: 300px;">
                    <select id="country-filter" onchange="filterInvoices()">
                        <option value="">所有国家</option>
                    </select>
                    <button class="btn btn-success" onclick="exportData()">📥 导出 Excel</button>
                </div>
                <div class="card">
                    <table>
                        <thead>
                            <tr>
                                <th>发票号</th>
                                <th>国家</th>
                                <th>客户</th>
                                <th>数量 (MT)</th>
                                <th>金额</th>
                                <th>操作</th>
                            </tr>
                        </thead>
                        <tbody id="invoice-table"></tbody>
                    </table>
                </div>
            </div>
            
            <!-- 生成文档 -->
            <div id="generate" class="view">
                <h1>生成文档</h1>
                <div style="display: flex; gap: 20px;">
                    <div style="flex: 1;">
                        <div class="card">
                            <input type="text" id="gen-search" placeholder="搜索发票..." oninput="updateInvoiceList()" style="width: 100%;">
                            <div id="invoice-list" style="max-height: 400px; overflow: auto; margin-top: 10px;"></div>
                        </div>
                    </div>
                    <div style="flex: 1;">
                        <div class="card">
                            <h3>选项</h3>
                            <label><input type="checkbox" id="gen-ci" checked> 商业发票</label><br>
                            <label><input type="checkbox" id="gen-pl" checked> 装箱单</label><br><br>
                            <label>公司：</label>
                            <select id="company-select">
                                <option value="manhing">LAIWU MANHING VEGETABLES FRUITS AND PROVISIONS PROCESSING CO.,LTD.</option>
                                <option value="corporation">LAIWU MANHING VEGETABLES FRUITS CORPORATION</option>
                            </select><br><br>
                            <button class="btn btn-primary" onclick="generateDocs()">生成文档</button>
                        </div>
                        <div class="card">
                            <h3>预览</h3>
                            <div id="preview" class="preview"></div>
                            <button class="btn btn-success" onclick="downloadDoc()">📥 下载 Word</button>
                        </div>
                    </div>
                </div>
            </div>
            
            <!-- 设置 -->
            <div id="settings" class="view">
                <h1>设置</h1>
                <div class="card">
                    <label>默认出口商：</label><br>
                    <input type="text" id="setting-exporter" value="" style="width: 100%;"><br><br>
                    <label>默认地址：</label><br>
                    <input type="text" id="setting-address" value="" style="width: 100%;"><br><br>
                    <label>默认装运港：</label><br>
                    <input type="text" id="setting-port" value="" style="width: 200px;"><br><br>
                    <button class="btn btn-primary" onclick="saveSettings()">保存设置</button>
                </div>
                <div class="card">
                    <h3>数据管理</h3>
                    <button class="btn btn-success" onclick="backupData()">💾 备份数据</button>
                    <button class="btn btn-primary" onclick="document.getElementById('import-file').click()">📥 导入数据</button>
                    <input type="file" id="import-file" accept=".json" style="display:none" onchange="importData(this)">
                    <button class="btn btn-danger" onclick="clearData()">🗑️ 清空数据</button>
                </div>
            </div>
        </div>
    </div>
    
    <div id="toast-container"></div>
    
    <script>
        let invoices = [];
        let settings = {};
        let selectedInvoice = null;
        
        function showView(view) {
            document.querySelectorAll('.view').forEach(v => v.classList.remove('active'));
            document.querySelectorAll('.nav-btn').forEach(b => b.classList.remove('active'));
            document.getElementById(view).classList.add('active');
            event.target.classList.add('active');
            
            if (view === 'dashboard') updateDashboard();
            if (view === 'invoices') renderInvoiceTable();
            if (view === 'generate') updateInvoiceList();
            if (view === 'settings') loadSettings();
        }
        
        function updateDashboard() {
            fetch('/api/stats').then(r => r.json()).then(data => {
                document.getElementById('stat-total').textContent = data.total;
                document.getElementById('stat-countries').textContent = data.countries;
                document.getElementById('stat-quantity').textContent = data.quantity.toFixed(2);
                document.getElementById('stat-amount').textContent = '$' + data.amount.toLocaleString();
                
                document.getElementById('recent-files').innerHTML = data.files.slice(0, 5).map(f => 
                    `<div style="padding: 10px; border-bottom: 1px solid #eee;">📄 ${f.name} - ${f.count}条 - ${f.date}</div>`
                ).join('');
            });
        }
        
        function handleFile(files) {
            if (files.length > 0) {
                document.getElementById('file-path').textContent = files[0].name;
            }
        }
        
        function uploadFile() {
            const fileInput = document.getElementById('file-input');
            if (!fileInput.files.length) {
                showToast('请选择文件', 'error');
                return;
            }
            
            const formData = new FormData();
            formData.append('file', fileInput.files[0]);
            
            fetch('/api/upload', { method: 'POST', body: formData })
                .then(r => r.json())
                .then(data => {
                    showToast(`导入 ${data.count} 条数据`, 'success');
                    updateDashboard();
                })
                .catch(e => showToast('上传失败：' + e, 'error'));
        }
        
        function filterInvoices() {
            const search = document.getElementById('search-input').value.toLowerCase();
            const country = document.getElementById('country-filter').value;
            
            fetch('/api/invoices').then(r => r.json()).then(data => {
                invoices = data;
                let filtered = invoices.filter(inv => {
                    const match = !search || inv.invoice_no.toLowerCase().includes(search) || 
                                  (inv.customer || '').toLowerCase().includes(search);
                    const matchCountry = !country || inv.country === country;
                    return match && matchCountry;
                });
                renderTable(filtered);
            });
        }
        
        function renderInvoiceTable() {
            fetch('/api/invoices').then(r => r.json()).then(data => {
                invoices = data;
                
                // 更新国家过滤器
                const countries = [...new Set(data.map(i => i.country).filter(Boolean))];
                const countryFilter = document.getElementById('country-filter');
                countryFilter.innerHTML = '<option value="">所有国家</option>' + 
                    countries.map(c => `<option value="${c}">${c}</option>`).join('');
                
                renderTable(data);
            });
        }
        
        function renderTable(data) {
            const tbody = document.getElementById('invoice-table');
            tbody.innerHTML = data.map(inv => `
                <tr>
                    <td>${inv.invoice_no}</td>
                    <td>${inv.country || '-'}</td>
                    <td>${inv.customer || '-'}</td>
                    <td>${inv.qty_mt ? inv.qty_mt.toFixed(3) : '-'}</td>
                    <td>$${inv.amount ? inv.amount.toLocaleString() : '0'}</td>
                    <td>
                        <button class="btn btn-primary" onclick="selectInvoice('${inv.invoice_no}')">选择</button>
                    </td>
                </tr>
            `).join('');
        }
        
        function updateInvoiceList() {
            const search = document.getElementById('gen-search').value.toLowerCase();
            const filtered = invoices.filter(inv => 
                !search || inv.invoice_no.toLowerCase().includes(search) || 
                (inv.customer || '').toLowerCase().includes(search)
            );
            
            document.getElementById('invoice-list').innerHTML = filtered.map(inv => `
                <div style="padding: 10px; border-bottom: 1px solid #eee; cursor: pointer;" 
                     onclick="selectInvoice('${inv.invoice_no}')">
                    <strong>${inv.invoice_no}</strong> - ${inv.country || '-'} | ${inv.customer || '-'}
                </div>
            `).join('');
        }
        
        function selectInvoice(invoiceNo) {
            selectedInvoice = invoices.find(i => i.invoice_no === invoiceNo);
            showToast('已选择 ' + invoiceNo, 'success');
        }
        
        function generateDocs() {
            if (!selectedInvoice) {
                showToast('请先选择发票', 'error');
                return;
            }
            
            const ci = document.getElementById('gen-ci').checked;
            const pl = document.getElementById('gen-pl').checked;
            const company = document.getElementById('company-select').value;
            
            fetch('/api/generate', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({
                    invoice_no: selectedInvoice.invoice_no,
                    ci: ci,
                    pl: pl,
                    company: company
                })
            })
            .then(r => r.json())
            .then(data => {
                document.getElementById('preview').innerHTML = data.preview;
                showToast('文档已生成', 'success');
            });
        }
        
        function downloadDoc() {
            const content = document.getElementById('preview').innerText;
            const blob = new Blob([content], { type: 'text/plain' });
            const url = URL.createObjectURL(blob);
            const a = document.createElement('a');
            a.href = url;
            a.download = (selectedInvoice ? selectedInvoice.invoice_no : 'document') + '.txt';
            a.click();
            showToast('下载成功', 'success');
        }
        
        function saveSettings() {
            const data = {
                exporter: document.getElementById('setting-exporter').value,
                address: document.getElementById('setting-address').value,
                port: document.getElementById('setting-port').value
            };
            
            fetch('/api/settings', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify(data)
            }).then(() => showToast('设置已保存', 'success'));
        }
        
        function loadSettings() {
            fetch('/api/settings').then(r => r.json()).then(data => {
                document.getElementById('setting-exporter').value = data.default_exporter || '';
                document.getElementById('setting-address').value = data.default_address || '';
                document.getElementById('setting-port').value = data.default_port || '';
            });
        }
        
        function backupData() {
            fetch('/api/backup').then(r => r.json()).then(data => {
                const blob = new Blob([JSON.stringify(data, null, 2)], { type: 'application/json' });
                const url = URL.createObjectURL(blob);
                const a = document.createElement('a');
                a.href = url;
                a.download = 'backup_' + new Date().toISOString().split('T')[0] + '.json';
                a.click();
                showToast('备份成功', 'success');
            });
        }
        
        function importData(input) {
            const file = input.files[0];
            if (!file) return;
            
            const reader = new FileReader();
            reader.onload = e => {
                fetch('/api/import', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: e.target.result
                }).then(() => showToast('导入成功', 'success'));
            };
            reader.readAsText(file);
        }
        
        function clearData() {
            if (confirm('确定清空所有数据？')) {
                fetch('/api/clear', { method: 'POST' })
                    .then(() => { showToast('数据已清空', 'success'); updateDashboard(); });
            }
        }
        
        function exportData() {
            window.location.href = '/api/export';
        }
        
        function showToast(msg, type) {
            const container = document.getElementById('toast-container');
            const toast = document.createElement('div');
            toast.className = 'toast ' + type;
            toast.textContent = msg;
            container.appendChild(toast);
            setTimeout(() => toast.remove(), 3000);
        }
        
        // 初始化
        updateDashboard();
    </script>
</body>
</html>
'''

@app.route('/')
def index():
    return render_template_string(HTML_TEMPLATE)

@app.route('/api/stats')
def get_stats():
    total = len(invoices)
    countries = len(set(i.get('country', '') for i in invoices if i.get('country')))
    quantity = sum(i.get('qty_mt', 0) or 0 for i in invoices)
    amount = sum(i.get('amount', 0) or 0 for i in invoices)
    
    return jsonify({
        'total': total,
        'countries': countries,
        'quantity': quantity,
        'amount': amount,
        'files': uploaded_files[:10]
    })

@app.route('/api/invoices')
def get_invoices():
    return jsonify(invoices)

@app.route('/api/upload', methods=['POST'])
def upload_file():
    file = request.files.get('file')
    if not file:
        return jsonify({'error': '无文件'}), 400
    
    try:
        wb = openpyxl.load_workbook(file, read_only=True, data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        
        new_invoices = []
        for i, row in enumerate(rows):
            if not row or len(row) < 10:
                continue
            invoice_no = str(row[9]) if row[9] else ''
            if not invoice_no.startswith('ALMH'):
                continue
            
            def get_val(idx):
                if idx < len(row) and row[idx]:
                    return str(row[idx]).strip()
                return None
            
            def get_num(idx):
                v = get_val(idx)
                if v:
                    try:
                        return float(v.replace(',', ''))
                    except:
                        return None
                return None
            
            inv = {
                'invoice_no': invoice_no.replace('改为', '-').strip(),
                'buyer_code': get_val(4),
                'sc_no': get_val(5),
                'company': get_val(6),
                'week': get_val(7),
                'product': get_val(8),
                'country': get_val(10),
                'port': get_val(11),
                'customer': get_val(12),
                'consignee': get_val(13),
                'spec': get_val(26),
                'packing': get_val(27),
                'qty_mt': get_num(45),
                'price': get_num(43),
                'amount': get_num(46)
            }
            
            if not inv['amount'] and inv['qty_mt'] and inv['price']:
                inv['amount'] = inv['qty_mt'] * inv['price']
            
            if not any(i['invoice_no'] == inv['invoice_no'] for i in invoices):
                new_invoices.append(inv)
        
        invoices.extend(new_invoices)
        uploaded_files.insert(0, {
            'name': file.filename,
            'date': datetime.now().strftime('%Y-%m-%d'),
            'count': len(new_invoices)
        })
        
        save_data()
        return jsonify({'count': len(new_invoices)})
        
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/generate', methods=['POST'])
def generate():
    data = request.json
    invoice_no = data.get('invoice_no')
    inv = next((i for i in invoices if i['invoice_no'] == invoice_no), None)
    
    if not inv:
        return jsonify({'error': '未找到'}), 404
    
    company = "LAIWU MANHING VEGETABLES FRUITS AND PROVISIONS PROCESSING CO.,LTD." if data.get('company') == 'manhing' else "LAIWU MANHING VEGETABLES FRUITS CORPORATION"
    address = settings['default_address']
    
    html = f'''
    <div class="doc-header">
        <h1>COMMERCIAL INVOICE</h1>
        <p>{company}</p>
        <p>{address}</p>
    </div>
    <p><strong>TO:</strong> {inv.get('customer') or inv.get('consignee') or 'TO ORDER'}</p>
    <p><strong>INV NO:</strong> {inv.get('invoice_no')}</p>
    <p><strong>DATE:</strong> {datetime.now().strftime('%b %d, %Y')}</p>
    <p><strong>PORT:</strong> {settings['default_port']}</p>
    <table class="doc-table">
        <tr>
            <th>DESCRIPTION</th>
            <th>QTY (MT)</th>
            <th>UNIT PRICE</th>
            <th>AMOUNT</th>
        </tr>
        <tr>
            <td>{inv.get('product') or 'FRESH GINGER'}<br>SIZE: {inv.get('spec') or '200G+'}</td>
            <td>{inv.get('qty_mt') or '-'}</td>
            <td>USD {inv.get('price') or '-'}/MT</td>
            <td>USD {inv.get('amount') or '-':,.2f}</td>
        </tr>
    </table>
    <p><strong>TOTAL: USD {inv.get('amount') or '-':,.2f}</strong></p>
    <p>WE HEREBY CERTIFY THAT THE MERCHANDISE IS OF CHINA ORIGIN.</p>
    '''
    
    return jsonify({'preview': html})

@app.route('/api/settings')
def get_settings():
    return jsonify(settings)

@app.route('/api/settings', methods=['POST'])
def save_settings():
    data = request.json
    settings['default_exporter'] = data.get('exporter', settings['default_exporter'])
    settings['default_address'] = data.get('address', settings['default_address'])
    settings['default_port'] = data.get('port', settings['default_port'])
    save_data()
    return jsonify({'ok': True})

@app.route('/api/backup')
def backup():
    return jsonify({
        'invoices': invoices,
        'settings': settings,
        'uploaded_files': uploaded_files
    })

@app.route('/api/import', methods=['POST'])
def import_data():
    global invoices, settings, uploaded_files
    data = request.json
    if 'invoices' in data:
        invoices = data['invoices']
    if 'settings' in data:
        settings.update(data['settings'])
    if 'uploaded_files' in data:
        uploaded_files = data['uploaded_files']
    save_data()
    return jsonify({'ok': True})

@app.route('/api/clear', methods=['POST'])
def clear():
    global invoices, uploaded_files
    invoices = []
    uploaded_files = []
    save_data()
    return jsonify({'ok': True})

@app.route('/api/export')
def export():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(['发票号', '买方代码', 'SC/LC NO', '客户名称', '收货人', '国家', '目的港', '品名', '规格', '包装', '数量_CT N', '数量_MT', '单价', '金额'])
    
    for inv in invoices:
        ws.append([
            inv.get('invoice_no', ''),
            inv.get('buyer_code', ''),
            inv.get('sc_no', ''),
            inv.get('customer', ''),
            inv.get('consignee', ''),
            inv.get('country', ''),
            inv.get('port', ''),
            inv.get('product', ''),
            inv.get('spec', ''),
            inv.get('packing', ''),
            inv.get('qty_ctn', ''),
            inv.get('qty_mt', ''),
            inv.get('price', ''),
            inv.get('amount', '')
        ])
    
    filename = DATA_DIR / f"export_{datetime.now().strftime('%Y%m%d')}.xlsx"
    wb.save(filename)
    return send_file(filename, as_attachment=True)

if __name__ == '__main__':
    load_data()
    print("=" * 50)
    print("  万兴集团发票生成系统")
    print("=" * 50)
    print("  请在浏览器中访问：http://localhost:5000")
    print("=" * 50)
    app.run(host='0.0.0.0', port=5000, debug=False)
