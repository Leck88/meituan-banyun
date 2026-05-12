// 外卖商家数据搬运工具 - 渲染进程逻辑
// 专注手动导出导入模式

const state = {
  sourcePlatform: null,
  targetPlatform: null,
  products: [],
  selectedIndices: new Set(),
  lastFilePath: null,
  currentFileType: null
};

function init() {
  log('程序初始化完成', 'info');
  loadXlsxLibrary();
  bindImportEvents();
  bindPlatformSelection();
  bindTargetSelection();
  bindButtonEvents();
  bindSettingChanges();
  bindDragDrop();
  loadSavedData();
  log('请导入数据文件或加载演示数据进行测试', 'info');
}

async function loadXlsxLibrary() {
  if (window.XLSX) {
    log('Excel支持库已加载', 'info');
    return;
  }
  
  // 优先从CDN加载xlsx库
  return new Promise((resolve) => {
    const script = document.createElement('script');
    script.src = 'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js';
    script.onload = () => {
      log('Excel支持库已加载', 'info');
      resolve();
    };
    script.onerror = () => {
      log('CDN加载失败，尝试本地加载...', 'warn');
      // 备用：尝试本地加载
      const localScript = document.createElement('script');
      localScript.src = '../node_modules/xlsx/dist/xlsx.full.min.js';
      localScript.onload = () => {
        log('Excel支持库(本地)已加载', 'info');
        resolve();
      };
      localScript.onerror = () => {
        log('Excel库加载失败，无法处理xlsx文件', 'error');
        resolve();
      };
      document.head.appendChild(localScript);
    };
    document.head.appendChild(script);
  });
}

// ============ 导入功能 ============

function bindImportEvents() {
  document.getElementById('btn-import').addEventListener('click', handleImport);
  document.getElementById('btn-demo').addEventListener('click', loadDemoData);
  document.getElementById('file-input').addEventListener('change', handleFileSelected);
}

async function handleImport() {
  const result = await window.electronAPI.selectFile({
    title: '选择数据文件',
    filters: [
      { name: '数据文件', extensions: ['json', 'csv', 'xlsx', 'xls'] },
      { name: 'JSON', extensions: ['json'] },
      { name: 'CSV', extensions: ['csv'] },
      { name: 'Excel', extensions: ['xlsx', 'xls'] }
    ]
  });

  if (result.success) {
    await processFile(result.filePath);
  }
}

async function processFile(filePath) {
  log(`正在读取文件: ${filePath}`, 'info');
  state.lastFilePath = filePath;

  const result = await window.electronAPI.readFile(filePath);
  if (!result.success) {
    log(`读取文件失败: ${result.message}`, 'error');
    return;
  }

  try {
    const ext = filePath.split('.').pop().toLowerCase();
    state.currentFileType = ext;
    let data = [];

    if (ext === 'json') {
      data = JSON.parse(result.data);
    } else if (ext === 'csv') {
      data = parseCSV(result.data);
    } else if (ext === 'xlsx' || ext === 'xls') {
      if (window.XLSX) {
        data = parseExcel(result.data);
      } else {
        // 等待xlsx库加载
        await new Promise(resolve => setTimeout(resolve, 1000));
        if (window.XLSX) {
          data = parseExcel(result.data);
        } else {
          log('Excel库未加载，请刷新重试', 'error');
          return;
        }
      }
    } else {
      // 尝试自动识别格式
      data = tryParseUnknown(result.data);
    }

    data = normalizeData(data);

    if (data.length === 0) {
      log('未能解析出有效数据，请检查文件格式', 'error');
      return;
    }

    state.products = data;
    renderTable();
    updateDataCount();
    updateExportButton();
    log(`成功导入 ${data.length} 条商品数据`, 'success');
  } catch (err) {
    log(`解析文件失败: ${err.message}`, 'error');
    console.error(err);
  }
}

// 尝试解析未知格式
function tryParseUnknown(content) {
  try {
    // 尝试JSON
    return JSON.parse(content);
  } catch {
    // 尝试CSV
    return parseCSV(content);
  }
}

async function handleFileSelected(event) {
  const file = event.target.files[0];
  if (file) {
    await processFile(file.path);
  }
  event.target.value = '';
}

// CSV解析 - 增强版
function parseCSV(text) {
  const lines = text.split(/\r?\n/).filter(line => line.trim());
  if (lines.length === 0) return [];

  const headers = parseCSVLine(lines[0]).map(h => h.trim());
  const data = [];

  for (let i = 1; i < lines.length; i++) {
    const values = parseCSVLine(lines[i]);
    if (values.length === 0 || values.every(v => !v)) continue;
    
    const row = {};
    headers.forEach((header, index) => {
      row[header] = values[index] || '';
    });
    data.push(row);
  }

  return data;
}

function parseCSVLine(line) {
  const result = [];
  let current = '';
  let inQuotes = false;

  for (let i = 0; i < line.length; i++) {
    const char = line[i];
    if (char === '"') {
      if (inQuotes && line[i + 1] === '"') {
        current += '"';
        i++;
      } else {
        inQuotes = !inQuotes;
      }
    } else if (char === ',' && !inQuotes) {
      result.push(current.trim());
      current = '';
    } else {
      current += char;
    }
  }
  result.push(current.trim());
  return result;
}

// Excel解析
function parseExcel(base64Data) {
  try {
    // 使用Buffer正确解码base64，避免atob的多字节字符问题
    const binary = Buffer.from(base64, 'base64').toString('binary');
    const workbook = XLSX.read(binary, { type: 'binary', cellDates: true, cellNF: true });
    
    // 优先读取名为 'data' 或 'Data' 的sheet，否则取第一个有数据的sheet
    let targetSheet = null;
    for (const name of workbook.SheetNames) {
      if (name.toLowerCase() === 'data') {
        targetSheet = name;
        break;
      }
    }
    if (!targetSheet) {
      targetSheet = workbook.SheetNames[0];
    }
    
    const sheet = workbook.Sheets[targetSheet];
    const jsonData = XLSX.utils.sheet_to_json(sheet, { defval: '' });
    return jsonData;
  } catch (err) {
    throw new Error('Excel解析失败: ' + err.message);
  }
}

// 数据标准化 - 增强版，支持更多字段名
function normalizeData(data) {
  if (!Array.isArray(data)) return [];

  // 字段名映射表 - 常见的中英文字段名
  const fieldMaps = {
    name: ['name', '商品名称', '商品名字', '商品', 'title', 'product_name', 'goods_name', 'item_name', 'pname', 'productName', 'n'],
    storeName: ['storeName', '店铺名称', '门店名称', '店铺', 'shop_name', 'shopname', 'store', 'seller', 'shop', 'merchant', 'supplier'],
    price: ['price', '价格', '商品价格', 'sale_price', 'goods_price', 'shop_price', 'price', 'p', 'jingjia'],
    stock: ['stock', '库存', '商品库存', 'quantity', 'stock_num', 'num', 'stockNumber', 's', 'inventory'],
    category: ['category', '分类', '商品分类', 'cat_name', 'cate', 'type', 'class', 'goods_type', 'c']
  };

  function findField(item, candidates) {
    for (const key of candidates) {
      if (item[key] !== undefined && item[key] !== '') {
        return item[key];
      }
      // 不区分大小写匹配
      const lowerKey = key.toLowerCase();
      for (const itemKey of Object.keys(item)) {
        if (itemKey.toLowerCase() === lowerKey && item[itemKey] !== '') {
          return item[itemKey];
        }
      }
    }
    return '';
  }

  function parsePrice(val) {
    if (typeof val === 'number') return val;
    if (typeof val === 'string') {
      const num = parseFloat(val.replace(/[¥￥$,，]/g, ''));
      return isNaN(num) ? 0 : num;
    }
    return 0;
  }

  function parseStock(val) {
    if (typeof val === 'number') return Math.floor(val);
    if (typeof val === 'string') {
      const str = val.toString();
      if (str.includes('无') || str.includes('∞')) return 9999;
      const num = parseInt(str.replace(/[库存量:]/g, ''));
      return isNaN(num) ? 999 : num;
    }
    return 999;
  }

  return data
    .map((item, index) => {
      const name = findField(item, fieldMaps.name);
      const storeName = findField(item, fieldMaps.storeName);
      const price = parsePrice(findField(item, fieldMaps.price));
      const stock = parseStock(findField(item, fieldMaps.stock));
      const category = findField(item, fieldMaps.category);

      // 跳过无效数据
      if (!name && !storeName) return null;

      return {
        id: item.id || item['编号'] || item['NO'] || index + 1,
        storeName: storeName || '未知店铺',
        name: name,
        price: price,
        stock: stock,
        category: category || '未分类',
        original: { ...item }
      };
    })
    .filter(item => item !== null && (item.name || item.storeName));
}

// ============ 拖拽功能 ============

function bindDragDrop() {
  const importArea = document.getElementById('import-area');

  importArea.addEventListener('dragover', (e) => {
    e.preventDefault();
    importArea.classList.add('drag-over');
  });

  importArea.addEventListener('dragleave', () => {
    importArea.classList.remove('drag-over');
  });

  importArea.addEventListener('drop', async (e) => {
    e.preventDefault();
    importArea.classList.remove('drag-over');

    const file = e.dataTransfer.files[0];
    if (file) {
      await processFile(file.path);
    }
  });

  importArea.addEventListener('click', () => {
    document.getElementById('file-input').click();
  });
}

// ============ 演示数据 ============

function loadDemoData() {
  state.products = [
    { id: 1, storeName: '麦当劳', name: '巨无霸套餐', price: 35.5, stock: 100, category: '套餐' },
    { id: 2, storeName: '麦当劳', name: '麦辣鸡腿堡', price: 23.0, stock: 80, category: '汉堡' },
    { id: 3, storeName: '麦当劳', name: '薯条(中)', price: 12.0, stock: 200, category: '小食' },
    { id: 4, storeName: '麦当劳', name: '可口可乐(中)', price: 8.0, stock: 300, category: '饮料' },
    { id: 5, storeName: '肯德基', name: '香辣鸡腿堡', price: 23.0, stock: 50, category: '汉堡' },
    { id: 6, storeName: '肯德基', name: '奥尔良烤翅', price: 18.0, stock: 60, category: '小食' },
    { id: 7, storeName: '星巴克', name: '拿铁咖啡', price: 32.0, stock: 200, category: '咖啡' },
    { id: 8, storeName: '星巴克', name: '焦糖玛奇朵', price: 35.0, stock: 150, category: '咖啡' },
    { id: 9, storeName: '海底捞', name: '火锅套餐', price: 168.0, stock: 30, category: '套餐' },
    { id: 10, storeName: '汉堡王', name: '皇堡', price: 28.5, stock: 80, category: '汉堡' }
  ];

  renderTable();
  updateDataCount();
  updateExportButton();
  log('已加载演示数据（10条）', 'success');
}

// ============ 平台选择 ============

function bindPlatformSelection() {
  document.querySelectorAll('.platform-card').forEach(card => {
    card.addEventListener('click', () => {
      document.querySelectorAll('.platform-card').forEach(c => c.classList.remove('selected'));
      card.classList.add('selected');
      state.sourcePlatform = card.dataset.platform;
      log(`源平台: ${getPlatformName(state.sourcePlatform)}`, 'info');
    });
  });
}

function bindTargetSelection() {
  document.querySelectorAll('.target-card').forEach(card => {
    card.addEventListener('click', () => {
      document.querySelectorAll('.target-card').forEach(c => c.classList.remove('selected'));
      card.classList.add('selected');
      state.targetPlatform = card.dataset.platform;
      log(`目标平台: ${getPlatformName(state.targetPlatform)}`, 'info');
      updateExportButton();
    });
  });
}

function getPlatformName(platform) {
  const names = { meituan: '美团外卖', taobao: '淘宝闪购', jd: '京东到家' };
  return names[platform] || '未知平台';
}

// ============ 表格渲染 ============

function renderTable() {
  const tbody = document.getElementById('data-table-body');

  if (state.products.length === 0) {
    tbody.innerHTML = '<tr class="empty-row"><td colspan="8">暂无数据，请先导入文件或加载演示数据</td></tr>';
    return;
  }

  tbody.innerHTML = state.products.map((p, i) => `
    <tr data-index="${i}" class="${state.selectedIndices.has(i) ? 'selected-row' : ''}">
      <td><input type="checkbox" ${state.selectedIndices.has(i) ? 'checked' : ''} onchange="toggleSelect(${i})"></td>
      <td>${i + 1}</td>
      <td>${escapeHtml(p.storeName)}</td>
      <td>${escapeHtml(p.name)}</td>
      <td>¥${p.price.toFixed(2)}</td>
      <td>${p.stock}</td>
      <td>${escapeHtml(p.category)}</td>
      <td>
        <button class="btn-icon" onclick="editProduct(${i})" title="编辑">✏️</button>
        <button class="btn-icon" onclick="deleteProduct(${i})" title="删除">🗑️</button>
      </td>
    </tr>
  `).join('');
}

function escapeHtml(text) {
  if (!text) return '';
  const div = document.createElement('div');
  div.textContent = text;
  return div.innerHTML;
}

function updateDataCount() {
  document.getElementById('data-count').textContent = `(${state.products.length} 条)`;
}

function toggleSelect(index) {
  if (state.selectedIndices.has(index)) {
    state.selectedIndices.delete(index);
  } else {
    state.selectedIndices.add(index);
  }
  updateBatchActions();
  renderTable();
}

document.getElementById('select-all')?.addEventListener('change', function() {
  if (this.checked) {
    state.products.forEach((_, i) => state.selectedIndices.add(i));
  } else {
    state.selectedIndices.clear();
  }
  updateBatchActions();
  renderTable();
});

function updateBatchActions() {
  const count = state.selectedIndices.size;
  document.getElementById('batch-actions').style.display = count > 0 ? 'block' : 'none';
  document.getElementById('selected-count').textContent = count;
}

// ============ 商品操作 ============

function editProduct(index) {
  const product = state.products[index];
  const newName = prompt('商品名称:', product.name);
  const newPrice = prompt('价格:', product.price);
  const newStock = prompt('库存:', product.stock);
  const newCategory = prompt('分类:', product.category);

  if (newName !== null) product.name = newName;
  if (newPrice !== null) product.price = parseFloat(newPrice) || 0;
  if (newStock !== null) product.stock = parseInt(newStock) || 0;
  if (newCategory !== null) product.category = newCategory;

  renderTable();
  log(`已编辑商品: ${product.name}`, 'info');
}

function deleteProduct(index) {
  if (confirm('确定要删除这条商品吗？')) {
    const name = state.products[index].name;
    state.products.splice(index, 1);
    state.selectedIndices.delete(index);
    renderTable();
    updateDataCount();
    updateBatchActions();
    log(`已删除商品: ${name}`, 'info');
  }
}

function deleteSelected() {
  const count = state.selectedIndices.size;
  if (count === 0) return;

  if (confirm(`确定要删除选中的 ${count} 项商品吗？`)) {
    const indices = Array.from(state.selectedIndices).sort((a, b) => b - a);
    indices.forEach(i => state.products.splice(i, 1));
    state.selectedIndices.clear();
    renderTable();
    updateDataCount();
    updateBatchActions();
    log(`已删除 ${count} 项商品`, 'info');
  }
}

function batchEditSelected() {
  document.getElementById('batch-count').textContent = state.selectedIndices.size;
  openBatchModal();
}

// ============ 批量编辑模态框 ============

function openBatchModal() {
  document.getElementById('batch-modal').style.display = 'block';
  document.getElementById('batch-name').value = '';
  document.getElementById('batch-price').value = '';
  document.getElementById('batch-stock').value = '';
  document.getElementById('batch-category').value = '';
}

function closeBatchModal() {
  document.getElementById('batch-modal').style.display = 'none';
}

function applyBatchEdit() {
  const name = document.getElementById('batch-name').value.trim();
  const price = document.getElementById('batch-price').value;
  const stock = document.getElementById('batch-stock').value;
  const category = document.getElementById('batch-category').value.trim();

  state.selectedIndices.forEach(i => {
    if (name) state.products[i].name = name;
    if (price !== '') state.products[i].price = parseFloat(price) || 0;
    if (stock !== '') state.products[i].stock = parseInt(stock) || 0;
    if (category) state.products[i].category = category;
  });

  renderTable();
  closeBatchModal();
  log(`已批量编辑 ${state.selectedIndices.size} 项商品`, 'info');
}

// ============ 设置联动 ============

function bindSettingChanges() {
  document.getElementById('name-mapping').addEventListener('change', function() {
    const ruleInput = document.getElementById('name-rule');
    ruleInput.style.display = (this.value === 'prefix' || this.value === 'suffix' || this.value === 'replace') ? 'inline-block' : 'none';
    if (this.value === 'replace') {
      ruleInput.placeholder = '格式: 原内容→新内容';
    } else if (this.value === 'prefix') {
      ruleInput.placeholder = '输入要添加的前缀';
    } else {
      ruleInput.placeholder = '输入要添加的后缀';
    }
  });

  document.getElementById('price-mode').addEventListener('change', function() {
    const rateInput = document.getElementById('price-rate');
    const fixedInput = document.getElementById('price-fixed');
    if (this.value === 'keep') {
      rateInput.style.display = 'none';
      fixedInput.style.display = 'none';
    } else if (this.value === 'fixed') {
      rateInput.style.display = 'none';
      fixedInput.style.display = 'inline-block';
    } else {
      rateInput.style.display = 'inline-block';
      fixedInput.style.display = 'none';
    }
  });

  document.getElementById('stock-mode').addEventListener('change', function() {
    const fixedInput = document.getElementById('stock-fixed');
    fixedInput.style.display = this.value === 'fixed' ? 'inline-block' : 'none';
  });

  document.getElementById('category-mode').addEventListener('change', function() {
    const customInput = document.getElementById('category-custom');
    customInput.style.display = this.value === 'custom' ? 'inline-block' : 'none';
  });
}

// ============ 按钮事件 ============

function bindButtonEvents() {
  document.getElementById('btn-refresh').addEventListener('click', renderTable);
  document.getElementById('btn-export-json').addEventListener('click', () => exportData('json'));
  document.getElementById('btn-export-csv').addEventListener('click', () => exportData('csv'));
  document.getElementById('btn-export-excel').addEventListener('click', () => exportData('xlsx'));
  document.getElementById('btn-clear').addEventListener('click', clearData);
  document.getElementById('btn-preview').addEventListener('click', showPreview);
  document.getElementById('btn-export-result').addEventListener('click', exportResult);
  document.getElementById('btn-clear-log').addEventListener('click', clearLog);
}

function clearData() {
  if (state.products.length === 0) {
    log('没有数据可清空', 'warning');
    return;
  }
  if (confirm('确定要清空所有数据吗？')) {
    state.products = [];
    state.selectedIndices.clear();
    renderTable();
    updateDataCount();
    updateBatchActions();
    log('数据已清空', 'info');
  }
}

function clearLog() {
  document.getElementById('log-container').innerHTML = '';
  log('日志已清空', 'info');
}

function updateExportButton() {
  const btn = document.getElementById('btn-export-result');
  btn.disabled = state.products.length === 0;
}

// ============ 数据转换 ============

function getTransformSettings() {
  return {
    nameMapping: document.getElementById('name-mapping').value,
    nameRule: document.getElementById('name-rule').value,
    priceMode: document.getElementById('price-mode').value,
    priceRate: parseFloat(document.getElementById('price-rate').value) / 100,
    priceFixed: parseFloat(document.getElementById('price-fixed').value) || 0,
    stockMode: document.getElementById('stock-mode').value,
    stockFixed: parseInt(document.getElementById('stock-fixed').value) || 999,
    categoryMode: document.getElementById('category-mode').value,
    categoryCustom: document.getElementById('category-custom').value
  };
}

function applyTransform(product, settings) {
  const result = { ...product };

  if (settings.nameMapping === 'uppercase') {
    result.name = result.name.toUpperCase();
  } else if (settings.nameMapping === 'lowercase') {
    result.name = result.name.toLowerCase();
  } else if (settings.nameMapping === 'prefix') {
    result.name = settings.nameRule + result.name;
  } else if (settings.nameMapping === 'suffix') {
    result.name = result.name + settings.nameRule;
  } else if (settings.nameMapping === 'replace') {
    const parts = settings.nameRule.split('→');
    if (parts.length === 2) {
      result.name = result.name.replace(new RegExp(parts[0], 'g'), parts[1]);
    }
  }

  if (settings.priceMode === 'increase') {
    result.price = Math.round(result.price * settings.priceRate * 100) / 100;
  } else if (settings.priceMode === 'decrease') {
    result.price = Math.round(result.price * settings.priceRate * 100) / 100;
  } else if (settings.priceMode === 'fixed') {
    result.price = settings.priceFixed;
  }

  if (settings.stockMode === 'unlimited') {
    result.stock = 9999;
  } else if (settings.stockMode === 'fixed') {
    result.stock = settings.stockFixed;
  }

  if (settings.categoryMode === 'custom') {
    result.category = settings.categoryCustom;
  }

  return result;
}

// ============ 预览 ============

function showPreview() {
  if (state.products.length === 0) {
    log('没有数据可预览', 'warning');
    return;
  }

  const settings = getTransformSettings();
  const previewData = state.products.map(p => applyTransform(p, settings));

  const body = document.getElementById('preview-modal-body');
  body.innerHTML = `
    <p>共 ${previewData.length} 条商品数据</p>
    <table class="preview-table">
      <thead>
        <tr>
          <th>序号</th>
          <th>店铺名称</th>
          <th>商品名称</th>
          <th>价格</th>
          <th>库存</th>
          <th>分类</th>
        </tr>
      </thead>
      <tbody>
        ${previewData.slice(0, 50).map((p, i) => `
          <tr>
            <td>${i + 1}</td>
            <td>${escapeHtml(p.storeName)}</td>
            <td>${escapeHtml(p.name)}</td>
            <td>¥${p.price.toFixed(2)}</td>
            <td>${p.stock}</td>
            <td>${escapeHtml(p.category)}</td>
          </tr>
        `).join('')}
      </tbody>
    </table>
    ${previewData.length > 50 ? `<p style="color:#666;margin-top:10px;">... 还有 ${previewData.length - 50} 条数据</p>` : ''}
  `;

  document.getElementById('preview-modal').style.display = 'block';
  log('已打开预览窗口', 'info');
}

function closePreviewModal() {
  document.getElementById('preview-modal').style.display = 'none';
}

function exportFromPreview() {
  const settings = getTransformSettings();
  const exportData = state.products.map(p => applyTransform(p, settings));
  state.products = exportData;
  renderTable();
  closePreviewModal();
  log('已应用转换设置', 'info');
}

// ============ 导出 ============

async function exportResult() {
  await exportData('json');
}

async function exportData(format) {
  if (state.products.length === 0) {
    log('没有数据可导出', 'warning');
    return;
  }

  const settings = getTransformSettings();
  let exportData = state.products.map(p => applyTransform(p, settings));

  const ext = format === 'xlsx' ? 'xlsx' : format === 'csv' ? 'csv' : 'json';
  const targetName = state.targetPlatform ? getPlatformName(state.targetPlatform) : 'all';
  const defaultName = `商品数据_${targetName}_${Date.now()}.${ext}`;

  const result = await window.electronAPI.saveFile({
    title: '保存文件',
    defaultPath: defaultName,
    filters: [{ name: format.toUpperCase(), extensions: [ext] }]
  });

  if (!result.success) return;

  try {
    let content;
    let type = 'text';

    if (format === 'json') {
      content = JSON.stringify(exportData, null, 2);
    } else if (format === 'csv') {
      content = convertToCSV(exportData);
    } else if (format === 'xlsx') {
      if (window.XLSX) {
        content = await convertToExcel(exportData);
        type = 'base64';
      } else {
        log('Excel库未加载，使用CSV格式导出', 'warn');
        content = convertToCSV(exportData);
        type = 'text';
      }
    }

    const writeResult = await window.electronAPI.writeFile(result.filePath, content, type);
    if (writeResult.success) {
      log(`导出成功: ${result.filePath}`, 'success');
    } else {
      log(`导出失败: ${writeResult.message}`, 'error');
    }
  } catch (err) {
    log(`导出出错: ${err.message}`, 'error');
  }
}

function convertToCSV(data) {
  const headers = ['店铺名称', '商品名称', '价格', '库存', '分类'];
  const rows = data.map(p => [
    `"${(p.storeName || '').toString().replace(/"/g, '""')}"`,
    `"${(p.name || '').toString().replace(/"/g, '""')}"`,
    p.price,
    p.stock,
    `"${(p.category || '').toString().replace(/"/g, '""')}"`
  ].join(','));
  return '\ufeff' + [headers.join(','), ...rows].join('\n'); // BOM for Excel
}

async function convertToExcel(data) {
  return new Promise((resolve, reject) => {
    try {
      const ws = XLSX.utils.json_to_sheet(data.map(p => ({
        '店铺名称': p.storeName,
        '商品名称': p.name,
        '价格': p.price,
        '库存': p.stock,
        '分类': p.category
      })));
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, '商品数据');
      const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'base64' });
      resolve(wbout);
    } catch (err) {
      reject(err);
    }
  });
}

// ============ 本地存储 ============

async function loadSavedData() {
  try {
    const saved = await window.electronAPI.getData('lastProducts');
    if (saved && saved.products) {
      state.products = saved.products;
      renderTable();
      updateDataCount();
      log('已恢复上次数据', 'info');
    }
  } catch (err) {}
}

async function saveCurrentData() {
  try {
    await window.electronAPI.saveData('lastProducts', {
      products: state.products,
      timestamp: Date.now()
    });
  } catch (err) {}
}

// ============ 日志 ============

function log(message, type = 'info') {
  const container = document.getElementById('log-container');
  const time = new Date().toLocaleTimeString();
  const entry = document.createElement('div');
  entry.className = `log-entry log-${type}`;
  entry.textContent = `[${time}] ${message}`;
  container.appendChild(entry);
  container.scrollTop = container.scrollHeight;
  console.log(`[${type.toUpperCase()}] ${message}`);
}

// ============ 启动 ============

document.addEventListener('DOMContentLoaded', init);

// 全局函数
window.editProduct = editProduct;
window.deleteProduct = deleteProduct;
window.toggleSelect = toggleSelect;
window.batchEditSelected = batchEditSelected;
window.deleteSelected = deleteSelected;
window.closePreviewModal = closePreviewModal;
window.exportFromPreview = exportFromPreview;
window.closeBatchModal = closeBatchModal;
window.applyBatchEdit = applyBatchEdit;
