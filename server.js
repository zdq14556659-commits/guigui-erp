/**
 * 柜柜工厂简易 ERP - 后端服务器 v2.0
 * 
 * 新增功能：
 * - 可自定义订单状态
 * - 报价单模板系统（3 套模板 + 自定义 logo）
 * - 财务系统增强（成本录入、利润计算、日期筛选）
 */

const express = require('express');
const multer = require('multer');
const cors = require('cors');
const path = require('path');
const fs = require('fs');
const XLSX = require('xlsx');
const { v4: uuidv4 } = require('uuid');

const app = express();
const PORT = 3000;

// 中间件
app.use(cors());
app.use(express.json());
app.use(express.static('public'));

// 数据目录
const dataDir = path.join(__dirname, 'data');
const uploadDir = path.join(__dirname, 'uploads');
const logoDir = path.join(uploadDir, 'logos');
const dbFile = path.join(dataDir, 'db.json');
const settingsFile = path.join(dataDir, 'settings.json');

// 确保目录存在
[dataDir, uploadDir, logoDir].forEach(dir => {
  if (!fs.existsSync(dir)) {
    fs.mkdirSync(dir, { recursive: true });
  }
});

// 默认设置
const DEFAULT_SETTINGS = {
  // 订单状态配置
  orderStatuses: [
    { id: '拆单', name: '拆单', color: '#9ca3af', order: 1 },
    { id: '开料', name: '开料', color: '#fbbf24', order: 2 },
    { id: '封边', name: '封边', color: '#a78bfa', order: 3 },
    { id: '打孔', name: '打孔', color: '#fb923c', order: 4 },
    { id: '分拣', name: '分拣', color: '#34d399', order: 5 },
    { id: '打包', name: '打包', color: '#60a5fa', order: 6 },
    { id: '发货', name: '发货', color: '#10b981', order: 7 }
  ],
  
  // 报价单模板
  quotationTemplates: [
    {
      id: 'template-1',
      name: '简约模板',
      description: '简洁大方，适合现代风格',
      headerColor: '#667eea',
      textColor: '#333',
      showLogo: true,
      showCompanyInfo: true,
      footerText: '感谢您的信任！'
    },
    {
      id: 'template-2',
      name: '商务模板',
      description: '专业商务，适合高端客户',
      headerColor: '#1e40af',
      textColor: '#1f2937',
      showLogo: true,
      showCompanyInfo: true,
      footerText: '品质生活，从定制开始'
    },
    {
      id: 'template-3',
      name: '温馨模板',
      description: '温暖亲和，适合家装客户',
      headerColor: '#059669',
      textColor: '#374151',
      showLogo: true,
      showCompanyInfo: true,
      footerText: '为您打造理想家园'
    }
  ],
  
  // 公司信息
  companyInfo: {
    name: '',
    address: '',
    phone: '',
    website: '',
    logo: ''
  }
};

// 加载数据库
function loadDB() {
  if (fs.existsSync(dbFile)) {
    return JSON.parse(fs.readFileSync(dbFile, 'utf-8'));
  }
  return {
    orders: [],
    payments: [],
    productionLogs: [],
    finances: []  // 财务记录（成本、收入等）
  };
}

function saveDB(db) {
  fs.writeFileSync(dbFile, JSON.stringify(db, null, 2), 'utf-8');
}

// 加载设置
function loadSettings() {
  if (fs.existsSync(settingsFile)) {
    return JSON.parse(fs.readFileSync(settingsFile, 'utf-8'));
  }
  return { ...DEFAULT_SETTINGS };
}

function saveSettings(settings) {
  fs.writeFileSync(settingsFile, JSON.stringify(settings, null, 2), 'utf-8');
}

// 文件上传配置
const storage = multer.diskStorage({
  destination: (req, file, cb) => {
    const dest = file.fieldname === 'logo' ? logoDir : uploadDir;
    cb(null, dest);
  },
  filename: (req, file, cb) => cb(null, `${Date.now()}-${file.originalname}`)
});
const upload = multer({ storage });

// ============ 设置 API ============

// 获取设置
app.get('/api/settings', (req, res) => {
  const settings = loadSettings();
  res.json(settings);
});

// 更新设置
app.put('/api/settings', (req, res) => {
  const settings = loadSettings();
  const updates = req.body;
  
  if (updates.orderStatuses) settings.orderStatuses = updates.orderStatuses;
  if (updates.quotationTemplates) settings.quotationTemplates = updates.quotationTemplates;
  if (updates.companyInfo) settings.companyInfo = updates.companyInfo;
  
  saveSettings(settings);
  res.json({ success: true, message: '设置已保存' });
});

// 上传 Logo
app.post('/api/settings/logo', upload.single('logo'), (req, res) => {
  if (!req.file) {
    res.status(400).json({ error: '未上传文件' });
    return;
  }
  
  const settings = loadSettings();
  settings.companyInfo.logo = `/uploads/logos/${req.file.filename}`;
  saveSettings(settings);
  
  res.json({
    success: true,
    logoUrl: settings.companyInfo.logo,
    message: 'Logo 上传成功'
  });
});

// ============ 订单 API ============

// 获取所有订单
app.get('/api/orders', (req, res) => {
  const { status, keyword, startDate, endDate } = req.query;
  const db = loadDB();
  
  let orders = db.orders;
  
  if (status) {
    orders = orders.filter(o => o.status === status);
  }
  
  if (keyword) {
    orders = orders.filter(o => 
      o.customer_name?.includes(keyword) || 
      o.order_no?.includes(keyword)
    );
  }
  
  // 日期筛选
  if (startDate) {
    orders = orders.filter(o => o.order_date >= startDate);
  }
  if (endDate) {
    orders = orders.filter(o => o.order_date <= endDate);
  }
  
  // 计算付款情况
  const ordersWithPayments = orders.map(order => {
    const orderPayments = db.payments.filter(p => p.order_id === order.id);
    const paidAmount = orderPayments.reduce((sum, p) => sum + p.amount, 0);
    
    return {
      ...order,
      paid_amount: paidAmount,
      unpaid_amount: order.amount - paidAmount,
      payment_progress: order.amount > 0 ? Math.round((paidAmount / order.amount) * 100) : 0
    };
  });
  
  res.json(ordersWithPayments.sort((a, b) => new Date(b.created_at) - new Date(a.created_at)));
});

// 获取单个订单详情
app.get('/api/orders/:id', (req, res) => {
  const db = loadDB();
  const order = db.orders.find(o => o.id === req.params.id);
  
  if (!order) {
    res.status(404).json({ error: '订单不存在' });
    return;
  }
  
  const payments = db.payments.filter(p => p.order_id === order.id);
  const logs = db.productionLogs.filter(l => l.order_id === order.id);
  const parts = order.parts || [];
  const paidAmount = payments.reduce((sum, p) => sum + p.amount, 0);
  
  res.json({
    ...order,
    paid_amount: paidAmount,
    unpaid_amount: order.amount - paidAmount,
    parts,
    payments: payments.sort((a, b) => new Date(b.created_at) - new Date(a.created_at)),
    logs: logs.sort((a, b) => new Date(b.created_at) - new Date(a.created_at))
  });
});

// 创建订单
app.post('/api/orders', upload.fields([{ name: 'quotation' }, { name: 'material' }]), (req, res) => {
  try {
    const { customerName, phone, store, amount, orderDate, deliveryDate, priority, remarks } = req.body;
    const db = loadDB();
    
    // 解析料单
    let parts = [];
    if (req.files.material) {
      const workbook = XLSX.readFile(req.files.material[0].path);
      const sheet = workbook.Sheets[workbook.SheetNames[0]];
      const data = XLSX.utils.sheet_to_json(sheet);
      parts = data.map(row => ({
        id: uuidv4(),
        partName: row['板件名称'] || row['名称'] || '',
        quantity: row['数量'] || 1,
        length: row['长度'] || row['长'] || 0,
        width: row['宽度'] || row['宽'] || 0,
        thickness: row['厚度'] || 0,
        materialType: row['板材类型'] || row['材质'] || '',
        color: row['颜色'] || row['纹理'] || '',
        edgeBand: row['封边要求'] || row['封边'] || '',
        status: '拆单'
      }));
    }
    
    // 生成订单号
    const orderNo = `DD${new Date().toISOString().slice(0,10).replace(/-/g,'')}${String(Math.floor(Math.random()*1000)).padStart(3,'0')}`;
    const orderId = uuidv4();
    const now = new Date().toISOString();
    
    const order = {
      id: orderId,
      order_no: orderNo,
      customer_name: customerName || '',
      phone: phone || '',
      store: store || '',
      amount: parseFloat(amount) || 0,
      order_date: orderDate || now,
      delivery_date: deliveryDate || '',
      status: '拆单',
      priority: priority || '普通',
      remarks: remarks || '',
      quotation_file: req.files.quotation ? req.files.quotation[0].filename : '',
      material_file: req.files.material ? req.files.material[0].filename : '',
      parts: parts,
      created_at: now,
      updated_at: now
    };
    
    db.orders.push(order);
    saveDB(db);
    
    res.json({
      success: true,
      orderId,
      orderNo,
      message: '订单创建成功'
    });
    
  } catch (error) {
    res.status(500).json({ error: error.message });
  }
});

// 更新订单状态
app.patch('/api/orders/:id/status', (req, res) => {
  const { status, operator, remarks } = req.body;
  const db = loadDB();
  
  const order = db.orders.find(o => o.id === req.params.id);
  if (!order) {
    res.status(404).json({ error: '订单不存在' });
    return;
  }
  
  const oldStatus = order.status;
  order.status = status;
  order.updated_at = new Date().toISOString();
  
  // 记录日志
  db.productionLogs.push({
    id: uuidv4(),
    order_id: order.id,
    old_status: oldStatus,
    new_status: status,
    operator: operator || '',
    remarks: remarks || '',
    created_at: new Date().toISOString()
  });
  
  saveDB(db);
  res.json({ success: true, message: '状态更新成功' });
});

// 添加付款记录
app.post('/api/orders/:id/payments', (req, res) => {
  const { amount, paymentDate, paymentMethod, remarks } = req.body;
  const db = loadDB();
  
  const order = db.orders.find(o => o.id === req.params.id);
  if (!order) {
    res.status(404).json({ error: '订单不存在' });
    return;
  }
  
  const payment = {
    id: uuidv4(),
    order_id: order.id,
    amount: parseFloat(amount),
    payment_date: paymentDate || new Date().toISOString(),
    payment_method: paymentMethod || '',
    remarks: remarks || '',
    created_at: new Date().toISOString()
  };
  
  db.payments.push(payment);
  saveDB(db);
  
  res.json({ success: true, message: '付款记录添加成功' });
});

// 生成报价单（支持模板）
app.post('/api/orders/:id/export-quotation', (req, res) => {
  const db = loadDB();
  const order = db.orders.find(o => o.id === req.params.id);
  const settings = loadSettings();
  
  if (!order) {
    res.status(404).json({ error: '订单不存在' });
    return;
  }
  
  const { templateId } = req.body;
  const template = settings.quotationTemplates.find(t => t.id === templateId) || settings.quotationTemplates[0];
  
  const payments = db.payments.filter(p => p.order_id === order.id);
  const paidAmount = payments.reduce((sum, p) => sum + p.amount, 0);
  
  // 创建 Excel
  const workbook = XLSX.utils.book_new();
  
  // 报价单 sheet
  const quotationData = [];
  
  // 表头（带颜色）
  quotationData.push(['柜柜定制家居 - 报价单']);
  quotationData.push(['']);
  
  // 公司信息
  if (settings.companyInfo.name) {
    quotationData.push([`公司名称：${settings.companyInfo.name}`]);
  }
  if (settings.companyInfo.phone) {
    quotationData.push([`联系电话：${settings.companyInfo.phone}`]);
  }
  if (settings.companyInfo.address) {
    quotationData.push([`地址：${settings.companyInfo.address}`]);
  }
  quotationData.push(['']);
  
  // 订单信息
  quotationData.push(['订单号:', order.order_no]);
  quotationData.push(['客户姓名:', order.customer_name]);
  quotationData.push(['联系电话:', order.phone]);
  quotationData.push(['门店:', order.store]);
  quotationData.push(['下单日期:', order.order_date]);
  quotationData.push(['交付日期:', order.delivery_date]);
  quotationData.push(['订单金额:', `¥${order.amount}`]);
  quotationData.push(['已付金额:', `¥${paidAmount}`]);
  quotationData.push(['未付金额:', `¥${order.amount - paidAmount}`]);
  quotationData.push(['备注:', order.remarks]);
  quotationData.push(['']);
  quotationData.push([template.footerText || '']);
  
  const quotationSheet = XLSX.utils.aoa_to_sheet(quotationData);
  XLSX.utils.book_append_sheet(workbook, quotationSheet, '报价单');
  
  // 料单 sheet
  const materialData = [
    ['序号', '板件名称', '数量', '长度 (mm)', '宽度 (mm)', '厚度 (mm)', '板材类型', '颜色/纹理', '封边要求', '状态']
  ];
  
  (order.parts || []).forEach((part, index) => {
    materialData.push([
      index + 1,
      part.partName,
      part.quantity,
      part.length,
      part.width,
      part.thickness,
      part.materialType,
      part.color,
      part.edgeBand,
      part.status
    ]);
  });
  
  const materialSheet = XLSX.utils.aoa_to_sheet(materialData);
  XLSX.utils.book_append_sheet(workbook, materialSheet, '料单');
  
  // 导出文件
  const filename = `${order.order_no}_报价单.xlsx`;
  const filepath = path.join(uploadDir, filename);
  XLSX.writeFile(workbook, filepath);
  
  res.download(filepath, filename);
});

// ============ 财务 API ============

// 获取财务记录
app.get('/api/finances', (req, res) => {
  const { startDate, endDate, type } = req.query;
  const db = loadDB();
  
  let finances = db.finances;
  
  if (startDate) {
    finances = finances.filter(f => f.date >= startDate);
  }
  if (endDate) {
    finances = finances.filter(f => f.date <= endDate);
  }
  if (type) {
    finances = finances.filter(f => f.type === type);
  }
  
  res.json(finances.sort((a, b) => new Date(b.date) - new Date(a.date)));
});

// 添加财务记录
app.post('/api/finances', (req, res) => {
  const { type, category, amount, date, remarks } = req.body;
  const db = loadDB();
  
  const record = {
    id: uuidv4(),
    type,  // income（收入）或 expense（支出）
    category,  // 分类：material（材料）、salary（工资）、rent（房租）、other（其他）
    amount: parseFloat(amount),
    date: date || new Date().toISOString(),
    remarks: remarks || '',
    created_at: new Date().toISOString()
  };
  
  db.finances.push(record);
  saveDB(db);
  
  res.json({ success: true, message: '记录添加成功' });
});

// 获取财务统计
app.get('/api/finances/stats', (req, res) => {
  const { startDate, endDate } = req.query;
  const db = loadDB();
  
  let finances = db.finances;
  
  // 日期筛选
  if (startDate) {
    finances = finances.filter(f => f.date >= startDate);
  }
  if (endDate) {
    finances = finances.filter(f => f.date <= endDate);
  }
  
  // 计算收入
  const income = finances.filter(f => f.type === 'income').reduce((sum, f) => sum + f.amount, 0);
  
  // 计算支出（按分类）
  const expenses = {
    material: finances.filter(f => f.type === 'expense' && f.category === 'material').reduce((sum, f) => sum + f.amount, 0),
    salary: finances.filter(f => f.type === 'expense' && f.category === 'salary').reduce((sum, f) => sum + f.amount, 0),
    rent: finances.filter(f => f.type === 'expense' && f.category === 'rent').reduce((sum, f) => sum + f.amount, 0),
    other: finances.filter(f => f.type === 'expense' && f.category === 'other').reduce((sum, f) => sum + f.amount, 0)
  };
  
  const totalExpense = Object.values(expenses).reduce((sum, val) => sum + val, 0);
  const profit = income - totalExpense;
  const profitMargin = income > 0 ? ((profit / income) * 100).toFixed(2) : 0;
  
  // 按日期分组统计（用于图表）
  const dailyStats = {};
  finances.forEach(f => {
    const date = f.date.slice(0, 10);
    if (!dailyStats[date]) {
      dailyStats[date] = { income: 0, expense: 0 };
    }
    if (f.type === 'income') {
      dailyStats[date].income += f.amount;
    } else {
      dailyStats[date].expense += f.amount;
    }
  });
  
  res.json({
    summary: {
      income,
      expenses,
      totalExpense,
      profit,
      profitMargin
    },
    dailyStats: Object.entries(dailyStats).map(([date, stats]) => ({ date, ...stats }))
  });
});

// 批量导入月度成本
app.post('/api/finances/batch-import', (req, res) => {
  const { month, costs } = req.body;  // costs: [{category, amount, remarks}]
  const db = loadDB();
  
  const records = costs.map(cost => ({
    id: uuidv4(),
    type: 'expense',
    category: cost.category,
    amount: parseFloat(cost.amount),
    date: `${month}-01`,
    remarks: cost.remarks || '',
    created_at: new Date().toISOString()
  }));
  
  db.finances.push(...records);
  saveDB(db);
  
  res.json({ success: true, count: records.length, message: '批量导入成功' });
});

// ============ 统计 API ============

// 获取统计数据
app.get('/api/stats', (req, res) => {
  const { startDate, endDate } = req.query;
  const db = loadDB();
  
  let orders = db.orders;
  
  // 日期筛选
  if (startDate) {
    orders = orders.filter(o => o.order_date >= startDate);
  }
  if (endDate) {
    orders = orders.filter(o => o.order_date <= endDate);
  }
  
  const totalOrders = orders.length;
  const totalAmount = orders.reduce((sum, o) => sum + o.amount, 0);
  
  // 按状态统计
  const byStatus = {};
  orders.forEach(o => {
    byStatus[o.status] = (byStatus[o.status] || 0) + 1;
  });
  
  // 财务统计
  let finances = db.finances;
  if (startDate) finances = finances.filter(f => f.date >= startDate);
  if (endDate) finances = finances.filter(f => f.date <= endDate);
  
  const totalPaid = db.payments.reduce((sum, p) => sum + p.amount, 0);
  const totalUnpaid = totalAmount - totalPaid;
  
  const income = finances.filter(f => f.type === 'income').reduce((sum, f) => sum + f.amount, 0);
  const totalExpense = finances.filter(f => f.type === 'expense').reduce((sum, f) => sum + f.amount, 0);
  const profit = income - totalExpense;
  
  res.json({
    orders: { total: totalOrders, totalAmount },
    byStatus: Object.entries(byStatus).map(([status, count]) => ({ status, count })),
    finance: { totalPaid, totalUnpaid, income, totalExpense, profit }
  });
});

// 启动服务器
app.listen(PORT, () => {
  console.log(`
╔════════════════════════════════════════════════════════╗
║        柜柜工厂简易 ERP 系统 v2.0                        ║
║                                                        ║
║   服务器已启动：http://localhost:${PORT}                 ║
║   数据存储：${dbFile}                                    ║
║                                                        ║
║   新增功能：                                            ║
║   ✅ 可自定义订单状态流程                                ║
║   ✅ 报价单模板系统（3 套模板 + 自定义 logo）              ║
║   ✅ 财务系统增强（成本/利润/日期筛选）                   ║
║                                                        ║
╚════════════════════════════════════════════════════════╝
  `);
});
