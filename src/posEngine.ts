export type UserRole = 'Admin' | 'Cashier';
export type RecordStatus = 'Active' | 'Inactive';
export type PaymentMethod = 'Cash' | 'bKash' | 'Nagad' | 'Rocket' | 'Card';
export type DiscountType = 'NONE' | 'BDT' | 'PERCENT';

export interface UserRecord {
  userId: string;
  username: string;
  fullName: string;
  role: UserRole;
  salt: string;
  passwordHash: string;
  status: RecordStatus;
  lastLogin: string;
  createdAt: string;
}

export interface SafeUser {
  userId: string;
  username: string;
  fullName: string;
  role: UserRole;
  status: RecordStatus;
  lastLogin: string;
  createdAt: string;
}

export interface CategoryRecord {
  categoryId: string;
  name: string;
  description: string;
  status: RecordStatus;
  createdAt: string;
}

export interface ProductRecord {
  productId: string;
  barcode: string;
  name: string;
  categoryId: string;
  categoryName: string;
  unit: string;
  costPrice: number;
  sellPrice: number;
  stockQty: number;
  minStockAlert: number;
  status: RecordStatus;
  createdAt: string;
  updatedAt: string;
}

export interface StockHistoryRecord {
  stockLogId: string;
  timestamp: string;
  productId: string;
  barcode: string;
  productName: string;
  actionType: 'OPENING_STOCK' | 'STOCK_IN' | 'STOCK_OUT' | 'SALE' | 'RETURN';
  qtyChange: number;
  previousStock: number;
  newStock: number;
  referenceId: string;
  reason: string;
  userId: string;
  userName: string;
}

export interface CustomerRecord {
  customerId: string;
  name: string;
  phone: string;
  address: string;
  totalPurchases: number;
  totalPaid: number;
  totalDue: number;
  status: RecordStatus;
  createdAt: string;
  updatedAt: string;
}

export interface SaleRecord {
  invoiceNo: string;
  saleDate: string;
  saleTimestamp: string;
  cashierId: string;
  cashierName: string;
  customerId: string;
  customerName: string;
  customerPhone: string;
  subtotal: number;
  discountType: DiscountType;
  discountValue: number;
  discountAmount: number;
  totalAmount: number;
  paidAmount: number;
  dueAmount: number;
  changeAmount: number;
  paymentSummary: string;
  status: 'Paid' | 'Partial' | 'Due';
  notes: string;
}

export interface SaleItemRecord {
  itemRowId: string;
  invoiceNo: string;
  productId: string;
  barcode: string;
  productName: string;
  categoryName: string;
  qty: number;
  returnedQty: number;
  costPrice: number;
  unitPrice: number;
  lineTotal: number;
  lineProfit: number;
}

export interface PaymentRecord {
  paymentId: string;
  paymentDate: string;
  paymentTimestamp: string;
  invoiceNo: string;
  customerId: string;
  customerName: string;
  paymentType: 'SALE' | 'DUE_COLLECTION' | 'REFUND';
  method: PaymentMethod;
  amount: number;
  reference: string;
  receivedById: string;
  receivedByName: string;
}

export interface ShopSettings {
  shopName: string;
  shopAddress: string;
  shopPhone: string;
  receiptFooter: string;
  lowStockDefault: number;
  currency: string;
  timezone: string;
}

export interface AuditLogRecord {
  logId: string;
  timestamp: string;
  userId: string;
  username: string;
  role: string;
  action: string;
  module: string;
  details: string;
}

export interface PosDatabaseState {
  settings: ShopSettings;
  sequences: {
    invoiceYear: string;
    product: number;
    category: number;
    customer: number;
    sale: number;
    saleItem: number;
    payment: number;
    stock: number;
    user: number;
    audit: number;
  };
  users: UserRecord[];
  categories: CategoryRecord[];
  products: ProductRecord[];
  stockHistory: StockHistoryRecord[];
  customers: CustomerRecord[];
  sales: SaleRecord[];
  saleItems: SaleItemRecord[];
  payments: PaymentRecord[];
  auditLogs: AuditLogRecord[];
}

export const STORAGE_DB_KEY = 'bd_retail_pos_db_v1';
export const STORAGE_SESSION_KEY = 'bd_retail_pos_session_v1';

export function roundMoney(n: number): number {
  const num = Number(n);
  if (isNaN(num)) return 0;
  return Math.round(num * 100) / 100;
}

export function formatBDT(n: number): string {
  return (
    '৳' +
    roundMoney(n).toLocaleString('en-US', {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2,
    })
  );
}

export function nowDhaka(): string {
  const parts = new Intl.DateTimeFormat('en-CA', {
    timeZone: 'Asia/Dhaka',
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
    hour: '2-digit',
    minute: '2-digit',
    second: '2-digit',
    hour12: false,
  }).formatToParts(new Date());
  const map: Record<string, string> = {};
  for (const p of parts) map[p.type] = p.value;
  return `${map.year}-${map.month}-${map.day} ${map.hour}:${map.minute}:${map.second}`;
}

export function todayDhaka(): string {
  return nowDhaka().slice(0, 10);
}

export function currentYearDhaka(): string {
  return nowDhaka().slice(0, 4);
}

export function formatId(prefix: string, seq: number, pad: number): string {
  return `${prefix}-${String(seq).padStart(pad, '0')}`;
}

export async function sha256Hex(input: string): Promise<string> {
  const bytes = new TextEncoder().encode(input);
  const digest = await crypto.subtle.digest('SHA-256', bytes);
  return Array.from(new Uint8Array(digest))
    .map((b) => b.toString(16).padStart(2, '0'))
    .join('');
}

export function generateSalt(): string {
  const arr = new Uint8Array(16);
  crypto.getRandomValues(arr);
  return Array.from(arr)
    .map((b) => b.toString(16).padStart(2, '0'))
    .join('');
}

export async function hashPassword(password: string, salt: string): Promise<string> {
  return sha256Hex(`${salt}:${password}`);
}

export async function createInitialDatabase(): Promise<PosDatabaseState> {
  const now = nowDhaka();
  const year = currentYearDhaka();

  const adminSalt = generateSalt();
  const adminHash = await hashPassword('admin123', adminSalt);
  const cashierSalt = generateSalt();
  const cashierHash = await hashPassword('cashier123', cashierSalt);

  const categories: CategoryRecord[] = [
    { categoryId: 'CAT-001', name: 'Groceries', description: 'Rice, oil, lentils & daily essentials', status: 'Active', createdAt: now },
    { categoryId: 'CAT-002', name: 'Beverages', description: 'Juice, tea, coffee & drinking water', status: 'Active', createdAt: now },
    { categoryId: 'CAT-003', name: 'Snacks', description: 'Biscuits, chips & confectioneries', status: 'Active', createdAt: now },
    { categoryId: 'CAT-004', name: 'Personal Care', description: 'Soap, shampoo & hygiene items', status: 'Active', createdAt: now },
    { categoryId: 'CAT-005', name: 'General', description: 'General household goods', status: 'Active', createdAt: now },
  ];

  const products: ProductRecord[] = [
    {
      productId: 'PRD-00001',
      barcode: '0089012301',
      name: 'Pran Frooto Mango 250ml',
      categoryId: 'CAT-002',
      categoryName: 'Beverages',
      unit: 'bottle',
      costPrice: 22,
      sellPrice: 30,
      stockQty: 48,
      minStockAlert: 10,
      status: 'Active',
      createdAt: now,
      updatedAt: now,
    },
    {
      productId: 'PRD-00002',
      barcode: '0089012302',
      name: 'Ispahani Mirzapore Tea 400g',
      categoryId: 'CAT-002',
      categoryName: 'Beverages',
      unit: 'pack',
      costPrice: 195,
      sellPrice: 230,
      stockQty: 24,
      minStockAlert: 5,
      status: 'Active',
      createdAt: now,
      updatedAt: now,
    },
    {
      productId: 'PRD-00003',
      barcode: '8801001001',
      name: 'Fresh Soyabean Oil 1L',
      categoryId: 'CAT-001',
      categoryName: 'Groceries',
      unit: 'bottle',
      costPrice: 158,
      sellPrice: 175,
      stockQty: 30,
      minStockAlert: 6,
      status: 'Active',
      createdAt: now,
      updatedAt: now,
    },
    {
      productId: 'PRD-00004',
      barcode: '8801001002',
      name: 'Miniket Premium Rice 5kg',
      categoryId: 'CAT-001',
      categoryName: 'Groceries',
      unit: 'pack',
      costPrice: 345,
      sellPrice: 390,
      stockQty: 18,
      minStockAlert: 5,
      status: 'Active',
      createdAt: now,
      updatedAt: now,
    },
    {
      productId: 'PRD-00005',
      barcode: '8801001003',
      name: 'Olympic Energy Plus Biscuit',
      categoryId: 'CAT-003',
      categoryName: 'Snacks',
      unit: 'pack',
      costPrice: 16,
      sellPrice: 20,
      stockQty: 60,
      minStockAlert: 12,
      status: 'Active',
      createdAt: now,
      updatedAt: now,
    },
    {
      productId: 'PRD-00006',
      barcode: '8801001004',
      name: 'Lux Soft Touch Soap 100g',
      categoryId: 'CAT-004',
      categoryName: 'Personal Care',
      unit: 'pcs',
      costPrice: 48,
      sellPrice: 60,
      stockQty: 4,
      minStockAlert: 8,
      status: 'Active',
      createdAt: now,
      updatedAt: now,
    },
    {
      productId: 'PRD-00007',
      barcode: '8801001005',
      name: 'Mum Drinking Water 500ml',
      categoryId: 'CAT-002',
      categoryName: 'Beverages',
      unit: 'bottle',
      costPrice: 14,
      sellPrice: 20,
      stockQty: 72,
      minStockAlert: 15,
      status: 'Active',
      createdAt: now,
      updatedAt: now,
    },
    {
      productId: 'PRD-00008',
      barcode: '8801001006',
      name: 'ACI Pure Salt 1kg',
      categoryId: 'CAT-001',
      categoryName: 'Groceries',
      unit: 'pack',
      costPrice: 32,
      sellPrice: 40,
      stockQty: 35,
      minStockAlert: 8,
      status: 'Active',
      createdAt: now,
      updatedAt: now,
    },
  ];

  const stockHistory: StockHistoryRecord[] = products.map((p, i) => ({
    stockLogId: formatId('STK', i + 1, 6),
    timestamp: now,
    productId: p.productId,
    barcode: p.barcode,
    productName: p.name,
    actionType: 'OPENING_STOCK',
    qtyChange: p.stockQty,
    previousStock: 0,
    newStock: p.stockQty,
    referenceId: p.productId,
    reason: 'Initial opening stock',
    userId: 'USR-0001',
    userName: 'Shop Administrator',
  }));

  return {
    settings: {
      shopName: 'Amar Retail Shop',
      shopAddress: 'House 12, Road 4, Mirpur-10, Dhaka-1216',
      shopPhone: '01700000000',
      receiptFooter: 'Thank you for shopping with us!',
      lowStockDefault: 5,
      currency: '৳',
      timezone: 'Asia/Dhaka',
    },
    sequences: {
      invoiceYear: year,
      product: 9,
      category: 6,
      customer: 1,
      sale: 1,
      saleItem: 1,
      payment: 1,
      stock: products.length + 1,
      user: 3,
      audit: 2,
    },
    users: [
      {
        userId: 'USR-0001',
        username: 'admin',
        fullName: 'Shop Administrator',
        role: 'Admin',
        salt: adminSalt,
        passwordHash: adminHash,
        status: 'Active',
        lastLogin: '',
        createdAt: now,
      },
      {
        userId: 'USR-0002',
        username: 'cashier',
        fullName: 'Md. Rahim (Cashier)',
        role: 'Cashier',
        salt: cashierSalt,
        passwordHash: cashierHash,
        status: 'Active',
        lastLogin: '',
        createdAt: now,
      },
    ],
    categories,
    products,
    stockHistory,
    customers: [],
    sales: [],
    saleItems: [],
    payments: [],
    auditLogs: [
      {
        logId: 'LOG-000001',
        timestamp: now,
        userId: 'USR-0001',
        username: 'admin',
        role: 'Admin',
        action: 'SETUP_DATABASE',
        module: 'System',
        details: 'Initialized 12-sheet schema and default accounts',
      },
    ],
  };
}

export function loadDatabaseSync(): PosDatabaseState | null {
  try {
    const raw = localStorage.getItem(STORAGE_DB_KEY);
    if (!raw) return null;
    return JSON.parse(raw) as PosDatabaseState;
  } catch {
    return null;
  }
}

export function saveDatabaseSync(db: PosDatabaseState): void {
  localStorage.setItem(STORAGE_DB_KEY, JSON.stringify(db));
}

export function toSafeUser(u: UserRecord): SafeUser {
  return {
    userId: u.userId,
    username: u.username,
    fullName: u.fullName,
    role: u.role,
    status: u.status,
    lastLogin: u.lastLogin,
    createdAt: u.createdAt,
  };
}
