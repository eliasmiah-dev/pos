import {
  AuditLogRecord,
  CategoryRecord,
  currentYearDhaka,
  CustomerRecord,
  PaymentMethod,
  PaymentRecord,
  PosDatabaseState,
  ProductRecord,
  RecordStatus,
  roundMoney,
  SaleItemRecord,
  SaleRecord,
  StockHistoryRecord,
  UserRecord,
  UserRole,
} from './posEngine';

export const POS_SHEET_SCHEMAS: Record<string, string[]> = {
  Products: [
    'Product_ID',
    'Barcode',
    'Name',
    'Category_ID',
    'Category_Name',
    'Unit',
    'Cost_Price',
    'Sell_Price',
    'Stock_Qty',
    'Min_Stock_Alert',
    'Status',
    'Created_At',
    'Updated_At',
  ],
  Categories: ['Category_ID', 'Name', 'Description', 'Status', 'Created_At'],
  Sales: [
    'Invoice_No',
    'Sale_Date',
    'Sale_Timestamp',
    'Cashier_ID',
    'Cashier_Name',
    'Customer_ID',
    'Customer_Name',
    'Customer_Phone',
    'Subtotal',
    'Discount_Type',
    'Discount_Value',
    'Discount_Amount',
    'Total_Amount',
    'Paid_Amount',
    'Due_Amount',
    'Change_Amount',
    'Payment_Summary',
    'Status',
    'Notes',
  ],
  Sale_Items: [
    'Item_Row_ID',
    'Invoice_No',
    'Product_ID',
    'Barcode',
    'Product_Name',
    'Category_Name',
    'Qty',
    'Returned_Qty',
    'Cost_Price',
    'Unit_Price',
    'Line_Total',
    'Line_Profit',
  ],
  Payments: [
    'Payment_ID',
    'Payment_Date',
    'Payment_Timestamp',
    'Invoice_No',
    'Customer_ID',
    'Customer_Name',
    'Payment_Type',
    'Method',
    'Amount',
    'Reference',
    'Received_By_ID',
    'Received_By_Name',
    'Notes',
  ],
  Stock_History: [
    'Stock_Log_ID',
    'Timestamp',
    'Product_ID',
    'Barcode',
    'Product_Name',
    'Action_Type',
    'Qty_Change',
    'Previous_Stock',
    'New_Stock',
    'Reference_ID',
    'Reason',
    'User_ID',
    'User_Name',
  ],
  Customers: [
    'Customer_ID',
    'Name',
    'Phone',
    'Address',
    'Total_Purchases',
    'Total_Paid',
    'Total_Due',
    'Status',
    'Created_At',
    'Updated_At',
  ],
  Returns: [
    'Return_ID',
    'Return_Date',
    'Return_Timestamp',
    'Invoice_No',
    'Product_ID',
    'Product_Name',
    'Return_Qty',
    'Unit_Price',
    'Invoice_Discount_Share',
    'Refund_Amount',
    'Refund_Method',
    'Reason',
    'Processed_By_ID',
    'Processed_By_Name',
  ],
  Expenses: [
    'Expense_ID',
    'Expense_Date',
    'Category',
    'Description',
    'Amount',
    'Payment_Method',
    'Added_By_ID',
    'Added_By_Name',
    'Created_At',
  ],
  Settings: ['Setting_Key', 'Setting_Value', 'Description', 'Updated_At'],
  Users: [
    'User_ID',
    'Username',
    'Full_Name',
    'Role',
    'Salt',
    'Password_Hash',
    'Status',
    'Last_Login',
    'Created_At',
  ],
  Audit_Log: ['Log_ID', 'Timestamp', 'User_ID', 'Username', 'Role', 'Action', 'Module', 'Details'],
};

export interface DriveSpreadsheetFile {
  id: string;
  name: string;
  modifiedTime?: string;
  webViewLink?: string;
}

export interface SheetTabMeta {
  sheetId: number;
  title: string;
  rowCount: number;
  columnCount: number;
}

export interface SpreadsheetMeta {
  spreadsheetId: string;
  title: string;
  spreadsheetUrl: string;
  tabs: SheetTabMeta[];
}

export function extractSpreadsheetId(input: string): string {
  const trimmed = input.trim();
  const match = trimmed.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  if (match && match[1]) return match[1];
  return trimmed;
}

function sanitizeSheetCell(val: string | number | boolean | null | undefined): string | number | boolean {
  if (val === null || val === undefined) return '';
  if (typeof val === 'number' || typeof val === 'boolean') return val;
  const s = String(val);
  if (/^[=+\-@\t\r]/.test(s)) {
    return `'${s}`;
  }
  return s;
}

function quoteSheetName(name: string): string {
  return `'${name.replace(/'/g, "''")}'`;
}

export class GoogleAuthExpiredError extends Error {
  constructor(message = 'Google session expired. Please sign in with Google again.') {
    super(message);
    this.name = 'GoogleAuthExpiredError';
  }
}

async function googleFetch<T>(url: string, accessToken: string, init?: RequestInit): Promise<T> {
  const res = await fetch(url, {
    ...init,
    headers: {
      Authorization: `Bearer ${accessToken}`,
      'Content-Type': 'application/json',
      ...(init?.headers || {}),
    },
  });
  const json = await res.json().catch(() => ({}));
  if (!res.ok) {
    if (res.status === 401) {
      throw new GoogleAuthExpiredError(
        json?.error?.message || 'Google session expired. Please sign in with Google again.'
      );
    }
    const errMsg = json?.error?.message || `Google API request failed (${res.status})`;
    throw new Error(errMsg);
  }
  return json as T;
}

export async function listDriveSpreadsheets(
  accessToken: string,
  searchQuery?: string
): Promise<DriveSpreadsheetFile[]> {
  const parts = ["mimeType='application/vnd.google-apps.spreadsheet'", 'trashed=false'];
  if (searchQuery && searchQuery.trim()) {
    const safeQ = searchQuery.trim().replace(/'/g, "\\'");
    parts.push(`name contains '${safeQ}'`);
  }
  const q = encodeURIComponent(parts.join(' and '));
  const url = `https://www.googleapis.com/drive/v3/files?q=${q}&fields=files(id,name,modifiedTime,webViewLink)&orderBy=modifiedTime desc&pageSize=25`;
  const data = await googleFetch<{ files?: DriveSpreadsheetFile[] }>(url, accessToken);
  return data.files || [];
}

export async function getSpreadsheetMetadata(
  accessToken: string,
  spreadsheetId: string
): Promise<SpreadsheetMeta> {
  const fields = encodeURIComponent(
    'spreadsheetId,spreadsheetUrl,properties.title,sheets.properties(sheetId,title,gridProperties(rowCount,columnCount))'
  );
  const url = `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(
    spreadsheetId
  )}?fields=${fields}`;
  const data = await googleFetch<{
    spreadsheetId: string;
    spreadsheetUrl: string;
    properties?: { title?: string };
    sheets?: {
      properties?: {
        sheetId: number;
        title: string;
        gridProperties?: { rowCount?: number; columnCount?: number };
      };
    }[];
  }>(url, accessToken);

  return {
    spreadsheetId: data.spreadsheetId,
    title: data.properties?.title || 'Untitled Spreadsheet',
    spreadsheetUrl: data.spreadsheetUrl || `https://docs.google.com/spreadsheets/d/${data.spreadsheetId}`,
    tabs: (data.sheets || []).map((s) => ({
      sheetId: s.properties?.sheetId ?? 0,
      title: s.properties?.title || '',
      rowCount: s.properties?.gridProperties?.rowCount ?? 1000,
      columnCount: s.properties?.gridProperties?.columnCount ?? 26,
    })),
  };
}

export async function createPosSpreadsheet(
  accessToken: string,
  title: string,
  db: PosDatabaseState
): Promise<SpreadsheetMeta> {
  const tabNames = Object.keys(POS_SHEET_SCHEMAS);
  const payload = {
    properties: {
      title: title.trim() || 'BD Retail POS Database',
      timeZone: 'Asia/Dhaka',
    },
    sheets: tabNames.map((tabName) => ({
      properties: {
        title: tabName,
        gridProperties: {
          frozenRowCount: 1,
        },
      },
    })),
  };

  const created = await googleFetch<{ spreadsheetId: string }>(
    'https://sheets.googleapis.com/v4/spreadsheets',
    accessToken,
    {
      method: 'POST',
      body: JSON.stringify(payload),
    }
  );

  await pushDatabaseToGoogleSheet(accessToken, created.spreadsheetId, db);
  return getSpreadsheetMetadata(accessToken, created.spreadsheetId);
}

export async function initializeMissingPosTabs(
  accessToken: string,
  spreadsheetId: string,
  existingTabs: SheetTabMeta[]
): Promise<{ createdTabs: string[]; meta: SpreadsheetMeta }> {
  const existingSet = new Set(existingTabs.map((t) => t.title));
  const missingTabs = Object.keys(POS_SHEET_SCHEMAS).filter((name) => !existingSet.has(name));

  if (missingTabs.length > 0) {
    const requests = missingTabs.map((title) => ({
      addSheet: {
        properties: {
          title,
          gridProperties: { frozenRowCount: 1 },
        },
      },
    }));

    await googleFetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
      accessToken,
      {
        method: 'POST',
        body: JSON.stringify({ requests }),
      }
    );

    const headerData = missingTabs.map((title) => ({
      range: `${quoteSheetName(title)}!A1`,
      majorDimension: 'ROWS',
      values: [POS_SHEET_SCHEMAS[title]],
    }));

    await googleFetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(
        spreadsheetId
      )}/values:batchUpdate`,
      accessToken,
      {
        method: 'POST',
        body: JSON.stringify({
          valueInputOption: 'RAW',
          data: headerData,
        }),
      }
    );
  }

  const meta = await getSpreadsheetMetadata(accessToken, spreadsheetId);
  return { createdTabs: missingTabs, meta };
}

export function buildSheetDataRows(db: PosDatabaseState): Record<string, (string | number | boolean)[][]> {
  const settingsRows: (string | number | boolean)[][] = [
    ['Shop_Name', sanitizeSheetCell(db.settings.shopName), 'Shop display name', ''],
    ['Shop_Address', sanitizeSheetCell(db.settings.shopAddress), 'Shop address for receipts', ''],
    ['Shop_Phone', sanitizeSheetCell(db.settings.shopPhone), 'Shop contact phone', ''],
    ['Receipt_Footer', sanitizeSheetCell(db.settings.receiptFooter), 'Thermal receipt footer', ''],
    ['Currency', db.settings.currency || '৳', 'Currency symbol', ''],
    ['Timezone', db.settings.timezone || 'Asia/Dhaka', 'System timezone', ''],
    ['Low_Stock_Default', String(db.settings.lowStockDefault), 'Default low stock alert', ''],
    ['Invoice_Year', db.sequences.invoiceYear, 'Active invoice sequence year', ''],
    ['Next_Product_Seq', String(db.sequences.product), 'Next unique product sequence', ''],
    ['Next_Category_Seq', String(db.sequences.category), 'Next unique category sequence', ''],
    ['Next_Customer_Seq', String(db.sequences.customer), 'Next unique customer sequence', ''],
    ['Next_Sale_Seq', String(db.sequences.sale), 'Next sequential invoice number', ''],
    ['Next_SaleItem_Seq', String(db.sequences.saleItem), 'Next sale item row sequence', ''],
    ['Next_Payment_Seq', String(db.sequences.payment), 'Next payment sequence', ''],
    ['Next_Stock_Seq', String(db.sequences.stock), 'Next stock history sequence', ''],
    ['Next_User_Seq', String(db.sequences.user), 'Next user sequence', ''],
    ['Next_Audit_Seq', String(db.sequences.audit), 'Next audit log sequence', ''],
  ];

  return {
    Products: [
      POS_SHEET_SCHEMAS.Products,
      ...db.products.map((p) => [
        p.productId,
        sanitizeSheetCell(p.barcode),
        sanitizeSheetCell(p.name),
        p.categoryId,
        sanitizeSheetCell(p.categoryName),
        sanitizeSheetCell(p.unit),
        p.costPrice,
        p.sellPrice,
        p.stockQty,
        p.minStockAlert,
        p.status,
        p.createdAt,
        p.updatedAt,
      ]),
    ],
    Categories: [
      POS_SHEET_SCHEMAS.Categories,
      ...db.categories.map((c) => [
        c.categoryId,
        sanitizeSheetCell(c.name),
        sanitizeSheetCell(c.description),
        c.status,
        c.createdAt,
      ]),
    ],
    Sales: [
      POS_SHEET_SCHEMAS.Sales,
      ...db.sales.map((s) => [
        s.invoiceNo,
        s.saleDate,
        s.saleTimestamp,
        s.cashierId,
        sanitizeSheetCell(s.cashierName),
        s.customerId,
        sanitizeSheetCell(s.customerName),
        sanitizeSheetCell(s.customerPhone),
        s.subtotal,
        s.discountType,
        s.discountValue,
        s.discountAmount,
        s.totalAmount,
        s.paidAmount,
        s.dueAmount,
        s.changeAmount,
        sanitizeSheetCell(s.paymentSummary),
        s.status,
        sanitizeSheetCell(s.notes),
      ]),
    ],
    Sale_Items: [
      POS_SHEET_SCHEMAS.Sale_Items,
      ...db.saleItems.map((si) => [
        si.itemRowId,
        si.invoiceNo,
        si.productId,
        sanitizeSheetCell(si.barcode),
        sanitizeSheetCell(si.productName),
        sanitizeSheetCell(si.categoryName),
        si.qty,
        si.returnedQty,
        si.costPrice,
        si.unitPrice,
        si.lineTotal,
        si.lineProfit,
      ]),
    ],
    Payments: [
      POS_SHEET_SCHEMAS.Payments,
      ...db.payments.map((pay) => [
        pay.paymentId,
        pay.paymentDate,
        pay.paymentTimestamp,
        pay.invoiceNo,
        pay.customerId,
        sanitizeSheetCell(pay.customerName),
        pay.paymentType,
        pay.method,
        pay.amount,
        sanitizeSheetCell(pay.reference),
        pay.receivedById,
        sanitizeSheetCell(pay.receivedByName),
        '',
      ]),
    ],
    Stock_History: [
      POS_SHEET_SCHEMAS.Stock_History,
      ...db.stockHistory.map((sh) => [
        sh.stockLogId,
        sh.timestamp,
        sh.productId,
        sanitizeSheetCell(sh.barcode),
        sanitizeSheetCell(sh.productName),
        sh.actionType,
        sh.qtyChange,
        sh.previousStock,
        sh.newStock,
        sanitizeSheetCell(sh.referenceId),
        sanitizeSheetCell(sh.reason),
        sh.userId,
        sanitizeSheetCell(sh.userName),
      ]),
    ],
    Customers: [
      POS_SHEET_SCHEMAS.Customers,
      ...db.customers.map((cu) => [
        cu.customerId,
        sanitizeSheetCell(cu.name),
        sanitizeSheetCell(cu.phone),
        sanitizeSheetCell(cu.address),
        cu.totalPurchases,
        cu.totalPaid,
        cu.totalDue,
        cu.status,
        cu.createdAt,
        cu.updatedAt,
      ]),
    ],
    Returns: [POS_SHEET_SCHEMAS.Returns],
    Expenses: [POS_SHEET_SCHEMAS.Expenses],
    Settings: [POS_SHEET_SCHEMAS.Settings, ...settingsRows],
    Users: [
      POS_SHEET_SCHEMAS.Users,
      ...db.users.map((u) => [
        u.userId,
        sanitizeSheetCell(u.username),
        sanitizeSheetCell(u.fullName),
        u.role,
        u.salt,
        u.passwordHash,
        u.status,
        u.lastLogin,
        u.createdAt,
      ]),
    ],
    Audit_Log: [
      POS_SHEET_SCHEMAS.Audit_Log,
      ...db.auditLogs.map((l) => [
        l.logId,
        l.timestamp,
        l.userId,
        sanitizeSheetCell(l.username),
        l.role,
        sanitizeSheetCell(l.action),
        sanitizeSheetCell(l.module),
        sanitizeSheetCell(l.details),
      ]),
    ],
  };
}

export async function pushDatabaseToGoogleSheet(
  accessToken: string,
  spreadsheetId: string,
  db: PosDatabaseState
): Promise<void> {
  const meta = await getSpreadsheetMetadata(accessToken, spreadsheetId);
  const existingSet = new Set(meta.tabs.map((t) => t.title));
  const missingTabs = Object.keys(POS_SHEET_SCHEMAS).filter((t) => !existingSet.has(t));

  if (missingTabs.length > 0) {
    await initializeMissingPosTabs(accessToken, spreadsheetId, meta.tabs);
  }

  const sheetMap = buildSheetDataRows(db);
  const tabNames = Object.keys(sheetMap);

  // Clear existing ranges in one batch so stale trailing rows are removed
  await googleFetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(
      spreadsheetId
    )}/values:batchClear`,
    accessToken,
    {
      method: 'POST',
      body: JSON.stringify({
        ranges: tabNames.map((t) => `${quoteSheetName(t)}!A:Z`),
      }),
    }
  );

  // Write all tabs in one batchUpdate with RAW input (preserves leading zeros & blocks formula execution)
  await googleFetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(
      spreadsheetId
    )}/values:batchUpdate`,
    accessToken,
    {
      method: 'POST',
      body: JSON.stringify({
        valueInputOption: 'RAW',
        data: tabNames.map((t) => ({
          range: `${quoteSheetName(t)}!A1`,
          majorDimension: 'ROWS',
          values: sheetMap[t],
        })),
      }),
    }
  );
}

function parseMaxSeq(ids: string[], fallback: number): number {
  let max = fallback - 1;
  for (const id of ids) {
    const parts = String(id).split('-');
    const tail = parseInt(parts[parts.length - 1], 10);
    if (!isNaN(tail) && tail > max) max = tail;
  }
  return max + 1;
}

export async function pullDatabaseFromGoogleSheet(
  accessToken: string,
  spreadsheetId: string,
  fallbackDb: PosDatabaseState
): Promise<{ db: PosDatabaseState; loadedTabs: string[] }> {
  const meta = await getSpreadsheetMetadata(accessToken, spreadsheetId);
  const existingTitles = new Set(meta.tabs.map((t) => t.title));
  const targetTabs = [
    'Products',
    'Categories',
    'Sales',
    'Sale_Items',
    'Payments',
    'Stock_History',
    'Customers',
    'Settings',
    'Users',
    'Audit_Log',
  ].filter((t) => existingTitles.has(t));

  if (targetTabs.length === 0) {
    throw new Error('Selected spreadsheet does not contain any POS tabs yet. Initialize POS tabs first.');
  }

  const rangesQuery = targetTabs
    .map((t) => `ranges=${encodeURIComponent(`${quoteSheetName(t)}!A1:Z2000`)}`)
    .join('&');

  const batchRes = await googleFetch<{
    valueRanges?: { range: string; values?: string[][] }[];
  }>(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(
      spreadsheetId
    )}/values:batchGet?${rangesQuery}`,
    accessToken
  );

  const byTab: Record<string, string[][]> = {};
  (batchRes.valueRanges || []).forEach((vr, idx) => {
    const tabName = targetTabs[idx];
    byTab[tabName] = vr.values || [];
  });

  // Parse Settings
  const settingsMap: Record<string, string> = {};
  const settingsRows = (byTab.Settings || []).slice(1);
  for (const row of settingsRows) {
    const k = String(row[0] || '').trim();
    if (k) settingsMap[k] = String(row[1] ?? '');
  }

  const categories: CategoryRecord[] = (byTab.Categories || [])
    .slice(1)
    .filter((r) => r[0] && r[1])
    .map((r) => ({
      categoryId: String(r[0]),
      name: String(r[1]),
      description: String(r[2] || ''),
      status: (r[3] === 'Inactive' ? 'Inactive' : 'Active') as RecordStatus,
      createdAt: String(r[4] || ''),
    }));

  const products: ProductRecord[] = (byTab.Products || [])
    .slice(1)
    .filter((r) => r[0] && r[2])
    .map((r) => ({
      productId: String(r[0]),
      barcode: String(r[1] || ''),
      name: String(r[2]),
      categoryId: String(r[3] || ''),
      categoryName: String(r[4] || ''),
      unit: String(r[5] || 'pcs'),
      costPrice: roundMoney(Number(r[6] || 0)),
      sellPrice: roundMoney(Number(r[7] || 0)),
      stockQty: roundMoney(Number(r[8] || 0)),
      minStockAlert: roundMoney(Number(r[9] || 5)),
      status: (r[10] === 'Inactive' ? 'Inactive' : 'Active') as RecordStatus,
      createdAt: String(r[11] || ''),
      updatedAt: String(r[12] || ''),
    }));

  const sales: SaleRecord[] = (byTab.Sales || [])
    .slice(1)
    .filter((r) => r[0])
    .map((r) => ({
      invoiceNo: String(r[0]),
      saleDate: String(r[1] || ''),
      saleTimestamp: String(r[2] || ''),
      cashierId: String(r[3] || ''),
      cashierName: String(r[4] || ''),
      customerId: String(r[5] || ''),
      customerName: String(r[6] || 'Walk-in Customer'),
      customerPhone: String(r[7] || ''),
      subtotal: roundMoney(Number(r[8] || 0)),
      discountType: (r[9] === 'BDT' || r[9] === 'PERCENT' ? r[9] : 'NONE') as SaleRecord['discountType'],
      discountValue: roundMoney(Number(r[10] || 0)),
      discountAmount: roundMoney(Number(r[11] || 0)),
      totalAmount: roundMoney(Number(r[12] || 0)),
      paidAmount: roundMoney(Number(r[13] || 0)),
      dueAmount: roundMoney(Number(r[14] || 0)),
      changeAmount: roundMoney(Number(r[15] || 0)),
      paymentSummary: String(r[16] || ''),
      status: (r[17] === 'Partial' || r[17] === 'Due' ? r[17] : 'Paid') as SaleRecord['status'],
      notes: String(r[18] || ''),
    }));

  const saleItems: SaleItemRecord[] = (byTab.Sale_Items || [])
    .slice(1)
    .filter((r) => r[0] && r[1])
    .map((r) => ({
      itemRowId: String(r[0]),
      invoiceNo: String(r[1]),
      productId: String(r[2] || ''),
      barcode: String(r[3] || ''),
      productName: String(r[4] || ''),
      categoryName: String(r[5] || ''),
      qty: roundMoney(Number(r[6] || 0)),
      returnedQty: roundMoney(Number(r[7] || 0)),
      costPrice: roundMoney(Number(r[8] || 0)),
      unitPrice: roundMoney(Number(r[9] || 0)),
      lineTotal: roundMoney(Number(r[10] || 0)),
      lineProfit: roundMoney(Number(r[11] || 0)),
    }));

  const payments: PaymentRecord[] = (byTab.Payments || [])
    .slice(1)
    .filter((r) => r[0])
    .map((r) => ({
      paymentId: String(r[0]),
      paymentDate: String(r[1] || ''),
      paymentTimestamp: String(r[2] || ''),
      invoiceNo: String(r[3] || ''),
      customerId: String(r[4] || ''),
      customerName: String(r[5] || ''),
      paymentType: (r[6] === 'DUE_COLLECTION' || r[6] === 'REFUND' ? r[6] : 'SALE') as PaymentRecord['paymentType'],
      method: (['Cash', 'bKash', 'Nagad', 'Rocket', 'Card'].includes(r[7])
        ? r[7]
        : 'Cash') as PaymentMethod,
      amount: roundMoney(Number(r[8] || 0)),
      reference: String(r[9] || ''),
      receivedById: String(r[10] || ''),
      receivedByName: String(r[11] || ''),
    }));

  const stockHistory: StockHistoryRecord[] = (byTab.Stock_History || [])
    .slice(1)
    .filter((r) => r[0])
    .map((r) => ({
      stockLogId: String(r[0]),
      timestamp: String(r[1] || ''),
      productId: String(r[2] || ''),
      barcode: String(r[3] || ''),
      productName: String(r[4] || ''),
      actionType: (['OPENING_STOCK', 'STOCK_IN', 'STOCK_OUT', 'SALE', 'RETURN'].includes(r[5])
        ? r[5]
        : 'STOCK_IN') as StockHistoryRecord['actionType'],
      qtyChange: roundMoney(Number(r[6] || 0)),
      previousStock: roundMoney(Number(r[7] || 0)),
      newStock: roundMoney(Number(r[8] || 0)),
      referenceId: String(r[9] || ''),
      reason: String(r[10] || ''),
      userId: String(r[11] || ''),
      userName: String(r[12] || ''),
    }));

  const customers: CustomerRecord[] = (byTab.Customers || [])
    .slice(1)
    .filter((r) => r[0])
    .map((r) => ({
      customerId: String(r[0]),
      name: String(r[1] || ''),
      phone: String(r[2] || ''),
      address: String(r[3] || ''),
      totalPurchases: roundMoney(Number(r[4] || 0)),
      totalPaid: roundMoney(Number(r[5] || 0)),
      totalDue: roundMoney(Number(r[6] || 0)),
      status: (r[7] === 'Inactive' ? 'Inactive' : 'Active') as RecordStatus,
      createdAt: String(r[8] || ''),
      updatedAt: String(r[9] || ''),
    }));

  const parsedUsers: UserRecord[] = (byTab.Users || [])
    .slice(1)
    .filter((r) => r[0] && r[1] && r[4] && r[5])
    .map((r) => ({
      userId: String(r[0]),
      username: String(r[1]),
      fullName: String(r[2] || r[1]),
      role: (r[3] === 'Admin' ? 'Admin' : 'Cashier') as UserRole,
      salt: String(r[4]),
      passwordHash: String(r[5]),
      status: (r[6] === 'Inactive' ? 'Inactive' : 'Active') as RecordStatus,
      lastLogin: String(r[7] || ''),
      createdAt: String(r[8] || ''),
    }));

  const auditLogs: AuditLogRecord[] = (byTab.Audit_Log || [])
    .slice(1)
    .filter((r) => r[0])
    .map((r) => ({
      logId: String(r[0]),
      timestamp: String(r[1] || ''),
      userId: String(r[2] || ''),
      username: String(r[3] || ''),
      role: String(r[4] || ''),
      action: String(r[5] || ''),
      module: String(r[6] || ''),
      details: String(r[7] || ''),
    }));

  const nextDb: PosDatabaseState = {
    settings: {
      shopName: settingsMap.Shop_Name || fallbackDb.settings.shopName,
      shopAddress: settingsMap.Shop_Address || fallbackDb.settings.shopAddress,
      shopPhone: settingsMap.Shop_Phone || fallbackDb.settings.shopPhone,
      receiptFooter: settingsMap.Receipt_Footer || fallbackDb.settings.receiptFooter,
      lowStockDefault: Number(settingsMap.Low_Stock_Default || fallbackDb.settings.lowStockDefault),
      currency: settingsMap.Currency || '৳',
      timezone: settingsMap.Timezone || 'Asia/Dhaka',
    },
    sequences: {
      invoiceYear: settingsMap.Invoice_Year || currentYearDhaka(),
      product: parseMaxSeq(
        products.map((p) => p.productId),
        Number(settingsMap.Next_Product_Seq || fallbackDb.sequences.product)
      ),
      category: parseMaxSeq(
        categories.map((c) => c.categoryId),
        Number(settingsMap.Next_Category_Seq || fallbackDb.sequences.category)
      ),
      customer: parseMaxSeq(
        customers.map((c) => c.customerId),
        Number(settingsMap.Next_Customer_Seq || fallbackDb.sequences.customer)
      ),
      sale: parseMaxSeq(
        sales.map((s) => s.invoiceNo),
        Number(settingsMap.Next_Sale_Seq || fallbackDb.sequences.sale)
      ),
      saleItem: parseMaxSeq(
        saleItems.map((si) => si.itemRowId),
        Number(settingsMap.Next_SaleItem_Seq || fallbackDb.sequences.saleItem)
      ),
      payment: parseMaxSeq(
        payments.map((p) => p.paymentId),
        Number(settingsMap.Next_Payment_Seq || fallbackDb.sequences.payment)
      ),
      stock: parseMaxSeq(
        stockHistory.map((sh) => sh.stockLogId),
        Number(settingsMap.Next_Stock_Seq || fallbackDb.sequences.stock)
      ),
      user: parseMaxSeq(
        parsedUsers.map((u) => u.userId),
        Number(settingsMap.Next_User_Seq || fallbackDb.sequences.user)
      ),
      audit: parseMaxSeq(
        auditLogs.map((l) => l.logId),
        Number(settingsMap.Next_Audit_Seq || fallbackDb.sequences.audit)
      ),
    },
    users: parsedUsers.length > 0 ? parsedUsers : fallbackDb.users,
    categories: categories.length > 0 || existingTitles.has('Categories') ? categories : fallbackDb.categories,
    products: products.length > 0 || existingTitles.has('Products') ? products : fallbackDb.products,
    stockHistory,
    customers,
    sales,
    saleItems,
    payments,
    auditLogs,
  };

  return { db: nextDb, loadedTabs: targetTabs };
}
