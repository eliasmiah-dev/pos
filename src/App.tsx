import React, { useEffect, useMemo, useRef, useState } from 'react';
import { User } from 'firebase/auth';
import {
  ArrowDown,
  ArrowUp,
  Ban,
  Barcode,
  Boxes,
  Check,
  CheckCircle2,
  Clock,
  CloudUpload,
  DollarSign,
  Download,
  ExternalLink,
  Eye,
  EyeOff,
  FileSpreadsheet,
  FileText,
  FolderOpen,
  History,
  KeyRound,
  LogOut,
  Menu,
  PackagePlus,
  Pencil,
  Plus,
  Printer,
  Receipt,
  RefreshCw,
  RotateCcw,
  Search,
  Settings,
  Shield,
  ShoppingCart,
  Store,
  Tags,
  Trash2,
  Truck,
  UserPlus,
  Users,
  Wallet,
  X,
} from 'lucide-react';
import {
  clearGoogleAccessToken,
  getGoogleAccessToken,
  googleSignIn,
  googleSignOut,
  initGoogleAuth,
} from './googleAuth';
import {
  createPosSpreadsheet,
  DriveSpreadsheetFile,
  extractSpreadsheetId,
  getSpreadsheetMetadata,
  GoogleAuthExpiredError,
  initializeMissingPosTabs,
  listDriveSpreadsheets,
  POS_SHEET_SCHEMAS,
  pullDatabaseFromGoogleSheet,
  pushDatabaseToGoogleSheet,
  SpreadsheetMeta,
} from './googleSheetsSync';
import {
  CategoryRecord,
  createInitialDatabase,
  currentYearDhaka,
  DiscountType,
  formatBDT,
  formatId,
  generateSalt,
  hashPassword,
  loadDatabaseSync,
  nowDhaka,
  PaymentMethod,
  PosDatabaseState,
  ProductRecord,
  RecordStatus,
  roundMoney,
  SafeUser,
  SaleRecord,
  saveDatabaseSync,
  STORAGE_SESSION_KEY,
  todayDhaka,
  toSafeUser,
  UserRole,
} from './posEngine';

type NavId =
  | 'dashboard'
  | 'pos'
  | 'my-sales'
  | 'products'
  | 'customers'
  | 'returns'
  | 'expenses'
  | 'reports'
  | 'sheets'
  | 'users'
  | 'settings';

interface NavItem {
  id: NavId;
  label: string;
  roles: UserRole[];
  stage: number;
  icon: React.ReactNode;
}

interface CartItem {
  productId: string;
  barcode: string;
  name: string;
  unit: string;
  sellPrice: number;
  maxStock: number;
  qty: number;
}

interface PaymentInputRow {
  method: PaymentMethod;
  amount: string;
  reference: string;
}

interface InvoiceBundle {
  sale: SaleRecord;
  items: {
    productId: string;
    barcode: string;
    productName: string;
    qty: number;
    unitPrice: number;
    lineTotal: number;
  }[];
  payments: {
    method: PaymentMethod;
    amount: number;
    reference: string;
  }[];
}

interface ToastMessage {
  id: number;
  text: string;
  tone: 'success' | 'warning' | 'danger';
}

interface ConfirmDialogState {
  title: string;
  description: string;
  details: string[];
  confirmLabel: string;
  destructive?: boolean;
  onConfirm: () => Promise<void>;
}

const STORAGE_SHEET_LINK_KEY = 'bd_retail_pos_sheet_link_v1';

const NAV_ITEMS: NavItem[] = [
  { id: 'dashboard', label: 'Dashboard', roles: ['Admin'], stage: 5, icon: <DollarSign className="w-4 h-4" /> },
  { id: 'pos', label: 'POS Billing', roles: ['Admin', 'Cashier'], stage: 3, icon: <ShoppingCart className="w-4 h-4" /> },
  { id: 'my-sales', label: 'My Sales', roles: ['Cashier'], stage: 3, icon: <Receipt className="w-4 h-4" /> },
  { id: 'products', label: 'Products & Stock', roles: ['Admin'], stage: 2, icon: <Boxes className="w-4 h-4" /> },
  { id: 'customers', label: 'Customers & Due', roles: ['Admin'], stage: 4, icon: <Users className="w-4 h-4" /> },
  { id: 'returns', label: 'Sales Returns', roles: ['Admin'], stage: 4, icon: <RotateCcw className="w-4 h-4" /> },
  { id: 'expenses', label: 'Expenses', roles: ['Admin'], stage: 4, icon: <Wallet className="w-4 h-4" /> },
  { id: 'reports', label: 'Reports', roles: ['Admin'], stage: 5, icon: <FileText className="w-4 h-4" /> },
  { id: 'sheets', label: 'Google Sheets', roles: ['Admin'], stage: 1, icon: <FileSpreadsheet className="w-4 h-4" /> },
  { id: 'users', label: 'Users', roles: ['Admin'], stage: 1, icon: <Shield className="w-4 h-4" /> },
  { id: 'settings', label: 'Settings', roles: ['Admin'], stage: 1, icon: <Settings className="w-4 h-4" /> },
];

const PAYMENT_METHODS: PaymentMethod[] = ['Cash', 'bKash', 'Nagad', 'Rocket', 'Card'];
const PRODUCT_UNITS = ['pcs', 'kg', 'gm', 'litre', 'pack', 'box', 'bottle', 'dozen'];

export default function App() {
  const [db, setDb] = useState<PosDatabaseState | null>(null);
  const [currentUser, setCurrentUser] = useState<SafeUser | null>(null);
  const [activeNav, setActiveNav] = useState<NavId>('pos');
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);
  const [dhakaTime, setDhakaTime] = useState('');
  const [toasts, setToasts] = useState<ToastMessage[]>([]);

  // Google Workspace Auth & Sheets state (token kept strictly in memory)
  const [needsGoogleAuth, setNeedsGoogleAuth] = useState(true);
  const [googleUser, setGoogleUser] = useState<User | null>(null);
  const [isGoogleSigningIn, setIsGoogleSigningIn] = useState(false);
  const [linkedSheetId, setLinkedSheetId] = useState('');
  const [linkedSheetMeta, setLinkedSheetMeta] = useState<SpreadsheetMeta | null>(null);
  const [driveFiles, setDriveFiles] = useState<DriveSpreadsheetFile[]>([]);
  const [driveSearch, setDriveSearch] = useState('');
  const [driveLoading, setDriveLoading] = useState(false);
  const [manualSheetInput, setManualSheetInput] = useState('');
  const [newSheetTitle, setNewSheetTitle] = useState('BD Retail POS Database');
  const [hasUnsyncedChanges, setHasUnsyncedChanges] = useState(false);
  const [lastSyncedAt, setLastSyncedAt] = useState('');
  const [sheetsBusy, setSheetsBusy] = useState(false);
  const [confirmDialog, setConfirmDialog] = useState<ConfirmDialogState | null>(null);
  const [confirmBusy, setConfirmBusy] = useState(false);

  // Login state
  const [loginUsername, setLoginUsername] = useState('');
  const [loginPassword, setLoginPassword] = useState('');
  const [showLoginPass, setShowLoginPass] = useState(false);
  const [loginError, setLoginError] = useState('');
  const [loginBusy, setLoginBusy] = useState(false);

  // POS state
  const [posTab, setPosTab] = useState<'billing' | 'invoices'>('billing');
  const [posSearch, setPosSearch] = useState('');
  const [posCatFilter, setPosCatFilter] = useState('');
  const [cart, setCart] = useState<CartItem[]>([]);
  const [custPhone, setCustPhone] = useState('');
  const [custName, setCustName] = useState('');
  const [discountType, setDiscountType] = useState<'BDT' | 'PERCENT'>('BDT');
  const [discountValue, setDiscountValue] = useState('0');
  const [paymentRows, setPaymentRows] = useState<PaymentInputRow[]>([
    { method: 'Cash', amount: '', reference: '' },
  ]);
  const [invSearch, setInvSearch] = useState('');
  const [invDate, setInvDate] = useState('');
  const [mySalesDate, setMySalesDate] = useState('');
  const [invoiceModalData, setInvoiceModalData] = useState<InvoiceBundle | null>(null);
  const posSearchRef = useRef<HTMLInputElement | null>(null);

  // Products & Stock state
  const [prodTab, setProdTab] = useState<'list' | 'categories' | 'history'>('list');
  const [prodSearch, setProdSearch] = useState('');
  const [prodCatFilter, setProdCatFilter] = useState('');
  const [prodStatusFilter, setProdStatusFilter] = useState('Active');
  const [histProdFilter, setHistProdFilter] = useState('');
  const [histActionFilter, setHistActionFilter] = useState('');

  // Product modal
  const [productModalOpen, setProductModalOpen] = useState(false);
  const [editingProdId, setEditingProdId] = useState('');
  const [prodBarcode, setProdBarcode] = useState('');
  const [prodName, setProdName] = useState('');
  const [prodCategoryId, setProdCategoryId] = useState('');
  const [prodUnit, setProdUnit] = useState('pcs');
  const [prodCostPrice, setProdCostPrice] = useState('');
  const [prodSellPrice, setProdSellPrice] = useState('');
  const [prodMinAlert, setProdMinAlert] = useState('5');
  const [prodOpeningStock, setProdOpeningStock] = useState('0');
  const [prodStatus, setProdStatus] = useState<'Active' | 'Inactive'>('Active');

  // Category modal
  const [catModalOpen, setCatModalOpen] = useState(false);
  const [editingCatId, setEditingCatId] = useState('');
  const [catName, setCatName] = useState('');
  const [catDesc, setCatDesc] = useState('');
  const [catStatus, setCatStatus] = useState<'Active' | 'Inactive'>('Active');

  // Stock modal
  const [stockModalProd, setStockModalProd] = useState<ProductRecord | null>(null);
  const [stockAction, setStockAction] = useState<'STOCK_IN' | 'STOCK_OUT'>('STOCK_IN');
  const [stockQty, setStockQty] = useState('');
  const [stockReason, setStockReason] = useState('');

  // User modal
  const [userModalOpen, setUserModalOpen] = useState(false);
  const [editingUserId, setEditingUserId] = useState('');
  const [userFormUsername, setUserFormUsername] = useState('');
  const [userFormFullName, setUserFormFullName] = useState('');
  const [userFormRole, setUserFormRole] = useState<UserRole>('Cashier');
  const [userFormStatus, setUserFormStatus] = useState<'Active' | 'Inactive'>('Active');
  const [userFormPassword, setUserFormPassword] = useState('');

  // Change password modal
  const [changePassOpen, setChangePassOpen] = useState(false);
  const [currPass, setCurrPass] = useState('');
  const [newPass, setNewPass] = useState('');
  const [confPass, setConfPass] = useState('');

  // Settings form state
  const [setShopName, setSetShopName] = useState('');
  const [setShopAddress, setSetShopAddress] = useState('');
  const [setShopPhone, setSetShopPhone] = useState('');
  const [setLowStock, setSetLowStock] = useState('5');
  const [setReceiptFooter, setSetReceiptFooter] = useState('');

  const addToast = (text: string, tone: 'success' | 'warning' | 'danger' = 'success') => {
    const id = Date.now() + Math.random();
    setToasts((prev) => [...prev, { id, text, tone }]);
    setTimeout(() => {
      setToasts((prev) => prev.filter((t) => t.id !== id));
    }, 4000);
  };

  useEffect(() => {
    const unsubscribe = initGoogleAuth(
      (user) => {
        setGoogleUser(user);
        setNeedsGoogleAuth(false);
      },
      () => {
        setGoogleUser(null);
        setNeedsGoogleAuth(true);
      }
    );
    return () => unsubscribe();
  }, []);

  useEffect(() => {
    let mounted = true;
    (async () => {
      let existing = loadDatabaseSync();
      if (!existing) {
        existing = await createInitialDatabase();
        saveDatabaseSync(existing);
      }
      if (!mounted) return;
      setDb(existing);
      syncSettingsFields(existing);

      try {
        const savedSheetId = localStorage.getItem(STORAGE_SHEET_LINK_KEY);
        if (savedSheetId) {
          setLinkedSheetId(savedSheetId);
          setManualSheetInput(savedSheetId);
        }
      } catch {
        // ignore
      }

      try {
        const savedUserId = sessionStorage.getItem(STORAGE_SESSION_KEY);
        if (savedUserId) {
          const found = existing.users.find((u) => u.userId === savedUserId && u.status === 'Active');
          if (found) {
            setCurrentUser(toSafeUser(found));
            setActiveNav('pos');
          }
        }
      } catch {
        // Ignore sessionStorage errors
      }
    })();

    const tick = () => {
      try {
        setDhakaTime(
          new Intl.DateTimeFormat('en-GB', {
            timeZone: 'Asia/Dhaka',
            hour: '2-digit',
            minute: '2-digit',
            second: '2-digit',
            hour12: true,
          }).format(new Date())
        );
      } catch {
        // ignore
      }
    };
    tick();
    const timer = setInterval(tick, 1000);
    return () => {
      mounted = false;
      clearInterval(timer);
    };
  }, []);

  const syncSettingsFields = (state: PosDatabaseState) => {
    setSetShopName(state.settings.shopName);
    setSetShopAddress(state.settings.shopAddress);
    setSetShopPhone(state.settings.shopPhone);
    setSetLowStock(String(state.settings.lowStockDefault));
    setSetReceiptFooter(state.settings.receiptFooter);
  };

  const commitDb = (nextDb: PosDatabaseState, markDirty = true) => {
    saveDatabaseSync(nextDb);
    setDb(nextDb);
    if (markDirty && linkedSheetId) {
      setHasUnsyncedChanges(true);
    }
  };

  const appendAudit = (
    state: PosDatabaseState,
    actor: SafeUser,
    action: string,
    moduleName: string,
    details: string
  ): PosDatabaseState => {
    const seq = state.sequences.audit;
    const logId = formatId('LOG', seq, 6);
    return {
      ...state,
      sequences: { ...state.sequences, audit: seq + 1 },
      auditLogs: [
        {
          logId,
          timestamp: nowDhaka(),
          userId: actor.userId,
          username: actor.username,
          role: actor.role,
          action,
          module: moduleName,
          details,
        },
        ...state.auditLogs,
      ].slice(0, 100),
    };
  };

  /* ==========================================================================
   * GOOGLE AUTH & SHEETS INTEGRATION HANDLERS
   * ======================================================================== */

  const requireValidGoogleToken = (): string | null => {
    const token = getGoogleAccessToken();
    if (!token) {
      setNeedsGoogleAuth(true);
      addToast('Please sign in with Google to access Google Sheets.', 'warning');
      return null;
    }
    return token;
  };

  const handleGoogleLogin = async () => {
    setIsGoogleSigningIn(true);
    try {
      const result = await googleSignIn();
      setGoogleUser(result.user);
      setNeedsGoogleAuth(false);
      addToast(`Connected Google account: ${result.user.email || result.user.displayName}`, 'success');

      // Load Drive spreadsheets and existing linked spreadsheet metadata
      await loadDriveFilesWithToken(result.accessToken, driveSearch);
      if (linkedSheetId) {
        try {
          const meta = await getSpreadsheetMetadata(result.accessToken, linkedSheetId);
          setLinkedSheetMeta(meta);
        } catch {
          // Linked sheet might no longer exist or lack access
        }
      }
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : 'Google Sign-In failed.';
      addToast(msg, 'danger');
    } finally {
      setIsGoogleSigningIn(false);
    }
  };

  const handleGoogleLogout = async () => {
    await googleSignOut();
    setGoogleUser(null);
    setNeedsGoogleAuth(true);
    setDriveFiles([]);
    setLinkedSheetMeta(null);
    addToast('Disconnected Google account.', 'success');
  };

  const handleGoogleApiError = (err: unknown, fallbackMessage: string) => {
    if (err instanceof GoogleAuthExpiredError) {
      clearGoogleAccessToken();
      setNeedsGoogleAuth(true);
      addToast(err.message, 'warning');
      return;
    }
    const msg = err instanceof Error ? err.message : fallbackMessage;
    addToast(msg, 'danger');
  };

  const loadDriveFilesWithToken = async (token: string, query: string) => {
    setDriveLoading(true);
    try {
      const files = await listDriveSpreadsheets(token, query);
      setDriveFiles(files);
    } catch (err: unknown) {
      handleGoogleApiError(err, 'Failed to list Google Drive spreadsheets.');
    } finally {
      setDriveLoading(false);
    }
  };

  const handleSearchDriveFiles = async (e?: React.FormEvent) => {
    if (e) e.preventDefault();
    const token = requireValidGoogleToken();
    if (!token) return;
    await loadDriveFilesWithToken(token, driveSearch);
  };

  const handleConnectSpreadsheet = async (rawInput: string) => {
    const token = requireValidGoogleToken();
    if (!token) return;
    const spreadsheetId = extractSpreadsheetId(rawInput);
    if (!spreadsheetId) {
      addToast('Enter a valid Google Spreadsheet ID or URL.', 'warning');
      return;
    }
    setSheetsBusy(true);
    try {
      const meta = await getSpreadsheetMetadata(token, spreadsheetId);
      setLinkedSheetId(meta.spreadsheetId);
      setLinkedSheetMeta(meta);
      setManualSheetInput(meta.spreadsheetId);
      try {
        localStorage.setItem(STORAGE_SHEET_LINK_KEY, meta.spreadsheetId);
      } catch {
        // ignore
      }
      addToast(`Connected to "${meta.title}"`, 'success');
    } catch (err: unknown) {
      handleGoogleApiError(err, 'Could not open Google Spreadsheet.');
    } finally {
      setSheetsBusy(false);
    }
  };

  const requestCreatePosSpreadsheet = () => {
    if (!db) return;
    const token = requireValidGoogleToken();
    if (!token) return;
    const title = newSheetTitle.trim() || 'BD Retail POS Database';

    setConfirmDialog({
      title: 'Create New POS Google Spreadsheet?',
      description: `This will create a new Google Sheet named "${title}" in your Google Drive and write your current POS records into 12 worksheet tabs.`,
      details: [
        `Products: ${db.products.length} rows`,
        `Categories: ${db.categories.length} rows`,
        `Sales: ${db.sales.length} invoices (${db.saleItems.length} line items)`,
        `Customers: ${db.customers.length} rows, Users: ${db.users.length} rows`,
        'Additional tabs: Payments, Stock_History, Returns, Expenses, Settings, Audit_Log',
      ],
      confirmLabel: 'Create & Populate Sheet',
      onConfirm: async () => {
        const freshToken = requireValidGoogleToken();
        if (!freshToken) return;
        const meta = await createPosSpreadsheet(freshToken, title, db);
        setLinkedSheetId(meta.spreadsheetId);
        setLinkedSheetMeta(meta);
        setManualSheetInput(meta.spreadsheetId);
        setHasUnsyncedChanges(false);
        setLastSyncedAt(nowDhaka());
        try {
          localStorage.setItem(STORAGE_SHEET_LINK_KEY, meta.spreadsheetId);
        } catch {
          // ignore
        }
        await loadDriveFilesWithToken(freshToken, driveSearch);
        addToast(`Created Google Sheet "${meta.title}"!`, 'success');
      },
    });
  };

  const requestInitializeMissingTabs = () => {
    if (!linkedSheetMeta) return;
    const token = requireValidGoogleToken();
    if (!token) return;

    const existingSet = new Set(linkedSheetMeta.tabs.map((t) => t.title));
    const missing = Object.keys(POS_SHEET_SCHEMAS).filter((t) => !existingSet.has(t));
    if (missing.length === 0) {
      addToast('All 12 POS tabs already exist in this spreadsheet.', 'success');
      return;
    }

    setConfirmDialog({
      title: 'Create Missing POS Tabs?',
      description: `Add ${missing.length} missing worksheet tab(s) with header rows to "${linkedSheetMeta.title}"? Existing tabs will not be modified.`,
      details: missing.map((t) => `New tab: ${t} (${POS_SHEET_SCHEMAS[t].length} columns)`),
      confirmLabel: `Create ${missing.length} Tab(s)`,
      onConfirm: async () => {
        const freshToken = requireValidGoogleToken();
        if (!freshToken) return;
        const res = await initializeMissingPosTabs(freshToken, linkedSheetMeta.spreadsheetId, linkedSheetMeta.tabs);
        setLinkedSheetMeta(res.meta);
        addToast(`Added ${res.createdTabs.length} POS tab(s) to "${res.meta.title}".`, 'success');
      },
    });
  };

  const requestPushToGoogleSheet = () => {
    if (!db || !linkedSheetMeta) return;
    const token = requireValidGoogleToken();
    if (!token) return;

    setConfirmDialog({
      title: `Sync & Overwrite "${linkedSheetMeta.title}"?`,
      description:
        'This will update the 12 POS worksheet tabs in the connected Google Sheet with your current POS data. Existing cells in those POS tabs will be replaced.',
      details: [
        `Products: ${db.products.length} rows`,
        `Categories: ${db.categories.length} rows`,
        `Sales: ${db.sales.length} invoices | Sale_Items: ${db.saleItems.length} rows`,
        `Payments: ${db.payments.length} rows | Stock_History: ${db.stockHistory.length} rows`,
        `Customers: ${db.customers.length} rows | Users: ${db.users.length} rows`,
        `Settings & Audit_Log (${db.auditLogs.length} entries)`,
      ],
      confirmLabel: 'Confirm & Sync to Sheet',
      destructive: true,
      onConfirm: async () => {
        const freshToken = requireValidGoogleToken();
        if (!freshToken) return;
        await pushDatabaseToGoogleSheet(freshToken, linkedSheetMeta.spreadsheetId, db);
        const refreshedMeta = await getSpreadsheetMetadata(freshToken, linkedSheetMeta.spreadsheetId);
        setLinkedSheetMeta(refreshedMeta);
        setHasUnsyncedChanges(false);
        setLastSyncedAt(nowDhaka());
        addToast(`Synced all POS data to "${refreshedMeta.title}".`, 'success');
      },
    });
  };

  const requestPullFromGoogleSheet = () => {
    if (!db || !linkedSheetMeta) return;
    const token = requireValidGoogleToken();
    if (!token) return;

    setConfirmDialog({
      title: `Load Data from "${linkedSheetMeta.title}"?`,
      description:
        'This will fetch rows from the connected Google Sheet and replace your current local browser POS data.',
      details: [
        `Spreadsheet: ${linkedSheetMeta.title}`,
        `Detected tabs: ${linkedSheetMeta.tabs.map((t) => t.title).join(', ')}`,
      ],
      confirmLabel: 'Load from Google Sheet',
      destructive: true,
      onConfirm: async () => {
        const freshToken = requireValidGoogleToken();
        if (!freshToken) return;
        const { db: loadedDb, loadedTabs } = await pullDatabaseFromGoogleSheet(
          freshToken,
          linkedSheetMeta.spreadsheetId,
          db
        );
        saveDatabaseSync(loadedDb);
        setDb(loadedDb);
        syncSettingsFields(loadedDb);
        setHasUnsyncedChanges(false);
        setLastSyncedAt(nowDhaka());
        addToast(`Loaded ${loadedTabs.length} tabs from "${linkedSheetMeta.title}".`, 'success');
      },
    });
  };

  const handleConfirmDialogProceed = async () => {
    if (!confirmDialog) return;
    setConfirmBusy(true);
    try {
      await confirmDialog.onConfirm();
      setConfirmDialog(null);
    } catch (err: unknown) {
      handleGoogleApiError(err, 'Google Sheets operation failed.');
      if (err instanceof GoogleAuthExpiredError) {
        setConfirmDialog(null);
      }
    } finally {
      setConfirmBusy(false);
    }
  };

  /* ==========================================================================
   * AUTH HANDLERS
   * ======================================================================== */

  const handleLogin = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!db) return;
    setLoginError('');
    const uname = loginUsername.trim().toLowerCase();
    const pass = loginPassword;
    if (!uname || !pass) {
      setLoginError('Username and password are required.');
      return;
    }

    setLoginBusy(true);
    try {
      const matched = db.users.find((u) => u.username.toLowerCase() === uname);
      if (!matched) {
        setLoginError('Invalid username or password.');
        return;
      }
      if (matched.status !== 'Active') {
        setLoginError('Your account is inactive. Contact Admin.');
        return;
      }
      const computed = await hashPassword(pass, matched.salt);
      if (computed !== matched.passwordHash) {
        setLoginError('Invalid username or password.');
        return;
      }

      const now = nowDhaka();
      const safe = toSafeUser({ ...matched, lastLogin: now });
      const updatedUsers = db.users.map((u) =>
        u.userId === matched.userId ? { ...u, lastLogin: now } : u
      );
      const nextDb = appendAudit({ ...db, users: updatedUsers }, safe, 'LOGIN', 'Auth', 'User logged in');
      commitDb(nextDb, false);

      try {
        sessionStorage.setItem(STORAGE_SESSION_KEY, safe.userId);
      } catch {
        // ignore
      }
      setCurrentUser(safe);
      setActiveNav('pos');
      setLoginPassword('');
      addToast(`Welcome, ${safe.fullName}!`, 'success');
    } finally {
      setLoginBusy(false);
    }
  };

  const handleLogout = () => {
    if (db && currentUser) {
      const nextDb = appendAudit(db, currentUser, 'LOGOUT', 'Auth', 'User logged out');
      commitDb(nextDb, false);
    }
    try {
      sessionStorage.removeItem(STORAGE_SESSION_KEY);
    } catch {
      // ignore
    }
    setCurrentUser(null);
    setCart([]);
    addToast('Logged out successfully.', 'success');
  };

  const handleChangePassword = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!db || !currentUser) return;
    if (newPass.length < 6) {
      addToast('New password must be at least 6 characters.', 'danger');
      return;
    }
    if (newPass !== confPass) {
      addToast('Password confirmation does not match.', 'danger');
      return;
    }

    const userRow = db.users.find((u) => u.userId === currentUser.userId);
    if (!userRow) return;

    const currentHash = await hashPassword(currPass, userRow.salt);
    if (currentHash !== userRow.passwordHash) {
      addToast('Current password is incorrect.', 'danger');
      return;
    }

    const newSalt = generateSalt();
    const newHash = await hashPassword(newPass, newSalt);
    const updatedUsers = db.users.map((u) =>
      u.userId === currentUser.userId ? { ...u, salt: newSalt, passwordHash: newHash } : u
    );
    const nextDb = appendAudit(
      { ...db, users: updatedUsers },
      currentUser,
      'CHANGE_PASSWORD',
      'Auth',
      'Changed own password'
    );
    commitDb(nextDb);
    setChangePassOpen(false);
    setCurrPass('');
    setNewPass('');
    setConfPass('');
    addToast('Password updated successfully.', 'success');
  };

  /* ==========================================================================
   * POS CALCULATIONS & CHECKOUT
   * ======================================================================== */

  const posSummary = useMemo(() => {
    const subtotal = roundMoney(cart.reduce((sum, item) => sum + item.qty * item.sellPrice, 0));
    const discVal = Math.max(0, roundMoney(Number(discountValue || 0)));
    const discAmt =
      discountType === 'BDT'
        ? Math.min(discVal, subtotal)
        : roundMoney(subtotal * (Math.min(discVal, 100) / 100));
    const total = roundMoney(Math.max(0, subtotal - discAmt));

    let nonCash = 0;
    let cashTendered = 0;
    for (const p of paymentRows) {
      const amt = roundMoney(Number(p.amount || 0));
      if (amt > 0) {
        if (p.method === 'Cash') cashTendered = roundMoney(cashTendered + amt);
        else nonCash = roundMoney(nonCash + amt);
      }
    }

    const totalTendered = roundMoney(nonCash + cashTendered);
    const remainingAfterNonCash = roundMoney(Math.max(0, total - nonCash));
    const cashKept = roundMoney(Math.min(cashTendered, remainingAfterNonCash));
    const change = roundMoney(Math.max(0, cashTendered - remainingAfterNonCash));
    const paid = roundMoney(nonCash + cashKept);
    const due = roundMoney(Math.max(0, total - paid));

    return { subtotal, discVal, discAmt, total, nonCash, cashTendered, cashKept, totalTendered, change, paid, due };
  }, [cart, discountType, discountValue, paymentRows]);

  const addToCart = (product: ProductRecord, qtyToAdd = 1) => {
    if (product.stockQty <= 0) {
      addToast(`"${product.name}" is out of stock.`, 'warning');
      return;
    }
    setCart((prev) => {
      const existing = prev.find((c) => c.productId === product.productId);
      if (existing) {
        const nextQty = roundMoney(existing.qty + qtyToAdd);
        if (nextQty > product.stockQty) {
          addToast(`Max stock for "${product.name}" is ${product.stockQty}.`, 'warning');
          return prev;
        }
        return prev.map((c) => (c.productId === product.productId ? { ...c, qty: nextQty } : c));
      }
      if (qtyToAdd > product.stockQty) {
        addToast(`Max stock for "${product.name}" is ${product.stockQty}.`, 'warning');
        return prev;
      }
      return [
        ...prev,
        {
          productId: product.productId,
          barcode: product.barcode,
          name: product.name,
          unit: product.unit,
          sellPrice: product.sellPrice,
          maxStock: product.stockQty,
          qty: qtyToAdd,
        },
      ];
    });
  };

  const updateCartQty = (productId: string, nextVal: number) => {
    const qty = roundMoney(nextVal);
    setCart((prev) =>
      prev.flatMap((c) => {
        if (c.productId !== productId) return [c];
        if (isNaN(qty) || qty <= 0) return [];
        if (qty > c.maxStock) {
          addToast(`Stock limit reached (${c.maxStock} ${c.unit}).`, 'warning');
          return [{ ...c, qty: c.maxStock }];
        }
        return [{ ...c, qty }];
      })
    );
  };

  const handleBarcodeEnter = (e: React.FormEvent) => {
    e.preventDefault();
    if (!db) return;
    const code = posSearch.trim();
    if (!code) return;
    const match = db.products.find(
      (p) => p.status === 'Active' && p.barcode.toLowerCase() === code.toLowerCase()
    );
    if (match) {
      addToCart(match, 1);
      setPosSearch('');
    } else {
      addToast(`No active product found for barcode "${code}".`, 'warning');
    }
    posSearchRef.current?.focus();
  };

  const handleCompleteSale = () => {
    if (!db || !currentUser) return;
    if (cart.length === 0) {
      addToast('Cart is empty. Add products first.', 'warning');
      return;
    }
    if (posSummary.nonCash > posSummary.total) {
      addToast(
        `Non-cash payments (${formatBDT(posSummary.nonCash)}) cannot exceed bill (${formatBDT(posSummary.total)}).`,
        'danger'
      );
      return;
    }

    const phone = custPhone.trim();
    const cname = custName.trim();
    if (posSummary.due > 0 && (!phone || !cname)) {
      addToast('Customer Name and Phone are required for Due / Credit sales.', 'warning');
      return;
    }

    const lineItems: { prod: ProductRecord; qty: number; lineTotal: number; lineProfit: number }[] = [];
    for (const cItem of cart) {
      const prod = db.products.find((p) => p.productId === cItem.productId);
      if (!prod || prod.status !== 'Active') {
        addToast(`Product "${cItem.name}" is unavailable.`, 'danger');
        return;
      }
      if (prod.stockQty < cItem.qty) {
        addToast(`Insufficient stock for "${prod.name}".`, 'danger');
        return;
      }
      const lineTotal = roundMoney(prod.sellPrice * cItem.qty);
      const lineProfit = roundMoney((prod.sellPrice - prod.costPrice) * cItem.qty);
      lineItems.push({ prod, qty: cItem.qty, lineTotal, lineProfit });
    }

    const now = nowDhaka();
    const today = todayDhaka();
    const currYear = currentYearDhaka();
    const saleSeq = db.sequences.invoiceYear === currYear ? db.sequences.sale : 1;
    const invoiceNo = `INV-${currYear}-${String(saleSeq).padStart(5, '0')}`;

    const recordedPayments: { method: PaymentMethod; amount: number; reference: string }[] = [];
    const cashRefs: string[] = [];
    for (const row of paymentRows) {
      const amt = roundMoney(Number(row.amount || 0));
      if (amt <= 0) continue;
      if (row.method === 'Cash') {
        if (row.reference.trim()) cashRefs.push(row.reference.trim());
      } else {
        recordedPayments.push({ method: row.method, amount: amt, reference: row.reference.trim() });
      }
    }
    if (posSummary.cashKept > 0) {
      recordedPayments.push({
        method: 'Cash',
        amount: posSummary.cashKept,
        reference: cashRefs.join(', '),
      });
    }

    const paymentSummary =
      recordedPayments.length > 0
        ? recordedPayments.map((p) => `${p.method}: ${p.amount}`).join(', ')
        : 'Due (Unpaid)';

    let customers = [...db.customers];
    let nextCustSeq = db.sequences.customer;
    let finalCustId = '';
    let finalCustName = cname || 'Walk-in Customer';
    if (phone) {
      const existingCustIdx = customers.findIndex((c) => c.phone === phone);
      if (existingCustIdx >= 0) {
        const ex = customers[existingCustIdx];
        finalCustId = ex.customerId;
        finalCustName = cname || ex.name;
        customers[existingCustIdx] = {
          ...ex,
          name: finalCustName,
          totalPurchases: roundMoney(ex.totalPurchases + posSummary.total),
          totalPaid: roundMoney(ex.totalPaid + posSummary.paid),
          totalDue: roundMoney(ex.totalDue + posSummary.due),
          updatedAt: now,
        };
      } else {
        finalCustId = formatId('CUS', nextCustSeq, 5);
        nextCustSeq += 1;
        customers.push({
          customerId: finalCustId,
          name: finalCustName,
          phone,
          address: '',
          totalPurchases: posSummary.total,
          totalPaid: posSummary.paid,
          totalDue: posSummary.due,
          status: 'Active',
          createdAt: now,
          updatedAt: now,
        });
      }
    }

    const saleStatus: SaleRecord['status'] =
      posSummary.due > 0 ? (posSummary.paid > 0 ? 'Partial' : 'Due') : 'Paid';

    const newSale: SaleRecord = {
      invoiceNo,
      saleDate: today,
      saleTimestamp: now,
      cashierId: currentUser.userId,
      cashierName: currentUser.fullName,
      customerId: finalCustId,
      customerName: finalCustName,
      customerPhone: phone,
      subtotal: posSummary.subtotal,
      discountType: (posSummary.discAmt > 0 ? discountType : 'NONE') as DiscountType,
      discountValue: posSummary.discVal,
      discountAmount: posSummary.discAmt,
      totalAmount: posSummary.total,
      paidAmount: posSummary.paid,
      dueAmount: posSummary.due,
      changeAmount: posSummary.change,
      paymentSummary,
      status: saleStatus,
      notes: '',
    };

    let nextSaleItemSeq = db.sequences.saleItem;
    let nextStockSeq = db.sequences.stock;
    let nextPaySeq = db.sequences.payment;

    const newSaleItems = lineItems.map((li) => {
      const itemRowId = formatId('SIT', nextSaleItemSeq++, 7);
      return {
        itemRowId,
        invoiceNo,
        productId: li.prod.productId,
        barcode: li.prod.barcode,
        productName: li.prod.name,
        categoryName: li.prod.categoryName,
        qty: li.qty,
        returnedQty: 0,
        costPrice: li.prod.costPrice,
        unitPrice: li.prod.sellPrice,
        lineTotal: li.lineTotal,
        lineProfit: li.lineProfit,
      };
    });

    const newStockLogs = lineItems.map((li) => {
      const stockLogId = formatId('STK', nextStockSeq++, 6);
      return {
        stockLogId,
        timestamp: now,
        productId: li.prod.productId,
        barcode: li.prod.barcode,
        productName: li.prod.name,
        actionType: 'SALE' as const,
        qtyChange: -li.qty,
        previousStock: li.prod.stockQty,
        newStock: roundMoney(li.prod.stockQty - li.qty),
        referenceId: invoiceNo,
        reason: 'POS Sale',
        userId: currentUser.userId,
        userName: currentUser.fullName,
      };
    });

    const newPayments = recordedPayments.map((rp) => ({
      paymentId: formatId('PAY', nextPaySeq++, 6),
      paymentDate: today,
      paymentTimestamp: now,
      invoiceNo,
      customerId: finalCustId,
      customerName: finalCustName,
      paymentType: 'SALE' as const,
      method: rp.method,
      amount: rp.amount,
      reference: rp.reference,
      receivedById: currentUser.userId,
      receivedByName: currentUser.fullName,
    }));

    const updatedProducts = db.products.map((p) => {
      const hit = lineItems.find((li) => li.prod.productId === p.productId);
      if (!hit) return p;
      return {
        ...p,
        stockQty: roundMoney(p.stockQty - hit.qty),
        updatedAt: now,
      };
    });

    const nextDb = appendAudit(
      {
        ...db,
        sequences: {
          ...db.sequences,
          invoiceYear: currYear,
          sale: saleSeq + 1,
          customer: nextCustSeq,
          saleItem: nextSaleItemSeq,
          stock: nextStockSeq,
          payment: nextPaySeq,
        },
        products: updatedProducts,
        customers,
        sales: [newSale, ...db.sales],
        saleItems: [...db.saleItems, ...newSaleItems],
        stockHistory: [...newStockLogs, ...db.stockHistory],
        payments: [...db.payments, ...newPayments],
      },
      currentUser,
      'CREATE_SALE',
      'POS',
      `${invoiceNo} Total: ${posSummary.total}, Paid: ${posSummary.paid}, Due: ${posSummary.due}`
    );

    commitDb(nextDb);
    setCart([]);
    setCustPhone('');
    setCustName('');
    setDiscountType('BDT');
    setDiscountValue('0');
    setPaymentRows([{ method: 'Cash', amount: '', reference: '' }]);

    setInvoiceModalData({
      sale: newSale,
      items: newSaleItems.map((si) => ({
        productId: si.productId,
        barcode: si.barcode,
        productName: si.productName,
        qty: si.qty,
        unitPrice: si.unitPrice,
        lineTotal: si.lineTotal,
      })),
      payments: recordedPayments,
    });
    addToast(`Sale completed: ${invoiceNo}`, 'success');
  };

  const openInvoiceReprint = (sale: SaleRecord) => {
    if (!db || !currentUser) return;
    if (currentUser.role === 'Cashier' && sale.cashierId !== currentUser.userId) {
      addToast('Access denied: Cashiers can only reprint their own invoices.', 'danger');
      return;
    }
    const items = db.saleItems
      .filter((si) => si.invoiceNo === sale.invoiceNo)
      .map((si) => ({
        productId: si.productId,
        barcode: si.barcode,
        productName: si.productName,
        qty: si.qty,
        unitPrice: si.unitPrice,
        lineTotal: si.lineTotal,
      }));
    const payments = db.payments
      .filter((p) => p.invoiceNo === sale.invoiceNo)
      .map((p) => ({
        method: p.method,
        amount: p.amount,
        reference: p.reference,
      }));
    setInvoiceModalData({ sale, items, payments });
  };

  /* ==========================================================================
   * PRODUCTS, CATEGORIES & STOCK HANDLERS (Admin Only)
   * ======================================================================== */

  const openProductModal = (prod?: ProductRecord) => {
    if (!db) return;
    if (!prod) {
      setEditingProdId('');
      setProdBarcode('');
      setProdName('');
      const firstActiveCat = db.categories.find((c) => c.status === 'Active');
      setProdCategoryId(firstActiveCat ? firstActiveCat.categoryId : '');
      setProdUnit('pcs');
      setProdCostPrice('');
      setProdSellPrice('');
      setProdMinAlert(String(db.settings.lowStockDefault));
      setProdOpeningStock('0');
      setProdStatus('Active');
    } else {
      setEditingProdId(prod.productId);
      setProdBarcode(prod.barcode);
      setProdName(prod.name);
      setProdCategoryId(prod.categoryId);
      setProdUnit(prod.unit);
      setProdCostPrice(String(prod.costPrice));
      setProdSellPrice(String(prod.sellPrice));
      setProdMinAlert(String(prod.minStockAlert));
      setProdOpeningStock('0');
      setProdStatus(prod.status);
    }
    setProductModalOpen(true);
  };

  const handleSaveProduct = (e: React.FormEvent) => {
    e.preventDefault();
    if (!db || !currentUser) return;
    const barcode = prodBarcode.trim();
    const name = prodName.trim();
    const cost = roundMoney(Number(prodCostPrice));
    const sell = roundMoney(Number(prodSellPrice));
    const minAlert = roundMoney(Number(prodMinAlert));
    const openQty = editingProdId ? 0 : roundMoney(Number(prodOpeningStock));

    if (!barcode || !name || !prodCategoryId) {
      addToast('Barcode, Name, and Category are required.', 'danger');
      return;
    }
    if (cost < 0 || sell < 0 || minAlert < 0 || openQty < 0) {
      addToast('Prices and stock values cannot be negative.', 'danger');
      return;
    }
    const duplicate = db.products.find(
      (p) => p.barcode.toLowerCase() === barcode.toLowerCase() && p.productId !== editingProdId
    );
    if (duplicate) {
      addToast(`Barcode "${barcode}" is already used by "${duplicate.name}".`, 'danger');
      return;
    }
    const cat = db.categories.find((c) => c.categoryId === prodCategoryId);
    if (!cat) {
      addToast('Select a valid category.', 'danger');
      return;
    }

    const now = nowDhaka();
    if (!editingProdId) {
      const newId = formatId('PRD', db.sequences.product, 5);
      const newProd: ProductRecord = {
        productId: newId,
        barcode,
        name,
        categoryId: cat.categoryId,
        categoryName: cat.name,
        unit: prodUnit,
        costPrice: cost,
        sellPrice: sell,
        stockQty: openQty,
        minStockAlert: minAlert,
        status: prodStatus,
        createdAt: now,
        updatedAt: now,
      };
      let nextStockSeq = db.sequences.stock;
      const stockLogs = [...db.stockHistory];
      if (openQty > 0) {
        stockLogs.unshift({
          stockLogId: formatId('STK', nextStockSeq++, 6),
          timestamp: now,
          productId: newId,
          barcode,
          productName: name,
          actionType: 'OPENING_STOCK',
          qtyChange: openQty,
          previousStock: 0,
          newStock: openQty,
          referenceId: newId,
          reason: 'Initial opening stock',
          userId: currentUser.userId,
          userName: currentUser.fullName,
        });
      }
      const nextDb = appendAudit(
        {
          ...db,
          sequences: { ...db.sequences, product: db.sequences.product + 1, stock: nextStockSeq },
          products: [...db.products, newProd],
          stockHistory: stockLogs,
        },
        currentUser,
        'CREATE_PRODUCT',
        'Products',
        `Added ${newId} - ${name}`
      );
      commitDb(nextDb);
      addToast('Product added successfully.', 'success');
    } else {
      const updatedProducts = db.products.map((p) =>
        p.productId === editingProdId
          ? {
              ...p,
              barcode,
              name,
              categoryId: cat.categoryId,
              categoryName: cat.name,
              unit: prodUnit,
              costPrice: cost,
              sellPrice: sell,
              minStockAlert: minAlert,
              status: prodStatus,
              updatedAt: now,
            }
          : p
      );
      const nextDb = appendAudit(
        { ...db, products: updatedProducts },
        currentUser,
        'UPDATE_PRODUCT',
        'Products',
        `Updated ${editingProdId} - ${name}`
      );
      commitDb(nextDb);
      addToast('Product updated successfully.', 'success');
    }
    setProductModalOpen(false);
  };

  const handleToggleProductStatus = (prod: ProductRecord) => {
    if (!db || !currentUser) return;
    const nextStatus: RecordStatus = prod.status === 'Active' ? 'Inactive' : 'Active';
    const nextProducts = db.products.map((p) =>
      p.productId === prod.productId ? { ...p, status: nextStatus, updatedAt: nowDhaka() } : p
    );
    const nextDb = appendAudit(
      { ...db, products: nextProducts },
      currentUser,
      'TOGGLE_PRODUCT_STATUS',
      'Products',
      `${prod.productId} set to ${nextStatus}`
    );
    commitDb(nextDb);
    addToast(`Product marked as ${nextStatus}.`, 'success');
  };

  const handleAdjustStock = (e: React.FormEvent) => {
    e.preventDefault();
    if (!db || !currentUser || !stockModalProd) return;
    const qty = roundMoney(Number(stockQty));
    const reason = stockReason.trim();
    if (isNaN(qty) || qty <= 0) {
      addToast('Quantity must be greater than 0.', 'danger');
      return;
    }
    if (stockAction === 'STOCK_OUT' && !reason) {
      addToast('Reason is required for Stock Out.', 'danger');
      return;
    }

    const change = stockAction === 'STOCK_IN' ? qty : -qty;
    const newStock = roundMoney(stockModalProd.stockQty + change);
    if (newStock < 0) {
      addToast(`Insufficient stock! Available: ${stockModalProd.stockQty} ${stockModalProd.unit}.`, 'danger');
      return;
    }

    const now = nowDhaka();
    const stkId = formatId('STK', db.sequences.stock, 6);
    const nextProducts = db.products.map((p) =>
      p.productId === stockModalProd.productId ? { ...p, stockQty: newStock, updatedAt: now } : p
    );
    const nextDb = appendAudit(
      {
        ...db,
        sequences: { ...db.sequences, stock: db.sequences.stock + 1 },
        products: nextProducts,
        stockHistory: [
          {
            stockLogId: stkId,
            timestamp: now,
            productId: stockModalProd.productId,
            barcode: stockModalProd.barcode,
            productName: stockModalProd.name,
            actionType: stockAction,
            qtyChange: change,
            previousStock: stockModalProd.stockQty,
            newStock,
            referenceId: '',
            reason: reason || 'Manual restock',
            userId: currentUser.userId,
            userName: currentUser.fullName,
          },
          ...db.stockHistory,
        ],
      },
      currentUser,
      stockAction,
      'Stock',
      `${stockModalProd.productId}: ${stockModalProd.stockQty} -> ${newStock}`
    );
    commitDb(nextDb);
    setStockModalProd(null);
    setStockQty('');
    setStockReason('');
    addToast('Stock updated successfully.', 'success');
  };

  const handleSaveCategory = (e: React.FormEvent) => {
    e.preventDefault();
    if (!db || !currentUser) return;
    const name = catName.trim();
    if (!name) {
      addToast('Category name is required.', 'danger');
      return;
    }
    const dup = db.categories.find(
      (c) => c.name.toLowerCase() === name.toLowerCase() && c.categoryId !== editingCatId
    );
    if (dup) {
      addToast(`Category "${name}" already exists.`, 'danger');
      return;
    }

    const now = nowDhaka();
    if (!editingCatId) {
      const newId = formatId('CAT', db.sequences.category, 3);
      const newCat: CategoryRecord = {
        categoryId: newId,
        name,
        description: catDesc.trim(),
        status: 'Active',
        createdAt: now,
      };
      const nextDb = appendAudit(
        {
          ...db,
          sequences: { ...db.sequences, category: db.sequences.category + 1 },
          categories: [...db.categories, newCat],
        },
        currentUser,
        'CREATE_CATEGORY',
        'Categories',
        `Added ${newId} - ${name}`
      );
      commitDb(nextDb);
      addToast('Category added.', 'success');
    } else {
      const nextCats = db.categories.map((c) =>
        c.categoryId === editingCatId ? { ...c, name, description: catDesc.trim(), status: catStatus } : c
      );
      const nextProds = db.products.map((p) =>
        p.categoryId === editingCatId ? { ...p, categoryName: name } : p
      );
      const nextDb = appendAudit(
        { ...db, categories: nextCats, products: nextProds },
        currentUser,
        'UPDATE_CATEGORY',
        'Categories',
        `Updated ${editingCatId} - ${name}`
      );
      commitDb(nextDb);
      addToast('Category updated.', 'success');
    }
    setCatModalOpen(false);
  };

  /* ==========================================================================
   * USERS & SETTINGS HANDLERS (Admin Only)
   * ======================================================================== */

  const openUserModal = (u?: SafeUser) => {
    if (!u) {
      setEditingUserId('');
      setUserFormUsername('');
      setUserFormFullName('');
      setUserFormRole('Cashier');
      setUserFormStatus('Active');
      setUserFormPassword('');
    } else {
      setEditingUserId(u.userId);
      setUserFormUsername(u.username);
      setUserFormFullName(u.fullName);
      setUserFormRole(u.role);
      setUserFormStatus(u.status);
      setUserFormPassword('');
    }
    setUserModalOpen(true);
  };

  const handleSaveUser = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!db || !currentUser) return;
    const fullName = userFormFullName.trim();
    if (!fullName) {
      addToast('Full name is required.', 'danger');
      return;
    }

    if (!editingUserId) {
      const username = userFormUsername.trim().toLowerCase();
      if (!/^[a-z0-9_.-]{3,30}$/.test(username)) {
        addToast('Username must be 3-30 valid characters.', 'danger');
        return;
      }
      if (db.users.some((u) => u.username.toLowerCase() === username)) {
        addToast('Username already exists.', 'danger');
        return;
      }
      if (userFormPassword.length < 6) {
        addToast('Password must be at least 6 characters.', 'danger');
        return;
      }
      const userId = formatId('USR', db.sequences.user, 4);
      const salt = generateSalt();
      const hash = await hashPassword(userFormPassword, salt);
      const nextDb = appendAudit(
        {
          ...db,
          sequences: { ...db.sequences, user: db.sequences.user + 1 },
          users: [
            ...db.users,
            {
              userId,
              username,
              fullName,
              role: userFormRole,
              salt,
              passwordHash: hash,
              status: 'Active',
              lastLogin: '',
              createdAt: nowDhaka(),
            },
          ],
        },
        currentUser,
        'CREATE_USER',
        'Users',
        `Created ${username} (${userFormRole})`
      );
      commitDb(nextDb);
      addToast('User created.', 'success');
    } else {
      const activeAdmins = db.users.filter((u) => u.role === 'Admin' && u.status === 'Active').length;
      const target = db.users.find((u) => u.userId === editingUserId);
      if (!target) return;
      const wasActiveAdmin = target.role === 'Admin' && target.status === 'Active';
      const willBeActiveAdmin = userFormRole === 'Admin' && userFormStatus === 'Active';
      if (wasActiveAdmin && !willBeActiveAdmin && activeAdmins <= 1) {
        addToast('Cannot deactivate or demote the last active Admin.', 'danger');
        return;
      }
      if (userFormPassword && userFormPassword.length < 6) {
        addToast('Reset password must be at least 6 characters.', 'danger');
        return;
      }

      let nextSalt = target.salt;
      let nextHash = target.passwordHash;
      if (userFormPassword) {
        nextSalt = generateSalt();
        nextHash = await hashPassword(userFormPassword, nextSalt);
      }

      const nextUsers = db.users.map((u) =>
        u.userId === editingUserId
          ? { ...u, fullName, role: userFormRole, status: userFormStatus, salt: nextSalt, passwordHash: nextHash }
          : u
      );
      const nextDb = appendAudit(
        { ...db, users: nextUsers },
        currentUser,
        'UPDATE_USER',
        'Users',
        `Updated ${target.username} (${userFormRole}, ${userFormStatus})`
      );
      commitDb(nextDb);
      addToast('User updated.', 'success');
    }
    setUserModalOpen(false);
  };

  const handleSaveSettings = (e: React.FormEvent) => {
    e.preventDefault();
    if (!db || !currentUser) return;
    const lowStockNum = Math.max(0, Math.floor(Number(setLowStock || 0)));
    const nextDb = appendAudit(
      {
        ...db,
        settings: {
          ...db.settings,
          shopName: setShopName.trim() || db.settings.shopName,
          shopAddress: setShopAddress.trim(),
          shopPhone: setShopPhone.trim(),
          lowStockDefault: lowStockNum,
          receiptFooter: setReceiptFooter.trim(),
        },
      },
      currentUser,
      'UPDATE_SETTINGS',
      'Settings',
      'Updated shop settings'
    );
    commitDb(nextDb);
    addToast('Settings saved.', 'success');
  };

  /* ==========================================================================
   * DERIVED VIEW LISTS
   * ======================================================================== */

  const allowedNav = useMemo(() => {
    if (!currentUser) return [];
    return NAV_ITEMS.filter((item) => item.roles.includes(currentUser.role));
  }, [currentUser]);

  const activePosProducts = useMemo(() => {
    if (!db) return [];
    const q = posSearch.trim().toLowerCase();
    return db.products.filter((p) => {
      if (p.status !== 'Active') return false;
      if (posCatFilter && p.categoryId !== posCatFilter) return false;
      if (q) {
        const hay = `${p.name} ${p.barcode} ${p.productId}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [db, posSearch, posCatFilter]);

  const filteredAdminProducts = useMemo(() => {
    if (!db) return [];
    const q = prodSearch.trim().toLowerCase();
    return db.products.filter((p) => {
      if (prodCatFilter && p.categoryId !== prodCatFilter) return false;
      if (prodStatusFilter === 'Active' && p.status !== 'Active') return false;
      if (prodStatusFilter === 'Inactive' && p.status !== 'Inactive') return false;
      if (prodStatusFilter === 'LOW' && !(p.status === 'Active' && p.stockQty > 0 && p.stockQty <= p.minStockAlert))
        return false;
      if (prodStatusFilter === 'OUT' && !(p.status === 'Active' && p.stockQty <= 0)) return false;
      if (q && !`${p.name} ${p.barcode} ${p.productId}`.toLowerCase().includes(q)) return false;
      return true;
    });
  }, [db, prodSearch, prodCatFilter, prodStatusFilter]);

  const productKpis = useMemo(() => {
    if (!db) return { total: 0, active: 0, low: 0, out: 0 };
    let active = 0;
    let low = 0;
    let out = 0;
    for (const p of db.products) {
      if (p.status === 'Active') {
        active++;
        if (p.stockQty <= 0) out++;
        else if (p.stockQty <= p.minStockAlert) low++;
      }
    }
    return { total: db.products.length, active, low, out };
  }, [db]);

  const filteredInvoices = useMemo(() => {
    if (!db || !currentUser) return [];
    const q = invSearch.trim().toLowerCase();
    return db.sales.filter((s) => {
      if (currentUser.role === 'Cashier' && s.cashierId !== currentUser.userId) return false;
      if (invDate && s.saleDate !== invDate) return false;
      if (q && !`${s.invoiceNo} ${s.customerName} ${s.customerPhone} ${s.cashierName}`.toLowerCase().includes(q))
        return false;
      return true;
    });
  }, [db, currentUser, invSearch, invDate]);

  const mySalesList = useMemo(() => {
    if (!db || !currentUser) return [];
    return db.sales.filter((s) => {
      if (s.cashierId !== currentUser.userId) return false;
      if (mySalesDate && s.saleDate !== mySalesDate) return false;
      return true;
    });
  }, [db, currentUser, mySalesDate]);

  const filteredStockHistory = useMemo(() => {
    if (!db) return [];
    return db.stockHistory.filter((h) => {
      if (histProdFilter && h.productId !== histProdFilter) return false;
      if (histActionFilter && h.actionType !== histActionFilter) return false;
      return true;
    });
  }, [db, histProdFilter, histActionFilter]);

  if (!db) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-slate-50 text-slate-600 text-sm">
        Loading Retail POS...
      </div>
    );
  }

  const activeNavObj = NAV_ITEMS.find((n) => n.id === activeNav);

  return (
    <>
      {/* Hidden 80mm Print Root */}
      <div id="print-receipt-root">
        {invoiceModalData && <ThermalReceiptView shop={db.settings} bundle={invoiceModalData} />}
      </div>

      <div id="app-root">
        {/* Toast Stack */}
        <div className="fixed top-4 right-4 z-50 flex flex-col gap-2 max-w-sm">
          {toasts.map((t) => (
            <div
              key={t.id}
              className={`px-4 py-2.5 rounded-lg text-sm font-medium shadow-md border flex items-center justify-between gap-3 ${
                t.tone === 'success'
                  ? 'bg-emerald-700 text-white border-emerald-800'
                  : t.tone === 'warning'
                  ? 'bg-amber-100 text-amber-900 border-amber-300'
                  : 'bg-red-600 text-white border-red-700'
              }`}
            >
              <span>{t.text}</span>
              <button
                type="button"
                onClick={() => setToasts((prev) => prev.filter((x) => x.id !== t.id))}
                className="opacity-80 hover:opacity-100"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
          ))}
        </div>

        {/* LOGIN VIEW */}
        {!currentUser ? (
          <div className="min-h-screen flex items-center justify-center bg-slate-900 px-4 py-8">
            <div className="w-full max-w-md bg-white rounded-xl border border-slate-200 p-8 shadow-sm">
              <div className="flex flex-col items-center text-center mb-6">
                <div className="w-12 h-12 rounded-xl bg-emerald-50 text-emerald-700 flex items-center justify-center mb-3 border border-emerald-200">
                  <Store className="w-6 h-6" />
                </div>
                <h1 className="text-xl font-bold text-slate-900">{db.settings.shopName}</h1>
                <p className="text-sm text-slate-500 mt-1">Sign in to manage retail billing & inventory</p>
              </div>

              {loginError && (
                <div className="mb-4 px-3 py-2 rounded-lg bg-red-50 border border-red-200 text-red-700 text-sm">
                  {loginError}
                </div>
              )}

              <form onSubmit={handleLogin} className="space-y-4">
                <div>
                  <label htmlFor="login-username" className="block text-xs font-medium text-slate-700 mb-1">
                    Username
                  </label>
                  <input
                    id="login-username"
                    type="text"
                    value={loginUsername}
                    onChange={(e) => setLoginUsername(e.target.value)}
                    placeholder="Enter username"
                    className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-600"
                    required
                    autoFocus
                  />
                </div>

                <div>
                  <label htmlFor="login-password" className="block text-xs font-medium text-slate-700 mb-1">
                    Password
                  </label>
                  <div className="relative">
                    <input
                      id="login-password"
                      type={showLoginPass ? 'text' : 'password'}
                      value={loginPassword}
                      onChange={(e) => setLoginPassword(e.target.value)}
                      placeholder="Enter password"
                      className="w-full px-3 py-2 pr-10 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-600"
                      required
                    />
                    <button
                      type="button"
                      onClick={() => setShowLoginPass((v) => !v)}
                      className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600"
                      aria-label="Toggle password visibility"
                    >
                      {showLoginPass ? <EyeOff className="w-4 h-4" /> : <Eye className="w-4 h-4" />}
                    </button>
                  </div>
                </div>

                <button
                  type="submit"
                  disabled={loginBusy}
                  className="w-full py-2.5 px-4 bg-emerald-700 hover:bg-emerald-800 disabled:opacity-60 text-white text-sm font-semibold rounded-lg transition-colors"
                >
                  {loginBusy ? 'Signing in...' : 'Sign In'}
                </button>
              </form>

              <div className="mt-6 pt-4 border-t border-slate-100 text-xs text-slate-500 space-y-1">
                <div className="flex justify-between">
                  <span>Admin account:</span>
                  <span className="font-mono text-slate-700">admin / admin123</span>
                </div>
                <div className="flex justify-between">
                  <span>Cashier account:</span>
                  <span className="font-mono text-slate-700">cashier / cashier123</span>
                </div>
              </div>
            </div>
          </div>
        ) : (
          /* MAIN WORKSPACE */
          <div className="min-h-screen flex bg-slate-50">
            {/* Desktop Sidebar */}
            <aside className="hidden lg:flex flex-col w-64 shrink-0 bg-slate-900 text-slate-200 border-r border-slate-800 sticky top-0 h-screen">
              <div className="px-5 py-4 border-b border-slate-800 flex items-center gap-3">
                <div className="w-9 h-9 rounded-lg bg-emerald-600 text-white flex items-center justify-center shrink-0">
                  <Store className="w-5 h-5" />
                </div>
                <div className="min-w-0">
                  <div className="font-bold text-sm text-white truncate">{db.settings.shopName}</div>
                  <div className="text-xs text-slate-400">BDT (৳) · Asia/Dhaka</div>
                </div>
              </div>

              <nav className="flex-1 py-3 overflow-y-auto">
                {allowedNav.map((item) => {
                  const isActive = activeNav === item.id;
                  return (
                    <button
                      key={item.id}
                      type="button"
                      onClick={() => setActiveNav(item.id)}
                      className={`w-full flex items-center gap-3 px-5 py-2.5 text-sm font-medium text-left transition-colors whitespace-nowrap ${
                        isActive
                          ? 'bg-emerald-600/20 text-emerald-300'
                          : 'text-slate-300 hover:bg-slate-800 hover:text-white'
                      }`}
                    >
                      {item.icon}
                      <span>{item.label}</span>
                    </button>
                  );
                })}
              </nav>

              <div className="px-5 py-3 border-t border-slate-800 flex items-center justify-between text-xs text-slate-400">
                <span className="flex items-center gap-1.5">
                  <Clock className="w-3.5 h-3.5" />
                  Dhaka
                </span>
                <span className="font-mono">{dhakaTime}</span>
              </div>
            </aside>

            {/* Mobile Drawer */}
            {mobileMenuOpen && (
              <div className="fixed inset-0 z-40 lg:hidden flex">
                <div className="fixed inset-0 bg-slate-900/60" onClick={() => setMobileMenuOpen(false)} />
                <aside className="relative z-10 w-64 bg-slate-900 text-slate-200 flex flex-col h-full">
                  <div className="px-4 py-4 border-b border-slate-800 flex items-center justify-between">
                    <span className="font-bold text-white truncate">{db.settings.shopName}</span>
                    <button
                      type="button"
                      onClick={() => setMobileMenuOpen(false)}
                      className="text-slate-400 hover:text-white"
                    >
                      <X className="w-5 h-5" />
                    </button>
                  </div>
                  <nav className="flex-1 py-3 overflow-y-auto">
                    {allowedNav.map((item) => (
                      <button
                        key={item.id}
                        type="button"
                        onClick={() => {
                          setActiveNav(item.id);
                          setMobileMenuOpen(false);
                        }}
                        className={`w-full flex items-center gap-3 px-4 py-2.5 text-sm font-medium text-left ${
                          activeNav === item.id
                            ? 'bg-emerald-600/20 text-emerald-300'
                            : 'text-slate-300 hover:bg-slate-800'
                        }`}
                      >
                        {item.icon}
                        <span>{item.label}</span>
                      </button>
                    ))}
                  </nav>
                </aside>
              </div>
            )}

            {/* Main Content Column */}
            <div className="flex-1 flex flex-col min-w-0">
              <header className="bg-white border-b border-slate-200 px-4 lg:px-6 py-3 flex items-center justify-between gap-4 sticky top-0 z-20">
                <div className="flex items-center gap-3 min-w-0">
                  <button
                    type="button"
                    onClick={() => setMobileMenuOpen(true)}
                    className="lg:hidden p-2 rounded-lg border border-slate-200 text-slate-600 hover:bg-slate-50"
                    aria-label="Open navigation"
                  >
                    <Menu className="w-4 h-4" />
                  </button>
                  <div className="flex items-center gap-2 text-sm text-slate-500 min-w-0">
                    <span className="hidden sm:inline truncate">{db.settings.shopName}</span>
                    <span className="hidden sm:inline">/</span>
                    <span className="font-semibold text-slate-900 truncate">
                      {activeNavObj?.label || 'Workspace'}
                    </span>
                  </div>
                </div>

                <div className="flex items-center gap-2.5 shrink-0">
                  <div className="hidden md:flex items-center gap-2 text-xs text-slate-600 mr-1">
                    <span className="font-medium text-slate-900">{currentUser.fullName}</span>
                    <span aria-hidden="true">·</span>
                    <span>{currentUser.role}</span>
                  </div>

                  {currentUser.role === 'Admin' && (
                    <button
                      type="button"
                      onClick={() => {
                        if (!needsGoogleAuth && linkedSheetMeta && hasUnsyncedChanges) {
                          requestPushToGoogleSheet();
                        } else {
                          setActiveNav('sheets');
                        }
                      }}
                      className={`px-3 py-1.5 text-xs font-medium rounded-lg border whitespace-nowrap shrink-0 flex items-center gap-1.5 ${
                        hasUnsyncedChanges && linkedSheetMeta && !needsGoogleAuth
                          ? 'bg-amber-50 text-amber-900 border-amber-300 hover:bg-amber-100'
                          : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-50'
                      }`}
                    >
                      <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700" />
                      <span>
                        {needsGoogleAuth
                          ? 'Connect Google Sheets'
                          : linkedSheetMeta
                          ? hasUnsyncedChanges
                            ? 'Sync Changes'
                            : linkedSheetMeta.title
                          : 'Select Sheet'}
                      </span>
                    </button>
                  )}

                  <button
                    type="button"
                    onClick={() => setChangePassOpen(true)}
                    className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-50 whitespace-nowrap shrink-0 flex items-center gap-1.5"
                  >
                    <KeyRound className="w-3.5 h-3.5" />
                    <span className="hidden md:inline">Password</span>
                  </button>
                  <button
                    type="button"
                    onClick={handleLogout}
                    className="px-3 py-1.5 text-xs font-medium text-red-700 bg-red-50 border border-red-200 rounded-lg hover:bg-red-100 whitespace-nowrap shrink-0 flex items-center gap-1.5"
                  >
                    <LogOut className="w-3.5 h-3.5" />
                    <span>Logout</span>
                  </button>
                </div>
              </header>

              <main className="flex-1 p-4 lg:p-6">
                {/* GOOGLE SHEETS INTEGRATION (Admin Only) */}
                {activeNav === 'sheets' && currentUser.role === 'Admin' && (
                  <div className="space-y-4 max-w-5xl">
                    {needsGoogleAuth ? (
                      <div className="bg-white border border-slate-200 rounded-xl p-8 text-center max-w-xl mx-auto">
                        <div className="w-12 h-12 rounded-xl bg-emerald-50 text-emerald-700 flex items-center justify-center mx-auto mb-4 border border-emerald-200">
                          <FileSpreadsheet className="w-6 h-6" />
                        </div>
                        <h2 className="text-lg font-bold text-slate-900">Connect Google Sheets & Drive</h2>
                        <p className="text-sm text-slate-600 mt-2 mb-6">
                          Sign in with your Google account to create a new 12-tab POS database spreadsheet or browse and
                          sync with an existing Google Sheet in your Drive.
                        </p>
                        <div className="flex justify-center">
                          <GoogleSignInButton onClick={handleGoogleLogin} disabled={isGoogleSigningIn} />
                        </div>
                      </div>
                    ) : (
                      <>
                        {/* Account & Linked Sheet Bar */}
                        <div className="bg-white border border-slate-200 rounded-xl p-4 flex flex-wrap items-center justify-between gap-4">
                          <div>
                            <div className="text-xs text-slate-500">Connected Google Account</div>
                            <div className="text-sm font-semibold text-slate-900 mt-0.5">
                              {googleUser?.displayName || 'Google User'}{' '}
                              {googleUser?.email && (
                                <span className="font-normal text-slate-500">({googleUser.email})</span>
                              )}
                            </div>
                          </div>
                          <div className="flex items-center gap-2">
                            {lastSyncedAt && (
                              <span className="text-xs text-slate-500 font-mono mr-2">
                                Last synced: {lastSyncedAt}
                              </span>
                            )}
                            <button
                              type="button"
                              onClick={handleGoogleLogout}
                              className="px-3 py-1.5 text-xs font-medium text-red-700 bg-red-50 border border-red-200 rounded-lg hover:bg-red-100"
                            >
                              Disconnect Google
                            </button>
                          </div>
                        </div>

                        {/* Active Linked Spreadsheet Card */}
                        {linkedSheetMeta && (
                          <div className="bg-white border border-slate-200 rounded-xl p-5 space-y-4">
                            <div className="flex flex-wrap items-start justify-between gap-3">
                              <div>
                                <div className="text-xs text-slate-500">Active POS Google Spreadsheet</div>
                                <h3 className="text-base font-bold text-slate-900 flex items-center gap-2 mt-0.5">
                                  <span>{linkedSheetMeta.title}</span>
                                  <a
                                    href={linkedSheetMeta.spreadsheetUrl}
                                    target="_blank"
                                    rel="noopener noreferrer"
                                    className="text-emerald-700 hover:text-emerald-800 inline-flex items-center gap-1 text-xs font-medium"
                                  >
                                    Open <ExternalLink className="w-3.5 h-3.5" />
                                  </a>
                                </h3>
                                <div className="text-xs font-mono text-slate-500 mt-1">
                                  ID: {linkedSheetMeta.spreadsheetId}
                                </div>
                              </div>

                              <div className="flex flex-wrap gap-2">
                                <button
                                  type="button"
                                  onClick={requestInitializeMissingTabs}
                                  disabled={sheetsBusy}
                                  className="px-3 py-1.5 text-xs font-medium border border-slate-300 rounded-lg hover:bg-slate-50 flex items-center gap-1.5"
                                >
                                  <Plus className="w-3.5 h-3.5" />
                                  Setup Missing Tabs
                                </button>
                                <button
                                  type="button"
                                  onClick={requestPullFromGoogleSheet}
                                  disabled={sheetsBusy}
                                  className="px-3 py-1.5 text-xs font-medium border border-slate-300 rounded-lg hover:bg-slate-50 flex items-center gap-1.5"
                                >
                                  <Download className="w-3.5 h-3.5" />
                                  Load from Sheet
                                </button>
                                <button
                                  type="button"
                                  onClick={requestPushToGoogleSheet}
                                  disabled={sheetsBusy}
                                  className="px-3.5 py-1.5 text-xs font-semibold bg-emerald-700 hover:bg-emerald-800 text-white rounded-lg flex items-center gap-1.5"
                                >
                                  <CloudUpload className="w-3.5 h-3.5" />
                                  Sync Local Data to Sheet
                                </button>
                              </div>
                            </div>

                            {/* Schema Status Grid */}
                            <div className="pt-3 border-t border-slate-100">
                              <div className="text-xs font-medium text-slate-600 mb-2">
                                POS Worksheet Tabs ({linkedSheetMeta.tabs.length} detected in file)
                              </div>
                              <div className="grid grid-cols-2 sm:grid-cols-4 md:grid-cols-6 gap-2">
                                {Object.keys(POS_SHEET_SCHEMAS).map((tabName) => {
                                  const found = linkedSheetMeta.tabs.some((t) => t.title === tabName);
                                  return (
                                    <div
                                      key={tabName}
                                      className={`px-2.5 py-1.5 rounded-lg border text-xs flex items-center justify-between ${
                                        found
                                          ? 'bg-emerald-50/70 border-emerald-200 text-emerald-900'
                                          : 'bg-amber-50/70 border-amber-200 text-amber-900'
                                      }`}
                                    >
                                      <span className="truncate font-medium">{tabName}</span>
                                      <span className="text-[11px] ml-1">{found ? 'Ready' : 'Missing'}</span>
                                    </div>
                                  );
                                })}
                              </div>
                            </div>
                          </div>
                        )}

                        {/* Create New OR Connect Existing */}
                        <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
                          {/* Create New Spreadsheet */}
                          <div className="bg-white border border-slate-200 rounded-xl p-5 space-y-3">
                            <h3 className="text-sm font-bold text-slate-900">Create New POS Google Sheet</h3>
                            <p className="text-xs text-slate-500">
                              Automatically creates a new spreadsheet in your Google Drive with all 12 POS tabs and
                              populates your current data.
                            </p>
                            <div className="flex gap-2">
                              <input
                                type="text"
                                value={newSheetTitle}
                                onChange={(e) => setNewSheetTitle(e.target.value)}
                                placeholder="Spreadsheet title"
                                className="flex-1 px-3 py-2 text-sm border border-slate-300 rounded-lg"
                              />
                              <button
                                type="button"
                                onClick={requestCreatePosSpreadsheet}
                                className="px-4 py-2 text-xs font-semibold bg-emerald-700 hover:bg-emerald-800 text-white rounded-lg whitespace-nowrap"
                              >
                                Create Sheet
                              </button>
                            </div>
                          </div>

                          {/* Connect by URL / ID */}
                          <div className="bg-white border border-slate-200 rounded-xl p-5 space-y-3">
                            <h3 className="text-sm font-bold text-slate-900">Connect by Spreadsheet URL or ID</h3>
                            <p className="text-xs text-slate-500">
                              Paste a Google Sheets link or ID if you already created a sheet.
                            </p>
                            <div className="flex gap-2">
                              <input
                                type="text"
                                value={manualSheetInput}
                                onChange={(e) => setManualSheetInput(e.target.value)}
                                placeholder="https://docs.google.com/spreadsheets/d/..."
                                className="flex-1 px-3 py-2 text-sm font-mono border border-slate-300 rounded-lg"
                              />
                              <button
                                type="button"
                                disabled={sheetsBusy}
                                onClick={() => handleConnectSpreadsheet(manualSheetInput)}
                                className="px-4 py-2 text-xs font-semibold border border-slate-300 hover:bg-slate-50 rounded-lg whitespace-nowrap"
                              >
                                {sheetsBusy ? 'Connecting...' : 'Connect'}
                              </button>
                            </div>
                          </div>
                        </div>

                        {/* Browse Google Drive Spreadsheets */}
                        <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
                          <div className="px-4 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
                            <h3 className="text-sm font-bold text-slate-900 flex items-center gap-2">
                              <FolderOpen className="w-4 h-4 text-emerald-700" />
                              Your Google Drive Spreadsheets
                            </h3>
                            <form onSubmit={handleSearchDriveFiles} className="flex gap-2">
                              <input
                                type="text"
                                value={driveSearch}
                                onChange={(e) => setDriveSearch(e.target.value)}
                                placeholder="Search spreadsheets..."
                                className="px-3 py-1.5 text-xs border border-slate-300 rounded-lg"
                              />
                              <button
                                type="submit"
                                disabled={driveLoading}
                                className="px-3 py-1.5 text-xs font-medium border border-slate-300 rounded-lg hover:bg-slate-50 flex items-center gap-1"
                              >
                                <RefreshCw className={`w-3.5 h-3.5 ${driveLoading ? 'animate-spin' : ''}`} />
                                Refresh
                              </button>
                            </form>
                          </div>

                          <div className="overflow-x-auto">
                            <table className="w-full text-xs">
                              <thead className="bg-slate-50 text-slate-600 border-b border-slate-200">
                                <tr>
                                  <th className="text-left px-4 py-2.5 font-medium">Spreadsheet Name</th>
                                  <th className="text-left px-4 py-2.5 font-medium">Last Modified</th>
                                  <th className="text-right px-4 py-2.5 font-medium">Actions</th>
                                </tr>
                              </thead>
                              <tbody className="divide-y divide-slate-100">
                                {driveLoading ? (
                                  <tr>
                                    <td colSpan={3} className="text-center py-6 text-slate-500">
                                      Loading spreadsheets from Google Drive...
                                    </td>
                                  </tr>
                                ) : driveFiles.length === 0 ? (
                                  <tr>
                                    <td colSpan={3} className="text-center py-6 text-slate-500">
                                      No spreadsheets found. Click Refresh or Create a new POS Google Sheet above.
                                    </td>
                                  </tr>
                                ) : (
                                  driveFiles.map((f) => {
                                    const isLinked = f.id === linkedSheetId;
                                    return (
                                      <tr key={f.id} className="hover:bg-slate-50">
                                        <td className="px-4 py-2.5 font-medium text-slate-900">
                                          <div>{f.name}</div>
                                          <div className="font-mono text-[11px] text-slate-400">{f.id}</div>
                                        </td>
                                        <td className="px-4 py-2.5 font-mono text-slate-500">
                                          {f.modifiedTime ? new Date(f.modifiedTime).toLocaleString() : '-'}
                                        </td>
                                        <td className="px-4 py-2.5 text-right whitespace-nowrap space-x-2">
                                          {f.webViewLink && (
                                            <a
                                              href={f.webViewLink}
                                              target="_blank"
                                              rel="noopener noreferrer"
                                              className="px-2.5 py-1 text-xs border border-slate-200 rounded hover:bg-slate-100 inline-flex items-center gap-1 text-slate-700"
                                            >
                                              Open <ExternalLink className="w-3 h-3" />
                                            </a>
                                          )}
                                          <button
                                            type="button"
                                            disabled={sheetsBusy}
                                            onClick={() => handleConnectSpreadsheet(f.id)}
                                            className={`px-3 py-1 text-xs font-semibold rounded ${
                                              isLinked
                                                ? 'bg-emerald-50 text-emerald-700 border border-emerald-200'
                                                : 'bg-slate-900 text-white hover:bg-slate-800'
                                            }`}
                                          >
                                            {isLinked ? 'Connected' : 'Select'}
                                          </button>
                                        </td>
                                      </tr>
                                    );
                                  })
                                )}
                              </tbody>
                            </table>
                          </div>
                        </div>
                      </>
                    )}
                  </div>
                )}

                {/* POS BILLING VIEW */}
                {activeNav === 'pos' && (
                  <div>
                    <div className="flex flex-wrap items-center justify-between gap-3 mb-4">
                      <div className="inline-flex p-1 bg-slate-200/70 rounded-lg">
                        <button
                          type="button"
                          onClick={() => setPosTab('billing')}
                          className={`px-3 py-1.5 text-xs font-semibold rounded-md transition-colors whitespace-nowrap ${
                            posTab === 'billing' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
                          }`}
                        >
                          Billing Terminal
                        </button>
                        <button
                          type="button"
                          onClick={() => setPosTab('invoices')}
                          className={`px-3 py-1.5 text-xs font-semibold rounded-md transition-colors whitespace-nowrap ${
                            posTab === 'invoices' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
                          }`}
                        >
                          Invoices & Reprint
                        </button>
                      </div>
                      <span className="text-xs text-slate-500">
                        Scan barcode and press Enter to add item directly
                      </span>
                    </div>

                    {posTab === 'billing' ? (
                      <div className="grid grid-cols-1 lg:grid-cols-12 gap-4 items-start">
                        {/* Left: Catalog & Barcode */}
                        <div className="lg:col-span-7 space-y-3">
                          <div className="bg-white border border-slate-200 rounded-xl p-3 space-y-2.5">
                            <form onSubmit={handleBarcodeEnter} className="flex gap-2">
                              <div className="relative flex-1">
                                <Barcode className="w-4 h-4 text-emerald-700 absolute left-3 top-1/2 -translate-y-1/2" />
                                <input
                                  ref={posSearchRef}
                                  type="text"
                                  value={posSearch}
                                  onChange={(e) => setPosSearch(e.target.value)}
                                  placeholder="Scan barcode & press Enter, or search product name..."
                                  className="w-full pl-9 pr-8 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-600"
                                  autoFocus
                                />
                                {posSearch && (
                                  <button
                                    type="button"
                                    onClick={() => setPosSearch('')}
                                    className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600"
                                  >
                                    <X className="w-4 h-4" />
                                  </button>
                                )}
                              </div>
                            </form>

                            <div className="flex flex-wrap gap-1.5">
                              <button
                                type="button"
                                onClick={() => setPosCatFilter('')}
                                className={`px-2.5 py-1 text-xs font-medium rounded-md border ${
                                  posCatFilter === ''
                                    ? 'bg-emerald-700 text-white border-emerald-700'
                                    : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-50'
                                }`}
                              >
                                All Categories
                              </button>
                              {db.categories
                                .filter((c) => c.status === 'Active')
                                .map((cat) => (
                                  <button
                                    key={cat.categoryId}
                                    type="button"
                                    onClick={() => setPosCatFilter(cat.categoryId)}
                                    className={`px-2.5 py-1 text-xs font-medium rounded-md border ${
                                      posCatFilter === cat.categoryId
                                        ? 'bg-emerald-700 text-white border-emerald-700'
                                        : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-50'
                                    }`}
                                  >
                                    {cat.name}
                                  </button>
                                ))}
                            </div>
                          </div>

                          <div className="grid grid-cols-2 sm:grid-cols-3 gap-2.5 max-h-[65vh] overflow-y-auto pr-1">
                            {activePosProducts.length === 0 ? (
                              <div className="col-span-full bg-white border border-slate-200 rounded-xl p-8 text-center text-sm text-slate-500">
                                No matching active products found.
                              </div>
                            ) : (
                              activePosProducts.map((p) => {
                                const isOut = p.stockQty <= 0;
                                const isLow = !isOut && p.stockQty <= p.minStockAlert;
                                return (
                                  <button
                                    key={p.productId}
                                    type="button"
                                    disabled={isOut}
                                    onClick={() => addToCart(p, 1)}
                                    className={`text-left bg-white border rounded-xl p-3 flex flex-col justify-between transition-colors ${
                                      isOut
                                        ? 'border-slate-200 opacity-50 cursor-not-allowed'
                                        : 'border-slate-200 hover:border-emerald-600'
                                    }`}
                                  >
                                    <div>
                                      <div className="flex items-center justify-between text-xs mb-1">
                                        <span className="font-mono text-slate-500">{p.barcode}</span>
                                        <span
                                          className={`font-medium ${
                                            isOut
                                              ? 'text-red-600'
                                              : isLow
                                              ? 'text-amber-700'
                                              : 'text-slate-600'
                                          }`}
                                        >
                                          {p.stockQty} {p.unit}
                                        </span>
                                      </div>
                                      <div className="font-semibold text-sm text-slate-900 line-clamp-2">{p.name}</div>
                                    </div>
                                    <div className="mt-2 pt-2 border-t border-slate-100 font-mono font-bold text-sm text-emerald-700">
                                      {formatBDT(p.sellPrice)}
                                    </div>
                                  </button>
                                );
                              })
                            )}
                          </div>
                        </div>

                        {/* Right: Cart & Split Payment */}
                        <div className="lg:col-span-5 bg-white border border-slate-200 rounded-xl overflow-hidden">
                          <div className="px-4 py-3 border-b border-slate-200 flex items-center justify-between">
                            <span className="font-semibold text-sm text-slate-900 flex items-center gap-2">
                              <ShoppingCart className="w-4 h-4 text-emerald-700" />
                              Current Bill ({cart.length})
                            </span>
                            <button
                              type="button"
                              onClick={() => setCart([])}
                              disabled={cart.length === 0}
                              className="text-xs font-medium text-red-600 hover:text-red-700 disabled:opacity-40"
                            >
                              Clear Cart
                            </button>
                          </div>

                          <div className="p-4 space-y-3">
                            {/* Cart Table */}
                            <div className="border border-slate-200 rounded-lg max-h-60 overflow-y-auto">
                              <table className="w-full text-xs">
                                <thead className="bg-slate-50 text-slate-600 sticky top-0">
                                  <tr>
                                    <th className="text-left px-2.5 py-2 font-medium">Item</th>
                                    <th className="text-center px-2 py-2 font-medium w-28">Qty</th>
                                    <th className="text-right px-2.5 py-2 font-medium">Total</th>
                                    <th className="w-7" />
                                  </tr>
                                </thead>
                                <tbody className="divide-y divide-slate-100">
                                  {cart.length === 0 ? (
                                    <tr>
                                      <td colSpan={4} className="text-center py-6 text-slate-400">
                                        Cart is empty. Scan barcode or select an item.
                                      </td>
                                    </tr>
                                  ) : (
                                    cart.map((c) => (
                                      <tr key={c.productId}>
                                        <td className="px-2.5 py-2">
                                          <div className="font-medium text-slate-900 truncate max-w-[140px]">
                                            {c.name}
                                          </div>
                                          <div className="font-mono text-slate-500">
                                            {formatBDT(c.sellPrice)} / {c.unit}
                                          </div>
                                        </td>
                                        <td className="px-1 py-2">
                                          <div className="flex items-center justify-center border border-slate-300 rounded-md overflow-hidden">
                                            <button
                                              type="button"
                                              onClick={() => updateCartQty(c.productId, c.qty - 1)}
                                              className="px-2 py-1 bg-slate-50 hover:bg-slate-100 text-slate-700"
                                            >
                                              -
                                            </button>
                                            <input
                                              type="number"
                                              step="any"
                                              value={c.qty}
                                              onChange={(e) => updateCartQty(c.productId, Number(e.target.value))}
                                              className="w-11 text-center font-mono py-1 focus:outline-none"
                                            />
                                            <button
                                              type="button"
                                              onClick={() => updateCartQty(c.productId, c.qty + 1)}
                                              className="px-2 py-1 bg-slate-50 hover:bg-slate-100 text-slate-700"
                                            >
                                              +
                                            </button>
                                          </div>
                                        </td>
                                        <td className="px-2.5 py-2 text-right font-mono font-semibold text-slate-900">
                                          {formatBDT(c.qty * c.sellPrice)}
                                        </td>
                                        <td className="pr-2 text-right">
                                          <button
                                            type="button"
                                            onClick={() => updateCartQty(c.productId, 0)}
                                            className="text-slate-400 hover:text-red-600"
                                          >
                                            <X className="w-3.5 h-3.5" />
                                          </button>
                                        </td>
                                      </tr>
                                    ))
                                  )}
                                </tbody>
                              </table>
                            </div>

                            {/* Customer Fields */}
                            <div className="grid grid-cols-2 gap-2">
                              <input
                                type="text"
                                list="preview-cust-phones"
                                value={custPhone}
                                onChange={(e) => {
                                  const val = e.target.value;
                                  setCustPhone(val);
                                  const found = db.customers.find((cu) => cu.phone === val.trim());
                                  if (found) setCustName(found.name);
                                }}
                                placeholder="Customer Phone (017...)"
                                className="px-2.5 py-1.5 text-xs font-mono border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-600"
                              />
                              <datalist id="preview-cust-phones">
                                {db.customers.map((c) => (
                                  <option key={c.customerId} value={c.phone}>
                                    {c.name}
                                  </option>
                                ))}
                              </datalist>
                              <input
                                type="text"
                                value={custName}
                                onChange={(e) => setCustName(e.target.value)}
                                placeholder="Customer Name"
                                className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-600"
                              />
                            </div>

                            {/* Discount */}
                            <div className="grid grid-cols-12 gap-2 items-center">
                              <span className="col-span-4 text-xs font-medium text-slate-600">Discount</span>
                              <select
                                value={discountType}
                                onChange={(e) => setDiscountType(e.target.value as 'BDT' | 'PERCENT')}
                                className="col-span-4 px-2 py-1.5 text-xs border border-slate-300 rounded-lg"
                              >
                                <option value="BDT">৳ (Flat)</option>
                                <option value="PERCENT">% (Pct)</option>
                              </select>
                              <input
                                type="number"
                                min="0"
                                step="0.01"
                                value={discountValue}
                                onChange={(e) => setDiscountValue(e.target.value)}
                                className="col-span-4 px-2.5 py-1.5 text-xs font-mono text-right border border-slate-300 rounded-lg"
                              />
                            </div>

                            {/* Totals Summary */}
                            <div className="bg-slate-50 border border-slate-200 rounded-lg p-3 space-y-1 text-xs">
                              <div className="flex justify-between text-slate-600">
                                <span>Subtotal</span>
                                <span className="font-mono">{formatBDT(posSummary.subtotal)}</span>
                              </div>
                              <div className="flex justify-between text-red-600">
                                <span>Discount</span>
                                <span className="font-mono">-{formatBDT(posSummary.discAmt)}</span>
                              </div>
                              <div className="pt-1.5 border-t border-slate-200 flex justify-between text-base font-bold text-slate-900">
                                <span>Payable</span>
                                <span className="font-mono text-emerald-700">{formatBDT(posSummary.total)}</span>
                              </div>
                            </div>

                            {/* Split Payments */}
                            <div className="space-y-2">
                              <div className="flex items-center justify-between">
                                <span className="text-xs font-semibold text-slate-700">Payment Methods</span>
                                <div className="flex gap-1.5">
                                  <button
                                    type="button"
                                    onClick={() =>
                                      setPaymentRows([
                                        { method: 'Cash', amount: posSummary.total.toFixed(2), reference: '' },
                                      ])
                                    }
                                    className="px-2 py-1 text-xs font-medium text-emerald-700 bg-emerald-50 border border-emerald-200 rounded hover:bg-emerald-100"
                                  >
                                    Exact Cash
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() =>
                                      setPaymentRows((prev) => [
                                        ...prev,
                                        { method: 'bKash', amount: '', reference: '' },
                                      ])
                                    }
                                    className="px-2 py-1 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded hover:bg-slate-50 flex items-center gap-1"
                                  >
                                    <Plus className="w-3 h-3" />
                                    Split
                                  </button>
                                </div>
                              </div>

                              {paymentRows.map((row, idx) => (
                                <div key={idx} className="grid grid-cols-12 gap-1.5 items-center">
                                  <select
                                    value={row.method}
                                    onChange={(e) => {
                                      const val = e.target.value as PaymentMethod;
                                      setPaymentRows((prev) =>
                                        prev.map((r, i) => (i === idx ? { ...r, method: val } : r))
                                      );
                                    }}
                                    className="col-span-4 px-2 py-1.5 text-xs border border-slate-300 rounded-lg"
                                  >
                                    {PAYMENT_METHODS.map((m) => (
                                      <option key={m} value={m}>
                                        {m}
                                      </option>
                                    ))}
                                  </select>
                                  <input
                                    type="number"
                                    min="0"
                                    step="0.01"
                                    placeholder="0.00"
                                    value={row.amount}
                                    onChange={(e) => {
                                      const val = e.target.value;
                                      setPaymentRows((prev) =>
                                        prev.map((r, i) => (i === idx ? { ...r, amount: val } : r))
                                      );
                                    }}
                                    className="col-span-4 px-2 py-1.5 text-xs font-mono text-right border border-slate-300 rounded-lg"
                                  />
                                  <input
                                    type="text"
                                    placeholder={row.method === 'Cash' ? 'Note' : 'TrxID / Ref'}
                                    value={row.reference}
                                    onChange={(e) => {
                                      const val = e.target.value;
                                      setPaymentRows((prev) =>
                                        prev.map((r, i) => (i === idx ? { ...r, reference: val } : r))
                                      );
                                    }}
                                    className={`${
                                      paymentRows.length > 1 ? 'col-span-3' : 'col-span-4'
                                    } px-2 py-1.5 text-xs border border-slate-300 rounded-lg`}
                                  />
                                  {paymentRows.length > 1 && (
                                    <button
                                      type="button"
                                      onClick={() =>
                                        setPaymentRows((prev) => prev.filter((_, i) => i !== idx))
                                      }
                                      className="col-span-1 flex justify-center text-red-600 hover:text-red-700"
                                    >
                                      <Trash2 className="w-3.5 h-3.5" />
                                    </button>
                                  )}
                                </div>
                              ))}
                            </div>

                            {/* Tendered / Change / Due */}
                            <div className="bg-slate-900 text-white rounded-lg p-3 space-y-1 text-xs">
                              <div className="flex justify-between">
                                <span className="text-slate-300">Total Tendered</span>
                                <span className="font-mono">{formatBDT(posSummary.totalTendered)}</span>
                              </div>
                              <div className="flex justify-between text-sky-300">
                                <span>Change Return</span>
                                <span className="font-mono font-semibold">{formatBDT(posSummary.change)}</span>
                              </div>
                              <div className="flex justify-between text-amber-300">
                                <span>Due Amount</span>
                                <span className="font-mono font-semibold">{formatBDT(posSummary.due)}</span>
                              </div>
                            </div>

                            <button
                              type="button"
                              onClick={handleCompleteSale}
                              className="w-full py-2.5 px-4 bg-emerald-700 hover:bg-emerald-800 text-white text-sm font-semibold rounded-lg flex items-center justify-center gap-2 transition-colors"
                            >
                              <CheckCircle2 className="w-4 h-4" />
                              Complete Sale & Print Invoice
                            </button>
                          </div>
                        </div>
                      </div>
                    ) : (
                      /* INVOICES & REPRINT TAB */
                      <div className="space-y-3">
                        <div className="bg-white border border-slate-200 rounded-xl p-3 grid grid-cols-1 sm:grid-cols-12 gap-2">
                          <div className="sm:col-span-6 relative">
                            <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                            <input
                              type="text"
                              value={invSearch}
                              onChange={(e) => setInvSearch(e.target.value)}
                              placeholder="Search invoice no, customer name or phone..."
                              className="w-full pl-9 pr-3 py-1.5 text-sm border border-slate-300 rounded-lg"
                            />
                          </div>
                          <input
                            type="date"
                            value={invDate}
                            onChange={(e) => setInvDate(e.target.value)}
                            className="sm:col-span-4 px-3 py-1.5 text-sm border border-slate-300 rounded-lg"
                          />
                          <button
                            type="button"
                            onClick={() => {
                              setInvSearch('');
                              setInvDate('');
                            }}
                            className="sm:col-span-2 px-3 py-1.5 text-xs font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-lg"
                          >
                            Reset
                          </button>
                        </div>

                        <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
                          <div className="overflow-x-auto">
                            <table className="w-full text-xs">
                              <thead className="bg-slate-50 text-slate-600 border-b border-slate-200">
                                <tr>
                                  <th className="text-left px-3 py-2.5 font-medium">Invoice No</th>
                                  <th className="text-left px-3 py-2.5 font-medium">Date & Time</th>
                                  <th className="text-left px-3 py-2.5 font-medium">Customer</th>
                                  <th className="text-left px-3 py-2.5 font-medium">Cashier</th>
                                  <th className="text-right px-3 py-2.5 font-medium">Total</th>
                                  <th className="text-right px-3 py-2.5 font-medium">Paid</th>
                                  <th className="text-right px-3 py-2.5 font-medium">Due</th>
                                  <th className="text-left px-3 py-2.5 font-medium">Status</th>
                                  <th className="text-right px-3 py-2.5 font-medium">Action</th>
                                </tr>
                              </thead>
                              <tbody className="divide-y divide-slate-100">
                                {filteredInvoices.length === 0 ? (
                                  <tr>
                                    <td colSpan={9} className="text-center py-8 text-slate-400">
                                      No invoices created yet. Complete a sale on the Billing Terminal first.
                                    </td>
                                  </tr>
                                ) : (
                                  filteredInvoices.map((s) => (
                                    <tr key={s.invoiceNo} className="hover:bg-slate-50">
                                      <td className="px-3 py-2.5 font-mono font-semibold text-slate-900">
                                        {s.invoiceNo}
                                      </td>
                                      <td className="px-3 py-2.5 font-mono text-slate-600 whitespace-nowrap">
                                        {s.saleTimestamp}
                                      </td>
                                      <td className="px-3 py-2.5">
                                        {s.customerName}
                                        {s.customerPhone ? ` (${s.customerPhone})` : ''}
                                      </td>
                                      <td className="px-3 py-2.5 text-slate-600">{s.cashierName}</td>
                                      <td className="px-3 py-2.5 text-right font-mono font-semibold">
                                        {formatBDT(s.totalAmount)}
                                      </td>
                                      <td className="px-3 py-2.5 text-right font-mono text-emerald-700">
                                        {formatBDT(s.paidAmount)}
                                      </td>
                                      <td
                                        className={`px-3 py-2.5 text-right font-mono ${
                                          s.dueAmount > 0 ? 'text-red-600 font-semibold' : 'text-slate-500'
                                        }`}
                                      >
                                        {formatBDT(s.dueAmount)}
                                      </td>
                                      <td className="px-3 py-2.5">
                                        <span
                                          className={`font-medium ${
                                            s.status === 'Paid'
                                              ? 'text-emerald-700'
                                              : s.status === 'Partial'
                                              ? 'text-amber-700'
                                              : 'text-red-600'
                                          }`}
                                        >
                                          {s.status}
                                        </span>
                                      </td>
                                      <td className="px-3 py-2.5 text-right">
                                        <button
                                          type="button"
                                          onClick={() => openInvoiceReprint(s)}
                                          className="px-2.5 py-1 text-xs font-medium border border-slate-300 rounded-md hover:bg-slate-100 inline-flex items-center gap-1"
                                        >
                                          <Printer className="w-3.5 h-3.5" />
                                          Reprint
                                        </button>
                                      </td>
                                    </tr>
                                  ))
                                )}
                              </tbody>
                            </table>
                          </div>
                        </div>
                      </div>
                    )}
                  </div>
                )}

                {/* CASHIER MY SALES */}
                {activeNav === 'my-sales' && (
                  <div className="space-y-3">
                    <div className="bg-white border border-slate-200 rounded-xl p-3 flex flex-wrap items-center justify-between gap-2">
                      <div>
                        <h2 className="text-sm font-bold text-slate-900">My Sales History</h2>
                        <p className="text-xs text-slate-500">Showing only invoices created by {currentUser.fullName}</p>
                      </div>
                      <input
                        type="date"
                        value={mySalesDate}
                        onChange={(e) => setMySalesDate(e.target.value)}
                        className="px-3 py-1.5 text-xs border border-slate-300 rounded-lg"
                      />
                    </div>

                    <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
                      <div className="overflow-x-auto">
                        <table className="w-full text-xs">
                          <thead className="bg-slate-50 text-slate-600 border-b border-slate-200">
                            <tr>
                              <th className="text-left px-3 py-2.5 font-medium">Invoice No</th>
                              <th className="text-left px-3 py-2.5 font-medium">Date & Time</th>
                              <th className="text-left px-3 py-2.5 font-medium">Customer</th>
                              <th className="text-left px-3 py-2.5 font-medium">Payment</th>
                              <th className="text-right px-3 py-2.5 font-medium">Total</th>
                              <th className="text-right px-3 py-2.5 font-medium">Paid</th>
                              <th className="text-right px-3 py-2.5 font-medium">Due</th>
                              <th className="text-left px-3 py-2.5 font-medium">Status</th>
                              <th className="text-right px-3 py-2.5 font-medium">Receipt</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-100">
                            {mySalesList.length === 0 ? (
                              <tr>
                                <td colSpan={9} className="text-center py-8 text-slate-400">
                                  No sales recorded under your account yet.
                                </td>
                              </tr>
                            ) : (
                              mySalesList.map((s) => (
                                <tr key={s.invoiceNo} className="hover:bg-slate-50">
                                  <td className="px-3 py-2.5 font-mono font-semibold">{s.invoiceNo}</td>
                                  <td className="px-3 py-2.5 font-mono text-slate-600">{s.saleTimestamp}</td>
                                  <td className="px-3 py-2.5">
                                    {s.customerName}
                                    {s.customerPhone ? ` (${s.customerPhone})` : ''}
                                  </td>
                                  <td className="px-3 py-2.5 text-slate-600">{s.paymentSummary}</td>
                                  <td className="px-3 py-2.5 text-right font-mono font-semibold">
                                    {formatBDT(s.totalAmount)}
                                  </td>
                                  <td className="px-3 py-2.5 text-right font-mono text-emerald-700">
                                    {formatBDT(s.paidAmount)}
                                  </td>
                                  <td className="px-3 py-2.5 text-right font-mono text-red-600">
                                    {formatBDT(s.dueAmount)}
                                  </td>
                                  <td className="px-3 py-2.5 font-medium">{s.status}</td>
                                  <td className="px-3 py-2.5 text-right">
                                    <button
                                      type="button"
                                      onClick={() => openInvoiceReprint(s)}
                                      className="px-2.5 py-1 text-xs font-medium border border-slate-300 rounded-md hover:bg-slate-100 inline-flex items-center gap-1"
                                    >
                                      <Printer className="w-3.5 h-3.5" />
                                      Reprint
                                    </button>
                                  </td>
                                </tr>
                              ))
                            )}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  </div>
                )}

                {/* PRODUCTS & STOCK (Admin Only) */}
                {activeNav === 'products' && currentUser.role === 'Admin' && (
                  <div className="space-y-4">
                    <div className="inline-flex p-1 bg-slate-200/70 rounded-lg">
                      <button
                        type="button"
                        onClick={() => setProdTab('list')}
                        className={`px-3 py-1.5 text-xs font-semibold rounded-md transition-colors ${
                          prodTab === 'list' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        Products
                      </button>
                      <button
                        type="button"
                        onClick={() => setProdTab('categories')}
                        className={`px-3 py-1.5 text-xs font-semibold rounded-md transition-colors ${
                          prodTab === 'categories'
                            ? 'bg-white text-slate-900 shadow-sm'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        Categories
                      </button>
                      <button
                        type="button"
                        onClick={() => setProdTab('history')}
                        className={`px-3 py-1.5 text-xs font-semibold rounded-md transition-colors ${
                          prodTab === 'history' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        Stock History
                      </button>
                    </div>

                    {prodTab === 'list' && (
                      <div className="space-y-3">
                        <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
                          <div className="bg-white border border-slate-200 rounded-xl p-3.5">
                            <div className="text-xs text-slate-500">Total Products</div>
                            <div className="text-xl font-bold font-mono text-slate-900 mt-1">{productKpis.total}</div>
                          </div>
                          <div className="bg-white border border-slate-200 rounded-xl p-3.5">
                            <div className="text-xs text-slate-500">Active Items</div>
                            <div className="text-xl font-bold font-mono text-emerald-700 mt-1">{productKpis.active}</div>
                          </div>
                          <div className="bg-white border border-slate-200 rounded-xl p-3.5">
                            <div className="text-xs text-slate-500">Low Stock</div>
                            <div className="text-xl font-bold font-mono text-amber-700 mt-1">{productKpis.low}</div>
                          </div>
                          <div className="bg-white border border-slate-200 rounded-xl p-3.5">
                            <div className="text-xs text-slate-500">Out of Stock</div>
                            <div className="text-xl font-bold font-mono text-red-600 mt-1">{productKpis.out}</div>
                          </div>
                        </div>

                        <div className="bg-white border border-slate-200 rounded-xl p-3 grid grid-cols-1 md:grid-cols-12 gap-2 items-center">
                          <div className="md:col-span-5 relative">
                            <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                            <input
                              type="text"
                              value={prodSearch}
                              onChange={(e) => setProdSearch(e.target.value)}
                              placeholder="Search product name, barcode, or ID..."
                              className="w-full pl-9 pr-3 py-1.5 text-sm border border-slate-300 rounded-lg"
                            />
                          </div>
                          <select
                            value={prodCatFilter}
                            onChange={(e) => setProdCatFilter(e.target.value)}
                            className="md:col-span-3 px-3 py-1.5 text-sm border border-slate-300 rounded-lg"
                          >
                            <option value="">All Categories</option>
                            {db.categories.map((c) => (
                              <option key={c.categoryId} value={c.categoryId}>
                                {c.name}
                              </option>
                            ))}
                          </select>
                          <select
                            value={prodStatusFilter}
                            onChange={(e) => setProdStatusFilter(e.target.value)}
                            className="md:col-span-2 px-3 py-1.5 text-sm border border-slate-300 rounded-lg"
                          >
                            <option value="ALL">All Status</option>
                            <option value="Active">Active Only</option>
                            <option value="LOW">Low Stock</option>
                            <option value="OUT">Out of Stock</option>
                            <option value="Inactive">Inactive</option>
                          </select>
                          <button
                            type="button"
                            onClick={() => openProductModal()}
                            className="md:col-span-2 px-3 py-1.5 text-xs font-semibold bg-emerald-700 hover:bg-emerald-800 text-white rounded-lg flex items-center justify-center gap-1.5 whitespace-nowrap"
                          >
                            <PackagePlus className="w-4 h-4" />
                            Add Product
                          </button>
                        </div>

                        <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
                          <div className="overflow-x-auto">
                            <table className="w-full text-xs">
                              <thead className="bg-slate-50 text-slate-600 border-b border-slate-200">
                                <tr>
                                  <th className="text-left px-3 py-2.5 font-medium">ID</th>
                                  <th className="text-left px-3 py-2.5 font-medium">Barcode</th>
                                  <th className="text-left px-3 py-2.5 font-medium">Product</th>
                                  <th className="text-left px-3 py-2.5 font-medium">Category</th>
                                  <th className="text-right px-3 py-2.5 font-medium">Cost</th>
                                  <th className="text-right px-3 py-2.5 font-medium">Sell</th>
                                  <th className="text-right px-3 py-2.5 font-medium">Stock</th>
                                  <th className="text-left px-3 py-2.5 font-medium">Status</th>
                                  <th className="text-right px-3 py-2.5 font-medium">Actions</th>
                                </tr>
                              </thead>
                              <tbody className="divide-y divide-slate-100">
                                {filteredAdminProducts.map((p) => (
                                  <tr key={p.productId} className="hover:bg-slate-50">
                                    <td className="px-3 py-2.5 font-mono text-slate-600">{p.productId}</td>
                                    <td className="px-3 py-2.5 font-mono text-slate-900">{p.barcode}</td>
                                    <td className="px-3 py-2.5">
                                      <div className="font-semibold text-slate-900">{p.name}</div>
                                      <div className="text-slate-500">Unit: {p.unit}</div>
                                    </td>
                                    <td className="px-3 py-2.5 text-slate-700">{p.categoryName}</td>
                                    <td className="px-3 py-2.5 text-right font-mono">{formatBDT(p.costPrice)}</td>
                                    <td className="px-3 py-2.5 text-right font-mono font-semibold">
                                      {formatBDT(p.sellPrice)}
                                    </td>
                                    <td className="px-3 py-2.5 text-right font-mono font-semibold">
                                      <span
                                        className={
                                          p.stockQty <= 0
                                            ? 'text-red-600'
                                            : p.stockQty <= p.minStockAlert
                                            ? 'text-amber-700'
                                            : 'text-emerald-700'
                                        }
                                      >
                                        {p.stockQty} {p.unit}
                                        {p.stockQty <= 0 ? ' (Out)' : p.stockQty <= p.minStockAlert ? ' (Low)' : ''}
                                      </span>
                                    </td>
                                    <td className="px-3 py-2.5">
                                      <span
                                        className={`font-medium ${
                                          p.status === 'Active' ? 'text-emerald-700' : 'text-slate-500'
                                        }`}
                                      >
                                        {p.status}
                                      </span>
                                    </td>
                                    <td className="px-3 py-2.5 text-right whitespace-nowrap">
                                      <div className="inline-flex gap-1">
                                        <button
                                          type="button"
                                          onClick={() => {
                                            if (p.status !== 'Active') {
                                              addToast('Activate this product before adjusting stock.', 'warning');
                                              return;
                                            }
                                            setStockAction('STOCK_IN');
                                            setStockQty('');
                                            setStockReason('');
                                            setStockModalProd(p);
                                          }}
                                          title="Stock In/Out"
                                          className="p-1.5 border border-slate-200 rounded hover:bg-emerald-50 text-emerald-700"
                                        >
                                          <Truck className="w-3.5 h-3.5" />
                                        </button>
                                        <button
                                          type="button"
                                          onClick={() => openProductModal(p)}
                                          title="Edit Product"
                                          className="p-1.5 border border-slate-200 rounded hover:bg-slate-100 text-slate-700"
                                        >
                                          <Pencil className="w-3.5 h-3.5" />
                                        </button>
                                        <button
                                          type="button"
                                          onClick={() => handleToggleProductStatus(p)}
                                          title={p.status === 'Active' ? 'Deactivate' : 'Activate'}
                                          className="p-1.5 border border-slate-200 rounded hover:bg-slate-100"
                                        >
                                          {p.status === 'Active' ? (
                                            <Ban className="w-3.5 h-3.5 text-red-600" />
                                          ) : (
                                            <Check className="w-3.5 h-3.5 text-emerald-700" />
                                          )}
                                        </button>
                                        <button
                                          type="button"
                                          onClick={() => {
                                            setHistProdFilter(p.productId);
                                            setHistActionFilter('');
                                            setProdTab('history');
                                          }}
                                          title="Stock History"
                                          className="p-1.5 border border-slate-200 rounded hover:bg-slate-100 text-slate-700"
                                        >
                                          <History className="w-3.5 h-3.5" />
                                        </button>
                                      </div>
                                    </td>
                                  </tr>
                                ))}
                              </tbody>
                            </table>
                          </div>
                        </div>
                      </div>
                    )}

                    {prodTab === 'categories' && (
                      <div className="space-y-3">
                        <div className="flex justify-between items-center">
                          <div>
                            <h2 className="text-sm font-bold text-slate-900">Product Categories</h2>
                            <p className="text-xs text-slate-500">Organize items for faster POS filtering</p>
                          </div>
                          <button
                            type="button"
                            onClick={() => {
                              setEditingCatId('');
                              setCatName('');
                              setCatDesc('');
                              setCatStatus('Active');
                              setCatModalOpen(true);
                            }}
                            className="px-3 py-1.5 text-xs font-semibold bg-emerald-700 hover:bg-emerald-800 text-white rounded-lg flex items-center gap-1.5"
                          >
                            <Tags className="w-3.5 h-3.5" />
                            Add Category
                          </button>
                        </div>

                        <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
                          <table className="w-full text-xs">
                            <thead className="bg-slate-50 text-slate-600 border-b border-slate-200">
                              <tr>
                                <th className="text-left px-3 py-2.5 font-medium">Category ID</th>
                                <th className="text-left px-3 py-2.5 font-medium">Name</th>
                                <th className="text-left px-3 py-2.5 font-medium">Description</th>
                                <th className="text-left px-3 py-2.5 font-medium">Status</th>
                                <th className="text-right px-3 py-2.5 font-medium">Action</th>
                              </tr>
                            </thead>
                            <tbody className="divide-y divide-slate-100">
                              {db.categories.map((c) => (
                                <tr key={c.categoryId} className="hover:bg-slate-50">
                                  <td className="px-3 py-2.5 font-mono text-slate-600">{c.categoryId}</td>
                                  <td className="px-3 py-2.5 font-semibold text-slate-900">{c.name}</td>
                                  <td className="px-3 py-2.5 text-slate-600">{c.description || '-'}</td>
                                  <td className="px-3 py-2.5 font-medium">{c.status}</td>
                                  <td className="px-3 py-2.5 text-right">
                                    <button
                                      type="button"
                                      onClick={() => {
                                        setEditingCatId(c.categoryId);
                                        setCatName(c.name);
                                        setCatDesc(c.description);
                                        setCatStatus(c.status);
                                        setCatModalOpen(true);
                                      }}
                                      className="px-2.5 py-1 border border-slate-300 rounded hover:bg-slate-100 text-xs font-medium"
                                    >
                                      Edit
                                    </button>
                                  </td>
                                </tr>
                              ))}
                            </tbody>
                          </table>
                        </div>
                      </div>
                    )}

                    {prodTab === 'history' && (
                      <div className="space-y-3">
                        <div className="bg-white border border-slate-200 rounded-xl p-3 grid grid-cols-1 sm:grid-cols-2 gap-2">
                          <select
                            value={histProdFilter}
                            onChange={(e) => setHistProdFilter(e.target.value)}
                            className="px-3 py-1.5 text-sm border border-slate-300 rounded-lg"
                          >
                            <option value="">All Products</option>
                            {db.products.map((p) => (
                              <option key={p.productId} value={p.productId}>
                                {p.name} ({p.barcode})
                              </option>
                            ))}
                          </select>
                          <select
                            value={histActionFilter}
                            onChange={(e) => setHistActionFilter(e.target.value)}
                            className="px-3 py-1.5 text-sm border border-slate-300 rounded-lg"
                          >
                            <option value="">All Actions</option>
                            <option value="OPENING_STOCK">Opening Stock</option>
                            <option value="STOCK_IN">Stock In (+)</option>
                            <option value="STOCK_OUT">Stock Out (-)</option>
                            <option value="SALE">Sale (-)</option>
                          </select>
                        </div>

                        <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
                          <div className="overflow-x-auto">
                            <table className="w-full text-xs">
                              <thead className="bg-slate-50 text-slate-600 border-b border-slate-200">
                                <tr>
                                  <th className="text-left px-3 py-2.5 font-medium">Log ID</th>
                                  <th className="text-left px-3 py-2.5 font-medium">Timestamp</th>
                                  <th className="text-left px-3 py-2.5 font-medium">Product</th>
                                  <th className="text-left px-3 py-2.5 font-medium">Action</th>
                                  <th className="text-right px-3 py-2.5 font-medium">Change</th>
                                  <th className="text-right px-3 py-2.5 font-medium">Prev -&gt; New</th>
                                  <th className="text-left px-3 py-2.5 font-medium">Reason / Ref</th>
                                  <th className="text-left px-3 py-2.5 font-medium">User</th>
                                </tr>
                              </thead>
                              <tbody className="divide-y divide-slate-100">
                                {filteredStockHistory.map((h) => (
                                  <tr key={h.stockLogId} className="hover:bg-slate-50">
                                    <td className="px-3 py-2.5 font-mono text-slate-600">{h.stockLogId}</td>
                                    <td className="px-3 py-2.5 font-mono whitespace-nowrap">{h.timestamp}</td>
                                    <td className="px-3 py-2.5 font-medium text-slate-900">{h.productName}</td>
                                    <td className="px-3 py-2.5 font-medium">{h.actionType}</td>
                                    <td
                                      className={`px-3 py-2.5 text-right font-mono font-bold ${
                                        h.qtyChange > 0 ? 'text-emerald-700' : 'text-red-600'
                                      }`}
                                    >
                                      {h.qtyChange > 0 ? `+${h.qtyChange}` : h.qtyChange}
                                    </td>
                                    <td className="px-3 py-2.5 text-right font-mono">
                                      {h.previousStock} -&gt; {h.newStock}
                                    </td>
                                    <td className="px-3 py-2.5 text-slate-600">{h.reason || h.referenceId || '-'}</td>
                                    <td className="px-3 py-2.5 text-slate-600">{h.userName}</td>
                                  </tr>
                                ))}
                              </tbody>
                            </table>
                          </div>
                        </div>
                      </div>
                    )}
                  </div>
                )}

                {/* USERS MANAGEMENT (Admin Only) */}
                {activeNav === 'users' && currentUser.role === 'Admin' && (
                  <div className="space-y-3">
                    <div className="flex justify-between items-center">
                      <div>
                        <h2 className="text-sm font-bold text-slate-900">User Management</h2>
                        <p className="text-xs text-slate-500">Manage Admin and Cashier accounts</p>
                      </div>
                      <button
                        type="button"
                        onClick={() => openUserModal()}
                        className="px-3 py-1.5 text-xs font-semibold bg-emerald-700 hover:bg-emerald-800 text-white rounded-lg flex items-center gap-1.5"
                      >
                        <UserPlus className="w-3.5 h-3.5" />
                        Add User
                      </button>
                    </div>

                    <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
                      <div className="overflow-x-auto">
                        <table className="w-full text-xs">
                          <thead className="bg-slate-50 text-slate-600 border-b border-slate-200">
                            <tr>
                              <th className="text-left px-3 py-2.5 font-medium">User ID</th>
                              <th className="text-left px-3 py-2.5 font-medium">Username</th>
                              <th className="text-left px-3 py-2.5 font-medium">Full Name</th>
                              <th className="text-left px-3 py-2.5 font-medium">Role</th>
                              <th className="text-left px-3 py-2.5 font-medium">Status</th>
                              <th className="text-left px-3 py-2.5 font-medium">Last Login</th>
                              <th className="text-right px-3 py-2.5 font-medium">Action</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-100">
                            {db.users.map((u) => (
                              <tr key={u.userId} className="hover:bg-slate-50">
                                <td className="px-3 py-2.5 font-mono text-slate-600">{u.userId}</td>
                                <td className="px-3 py-2.5 font-semibold text-slate-900">{u.username}</td>
                                <td className="px-3 py-2.5">{u.fullName}</td>
                                <td className="px-3 py-2.5 font-medium">{u.role}</td>
                                <td className="px-3 py-2.5">{u.status}</td>
                                <td className="px-3 py-2.5 font-mono text-slate-500">{u.lastLogin || 'Never'}</td>
                                <td className="px-3 py-2.5 text-right">
                                  <button
                                    type="button"
                                    onClick={() => openUserModal(toSafeUser(u))}
                                    className="px-2.5 py-1 border border-slate-300 rounded hover:bg-slate-100 font-medium"
                                  >
                                    Edit
                                  </button>
                                </td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  </div>
                )}

                {/* SETTINGS & AUDIT LOG (Admin Only) */}
                {activeNav === 'settings' && currentUser.role === 'Admin' && (
                  <div className="grid grid-cols-1 xl:grid-cols-2 gap-4">
                    <div className="bg-white border border-slate-200 rounded-xl p-5">
                      <h2 className="text-sm font-bold text-slate-900 mb-4">Shop & Receipt Settings</h2>
                      <form onSubmit={handleSaveSettings} className="space-y-3">
                        <div>
                          <label className="block text-xs font-medium text-slate-700 mb-1">Shop Name *</label>
                          <input
                            type="text"
                            value={setShopName}
                            onChange={(e) => setSetShopName(e.target.value)}
                            className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg"
                            required
                          />
                        </div>
                        <div>
                          <label className="block text-xs font-medium text-slate-700 mb-1">Shop Address *</label>
                          <textarea
                            rows={2}
                            value={setShopAddress}
                            onChange={(e) => setSetShopAddress(e.target.value)}
                            className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg"
                            required
                          />
                        </div>
                        <div className="grid grid-cols-2 gap-3">
                          <div>
                            <label className="block text-xs font-medium text-slate-700 mb-1">Shop Phone *</label>
                            <input
                              type="text"
                              value={setShopPhone}
                              onChange={(e) => setSetShopPhone(e.target.value)}
                              className="w-full px-3 py-2 text-sm font-mono border border-slate-300 rounded-lg"
                              required
                            />
                          </div>
                          <div>
                            <label className="block text-xs font-medium text-slate-700 mb-1">
                              Default Low Stock Alert *
                            </label>
                            <input
                              type="number"
                              min="0"
                              value={setLowStock}
                              onChange={(e) => setSetLowStock(e.target.value)}
                              className="w-full px-3 py-2 text-sm font-mono border border-slate-300 rounded-lg"
                              required
                            />
                          </div>
                        </div>
                        <div>
                          <label className="block text-xs font-medium text-slate-700 mb-1">Receipt Footer</label>
                          <input
                            type="text"
                            value={setReceiptFooter}
                            onChange={(e) => setSetReceiptFooter(e.target.value)}
                            className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg"
                          />
                        </div>
                        <div className="pt-2 flex justify-end">
                          <button
                            type="submit"
                            className="px-4 py-2 text-sm font-semibold bg-emerald-700 hover:bg-emerald-800 text-white rounded-lg"
                          >
                            Save Settings
                          </button>
                        </div>
                      </form>
                    </div>

                    <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
                      <div className="px-4 py-3 border-b border-slate-200">
                        <h2 className="text-sm font-bold text-slate-900">Recent Audit Log</h2>
                      </div>
                      <div className="max-h-96 overflow-y-auto">
                        <table className="w-full text-xs">
                          <thead className="bg-slate-50 text-slate-600 sticky top-0 border-b border-slate-200">
                            <tr>
                              <th className="text-left px-3 py-2 font-medium">Time</th>
                              <th className="text-left px-3 py-2 font-medium">User</th>
                              <th className="text-left px-3 py-2 font-medium">Action</th>
                              <th className="text-left px-3 py-2 font-medium">Details</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-100">
                            {db.auditLogs.map((l) => (
                              <tr key={l.logId}>
                                <td className="px-3 py-2 font-mono whitespace-nowrap text-slate-500">
                                  {l.timestamp}
                                </td>
                                <td className="px-3 py-2 font-medium">{l.username}</td>
                                <td className="px-3 py-2 font-mono">{l.action}</td>
                                <td className="px-3 py-2 text-slate-600">{l.details}</td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  </div>
                )}

                {/* UPCOMING STAGE SECTIONS (Stages 4-5) */}
                {activeNavObj && activeNavObj.stage >= 4 && (
                  <div className="bg-white border border-slate-200 rounded-xl p-8 text-center max-w-lg mx-auto mt-8">
                    <h2 className="text-lg font-bold text-slate-900">{activeNavObj.label}</h2>
                    <p className="text-sm text-slate-500 mt-2">
                      This module is scheduled for Stage {activeNavObj.stage}. Google Sheets integration, Login, Users,
                      Settings, Products, Stock, POS Billing, Split Payments, and 80mm Receipts are ready.
                    </p>
                  </div>
                )}
              </main>
            </div>
          </div>
        )}

        {/* MANDATORY CONFIRMATION DIALOG FOR GOOGLE SHEETS MUTATIONS */}
        {confirmDialog && (
          <div className="fixed inset-0 z-50 bg-slate-900/60 flex items-center justify-center p-4">
            <div className="bg-white rounded-xl max-w-md w-full border border-slate-200 overflow-hidden shadow-lg">
              <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between">
                <h3 className="font-bold text-sm text-slate-900">{confirmDialog.title}</h3>
                <button
                  type="button"
                  disabled={confirmBusy}
                  onClick={() => setConfirmDialog(null)}
                  className="text-slate-400 hover:text-slate-700"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>
              <div className="p-5 space-y-3">
                <p className="text-sm text-slate-700">{confirmDialog.description}</p>
                {confirmDialog.details.length > 0 && (
                  <ul className="bg-slate-50 border border-slate-200 rounded-lg p-3 space-y-1 text-xs text-slate-600">
                    {confirmDialog.details.map((d, idx) => (
                      <li key={idx}>• {d}</li>
                    ))}
                  </ul>
                )}
              </div>
              <div className="px-5 py-3 border-t border-slate-200 flex justify-end gap-2">
                <button
                  type="button"
                  disabled={confirmBusy}
                  onClick={() => setConfirmDialog(null)}
                  className="px-3.5 py-1.5 text-xs font-medium text-slate-700 border border-slate-300 rounded-lg hover:bg-slate-50"
                >
                  Cancel
                </button>
                <button
                  type="button"
                  disabled={confirmBusy}
                  onClick={handleConfirmDialogProceed}
                  className={`px-4 py-1.5 text-xs font-semibold text-white rounded-lg disabled:opacity-60 ${
                    confirmDialog.destructive
                      ? 'bg-red-600 hover:bg-red-700'
                      : 'bg-emerald-700 hover:bg-emerald-800'
                  }`}
                >
                  {confirmBusy ? 'Processing...' : confirmDialog.confirmLabel}
                </button>
              </div>
            </div>
          </div>
        )}

        {/* 80MM THERMAL RECEIPT MODAL */}
        {invoiceModalData && (
          <div className="fixed inset-0 z-50 bg-slate-900/60 flex items-center justify-center p-4">
            <div className="bg-white rounded-xl max-w-md w-full border border-slate-200 overflow-hidden shadow-lg">
              <div className="px-4 py-3 border-b border-slate-200 flex items-center justify-between">
                <h3 className="font-bold text-sm text-slate-900">80mm Thermal Receipt</h3>
                <button
                  type="button"
                  onClick={() => setInvoiceModalData(null)}
                  className="text-slate-400 hover:text-slate-700"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>
              <div className="p-4 bg-slate-100 max-h-[70vh] overflow-y-auto flex justify-center">
                <div className="bg-white p-3 border border-dashed border-slate-300 w-[76mm]">
                  <ThermalReceiptView shop={db.settings} bundle={invoiceModalData} />
                </div>
              </div>
              <div className="px-4 py-3 border-t border-slate-200 flex justify-end gap-2">
                <button
                  type="button"
                  onClick={() => setInvoiceModalData(null)}
                  className="px-3 py-1.5 text-xs font-medium text-slate-700 border border-slate-300 rounded-lg"
                >
                  Close
                </button>
                <button
                  type="button"
                  onClick={() => window.print()}
                  className="px-4 py-1.5 text-xs font-semibold bg-emerald-700 hover:bg-emerald-800 text-white rounded-lg flex items-center gap-1.5"
                >
                  <Printer className="w-3.5 h-3.5" />
                  Print 80mm Receipt
                </button>
              </div>
            </div>
          </div>
        )}

        {/* PRODUCT ADD/EDIT MODAL */}
        {productModalOpen && (
          <div className="fixed inset-0 z-50 bg-slate-900/60 flex items-center justify-center p-4">
            <div className="bg-white rounded-xl max-w-xl w-full border border-slate-200 overflow-hidden shadow-lg">
              <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between">
                <h3 className="font-bold text-sm text-slate-900">
                  {editingProdId ? `Edit Product (${editingProdId})` : 'Add New Product'}
                </h3>
                <button
                  type="button"
                  onClick={() => setProductModalOpen(false)}
                  className="text-slate-400 hover:text-slate-700"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>
              <form onSubmit={handleSaveProduct} className="p-5 space-y-3">
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                  <div>
                    <label className="block text-xs font-medium text-slate-700 mb-1">Barcode *</label>
                    <div className="flex gap-1.5">
                      <input
                        type="text"
                        value={prodBarcode}
                        onChange={(e) => setProdBarcode(e.target.value)}
                        className="flex-1 px-3 py-1.5 text-sm font-mono border border-slate-300 rounded-lg"
                        required
                      />
                      <button
                        type="button"
                        onClick={() => setProdBarcode('880' + Math.floor(1000000 + Math.random() * 9000000))}
                        className="px-2.5 py-1.5 text-xs font-medium border border-slate-300 rounded-lg hover:bg-slate-50"
                      >
                        Auto
                      </button>
                    </div>
                  </div>
                  <div>
                    <label className="block text-xs font-medium text-slate-700 mb-1">Product Name *</label>
                    <input
                      type="text"
                      value={prodName}
                      onChange={(e) => setProdName(e.target.value)}
                      className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg"
                      required
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-medium text-slate-700 mb-1">Category *</label>
                    <select
                      value={prodCategoryId}
                      onChange={(e) => setProdCategoryId(e.target.value)}
                      className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg"
                      required
                    >
                      {db.categories.map((c) => (
                        <option key={c.categoryId} value={c.categoryId}>
                          {c.name}
                        </option>
                      ))}
                    </select>
                  </div>
                  <div>
                    <label className="block text-xs font-medium text-slate-700 mb-1">Unit *</label>
                    <select
                      value={prodUnit}
                      onChange={(e) => setProdUnit(e.target.value)}
                      className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg"
                    >
                      {PRODUCT_UNITS.map((u) => (
                        <option key={u} value={u}>
                          {u}
                        </option>
                      ))}
                    </select>
                  </div>
                  <div>
                    <label className="block text-xs font-medium text-slate-700 mb-1">Cost Price (৳) *</label>
                    <input
                      type="number"
                      step="0.01"
                      min="0"
                      value={prodCostPrice}
                      onChange={(e) => setProdCostPrice(e.target.value)}
                      className="w-full px-3 py-1.5 text-sm font-mono border border-slate-300 rounded-lg"
                      required
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-medium text-slate-700 mb-1">Sell Price (৳) *</label>
                    <input
                      type="number"
                      step="0.01"
                      min="0"
                      value={prodSellPrice}
                      onChange={(e) => setProdSellPrice(e.target.value)}
                      className="w-full px-3 py-1.5 text-sm font-mono border border-slate-300 rounded-lg"
                      required
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-medium text-slate-700 mb-1">Low Stock Alert *</label>
                    <input
                      type="number"
                      min="0"
                      value={prodMinAlert}
                      onChange={(e) => setProdMinAlert(e.target.value)}
                      className="w-full px-3 py-1.5 text-sm font-mono border border-slate-300 rounded-lg"
                      required
                    />
                  </div>
                  {!editingProdId && (
                    <div>
                      <label className="block text-xs font-medium text-slate-700 mb-1">Opening Stock *</label>
                      <input
                        type="number"
                        step="0.01"
                        min="0"
                        value={prodOpeningStock}
                        onChange={(e) => setProdOpeningStock(e.target.value)}
                        className="w-full px-3 py-1.5 text-sm font-mono border border-slate-300 rounded-lg"
                        required
                      />
                    </div>
                  )}
                  <div>
                    <label className="block text-xs font-medium text-slate-700 mb-1">Status</label>
                    <select
                      value={prodStatus}
                      onChange={(e) => setProdStatus(e.target.value as 'Active' | 'Inactive')}
                      className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg"
                    >
                      <option value="Active">Active</option>
                      <option value="Inactive">Inactive</option>
                    </select>
                  </div>
                </div>
                <div className="pt-3 border-t border-slate-200 flex justify-end gap-2">
                  <button
                    type="button"
                    onClick={() => setProductModalOpen(false)}
                    className="px-3 py-1.5 text-xs font-medium border border-slate-300 rounded-lg"
                  >
                    Cancel
                  </button>
                  <button
                    type="submit"
                    className="px-4 py-1.5 text-xs font-semibold bg-emerald-700 hover:bg-emerald-800 text-white rounded-lg"
                  >
                    Save Product
                  </button>
                </div>
              </form>
            </div>
          </div>
        )}

        {/* STOCK IN / OUT MODAL */}
        {stockModalProd && (
          <div className="fixed inset-0 z-50 bg-slate-900/60 flex items-center justify-center p-4">
            <div className="bg-white rounded-xl max-w-md w-full border border-slate-200 overflow-hidden shadow-lg">
              <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between">
                <h3 className="font-bold text-sm text-slate-900">Stock In / Stock Out</h3>
                <button
                  type="button"
                  onClick={() => setStockModalProd(null)}
                  className="text-slate-400 hover:text-slate-700"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>
              <form onSubmit={handleAdjustStock} className="p-5 space-y-3">
                <div className="p-3 rounded-lg bg-slate-50 border border-slate-200 text-xs">
                  <div className="font-bold text-slate-900">{stockModalProd.name}</div>
                  <div className="text-slate-600 mt-0.5">
                    Barcode: <span className="font-mono">{stockModalProd.barcode}</span> · Current:{' '}
                    <span className="font-mono font-bold">
                      {stockModalProd.stockQty} {stockModalProd.unit}
                    </span>
                  </div>
                </div>

                <div className="grid grid-cols-2 gap-2">
                  <button
                    type="button"
                    onClick={() => setStockAction('STOCK_IN')}
                    className={`py-2 text-xs font-semibold rounded-lg border flex items-center justify-center gap-1.5 ${
                      stockAction === 'STOCK_IN'
                        ? 'bg-emerald-700 text-white border-emerald-700'
                        : 'bg-white text-slate-700 border-slate-300'
                    }`}
                  >
                    <ArrowDown className="w-3.5 h-3.5" />
                    Stock In (+)
                  </button>
                  <button
                    type="button"
                    onClick={() => setStockAction('STOCK_OUT')}
                    className={`py-2 text-xs font-semibold rounded-lg border flex items-center justify-center gap-1.5 ${
                      stockAction === 'STOCK_OUT'
                        ? 'bg-red-600 text-white border-red-600'
                        : 'bg-white text-slate-700 border-slate-300'
                    }`}
                  >
                    <ArrowUp className="w-3.5 h-3.5" />
                    Stock Out (-)
                  </button>
                </div>

                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">Quantity *</label>
                  <input
                    type="number"
                    step="0.01"
                    min="0.01"
                    value={stockQty}
                    onChange={(e) => setStockQty(e.target.value)}
                    className="w-full px-3 py-1.5 text-sm font-mono border border-slate-300 rounded-lg"
                    required
                  />
                </div>

                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    {stockAction === 'STOCK_OUT' ? 'Reason * (Required for Stock Out)' : 'Reason (Optional)'}
                  </label>
                  <input
                    type="text"
                    value={stockReason}
                    onChange={(e) => setStockReason(e.target.value)}
                    required={stockAction === 'STOCK_OUT'}
                    placeholder="e.g. Supplier purchase / Damaged item"
                    className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg"
                  />
                </div>

                <div className="pt-2 flex justify-end gap-2">
                  <button
                    type="button"
                    onClick={() => setStockModalProd(null)}
                    className="px-3 py-1.5 text-xs font-medium border border-slate-300 rounded-lg"
                  >
                    Cancel
                  </button>
                  <button
                    type="submit"
                    className="px-4 py-1.5 text-xs font-semibold bg-emerald-700 hover:bg-emerald-800 text-white rounded-lg"
                  >
                    Update Stock
                  </button>
                </div>
              </form>
            </div>
          </div>
        )}

        {/* CATEGORY MODAL */}
        {catModalOpen && (
          <div className="fixed inset-0 z-50 bg-slate-900/60 flex items-center justify-center p-4">
            <div className="bg-white rounded-xl max-w-md w-full border border-slate-200 overflow-hidden shadow-lg">
              <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between">
                <h3 className="font-bold text-sm text-slate-900">
                  {editingCatId ? `Edit Category (${editingCatId})` : 'Add Category'}
                </h3>
                <button
                  type="button"
                  onClick={() => setCatModalOpen(false)}
                  className="text-slate-400 hover:text-slate-700"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>
              <form onSubmit={handleSaveCategory} className="p-5 space-y-3">
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">Category Name *</label>
                  <input
                    type="text"
                    value={catName}
                    onChange={(e) => setCatName(e.target.value)}
                    className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg"
                    required
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">Description</label>
                  <input
                    type="text"
                    value={catDesc}
                    onChange={(e) => setCatDesc(e.target.value)}
                    className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg"
                  />
                </div>
                {editingCatId && (
                  <div>
                    <label className="block text-xs font-medium text-slate-700 mb-1">Status</label>
                    <select
                      value={catStatus}
                      onChange={(e) => setCatStatus(e.target.value as 'Active' | 'Inactive')}
                      className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg"
                    >
                      <option value="Active">Active</option>
                      <option value="Inactive">Inactive</option>
                    </select>
                  </div>
                )}
                <div className="pt-2 flex justify-end gap-2">
                  <button
                    type="button"
                    onClick={() => setCatModalOpen(false)}
                    className="px-3 py-1.5 text-xs font-medium border border-slate-300 rounded-lg"
                  >
                    Cancel
                  </button>
                  <button
                    type="submit"
                    className="px-4 py-1.5 text-xs font-semibold bg-emerald-700 hover:bg-emerald-800 text-white rounded-lg"
                  >
                    Save Category
                  </button>
                </div>
              </form>
            </div>
          </div>
        )}

        {/* USER MODAL */}
        {userModalOpen && (
          <div className="fixed inset-0 z-50 bg-slate-900/60 flex items-center justify-center p-4">
            <div className="bg-white rounded-xl max-w-md w-full border border-slate-200 overflow-hidden shadow-lg">
              <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between">
                <h3 className="font-bold text-sm text-slate-900">
                  {editingUserId ? `Edit User (${userFormUsername})` : 'Add New User'}
                </h3>
                <button
                  type="button"
                  onClick={() => setUserModalOpen(false)}
                  className="text-slate-400 hover:text-slate-700"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>
              <form onSubmit={handleSaveUser} className="p-5 space-y-3">
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">Username *</label>
                  <input
                    type="text"
                    disabled={Boolean(editingUserId)}
                    value={userFormUsername}
                    onChange={(e) => setUserFormUsername(e.target.value)}
                    className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg disabled:bg-slate-100"
                    required
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">Full Name *</label>
                  <input
                    type="text"
                    value={userFormFullName}
                    onChange={(e) => setUserFormFullName(e.target.value)}
                    className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg"
                    required
                  />
                </div>
                <div className="grid grid-cols-2 gap-3">
                  <div>
                    <label className="block text-xs font-medium text-slate-700 mb-1">Role *</label>
                    <select
                      value={userFormRole}
                      onChange={(e) => setUserFormRole(e.target.value as UserRole)}
                      className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg"
                    >
                      <option value="Cashier">Cashier</option>
                      <option value="Admin">Admin</option>
                    </select>
                  </div>
                  {editingUserId && (
                    <div>
                      <label className="block text-xs font-medium text-slate-700 mb-1">Status</label>
                      <select
                        value={userFormStatus}
                        onChange={(e) => setUserFormStatus(e.target.value as 'Active' | 'Inactive')}
                        className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg"
                      >
                        <option value="Active">Active</option>
                        <option value="Inactive">Inactive</option>
                      </select>
                    </div>
                  )}
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    {editingUserId ? 'Reset Password (optional)' : 'Password (min 6 chars) *'}
                  </label>
                  <input
                    type="password"
                    minLength={6}
                    required={!editingUserId}
                    value={userFormPassword}
                    onChange={(e) => setUserFormPassword(e.target.value)}
                    className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg"
                  />
                </div>
                <div className="pt-2 flex justify-end gap-2">
                  <button
                    type="button"
                    onClick={() => setUserModalOpen(false)}
                    className="px-3 py-1.5 text-xs font-medium border border-slate-300 rounded-lg"
                  >
                    Cancel
                  </button>
                  <button
                    type="submit"
                    className="px-4 py-1.5 text-xs font-semibold bg-emerald-700 hover:bg-emerald-800 text-white rounded-lg"
                  >
                    Save User
                  </button>
                </div>
              </form>
            </div>
          </div>
        )}

        {/* CHANGE PASSWORD MODAL */}
        {changePassOpen && (
          <div className="fixed inset-0 z-50 bg-slate-900/60 flex items-center justify-center p-4">
            <div className="bg-white rounded-xl max-w-md w-full border border-slate-200 overflow-hidden shadow-lg">
              <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between">
                <h3 className="font-bold text-sm text-slate-900">Change Password</h3>
                <button
                  type="button"
                  onClick={() => setChangePassOpen(false)}
                  className="text-slate-400 hover:text-slate-700"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>
              <form onSubmit={handleChangePassword} className="p-5 space-y-3">
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">Current Password</label>
                  <input
                    type="password"
                    value={currPass}
                    onChange={(e) => setCurrPass(e.target.value)}
                    className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg"
                    required
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">New Password (min 6 chars)</label>
                  <input
                    type="password"
                    minLength={6}
                    value={newPass}
                    onChange={(e) => setNewPass(e.target.value)}
                    className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg"
                    required
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">Confirm New Password</label>
                  <input
                    type="password"
                    minLength={6}
                    value={confPass}
                    onChange={(e) => setConfPass(e.target.value)}
                    className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg"
                    required
                  />
                </div>
                <div className="pt-2 flex justify-end gap-2">
                  <button
                    type="button"
                    onClick={() => setChangePassOpen(false)}
                    className="px-3 py-1.5 text-xs font-medium border border-slate-300 rounded-lg"
                  >
                    Cancel
                  </button>
                  <button
                    type="submit"
                    className="px-4 py-1.5 text-xs font-semibold bg-emerald-700 hover:bg-emerald-800 text-white rounded-lg"
                  >
                    Update Password
                  </button>
                </div>
              </form>
            </div>
          </div>
        )}
      </div>
    </>
  );
}

function GoogleSignInButton({ onClick, disabled }: { onClick: () => void; disabled?: boolean }) {
  return (
    <button type="button" onClick={onClick} disabled={disabled} className="gsi-material-button">
      <div className="gsi-material-button-state" />
      <div className="gsi-material-button-content-wrapper">
        <div className="gsi-material-button-icon">
          <svg
            version="1.1"
            xmlns="http://www.w3.org/2000/svg"
            viewBox="0 0 48 48"
            style={{ display: 'block' }}
          >
            <path
              fill="#EA4335"
              d="M24 9.5c3.54 0 6.71 1.22 9.21 3.6l6.85-6.85C35.9 2.38 30.47 0 24 0 14.62 0 6.51 5.38 2.56 13.22l7.98 6.19C12.43 13.72 17.74 9.5 24 9.5z"
            />
            <path
              fill="#4285F4"
              d="M46.98 24.55c0-1.57-.15-3.09-.38-4.55H24v9.02h12.94c-.58 2.96-2.26 5.48-4.78 7.18l7.73 6c4.51-4.18 7.09-10.36 7.09-17.65z"
            />
            <path
              fill="#FBBC05"
              d="M10.53 28.59c-.48-1.45-.76-2.99-.76-4.59s.27-3.14.76-4.59l-7.98-6.19C.92 16.46 0 20.12 0 24c0 3.88.92 7.54 2.56 10.78l7.97-6.19z"
            />
            <path
              fill="#34A853"
              d="M24 48c6.48 0 11.93-2.13 15.89-5.81l-7.73-6c-2.15 1.45-4.92 2.3-8.16 2.3-6.26 0-11.57-4.22-13.47-9.91l-7.98 6.19C6.51 42.62 14.62 48 24 48z"
            />
            <path fill="none" d="M0 0h48v48H0z" />
          </svg>
        </div>
        <span className="gsi-material-button-contents">
          {disabled ? 'Signing in...' : 'Sign in with Google'}
        </span>
      </div>
    </button>
  );
}

function ThermalReceiptView({
  shop,
  bundle,
}: {
  shop: PosDatabaseState['settings'];
  bundle: InvoiceBundle;
}) {
  const { sale, items, payments } = bundle;
  return (
    <div className="font-mono text-[11px] text-black leading-snug">
      <div className="text-center">
        <div className="text-sm font-bold">{shop.shopName}</div>
        {shop.shopAddress && <div>{shop.shopAddress}</div>}
        {shop.shopPhone && <div>Tel: {shop.shopPhone}</div>}
      </div>
      <div className="border-t border-dashed border-black my-1.5" />
      <div>Inv: {sale.invoiceNo}</div>
      <div>Date: {sale.saleTimestamp}</div>
      <div>Cashier: {sale.cashierName}</div>
      <div>
        Cust: {sale.customerName}
        {sale.customerPhone ? ` (${sale.customerPhone})` : ''}
      </div>
      <div className="border-t border-dashed border-black my-1.5" />
      <table className="w-full text-[11px]">
        <thead>
          <tr className="border-b border-dashed border-black">
            <th className="text-left pb-0.5">Item / Qty x Rate</th>
            <th className="text-right pb-0.5">Amt</th>
          </tr>
        </thead>
        <tbody>
          {items.map((it) => (
            <React.Fragment key={it.productId}>
              <tr>
                <td colSpan={2} className="font-semibold pt-1">
                  {it.productName}
                </td>
              </tr>
              <tr>
                <td>
                  {it.qty} x {roundMoney(it.unitPrice).toFixed(2)}
                </td>
                <td className="text-right">{roundMoney(it.lineTotal).toFixed(2)}</td>
              </tr>
            </React.Fragment>
          ))}
        </tbody>
      </table>
      <div className="border-t border-dashed border-black my-1.5" />
      <div className="flex justify-between">
        <span>Subtotal</span>
        <span>{formatBDT(sale.subtotal)}</span>
      </div>
      {sale.discountAmount > 0 && (
        <div className="flex justify-between">
          <span>Discount</span>
          <span>-{formatBDT(sale.discountAmount)}</span>
        </div>
      )}
      <div className="flex justify-between font-bold text-xs mt-0.5">
        <span>TOTAL</span>
        <span>{formatBDT(sale.totalAmount)}</span>
      </div>
      <div className="border-t border-dashed border-black my-1.5" />
      {payments.length > 0 ? (
        payments.map((p, i) => (
          <div key={i} className="flex justify-between">
            <span>
              {p.method}
              {p.reference ? ` (${p.reference})` : ''}
            </span>
            <span>{formatBDT(p.amount)}</span>
          </div>
        ))
      ) : (
        <div className="flex justify-between">
          <span>Payment</span>
          <span>Due / Credit</span>
        </div>
      )}
      <div className="flex justify-between">
        <span>Paid</span>
        <span>{formatBDT(sale.paidAmount)}</span>
      </div>
      {sale.changeAmount > 0 && (
        <div className="flex justify-between">
          <span>Change</span>
          <span>{formatBDT(sale.changeAmount)}</span>
        </div>
      )}
      {sale.dueAmount > 0 && (
        <div className="flex justify-between font-bold">
          <span>DUE</span>
          <span>{formatBDT(sale.dueAmount)}</span>
        </div>
      )}
      <div className="border-t border-dashed border-black my-1.5" />
      <div className="text-center mt-1">{shop.receiptFooter || 'Thank you for shopping with us!'}</div>
    </div>
  );
}
