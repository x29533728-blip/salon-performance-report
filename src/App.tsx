/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useEffect, useCallback } from 'react';
import * as XLSX from 'xlsx';
import { supabase } from './lib/supabase';

interface StoreItem {
  id: string;
  name: string;
  ad_sources: string[];
}

interface DesignerProfile {
  id: string;
  store_id: string | null;
  display_name: string;
  username: string;
  role: 'admin' | 'designer';
}

interface ConsumptionRecord {
  id: string;
  store_id: string;
  designer_id: string;
  designer: string;
  date: string;
  customer: string;
  type: string;
  age: string;
  source: string;
  services: string;
  amount: number;
  note?: string;
  createdAt?: string;
}

interface MonthlyAdMetric {
  id: string;
  store_id: string;
  designer_id: string | null;
  month: string;
  platform: 'meta' | 'google';
  designer: string;
  messages: number;
  spendPreTax: number;
  spendAfterTax: number;
  updatedAt?: string;
}

interface CurrentUser {
  id: string;
  role: 'admin' | 'designer';
  name: string;
  storeId: string | null;
  storeName?: string;
}

const DEFAULT_AD_SOURCES = [
  'IG 廣告投放',
  'FB 粉專廣告',
  'Google 商家/搜尋',
  'Threads 脆貼文',
  'LINE 官方帳號推播',
  '網紅/KOL 互惠',
];

const SERVICE_TAGS = ['剪髮', '洗頭', '染髮', '燙髮', '縮毛矯正', '護髮', '接髮', '頭皮養護', '購買髮品'];
const AGE_GROUPS = ['18歲以下', '18-24歲', '25-34歲', '35-44歲', '45歲以上'];

const costPerMessage = (spend: number, messages: number) =>
  messages > 0 ? Math.round((spend / messages) * 100) / 100 : 0;

// 廣告報表欄位（依優先順序比對）
const NAME_COLUMNS = [/廣告名稱|Ad name/i, /廣告組合名稱|Ad set name/i, /行銷活動名稱|Campaign name/i, /廣告組合|行銷活動|廣告活動|Campaign/i];
const MESSAGE_COLUMNS = [/訊息(對話)?開始次數|開始.*訊息|Messaging conversations started/i, /訊息聯繫對象|Messaging contacts/i, /私訊|訊息對話/, /^成果$|^Results$/i, /^轉換$|^Conversions$/i];
const SPEND_COLUMNS = [/花費金額|Amount spent/i, /花費|支出|Spend/i, /^費用|^Cost$|金額|Amount/i];
// 排除日期、單次成本、預算等欄位
const NOT_A_VALUE_COLUMN = /日期|時間|分析報告|每次|每則|單次|平均|預算|指標|date|cost per|indicator|budget/i;

function findColumn(headers: string[], patterns: RegExp[], exclude?: RegExp) {
  for (const pattern of patterns) {
    const hit = headers.find((h) => pattern.test(h.trim()) && !exclude?.test(h));
    if (hit) return hit;
  }
  return undefined;
}

const toNumber = (value: unknown) => parseFloat(String(value).replace(/[,$\sNTWD]/gi, '')) || 0;

// 由廣告名稱找出設計師（不分店家、不分大小寫）
function matchDesigners(title: string, designers: DesignerProfile[], stores: StoreItem[]) {
  const text = title.toLowerCase();
  let hits = designers.filter((d) => {
    const name = d.display_name.trim().toLowerCase();
    if (!name || !d.store_id) return false;
    const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    // 英文名字前後不可緊接其他英文字母，避免 Leo 對到 Cleo
    const head = /^[a-z]/.test(name) ? '(^|[^a-z])' : '';
    const tail = /[a-z]$/.test(name) ? '($|[^a-z])' : '';
    return new RegExp(head + escaped + tail).test(text);
  });
  // 名稱互相包含時（小美／小美華）取較完整者
  hits = hits.filter((d) => !hits.some((o) => o.display_name.length > d.display_name.length && o.display_name.toLowerCase().includes(d.display_name.toLowerCase())));
  if (hits.length > 1) {
    const byStore = hits.filter((d) => {
      const store = stores.find((s) => s.id === d.store_id)?.name.toLowerCase();
      return store && text.includes(store);
    });
    if (byStore.length > 0) hits = byStore;
  }
  return hits;
}

export default function App() {
  const [authChecking, setAuthChecking] = useState(true);
  const [currentUser, setCurrentUser] = useState<CurrentUser | null>(null);

  // Directory state (for login dropdowns & admin management)
  const [stores, setStores] = useState<StoreItem[]>([]);
  const [designers, setDesigners] = useState<DesignerProfile[]>([]);

  // Login state
  const [loginRole, setLoginRole] = useState<'designer' | 'admin'>('designer');
  const [selectedStoreId, setSelectedStoreId] = useState<string>('');
  const [selectedDesignerId, setSelectedDesignerId] = useState<string>('');
  const [loginPassword, setLoginPassword] = useState('');
  const [loginError, setLoginError] = useState<string>('');
  const [loginSubmitting, setLoginSubmitting] = useState(false);

  // App Data
  const [records, setRecords] = useState<ConsumptionRecord[]>([]);
  const [adMetrics, setAdMetrics] = useState<MonthlyAdMetric[]>([]);

  // Filters
  const [selectedMonth, setSelectedMonth] = useState<string>(() => new Date().toISOString().slice(0, 7));
  const [filterStoreId, setFilterStoreId] = useState<string>('all');
  const [filterDesignerId, setFilterDesignerId] = useState<string>('all');
  const [filterSource, setFilterSource] = useState<string>('all');
  const [searchQuery, setSearchQuery] = useState<string>('');
  const [activeAdPlatform, setActiveAdPlatform] = useState<'meta' | 'google'>('meta');

  // Form state
  const [formDate, setFormDate] = useState<string>(() => new Date().toISOString().split('T')[0]);
  const [formStoreId, setFormStoreId] = useState<string>('');
  const [formDesignerId, setFormDesignerId] = useState<string>('');
  const [formType, setFormType] = useState<string>('廣告客');
  const [formAge, setFormAge] = useState<string>('25-34歲');
  const [formSource, setFormSource] = useState<string>('IG 廣告投放');
  const [formServices, setFormServices] = useState<string>('');
  const [formAmount, setFormAmount] = useState<string>('');
  const [formNote, setFormNote] = useState<string>('');

  // Ad upload modal
  const [isAdUploadOpen, setIsAdUploadOpen] = useState(false);
  const [uploadMonth, setUploadMonth] = useState<string>(() => new Date().toISOString().slice(0, 7));
  const [uploadPlatform, setUploadPlatform] = useState<'meta' | 'google'>('meta');
  const [parsedPreview, setParsedPreview] = useState<any[]>([]);
  const [ignoredCount, setIgnoredCount] = useState<number>(0);
  const [ambiguousAds, setAmbiguousAds] = useState<string[]>([]);
  const [isRecordsOpen, setIsRecordsOpen] = useState(false);

  // Settings modal
  const [isSettingsOpen, setIsSettingsOpen] = useState(false);
  const [settingsStoreId, setSettingsStoreId] = useState<string>('');
  const [newStoreName, setNewStoreName] = useState('');
  const [newDesignerName, setNewDesignerName] = useState('');
  const [newDesignerPassword, setNewDesignerPassword] = useState('');
  const [editingDesignerId, setEditingDesignerId] = useState<string | null>(null);
  const [newSourceInput, setNewSourceInput] = useState('');
  const [editingSourceIdx, setEditingSourceIdx] = useState<number | null>(null);
  const [newAdminPassword, setNewAdminPassword] = useState('');
  const [settingsBusy, setSettingsBusy] = useState(false);

  const [deleteTargetId, setDeleteTargetId] = useState<string | null>(null);
  const [toast, setToast] = useState<{ message: string; type: 'success' | 'error' } | null>(null);

  const showToast = (message: string, type: 'success' | 'error' = 'success') => {
    setToast({ message, type });
    setTimeout(() => setToast(null), 3500);
  };

  // Load public directory (stores + designer names)
  const fetchDirectory = useCallback(async () => {
    const [{ data: storeRows }, { data: profileRows }] = await Promise.all([
      supabase.from('stores').select('id, name, ad_sources').order('created_at', { ascending: true }),
      supabase.from('profiles').select('id, store_id, display_name, username, role').eq('role', 'designer').order('created_at', { ascending: true }),
    ]);

    if (storeRows) {
      const normalizedStores: StoreItem[] = storeRows.map((s: any) => ({
        id: s.id,
        name: s.name,
        ad_sources: Array.isArray(s.ad_sources) ? s.ad_sources : DEFAULT_AD_SOURCES,
      }));
      setStores(normalizedStores);
      if (normalizedStores.length > 0) {
        setSelectedStoreId((prev) => (normalizedStores.some((s) => s.id === prev) ? prev : normalizedStores[0].id));
        setFormStoreId((prev) => (normalizedStores.some((s) => s.id === prev) ? prev : normalizedStores[0].id));
        setSettingsStoreId((prev) => (normalizedStores.some((s) => s.id === prev) ? prev : normalizedStores[0].id));
      }
    }

    if (profileRows) {
      setDesigners(profileRows as DesignerProfile[]);
    }
  }, []);

  // Load protected records & ad metrics (RLS automatically scopes to logged-in user)
  const fetchProtectedData = useCallback(async () => {
    const [{ data: recRows, error: recErr }, { data: metricRows, error: metErr }] = await Promise.all([
      supabase.from('consumption_records').select('*').order('date', { ascending: false }),
      supabase.from('monthly_ad_metrics').select('*'),
    ]);

    if (!recErr && recRows) {
      setRecords(
        recRows.map((r: any) => ({
          id: r.id,
          store_id: r.store_id,
          designer_id: r.designer_id,
          designer: r.designer_name,
          date: r.date,
          customer: r.customer,
          type: r.type,
          age: r.age,
          source: r.source,
          services: r.services,
          amount: Number(r.amount) || 0,
          note: r.note || '',
          createdAt: r.created_at,
        }))
      );
    }

    if (!metErr && metricRows) {
      setAdMetrics(
        metricRows.map((m: any) => ({
          id: m.id,
          store_id: m.store_id,
          designer_id: m.designer_id,
          month: m.month,
          platform: m.platform || 'meta',
          designer: m.designer_name,
          messages: Number(m.messages) || 0,
          spendPreTax: Number(m.spend_pre_tax) || 0,
          spendAfterTax: Number(m.spend_after_tax) || 0,
          updatedAt: m.updated_at,
        }))
      );
    }
  }, []);

  // Sync user from Supabase session
  const syncSessionUser = useCallback(async (sessionUser: any | null) => {
    if (!sessionUser) {
      setCurrentUser(null);
      setRecords([]);
      setAdMetrics([]);
      setAuthChecking(false);
      return;
    }

    const appRole = sessionUser.app_metadata?.role;
    if (appRole === 'admin') {
      setCurrentUser({
        id: sessionUser.id,
        role: 'admin',
        name: '管理員',
        storeId: null,
      });
      setAuthChecking(false);
      return;
    }

    const { data: prof } = await supabase
      .from('profiles')
      .select('id, store_id, display_name, role, stores(name)')
      .eq('id', sessionUser.id)
      .maybeSingle();

    if (prof) {
      setCurrentUser({
        id: prof.id,
        role: 'designer',
        name: prof.display_name,
        storeId: prof.store_id,
        storeName: (prof as any).stores?.name || '',
      });
    } else {
      setCurrentUser(null);
    }
    setAuthChecking(false);
  }, []);

  useEffect(() => {
    fetchDirectory();
    supabase.auth.getSession().then(({ data }) => {
      syncSessionUser(data.session?.user ?? null);
    });
    const { data: authSub } = supabase.auth.onAuthStateChange((_event, session) => {
      syncSessionUser(session?.user ?? null);
    });
    return () => {
      authSub.subscription.unsubscribe();
    };
  }, [fetchDirectory, syncSessionUser]);

  // Keep selectedDesignerId valid when store changes on login screen
  const loginStoreDesigners = designers.filter((d) => d.store_id === selectedStoreId);
  useEffect(() => {
    if (loginStoreDesigners.length > 0) {
      if (!loginStoreDesigners.some((d) => d.id === selectedDesignerId)) {
        setSelectedDesignerId(loginStoreDesigners[0].id);
      }
    } else {
      setSelectedDesignerId('');
    }
  }, [selectedStoreId, designers]);

  // Fetch data & subscribe to realtime when logged in
  useEffect(() => {
    if (!currentUser) return;
    fetchProtectedData();

    const channel = supabase
      .channel('salon-realtime')
      .on('postgres_changes', { event: '*', schema: 'public', table: 'consumption_records' }, () => {
        fetchProtectedData();
      })
      .on('postgres_changes', { event: '*', schema: 'public', table: 'monthly_ad_metrics' }, () => {
        fetchProtectedData();
      })
      .on('postgres_changes', { event: '*', schema: 'public', table: 'stores' }, () => {
        fetchDirectory();
      })
      .on('postgres_changes', { event: '*', schema: 'public', table: 'profiles' }, () => {
        fetchDirectory();
      })
      .subscribe();

    return () => {
      supabase.removeChannel(channel);
    };
  }, [currentUser, fetchProtectedData, fetchDirectory]);

  // Sync form defaults when currentUser or formStoreId changes
  // 廣告約客來源為全店共用
  const mergedSources = Array.from(new Set(stores.flatMap((s) => s.ad_sources)));
  const adSources = mergedSources.length > 0 ? mergedSources : DEFAULT_AD_SOURCES;
  const formStoreDesigners = designers.filter((d) => d.store_id === formStoreId);

  useEffect(() => {
    if (currentUser?.role === 'designer') {
      if (currentUser.storeId) setFormStoreId(currentUser.storeId);
      setFormDesignerId(currentUser.id);
    } else if (formStoreDesigners.length > 0) {
      if (!formStoreDesigners.some((d) => d.id === formDesignerId)) {
        setFormDesignerId(formStoreDesigners[0].id);
      }
    } else {
      setFormDesignerId('');
    }
  }, [currentUser, formStoreId, designers]);

  useEffect(() => {
    if (!adSources.includes(formSource)) {
      setFormSource(adSources[0]);
    }
  }, [stores, formSource]);

  const handleLogin = async (e: React.FormEvent) => {
    e.preventDefault();
    setLoginError('');
    setLoginSubmitting(true);

    try {
      if (loginRole === 'admin') {
        const { error } = await supabase.auth.signInWithPassword({
          email: 'admin@salon.internal',
          password: `salon_pin_${loginPassword.trim()}`,
        });
        if (error) {
          setLoginError('管理員密碼錯誤，請重新輸入！');
        } else {
          setLoginPassword('');
        }
      } else {
        const designer = designers.find((d) => d.id === selectedDesignerId);
        if (!designer) {
          setLoginError('請先選擇有效的店家與設計師');
          return;
        }
        const { error } = await supabase.auth.signInWithPassword({
          email: `${designer.username}@salon.internal`,
          password: `salon_pin_${loginPassword.trim()}`,
        });
        if (error) {
          setLoginError('密碼錯誤，請重新輸入！');
        } else {
          setLoginPassword('');
        }
      }
    } finally {
      setLoginSubmitting(false);
    }
  };

  const handleLogout = async () => {
    await supabase.auth.signOut();
    setCurrentUser(null);
    setRecords([]);
    setAdMetrics([]);
  };

  const handleRecordSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!currentUser) return;

    const targetStoreId = currentUser.role === 'designer' ? currentUser.storeId : formStoreId;
    const targetDesigner =
      currentUser.role === 'designer'
        ? { id: currentUser.id, display_name: currentUser.name }
        : designers.find((d) => d.id === formDesignerId);

    if (!targetStoreId || !targetDesigner) {
      showToast('請先選擇店家與設計師', 'error');
      return;
    }

    const amountNum = parseInt(formAmount, 10) || 0;
    const { error } = await supabase.from('consumption_records').insert({
      store_id: targetStoreId,
      designer_id: targetDesigner.id,
      designer_name: targetDesigner.display_name,
      date: formDate,
      customer: '',
      type: formType,
      age: formAge,
      source: formSource,
      services: formServices.trim(),
      amount: amountNum,
      note: formNote.trim(),
    });

    if (error) {
      showToast(`登錄失敗：${error.message}`, 'error');
      return;
    }

    showToast(`已成功登錄消費紀錄 ($${amountNum.toLocaleString()})`);
    setFormServices('');
    setFormAmount('');
    setFormNote('');
    fetchProtectedData();
  };

  const toggleServiceTag = (tag: string) => {
    let list = formServices
      .split(/[,，、]/)
      .map((s) => s.trim())
      .filter(Boolean);
    if (list.includes(tag)) {
      list = list.filter((s) => s !== tag);
    } else {
      list.push(tag);
    }
    setFormServices(list.join(', '));
  };

  const confirmDelete = async () => {
    if (!deleteTargetId) return;
    const { error } = await supabase.from('consumption_records').delete().eq('id', deleteTargetId);
    if (error) {
      showToast(`刪除失敗：${error.message}`, 'error');
    } else {
      setRecords((prev) => prev.filter((r) => r.id !== deleteTargetId));
      showToast('已刪除該筆消費紀錄');
    }
    setDeleteTargetId(null);
  };

  // Filtered records
  const filteredRecords = records.filter((r) => {
    if (currentUser?.role === 'designer' && r.designer_id !== currentUser.id) return false;
    if (selectedMonth && !(r.date || '').startsWith(selectedMonth)) return false;
    if (currentUser?.role === 'admin') {
      if (filterStoreId !== 'all' && r.store_id !== filterStoreId) return false;
      if (filterDesignerId !== 'all' && r.designer_id !== filterDesignerId) return false;
      if (filterSource !== 'all' && r.source !== filterSource) return false;
    }
    if (searchQuery) {
      const txt = `${r.services} ${r.note} ${r.designer} ${r.source}`.toLowerCase();
      if (!txt.includes(searchQuery.toLowerCase())) return false;
    }
    return true;
  });

  const totalRev = filteredRecords.reduce((sum, r) => sum + (Number(r.amount) || 0), 0);
  const adRecords = filteredRecords.filter((r) => r.type === '廣告客');
  const adRev = adRecords.reduce((sum, r) => sum + (Number(r.amount) || 0), 0);
  const totalCustomers = filteredRecords.length;
  const avgTicket = totalCustomers > 0 ? Math.round(totalRev / totalCustomers) : 0;

  let relevantAds = adMetrics.filter((m) => {
    if (!m.designer_id) return false; // 未歸屬設計師的舊資料不計入
    if (!selectedMonth || m.month !== selectedMonth) return false;
    if ((m.platform || 'meta') !== activeAdPlatform) return false;
    return true;
  });
  if (currentUser?.role === 'designer') {
    relevantAds = relevantAds.filter((m) => m.designer_id === currentUser.id);
  } else {
    if (filterStoreId !== 'all') relevantAds = relevantAds.filter((m) => m.store_id === filterStoreId);
    if (filterDesignerId !== 'all') relevantAds = relevantAds.filter((m) => m.designer_id === filterDesignerId);
  }

  const totalMessages = relevantAds.reduce((sum, m) => sum + (Number(m.messages) || 0), 0);
  const totalSpendAfterTax = relevantAds.reduce((sum, m) => sum + (Number(m.spendAfterTax) || 0), 0);
  const totalSpendPreTax = relevantAds.reduce((sum, m) => sum + (Number(m.spendPreTax) || 0), 0);
  // 私訊成本＝花費金額 ÷ 成果（稅前），與廣告報表的「每次成果成本」一致
  const costPerMsg = costPerMessage(totalSpendPreTax, totalMessages);
  const roas = totalSpendAfterTax > 0 ? (adRev / totalSpendAfterTax).toFixed(2) : '-';

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const data = new Uint8Array(evt.target?.result as ArrayBuffer);
        const workbook = XLSX.read(data, { type: 'array' });
        const worksheet = workbook.Sheets[workbook.SheetNames[0]];
        const rows: any[] = XLSX.utils.sheet_to_json(worksheet, { defval: '' });

        const headers = Array.from(new Set(rows.flatMap((row) => Object.keys(row))));
        const nameKey = findColumn(headers, NAME_COLUMNS);
        const msgKey = findColumn(headers, MESSAGE_COLUMNS, NOT_A_VALUE_COLUMN);
        const spendKey = findColumn(headers, SPEND_COLUMNS, NOT_A_VALUE_COLUMN);

        setParsedPreview([]);
        setIgnoredCount(0);
        setAmbiguousAds([]);

        const missing = [!nameKey && '廣告名稱', !msgKey && '私訊數', !spendKey && '花費金額'].filter(Boolean);
        if (!nameKey || !msgKey || !spendKey) {
          showToast(`報表缺少欄位：${missing.join('、')}`, 'error');
          return;
        }

        const summaryMap: Record<
          string,
          { designerId: string; storeId: string; designer: string; messages: number; spendPreTax: number; spendAfterTax: number }
        > = {};
        let ignored = 0;
        const ambiguous: string[] = [];

        rows.forEach((row) => {
          const adTitle = String(row[nameKey] || '').trim();
          if (!adTitle || /^(總計|合計|Total)/i.test(adTitle)) return;

          const msgs = toNumber(row[msgKey]);
          const spend = toNumber(row[spendKey]);
          if (msgs === 0 && spend === 0) return;

          const matches = matchDesigners(adTitle, designers, stores);
          if (matches.length === 0) {
            ignored++;
            return;
          }
          if (matches.length > 1) {
            ambiguous.push(adTitle);
            return;
          }

          const d = matches[0];
          const item = (summaryMap[d.id] ||= {
            designerId: d.id,
            storeId: d.store_id as string,
            designer: d.display_name,
            messages: 0,
            spendPreTax: 0,
            spendAfterTax: 0,
          });
          item.messages += msgs;
          item.spendPreTax += spend;
          item.spendAfterTax += spend * 1.05;
        });

        const resultList = Object.values(summaryMap);
        setParsedPreview(resultList);
        setIgnoredCount(ignored);
        setAmbiguousAds(ambiguous);
        if (resultList.length === 0) showToast('報表中沒有可歸屬到設計師的廣告', 'error');
      } catch (err) {
        showToast('解析 Excel 失敗，請確認檔案格式', 'error');
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const confirmAdImport = async () => {
    if (!uploadMonth || parsedPreview.length === 0) return;
    const rows = parsedPreview.map((item) => ({
      id: `${uploadMonth}_${uploadPlatform}_${item.storeId}_${item.designerId}`,
      store_id: item.storeId,
      designer_id: item.designerId,
      month: uploadMonth,
      platform: uploadPlatform,
      designer_name: item.designer,
      messages: item.messages,
      spend_pre_tax: item.spendPreTax,
      spend_after_tax: Math.round(item.spendAfterTax * 100) / 100,
      updated_at: new Date().toISOString(),
    }));

    const { error } = await supabase.from('monthly_ad_metrics').upsert(rows);
    if (error) {
      showToast(`寫入失敗：${error.message}`, 'error');
      return;
    }

    setSelectedMonth(uploadMonth);
    setIsAdUploadOpen(false);
    setParsedPreview([]);
    fetchProtectedData();
    showToast(`已成功結算 ${uploadMonth} ${uploadPlatform === 'meta' ? 'Meta' : 'Google'} 廣告數據與投報率！`);
  };

  const exportToXLSX = () => {
    const storeNameMap = Object.fromEntries(stores.map((s) => [s.id, s.name]));
    const detailRows = filteredRecords.map((r) => ({
      店家: storeNameMap[r.store_id] || '',
      消費日期: r.date,
      設計師: r.designer,
      年齡區間: r.age || '',
      客戶屬性: r.type,
      廣告來源: r.source,
      消費項目: r.services,
      實收金額: Number(r.amount) || 0,
      備註: r.note || '',
    }));

    const targetDesigners = designers.filter((d) => filterStoreId === 'all' || d.store_id === filterStoreId);
    const roasRows = targetDesigners.map((d) => {
      const dRecs = records.filter(
        (r) => r.designer_id === d.id && r.type === '廣告客' && (selectedMonth === '' || (r.date || '').startsWith(selectedMonth))
      );
      const dRev = dRecs.reduce((sum, r) => sum + (Number(r.amount) || 0), 0);
      const metrics = adMetrics.filter(
        (m) => m.designer_id === d.id && (selectedMonth === '' || m.month === selectedMonth)
      );
      const msgs = metrics.reduce((sum, m) => sum + (Number(m.messages) || 0), 0);
      const spendPre = Math.round(metrics.reduce((sum, m) => sum + (Number(m.spendPreTax) || 0), 0));
      const spendAfter = Math.round(metrics.reduce((sum, m) => sum + (Number(m.spendAfterTax) || 0), 0));

      return {
        結算月份: selectedMonth || '全部期間',
        店家: (d.store_id && storeNameMap[d.store_id]) || '',
        設計師: d.display_name,
        廣告私訊數: msgs,
        '廣告花費(稅前)': spendPre,
        '稅後廣告花費(x1.05)': spendAfter,
        '每次成果成本(稅前)': costPerMessage(spendPre, msgs),
        廣告約客總業績: dRev,
        廣告約客數: dRecs.length,
        '投報率(ROAS)': spendAfter > 0 ? Number((dRev / spendAfter).toFixed(2)) : 0,
      };
    });

    const wb = XLSX.utils.book_new();
    const wsRoas = XLSX.utils.json_to_sheet(roasRows);
    const wsDetails = XLSX.utils.json_to_sheet(detailRows);
    XLSX.utils.book_append_sheet(wb, wsRoas, '設計師ROAS結算');
    XLSX.utils.book_append_sheet(wb, wsDetails, '消費登錄明細');
    XLSX.writeFile(wb, `沙龍廣告約客報表_${selectedMonth || '全部'}.xlsx`);
    showToast('已成功匯出 Excel (.xlsx) 報表！');
  };

  // Admin Settings Actions
  const addStore = async () => {
    if (!newStoreName.trim()) {
      showToast('請輸入店家名稱', 'error');
      return;
    }
    setSettingsBusy(true);
    const { data, error } = await supabase
      .from('stores')
      .insert({ name: newStoreName.trim(), ad_sources: adSources })
      .select()
      .single();
    setSettingsBusy(false);

    if (error) {
      showToast(`新增店家失敗：${error.message}`, 'error');
      return;
    }
    setNewStoreName('');
    await fetchDirectory();
    if (data) setSettingsStoreId(data.id);
    showToast(`已新增店家「${newStoreName.trim()}」`);
  };

  const removeStore = async (storeId: string) => {
    if (stores.length <= 1) {
      showToast('至少需保留一間店家', 'error');
      return;
    }
    setSettingsBusy(true);
    const { error } = await supabase.from('stores').delete().eq('id', storeId);
    setSettingsBusy(false);
    if (error) {
      showToast(`刪除店家失敗：${error.message}`, 'error');
      return;
    }
    await fetchDirectory();
    showToast('已刪除該店家');
  };

  const startEditDesigner = (d: DesignerProfile) => {
    setEditingDesignerId(d.id);
    setNewDesignerName(d.display_name);
    setNewDesignerPassword('');
  };

  const cancelEditDesigner = () => {
    setEditingDesignerId(null);
    setNewDesignerName('');
    setNewDesignerPassword('');
  };

  const saveDesigner = async () => {
    if (!newDesignerName.trim()) {
      showToast('請輸入設計師名稱', 'error');
      return;
    }
    const pin = newDesignerPassword.trim();
    if (!editingDesignerId && (pin.length < 4 || pin.length > 6)) {
      showToast('新設計師密碼需為 4～6 碼', 'error');
      return;
    }
    if (editingDesignerId && pin && (pin.length < 4 || pin.length > 6)) {
      showToast('若要修改密碼，需為 4～6 碼', 'error');
      return;
    }

    setSettingsBusy(true);
    try {
      const action = editingDesignerId ? 'update_designer' : 'create_designer';
      const body = editingDesignerId
        ? {
            action,
            designerId: editingDesignerId,
            displayName: newDesignerName.trim(),
            ...(newDesignerPassword ? { password: newDesignerPassword } : {}),
          }
        : {
            action,
            storeId: settingsStoreId,
            displayName: newDesignerName.trim(),
            password: newDesignerPassword,
          };

      const { data, error } = await supabase.functions.invoke('manage-users', { body });
      if (error || data?.error) {
        showToast(data?.error || error?.message || '操作失敗', 'error');
        return;
      }

      await fetchDirectory();
      cancelEditDesigner();
      showToast(editingDesignerId ? '已更新設計師帳號與密碼' : '已成功建立設計師帳號');
    } finally {
      setSettingsBusy(false);
    }
  };

  const removeDesigner = async (designerId: string) => {
    setSettingsBusy(true);
    try {
      const { data, error } = await supabase.functions.invoke('manage-users', {
        body: { action: 'delete_designer', designerId },
      });
      if (error || data?.error) {
        showToast(data?.error || error?.message || '刪除失敗', 'error');
        return;
      }
      await fetchDirectory();
      showToast('已刪除設計師帳號');
    } finally {
      setSettingsBusy(false);
    }
  };

  const settingsStore = stores.find((s) => s.id === settingsStoreId);
  const settingsStoreDesigners = designers.filter((d) => d.store_id === settingsStoreId);
  const settingsSources = adSources;

  const saveSharedSources = async (updatedSources: string[]) => {
    const { error } = await supabase
      .from('stores')
      .update({ ad_sources: updatedSources })
      .in('id', stores.map((s) => s.id));
    if (error) {
      showToast(`更新失敗：${error.message}`, 'error');
      return false;
    }
    await fetchDirectory();
    return true;
  };

  const addSource = async () => {
    if (!newSourceInput.trim()) return;
    if (editingSourceIdx !== null) {
      const updated = [...settingsSources];
      updated[editingSourceIdx] = newSourceInput.trim();
      if (!(await saveSharedSources(updated))) return;
      setEditingSourceIdx(null);
      setNewSourceInput('');
      showToast('已更新廣告來源');
      return;
    }
    if (settingsSources.includes(newSourceInput.trim())) return;
    if (!(await saveSharedSources([...settingsSources, newSourceInput.trim()]))) return;
    setNewSourceInput('');
    showToast('已新增廣告來源');
  };

  const removeSource = async (idx: number) => {
    if (settingsSources.length <= 1) {
      showToast('至少需保留一個來源', 'error');
      return;
    }
    if (!(await saveSharedSources(settingsSources.filter((_, i) => i !== idx)))) return;
    showToast('已移除廣告來源');
  };

  const changeAdminPassword = async () => {
    const pin = newAdminPassword.trim();
    if (pin.length < 4 || pin.length > 6) {
      showToast('新管理員密碼需為 4～6 碼', 'error');
      return;
    }
    setSettingsBusy(true);
    try {
      const { data, error } = await supabase.functions.invoke('manage-users', {
        body: { action: 'change_admin_password', newPassword: newAdminPassword },
      });
      if (error || data?.error) {
        showToast(data?.error || error?.message || '修改密碼失敗', 'error');
        return;
      }
      setNewAdminPassword('');
      showToast('管理員密碼已更新');
    } finally {
      setSettingsBusy(false);
    }
  };

  if (authChecking) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-[#0b0b0b] text-neutral-400 text-sm">
        正在確認登入狀態...
      </div>
    );
  }

  // ==========================================
  // 1. Login Screen (Quiet Luxury & Burgundy Theme)
  // ==========================================
  if (!currentUser) {
    return (
      <div className="min-h-screen flex items-center justify-center p-4 bg-[#0b0b0b] text-neutral-100 font-sans">
        <div className="bg-[#141414] rounded-3xl shadow-2xl border border-neutral-800 max-w-md w-full p-6 sm:p-8 space-y-6 relative overflow-hidden">
          <div className="absolute -top-24 -right-24 w-48 h-48 bg-[#6b1d2f]/20 rounded-full blur-3xl pointer-events-none"></div>

          <div className="text-center space-y-2 relative z-10">
            <div className="w-14 h-14 rounded-2xl bg-[#6b1d2f] text-white flex items-center justify-center mx-auto shadow-lg border border-[#8a223c]/40">
              <i className="ph ph-scissors text-2xl"></i>
            </div>
            <h1 className="text-2xl font-bold tracking-tight text-neutral-100">AD LOG</h1>
            <p className="text-xs text-neutral-400">Quiet Luxury Salon Management System</p>
          </div>

          <div className="grid grid-cols-2 gap-2 p-1 bg-[#1a1a1a] rounded-xl border border-neutral-800 relative z-10">
            <button
              type="button"
              onClick={() => { setLoginRole('designer'); setLoginError(''); }}
              className={`py-2 text-sm font-bold rounded-lg transition ${loginRole === 'designer' ? 'bg-[#6b1d2f] text-white shadow-md' : 'text-neutral-400 hover:text-neutral-200'}`}
            >
              設計師登入
            </button>
            <button
              type="button"
              onClick={() => { setLoginRole('admin'); setLoginError(''); }}
              className={`py-2 text-sm font-bold rounded-lg transition ${loginRole === 'admin' ? 'bg-[#6b1d2f] text-white shadow-md' : 'text-neutral-400 hover:text-neutral-200'}`}
            >
              管理員登入
            </button>
          </div>

          <form onSubmit={handleLogin} className="space-y-4 relative z-10">
            {loginRole === 'designer' && (
              <>
                <div>
                  <label className="block text-xs font-bold text-neutral-300 mb-1.5">1. 選擇所屬店家</label>
                  <select
                    value={selectedStoreId}
                    onChange={(e) => setSelectedStoreId(e.target.value)}
                    className="w-full px-4 py-3 bg-[#1a1a1a] border border-neutral-800 rounded-xl text-sm font-medium text-neutral-100 focus:outline-none focus:border-[#6b1d2f]"
                  >
                    {stores.map((s) => (
                      <option key={s.id} value={s.id} className="bg-[#141414] text-neutral-100">
                        {s.name}
                      </option>
                    ))}
                  </select>
                </div>

                <div>
                  <label className="block text-xs font-bold text-neutral-300 mb-1.5">2. 選擇設計師名稱</label>
                  <select
                    value={selectedDesignerId}
                    onChange={(e) => setSelectedDesignerId(e.target.value)}
                    disabled={loginStoreDesigners.length === 0}
                    className="w-full px-4 py-3 bg-[#1a1a1a] border border-neutral-800 rounded-xl text-sm font-medium text-neutral-100 focus:outline-none focus:border-[#6b1d2f] disabled:opacity-50"
                  >
                    {loginStoreDesigners.length === 0 ? (
                      <option value="">此店家尚未建立設計師帳號</option>
                    ) : (
                      loginStoreDesigners.map((d) => (
                        <option key={d.id} value={d.id} className="bg-[#141414] text-neutral-100">
                          {d.display_name}
                        </option>
                      ))
                    )}
                  </select>
                </div>
              </>
            )}

            <div>
              <label className="block text-xs font-bold text-neutral-300 mb-1.5">
                {loginRole === 'designer' ? '3. 輸入登入密碼' : '管理員最高權限密碼'}
              </label>
              <input
                type="password"
                value={loginPassword}
                onChange={(e) => setLoginPassword(e.target.value)}
                placeholder="請輸入密碼"
                required
                className="w-full px-4 py-3 bg-[#1a1a1a] border border-neutral-800 rounded-xl text-sm tracking-widest font-bold text-neutral-100 focus:outline-none focus:border-[#6b1d2f]"
              />
            </div>

            {loginError && (
              <div className="text-xs text-rose-300 bg-rose-950/40 border border-rose-900/50 p-2.5 rounded-lg text-center font-medium">
                {loginError}
              </div>
            )}

            <button
              type="submit"
              disabled={loginSubmitting || (loginRole === 'designer' && loginStoreDesigners.length === 0)}
              className="w-full py-3.5 bg-[#6b1d2f] hover:bg-[#581525] disabled:opacity-50 text-white font-bold rounded-xl shadow-lg transition flex items-center justify-center gap-2 text-sm border border-[#8a223c]/40"
            >
              <i className="ph ph-sign-in text-lg"></i>
              <span>{loginSubmitting ? '登入驗證中...' : '進入系統（自動保持登入）'}</span>
            </button>
          </form>
        </div>
      </div>
    );
  }

  // ==========================================
  // 2. Main App Container
  // ==========================================
  const isAdmin = currentUser.role === 'admin';
  const storeNameMap = Object.fromEntries(stores.map((s) => [s.id, s.name]));
  const filterStoreDesigners = designers.filter((d) => filterStoreId === 'all' || d.store_id === filterStoreId);

  return (
    <div className="min-h-screen flex flex-col bg-[#0b0b0b] text-neutral-100 font-sans selection:bg-[#6b1d2f] selection:text-white">
      {/* Navbar */}
      <header className="bg-[#121212] border-b border-neutral-800/80 sticky top-0 z-30 shadow-xl backdrop-blur-md bg-opacity-90">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 h-16 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 rounded-xl bg-[#6b1d2f] text-white flex items-center justify-center shadow-md border border-[#8a223c]/40">
              <i className="ph ph-scissors text-xl"></i>
            </div>
            <div>
              <div className="flex items-center gap-2">
                <h1 className="text-base sm:text-lg font-bold text-neutral-100 tracking-tight">AD LOG</h1>
                <span className={`text-[11px] font-bold px-2.5 py-0.5 rounded-full border ${isAdmin ? 'bg-amber-950/50 text-amber-300 border-amber-800/50' : 'bg-[#6b1d2f]/20 text-rose-200 border-[#6b1d2f]/40'}`}>
                  {isAdmin ? '👑 總管理員模式' : `✂️ ${currentUser.storeName ? `${currentUser.storeName} · ` : ''}${currentUser.name}`}
                </span>
              </div>
              <p className="text-xs text-neutral-400 flex items-center gap-1.5">
                <span className="w-2 h-2 rounded-full bg-emerald-500 inline-block animate-pulse"></span>
                <span>{isAdmin ? '全分店數據總覽 · Supabase 雲端同步' : `僅顯示 ${currentUser.name} 個人業績 · 已保持登入`}</span>
              </p>
            </div>
          </div>

          <div className="flex items-center gap-2">
            {isAdmin && (
              <>
                <button
                  onClick={() => setIsAdUploadOpen(true)}
                  className="p-2 sm:px-3.5 sm:py-2 text-xs sm:text-sm font-bold text-white bg-[#6b1d2f] hover:bg-[#581525] rounded-xl shadow-lg transition flex items-center gap-1.5 border border-[#8a223c]/40"
                  title="上傳廣告數據"
                >
                  <i className="ph ph-upload-simple text-lg"></i>
                  <span className="hidden md:inline">上傳廣告數據</span>
                </button>

                <button
                  onClick={() => setIsSettingsOpen(true)}
                  className="p-2 sm:px-3 sm:py-2 text-xs sm:text-sm font-medium text-neutral-300 bg-[#18181b] hover:bg-[#27272a] border border-neutral-800 rounded-xl transition flex items-center gap-1.5"
                  title="管理分店、設計師帳密與廣告來源"
                >
                  <i className="ph ph-gear text-lg"></i>
                  <span className="hidden md:inline">系統設定</span>
                </button>

                <button
                  onClick={exportToXLSX}
                  className="p-2 sm:px-3.5 sm:py-2 text-xs sm:text-sm font-medium text-white bg-emerald-700 hover:bg-emerald-800 border border-emerald-600/40 rounded-xl shadow-sm transition flex items-center gap-1.5"
                  title="匯出 Excel 報表"
                >
                  <i className="ph ph-file-xls text-lg"></i>
                  <span className="hidden md:inline">匯出報表</span>
                </button>
              </>
            )}

            <button
              onClick={handleLogout}
              className="p-2 sm:px-3 sm:py-2 text-xs sm:text-sm font-medium text-neutral-400 hover:text-rose-300 bg-[#18181b] hover:bg-rose-950/30 border border-neutral-800 hover:border-rose-900/50 rounded-xl transition flex items-center gap-1"
              title="登出"
            >
              <i className="ph ph-sign-out text-lg"></i>
              <span className="hidden sm:inline">登出</span>
            </button>
          </div>
        </div>
      </header>

      {/* Main Content */}
      <main className="flex-1 max-w-7xl w-full mx-auto px-4 sm:px-6 lg:px-8 py-6 space-y-6">
        {/* Month & Filters Bar */}
        <div className="bg-[#141414] p-4 rounded-2xl border border-neutral-800/80 shadow-xl flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2">
            <i className="ph ph-calendar-blank text-[#9f3149] text-xl"></i>
            <span className="text-sm font-bold text-neutral-200">結算與檢視月份：</span>
            <input
              type="month"
              value={selectedMonth || new Date().toISOString().slice(0, 7)}
              onChange={(e) => setSelectedMonth(e.target.value || new Date().toISOString().slice(0, 7))}
              className="px-3 py-1.5 bg-[#6b1d2f] border border-neutral-800 rounded-xl text-sm font-bold text-neutral-100 focus:outline-none focus:border-[#6b1d2f]"
            />
          </div>

          {isAdmin && (
            <div className="flex flex-wrap items-center gap-2">
              <select
                value={filterStoreId}
                onChange={(e) => {
                  setFilterStoreId(e.target.value);
                  setFilterDesignerId('all');
                }}
                className="px-3 py-1.5 bg-[#1a1a1a] border border-neutral-800 rounded-xl text-xs sm:text-sm text-neutral-200 focus:outline-none focus:border-[#6b1d2f]"
              >
                <option value="all" className="bg-[#141414]">所有店家</option>
                {stores.map((s) => (
                  <option key={s.id} value={s.id} className="bg-[#141414]">{s.name}</option>
                ))}
              </select>

              <select
                value={filterDesignerId}
                onChange={(e) => setFilterDesignerId(e.target.value)}
                className="px-3 py-1.5 bg-[#1a1a1a] border border-neutral-800 rounded-xl text-xs sm:text-sm text-neutral-200 focus:outline-none focus:border-[#6b1d2f]"
              >
                <option value="all" className="bg-[#141414]">所有設計師</option>
                {filterStoreDesigners.map((d) => (
                  <option key={d.id} value={d.id} className="bg-[#141414]">
                    {filterStoreId === 'all' && d.store_id ? `${storeNameMap[d.store_id] || ''} - ${d.display_name}` : d.display_name}
                  </option>
                ))}
              </select>

              <select
                value={filterSource}
                onChange={(e) => setFilterSource(e.target.value)}
                className="px-3 py-1.5 bg-[#1a1a1a] border border-neutral-800 rounded-xl text-xs sm:text-sm text-neutral-200 focus:outline-none focus:border-[#6b1d2f]"
              >
                <option value="all" className="bg-[#141414]">所有廣告來源</option>
                {adSources.map((s) => <option key={s} value={s} className="bg-[#141414]">{s}</option>)}
              </select>
            </div>
          )}
        </div>

        {/* Top KPI Cards */}
        <section className="grid grid-cols-2 lg:grid-cols-4 gap-3 sm:gap-4">
          <div className="bg-[#141414] p-4 sm:p-5 rounded-2xl border border-neutral-800/80 shadow-xl flex flex-col justify-between">
            <div className="flex items-center justify-between text-neutral-400 mb-2">
              <span className="text-xs sm:text-sm font-medium">{selectedMonth ? `${selectedMonth} 總業績` : '全部歷史總業績'}</span>
              <div className="w-8 h-8 rounded-lg bg-[#6b1d2f]/20 text-rose-300 flex items-center justify-center border border-[#6b1d2f]/30">
                <i className="ph ph-currency-dollar text-lg"></i>
              </div>
            </div>
            <div className="text-xl sm:text-2xl lg:text-3xl font-bold text-neutral-100">${totalRev.toLocaleString()}</div>
            <div className="text-xs text-neutral-400 mt-1">廣告客業績: ${adRev.toLocaleString()} ({adRecords.length} 筆)</div>
          </div>

          <div className="bg-[#141414] p-4 sm:p-5 rounded-2xl border border-neutral-800/80 shadow-xl flex flex-col justify-between">
            <div className="flex items-center justify-between text-neutral-400 mb-2">
              <span className="text-xs sm:text-sm font-medium">來客數 / 客單價</span>
              <div className="w-8 h-8 rounded-lg bg-blue-950/50 text-blue-300 flex items-center justify-center border border-blue-900/40">
                <i className="ph ph-users text-lg"></i>
              </div>
            </div>
            <div className="text-xl sm:text-2xl lg:text-3xl font-bold text-neutral-100">{totalCustomers} <span className="text-sm font-normal text-neutral-400">位</span></div>
            <div className="text-xs text-emerald-400 font-medium mt-1">平均客單價: ${avgTicket.toLocaleString()}</div>
          </div>

          <div className="bg-[#141414] p-4 sm:p-5 rounded-2xl border border-neutral-800/80 shadow-xl flex flex-col justify-between">
            <div className="flex items-center justify-between text-neutral-400 mb-2">
              <span className="text-xs sm:text-sm font-medium">廣告私訊與成本</span>
              <div className="w-8 h-8 rounded-lg bg-purple-950/50 text-purple-300 flex items-center justify-center border border-purple-900/40">
                <i className="ph ph-chat-circle-dots text-lg"></i>
              </div>
            </div>
            <div className="text-xl sm:text-2xl lg:text-3xl font-bold text-neutral-100">{totalMessages} <span className="text-sm font-normal text-neutral-400">則</span></div>
            <div className="text-xs text-neutral-400 mt-1">單則私訊成本: {totalMessages > 0 ? `$${costPerMsg.toLocaleString()} (稅前)` : '尚未結算'}</div>
          </div>

          <div className="bg-[#141414] p-4 sm:p-5 rounded-2xl border border-neutral-800/80 shadow-xl flex flex-col justify-between relative overflow-hidden">
            <div className="flex items-center justify-between text-neutral-400 mb-2">
              <span className="text-xs sm:text-sm font-medium">廣告投報率 (ROAS)</span>
              <div className="w-8 h-8 rounded-lg bg-amber-950/50 text-amber-300 flex items-center justify-center border border-amber-900/40">
                <i className="ph ph-chart-line-up text-lg"></i>
              </div>
            </div>
            <div className="text-xl sm:text-2xl lg:text-3xl font-bold text-rose-300">{roas !== '-' ? `${roas} 倍` : '-'}</div>
            <div className="text-xs text-neutral-400 mt-1">稅後花費(×1.05): ${Math.round(totalSpendAfterTax).toLocaleString()}</div>
          </div>
        </section>

        {/* Content Layout */}
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-6 items-start">
          {/* Left: New Record Form */}
          <section className="lg:col-span-4 bg-[#141414] rounded-2xl border border-neutral-800/80 shadow-xl overflow-hidden">
            <div className="bg-[#1b1b1b] border-b border-neutral-800 px-5 py-4 text-white flex items-center justify-between">
              <div className="flex items-center gap-2">
                <i className="ph ph-plus-circle text-xl text-rose-400"></i>
                <h2 className="font-bold text-base text-neutral-100">新增消費與約客登錄</h2>
              </div>
              <span className="text-xs bg-[#6b1d2f]/30 border border-[#6b1d2f]/50 px-2.5 py-1 rounded-full text-rose-200">
                {isAdmin ? '代客/指定登錄' : `鎖定：${currentUser.name}`}
              </span>
            </div>

            <form onSubmit={handleRecordSubmit} className="p-5 space-y-4">
              {isAdmin && (
                <div>
                  <label className="block text-xs font-semibold text-neutral-300 mb-1">選擇店家 *</label>
                  <select
                    value={formStoreId}
                    onChange={(e) => setFormStoreId(e.target.value)}
                    required
                    className="w-full px-3 py-2.5 bg-[#1a1a1a] border border-neutral-800 rounded-xl text-sm text-neutral-100 focus:outline-none focus:border-[#6b1d2f] transition"
                  >
                    {stores.map((s) => (
                      <option key={s.id} value={s.id} className="bg-[#141414]">{s.name}</option>
                    ))}
                  </select>
                </div>
              )}

              <div className="grid grid-cols-2 gap-3">
                <div>
                  <label className="block text-xs font-semibold text-neutral-300 mb-1">消費日期 *</label>
                  <input
                    type="date"
                    value={formDate}
                    onChange={(e) => setFormDate(e.target.value)}
                    required
                    className="w-full px-3 py-2.5 bg-[#1a1a1a] border border-neutral-800 rounded-xl text-sm text-neutral-100 focus:outline-none focus:border-[#6b1d2f] transition"
                  />
                </div>
                <div>
                  <label className="block text-xs font-semibold text-neutral-300 mb-1">負責設計師 *</label>
                  {isAdmin ? (
                    <select
                      value={formDesignerId}
                      onChange={(e) => setFormDesignerId(e.target.value)}
                      required
                      className="w-full px-3 py-2.5 bg-[#1a1a1a] border border-neutral-800 rounded-xl text-sm font-bold text-neutral-100 focus:outline-none focus:border-[#6b1d2f] transition"
                    >
                      {formStoreDesigners.length === 0 ? (
                        <option value="">尚無設計師</option>
                      ) : (
                        formStoreDesigners.map((d) => (
                          <option key={d.id} value={d.id} className="bg-[#141414] text-neutral-100">{d.display_name}</option>
                        ))
                      )}
                    </select>
                  ) : (
                    <input
                      type="text"
                      value={currentUser.name}
                      disabled
                      className="w-full px-3 py-2.5 bg-[#151515] border border-neutral-800 rounded-xl text-sm font-bold text-neutral-300 opacity-80"
                    />
                  )}
                </div>
              </div>

              <div>
                <label className="block text-xs font-semibold text-neutral-300 mb-1">客戶屬性 *</label>
                <select
                  value={formType}
                  onChange={(e) => setFormType(e.target.value)}
                  className="w-full px-3 py-2.5 bg-[#1a1a1a] border border-neutral-800 rounded-xl text-sm text-neutral-100 focus:outline-none focus:border-[#6b1d2f] transition"
                >
                  <option value="廣告客" className="bg-[#141414]">✨ 廣告客</option>
                  <option value="指定回流" className="bg-[#141414]">🔄 指定回流</option>
                </select>
              </div>

              <div>
                <label className="block text-xs font-semibold text-neutral-300 mb-1.5">客戶年齡區間 *</label>
                <div className="grid grid-cols-5 gap-1.5">
                  {AGE_GROUPS.map((age) => (
                    <label key={age} className="cursor-pointer">
                      <input
                        type="radio"
                        name="customer-age"
                        value={age}
                        checked={formAge === age}
                        onChange={() => setFormAge(age)}
                        className="peer sr-only"
                      />
                      <div className="text-center py-2 px-1 rounded-xl border border-neutral-800 bg-[#1a1a1a] text-[11px] font-medium text-neutral-400 peer-checked:bg-[#6b1d2f] peer-checked:text-white peer-checked:border-[#8a223c] transition">
                        {age.replace('歲', '')}
                      </div>
                    </label>
                  ))}
                </div>
              </div>

              <div>
                <label className="block text-xs font-semibold text-neutral-300 mb-1">廣告約客來源 *</label>
                <select
                  value={formSource}
                  onChange={(e) => setFormSource(e.target.value)}
                  required
                  className="w-full px-3 py-2.5 bg-[#1a1a1a] border border-neutral-800 rounded-xl text-sm text-neutral-100 focus:outline-none focus:border-[#6b1d2f] transition"
                >
                  {adSources.map((s) => <option key={s} value={s} className="bg-[#141414]">{s}</option>)}
                </select>
              </div>

              <div>
                <label className="block text-xs font-semibold text-neutral-300 mb-1.5">消費項目 (可複選) *</label>
                <div className="flex flex-wrap gap-1.5 mb-2">
                  {SERVICE_TAGS.map((tag) => {
                    const active = formServices.includes(tag);
                    return (
                      <button
                        key={tag}
                        type="button"
                        onClick={() => toggleServiceTag(tag)}
                        className={`px-3 py-1.5 rounded-lg text-xs font-medium border transition ${active ? 'bg-[#6b1d2f] text-white border-[#8a223c]' : 'bg-[#1a1a1a] text-neutral-300 border-neutral-800 hover:bg-[#222]'}`}
                      >
                        {tag}
                      </button>
                    );
                  })}
                </div>
                <input
                  type="text"
                  value={formServices}
                  onChange={(e) => setFormServices(e.target.value)}
                  placeholder="點選上方標籤或自行輸入..."
                  required
                  className="w-full px-3 py-2 bg-[#1a1a1a] border border-neutral-800 rounded-xl text-sm text-neutral-100 focus:outline-none focus:border-[#6b1d2f] transition"
                />
              </div>

              <div>
                <label className="block text-xs font-semibold text-neutral-300 mb-1">實收金額 (NT$) *</label>
                <div className="relative">
                  <span className="absolute left-3.5 top-2.5 text-neutral-500 font-bold">$</span>
                  <input
                    type="number"
                    value={formAmount}
                    onChange={(e) => setFormAmount(e.target.value)}
                    min="0"
                    step="1"
                    placeholder="請輸入實收金額"
                    required
                    className="w-full pl-8 pr-4 py-2.5 bg-[#1a1a1a] border border-neutral-800 rounded-xl text-base font-bold text-neutral-100 focus:outline-none focus:border-[#6b1d2f] transition"
                  />
                </div>
              </div>

              <div>
                <label className="block text-xs font-semibold text-neutral-300 mb-1">備註說明 (選填)</label>
                <input
                  type="text"
                  value={formNote}
                  onChange={(e) => setFormNote(e.target.value)}
                  placeholder="例如：IG私訊預約優惠、加購護髮..."
                  className="w-full px-3 py-2 bg-[#1a1a1a] border border-neutral-800 rounded-xl text-sm text-neutral-100 focus:outline-none focus:border-[#6b1d2f] transition"
                />
              </div>

              <button
                type="submit"
                className="w-full py-3.5 px-4 bg-[#6b1d2f] hover:bg-[#581525] active:bg-[#4a111e] text-white font-bold rounded-xl shadow-lg transition flex items-center justify-center gap-2 text-sm border border-[#8a223c]/40"
              >
                <i className="ph ph-check-circle text-lg"></i>
                確認登錄消費紀錄
              </button>
            </form>
          </section>

          {/* Right: Analytics & Records Table */}
          <section className="lg:col-span-8 space-y-6">
            {/* ROAS Table */}
            <div className="bg-[#141414] rounded-2xl border border-neutral-800/80 shadow-xl overflow-hidden">
              <div className="px-5 py-4 bg-[#1b1b1b] border-b border-neutral-800 text-white flex flex-wrap items-center justify-between gap-3">
                <div className="flex items-center gap-2">
                  <i className="ph ph-chart-bar text-xl text-rose-400"></i>
                  <h3 className="font-bold text-base text-neutral-100">設計師廣告成效與投報率結算表</h3>
                </div>

                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    onClick={() => setActiveAdPlatform('meta')}
                    className={`px-3 py-1.5 text-xs font-bold rounded-xl transition ${activeAdPlatform === 'meta' ? 'bg-[#6b1d2f] text-white shadow-md border border-[#8a223c]' : 'bg-[#1a1a1a] text-neutral-400 hover:text-neutral-200 border border-neutral-800'}`}
                  >
                    Meta 廣告分析
                  </button>
                  <button
                    type="button"
                    onClick={() => setActiveAdPlatform('google')}
                    className={`px-3 py-1.5 text-xs font-bold rounded-xl transition ${activeAdPlatform === 'google' ? 'bg-[#6b1d2f] text-white shadow-md border border-[#8a223c]' : 'bg-[#1a1a1a] text-neutral-400 hover:text-neutral-200 border border-neutral-800'}`}
                  >
                    Google 廣告分析
                  </button>
                </div>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="bg-[#191919] text-neutral-400 text-xs border-b border-neutral-800">
                      <th className="py-3 px-4 font-semibold">設計師</th>
                      <th className="py-3 px-4 font-semibold text-right">廣告私訊數</th>
                      <th className="py-3 px-4 font-semibold text-right">私訊成本 (稅前)</th>
                      <th className="py-3 px-4 font-semibold text-right">稅後廣告費 (×1.05)</th>
                      <th className="py-3 px-4 font-semibold text-right">廣告約客業績</th>
                      <th className="py-3 px-4 font-semibold text-right">廣告約客數</th>
                      <th className="py-3 px-4 font-semibold text-right">私訊轉換率</th>
                      <th className="py-3 px-4 font-semibold text-right">投報率</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-neutral-800/60 text-sm text-neutral-200">
                    {(() => {
                      const rowsToShow = isAdmin
                        ? filterStoreDesigners.filter((d) => filterDesignerId === 'all' || d.id === filterDesignerId)
                        : [{ id: currentUser.id, display_name: currentUser.name, store_id: currentUser.storeId }];

                      return rowsToShow.map((d) => {
                        const dRecs = records.filter(
                          (r) =>
                            r.designer_id === d.id &&
                            r.type === '廣告客' &&
                            (!selectedMonth || (r.date || '').startsWith(selectedMonth))
                        );
                        const dRev = dRecs.reduce((sum, r) => sum + (Number(r.amount) || 0), 0);
                        const metrics = adMetrics.filter(
                          (m) =>
                            m.designer_id === d.id &&
                            (!selectedMonth || m.month === selectedMonth) &&
                            (m.platform || 'meta') === activeAdPlatform
                        );
                        const msgs = metrics.reduce((sum, m) => sum + (Number(m.messages) || 0), 0);
                        const spendAfter = Math.round(metrics.reduce((sum, m) => sum + (Number(m.spendAfterTax) || 0), 0));

                        const spendPre = metrics.reduce((sum, m) => sum + (Number(m.spendPreTax) || 0), 0);
                        const costMsg = msgs > 0 ? `$${costPerMessage(spendPre, msgs)}` : '-';
                        const convRate = msgs > 0 ? `${((dRecs.length / msgs) * 100).toFixed(1)}%` : '-';
                        const roasVal = spendAfter > 0 ? `${(dRev / spendAfter).toFixed(2)}x` : '-';
                        const roasColor = spendAfter > 0 && dRev / spendAfter >= 3 ? 'text-emerald-400 font-bold' : 'text-rose-300 font-bold';
                        const label =
                          isAdmin && filterStoreId === 'all' && d.store_id
                            ? `${storeNameMap[d.store_id] || ''} · ${d.display_name}`
                            : d.display_name;

                        return (
                          <tr key={d.id} className="hover:bg-neutral-900/60 transition">
                            <td className="py-3 px-4 font-bold text-neutral-100">{label}</td>
                            <td className="py-3 px-4 text-right text-neutral-300">{msgs > 0 ? `${msgs} 則` : '-'}</td>
                            <td className="py-3 px-4 text-right text-neutral-400">{costMsg}</td>
                            <td className="py-3 px-4 text-right font-medium text-neutral-200">{spendAfter > 0 ? `$${spendAfter.toLocaleString()}` : '-'}</td>
                            <td className="py-3 px-4 text-right font-bold text-neutral-100">${dRev.toLocaleString()}</td>
                            <td className="py-3 px-4 text-right font-medium text-neutral-200">{dRecs.length} 位</td>
                            <td className="py-3 px-4 text-right text-neutral-400">{convRate}</td>
                            <td className={`py-3 px-4 text-right ${roasColor}`}>{roasVal}</td>
                          </tr>
                        );
                      });
                    })()}
                  </tbody>
                </table>
              </div>
            </div>

            {/* Admin Charts Grid */}
            {isAdmin && (
              <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                <div className="bg-[#141414] p-5 rounded-2xl border border-neutral-800/80 shadow-xl">
                  <div className="flex items-center justify-between mb-4">
                    <h3 className="font-bold text-neutral-200 text-sm flex items-center gap-1.5">
                      <i className="ph ph-user-focus text-rose-400 text-lg"></i>
                      客群年齡層分佈統計
                    </h3>
                    <span className="text-xs text-neutral-500">人數 / 佔比</span>
                  </div>
                  <div className="space-y-3">
                    {AGE_GROUPS.map((age) => {
                      const groupRecs = filteredRecords.filter((r) => r.age === age);
                      const count = groupRecs.length;
                      const rev = groupRecs.reduce((sum, r) => sum + (Number(r.amount) || 0), 0);
                      const pct = totalCustomers > 0 ? Math.round((count / totalCustomers) * 100) : 0;
                      return (
                        <div key={age}>
                          <div className="flex justify-between text-xs mb-1">
                            <span className="font-bold text-neutral-300">{age}</span>
                            <span className="text-neutral-400">{count} 位 ({pct}%) · <strong className="text-neutral-200">${rev.toLocaleString()}</strong></span>
                          </div>
                          <div className="w-full bg-[#1b1b1b] rounded-full h-2 overflow-hidden border border-neutral-800">
                            <div className="bg-[#6b1d2f] h-2 rounded-full transition-all duration-500" style={{ width: `${pct}%` }}></div>
                          </div>
                        </div>
                      );
                    })}
                  </div>
                </div>

                <div className="bg-[#141414] p-5 rounded-2xl border border-neutral-800/80 shadow-xl">
                  <div className="flex items-center justify-between mb-4">
                    <h3 className="font-bold text-neutral-200 text-sm flex items-center gap-1.5">
                      <i className="ph ph-megaphone text-blue-400 text-lg"></i>
                      廣告約客來源業績
                    </h3>
                    <span className="text-xs text-neutral-500">來客數 / 總業績</span>
                  </div>
                  <div className="space-y-3 max-h-56 overflow-y-auto pr-1">
                    {(() => {
                      const map: Record<string, { count: number; rev: number }> = {};
                      filteredRecords.forEach((r) => {
                        const src = r.source || '其他';
                        if (!map[src]) map[src] = { count: 0, rev: 0 };
                        map[src].count += 1;
                        map[src].rev += Number(r.amount) || 0;
                      });
                      const sorted = Object.entries(map).sort((a, b) => b[1].rev - a[1].rev);
                      const maxRev = sorted.length > 0 ? sorted[0][1].rev : 1;

                      if (sorted.length === 0) {
                        return <p className="text-xs text-neutral-500 text-center py-6">尚無數據</p>;
                      }

                      return sorted.map(([src, data]) => {
                        const pct = Math.round((data.rev / maxRev) * 100);
                        return (
                          <div key={src}>
                            <div className="flex justify-between text-xs mb-1">
                              <span className="font-bold text-neutral-300">{src}</span>
                              <span className="text-neutral-400">{data.count} 客 · <strong className="text-neutral-200">${data.rev.toLocaleString()}</strong></span>
                            </div>
                            <div className="w-full bg-[#1b1b1b] rounded-full h-2 overflow-hidden border border-neutral-800">
                              <div className="bg-indigo-600 h-2 rounded-full transition-all duration-500" style={{ width: `${pct}%` }}></div>
                            </div>
                          </div>
                        );
                      });
                    })()}
                  </div>
                </div>
              </div>
            )}

            {/* Consumption Records Table */}
            <div className="bg-[#141414] rounded-2xl border border-neutral-800/80 shadow-xl overflow-hidden">
              <div className="px-5 py-4 bg-[#1b1b1b] border-b border-neutral-800 flex flex-wrap items-center justify-between gap-2">
                <button
                  type="button"
                  onClick={() => {
                    if (isRecordsOpen) setSearchQuery('');
                    setIsRecordsOpen(!isRecordsOpen);
                  }}
                  aria-expanded={isRecordsOpen}
                  className="flex items-center gap-2 py-1 text-left"
                >
                  <i className={`ph ${isRecordsOpen ? 'ph-caret-down' : 'ph-caret-right'} text-neutral-400`}></i>
                  <h3 className="font-bold text-neutral-100 text-base">
                    {isAdmin ? '消費登錄明細表' : `${currentUser.name} 的消費登錄明細`}
                  </h3>
                  <span className="text-xs font-semibold bg-[#1a1a1a] border border-neutral-800 text-neutral-300 px-2.5 py-0.5 rounded-full">
                    {filteredRecords.length} 筆
                  </span>
                  <span className="text-xs text-neutral-400">{isRecordsOpen ? '收合' : '點按展開'}</span>
                </button>
                {isRecordsOpen && (
                <div className="relative w-full sm:w-56">
                  <i className="ph ph-magnifying-glass absolute left-3 top-2.5 text-neutral-500"></i>
                  <input
                    type="text"
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    placeholder="搜尋項目或備註..."
                    className="w-full pl-9 pr-3 py-1.5 bg-[#1a1a1a] border border-neutral-800 rounded-xl text-xs text-neutral-100 focus:outline-none focus:border-[#6b1d2f]"
                  />
                </div>
                )}
              </div>

              {isRecordsOpen && (
              <>
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="bg-[#191919] text-neutral-400 text-xs uppercase tracking-wider border-b border-neutral-800">
                      <th className="py-3 px-4 font-semibold">日期</th>
                      {isAdmin && <th className="py-3 px-4 font-semibold">店家 / 設計師</th>}
                      <th className="py-3 px-4 font-semibold">年齡 / 屬性</th>
                      <th className="py-3 px-4 font-semibold">廣告來源</th>
                      <th className="py-3 px-4 font-semibold">消費項目</th>
                      <th className="py-3 px-4 font-semibold text-right">實收金額</th>
                      <th className="py-3 px-4 font-semibold text-center">操作</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-neutral-800/60 text-sm text-neutral-200">
                    {filteredRecords.map((r) => {
                      const typeBadge =
                        r.type === '廣告客'
                          ? 'bg-emerald-950/50 text-emerald-300 border-emerald-900/60'
                          : r.type === '指定回流'
                            ? 'bg-blue-950/50 text-blue-300 border-blue-900/60'
                            : 'bg-neutral-800/50 text-neutral-300 border-neutral-700/60';

                      return (
                        <tr key={r.id} className="hover:bg-neutral-900/60 transition">
                          <td className="py-3.5 px-4 text-xs font-medium text-neutral-400 whitespace-nowrap">{r.date}</td>
                          {isAdmin && (
                            <td className="py-3.5 px-4 whitespace-nowrap">
                              <div className="text-[11px] text-neutral-400">{storeNameMap[r.store_id] || ''}</div>
                              <div className="font-bold text-neutral-100">{r.designer}</div>
                            </td>
                          )}
                          <td className="py-3.5 px-4">
                            <div className="flex items-center gap-1.5">
                              <span className="text-[11px] px-1.5 py-0.5 rounded bg-[#1f1f1f] text-neutral-300 border border-neutral-800 font-medium">{r.age || '未填'}</span>
                              <span className={`text-[11px] px-1.5 py-0.5 rounded border ${typeBadge}`}>{r.type}</span>
                            </div>
                          </td>
                          <td className="py-3.5 px-4 text-xs text-neutral-300">{r.source}</td>
                          <td className="py-3.5 px-4">
                            <div className="text-xs font-medium text-neutral-200">{r.services}</div>
                            {r.note && <div className="text-[11px] text-neutral-500 mt-0.5">{r.note}</div>}
                          </td>
                          <td className="py-3.5 px-4 text-right font-bold text-neutral-100 whitespace-nowrap">${(Number(r.amount) || 0).toLocaleString()}</td>
                          <td className="py-3.5 px-4 text-center">
                            <button
                              onClick={() => setDeleteTargetId(r.id)}
                              className="p-1.5 text-neutral-500 hover:text-rose-400 hover:bg-rose-950/40 rounded-lg transition"
                              title="刪除紀錄"
                            >
                              <i className="ph ph-trash text-base"></i>
                            </button>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>

              {filteredRecords.length === 0 && (
                <div className="py-12 px-4 text-center">
                  <div className="w-14 h-14 rounded-full bg-[#1b1b1b] text-neutral-600 flex items-center justify-center mx-auto mb-3 border border-neutral-800">
                    <i className="ph ph-clipboard-text text-2xl"></i>
                  </div>
                  <p className="text-neutral-400 font-medium text-sm">目前沒有符合條件的消費紀錄</p>
                  <p className="text-neutral-500 text-xs mt-1">請從左側表單新增消費登錄，數據將即時同步至 Supabase。</p>
                </div>
              )}
              </>
              )}
            </div>
          </section>
        </div>
      </main>

      {/* ==========================================
           3. Excel Ad Upload Modal
           ========================================== */}
      {isAdUploadOpen && (
        <div className="fixed inset-0 bg-black/80 backdrop-blur-md z-50 flex items-center justify-center p-4">
          <div className="bg-[#141414] rounded-3xl max-w-2xl w-full shadow-2xl border border-neutral-800 overflow-hidden flex flex-col max-h-[90vh]">
            <div className="px-6 py-4 bg-[#1b1b1b] border-b border-neutral-800 text-white flex items-center justify-between">
              <div className="flex items-center gap-2">
                <i className="ph ph-file-xls text-2xl text-rose-400"></i>
                <div>
                  <h3 className="font-bold text-base text-neutral-100">上傳每月廣告數據報表 (.xlsx)</h3>
                  <p className="text-xs text-neutral-400">依廣告名稱中的設計師名稱自動歸到所屬分店，計算稅後金額 (×1.05) 與 ROAS</p>
                </div>
              </div>
              <button onClick={() => setIsAdUploadOpen(false)} className="text-neutral-400 hover:text-white transition">
                <i className="ph ph-x text-xl"></i>
              </button>
            </div>

            <div className="p-6 space-y-5 overflow-y-auto flex-1">
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                <div>
                  <label className="block text-xs font-bold text-neutral-300 mb-1.5">1. 廣告平台 *</label>
                  <div className="grid grid-cols-2 gap-2">
                    <button
                      type="button"
                      onClick={() => setUploadPlatform('meta')}
                      className={`py-2 px-2.5 text-xs font-bold rounded-xl border transition ${uploadPlatform === 'meta' ? 'bg-[#6b1d2f] text-white border-[#8a223c]' : 'bg-[#1a1a1a] text-neutral-300 border-neutral-800'}`}
                    >
                      Meta
                    </button>
                    <button
                      type="button"
                      onClick={() => setUploadPlatform('google')}
                      className={`py-2 px-2.5 text-xs font-bold rounded-xl border transition ${uploadPlatform === 'google' ? 'bg-[#6b1d2f] text-white border-[#8a223c]' : 'bg-[#1a1a1a] text-neutral-300 border-neutral-800'}`}
                    >
                      Google
                    </button>
                  </div>
                </div>
                <div>
                  <label className="block text-xs font-bold text-neutral-300 mb-1.5">2. 歸屬月份 *</label>
                  <input
                    type="month"
                    value={uploadMonth}
                    onChange={(e) => setUploadMonth(e.target.value)}
                    className="w-full px-3.5 py-2.5 bg-[#1a1a1a] border border-neutral-800 rounded-xl text-sm font-bold text-neutral-100 focus:outline-none focus:border-[#6b1d2f]"
                  />
                </div>
              </div>

              <div>
                <label className="block text-xs font-bold text-neutral-300 mb-1.5">3. 選擇廣告報表 (.xlsx) *</label>
                <input
                  type="file"
                  accept=".xlsx, .xls"
                  onChange={handleFileUpload}
                  className="w-full text-xs text-neutral-400 file:mr-3 file:py-2 file:px-4 file:rounded-xl file:border-0 file:text-xs file:font-bold file:bg-[#6b1d2f] file:text-white hover:file:bg-[#581525] cursor-pointer border border-neutral-800 rounded-xl p-1 bg-[#1a1a1a]"
                />
              </div>

              {ambiguousAds.length > 0 && (
                <div className="text-xs bg-amber-950/60 border border-amber-900/60 text-amber-300 p-3 rounded-xl">
                  以下廣告對到多位設計師，未計入。請在廣告名稱加上分店名稱，或只保留一位設計師名稱：
                  {ambiguousAds.map((title, i) => <div key={i} className="mt-1 break-all">{title}</div>)}
                </div>
              )}

              {parsedPreview.length > 0 && (
                <div className="space-y-3">
                  <div className="flex items-center justify-between">
                    <h4 className="text-sm font-bold text-neutral-200 flex items-center gap-1.5">
                      <i className="ph ph-check-circle text-emerald-400 text-lg"></i>
                      解析結果預覽 (已自動 ×1.05 營業稅)
                    </h4>
                    {ignoredCount > 0 && (
                      <span className="text-xs text-neutral-400">已忽略 {ignoredCount} 列未含設計師名稱</span>
                    )}
                  </div>

                  <div className="overflow-x-auto border border-neutral-800 rounded-xl">
                    <table className="w-full text-left border-collapse text-xs">
                      <thead>
                        <tr className="bg-[#191919] text-neutral-400 border-b border-neutral-800">
                          <th className="py-2.5 px-3 font-bold">歸屬設計師</th>
                          <th className="py-2.5 px-3 font-bold text-right">廣告私訊數</th>
                          <th className="py-2.5 px-3 font-bold text-right">稅前花費</th>
                          <th className="py-2.5 px-3 font-bold text-right text-rose-300">稅後花費 (×1.05)</th>
                          <th className="py-2.5 px-3 font-bold text-right">私訊成本 (稅前)</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-neutral-800 text-neutral-200">
                        {parsedPreview.map((item, i) => {
                          const afterTax = Math.round(item.spendAfterTax);
                          const cpm = item.messages > 0 ? `$${costPerMessage(item.spendPreTax, item.messages)}` : '-';
                          return (
                            <tr key={i} className="hover:bg-neutral-900/60">
                              <td className="py-2.5 px-3 font-bold text-neutral-100">
                                <div className="text-[11px] font-normal text-neutral-400">{storeNameMap[item.storeId] || ''}</div>
                                {item.designer}
                              </td>
                              <td className="py-2.5 px-3 text-right">{item.messages} 則</td>
                              <td className="py-2.5 px-3 text-right text-neutral-400">${Math.round(item.spendPreTax).toLocaleString()}</td>
                              <td className="py-2.5 px-3 text-right font-bold text-rose-300">${afterTax.toLocaleString()}</td>
                              <td className="py-2.5 px-3 text-right font-medium text-neutral-300">{cpm}</td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}
            </div>

            <div className="px-6 py-4 bg-[#1b1b1b] border-t border-neutral-800 flex justify-end gap-3">
              <button
                onClick={() => setIsAdUploadOpen(false)}
                className="px-4 py-2 bg-[#1a1a1a] border border-neutral-800 hover:bg-[#222] text-neutral-300 text-sm font-medium rounded-xl transition"
              >
                取消
              </button>
              <button
                onClick={confirmAdImport}
                disabled={parsedPreview.length === 0}
                className="px-5 py-2 bg-[#6b1d2f] hover:bg-[#581525] disabled:opacity-40 text-white text-sm font-bold rounded-xl shadow-lg transition flex items-center gap-1.5 border border-[#8a223c]/40"
              >
                <i className="ph ph-cloud-arrow-up text-lg"></i>
                確認寫入並結算當月數據
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ==========================================
           4. Settings Modal (Multi-Store, Designer Accounts & Admin Password)
           ========================================== */}
      {isSettingsOpen && (
        <div className="fixed inset-0 bg-black/80 backdrop-blur-md z-50 flex items-center justify-center p-4">
          <div className="bg-[#141414] rounded-3xl max-w-lg w-full shadow-2xl border border-neutral-800 overflow-hidden flex flex-col max-h-[88vh]">
            <div className="px-6 py-4 bg-[#1b1b1b] border-b border-neutral-800 text-white flex items-center justify-between">
              <h3 className="font-bold text-base flex items-center gap-2 text-neutral-100">
                <i className="ph ph-sliders text-lg text-rose-400"></i>
                系統設定：分店、設計師帳密與密碼管理
              </h3>
              <button onClick={() => setIsSettingsOpen(false)} className="text-neutral-400 hover:text-white transition">
                <i className="ph ph-x text-xl"></i>
              </button>
            </div>

            <div className="p-6 space-y-6 overflow-y-auto">
              {/* Store management */}
              <div>
                <label className="block text-sm font-bold text-neutral-200 mb-2">分店管理</label>
                <div className="flex gap-2 mb-3">
                  <input
                    type="text"
                    value={newStoreName}
                    onChange={(e) => setNewStoreName(e.target.value)}
                    placeholder="輸入新分店名稱 (如: 台北忠孝店)"
                    className="flex-1 px-3 py-2 bg-[#1a1a1a] border border-neutral-800 rounded-xl text-sm text-neutral-100 focus:outline-none focus:border-[#6b1d2f]"
                  />
                  <button
                    type="button"
                    disabled={settingsBusy}
                    onClick={addStore}
                    className="px-4 py-2 bg-[#6b1d2f] hover:bg-[#581525] disabled:opacity-50 text-white text-sm font-bold rounded-xl transition border border-[#8a223c]/40 whitespace-nowrap"
                  >
                    新增分店
                  </button>
                </div>

                <div className="flex items-center gap-2">
                  <span className="text-xs text-neutral-400 whitespace-nowrap">目前編輯分店：</span>
                  <select
                    value={settingsStoreId}
                    onChange={(e) => {
                      setSettingsStoreId(e.target.value);
                      cancelEditDesigner();
                    }}
                    className="flex-1 px-3 py-2 bg-[#1a1a1a] border border-neutral-800 rounded-xl text-sm font-bold text-neutral-100 focus:outline-none focus:border-[#6b1d2f]"
                  >
                    {stores.map((s) => (
                      <option key={s.id} value={s.id} className="bg-[#141414]">{s.name}</option>
                    ))}
                  </select>
                  {stores.length > 1 && settingsStore && (
                    <button
                      type="button"
                      disabled={settingsBusy}
                      onClick={() => removeStore(settingsStore.id)}
                      className="px-3 py-2 bg-rose-950/40 hover:bg-rose-900/50 border border-rose-900/50 text-rose-300 rounded-xl text-xs font-medium transition"
                    >
                      刪除分店
                    </button>
                  )}
                </div>
              </div>

              <hr className="border-neutral-800" />

              {/* Designers for selected store */}
              <div>
                <label className="block text-sm font-bold text-neutral-200 mb-1">
                  {editingDesignerId ? '編輯設計師名稱與密碼' : `「${settingsStore?.name || ''}」設計師帳號與密碼`}
                </label>
                <p className="text-xs text-neutral-400 mb-3">設計師名稱同時作為廣告報表自動比對關鍵字；密碼設定為 4～6 碼（像手機密碼一樣好記）。</p>
                <div className="flex gap-2 mb-3">
                  <input
                    type="text"
                    value={newDesignerName}
                    onChange={(e) => setNewDesignerName(e.target.value)}
                    placeholder="設計師名稱 (如: Anna)"
                    className="flex-1 px-3 py-2 bg-[#1a1a1a] border border-neutral-800 rounded-xl text-sm text-neutral-100 focus:outline-none focus:border-[#6b1d2f]"
                  />
                  <input
                    type="password"
                    maxLength={6}
                    value={newDesignerPassword}
                    onChange={(e) => setNewDesignerPassword(e.target.value)}
                    placeholder={editingDesignerId ? '新密碼(不改留空)' : '4～6 碼密碼'}
                    className="w-36 px-3 py-2 bg-[#1a1a1a] border border-neutral-800 rounded-xl text-sm text-neutral-100 focus:outline-none focus:border-[#6b1d2f]"
                  />
                  <button
                    type="button"
                    disabled={settingsBusy}
                    onClick={saveDesigner}
                    className="px-4 py-2 bg-[#6b1d2f] hover:bg-[#581525] disabled:opacity-50 text-white text-sm font-bold rounded-xl transition border border-[#8a223c]/40 whitespace-nowrap"
                  >
                    {editingDesignerId ? '儲存' : '新增'}
                  </button>
                  {editingDesignerId && (
                    <button
                      type="button"
                      onClick={cancelEditDesigner}
                      className="px-3 py-2 bg-[#1a1a1a] border border-neutral-800 hover:bg-[#222] text-neutral-300 text-sm font-medium rounded-xl transition"
                    >
                      取消
                    </button>
                  )}
                </div>
                <div className="space-y-2 max-h-44 overflow-y-auto pr-1">
                  {settingsStoreDesigners.length === 0 ? (
                    <p className="text-xs text-neutral-500 text-center py-4">此分店尚未建立設計師帳號</p>
                  ) : (
                    settingsStoreDesigners.map((d) => (
                      <div key={d.id} className={`flex items-center justify-between px-3 py-2 rounded-xl border text-sm transition ${editingDesignerId === d.id ? 'bg-[#6b1d2f]/20 border-[#6b1d2f]' : 'bg-[#1a1a1a] border-neutral-800'}`}>
                        <span className="font-bold text-neutral-100">{d.display_name}</span>
                        <div className="flex items-center gap-2">
                          <button
                            onClick={() => startEditDesigner(d)}
                            className="px-2.5 py-1 bg-[#222] hover:bg-[#333] border border-neutral-700 text-neutral-200 rounded-lg text-xs font-medium transition flex items-center gap-1"
                          >
                            <i className="ph ph-pencil-simple text-xs"></i> 改名/重設密碼
                          </button>
                          <button
                            disabled={settingsBusy}
                            onClick={() => removeDesigner(d.id)}
                            className="px-2.5 py-1 bg-rose-950/40 hover:bg-rose-900/50 border border-rose-900/50 text-rose-300 rounded-lg text-xs font-medium transition flex items-center gap-1"
                          >
                            <i className="ph ph-trash text-xs"></i> 刪除
                          </button>
                        </div>
                      </div>
                    ))
                  )}
                </div>
              </div>

              <hr className="border-neutral-800" />

              {/* Ad sources */}
              <div>
                <label className="block text-sm font-bold text-neutral-200 mb-2">
                  {editingSourceIdx !== null ? `編輯廣告來源：${settingsSources[editingSourceIdx]}` : '廣告約客來源選項（所有分店共用）'}
                </label>
                <div className="flex gap-2 mb-3">
                  <input
                    type="text"
                    value={newSourceInput}
                    onChange={(e) => setNewSourceInput(e.target.value)}
                    placeholder="例如：Threads、小紅書、IG廣告..."
                    className="flex-1 px-3 py-2 bg-[#1a1a1a] border border-neutral-800 rounded-xl text-sm text-neutral-100 focus:outline-none focus:border-[#6b1d2f]"
                  />
                  <button
                    type="button"
                    onClick={addSource}
                    className="px-4 py-2 bg-[#6b1d2f] hover:bg-[#581525] text-white text-sm font-bold rounded-xl transition border border-[#8a223c]/40 whitespace-nowrap"
                  >
                    {editingSourceIdx !== null ? '儲存' : '新增'}
                  </button>
                  {editingSourceIdx !== null && (
                    <button
                      type="button"
                      onClick={() => { setEditingSourceIdx(null); setNewSourceInput(''); }}
                      className="px-3 py-2 bg-[#1a1a1a] border border-neutral-800 hover:bg-[#222] text-neutral-300 text-sm font-medium rounded-xl transition"
                    >
                      取消
                    </button>
                  )}
                </div>
                <div className="space-y-2 max-h-40 overflow-y-auto pr-1">
                  {settingsSources.map((s, idx) => (
                    <div key={s} className={`flex items-center justify-between px-3 py-2 rounded-xl border text-sm transition ${editingSourceIdx === idx ? 'bg-[#6b1d2f]/20 border-[#6b1d2f]' : 'bg-[#1a1a1a] border-neutral-800'}`}>
                      <span className="font-medium text-neutral-200">{s}</span>
                      <div className="flex items-center gap-2">
                        <button
                          onClick={() => { setEditingSourceIdx(idx); setNewSourceInput(s); }}
                          className="px-2.5 py-1 bg-[#222] hover:bg-[#333] border border-neutral-700 text-neutral-200 rounded-lg text-xs font-medium transition flex items-center gap-1"
                        >
                          <i className="ph ph-pencil-simple text-xs"></i> 編輯
                        </button>
                        {settingsSources.length > 1 && (
                          <button
                            onClick={() => removeSource(idx)}
                            className="px-2.5 py-1 bg-rose-950/40 hover:bg-rose-900/50 border border-rose-900/50 text-rose-300 rounded-lg text-xs font-medium transition flex items-center gap-1"
                          >
                            <i className="ph ph-trash text-xs"></i> 刪除
                          </button>
                        )}
                      </div>
                    </div>
                  ))}
                </div>
              </div>

              <hr className="border-neutral-800" />

              {/* Change admin password */}
              <div>
                <label className="block text-sm font-bold text-neutral-200 mb-2">修改管理員登入密碼</label>
                <div className="flex gap-2">
                  <input
                    type="password"
                    maxLength={6}
                    value={newAdminPassword}
                    onChange={(e) => setNewAdminPassword(e.target.value)}
                    placeholder="輸入新管理員密碼 (4～6 碼)"
                    className="flex-1 px-3 py-2 bg-[#1a1a1a] border border-neutral-800 rounded-xl text-sm text-neutral-100 focus:outline-none focus:border-[#6b1d2f]"
                  />
                  <button
                    type="button"
                    disabled={settingsBusy}
                    onClick={changeAdminPassword}
                    className="px-4 py-2 bg-[#27272a] hover:bg-[#3f3f46] disabled:opacity-50 text-white text-sm font-bold rounded-xl transition whitespace-nowrap"
                  >
                    更新密碼
                  </button>
                </div>
              </div>
            </div>

            <div className="px-6 py-3.5 bg-[#1b1b1b] border-t border-neutral-800 flex justify-end">
              <button
                onClick={() => setIsSettingsOpen(false)}
                className="px-5 py-2 bg-[#27272a] hover:bg-[#3f3f46] text-white text-sm font-bold rounded-xl transition"
              >
                完成並關閉
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ==========================================
           5. Delete Confirmation Modal
           ========================================== */}
      {deleteTargetId && (
        <div className="fixed inset-0 bg-black/80 backdrop-blur-md z-50 flex items-center justify-center p-4">
          <div className="bg-[#141414] rounded-2xl max-w-sm w-full p-6 shadow-2xl border border-neutral-800 text-center">
            <div className="w-12 h-12 rounded-full bg-rose-950/50 text-rose-400 flex items-center justify-center mx-auto mb-3 border border-rose-900/60">
              <i className="ph ph-trash text-2xl"></i>
            </div>
            <h3 className="font-bold text-neutral-100 text-base mb-1">確定要刪除這筆紀錄嗎？</h3>
            <p className="text-xs text-neutral-400 mb-5">刪除後數據將從明細中移除並重新計算統計。</p>
            <div className="flex gap-3">
              <button
                onClick={() => setDeleteTargetId(null)}
                className="flex-1 py-2.5 bg-[#1a1a1a] hover:bg-[#222] border border-neutral-800 text-neutral-300 text-sm font-medium rounded-xl transition"
              >
                取消
              </button>
              <button
                onClick={confirmDelete}
                className="flex-1 py-2.5 bg-rose-700 hover:bg-rose-800 text-white text-sm font-bold rounded-xl transition shadow-lg"
              >
                確定刪除
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ==========================================
           6. Toast Notification
           ========================================== */}
      {toast && (
        <div className="fixed bottom-5 right-5 bg-[#1b1b1b] border border-neutral-700 text-neutral-100 px-4 py-3 rounded-xl shadow-2xl text-sm font-medium flex items-center gap-2 z-50">
          <i className={toast.type === 'error' ? 'ph ph-warning-circle text-rose-400 text-lg' : 'ph ph-check-circle text-emerald-400 text-lg'}></i>
          <span>{toast.message}</span>
        </div>
      )}
    </div>
  );
}
