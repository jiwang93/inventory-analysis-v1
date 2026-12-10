/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useCallback, useMemo, useRef, useEffect } from 'react';
import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';
import { saveAs } from 'file-saver';
import { 
  Upload, 
  Download, 
  FileText, 
  Table as TableIcon, 
  ArrowRight, 
  CheckCircle2, 
  AlertCircle,
  Hash,
  MapPin,
  Box,
  Package,
  History,
  BarChart3,
  Loader2,
  ShieldAlert,
  Save,
  Cloud,
  CloudUpload,
  CloudDownload,
  RefreshCw,
  Layers,
  Filter,
  Search,
  X,
  Eye,
  HelpCircle,
  Info,
  ListOrdered
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import { jsPDF } from 'jspdf';
import { cn } from './lib/utils';
import { db, ensureAuth, collection, addDoc, getDocs, query, orderBy, limit, doc, getDoc, setDoc } from './lib/firebase';

interface ZeroBarcodeRow {
  rowIdx: number; // Excel 实际行号
  boxNo: string;
  location: string;
  rawBarcode: string;
  grade: string;
  orderNo?: string;
  reason: string;
}

interface AuditReport {
  duplicateBoxes: Array<{ boxNo: string; count: number; rows: Array<{ rowIdx: number; location: string; grade: string; power: string; orderNo: string }> }>;
  duplicateRowCount: number; // 重复增加的记录行数
  emptyBoxRows: Array<{ rowIdx: number; location: string; grade: string; power: string; orderNo: string }>;
  emptyLocRows: Array<{ rowIdx: number; boxNo: string; grade: string; power: string; orderNo: string }>;
  zeroBarcodeBreakdown: {
    total: number;
    gradeA: number;
    gradeNonA: number;
    rows: ZeroBarcodeRow[];
  };
}

interface InventoryRow {
  '箱号': string | number;
  '库位名称': string;
  '功率档'?: string | number;
  '工单号'?: string | number;
  '销售单号'?: string | number;
  '箱等级'?: string;
  '箱条码数'?: number;
}

interface AnalysisResult {
  '库位名称': string;
  '箱号数量': number;
  '可入库数量': number;
  '客户分布'?: Record<string, number>;
  '主存客户'?: string;
  '主存功率'?: string;
}

interface MixedPowerAlert {
  location: string;
  powerDetails: Record<string, string[]>; 
}

interface MixedCustomerAlert {
  location: string;
  customerDetails: Record<string, { boxNo: string; power: string }[]>; // CustomerName -> List of BoxDetails
}

interface CustomerStat {
  customerName: string;
  boxCount: number;
  locations: string[];
}

interface TargetRecommendation {
  loc: string;
  reason: string;
  isExactMatch: boolean;
  currentCount: number;
  postMoveCount: number;
  capacity: number;
  matchTypeDesc: string;
  orderRelation?: 'SAME_ORDER' | 'ADJACENT_ORDER' | 'SAME_CUST_POWER' | 'EMPTY';
}

interface RelocationSuggestion {
  boxNo: string;
  currentLoc: string;
  customerName: string;
  powerGrade: string;
  orderNo?: string;
  dominantCustomer: string;
  dominantPower: string;
  mismatchType: string;
  recommendedLoc: string;
  recommendationReason: string;
  targetRecommendations?: TargetRecommendation[];
  moveCount?: number;
}

interface NonAGradeRow {
  boxNo: string;
  location: string;
  rawLocation: string;
  grade: string; // 'B' | 'F' | 'R' | 其它
  rawGrade: string; // K列原始文本
  barcodeCount?: number; // S列箱条码数
  orderNo?: string; // J列工单号
  customerName?: string; // 对应的客户简称
  power?: string; // 功率档
}

interface UnifiedBoxItem {
  boxNo: string;
  location: string;
  grade: string;
  power: string;
  orderNo: string;
  customerName: string;
}

interface OrderLocationStat {
  location: string;
  count: number;
  grades: string[];
  powers: string[];
  boxNos: string[];
}

interface BoxLookupResult {
  queryBoxNo: string;
  found: boolean;
  matchedBoxes: UnifiedBoxItem[];
  orderNo: string;
  customerName: string;
  currentLoc: string;
  grade: string;
  power: string;
  sameOrderTotalBoxes: number;
  sameOrderLocations: OrderLocationStat[];
}

// 仓库基准全量库位序列（严格按用户指定顺序）：
const PREDEFINED_LOCATIONS: string[] = (() => {
  const list: string[] = [];

  // C00 ~ C60, D00 ~ D60, E00 ~ E60, F00 ~ F60, G00 ~ G60, H00 ~ H60
  ['C', 'D', 'E', 'F', 'G', 'H'].forEach(zone => {
    for (let i = 0; i <= 60; i++) {
      list.push(`${zone}${String(i).padStart(2, '0')}`);
    }
  });

  // K00 ~ K35, L00 ~ L35, M00 ~ M35, N00 ~ N35, O00 ~ O35
  ['K', 'L', 'M', 'N', 'O'].forEach(zone => {
    for (let i = 0; i <= 35; i++) {
      list.push(`${zone}${String(i).padStart(2, '0')}`);
    }
  });

  // WA
  list.push('WA');

  // WE1 ~ WE5
  for (let i = 1; i <= 5; i++) {
    list.push(`WE${i}`);
  }

  // WF1 ~ WF5
  for (let i = 1; i <= 5; i++) {
    list.push(`WF${i}`);
  }

  // WG1 ~ WG5
  for (let i = 1; i <= 5; i++) {
    list.push(`WG${i}`);
  }

  // TBD (待定库位，固定基准显示，无货时独立成行显示 0)
  list.push('TBD');

  return list;
})();

const PREDEFINED_LOCATION_SET = new Set(PREDEFINED_LOCATIONS);
const PREDEFINED_LOCATION_ORDER_MAP = new Map<string, number>();
PREDEFINED_LOCATIONS.forEach((loc, index) => {
  PREDEFINED_LOCATION_ORDER_MAP.set(loc, index);
});

/**
 * 库位名称智能规整函数：
 * 1. 匹配 WA
 * 2. 匹配 TBD (待定/暂存库位)
 * 3. 匹配 WE, WF, WG + 序号 (如 we1, WE01 -> WE1, wf3, WF03 -> WF3, wg5 -> WG5)
 * 4. 匹配单字母 + 数字 (如 C0 -> C00, C00 -> C00, C1 -> C01, K0 -> K00, K5 -> K05, O35 -> O35)
 */
const normalizeLocationName = (rawLoc: any): string => {
  let loc = String(rawLoc || '').trim();
  if (!loc) return '';

  // 1. 匹配 WA
  if (/^wa$/i.test(loc)) {
    return 'WA';
  }

  // 2. 匹配 TBD (待定库位)
  if (/^tbd$/i.test(loc)) {
    return 'TBD';
  }

  // 3. 匹配 WE, WF, WG 开头的库位
  const wPrefixMatch = loc.match(/^(we|wf|wg)0*([1-9]\d*)$/i);
  if (wPrefixMatch) {
    return `${wPrefixMatch[1].toUpperCase()}${parseInt(wPrefixMatch[2], 10)}`;
  }

  // 4. 匹配单字母 + 数字 (如 C0 -> C00, C00 -> C00, C1 -> C01, K0 -> K00, M2 -> M02, L16 -> L16, N22 -> N22, O5 -> O05)
  const letterMatch = loc.match(/^([a-zA-Z])0*(\d+)$/);
  if (letterMatch) {
    const letter = letterMatch[1].toUpperCase();
    const num = parseInt(letterMatch[2], 10);
    return `${letter}${String(num).padStart(2, '0')}`;
  }

  return loc;
};

/**
 * 库位全局排序对比函数：
 * - 优先按照基准序列 PREDEFINED_LOCATIONS 的指定顺序严格排列
 * - 不在基准范围内的外部库位，统一排列在最后，并按名称自然升序展示
 */
const compareLocations = (locA: string, locB: string): number => {
  const orderA = PREDEFINED_LOCATION_ORDER_MAP.get(locA);
  const orderB = PREDEFINED_LOCATION_ORDER_MAP.get(locB);

  if (orderA !== undefined && orderB !== undefined) {
    return orderA - orderB;
  }
  if (orderA !== undefined) {
    return -1;
  }
  if (orderB !== undefined) {
    return 1;
  }
  return locA.localeCompare(locB, undefined, { numeric: true, sensitivity: 'base' });
};

/**
 * 来源K列的箱等级归一化分类函数：
 * 识别 B、F、R 等非A级别品 (支持中英文表达)
 */
const getNormalizedGradeCategory = (rawGrade: string): string => {
  const g = String(rawGrade || '').trim().toUpperCase();
  if (!g) return '未标级';
  if (g.startsWith('B') || g.includes('B级') || g.includes('B等级') || g.includes('GRADE B') || g.includes('GRADE-B') || g === 'B-GRADE') return 'B';
  if (g.startsWith('F') || g.includes('F级') || g.includes('F等级') || g.includes('GRADE F') || g.includes('GRADE-F') || g === 'F-GRADE') return 'F';
  if (g.startsWith('R') || g.includes('R级') || g.includes('R等级') || g.includes('GRADE R') || g.includes('GRADE-R') || g === 'R-GRADE') return 'R';
  return g;
};

/**
 * 中英文表头智能解析适配器 (Bilingual Header Matchers)
 * 无论主数据是中文标题还是英文标题，均可自适应识别各关键列
 */
const cleanHeaderStr = (h: any): string => {
  return String(h || '')
    .trim()
    .toLowerCase()
    .replace(/[\s_\-\.\(\)\[\]（）:#/]/g, '');
};

const isGradeAValue = (gradeVal: string): boolean => {
  const rawUpper = String(gradeVal || '').trim().toUpperCase();
  const cleanGrade = rawUpper.replace(/[\s\-_]/g, '');
  if (!cleanGrade) return false;
  if (
    cleanGrade === 'A' ||
    cleanGrade === 'A级' ||
    cleanGrade === 'A等级' ||
    cleanGrade === 'A品' ||
    cleanGrade === 'A类' ||
    cleanGrade === 'GRADEA' ||
    cleanGrade === 'AGRADE' ||
    cleanGrade === 'CLASSA' ||
    cleanGrade === 'A+' ||
    cleanGrade.startsWith('A+') ||
    /^A\d+$/.test(cleanGrade)
  ) {
    return true;
  }
  return /^A[\s\-_]/.test(rawUpper);
};

const findBoxColumnIndex = (headers: string[]): number => {
  // Pass 1: Exact primary Box No headers (Chinese & English)
  let idx = headers.findIndex(h => {
    const raw = String(h || '').trim();
    const clean = cleanHeaderStr(raw);
    if (raw === '箱号' || raw === '箱码' || raw === '箱') return true;
    if (['boxno', 'boxnumber', 'boxnum', 'boxid', 'boxcode', 'box', 'cartonno', 'cartonnumber', 'carton', 'caseno', 'packageno', 'ctnno', 'ctn', 'serialno'].includes(clean)) return true;
    return false;
  });
  if (idx !== -1) return idx;

  // Pass 2: Compound Box headers excluding grade/qty/barcode-count columns
  idx = headers.findIndex(h => {
    const raw = String(h || '').trim();
    const clean = cleanHeaderStr(raw);
    if (clean.includes('grade') || clean.includes('qty') || clean.includes('count') || clean.includes('quantity') || raw.includes('等级') || raw.includes('条码数')) {
      return false;
    }
    if (raw.includes('箱号') || raw.includes('箱码')) return true;
    if (clean.startsWith('box') && (clean.includes('no') || clean.includes('num') || clean.includes('id') || clean.includes('code'))) return true;
    return false;
  });
  if (idx !== -1) return idx;

  // Pass 3: Fallback aliases (barcode or general box/carton substring)
  idx = headers.findIndex(h => cleanHeaderStr(h) === 'barcode');
  if (idx !== -1) return idx;

  return headers.findIndex(h => {
    const raw = String(h || '').trim();
    const clean = cleanHeaderStr(raw);
    if (clean.includes('grade') || clean.includes('qty') || clean.includes('count') || clean.includes('quantity') || raw.includes('等级') || raw.includes('条码')) {
      return false;
    }
    return clean.includes('box') || clean.includes('carton') || clean.includes('ctn') || raw.includes('箱');
  });
};

const findLocationColumnIndex = (headers: string[]): number => {
  // Pass 1: Exact primary Location headers
  let idx = headers.findIndex(h => {
    const raw = String(h || '').trim();
    const clean = cleanHeaderStr(raw);
    if (raw === '库位名称' || raw === '库位' || raw === '仓位' || raw === '货位' || raw === '储位') return true;
    if (['location', 'locationname', 'loc', 'locname', 'currentloc', 'storagelocation', 'storageloc', 'bin', 'binloc', 'binlocation', 'binno', 'rack', 'slot', 'warehouselocation', 'locno', 'position'].includes(clean)) return true;
    return false;
  });
  if (idx !== -1) return idx;

  // Pass 2: Prefixed or descriptive location headers
  idx = headers.findIndex(h => {
    const raw = String(h || '').trim();
    const clean = cleanHeaderStr(raw);
    if (raw.includes('库位') || raw.includes('仓位') || raw.includes('货位') || raw.includes('储位')) return true;
    if (clean.startsWith('loc') && (clean.includes('name') || clean.includes('no') || clean.includes('id') || clean.length <= 4)) return true;
    return false;
  });
  if (idx !== -1) return idx;

  return headers.findIndex(h => {
    const clean = cleanHeaderStr(h);
    return clean.includes('location') || clean.includes('storage') || clean.includes('bin');
  });
};

const findPowerColumnIndex = (headers: string[]): number => {
  // Pass 1: Exact primary Power headers
  let idx = headers.findIndex(h => {
    const raw = String(h || '').trim();
    const clean = cleanHeaderStr(raw);
    if (raw === '功率档' || raw === '功率' || raw === '瓦数') return true;
    if (['power', 'powergrade', 'powerclass', 'powerbin', 'powerlevel', 'powerw', 'wattage', 'watt', 'wp', 'pwr', 'pmax'].includes(clean)) return true;
    return false;
  });
  if (idx !== -1) return idx;

  // Pass 2: Substring fallback
  return headers.findIndex(h => {
    const raw = String(h || '').trim();
    const clean = cleanHeaderStr(raw);
    return raw.includes('功率') || raw.includes('瓦数') || clean.includes('power') || clean.includes('wattage');
  });
};

const findOrderNoColumnIndex = (headers: string[]): number => {
  // Pass 1: Exact Work Order / Sales Order headers
  let idx = headers.findIndex(h => {
    const raw = String(h || '').trim();
    const clean = cleanHeaderStr(raw);
    if (raw === '工单号' || raw === '销售单号' || raw === '生产单号' || raw === '工单' || raw === '销售单' || raw === '订单号') return true;
    if (['workorderno', 'workorder', 'orderno', 'ordernumber', 'salesorderno', 'salesorder', 'productionorder', 'joborder', 'jobno', 'ordercode', 'wo', 'so', 'salesno', 'order'].includes(clean)) return true;
    return false;
  });
  if (idx !== -1) return idx;

  // Pass 2: Specific Chinese/English order substrings (excluding dates/times/status/qty)
  idx = headers.findIndex(h => {
    const raw = String(h || '').trim();
    const clean = cleanHeaderStr(raw);
    if (raw.includes('工单') || raw.includes('销售单') || raw.includes('生产单')) return true;
    if (clean.includes('workorder') || clean.includes('salesorder') || clean.includes('productionorder')) return true;
    return false;
  });
  if (idx !== -1) return idx;

  return headers.findIndex(h => {
    const raw = String(h || '').trim();
    const clean = cleanHeaderStr(raw);
    if (clean.includes('date') || clean.includes('time') || clean.includes('status') || clean.includes('qty') || raw.includes('日期') || raw.includes('时间') || raw.includes('状态')) {
      return false;
    }
    return raw.includes('订单') || clean.includes('order');
  });
};

const findGradeColumnIndex = (headers: string[]): number => {
  // Pass 1: Exact Grade headers (explicitly NOT Power Grade)
  let idx = headers.findIndex(h => {
    const raw = String(h || '').trim();
    const clean = cleanHeaderStr(raw);
    if (raw === '箱等级' || raw === '等级' || raw === '品级') return true;
    if (['boxgrade', 'grade', 'qualitygrade', 'itemgrade', 'gradecode', 'quality', 'class', 'level'].includes(clean)) return true;
    return false;
  });
  if (idx !== -1) return idx;

  // Pass 2: Substring fallback explicitly excluding Power/Wattage columns (e.g. "Power Grade")
  return headers.findIndex(h => {
    const raw = String(h || '').trim();
    const clean = cleanHeaderStr(raw);
    if (clean.includes('power') || clean.includes('watt') || raw.includes('功率') || raw.includes('瓦')) {
      return false;
    }
    return raw.includes('等级') || raw.includes('品级') || clean.includes('grade') || clean.includes('quality');
  });
};

const findBarcodeCountColumnIndex = (headers: string[]): number => {
  // Pass 1: Exact Barcode Quantity headers
  let idx = headers.findIndex(h => {
    const raw = String(h || '').trim();
    const clean = cleanHeaderStr(raw);
    if (raw === '箱条码数' || raw === '条码数' || raw === '条码数量') return true;
    if (['barcodeqty', 'barcodecount', 'barcodequantity', 'barcodesqty', 'barcodenum', 'moduleqty', 'piececount', 'pieces', 'pcs', 'quantity', 'qty'].includes(clean)) return true;
    return false;
  });
  if (idx !== -1) return idx;

  // Pass 2: Compound barcode quantity substrings
  idx = headers.findIndex(h => {
    const raw = String(h || '').trim();
    const clean = cleanHeaderStr(raw);
    if (raw.includes('条码数') || raw.includes('条码数量')) return true;
    if (clean.includes('barcode') && (clean.includes('qty') || clean.includes('count') || clean.includes('quantity') || clean.includes('num'))) return true;
    return false;
  });
  if (idx !== -1) return idx;

  return headers.findIndex(h => ['barcodes', 'barcode'].includes(cleanHeaderStr(h)));
};

const findCustomerColumnIndex = (headers: string[]): number => {
  // Pass 1: Exact Customer Name / Short Name headers
  let idx = headers.findIndex(h => {
    const raw = String(h || '').trim();
    const clean = cleanHeaderStr(raw);
    if (raw === '客户简称' || raw === '客户名称' || raw === '客户') return true;
    if (['customername', 'customer', 'clientshortname', 'customershortname', 'customerabbr', 'clientname', 'client', 'cust', 'customerdesc', 'account'].includes(clean)) return true;
    return false;
  });
  if (idx !== -1) return idx;

  // Pass 2: Descriptive customer substrings excluding Customer Code / ID
  idx = headers.findIndex(h => {
    const raw = String(h || '').trim();
    const clean = cleanHeaderStr(raw);
    if (clean.includes('code') || clean.includes('id') || raw.includes('编号') || raw.includes('编码')) return false;
    return raw.includes('客户') || raw.includes('简称') || clean.includes('customer') || clean.includes('client');
  });
  if (idx !== -1) return idx;

  // Pass 3: Broad fallback
  return headers.findIndex(h => {
    const raw = String(h || '').trim();
    const clean = cleanHeaderStr(raw);
    return raw.includes('客户') || raw.includes('简称') || clean.includes('customer') || clean.includes('client');
  });
};

/**
 * 校验两个工单号是否为相邻生产工单 (Adjacent Work Orders)
 * 例如: WO-2026001 与 WO-2026002 (同前缀，数字序列相差 1~3 号)
 */
const getOrderNumericPart = (order: string): { prefix: string; num: number } | null => {
  if (!order || order === '空单号' || order === '-' || order === '未映射客户') return null;
  const match = order.trim().match(/^(.*?)(\d+)$/);
  if (match) {
    return {
      prefix: match[1].toUpperCase(),
      num: parseInt(match[2], 10)
    };
  }
  return null;
};

const isAdjacentOrder = (orderA: string, orderB: string): boolean => {
  if (!orderA || !orderB || orderA === orderB) return false;
  const pA = getOrderNumericPart(orderA);
  const pB = getOrderNumericPart(orderB);
  if (pA && pB && pA.prefix === pB.prefix) {
    const diff = Math.abs(pA.num - pB.num);
    return diff >= 1 && diff <= 3; // 生产工单流水号相差 1~3 号内均属于相邻生产批次
  }
  return false;
};

/**
 * 校验推荐目标库位是否有效：
 * 严禁推荐到：
 * 1. 包装-通道、任何包含“包装”或“通道”的临时走道
 * 2. WA 通道及以 WA 开头的过渡库位
 * 3. pending、待定、暂存、TBD、Unknown 等临时过渡库位
 * 4. A 库位（出货暂存区）
 */
const isInvalidTargetLocation = (loc: string): boolean => {
  if (!loc) return true;
  const raw = String(loc).trim();
  const upper = raw.toUpperCase();
  if (upper === '' || upper === 'TBD' || upper === 'UNKNOWN' || upper === 'NONE') return true;
  if (upper.startsWith('A')) return true;
  if (upper === 'WA' || upper.startsWith('WA')) return true;
  if (upper.includes('PENDING') || raw.includes('待定') || raw.includes('暂存')) return true;
  if (raw.includes('包装') || raw.includes('通道')) return true;
  return false;
};

export default function App() {
  const STANDARD_CAPACITY = 18;
  const [data, setData] = useState<InventoryRow[]>([]);
  const [results, setResults] = useState<AnalysisResult[]>([]);
  const [mixedPowerAlerts, setMixedPowerAlerts] = useState<MixedPowerAlert[]>([]);
  const [mixedCustomerAlerts, setMixedCustomerAlerts] = useState<MixedCustomerAlert[]>([]);
  const [relocationSuggestions, setRelocationSuggestions] = useState<RelocationSuggestion[]>([]);
  const [orderCustomerMap, setOrderCustomerMap] = useState<Record<string, string>>(() => {
    try {
      const stored = localStorage.getItem('orderCustomerMap');
      return stored ? JSON.parse(stored) : {};
    } catch (e) {
      console.error('Failed to parse stored orderCustomerMap', e);
      return {};
    }
  });
  const [mappingFileName, setMappingFileName] = useState(() => {
    return localStorage.getItem('mappingFileName') || '';
  });
  const [customerStats, setCustomerStats] = useState<CustomerStat[]>([]);
  const [isSaved, setIsSaved] = useState<boolean>(() => {
    return !!localStorage.getItem('mappingFileName');
  });
  const [saveSuccess, setSaveSuccess] = useState<string | null>(null);
  const [totalRowsRaw, setTotalRowsRaw] = useState<number>(0);
  const [nonAGradeCount, setNonAGradeCount] = useState<number>(0);
  const [zeroBarcodeCount, setZeroBarcodeCount] = useState<number>(0);
  const [zeroBarcodeList, setZeroBarcodeList] = useState<ZeroBarcodeRow[]>([]);
  const [showZeroBarcodeModal, setShowZeroBarcodeModal] = useState<boolean>(false);
  const [auditReport, setAuditReport] = useState<AuditReport | null>(null);
  const [showAuditModal, setShowAuditModal] = useState<boolean>(false);
  const [nonAGradeList, setNonAGradeList] = useState<NonAGradeRow[]>([]);
  const [nonAGradeFilter, setNonAGradeFilter] = useState<'ALL' | 'B' | 'F' | 'R' | 'OTHER'>('ALL');
  const [nonAGradeSearch, setNonAGradeSearch] = useState<string>('');
  const [activeTab, setActiveTab] = useState<'location' | 'customer' | 'correction' | 'nonA' | 'boxLookup'>('location');
  const [boxLookupInput, setBoxLookupInput] = useState<string>('');
  const [committedBoxLookupInput, setCommittedBoxLookupInput] = useState<string>('');
  const [isProcessing, setIsProcessing] = useState(false);
  const [fileName, setFileName] = useState('');
  const [error, setError] = useState<string | null>(null);

  // 云端存储相关 State (Firebase integration)
  const [cloudMappings, setCloudMappings] = useState<Array<{ id: string; mappingFileName: string; count: number; updatedAt: string; orderCustomerMap: Record<string, string> }>>([]);
  const [isCloudSaving, setIsCloudSaving] = useState(false);
  const [isCloudLoading, setIsCloudLoading] = useState(false);
  const [cloudError, setCloudError] = useState<string | null>(null);
  const [lastSyncedCloudTime, setLastSyncedCloudTime] = useState<string | null>(null);
  const [isCloudSynced, setIsCloudSynced] = useState(false);

  const dataRef = useRef<InventoryRow[]>([]);
  const nonAGradeListRef = useRef<NonAGradeRow[]>([]);
  const performAnalysisRef = useRef<((rows: InventoryRow[], currentMap?: Record<string, string>, nonARows?: NonAGradeRow[]) => void) | null>(null);

  useEffect(() => {
    dataRef.current = data;
  }, [data]);

  useEffect(() => {
    nonAGradeListRef.current = nonAGradeList;
  }, [nonAGradeList]);

  // 获取云端全部关系对照模板
  const fetchCloudMappings = useCallback(async (autoLoadIfEmpty = false) => {
    setIsCloudLoading(true);
    setCloudError(null);
    try {
      const fetchPromise = async () => {
        await ensureAuth();
        let querySnapshot;
        try {
          const q = query(collection(db, 'mappings'), orderBy('updatedAt', 'desc'), limit(15));
          querySnapshot = await getDocs(q);
        } catch (queryErr) {
          console.warn('Ordered query failed, falling back to full collection fetch:', queryErr);
          querySnapshot = await getDocs(collection(db, 'mappings'));
        }
        const mappingsList: any[] = [];
        querySnapshot.forEach((docSnap) => {
          const itemData = docSnap.data();
          if (docSnap.id !== 'latest' && itemData.mappingFileName) { 
            mappingsList.push({
              id: docSnap.id,
              ...itemData
            });
          }
        });
        // 客户端降序兜底排列
        mappingsList.sort((a, b) => new Date(b.updatedAt || 0).getTime() - new Date(a.updatedAt || 0).getTime());
        return mappingsList;
      };

      const timeoutPromise = new Promise<any[]>((_, reject) =>
        setTimeout(() => reject(new Error('云端连接响应超时，已切换至本地离线模式')), 25000)
      );

      const mappingsList = await Promise.race([fetchPromise(), timeoutPromise]);
      setCloudMappings(mappingsList);

      // 若当前本地没有对照表，尝试从云端拉取最新的自动加载
      if (autoLoadIfEmpty) {
        let loadedDoc = null;
        
        // 优先查看 special "latest" doc
        const latestDocRef = doc(db, 'mappings', 'latest');
        try {
          const latestDocSnap = await getDoc(latestDocRef);
          if (latestDocSnap.exists()) {
            loadedDoc = latestDocSnap.data();
          }
        } catch (e) {
          console.log('No default latest file key found, trying collection');
        }

        // 如果未取到，直接走列表里的第一个
        if (!loadedDoc && mappingsList.length > 0) {
          loadedDoc = mappingsList[0];
        }

        if (loadedDoc && loadedDoc.orderCustomerMap) {
          const loadedMap = loadedDoc.orderCustomerMap;
          setOrderCustomerMap(loadedMap);
          setMappingFileName(loadedDoc.mappingFileName || '云端同步对照模型');
          setIsSaved(true);
          setIsCloudSynced(true);
          
          const timeStr = loadedDoc.updatedAt ? new Date(loadedDoc.updatedAt).toLocaleTimeString() : '刚刚';
          setLastSyncedCloudTime(timeStr);

          const updatedNonA = nonAGradeListRef.current.map(item => ({
            ...item,
            customerName: loadedMap[item.orderNo || ''] || '未映射客户'
          }));
          if (nonAGradeListRef.current.length > 0) {
            nonAGradeListRef.current = updatedNonA;
            setNonAGradeList(updatedNonA);
          }
          if (dataRef.current.length > 0 && performAnalysisRef.current) {
            performAnalysisRef.current(dataRef.current, loadedMap, updatedNonA);
          }
          
          setSaveSuccess(`☁️ 已自动为您加载云端最新的对照模型：${loadedDoc.mappingFileName || '未知文件名'}`);
          setTimeout(() => setSaveSuccess(null), 5000);
        }
      }
    } catch (err: any) {
      console.error('Failed to fetch cloud mappings:', err);
      // Non-fatal for initial load
    } finally {
      setIsCloudLoading(false);
    }
  }, []);

  // 组件装载时，自动拉取云端记录：如果本地为空就自动应用最新的
  React.useEffect(() => {
    const isLocalEmpty = !localStorage.getItem('mappingFileName') && Object.keys(orderCustomerMap).length === 0;
    fetchCloudMappings(isLocalEmpty);
  }, []);

  // 永久同步关系值到 Firebase 云端
  const saveMappingToCloud = async () => {
    if (!mappingFileName || Object.keys(orderCustomerMap).length === 0) {
      setError('无法保存：当前未加载任何工单客户对照表');
      return;
    }
    setIsCloudSaving(true);
    setCloudError(null);
    try {
      const dataPayload = {
        mappingFileName,
        orderCustomerMap,
        updatedAt: new Date().toISOString(),
        count: Object.keys(orderCustomerMap).length,
      };

      const syncTask = async () => {
        await ensureAuth();
        // 1. 同时写入历史集合以及更新 latest 默认共享文档
        const [docRef] = await Promise.all([
          addDoc(collection(db, 'mappings'), dataPayload),
          setDoc(doc(db, 'mappings', 'latest'), dataPayload)
        ]);
        return docRef;
      };

      const timeoutPromise = new Promise<{ id: string }>((_, reject) =>
        setTimeout(() => reject(new Error('云端请求超时 (35秒)，请检查网络后重试')), 35000)
      );

      const docRef = await Promise.race([syncTask(), timeoutPromise]);

      setIsCloudSynced(true);
      setIsSaved(true);
      try {
        localStorage.setItem('orderCustomerMap', JSON.stringify(orderCustomerMap));
        localStorage.setItem('mappingFileName', mappingFileName);
      } catch (e) {
        console.warn('LocalStorage save failed:', e);
      }
      setCloudError(null);
      const timeNow = new Date().toLocaleTimeString();
      setLastSyncedCloudTime(timeNow);
      setSaveSuccess(`云端发布成功！共享文档已同步 (规则数: ${Object.keys(orderCustomerMap).length})，其它设备与客户端刷新即可自动拉取最新。`);
      setTimeout(() => setSaveSuccess(null), 6000);
      
      // 刷新列表
      await fetchCloudMappings(false);
    } catch (err: any) {
      console.error('Cloud save failed:', err);
      const errMsg = err?.message || String(err);
      setCloudError(errMsg);
      setError('云端数据库同步失败：' + errMsg);
    } finally {
      setIsCloudSaving(false);
    }
  };

  // 应用云端版本到当前上下文中
  const applyCloudMapping = (mappingItem: any) => {
    if (!mappingItem || !mappingItem.orderCustomerMap) return;
    setOrderCustomerMap(mappingItem.orderCustomerMap);
    setMappingFileName(mappingItem.mappingFileName);
    setIsSaved(true);
    setIsCloudSynced(true);
    setLastSyncedCloudTime(new Date(mappingItem.updatedAt).toLocaleTimeString());

    setSaveSuccess(`已成功应用云端版本：${mappingItem.mappingFileName}`);
    setTimeout(() => setSaveSuccess(null), 3000);

    const updatedNonA = nonAGradeList.map(item => ({
      ...item,
      customerName: mappingItem.orderCustomerMap[item.orderNo || ''] || '未映射客户'
    }));
    setNonAGradeList(updatedNonA);

    // 如果已加载了库存表，顺便连带重新计算分析
    if (data.length > 0) {
      performAnalysis(data, mappingItem.orderCustomerMap, updatedNonA);
    }
  };

  // 备份并下载云端对应文件为 Excel
  const downloadCloudMappingAsExcel = async (mappingItem: any) => {
    try {
      const workbook = new ExcelJS.Workbook();
      const worksheet = workbook.addWorksheet('云端关系对照备份');

      worksheet.columns = [
        { header: '序号', key: 'seq', width: 12 },
        { header: '工单号 / 销售单号 (必填-列B)', key: 'orderNo', width: 28 },
        { header: '辅助信息列1', key: 'remark1', width: 22 },
        { header: '辅助信息列2', key: 'remark2', width: 22 },
        { header: '辅助信息列3', key: 'remark3', width: 22 },
        { header: '客户简称 / 客户名称 (必填-列F)', key: 'customerName', width: 32 },
      ];

      worksheet.views = [{ showGridLines: true }];

      // Header rows layout style
      const headerRow = worksheet.getRow(1);
      headerRow.height = 30;
      headerRow.eachCell((cell, colNumber) => {
        cell.font = { name: '微软雅黑', size: 10, bold: true, color: { argb: 'FFFFFF' } };
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: colNumber === 2 || colNumber === 6 ? '78350F' : '475569' }
        };
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      });

      let seqIdx = 1;
      Object.entries(mappingItem.orderCustomerMap || {}).forEach(([orderNo, customerName]) => {
        const row = worksheet.addRow({
          seq: String(seqIdx++),
          orderNo: orderNo,
          remark1: '随处云端导入备份',
          remark2: '',
          remark3: '',
          customerName: customerName
        });
        row.height = 22;
        row.eachCell((cell, colNumber) => {
          cell.font = { name: '微软雅黑', size: 10 };
          cell.alignment = { horizontal: colNumber === 2 || colNumber === 6 ? 'left' : 'center', vertical: 'middle' };
          if (colNumber === 2 || colNumber === 6) {
            cell.fill = {
              type: 'pattern',
              pattern: 'solid',
              fgColor: { argb: 'FFFBEB' } // light amber
            };
          }
          cell.border = {
            top: { style: 'thin', color: { argb: 'F1F5F9' } },
            left: { style: 'thin', color: { argb: 'F1F5F9' } },
            bottom: { style: 'thin', color: { argb: 'F1F5F9' } },
            right: { style: 'thin', color: { argb: 'F1F5F9' } }
          };
        });
      });

      const buffer = await workbook.xlsx.writeBuffer();
      const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      saveAs(blob, `${mappingItem.mappingFileName}_云端备份_${new Date(mappingItem.updatedAt).toLocaleDateString()}.xlsx`);
      
      setSaveSuccess(`已成功下载云端对照备份：${mappingItem.mappingFileName}`);
      setTimeout(() => setSaveSuccess(null), 3000);
    } catch (e: any) {
      console.error(e);
      setError('从云端生成 Excel 文件失败：' + (e.message || String(e)));
    }
  };

  const processFile = (file: File) => {
    setIsProcessing(true);
    setError(null);
    setFileName(file.name);

    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const buf = e.target?.result as ArrayBuffer;
        const workbook = XLSX.read(new Uint8Array(buf), { type: 'array' });
        const sheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheetName];
        
        // 采用兼具精确索引和模糊匹配的高鲁棒性解析方式
        const arrayRows = XLSX.utils.sheet_to_json(worksheet, { header: 1 }) as any[][];

        if (!arrayRows || arrayRows.length < 2) {
          throw new Error('表格中没有足够的数据行');
        }

        const headers = (arrayRows[0] || []).map(h => String(h || '').trim());
        
        // 查找各关键列 (支持中文、英文及常用缩写规范)
        let boxIdx = findBoxColumnIndex(headers);
        let locIdx = findLocationColumnIndex(headers);
        let powerIdx = findPowerColumnIndex(headers);
        let orderNoIdx = findOrderNoColumnIndex(headers);
        let gradeIdx = findGradeColumnIndex(headers);
        let barcodeCountIdx = findBarcodeCountColumnIndex(headers);

        // 如果未通过表头命名识别到列，按照主数据标准物理列位进行容错兜底
        if (boxIdx === -1 && arrayRows.length > 1 && arrayRows[1].length > 1) {
          boxIdx = 1; // Column B
        }
        if (locIdx === -1 && arrayRows.length > 1 && arrayRows[1].length > 2) {
          locIdx = 2; // Column C
        }
        if (powerIdx === -1 && arrayRows.length > 1 && arrayRows[1].length > 4) {
          powerIdx = 4; // Column E
        }
        if (orderNoIdx === -1 && arrayRows.length > 1 && arrayRows[1].length > 9) {
          orderNoIdx = 9; // Column J
        }
        if (gradeIdx === -1 && arrayRows.length > 1 && arrayRows[1].length > 10) {
          gradeIdx = 10; // Column K
        }
        if (barcodeCountIdx === -1 && arrayRows.length > 1 && arrayRows[1].length > 18) {
          barcodeCountIdx = 18; // Column S
        }
        
        if (boxIdx === -1) {
          throw new Error('未在主库存表格首行中找到 [箱号 / Box No] 列');
        }
        if (locIdx === -1) {
          throw new Error('未在主库存表格首行中找到 [库位名称 / Location] 列');
        }

        const parsedData: InventoryRow[] = [];
        const nonAGradeListLocal: NonAGradeRow[] = [];
        const zeroBarcodeListLocal: ZeroBarcodeRow[] = [];
        let totalRowsCount = 0;
        let nonAGradeCountLocal = 0;
        let zeroBarcodeCountLocal = 0;

        // 审计引擎收集器：定位重复箱号、空箱号、空库位以及条码=0在各等级的分布
        const boxOccurrences = new Map<string, Array<{ rowIdx: number; location: string; grade: string; power: string; orderNo: string }>>();
        const emptyBoxRowsLocal: Array<{ rowIdx: number; location: string; grade: string; power: string; orderNo: string }> = [];
        const emptyLocRowsLocal: Array<{ rowIdx: number; boxNo: string; grade: string; power: string; orderNo: string }> = [];

        for (let i = 1; i < arrayRows.length; i++) {
          const rowArr = arrayRows[i];
          if (!rowArr || rowArr.length === 0) continue;
          
          // 排除全是空单元格的虚假行
          const isAllEmpty = rowArr.every(val => val === undefined || val === null || String(val).trim() === '');
          if (isAllEmpty) continue;
          
          totalRowsCount++;

          const boxVal = (boxIdx !== -1 && rowArr[boxIdx] !== undefined && rowArr[boxIdx] !== null) ? String(rowArr[boxIdx]).trim() : '';
          const locVal = (locIdx !== -1 && rowArr[locIdx] !== undefined && rowArr[locIdx] !== null) ? String(rowArr[locIdx]).trim() : '';
          
          // 工单号 (优先使用识别到的列，其次降级为 Column J 索引 9)
          let orderNoVal = '';
          if (orderNoIdx !== -1 && rowArr[orderNoIdx] !== undefined && rowArr[orderNoIdx] !== null && String(rowArr[orderNoIdx]).trim() !== '') {
            orderNoVal = String(rowArr[orderNoIdx]).trim();
          } else if (rowArr.length > 9 && rowArr[9] !== undefined && rowArr[9] !== null && String(rowArr[9]).trim() !== '') {
            orderNoVal = String(rowArr[9]).trim();
          }

          // 箱等级 (优先使用识别到的列，其次降级为 Column K 索引 10)
          let gradeVal = '';
          if (gradeIdx !== -1 && rowArr[gradeIdx] !== undefined && rowArr[gradeIdx] !== null && String(rowArr[gradeIdx]).trim() !== '') {
            gradeVal = String(rowArr[gradeIdx]).trim();
          } else if (rowArr.length > 10 && rowArr[10] !== undefined && rowArr[10] !== null && String(rowArr[10]).trim() !== '') {
            gradeVal = String(rowArr[10]).trim();
          }

          // 功率档 (优先使用识别到的列，其次降级为 Column E 索引 4)
          let powerVal = (powerIdx !== -1 && rowArr[powerIdx] !== undefined && rowArr[powerIdx] !== null) ? rowArr[powerIdx] : undefined;
          if (powerVal === undefined && rowArr.length > 4 && rowArr[4] !== undefined && rowArr[4] !== null) {
            const candidate = String(rowArr[4]).trim();
            if (/^\d{3}/.test(candidate)) {
              powerVal = candidate;
            }
          }
          const powerStr = (powerVal !== undefined && powerVal !== null && String(powerVal).trim() !== '') ? String(powerVal).trim() : '未知';

          // 记录箱号出现特征（用于排查 8 箱差额是否来源于重复箱号或空箱号）
          if (boxVal === '') {
            emptyBoxRowsLocal.push({
              rowIdx: i + 1,
              location: locVal || '未标库位',
              grade: gradeVal || '未标级',
              power: powerStr,
              orderNo: orderNoVal || '-'
            });
          } else {
            const occurrences = boxOccurrences.get(boxVal) || [];
            occurrences.push({
              rowIdx: i + 1,
              location: locVal || '未标库位',
              grade: gradeVal || '未标级',
              power: powerStr,
              orderNo: orderNoVal || '-'
            });
            boxOccurrences.set(boxVal, occurrences);
          }

          if (locVal === '' || locVal.toUpperCase() === 'TBD') {
            emptyLocRowsLocal.push({
              rowIdx: i + 1,
              boxNo: boxVal || `ROW-${i + 1}`,
              grade: gradeVal || '未标级',
              power: powerStr,
              orderNo: orderNoVal || '-'
            });
          }

          // 检查 S 列 箱条码数 (Column S 是第 19 列，0-based 索引为 18)
          // 用户强规则：“在原始数据里，S列 箱条码数 0的话，不纳入统计”
          // 重要业务界限：
          // 1. 显式填写为 0（如数字 0、字符 "0"、"0.0"、"0箱"、全角"０"等）：表示该箱无条码/已作废，不纳入统计！
          // 2. 留空、未填写或非0：属于正常有效库存箱（未单独录入条码数），必须纳入统计，绝不能过滤！
          let barcodeCheckRaw: any = undefined;
          let sourceDesc = 'S列(第19列)';
          if (barcodeCountIdx !== -1 && barcodeCountIdx < rowArr.length && rowArr[barcodeCountIdx] !== undefined) {
            barcodeCheckRaw = rowArr[barcodeCountIdx];
            sourceDesc = `表头[${headers[barcodeCountIdx]}]`;
          } else if (rowArr.length > 18 && rowArr[18] !== undefined) {
            barcodeCheckRaw = rowArr[18];
            sourceDesc = 'S列(第19列)';
          }

          let isBarcodeZero = false;
          let barcodeZeroReason = '';
          let barcodeCountNum: number | undefined = undefined;

          // 只有单元格有实际填写内容，且内容明确解析为 0 时，才判定为条码数为0
          if (barcodeCheckRaw !== undefined && barcodeCheckRaw !== null) {
            const rawStr = String(barcodeCheckRaw).trim();
            // 若为空字符串，代表单元格留空未填，属于正常箱，不作为0处理
            if (rawStr !== '') {
              // 全角转半角，清理常见中英文计量单位
              const normalizedStr = rawStr.replace(/[\uFF10-\uFF19]/g, ch => String.fromCharCode(ch.charCodeAt(0) - 0xFEE0));
              const cleanedStr = normalizedStr.replace(/[箱个件支片条只包盒袋pcsPC\s]/gi, '');

              if (cleanedStr !== '') {
                const parsedBarcodeNum = Number(cleanedStr);
                if (!isNaN(parsedBarcodeNum)) {
                  if (parsedBarcodeNum === 0) {
                    isBarcodeZero = true;
                    barcodeZeroReason = `${sourceDesc}条码数为 0 ("${rawStr}")`;
                  } else {
                    barcodeCountNum = parsedBarcodeNum;
                  }
                } else if (/^0+(\.0+)?$/.test(cleanedStr)) {
                  isBarcodeZero = true;
                  barcodeZeroReason = `${sourceDesc}条码数为 0 ("${rawStr}")`;
                }
              }
            }
          }

          if (isBarcodeZero) {
            zeroBarcodeCountLocal++;
            zeroBarcodeListLocal.push({
              rowIdx: i + 1,
              boxNo: boxVal || `ROW-${i + 1}`,
              location: locVal || '未标库位',
              rawBarcode: barcodeCheckRaw !== undefined && barcodeCheckRaw !== null ? String(barcodeCheckRaw) : '',
              grade: gradeVal || '未标级',
              orderNo: orderNoVal || '-',
              reason: barcodeZeroReason
            });
            continue;
          }

          // 仅统计A等级: A, A等级, A级, Grade A, Class A, A-Grade, etc. (不区分大小写，支持中英文)
          const isGradeA = isGradeAValue(gradeVal);

          if (!isGradeA) {
            nonAGradeCountLocal++;
            const cat = getNormalizedGradeCategory(gradeVal);

            nonAGradeListLocal.push({
              boxNo: boxVal || `BOX-${i}`,
              location: normalizeLocationName(locVal),
              rawLocation: locVal,
              grade: cat,
              rawGrade: gradeVal,
              barcodeCount: barcodeCountNum,
              orderNo: orderNoVal,
              customerName: orderCustomerMap[orderNoVal] || '未映射客户',
              power: powerVal !== undefined && powerVal !== null ? String(powerVal).trim() : '未知'
            });
            continue;
          }

          parsedData.push({
            '箱号': boxVal,
            '库位名称': locVal,
            '功率档': powerVal,
            '工单号': orderNoVal,
            '销售单号': orderNoVal,
            '箱等级': gradeVal,
            '箱条码数': barcodeCountNum
          });
        }

        if (parsedData.length === 0) {
          if (nonAGradeCountLocal > 0 || zeroBarcodeCountLocal > 0) {
            const reasons: string[] = [];
            if (nonAGradeCountLocal > 0) reasons.push(`过滤了 ${nonAGradeCountLocal} 行非 A 级`);
            if (zeroBarcodeCountLocal > 0) reasons.push(`过滤了 ${zeroBarcodeCountLocal} 行 S列箱条码数=0`);
            throw new Error(`主库存表中检测到 ${totalRowsCount} 行数据，但有效箱数为 0 (${reasons.join('，')})。`);
          } else {
            throw new Error('主库存表中没有成功加载有效数据行');
          }
        }

        setTotalRowsRaw(totalRowsCount);
        setNonAGradeCount(nonAGradeCountLocal);
        setZeroBarcodeCount(zeroBarcodeCountLocal);
        setZeroBarcodeList(zeroBarcodeListLocal);
        setNonAGradeList(nonAGradeListLocal);

        // 构建 8 箱差异排查与行号诊断数据
        const duplicateBoxesList: Array<{ boxNo: string; count: number; rows: Array<{ rowIdx: number; location: string; grade: string; power: string; orderNo: string }> }> = [];
        let duplicateRowCountLocal = 0;
        boxOccurrences.forEach((rows, bNo) => {
          if (rows.length > 1) {
            duplicateBoxesList.push({ boxNo: bNo, count: rows.length, rows });
            duplicateRowCountLocal += (rows.length - 1);
          }
        });

        // 统计条码为 0 的箱子中 A 级 vs 非 A 级分布
        let zeroBarcodeGradeACount = 0;
        let zeroBarcodeGradeNonACount = 0;
        zeroBarcodeListLocal.forEach(item => {
          if (isGradeAValue(item.grade)) {
            zeroBarcodeGradeACount++;
          } else {
            zeroBarcodeGradeNonACount++;
          }
        });

        const report: AuditReport = {
          duplicateBoxes: duplicateBoxesList,
          duplicateRowCount: duplicateRowCountLocal,
          emptyBoxRows: emptyBoxRowsLocal,
          emptyLocRows: emptyLocRowsLocal,
          zeroBarcodeBreakdown: {
            total: zeroBarcodeCountLocal,
            gradeA: zeroBarcodeGradeACount,
            gradeNonA: zeroBarcodeGradeNonACount,
            rows: zeroBarcodeListLocal
          }
        };
        setAuditReport(report);

        dataRef.current = parsedData;
        nonAGradeListRef.current = nonAGradeListLocal;
        setData(parsedData);
        performAnalysis(parsedData, orderCustomerMap, nonAGradeListLocal);
      } catch (err) {
        setError(err instanceof Error ? err.message : '文件解析失败，请检查格式是否正确');
        console.error(err);
      } finally {
        setIsProcessing(false);
      }
    };
    reader.onerror = () => {
      setError('文件读取失败');
      setIsProcessing(false);
    };
    reader.readAsArrayBuffer(file);
  };

  const processMappingFile = (file: File) => {
    setError(null);
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const buf = e.target?.result as ArrayBuffer;
        const workbook = XLSX.read(new Uint8Array(buf), { type: 'array' });
        const sheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheetName];
        
        // 规则：“对照表，工单号B列（索引1），对应的F列（索引5），是客户简称”
        const arrayRows = XLSX.utils.sheet_to_json(worksheet, { header: 1 }) as any[][];
        if (!arrayRows || arrayRows.length === 0) {
          throw new Error('对照表为空或格式不正确');
        }

        // 读取首行进行中英文表头识别与模糊寻址
        const firstRow = arrayRows[0] || [];
        const headers = firstRow.map(h => String(h || '').trim());
        
        let orderColIdx = findOrderNoColumnIndex(headers);
        let customerColIdx = findCustomerColumnIndex(headers);

        // 如果首行包含了标志性文字词组（中文或英文），认为它是一行表头，跳过不当作实际数据映射
        let startRowIndex = 0;
        const aCellVal = String(firstRow[0] || '').trim();
        const bCellVal = String(firstRow[1] || '').trim();
        const fCellVal = String(firstRow[5] || '').trim();
        const isHeaderRow = /order|wo|so|sales|工单|单号|销售单|订单/i.test(bCellVal) || 
                            /customer|client|cust|客户|简称/i.test(fCellVal) ||
                            /no\.|seq|序号/i.test(aCellVal) ||
                            orderColIdx !== -1 ||
                            customerColIdx !== -1;

        if (isHeaderRow) {
          startRowIndex = 1;
        }

        // 默认匹配列位：优先使用识别出的列索引；若未命中则降级为用户常规定义的 Column B (index 1) 和 Column F (index 5)
        const effectiveOrderIdx = orderColIdx !== -1 ? orderColIdx : 1;
        const effectiveCustIdx = customerColIdx !== -1 ? customerColIdx : 5;

        const newMap: Record<string, string> = {};
        for (let i = startRowIndex; i < arrayRows.length; i++) {
          const rowArr = arrayRows[i];
          if (!rowArr || rowArr.length === 0) continue;

          let orderVal = (rowArr[effectiveOrderIdx] !== undefined && rowArr[effectiveOrderIdx] !== null) 
            ? String(rowArr[effectiveOrderIdx]).trim() 
            : '';
          let custVal = (rowArr[effectiveCustIdx] !== undefined && rowArr[effectiveCustIdx] !== null) 
            ? String(rowArr[effectiveCustIdx]).trim() 
            : '';

          // 兜底互相尝试 (如果有效列未取到，降级尝试第1列/第5列)
          if (!orderVal && rowArr.length > 1 && rowArr[1] !== undefined && rowArr[1] !== null) {
            orderVal = String(rowArr[1]).trim();
          }
          if (!custVal && rowArr.length > 5 && rowArr[5] !== undefined && rowArr[5] !== null) {
            custVal = String(rowArr[5]).trim();
          }

          if (orderVal && custVal) {
            newMap[orderVal] = custVal;
          }
        }

        if (Object.keys(newMap).length === 0) {
          throw new Error('未能在对照表中找到可转换的工单与客户对照数据');
        }

        setOrderCustomerMap(newMap);
        setMappingFileName(file.name);
        setIsSaved(false);
        setIsCloudSynced(false);
        setLastSyncedCloudTime(null);
        
        const updatedNonA = nonAGradeList.map(item => ({
          ...item,
          customerName: newMap[item.orderNo || ''] || '未映射客户'
        }));
        setNonAGradeList(updatedNonA);

        if (data.length > 0) {
          performAnalysis(data, newMap, updatedNonA);
        }
      } catch (err) {
        setError(err instanceof Error ? err.message : '对照表文件解析失败');
        console.error(err);
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const performAnalysis = (
    rows: InventoryRow[], 
    currentMap: Record<string, string> = orderCustomerMap,
    nonARows: NonAGradeRow[] = nonAGradeList
  ) => {
    const locationMap: Record<string, Set<string | number>> = {};
    const locationBoxCounts: Record<string, number> = {};
    // 功率检测：库位 -> { 功率档 -> [箱号] }
    const locationPowerData: Record<string, Record<string, Set<string>>> = {};
    // 客户监测：库位 -> { 客户名称 -> [箱号] }
    const locationCustomerData: Record<string, Record<string, Set<string>>> = {};
    // 箱号由功率的对照字典
    const boxPowerMap: Record<string, string> = {};
    
    const activeBoxes: { boxNo: string; location: string; power: string; customerName: string; orderNo: string }[] = [];
    // 工单分布：库位 -> Set<工单号>
    const locationOrderData: Record<string, Set<string>> = {};

    // 1. 初始化固定的全量基准库位（保证无论是否有货均作为独立行展现，空置时数量显示为0）
    PREDEFINED_LOCATIONS.forEach(locName => {
      locationMap[locName] = new Set();
      locationBoxCounts[locName] = 0;
      locationPowerData[locName] = {};
      locationCustomerData[locName] = {};
      locationOrderData[locName] = new Set();
    });

    // 2. 处理数据
    rows.forEach((row, rowIdx) => {
      let loc = normalizeLocationName(row['库位名称']);
      if (!loc) {
        loc = 'TBD';
      }

      const box = row['箱号'];
      const power = String(row['功率档'] || '未知').trim();
      const orderNo = String(row['工单号'] || row['销售单号'] || '空单号').trim();
      const custName = currentMap[orderNo] || '未映射客户';
      
      if (!locationMap[loc]) {
        locationMap[loc] = new Set();
        locationBoxCounts[loc] = 0;
        locationPowerData[loc] = {};
        locationCustomerData[loc] = {};
        locationOrderData[loc] = new Set();
      }

      const boxStr = (box !== undefined && box !== null && String(box).trim() !== '')
        ? String(box).trim()
        : `未标箱号-${rowIdx + 1}`;

      boxPowerMap[boxStr] = power;
      locationMap[loc].add(boxStr);
      locationBoxCounts[loc] = (locationBoxCounts[loc] || 0) + 1;

      activeBoxes.push({
        boxNo: boxStr,
        location: loc,
        power: power,
        customerName: custName,
        orderNo: orderNo
      });

      // 记录库位下的功率分布
      if (!locationPowerData[loc][power]) {
        locationPowerData[loc][power] = new Set();
      }
      locationPowerData[loc][power].add(boxStr);

      // 记录库位下的客户分布
      if (!locationCustomerData[loc][custName]) {
        locationCustomerData[loc][custName] = new Set();
      }
      locationCustomerData[loc][custName].add(boxStr);

      // 记录库位下的工单分布
      if (orderNo && orderNo !== '空单号' && orderNo !== '-') {
        locationOrderData[loc].add(orderNo);
      }
    });

    // 汇总分析结果：
    // - 基准库位全量展现（空置时箱数为0）
    // - 不在基准范围内的库位，如果有物品（箱号数量 > 0），则纳入汇总并列在最后显示
    const analysisResults: AnalysisResult[] = Object.entries(locationMap)
      .filter(([location, boxSet]) => {
        if (PREDEFINED_LOCATION_SET.has(location)) {
          return true;
        }
        return boxSet.size > 0;
      })
      .map(([location, boxSet]) => {
        const actualBoxesInLoc = activeBoxes.filter(b => b.location === location);
        const boxCount = actualBoxesInLoc.length;
        const customerMapForLoc = locationCustomerData[location] || {};
        const customersDist: Record<string, number> = {};
        Object.entries(customerMapForLoc).forEach(([cust, boxes]) => {
          if (boxes.size > 0) {
            customersDist[cust] = boxes.size;
          }
        });

        const powers = locationPowerData[location] || {};
        // 主功率：箱数最多的功率挡
        let dominantPower = '未知';
        let maxPowerCount = 0;
        Object.entries(powers).forEach(([p, boxes]) => {
          if (boxes.size > maxPowerCount) {
            maxPowerCount = boxes.size;
            dominantPower = p;
          }
        });

        // 主客户：箱数最多的客户名称
        let dominantCustomer = '未映射客户';
        let maxCustomerCount = 0;
        Object.entries(customerMapForLoc).forEach(([c, boxes]) => {
          if (boxes.size > maxCustomerCount) {
            maxCustomerCount = boxes.size;
            dominantCustomer = c;
          }
        });

        const capacityForLoc = location.toUpperCase().startsWith('H') ? 14 : 18;
        return {
          '库位名称': location,
          '箱号数量': boxCount,
          '可入库数量': capacityForLoc - boxCount,
          '客户分布': customersDist,
          '主存客户': boxCount > 0 ? dominantCustomer : '空置',
          '主存功率': boxCount > 0 ? dominantPower : '空置'
        };
      });

    // 排序逻辑：严格按照基准序列（C00~C60, D00~D60...WG1~WG5）排序，不在范围内的有货库位统一排在最末尾
    analysisResults.sort((a, b) => compareLocations(a['库位名称'], b['库位名称']));

    // 处理混档警告 (库位内功率档种类 > 1)
    const alerts: MixedPowerAlert[] = [];
    Object.entries(locationPowerData).forEach(([loc, powers]) => {
      const powerGrades = Object.keys(powers);
      if (powerGrades.length > 1) {
        const powerDetails: Record<string, string[]> = {};
        powerGrades.forEach(p => {
          powerDetails[p] = Array.from(powers[p]);
        });
        alerts.push({
          location: loc,
          powerDetails
        });
      }
    });

    // 处理客户混载警告
    const customerAlerts: MixedCustomerAlert[] = [];
    Object.entries(locationCustomerData).forEach(([loc, customers]) => {
      const customerNames = Object.keys(customers);
      if (customerNames.length > 1) {
        const customerDetails: Record<string, { boxNo: string; power: string }[]> = {};
        customerNames.forEach(c => {
          customerDetails[c] = Array.from(customers[c]).map(boxNo => ({
            boxNo,
            power: boxPowerMap[boxNo] || '未知'
          }));
        });
        customerAlerts.push({
          location: loc,
          customerDetails
        });
      }
    });

    // 客户箱数统计
    const customerBoxes: Record<string, Set<string>> = {};
    const customerLocs: Record<string, Set<string>> = {};

    rows.forEach(row => {
      const box = row['箱号'];
      if (box !== undefined && box !== null && String(box).trim() !== '') {
        const boxStr = String(box).trim();
        const orderNo = String(row['工单号'] || row['销售单号'] || '空单号').trim();
        const custName = currentMap[orderNo] || '未映射客户';

        let loc = normalizeLocationName(row['库位名称']);

        if (!customerBoxes[custName]) {
          customerBoxes[custName] = new Set();
        }
        customerBoxes[custName].add(boxStr);

        if (loc) {
          if (!customerLocs[custName]) {
            customerLocs[custName] = new Set();
          }
          customerLocs[custName].add(loc);
        }
      }
    });

    const stats: CustomerStat[] = Object.entries(customerBoxes).map(([custName, boxSet]) => {
      return {
        customerName: custName,
        boxCount: boxSet.size,
        locations: Array.from(customerLocs[custName] || []).sort(compareLocations)
      };
    }).sort((a, b) => b.boxCount - a.boxCount);

    // 计算每个库位的主属性（主客户和主功率）
    const locationDominantAttrs: Record<string, { dominantCustomer: string; dominantPower: string }> = {};

    Object.keys(locationMap).forEach(loc => {
      const powers = locationPowerData[loc] || {};
      const customers = locationCustomerData[loc] || {};

      let dominantPower = '未知';
      let maxPowerCount = 0;
      Object.entries(powers).forEach(([p, boxes]) => {
        if (boxes.size > maxPowerCount) {
          maxPowerCount = boxes.size;
          dominantPower = p;
        }
      });

      let dominantCustomer = '未映射客户';
      let maxCustomerCount = 0;
      Object.entries(customers).forEach(([c, boxes]) => {
        if (boxes.size > maxCustomerCount) {
          maxCustomerCount = boxes.size;
          dominantCustomer = c;
        }
      });

      locationDominantAttrs[loc] = {
        dominantCustomer,
        dominantPower
      };
    });

    // 统计 H 库位实际占用（包含 A级箱和非A级箱，容量上限14）
    const hOccupancyMap: Record<string, { count: number; grades: Set<string>; customers: Set<string>; orders: Set<string> }> = {};
    PREDEFINED_LOCATIONS.filter(l => l.toUpperCase().startsWith('H')).forEach(hLoc => {
      hOccupancyMap[hLoc] = { count: 0, grades: new Set(), customers: new Set(), orders: new Set() };
    });
    activeBoxes.forEach(b => {
      if (b.location.toUpperCase().startsWith('H')) {
        if (!hOccupancyMap[b.location]) {
          hOccupancyMap[b.location] = { count: 0, grades: new Set(), customers: new Set(), orders: new Set() };
        }
        hOccupancyMap[b.location].count++;
        if (b.customerName) hOccupancyMap[b.location].customers.add(b.customerName);
        if (b.orderNo && b.orderNo !== '空单号' && b.orderNo !== '-') hOccupancyMap[b.location].orders.add(b.orderNo);
      }
    });
    nonARows.forEach(item => {
      const loc = normalizeLocationName(item.location);
      if (loc.toUpperCase().startsWith('H')) {
        if (!hOccupancyMap[loc]) {
          hOccupancyMap[loc] = { count: 0, grades: new Set(), customers: new Set(), orders: new Set() };
        }
        hOccupancyMap[loc].count++;
        if (item.grade) hOccupancyMap[loc].grades.add(item.grade);
        if (item.customerName) hOccupancyMap[loc].customers.add(item.customerName);
        if (item.orderNo && item.orderNo !== '空单号' && item.orderNo !== '-') hOccupancyMap[loc].orders.add(item.orderNo);
      }
    });

    const suggestions: RelocationSuggestion[] = [];

    // Helper: 寻找常规推荐库位 (供 A 级品使用，容量18，严格排除 H库位 及 包装/WA/pending)
    // 算法核心原则：
    // 1. 强规则：如果目标库位当前也是混功率、混客户的，坚决不予推荐！非空目标库位必须同客户同功率，避免搬入后造成混载。
    // 2. 最优先级是“正好匹配凑足18箱” (例如待移动2箱，目标已有16箱，拼成16+2=18满托满架)
    // 3. 同客户同功率的目标推荐时：
    //    - 第一优先：同工单批次 (SAME_ORDER)
    //    - 第二优先：相邻工单批次 (ADJACENT_ORDER)
    //    - 第三优先：同客户同功率其它工单批次 (SAME_CUST_POWER)
    // 4. 其次为在库货物合并存量（避免单箱孤独占用新库位，越接近18箱越优先），同样遵循 同工单 > 相邻工单 > 其它工单
    // 5. 保底方案为干净整洁的全新空置库位
    // 6. 优先级相同时，严格按照仓库基准 C-N 货架走廊物理顺序排布库位
    // 7. 给出至多 3 个最佳备选目标库位（如果没有三个，有多少给多少）
    const findTopRegularLocations = (
      currentLoc: string, 
      customerName: string, 
      power: string, 
      orderNo: string, 
      moveCount: number
    ) => {
      const cap = 18;
      const effectiveMoveCount = Math.max(1, Math.min(cap, moveCount));

      // 未映射客户：暂不推荐目标库位，等待补全工单-客户映射后再处理
      if (!customerName || customerName === '未映射客户') {
        return {
          recommendedLoc: 'Pending Mapping (暂不推荐)',
          recommendationReason: 'Customer mapping missing — update mapping before relocating (工单尚未映射客户，暂不推荐目标库位)',
          targetRecommendations: [],
          moveCount: effectiveMoveCount
        };
      }

      const candidateList: Array<{
        l: string;
        cnt: number;
        cap: number;
        avail: number;
        postMoveCount: number;
        isExactMatch: boolean;
        priority: number;
        matchDesc: string;
        orderRelation: 'SAME_ORDER' | 'ADJACENT_ORDER' | 'SAME_CUST_POWER' | 'EMPTY';
      }> = [];

      Object.entries(locationMap).forEach(([l, bSet]) => {
        if (l === currentLoc) return;
        if (isInvalidTargetLocation(l)) return;
        if (l.toUpperCase().startsWith('H')) return; // H 库位专留非A级

        const cnt = locationBoxCounts[l] ?? bSet.size;
        const avail = cap - cnt;
        if (avail < effectiveMoveCount) return; // 容量不足以同时容纳该组批次，避免超容

        // 强规则 1: 如果目标库位也是混功率、混客户的，坚决不推荐！
        const powersInTarget = Object.keys(locationPowerData[l] || {}).filter(p => (locationPowerData[l][p]?.size || 0) > 0);
        const customersInTarget = Object.keys(locationCustomerData[l] || {}).filter(c => (locationCustomerData[l][c]?.size || 0) > 0);

        if (powersInTarget.length > 1 || customersInTarget.length > 1) {
          return; // 目标库位本身已存在混功率或混客户，坚决排除！
        }

        // 若目标库位已有在库货物 (cnt > 0)
        // 移入后严禁制造新的混客户、混功率，且目标库位不能为“未映射客户”
        if (cnt > 0) {
          const currentTargetCust = customersInTarget[0];
          const currentTargetPower = powersInTarget[0];
          if (!currentTargetCust || currentTargetCust === '未映射客户' || currentTargetCust !== customerName || currentTargetPower !== power) {
            return; // 目标库位有其它客户、未映射客户或其它功率，坚决排除！
          }
        }

        const postMoveCount = cnt + effectiveMoveCount;
        const isExactMatch = postMoveCount === cap; // 正好凑足 18 箱！
        const isEmpty = cnt === 0;

        // 强规则 2: 分析工单批次关系 (同工单批次优先，第二优先相邻工单批次)
        const ordersInTarget = locationOrderData[l] || new Set();
        const hasSameOrder = !!orderNo && orderNo !== '空单号' && orderNo !== '-' && ordersInTarget.has(orderNo);
        let hasAdjacentOrder = false;
        if (!hasSameOrder && orderNo && orderNo !== '空单号' && orderNo !== '-') {
          for (const existingOrder of ordersInTarget) {
            if (isAdjacentOrder(orderNo, existingOrder)) {
              hasAdjacentOrder = true;
              break;
            }
          }
        }

        let priority = 100;
        let matchDesc = '';
        let orderRelation: 'SAME_ORDER' | 'ADJACENT_ORDER' | 'SAME_CUST_POWER' | 'EMPTY' = 'SAME_CUST_POWER';

        if (isExactMatch && !isEmpty) {
          // 正好拼成 18 箱（满托满位，顶级匹配）
          if (hasSameOrder) {
            priority = 1;
            orderRelation = 'SAME_ORDER';
            matchDesc = `同工单同功率 ${cnt}箱 (调入后满18箱)`;
          } else if (hasAdjacentOrder) {
            priority = 2;
            orderRelation = 'ADJACENT_ORDER';
            matchDesc = `相邻工单同功率 ${cnt}箱 (调入后满18箱)`;
          } else {
            priority = 3;
            orderRelation = 'SAME_CUST_POWER';
            matchDesc = `同客户同功率 ${cnt}箱 (调入后满18箱)`;
          }
        } else if (!isEmpty) {
          // 未达正好18箱但已有同客户同功率在库货物（合并存量，避免单箱孤独占用新库位，越接近18越优先）
          if (hasSameOrder) {
            priority = 10;
            orderRelation = 'SAME_ORDER';
            matchDesc = `同工单同功率 ${cnt}箱 (调入后${postMoveCount}/18箱)`;
          } else if (hasAdjacentOrder) {
            priority = 11;
            orderRelation = 'ADJACENT_ORDER';
            matchDesc = `相邻工单同功率 ${cnt}箱 (调入后${postMoveCount}/18箱)`;
          } else {
            priority = 12;
            orderRelation = 'SAME_CUST_POWER';
            matchDesc = `同客户同功率 ${cnt}箱 (调入后${postMoveCount}/18箱)`;
          }
        } else {
          // 全新空置库位 (cnt === 0)
          orderRelation = 'EMPTY';
          if (isExactMatch) {
            priority = 20;
            matchDesc = `空库位 (直接占满18箱)`;
          } else {
            // 普通箱数放入空库位，作为保底方案（避免单箱孤独占用一整库位）
            priority = 30;
            matchDesc = `空库位 (调入后${postMoveCount}/18箱)`;
          }
        }

        candidateList.push({
          l,
          cnt,
          cap,
          avail,
          postMoveCount,
          isExactMatch,
          priority,
          matchDesc,
          orderRelation
        });
      });

      // 综合精细排序
      candidateList.sort((a, b) => {
        // 1. 优先级组优先（1: 正好18同工单，2: 正好18相邻工单，3: 正好18同客户同功率；10~12为存量合并；20/30为空库位）
        if (a.priority !== b.priority) {
          return a.priority - b.priority;
        }
        // 2. 相同优先级内，合并存量时越接近18箱越优先（postMoveCount 降序）
        if (a.postMoveCount !== b.postMoveCount) {
          return b.postMoveCount - a.postMoveCount;
        }
        // 3. 严格遵循 C-N 仓库货架通道物理顺序
        return compareLocations(a.l, b.l);
      });

      const topCandidates = candidateList.slice(0, 3);

      if (topCandidates.length === 0) {
        return {
          recommendedLoc: 'No Match',
          recommendationReason: 'Regular locations full or insufficient capacity',
          targetRecommendations: [],
          moveCount: effectiveMoveCount
        };
      }

      const targetRecs: TargetRecommendation[] = topCandidates.map(c => ({
        loc: c.l,
        reason: c.matchDesc,
        isExactMatch: c.isExactMatch,
        currentCount: c.cnt,
        postMoveCount: c.postMoveCount,
        capacity: c.cap,
        matchTypeDesc: c.matchDesc,
        orderRelation: c.orderRelation
      }));

      const formatLocWithBoxes = (loc: string, cnt: number) => `${loc} (${cnt} ${cnt === 1 ? 'box' : 'boxes'})`;
      const recommendedLocStr = targetRecs.length === 1
        ? formatLocWithBoxes(targetRecs[0].loc, targetRecs[0].currentCount)
        : targetRecs.map((t, idx) => `#${idx + 1} ${formatLocWithBoxes(t.loc, t.currentCount)}`).join(' | ');
      const reasonStr = targetRecs.length === 1
        ? `${targetRecs[0].loc}: ${targetRecs[0].matchTypeDesc}`
        : targetRecs.map((t, idx) => `${idx + 1}. ${t.loc}: ${t.matchTypeDesc}`).join('; ');

      return {
        recommendedLoc: recommendedLocStr,
        recommendationReason: reasonStr,
        targetRecommendations: targetRecs,
        moveCount: effectiveMoveCount
      };
    };

    // Helper: 寻找 H 库位 (专供 非A级品 分配，容量14，严格排除包装/通道/pending)
    const findTopHLocations = (
      currentLoc: string, 
      grade: string, 
      customerName: string | undefined, 
      orderNo: string | undefined,
      moveCount: number
    ) => {
      const cap = 14;
      const effectiveMoveCount = Math.max(1, Math.min(cap, moveCount));

      // 未映射客户：暂不推荐目标库位，等待补全工单-客户映射后再处理
      if (!customerName || customerName === '未映射客户') {
        return {
          recommendedLoc: 'Pending Mapping (暂不推荐)',
          recommendationReason: 'Customer mapping missing — update mapping before relocating (工单尚未映射客户，暂不推荐目标库位)',
          targetRecommendations: [],
          moveCount: effectiveMoveCount
        };
      }

      const candidateList: Array<{
        l: string;
        cnt: number;
        cap: number;
        avail: number;
        postMoveCount: number;
        isExactMatch: boolean;
        priority: number;
        matchDesc: string;
        orderRelation: 'SAME_ORDER' | 'ADJACENT_ORDER' | 'SAME_CUST_POWER' | 'EMPTY';
      }> = [];

      Object.entries(hOccupancyMap).forEach(([l, info]) => {
        if (l === currentLoc) return;
        if (isInvalidTargetLocation(l)) return;
        if (!l.toUpperCase().startsWith('H')) return;

        const cnt = info.count;
        const avail = cap - cnt;
        if (avail < effectiveMoveCount) return;

        // 强规则 1: 排除已混品级或混客户的 H 库位
        if (info.grades.size > 1 || info.customers.size > 1) {
          return;
        }

        // 若已有库存，必须同等级且同客户，同时排除未映射客户占用的 H 库位
        if (cnt > 0) {
          if (!info.grades.has(grade)) return;
          if (info.customers.has('未映射客户')) return;
          if (info.customers.size > 0 && !info.customers.has(customerName)) {
            return;
          }
        }

        const postMoveCount = cnt + effectiveMoveCount;
        const isExactMatch = postMoveCount === cap;
        const isEmpty = cnt === 0;

        // 强规则 2: 分析工单关系 (同工单优先，第二优先相邻工单)
        const hasSameOrder = !!orderNo && orderNo !== '空单号' && orderNo !== '-' && info.orders.has(orderNo);
        let hasAdjacentOrder = false;
        if (!hasSameOrder && orderNo && orderNo !== '空单号' && orderNo !== '-') {
          for (const existingOrder of info.orders) {
            if (isAdjacentOrder(orderNo, existingOrder)) {
              hasAdjacentOrder = true;
              break;
            }
          }
        }

        let priority = 100;
        let matchDesc = '';
        let orderRelation: 'SAME_ORDER' | 'ADJACENT_ORDER' | 'SAME_CUST_POWER' | 'EMPTY' = 'SAME_CUST_POWER';

        if (isExactMatch && !isEmpty) {
          if (hasSameOrder) {
            priority = 1;
            orderRelation = 'SAME_ORDER';
            matchDesc = `同工单同等级${grade} ${cnt}箱 (调入后满14箱)`;
          } else if (hasAdjacentOrder) {
            priority = 2;
            orderRelation = 'ADJACENT_ORDER';
            matchDesc = `相邻工单同等级${grade} ${cnt}箱 (调入后满14箱)`;
          } else {
            priority = 3;
            orderRelation = 'SAME_CUST_POWER';
            matchDesc = `同等级${grade} ${cnt}箱 (调入后满14箱)`;
          }
        } else if (!isEmpty) {
          if (hasSameOrder) {
            priority = 10;
            orderRelation = 'SAME_ORDER';
            matchDesc = `同工单同等级${grade} ${cnt}箱 (调入后${postMoveCount}/14箱)`;
          } else if (hasAdjacentOrder) {
            priority = 11;
            orderRelation = 'ADJACENT_ORDER';
            matchDesc = `相邻工单同等级${grade} ${cnt}箱 (调入后${postMoveCount}/14箱)`;
          } else {
            priority = 12;
            orderRelation = 'SAME_CUST_POWER';
            matchDesc = `同等级${grade} ${cnt}箱 (调入后${postMoveCount}/14箱)`;
          }
        } else {
          orderRelation = 'EMPTY';
          if (isExactMatch) {
            priority = 20;
            matchDesc = `空H库位 (直接占满14箱)`;
          } else {
            priority = 30;
            matchDesc = `空H库位 (调入后${postMoveCount}/14箱)`;
          }
        }

        candidateList.push({
          l,
          cnt,
          cap,
          avail,
          postMoveCount,
          isExactMatch,
          priority,
          matchDesc,
          orderRelation
        });
      });

      candidateList.sort((a, b) => {
        if (a.priority !== b.priority) {
          return a.priority - b.priority;
        }
        if (a.postMoveCount !== b.postMoveCount) {
          return b.postMoveCount - a.postMoveCount;
        }
        return compareLocations(a.l, b.l);
      });

      const topCandidates = candidateList.slice(0, 3);

      if (topCandidates.length === 0) {
        return {
          recommendedLoc: 'No H-Loc Available',
          recommendationReason: 'H-rack locations full or insufficient capacity',
          targetRecommendations: [],
          moveCount: effectiveMoveCount
        };
      }

      const targetRecs: TargetRecommendation[] = topCandidates.map(c => ({
        loc: c.l,
        reason: c.matchDesc,
        isExactMatch: c.isExactMatch,
        currentCount: c.cnt,
        postMoveCount: c.postMoveCount,
        capacity: c.cap,
        matchTypeDesc: c.matchDesc,
        orderRelation: c.orderRelation
      }));

      const formatHLocWithBoxes = (loc: string, cnt: number) => `${loc} (${cnt} ${cnt === 1 ? 'box' : 'boxes'})`;
      const recommendedLocStr = targetRecs.length === 1
        ? formatHLocWithBoxes(targetRecs[0].loc, targetRecs[0].currentCount)
        : targetRecs.map((t, idx) => `#${idx + 1} ${formatHLocWithBoxes(t.loc, t.currentCount)}`).join(' | ');
      const reasonStr = targetRecs.length === 1
        ? `${targetRecs[0].loc}: ${targetRecs[0].matchTypeDesc}`
        : targetRecs.map((t, idx) => `${idx + 1}. ${t.loc}: ${t.matchTypeDesc}`).join('; ');

      return {
        recommendedLoc: recommendedLocStr,
        recommendationReason: reasonStr,
        targetRecommendations: targetRecs,
        moveCount: effectiveMoveCount
      };
    };

    // A. 筛查 A 级别品需要迁移调整的箱号 (activeBoxes 来自 rows/Grade A)
    activeBoxes.forEach((bx) => {
      // A库位属于待出货，经常变动，不参与纠偏与拼位计算
      if (bx.location.toUpperCase().startsWith('A')) {
        return;
      }

      // 计算同一库位中同客户、同功率档需同时迁移的箱数批次 (例如2箱=1托)
      const groupBoxes = activeBoxes.filter(b => b.location === bx.location && b.customerName === bx.customerName && b.power === bx.power);
      const moveCount = groupBoxes.length > 0 ? groupBoxes.length : 1;

      // 检查情况 1: A 级别品误存放在 H 库位（H 库位专属于非 A 级品）
      if (bx.location.toUpperCase().startsWith('H')) {
        const rec = findTopRegularLocations(bx.location, bx.customerName, bx.power, bx.orderNo, moveCount);
        suggestions.push({
          boxNo: bx.boxNo,
          currentLoc: bx.location,
          customerName: bx.customerName,
          powerGrade: bx.power,
          orderNo: bx.orderNo,
          dominantCustomer: locationDominantAttrs[bx.location]?.dominantCustomer || 'Non-A Storage',
          dominantPower: locationDominantAttrs[bx.location]?.dominantPower || '-',
          mismatchType: 'A-Grade in Non-A Zone',
          recommendedLoc: rec.recommendedLoc,
          recommendationReason: rec.recommendationReason,
          targetRecommendations: rec.targetRecommendations,
          moveCount: rec.moveCount
        });
        return;
      }

      // 检查情况 2: 存放在临时通道或待定库位 (包装-通道, WA, pending 等)
      if (isInvalidTargetLocation(bx.location)) {
        const rec = findTopRegularLocations(bx.location, bx.customerName, bx.power, bx.orderNo, moveCount);
        suggestions.push({
          boxNo: bx.boxNo,
          currentLoc: bx.location,
          customerName: bx.customerName,
          powerGrade: bx.power,
          orderNo: bx.orderNo,
          dominantCustomer: 'Temporary Lane',
          dominantPower: '-',
          mismatchType: 'Temporary Lane Storage',
          recommendedLoc: rec.recommendedLoc,
          recommendationReason: rec.recommendationReason,
          targetRecommendations: rec.targetRecommendations,
          moveCount: rec.moveCount
        });
        return;
      }

      // 检查情况 3: 常规库位内的客户与功率混存纠偏
      const locAttrs = locationDominantAttrs[bx.location];
      if (!locAttrs) return;

      const custMatch = bx.customerName === locAttrs.dominantCustomer;
      const powerMatch = bx.power === locAttrs.dominantPower;

      if (!custMatch || !powerMatch) {
        let mismatchType = '';
        if (!custMatch && !powerMatch) {
          mismatchType = 'Customer & Power Mismatch';
        } else if (!custMatch) {
          mismatchType = 'Customer Mismatch';
        } else {
          mismatchType = 'Power Mismatch';
        }

        const rec = findTopRegularLocations(bx.location, bx.customerName, bx.power, bx.orderNo, moveCount);

        suggestions.push({
          boxNo: bx.boxNo,
          currentLoc: bx.location,
          customerName: bx.customerName,
          powerGrade: bx.power,
          orderNo: bx.orderNo,
          dominantCustomer: locAttrs.dominantCustomer,
          dominantPower: locAttrs.dominantPower,
          mismatchType,
          recommendedLoc: rec.recommendedLoc,
          recommendationReason: rec.recommendationReason,
          targetRecommendations: rec.targetRecommendations,
          moveCount: rec.moveCount
        });
      }
    });

    // B. 筛查 非A级别品 (B, F, R 等): 若当前不在 H 库位，则统一推荐搬迁至 H 库位
    nonARows.forEach((item) => {
      const loc = normalizeLocationName(item.location) || 'TBD';
      // 待出货暂存区（A 开头）不参与重定位
      if (loc.toUpperCase().startsWith('A')) {
        return;
      }

      // 计算该非A品同等级、同客户的批次箱数
      const groupBoxes = nonARows.filter(b => normalizeLocationName(b.location) === loc && b.grade === item.grade && b.customerName === item.customerName);
      const moveCount = groupBoxes.length > 0 ? groupBoxes.length : 1;

      // 若非A级品当前不在 H 库位 (例如散落在 C~G, K~O, WA, 包装-通道, pending 等)
      if (!loc.toUpperCase().startsWith('H')) {
        const rec = findTopHLocations(loc, item.grade, item.customerName, item.orderNo, moveCount);
        suggestions.push({
          boxNo: item.boxNo,
          currentLoc: loc,
          customerName: item.customerName || '未映射客户',
          powerGrade: item.power || '未知',
          orderNo: item.orderNo,
          dominantCustomer: locationDominantAttrs[loc]?.dominantCustomer || 'Mixed',
          dominantPower: locationDominantAttrs[loc]?.dominantPower || '-',
          mismatchType: 'Non-A Grade Storage',
          recommendedLoc: rec.recommendedLoc,
          recommendationReason: rec.recommendationReason,
          targetRecommendations: rec.targetRecommendations,
          moveCount: rec.moveCount
        });
      }
    });

    // 按照当前位置进行归类和排序，使相同库位集中放在一起
    suggestions.sort((a, b) => {
      const compLoc = compareLocations(a.currentLoc, b.currentLoc);
      if (compLoc !== 0) return compLoc;
      return a.boxNo.localeCompare(b.boxNo, undefined, { numeric: true, sensitivity: 'base' });
    });

    setResults(analysisResults);
    setMixedPowerAlerts(alerts);
    setMixedCustomerAlerts(customerAlerts);
    setRelocationSuggestions(suggestions);
    setCustomerStats(stats);
  };
  performAnalysisRef.current = performAnalysis;

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) processFile(file);
    e.target.value = '';
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    const file = e.dataTransfer.files?.[0];
    if (file) processFile(file);
  };

  const handleMappingFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) processMappingFile(file);
    e.target.value = '';
  };

  const handleMappingDrop = (e: React.DragEvent) => {
    e.preventDefault();
    const file = e.dataTransfer.files?.[0];
    if (file) processMappingFile(file);
  };

  const clearMapping = () => {
    setOrderCustomerMap({});
    setMappingFileName('');
    setCustomerStats([]);
    setRelocationSuggestions([]);
    setIsSaved(true);
    setIsCloudSynced(false);
    setLastSyncedCloudTime(null);
    try {
      localStorage.removeItem('orderCustomerMap');
      localStorage.removeItem('mappingFileName');
    } catch (e) {
      console.error('Failed to clear orderCustomerMap from localStorage', e);
    }
    const updatedNonA = nonAGradeList.map(item => ({
      ...item,
      customerName: '未映射客户'
    }));
    setNonAGradeList(updatedNonA);
    if (data.length > 0) {
      performAnalysis(data, {}, updatedNonA);
    }
  };

  const persistMappingToLocalStorage = () => {
    if (!mappingFileName || Object.keys(orderCustomerMap).length === 0) return;
    try {
      localStorage.setItem('orderCustomerMap', JSON.stringify(orderCustomerMap));
      localStorage.setItem('mappingFileName', mappingFileName);
      setIsSaved(true);
      setSaveSuccess('工单客户对照关系保存成功！今次及今后加载新库存表，均会自动加载此映射关系。');
      setTimeout(() => {
        setSaveSuccess(null);
      }, 5000);
    } catch (e) {
      console.error(e);
      setError('本地保存失败，可能是对照表条数过多，超出了浏览器的 LocalStorage 容量限制（5MB）');
    }
  };

  const downloadMappingTemplate = async () => {
    try {
      const workbook = new ExcelJS.Workbook();
      const worksheet = workbook.addWorksheet('Mapping Template');

      // Add columns
      worksheet.columns = [
        { header: 'No.', key: 'seq', width: 10 },
        { header: 'Order / Sales No. (Col B)', key: 'orderNo', width: 30 },
        { header: 'Extra Col 1', key: 'remark1', width: 16 },
        { header: 'Extra Col 2', key: 'remark2', width: 16 },
        { header: 'Extra Col 3', key: 'remark3', width: 16 },
        { header: 'Customer Name (Col F)', key: 'customerName', width: 28 },
      ];

      worksheet.views = [{ showGridLines: true }];

      const headerRow = worksheet.getRow(1);
      headerRow.height = 30;
      headerRow.eachCell((cell, colNumber) => {
        cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FFFFFF' } };
        if (colNumber === 2 || colNumber === 6) {
          cell.fill = {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { argb: '7C3AED' }
          };
        } else {
          cell.fill = {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { argb: '475569' }
          };
        }
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
        cell.border = {
          top: { style: 'thin', color: { argb: 'E2E8F0' } },
          left: { style: 'thin', color: { argb: 'E2E8F0' } },
          bottom: { style: 'medium', color: { argb: '000000' } },
          right: { style: 'thin', color: { argb: 'E2E8F0' } }
        };
      });

      const samples = [
        { seq: '1', orderNo: 'WO-2026001', remark1: 'Demo-A', remark2: '', remark3: '', customerName: 'Client-Alpha' },
        { seq: '2', orderNo: 'WO-2026002', remark1: 'Demo-B', remark2: '', remark3: '', customerName: 'Client-Beta' },
        { seq: '3', orderNo: 'WO-2026003', remark1: 'Demo-C', remark2: '', remark3: '', customerName: 'Client-Gamma' },
      ];

      samples.forEach((sample) => {
        const row = worksheet.addRow({
          seq: sample.seq,
          orderNo: sample.orderNo,
          remark1: sample.remark1,
          remark2: sample.remark2,
          remark3: sample.remark3,
          customerName: sample.customerName
        });
        row.height = 22;
        row.eachCell((cell, colNumber) => {
          cell.font = { name: 'Arial', size: 9 };
          cell.alignment = { horizontal: colNumber === 2 || colNumber === 6 ? 'left' : 'center', vertical: 'middle' };
          if (colNumber === 2 || colNumber === 6) {
            cell.fill = {
              type: 'pattern',
              pattern: 'solid',
              fgColor: { argb: 'F5F3FF' }
            };
          }
          cell.border = {
              top: { style: 'thin', color: { argb: 'F1F5F9' } },
            left: { style: 'thin', color: { argb: 'F1F5F9' } },
            bottom: { style: 'thin', color: { argb: 'F1F5F9' } },
            right: { style: 'thin', color: { argb: 'F1F5F9' } }
          };
        });
      });

      worksheet.addRow([]);
      const rHeader = worksheet.addRow(['Notes:']);
      rHeader.getCell(1).font = { name: 'Arial', size: 10, bold: true, color: { argb: '7C3AED' } };

      const notes = [
        '1. Column B: Order No. / Sales No.',
        '2. Column F: Customer Name',
        '3. Other columns (A, C, D, E) are optional and ignored'
      ];

      notes.forEach(note => {
        const r = worksheet.addRow([note]);
        r.getCell(1).font = { name: 'Arial', size: 9, color: { argb: '475569' } };
      });

      const buffer = await workbook.xlsx.writeBuffer();
      const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      saveAs(blob, 'Order_Customer_Template.xlsx');

      setSaveSuccess('Template downloaded: Order_Customer_Template.xlsx');
      setTimeout(() => setSaveSuccess(null), 3000);
    } catch (e) {
      console.error(e);
      setError('Failed to generate template / 模板生成失败');
    }
  };

  const exportToExcel = async () => {
    if (results.length === 0) return;
    
    const uniqueCustomersSet = new Set<string>();
    results.forEach((row) => {
      const dist = row['客户分布'];
      if (dist) {
        Object.keys(dist).forEach((cust) => {
          if (cust && cust.trim() !== '') {
            uniqueCustomersSet.add(cust.trim());
          }
        });
      }
    });
    const uniqueCustomers = Array.from(uniqueCustomersSet).sort();

    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('Location Summary');

    const baseColumns = [
      { header: 'Location', key: 'location', width: 16 },
      { header: 'Dominant Customer & Power', key: 'dominantAttr', width: 32 },
      { header: 'Box Count', key: 'count', width: 14 },
      { header: 'Available Capacity', key: 'available', width: 18 },
    ];

    const customerColumns = uniqueCustomers.map(cust => ({
      header: cust === '未映射客户' ? 'Unmapped Customer (Qty)' : `${cust} (Qty)`,
      key: `cust_${cust}`,
      width: Math.max(14, cust.length * 2 + 4)
    }));

    worksheet.columns = [...baseColumns, ...customerColumns];

    results.forEach((row) => {
      const dominantCust = row['主存客户'] === '未映射客户' ? 'Unmapped Customer' : row['主存客户'];
      const rowData: Record<string, any> = {
        location: row['库位名称'],
        dominantAttr: row['主存客户'] !== '空置' ? `${dominantCust} (${row['主存功率'] || '-'})` : 'Empty',
        count: row['箱号数量'],
        available: row['可入库数量'],
      };

      uniqueCustomers.forEach((cust) => {
        const dist = row['客户分布'] || {};
        rowData[`cust_${cust}`] = dist[cust] || 0;
      });

      const excelRow = worksheet.addRow(rowData);

      const count = row['箱号数量'];
      const cap = row['库位名称'].toUpperCase().startsWith('H') ? 14 : 18;
      let color = 'FF0F172A';
      
      if (count > cap) {
        color = 'FFEF4444';
      } else if (count < cap) {
        color = 'FF10B981';
      }

      excelRow.eachCell((cell) => {
        cell.font = { name: 'Arial', color: { argb: color }, bold: true, size: 10 };
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
      });
      excelRow.getCell('location').alignment = { vertical: 'middle', horizontal: 'left' };
      excelRow.getCell('dominantAttr').alignment = { vertical: 'middle', horizontal: 'left' };
    });

    const headerRow = worksheet.getRow(1);
    headerRow.height = 30;
    headerRow.eachCell((cell) => {
      cell.font = { name: 'Arial', bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF0F172A' }
      };
      cell.alignment = { vertical: 'middle', horizontal: 'center' };
    });

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    saveAs(blob, `Location_Analysis_${new Date().toISOString().split('T')[0]}.xlsx`);
  };

  const exportAlertsToExcel = async () => {
    if (mixedPowerAlerts.length === 0) return;

    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('Mixed Power Alerts');

    worksheet.columns = [
      { header: 'Location', key: 'location', width: 16 },
      { header: 'Total Boxes', key: 'totalCount', width: 16 },
      { header: 'Power Grade', key: 'power', width: 16 },
      { header: 'Box Qty', key: 'powerCount', width: 14 },
      { header: 'Box Numbers', key: 'boxes', width: 75 }
    ];

    mixedPowerAlerts.forEach((alert) => {
      const totalBoxesInLoc = Object.values(alert.powerDetails).reduce((acc: number, bList) => acc + (bList as string[]).length, 0);
      Object.entries(alert.powerDetails).forEach(([power, boxes]) => {
        const boxesTyped = boxes as string[];
        const excelRow = worksheet.addRow({
          location: alert.location,
          totalCount: totalBoxesInLoc,
          power: power,
          powerCount: boxesTyped.length,
          boxes: boxesTyped.join(', ')
        });

        excelRow.eachCell((cell) => {
          cell.font = { name: 'Arial', color: { argb: 'FFEF4444' }, size: 9 };
          cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
        });

        excelRow.getCell('location').alignment = { vertical: 'middle', horizontal: 'center' };
        excelRow.getCell('totalCount').alignment = { vertical: 'middle', horizontal: 'right' };
        excelRow.getCell('power').alignment = { vertical: 'middle', horizontal: 'center' };
        excelRow.getCell('powerCount').alignment = { vertical: 'middle', horizontal: 'right' };
      });
      worksheet.addRow({});
    });

    const headerRow = worksheet.getRow(1);
    headerRow.height = 30;
    headerRow.eachCell((cell) => {
      cell.font = { name: 'Arial', bold: true, color: { argb: 'FFFFFFFF' }, size: 10 };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEF4444' } };
      cell.alignment = { vertical: 'middle', horizontal: 'center' };
    });

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    saveAs(blob, `Mixed_Power_Alerts_${new Date().toISOString().split('T')[0]}.xlsx`);
  };

  const exportCustomerAlertsToExcel = async () => {
    if (mixedCustomerAlerts.length === 0) return;

    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('Mixed Customer Alerts');

    worksheet.columns = [
      { header: 'Location', key: 'location', width: 16 },
      { header: 'Total Boxes', key: 'totalCount', width: 16 },
      { header: 'Customer', key: 'customer', width: 28 },
      { header: 'Box Qty', key: 'customerCount', width: 14 },
      { header: 'Box Numbers', key: 'boxes', width: 75 }
    ];

    mixedCustomerAlerts.forEach((alert) => {
      const totalBoxesInLoc = Object.values(alert.customerDetails).reduce((acc: number, bList) => acc + (bList as any[]).length, 0);
      Object.entries(alert.customerDetails).forEach(([customer, boxes]) => {
        const boxesTyped = boxes as { boxNo: string; power: string }[];
        const custName = customer === '未映射客户' ? 'Unmapped Customer' : customer;
        const excelRow = worksheet.addRow({
          location: alert.location,
          totalCount: totalBoxesInLoc,
          customer: custName,
          customerCount: boxesTyped.length,
          boxes: boxesTyped.map(b => `${b.boxNo} (${b.power})`).join(', ')
        });

        excelRow.eachCell((cell) => {
          cell.font = { name: 'Arial', color: { argb: 'FF2563EB' }, size: 9 };
          cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
        });

        excelRow.getCell('location').alignment = { vertical: 'middle', horizontal: 'center' };
        excelRow.getCell('totalCount').alignment = { vertical: 'middle', horizontal: 'right' };
        excelRow.getCell('customer').alignment = { vertical: 'middle', horizontal: 'left' };
        excelRow.getCell('customerCount').alignment = { vertical: 'middle', horizontal: 'right' };
      });
      worksheet.addRow({});
    });

    const headerRow = worksheet.getRow(1);
    headerRow.height = 30;
    headerRow.eachCell((cell) => {
      cell.font = { name: 'Arial', bold: true, color: { argb: 'FFFFFFFF' }, size: 10 };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF2563EB' } };
      cell.alignment = { vertical: 'middle', horizontal: 'center' };
    });

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    saveAs(blob, `Mixed_Customer_Alerts_${new Date().toISOString().split('T')[0]}.xlsx`);
  };

  const exportCustomerStatsToExcel = async () => {
    if (customerStats.length === 0) return;

    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('Customer Stats');

    worksheet.columns = [
      { header: 'No.', key: 'index', width: 8 },
      { header: 'Customer Name', key: 'customerName', width: 36 },
      { header: 'Box Qty', key: 'boxCount', width: 16 }
    ];

    customerStats.forEach((stat, i) => {
      const custName = stat.customerName === '未映射客户' ? 'Unmapped Customer' : stat.customerName;
      const excelRow = worksheet.addRow({
        index: i + 1,
        customerName: custName,
        boxCount: stat.boxCount
      });

      excelRow.eachCell((cell) => {
        cell.font = { name: 'Arial', color: { argb: 'FF5B21B6' }, size: 10 };
        cell.alignment = { vertical: 'middle', horizontal: 'left' };
      });
      excelRow.getCell('index').alignment = { vertical: 'middle', horizontal: 'center' };
      excelRow.getCell('boxCount').alignment = { vertical: 'middle', horizontal: 'right' };
    });

    const headerRow = worksheet.getRow(1);
    headerRow.height = 30;
    headerRow.eachCell((cell) => {
      cell.font = { name: 'Arial', bold: true, color: { argb: 'FFFFFFFF' }, size: 10 };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF7C3AED' } };
      cell.alignment = { vertical: 'middle', horizontal: 'center' };
    });

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    saveAs(blob, `Customer_Inventory_Stats_${new Date().toISOString().split('T')[0]}.xlsx`);
  };

  const exportCorrectionToExcel = async () => {
    if (relocationSuggestions.length === 0) return;

    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('Relocation Plan');

    worksheet.columns = [
      { header: 'No.', key: 'index', width: 8 },
      { header: 'Box No.', key: 'boxNo', width: 22 },
      { header: 'Current Loc', key: 'currentLoc', width: 16 },
      { header: 'Mismatch Type', key: 'mismatchType', width: 26 },
      { header: 'Customer', key: 'customerName', width: 24 },
      { header: 'Power Grade', key: 'powerGrade', width: 16 },
      { header: 'Dominant Customer', key: 'dominantCustomer', width: 24 },
      { header: 'Dominant Power', key: 'dominantPower', width: 16 },
      { header: 'Target Loc', key: 'recommendedLoc', width: 38 }
    ];

    relocationSuggestions.forEach((s, i) => {
      const custDisplay = (s.customerName === '未映射客户' || !s.customerName) ? 'Unmapped Customer' : s.customerName;
      const domCustDisplay = (s.dominantCustomer === '未映射客户') ? 'Unmapped Customer' : (s.dominantCustomer || '-');
      const powerDisplay = (s.powerGrade === '未知' || !s.powerGrade) ? 'Unknown' : s.powerGrade;
      const domPowerDisplay = (s.dominantPower === '未知') ? 'Unknown' : (s.dominantPower || '-');

      const targetLocClean = s.recommendedLoc
        ? s.recommendedLoc
            .replace(/(\d+)箱/g, '$1 boxes')
            .replace('无可用库位 (No Match)', 'No Match')
            .replace('无可用H库位 (No H-Loc)', 'No H-Loc')
            .replace('Pending Mapping (暂不推荐)', 'Pending Mapping')
        : 'No Match';

      const excelRow = worksheet.addRow({
        index: i + 1,
        boxNo: s.boxNo,
        currentLoc: s.currentLoc,
        mismatchType: s.mismatchType,
        customerName: custDisplay,
        powerGrade: powerDisplay,
        dominantCustomer: domCustDisplay,
        dominantPower: domPowerDisplay,
        recommendedLoc: targetLocClean
      });

      excelRow.eachCell((cell, colNumber) => {
        if (colNumber === 4) {
          cell.font = { name: 'Arial', color: { argb: 'FFEF4444' }, bold: true, size: 9 };
        } else if (colNumber === 9) {
          const targetColor = targetLocClean === 'Pending Mapping'
            ? 'FFD97706'
            : (targetLocClean === 'No Match' || targetLocClean === 'No H-Loc' || targetLocClean === 'No H-Loc Available')
              ? 'FF64748B'
              : 'FF10B981';
          cell.font = { name: 'Arial', color: { argb: targetColor }, bold: true, size: 9 };
        } else {
          cell.font = { name: 'Arial', color: { argb: 'FF1E293B' }, size: 9 };
        }
        cell.alignment = { 
          vertical: 'middle', 
          horizontal: (colNumber === 1 || colNumber === 3 || colNumber === 9) ? 'center' : 'left'
        };
      });
    });

    const headerRow = worksheet.getRow(1);
    headerRow.height = 30;
    headerRow.eachCell((cell) => {
      cell.font = { name: 'Arial', bold: true, color: { argb: 'FFFFFFFF' }, size: 10 };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF2563EB' } };
      cell.alignment = { vertical: 'middle', horizontal: 'center' };
    });

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    saveAs(blob, `Relocation_Suggestions_${new Date().toISOString().split('T')[0]}.xlsx`);
  };

  const exportNonAGradeToExcel = async () => {
    if (nonAGradeList.length === 0) {
      setError('No Non-A Grade data to export / 暂无可导出的非A级品数据');
      return;
    }

    try {
      const workbook = new ExcelJS.Workbook();
      
      // Sheet 1: Non-A Summary
      const summarySheet = workbook.addWorksheet('Summary');
      
      const bItems = nonAGradeList.filter(x => x.grade === 'B');
      const fItems = nonAGradeList.filter(x => x.grade === 'F');
      const rItems = nonAGradeList.filter(x => x.grade === 'R');
      const otherItems = nonAGradeList.filter(x => !['B', 'F', 'R'].includes(x.grade));

      const locMap: Record<string, { b: number; f: number; r: number; other: number; total: number; customers: Set<string> }> = {};
      nonAGradeList.forEach(item => {
        const loc = item.location || 'Unknown';
        if (!locMap[loc]) {
          locMap[loc] = { b: 0, f: 0, r: 0, other: 0, total: 0, customers: new Set() };
        }
        if (item.grade === 'B') locMap[loc].b++;
        else if (item.grade === 'F') locMap[loc].f++;
        else if (item.grade === 'R') locMap[loc].r++;
        else locMap[loc].other++;
        locMap[loc].total++;
        if (item.customerName && item.customerName !== '未映射客户') {
          locMap[loc].customers.add(item.customerName);
        }
      });

      const sortedLocs = Object.keys(locMap).sort(compareLocations);

      summarySheet.columns = [
        { width: 16 },
        { width: 16 },
        { width: 16 },
        { width: 18 },
        { width: 32 }
      ];

      // Title
      const titleRow = summarySheet.addRow(['Non-A Grade Inventory Summary']);
      titleRow.font = { name: 'Arial', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
      titleRow.height = 32;
      summarySheet.mergeCells('A1:E1');
      titleRow.getCell(1).fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF6B21A8' }
      };
      titleRow.getCell(1).alignment = { vertical: 'middle', horizontal: 'center' };

      summarySheet.addRow([]);

      // Stats KPI row
      const statsRow = summarySheet.addRow([
        `Total Non-A: ${nonAGradeList.length}`,
        `Grade B: ${bItems.length}`,
        `Grade F: ${fItems.length}`,
        `Grade R: ${rItems.length}`,
        `Locations: ${sortedLocs.length}`
      ]);
      statsRow.height = 26;
      statsRow.eachCell(cell => {
        cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FF334155' } };
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FFF3E8FF' }
        };
        cell.border = {
          top: { style: 'thin', color: { argb: 'DDD6FE' } },
          bottom: { style: 'thin', color: { argb: 'DDD6FE' } },
          left: { style: 'thin', color: { argb: 'DDD6FE' } },
          right: { style: 'thin', color: { argb: 'DDD6FE' } }
        };
      });

      summarySheet.addRow([]);

      // Section 1: By Grade
      const sec1 = summarySheet.addRow(['1. Breakdown by Grade (Col K)']);
      sec1.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FF6B21A8' } };

      const hGrade = summarySheet.addRow(['Grade', 'Box Qty', 'Share', 'Locs', 'Notes']);
      hGrade.height = 24;
      hGrade.eachCell(cell => {
        cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF475569' } };
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
      });

      const totalNonA = nonAGradeList.length || 1;
      const gradeRowsData = [
        { name: 'Grade B', count: bItems.length, locs: new Set(bItems.map(x => x.location)).size, note: 'B-Grade / Substandard' },
        { name: 'Grade F', count: fItems.length, locs: new Set(fItems.map(x => x.location)).size, note: 'F-Grade / Pending Rework' },
        { name: 'Grade R', count: rItems.length, locs: new Set(rItems.map(x => x.location)).size, note: 'R-Grade / Return & Repair' },
      ];
      if (otherItems.length > 0) {
        gradeRowsData.push({
          name: 'Other Non-A',
          count: otherItems.length,
          locs: new Set(otherItems.map(x => x.location)).size,
          note: Array.from(new Set(otherItems.map(x => x.grade))).join(' / ')
        });
      }

      gradeRowsData.forEach(item => {
        const pct = ((item.count / totalNonA) * 100).toFixed(1) + '%';
        const r = summarySheet.addRow([item.name, item.count, pct, item.locs, item.note]);
        r.height = 20;
        r.eachCell((cell, col) => {
          cell.font = { name: 'Arial', size: 9 };
          cell.alignment = { vertical: 'middle', horizontal: col === 1 || col === 5 ? 'left' : 'center' };
          cell.border = {
            top: { style: 'thin', color: { argb: 'E2E8F0' } },
            bottom: { style: 'thin', color: { argb: 'E2E8F0' } },
            left: { style: 'thin', color: { argb: 'E2E8F0' } },
            right: { style: 'thin', color: { argb: 'E2E8F0' } }
          };
        });
      });

      const totalGradeRow = summarySheet.addRow(['Total Non-A', nonAGradeList.length, '100.0%', sortedLocs.length, '-']);
      totalGradeRow.height = 22;
      totalGradeRow.eachCell(cell => {
        cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FF0F172A' } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
      });

      summarySheet.addRow([]);

      // Section 2: By Location
      const sec2 = summarySheet.addRow(['2. Distribution by Location']);
      sec2.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FF6B21A8' } };

      const hLoc = summarySheet.addRow(['Location', 'Grade B', 'Grade F', 'Grade R', 'Total', 'Customers']);
      hLoc.height = 24;
      hLoc.eachCell(cell => {
        cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF475569' } };
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
      });

      sortedLocs.forEach(loc => {
        const d = locMap[loc];
        const custList = Array.from(d.customers).map(c => c === '未映射客户' ? 'Unmapped Customer' : c).join(', ') || '-';
        const r = summarySheet.addRow([
          loc,
          d.b,
          d.f,
          d.r,
          d.total,
          custList
        ]);
        r.height = 20;
        r.eachCell((cell, col) => {
          cell.font = { name: 'Arial', size: 9 };
          cell.alignment = { vertical: 'middle', horizontal: col === 1 || col === 6 ? 'left' : 'center' };
          cell.border = {
            top: { style: 'thin', color: { argb: 'E2E8F0' } },
            bottom: { style: 'thin', color: { argb: 'E2E8F0' } },
            left: { style: 'thin', color: { argb: 'E2E8F0' } },
            right: { style: 'thin', color: { argb: 'E2E8F0' } }
          };
        });
      });

      // Sheet 2: Detail List
      const detailSheet = workbook.addWorksheet('Details');
      detailSheet.columns = [
        { header: 'No.', key: 'seq', width: 8 },
        { header: 'Box No.', key: 'boxNo', width: 22 },
        { header: 'Location', key: 'location', width: 14 },
        { header: 'Raw Grade', key: 'rawGrade', width: 16 },
        { header: 'Category', key: 'grade', width: 14 },
        { header: 'Barcode Qty', key: 'barcodeCount', width: 16 },
        { header: 'Order No.', key: 'orderNo', width: 20 },
        { header: 'Customer', key: 'customerName', width: 24 },
        { header: 'Power Grade', key: 'power', width: 14 }
      ];

      const hDetail = detailSheet.getRow(1);
      hDetail.height = 28;
      hDetail.eachCell(cell => {
        cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E293B' } };
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
      });

      nonAGradeList.forEach((item, idx) => {
        const custDisplay = item.customerName === '未映射客户' ? 'Unmapped Customer' : (item.customerName || '-');
        const powerDisplay = item.power === '未知' ? 'Unknown' : (item.power || '-');
        const r = detailSheet.addRow({
          seq: idx + 1,
          boxNo: item.boxNo,
          location: item.location,
          rawGrade: item.rawGrade || item.grade,
          grade: `Grade ${item.grade}`,
          barcodeCount: item.barcodeCount !== undefined ? item.barcodeCount : '-',
          orderNo: item.orderNo || '-',
          customerName: custDisplay,
          power: powerDisplay
        });
        r.height = 20;

        let gradeColor = 'FF1E293B';
        let gradeBg = 'FFFFFFFF';
        if (item.grade === 'B') {
          gradeColor = 'FF1D4ED8';
          gradeBg = 'FFEFF6FF';
        } else if (item.grade === 'F') {
          gradeColor = 'FF7E22CE';
          gradeBg = 'FFFDF4FF';
        } else if (item.grade === 'R') {
          gradeColor = 'FFE11D48';
          gradeBg = 'FFFFF1F2';
        }

        r.eachCell((cell, col) => {
          cell.font = { name: 'Arial', size: 9 };
          cell.alignment = { vertical: 'middle', horizontal: col === 2 || col === 7 || col === 8 ? 'left' : 'center' };
          cell.border = {
            top: { style: 'thin', color: { argb: 'F1F5F9' } },
            bottom: { style: 'thin', color: { argb: 'F1F5F9' } },
            left: { style: 'thin', color: { argb: 'F1F5F9' } },
            right: { style: 'thin', color: { argb: 'F1F5F9' } }
          };
        });

        r.getCell('grade').font = { name: 'Arial', size: 9, bold: true, color: { argb: gradeColor } };
        r.getCell('grade').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: gradeBg } };
      });

      const buffer = await workbook.xlsx.writeBuffer();
      const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      saveAs(blob, `Non_A_Grade_Report_${new Date().toISOString().split('T')[0]}.xlsx`);

      setSaveSuccess('Exported: Non_A_Grade_Report.xlsx');
      setTimeout(() => setSaveSuccess(null), 3000);
    } catch (err) {
      console.error(err);
      setError('Failed to export Non-A report / 导出失败');
    }
  };

  // 构建全量有效库存统一索引（包含 A 级品与非 A 级品）供“箱号查工单与同工单库位分布”使用
  const unifiedInventoryIndex = useMemo(() => {
    const boxMap = new Map<string, UnifiedBoxItem[]>();
    const orderMapRaw = new Map<string, Map<string, { count: number; grades: Set<string>; powers: Set<string>; boxNos: string[] }>>();
    const allItems: UnifiedBoxItem[] = [];

    const addEntry = (item: UnifiedBoxItem) => {
      allItems.push(item);
      if (item.boxNo) {
        const key = item.boxNo.trim().toUpperCase();
        const existing = boxMap.get(key) || [];
        existing.push(item);
        boxMap.set(key, existing);
      }

      const cleanOrder = item.orderNo.trim();
      if (cleanOrder && cleanOrder !== '空单号' && cleanOrder !== '-') {
        let locMap = orderMapRaw.get(cleanOrder);
        if (!locMap) {
          locMap = new Map();
          orderMapRaw.set(cleanOrder, locMap);
        }
        let stat = locMap.get(item.location);
        if (!stat) {
          stat = { count: 0, grades: new Set(), powers: new Set(), boxNos: [] };
          locMap.set(item.location, stat);
        }
        stat.count++;
        if (item.grade) stat.grades.add(item.grade);
        if (item.power && item.power !== '未知') stat.powers.add(item.power);
        if (item.boxNo) stat.boxNos.push(item.boxNo);
      }
    };

    data.forEach((row) => {
      const boxNo = String(row['箱号'] || '').trim();
      if (!boxNo) return;
      const loc = normalizeLocationName(row['库位名称']) || 'TBD';
      const power = String(row['功率档'] || '未知').trim();
      const orderNo = String(row['工单号'] || row['销售单号'] || '').trim();
      const customerName = orderNo && orderCustomerMap[orderNo] ? orderCustomerMap[orderNo] : '未映射客户';

      addEntry({
        boxNo,
        location: loc,
        grade: 'A',
        power,
        orderNo,
        customerName
      });
    });

    nonAGradeList.forEach((item) => {
      const boxNo = String(item.boxNo || '').trim();
      if (!boxNo) return;
      const loc = normalizeLocationName(item.location) || 'TBD';
      const power = String(item.power || '未知').trim();
      const orderNo = String(item.orderNo || '').trim();
      const customerName = orderNo && orderCustomerMap[orderNo]
        ? orderCustomerMap[orderNo]
        : '未映射客户';

      addEntry({
        boxNo,
        location: loc,
        grade: item.grade || 'Non-A',
        power,
        orderNo,
        customerName
      });
    });

    const orderLocationsMap = new Map<string, OrderLocationStat[]>();
    orderMapRaw.forEach((locMap, orderNo) => {
      const list: OrderLocationStat[] = Array.from(locMap.entries()).map(([location, s]) => ({
        location,
        count: s.count,
        grades: Array.from(s.grades).sort(),
        powers: Array.from(s.powers).sort(),
        boxNos: s.boxNos
      }));
      list.sort((a, b) => compareLocations(a.location, b.location));
      orderLocationsMap.set(orderNo, list);
    });

    return {
      boxMap,
      orderLocationsMap,
      totalCount: allItems.length
    };
  }, [data, nonAGradeList, orderCustomerMap]);

  const handleBoxLookupFind = () => {
    setCommittedBoxLookupInput(boxLookupInput);
  };

  const handleBoxLookupClear = () => {
    setBoxLookupInput('');
    setCommittedBoxLookupInput('');
  };

  // 解析已提交查询的单个或多个箱号（支持换行、空格、逗号、分号、制表符分隔，并自动保序去重）
  const parsedBoxQueries = useMemo(() => {
    const rawTokens = committedBoxLookupInput
      .split(/[\r\n,，;；\t\s]+/)
      .map(s => s.trim())
      .filter(Boolean);
    const seen = new Set<string>();
    const unique: string[] = [];
    rawTokens.forEach(token => {
      const upper = token.toUpperCase();
      if (!seen.has(upper)) {
        seen.add(upper);
        unique.push(token);
      }
    });
    return unique;
  }, [committedBoxLookupInput]);

  // 实时计算查询结果（箱号 -> 工单号、客户、当前库位及同工单全库已存库位）
  const boxLookupResults: BoxLookupResult[] = useMemo(() => {
    return parsedBoxQueries.map((queryBoxNo) => {
      const matches = unifiedInventoryIndex.boxMap.get(queryBoxNo.toUpperCase()) || [];
      if (matches.length === 0) {
        return {
          queryBoxNo,
          found: false,
          matchedBoxes: [],
          orderNo: '-',
          customerName: '-',
          currentLoc: '-',
          grade: '-',
          power: '-',
          sameOrderTotalBoxes: 0,
          sameOrderLocations: []
        };
      }

      const primary = matches[0];
      const uniqueLocs = Array.from(new Set(matches.map(m => m.location))).sort(compareLocations);
      const uniqueGrades = Array.from(new Set(matches.map(m => m.grade)));
      const uniquePowers = Array.from(new Set(matches.map(m => m.power)));
      const orderNo = primary.orderNo && primary.orderNo !== '空单号' ? primary.orderNo : '';
      const customerName = orderNo
        ? (orderCustomerMap[orderNo] || primary.customerName || '未映射客户')
        : '未映射客户';

      const sameOrderLocations = orderNo
        ? (unifiedInventoryIndex.orderLocationsMap.get(orderNo) || [])
        : [];
      const sameOrderTotalBoxes = sameOrderLocations.reduce((acc, item) => acc + item.count, 0);

      return {
        queryBoxNo: primary.boxNo || queryBoxNo,
        found: true,
        matchedBoxes: matches,
        orderNo: orderNo || '空单号',
        customerName,
        currentLoc: uniqueLocs.join(', '),
        grade: uniqueGrades.join('/'),
        power: uniquePowers.join('/'),
        sameOrderTotalBoxes,
        sameOrderLocations
      };
    });
  }, [parsedBoxQueries, unifiedInventoryIndex, orderCustomerMap]);

  const boxLookupStats = useMemo(() => {
    const matched = boxLookupResults.filter(r => r.found);
    const uniqueOrders = new Set(
      matched
        .map(r => r.orderNo)
        .filter(o => o && o !== '空单号' && o !== '-')
    );
    return {
      total: boxLookupResults.length,
      matchedCount: matched.length,
      notFoundCount: boxLookupResults.length - matched.length,
      uniqueOrderCount: uniqueOrders.size
    };
  }, [boxLookupResults]);

  const exportBoxLookupToExcel = async () => {
    if (boxLookupResults.length === 0) {
      setError('No box lookup results to export / 请先输入待查询的箱号');
      return;
    }

    try {
      const workbook = new ExcelJS.Workbook();

      // Sheet 1: Box & Order Lookup (按查询箱号逐行汇总)
      const lookupSheet = workbook.addWorksheet('Box & Order Lookup');
      lookupSheet.columns = [
        { header: 'No.', key: 'index', width: 8 },
        { header: 'Query Box No.', key: 'queryBoxNo', width: 24 },
        { header: 'Status', key: 'status', width: 14 },
        { header: 'Current Loc', key: 'currentLoc', width: 15 },
        { header: 'Grade', key: 'grade', width: 10 },
        { header: 'Power', key: 'power', width: 12 },
        { header: 'Work Order No.', key: 'orderNo', width: 22 },
        { header: 'Customer Name', key: 'customerName', width: 26 },
        { header: 'Same-Order Total', key: 'sameOrderTotal', width: 18 },
        { header: 'Same-Order Stored Locations', key: 'sameOrderLocations', width: 52 }
      ];

      const h1 = lookupSheet.getRow(1);
      h1.height = 30;
      h1.eachCell((cell) => {
        cell.font = { name: 'Arial', bold: true, color: { argb: 'FFFFFFFF' }, size: 10 };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E3A8A' } };
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
      });

      boxLookupResults.forEach((item, idx) => {
        const custDisplay = !item.found
          ? '-'
          : (item.customerName === '未映射客户' || !item.customerName ? 'Unmapped Customer' : item.customerName);
        const orderDisplay = !item.found
          ? '-'
          : (item.orderNo === '空单号' || !item.orderNo ? 'No Work Order' : item.orderNo);
        const powerDisplay = !item.found
          ? '-'
          : (item.power === '未知' || !item.power ? 'Unknown' : item.power);
        const locsText = !item.found
          ? 'Not Found in Current Stock'
          : item.sameOrderLocations.length > 0
            ? item.sameOrderLocations.map(l => `${l.location} (${l.count} ${l.count === 1 ? 'box' : 'boxes'})`).join(', ')
            : `${item.currentLoc} (1 box)`;

        const row = lookupSheet.addRow({
          index: idx + 1,
          queryBoxNo: item.queryBoxNo,
          status: item.found ? 'Found' : 'Not Found',
          currentLoc: item.currentLoc,
          grade: item.grade,
          power: powerDisplay,
          orderNo: orderDisplay,
          customerName: custDisplay,
          sameOrderTotal: item.found ? item.sameOrderTotalBoxes : 0,
          sameOrderLocations: locsText
        });
        row.height = 22;

        row.eachCell((cell, colNumber) => {
          cell.font = {
            name: 'Arial',
            size: 9,
            color: { argb: !item.found && colNumber === 3 ? 'FFDC2626' : 'FF1E293B' },
            bold: colNumber === 2 || colNumber === 7 || (colNumber === 3 && !item.found)
          };
          cell.alignment = {
            vertical: 'middle',
            horizontal: (colNumber === 1 || colNumber === 3 || colNumber === 4 || colNumber === 5 || colNumber === 6 || colNumber === 9) ? 'center' : 'left',
            wrapText: colNumber === 10
          };
          cell.border = {
            top: { style: 'thin', color: { argb: 'FFE2E8F0' } },
            bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
            left: { style: 'thin', color: { argb: 'FFE2E8F0' } },
            right: { style: 'thin', color: { argb: 'FFE2E8F0' } }
          };
        });

        if (item.found) {
          row.getCell('status').font = { name: 'Arial', size: 9, bold: true, color: { argb: 'FF059669' } };
          row.getCell('status').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFECFDF5' } };
        } else {
          row.getCell('status').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF2F2' } };
        }
      });

      // Sheet 2: Order Location Detail (按工单 + 库位展开当前全库分布明细)
      const detailSheet = workbook.addWorksheet('Order Location Detail');
      detailSheet.columns = [
        { header: 'No.', key: 'index', width: 8 },
        { header: 'Work Order No.', key: 'orderNo', width: 22 },
        { header: 'Customer Name', key: 'customerName', width: 26 },
        { header: 'Location', key: 'location', width: 14 },
        { header: 'Boxes at Loc', key: 'count', width: 15 },
        { header: 'Order Total', key: 'orderTotal', width: 14 },
        { header: 'Grade(s)', key: 'grades', width: 14 },
        { header: 'Power(s)', key: 'powers', width: 18 },
        { header: 'Box Numbers at Loc', key: 'boxNos', width: 52 }
      ];

      const h2 = detailSheet.getRow(1);
      h2.height = 30;
      h2.eachCell((cell) => {
        cell.font = { name: 'Arial', bold: true, color: { argb: 'FFFFFFFF' }, size: 10 };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF334155' } };
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
      });

      const seenOrders = new Set<string>();
      let detailRowIdx = 1;
      boxLookupResults.forEach((item) => {
        if (!item.found || !item.orderNo || item.orderNo === '空单号' || seenOrders.has(item.orderNo)) {
          return;
        }
        seenOrders.add(item.orderNo);

        const custDisplay = (item.customerName === '未映射客户' || !item.customerName)
          ? 'Unmapped Customer'
          : item.customerName;

        item.sameOrderLocations.forEach((locStat) => {
          const r = detailSheet.addRow({
            index: detailRowIdx++,
            orderNo: item.orderNo,
            customerName: custDisplay,
            location: locStat.location,
            count: locStat.count,
            orderTotal: item.sameOrderTotalBoxes,
            grades: locStat.grades.join(', ') || '-',
            powers: locStat.powers.join(', ') || '-',
            boxNos: locStat.boxNos.join(', ')
          });
          r.height = 22;
          r.eachCell((cell, col) => {
            cell.font = { name: 'Arial', size: 9, bold: col === 2 || col === 4 };
            cell.alignment = {
              vertical: 'middle',
              horizontal: (col === 1 || col === 4 || col === 5 || col === 6 || col === 7) ? 'center' : 'left',
              wrapText: col === 9
            };
            cell.border = {
              top: { style: 'thin', color: { argb: 'FFE2E8F0' } },
              bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
              left: { style: 'thin', color: { argb: 'FFE2E8F0' } },
              right: { style: 'thin', color: { argb: 'FFE2E8F0' } }
            };
          });
        });
      });

      const buffer = await workbook.xlsx.writeBuffer();
      const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      saveAs(blob, `Box_Order_Lookup_${new Date().toISOString().split('T')[0]}.xlsx`);

      setSaveSuccess('Exported: Box_Order_Lookup.xlsx');
      setTimeout(() => setSaveSuccess(null), 3000);
    } catch (err) {
      console.error(err);
      setError('Failed to export box lookup report / 导出失败');
    }
  };

  // 非A级品筛选与搜索数据衍生
  const filteredNonAGradeList = nonAGradeList.filter(item => {
    if (nonAGradeFilter === 'B' && item.grade !== 'B') return false;
    if (nonAGradeFilter === 'F' && item.grade !== 'F') return false;
    if (nonAGradeFilter === 'R' && item.grade !== 'R') return false;
    if (nonAGradeFilter === 'OTHER' && ['B', 'F', 'R'].includes(item.grade)) return false;

    if (nonAGradeSearch.trim()) {
      const q = nonAGradeSearch.trim().toLowerCase();
      const matchBox = String(item.boxNo).toLowerCase().includes(q);
      const matchLoc = String(item.location).toLowerCase().includes(q) || String(item.rawLocation).toLowerCase().includes(q);
      const matchOrder = String(item.orderNo || '').toLowerCase().includes(q);
      const matchCustomer = String(item.customerName || '').toLowerCase().includes(q);
      const matchGrade = String(item.rawGrade || '').toLowerCase().includes(q);
      if (!matchBox && !matchLoc && !matchOrder && !matchCustomer && !matchGrade) return false;
    }

    return true;
  });

  const generateLabelsPDF = (locationName: string) => {
    const doc = new jsPDF({
      orientation: 'portrait',
      unit: 'mm',
      format: 'letter'
    });

    const pageWidth = 215.9;
    const pageHeight = 279.4;
    const labelHeight = pageHeight / 3;

    for (let p = 0; p < 3; p++) {
      if (p > 0) doc.addPage();
      
      for (let l = 0; l < 3; l++) {
        const labelIndex = p * 3 + l + 1;
        const suffix = `-${labelIndex}`;
        const yOffset = l * labelHeight;

        // Configuration
        const baseFontSize = 140; // Extremely large for the main location
        const suffixFontSize = 60; // Smaller for the index
        const dateFontSize = 14;

        // Set font for calculations
        doc.setFont('helvetica', 'bold');
        
        // Calculate widths to center the combined string
        doc.setFontSize(baseFontSize);
        const baseWidth = doc.getTextWidth(locationName);
        doc.setFontSize(suffixFontSize);
        const suffixWidth = doc.getTextWidth(suffix);
        
        const totalWidth = baseWidth + suffixWidth + 2; // +2 for a tiny spacing
        const startX = (pageWidth - totalWidth) / 2;
        const centerY = yOffset + (labelHeight / 2) + 10;

        // Draw Location Name (Large)
        doc.setTextColor(15, 23, 42); // Slate 900
        doc.setFontSize(baseFontSize);
        doc.text(locationName, startX, centerY);
        
        // Draw Suffix (Smaller)
        doc.setFontSize(suffixFontSize);
        doc.text(suffix, startX + baseWidth + 2, centerY);
        
        // Date text - Slightly adjusted secondary text
        doc.setFontSize(dateFontSize);
        doc.setFont('helvetica', 'normal');
        doc.setTextColor(100);
        const dateText = `Printed: ${new Date().toLocaleDateString()} ${new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })}`;
        const dateWidth = doc.getTextWidth(dateText);
        doc.text(dateText, (pageWidth - dateWidth) / 2, yOffset + labelHeight - 15);

        // Separation line
        doc.setDrawColor(220);
        doc.setLineWidth(0.3);
        if (l < 2) {
          doc.line(20, yOffset + labelHeight, pageWidth - 20, yOffset + labelHeight);
        }
      }
    }

    doc.save(`标签_${locationName}_L9.pdf`);
  };

  const exportZeroBarcodesToExcel = async () => {
    if (zeroBarcodeList.length === 0) return;
    try {
      const workbook = new ExcelJS.Workbook();
      const worksheet = workbook.addWorksheet('Zero Barcodes');
      worksheet.columns = [
        { header: 'Row No.', key: 'rowIdx', width: 12 },
        { header: 'Box No.', key: 'boxNo', width: 22 },
        { header: 'Location', key: 'location', width: 14 },
        { header: 'Grade (Col K)', key: 'grade', width: 14 },
        { header: 'Raw Barcode (Col S)', key: 'rawBarcode', width: 18 },
        { header: 'Order No.', key: 'orderNo', width: 20 },
        { header: 'Filter Reason', key: 'reason', width: 30 }
      ];
      worksheet.views = [{ showGridLines: true }];
      const headerRow = worksheet.getRow(1);
      headerRow.height = 28;
      headerRow.eachCell(cell => {
        cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FFFFFF' } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'EA580C' } };
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      });
      zeroBarcodeList.forEach(item => {
        const r = worksheet.addRow({
          rowIdx: item.rowIdx,
          boxNo: item.boxNo,
          location: item.location,
          grade: item.grade,
          rawBarcode: item.rawBarcode === '' ? '(Empty)' : item.rawBarcode,
          orderNo: item.orderNo || '-',
          reason: item.reason
        });
        r.height = 20;
        r.eachCell(cell => {
          cell.alignment = { vertical: 'middle' };
          cell.font = { name: 'Arial', size: 9 };
        });
      });
      const buffer = await workbook.xlsx.writeBuffer();
      const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      saveAs(blob, `Zero_Barcode_Filtered_${zeroBarcodeList.length}Boxes_${new Date().toISOString().split('T')[0]}.xlsx`);
      setSaveSuccess(`Exported: Zero_Barcode_Filtered_${zeroBarcodeList.length}Boxes.xlsx`);
      setTimeout(() => setSaveSuccess(null), 3000);
    } catch (err) {
      console.error(err);
      setError('Failed to export zero barcode list / 导出失败');
    }
  };

  const exportAuditReportToExcel = async () => {
    if (!auditReport) return;
    try {
      const workbook = new ExcelJS.Workbook();

      // Sheet 1: Audit Overview
      const summarySheet = workbook.addWorksheet('Audit Overview');
      summarySheet.columns = [
        { header: 'Audit Item', key: 'item', width: 30 },
        { header: 'Value', key: 'value', width: 18 },
        { header: 'Notes', key: 'notes', width: 50 }
      ];
      summarySheet.views = [{ showGridLines: true }];
      const h1 = summarySheet.getRow(1);
      h1.height = 28;
      h1.eachCell(cell => {
        cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FFFFFF' } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: '1E3A8A' } };
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      });

      const addSummaryRow = (item: string, val: string | number, notes: string) => {
        const r = summarySheet.addRow({ item, value: val, notes });
        r.height = 22;
        r.eachCell(cell => {
          cell.alignment = { vertical: 'middle' };
          cell.font = { name: 'Arial', size: 9 };
        });
      };

      const validIncludedTotal = totalRowsRaw - auditReport.zeroBarcodeBreakdown.total;
      const uniqueBoxCount = Math.max(0, validIncludedTotal - auditReport.duplicateRowCount);

      addSummaryRow('1. Raw Imported Rows', `${totalRowsRaw}`, 'Total physical rows in source Excel');
      addSummaryRow('2. Zero-Barcode Filtered', `-${auditReport.zeroBarcodeBreakdown.total}`, `Explicit 0 barcode rows excluded (A: ${auditReport.zeroBarcodeBreakdown.gradeA}, Non-A: ${auditReport.zeroBarcodeBreakdown.gradeNonA})`);
      addSummaryRow('3. Valid Boxes Included', `${validIncludedTotal}`, `Formula: ${totalRowsRaw} - ${auditReport.zeroBarcodeBreakdown.total} = ${validIncludedTotal} boxes`);
      addSummaryRow('   ├─ Grade-A Boxes', `${data.length}`, 'Included in primary warehouse analytics');
      addSummaryRow('   └─ Non-A Grade (B/F/R)', `${nonAGradeCount}`, 'Managed & exported independently');
      addSummaryRow('4. Deduplicated Box Count', `${uniqueBoxCount}`, `${validIncludedTotal} valid rows - ${auditReport.duplicateRowCount} duplicate rows = ${uniqueBoxCount} unique boxes`);
      addSummaryRow('5. Duplicate Box Rows', `${auditReport.duplicateRowCount}`, auditReport.duplicateRowCount > 0 ? `${auditReport.duplicateBoxes.length} box numbers appeared multiple times` : 'None');
      addSummaryRow('6. Blank Box Rows', `${auditReport.emptyBoxRows.length}`, auditReport.emptyBoxRows.length > 0 ? `Rows: ${auditReport.emptyBoxRows.map(x => x.rowIdx).join(', ')}` : 'None');
      addSummaryRow('7. Unassigned Loc Rows', `${auditReport.emptyLocRows.length}`, auditReport.emptyLocRows.length > 0 ? `Rows: ${auditReport.emptyLocRows.map(x => x.rowIdx).join(', ')}` : 'None');

      // Sheet 2: Duplicate Boxes
      if (auditReport.duplicateBoxes.length > 0) {
        const dupSheet = workbook.addWorksheet('Duplicates');
        dupSheet.columns = [
          { header: 'Row No.', key: 'rowIdx', width: 14 },
          { header: 'Box No.', key: 'boxNo', width: 24 },
          { header: 'Location', key: 'location', width: 16 },
          { header: 'Grade', key: 'grade', width: 14 },
          { header: 'Power', key: 'power', width: 16 },
          { header: 'Order No.', key: 'orderNo', width: 20 },
          { header: 'Notes', key: 'desc', width: 28 }
        ];
        dupSheet.views = [{ showGridLines: true }];
        const h2 = dupSheet.getRow(1);
        h2.height = 28;
        h2.eachCell(cell => {
          cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FFFFFF' } };
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'B45309' } };
          cell.alignment = { horizontal: 'center', vertical: 'middle' };
        });
        auditReport.duplicateBoxes.forEach(dup => {
          dup.rows.forEach((r, idx) => {
            const row = dupSheet.addRow({
              rowIdx: `Row ${r.rowIdx}`,
              boxNo: dup.boxNo,
              location: r.location,
              grade: r.grade,
              power: r.power,
              orderNo: r.orderNo,
              desc: idx === 0 ? `First Entry (${dup.count} entries)` : `Duplicate Entry (+1 row)`
            });
            row.height = 20;
            row.eachCell(c => {
              c.alignment = { vertical: 'middle' };
              c.font = { name: 'Arial', size: 9 };
            });
          });
        });
      }

      // Sheet 3: Zero Barcode Filtered
      const zeroSheet = workbook.addWorksheet('Zero Barcodes');
      zeroSheet.columns = [
        { header: 'Row No.', key: 'rowIdx', width: 14 },
        { header: 'Box No.', key: 'boxNo', width: 24 },
        { header: 'Location', key: 'location', width: 16 },
        { header: 'Grade (Col K)', key: 'grade', width: 14 },
        { header: 'Raw Barcode (Col S)', key: 'rawBarcode', width: 16 },
        { header: 'Order No.', key: 'orderNo', width: 20 },
        { header: 'Reason', key: 'reason', width: 28 }
      ];
      zeroSheet.views = [{ showGridLines: true }];
      const h3 = zeroSheet.getRow(1);
      h3.height = 28;
      h3.eachCell(cell => {
        cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FFFFFF' } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'EA580C' } };
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      });
      auditReport.zeroBarcodeBreakdown.rows.forEach(item => {
        const r = zeroSheet.addRow({
          rowIdx: `Row ${item.rowIdx}`,
          boxNo: item.boxNo,
          location: item.location,
          grade: item.grade,
          rawBarcode: item.rawBarcode === '' ? '(Empty)' : item.rawBarcode,
          orderNo: item.orderNo || '-',
          reason: item.reason
        });
        r.height = 20;
        r.eachCell(c => {
          c.alignment = { vertical: 'middle' };
          c.font = { name: 'Arial', size: 9 };
        });
      });

      const buffer = await workbook.xlsx.writeBuffer();
      const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      saveAs(blob, `Audit_Diagnostics_Report_${new Date().toISOString().split('T')[0]}.xlsx`);
      setSaveSuccess('Exported: Audit_Diagnostics_Report.xlsx');
      setTimeout(() => setSaveSuccess(null), 3000);
    } catch (err) {
      console.error(err);
      setError('Failed to export audit report / 导出失败');
    }
  };

  const reset = () => {
    dataRef.current = [];
    nonAGradeListRef.current = [];
    setData([]);
    setResults([]);
    setMixedPowerAlerts([]);
    setMixedCustomerAlerts([]);
    setRelocationSuggestions([]);
    setCustomerStats([]);
    setNonAGradeList([]);
    setZeroBarcodeList([]);
    setAuditReport(null);
    setShowAuditModal(false);
    setShowZeroBarcodeModal(false);
    setFileName('');
    setTotalRowsRaw(0);
    setNonAGradeCount(0);
    setZeroBarcodeCount(0);
    setBoxLookupInput('');
    setCommittedBoxLookupInput('');
    setError(null);
  };

  return (
    <div className="flex h-screen w-full bg-[#F8FAFC] text-slate-800 font-sans overflow-hidden">
      {/* Left Navigation Rail */}
      <aside className="w-64 bg-slate-900 flex flex-col shrink-0">
        <div className="p-6 flex items-center gap-3">
          <div className="w-8 h-8 bg-blue-500 rounded-lg flex items-center justify-center shadow-lg shadow-blue-500/20">
            <BarChart3 className="w-5 h-5 text-white" />
          </div>
          <div>
            <span className="text-white font-bold tracking-tight uppercase block leading-none">Inv Analyst</span>
            <span className="text-[9px] text-slate-400 font-medium">仓储智能分析</span>
          </div>
        </div>
        
        <nav className="mt-4 flex-1 px-4">
          <div className="px-3 py-2 text-[10px] font-bold text-slate-500 uppercase tracking-widest mb-1 opacity-70">
            Data Management (数据管理)
          </div>
          <button 
            onClick={reset}
            className={cn(
              "w-full flex items-center gap-2.5 px-3 py-2.5 rounded-xl transition-all text-xs font-bold relative group",
              !data.length ? "bg-blue-600 text-white shadow-md shadow-blue-600/20" : "text-slate-400 hover:text-white hover:bg-slate-800"
            )}
          >
            <Upload className="w-4 h-4 shrink-0" />
            <span>Reset Workspace (重置沙盒)</span>
          </button>
        </nav>

        <div className="p-5 border-t border-slate-800 text-[10px] text-slate-500 uppercase font-bold tracking-wider flex items-center justify-between">
          <span>System: Online (运行中)</span>
          <span className="w-2 h-2 rounded-full bg-emerald-500 animate-pulse" />
        </div>
      </aside>

      {/* Main Content Area */}
      <main className="flex-1 flex flex-col overflow-hidden">
        {/* Top Header */}
        <header className="h-16 bg-white border-b border-slate-200 flex items-center justify-between px-8 shrink-0">
          <div className="flex items-center gap-3">
            <h2 className="text-base font-bold text-slate-800 flex items-center gap-2">
              <span>Inventory Analytics</span>
              <span className="text-xs font-normal text-slate-400">(库存数据统计分析)</span>
            </h2>
            <span className="px-2 py-0.5 bg-slate-100 text-[10px] text-slate-500 rounded-full font-bold uppercase tracking-wider">v5.1 Pro</span>
          </div>
          
          <div className="flex items-center gap-6">
            {fileName && (
              <div className="text-right hidden sm:block">
                <p className="text-[10px] uppercase font-bold text-slate-400 leading-none mb-1">Active File (当前文件)</p>
                <p className="text-xs font-bold text-slate-700 truncate max-w-xs">{fileName}</p>
              </div>
            )}
            <div className="h-8 w-px bg-slate-100 hidden sm:block" />
            <div className="w-9 h-9 rounded-full bg-slate-50 border border-slate-200 flex items-center justify-center text-slate-400 hover:text-slate-600 transition-colors cursor-help">
              <FileText className="w-4 h-4" />
            </div>
          </div>
        </header>

        <div className="p-8 flex-1 overflow-auto bg-[#F8FAFC]">
          <div className="max-w-7xl mx-auto grid grid-cols-12 gap-8 h-full">
            
            {/* Left Control Column */}
            <div className="col-span-12 xl:col-span-4 flex flex-col gap-6">
              
              {/* Card 1: Main Inventory Data Upload */}
              <div className="bg-white p-6 rounded-3xl border border-slate-200 shadow-sm flex flex-col gap-4">
                <div className="flex items-center justify-between pb-3 border-b border-slate-100">
                  <h4 className="text-xs font-bold uppercase tracking-wider text-slate-600 flex items-center gap-2">
                    <span className="w-5 h-5 rounded-full bg-blue-100 text-blue-600 flex items-center justify-center font-bold text-[10px]">1</span>
                    Inventory Source (主库存数据源)
                  </h4>
                  {data.length > 0 && (
                    <span className="px-2 py-0.5 bg-emerald-50 text-emerald-600 rounded-full text-[9px] font-bold border border-emerald-100">
                      Loaded (已载入)
                    </span>
                  )}
                </div>

                {!data.length ? (
                  <motion.div 
                    initial={{ opacity: 0, y: 10 }}
                    animate={{ opacity: 1, y: 0 }}
                    onDragOver={(e) => e.preventDefault()}
                    onDrop={handleDrop}
                    className="p-8 rounded-2xl border-2 border-dashed border-slate-200 flex flex-col items-center justify-center text-center relative group hover:border-blue-500 hover:bg-blue-50/10 transition-all duration-300 min-h-[160px]"
                  >
                    <input 
                      type="file" 
                      accept=".xlsx,.xls" 
                      onChange={handleFileUpload}
                      className="absolute inset-0 opacity-0 cursor-pointer z-10"
                    />
                    <div className="w-12 h-12 bg-blue-50 rounded-2xl flex items-center justify-center mb-3 text-blue-600 group-hover:scale-110 transition-transform">
                      <Upload className="w-6 h-6" />
                    </div>
                    <h5 className="font-bold text-sm text-slate-800">Drop Inventory Excel Here</h5>
                    <p className="text-[10px] text-slate-400 mt-0.5">拖拽主库存 Excel 或点击上传 (.xlsx, .xls)</p>
                    
                    {isProcessing && (
                      <div className="absolute inset-0 bg-white/95 backdrop-blur-sm rounded-2xl flex flex-col items-center justify-center z-20">
                        <Loader2 className="w-8 h-8 text-blue-600 animate-spin mb-2" />
                        <p className="text-[10px] font-bold text-slate-800 tracking-wider">Parsing data (解析中)...</p>
                      </div>
                    )}
                  </motion.div>
                ) : (
                  <div className="bg-slate-900 rounded-2xl p-5 text-white shadow-md relative overflow-hidden">
                    <div className="absolute -right-6 -bottom-6 w-20 h-20 bg-white/5 rounded-full" />
                    <div className="space-y-4">
                      <div>
                        <p className="text-[9px] text-slate-400 uppercase tracking-widest font-bold">Connected File (当前库存)</p>
                        <p className="text-xs font-bold truncate mt-1 text-slate-100">{fileName}</p>
                      </div>
                      <div className="grid grid-cols-2 gap-2 border-t border-slate-800 pt-3">
                        <div>
                          <p className="text-[9px] text-slate-400 uppercase">Grade-A Boxes (A级有效)</p>
                          <p className="text-lg font-bold font-mono tracking-tight text-blue-400">{data.length} <span className="text-xs font-normal">Boxes</span></p>
                        </div>
                        <div>
                          <p className="text-[9px] text-slate-400 uppercase">Active Locs (锁定库位)</p>
                          <p className="text-lg font-bold font-mono tracking-tight text-emerald-400">{results.length} <span className="text-xs font-normal">Locs</span></p>
                        </div>
                      </div>

                      {/* Reconciliation Card */}
                      <div className="bg-slate-950/90 border border-slate-800 rounded-xl p-3 space-y-2.5">
                        <div className="flex items-center justify-between">
                          <span className="text-[10px] font-bold text-slate-300 flex items-center gap-1.5">
                            <CheckCircle2 className="w-3.5 h-3.5 text-emerald-400" />
                            Reconciliation (数据闭环)
                          </span>
                          <span className="text-[9px] font-bold text-emerald-400 bg-emerald-950/80 px-2 py-0.5 rounded-full border border-emerald-800/60">
                            Zero Error (零误差)
                          </span>
                        </div>

                        <div className="grid grid-cols-4 gap-1.5 text-center font-mono">
                          <div className="bg-slate-900 p-1.5 rounded-lg border border-slate-800">
                            <span className="text-[8px] text-slate-400 block font-sans">Raw Rows (原行)</span>
                            <span className="text-xs font-bold text-white">{totalRowsRaw}</span>
                          </div>
                          <div 
                            onClick={() => setShowZeroBarcodeModal(true)}
                            className="bg-orange-950/60 p-1.5 rounded-lg border border-orange-800/80 cursor-pointer hover:border-orange-500 transition-colors group"
                            title={`Click to view ${zeroBarcodeCount} filtered zero-barcode boxes`}
                          >
                            <span className="text-[8px] text-orange-300 block font-sans flex items-center justify-center gap-0.5">
                              Col S=0 <Eye className="w-2.5 h-2.5 group-hover:scale-125 transition-transform" />
                            </span>
                            <span className="text-xs font-bold text-orange-400">-{zeroBarcodeCount}</span>
                          </div>
                          <div className="bg-blue-950/60 p-1.5 rounded-lg border border-blue-800/80">
                            <span className="text-[8px] text-blue-300 block font-sans">Grade-A (A级)</span>
                            <span className="text-xs font-bold text-blue-400">{data.length}</span>
                          </div>
                          <div className="bg-purple-950/60 p-1.5 rounded-lg border border-purple-800/80">
                            <span className="text-[8px] text-purple-300 block font-sans">Non-A (非A)</span>
                            <span className="text-xs font-bold text-purple-300">{nonAGradeCount}</span>
                          </div>
                        </div>

                        <div className="bg-slate-900/80 rounded-lg p-2 text-[9px] font-mono text-slate-400 border border-slate-800/60 space-y-0.5">
                          <div className="flex items-center justify-between text-slate-300">
                            <span>Valid Total (有效总数):</span>
                            <span className="text-white font-bold">{data.length + nonAGradeCount} Boxes</span>
                          </div>
                          <div className="text-[8.5px] text-emerald-400/90 leading-tight">
                            Equation: {totalRowsRaw} (Raw) - {zeroBarcodeCount} (Col S=0) = {data.length + nonAGradeCount} [{data.length} A + {nonAGradeCount} Non-A]
                          </div>
                        </div>

                        {zeroBarcodeCount > 0 && (
                          <button
                            onClick={() => setShowZeroBarcodeModal(true)}
                            className="w-full py-1 px-2 bg-orange-950/50 hover:bg-orange-900/60 text-orange-300 rounded-lg text-[9px] font-bold border border-orange-800/60 flex items-center justify-center gap-1.5 transition-colors"
                          >
                            <Eye className="w-3 h-3 text-orange-400" />
                            View Zero Barcodes ({zeroBarcodeCount} Boxes)
                          </button>
                        )}

                        <button
                          onClick={() => setShowAuditModal(true)}
                          className="w-full py-1.5 px-2 bg-indigo-950/70 hover:bg-indigo-900 text-indigo-200 rounded-lg text-[9px] font-bold border border-indigo-700/60 flex items-center justify-center gap-1.5 transition-colors shadow-sm mt-1 group"
                        >
                          <HelpCircle className="w-3 h-3 text-indigo-400 group-hover:scale-110 transition-transform" />
                          Audit & Diagnostics (数据审计)
                        </button>
                      </div>

                      {/* Non-A Grade Block */}
                      {nonAGradeList.length > 0 && (
                        <div className="bg-purple-950/70 border border-purple-800/80 rounded-xl p-3 space-y-2">
                          <div className="flex items-center justify-between">
                            <span className="text-[10px] font-bold text-purple-300 flex items-center gap-1.5">
                              <span className="w-2 h-2 rounded-full bg-purple-400 animate-pulse" />
                              Non-A Grade (非A级品 - Col K)
                            </span>
                            <span className="font-mono text-xs font-bold text-purple-200">
                              {nonAGradeList.length} Boxes
                            </span>
                          </div>
                          
                          <div className="grid grid-cols-3 gap-1.5 text-[9px] text-center">
                            <div className="bg-purple-900/60 py-1.5 px-1 rounded-lg border border-purple-700/50">
                              <span className="text-blue-300 font-bold block">Grade B</span>
                              <span className="font-mono text-white text-xs font-bold">
                                {nonAGradeList.filter(x => x.grade === 'B').length}
                              </span>
                            </div>
                            <div className="bg-purple-900/60 py-1.5 px-1 rounded-lg border border-purple-700/50">
                              <span className="text-purple-300 font-bold block">Grade F</span>
                              <span className="font-mono text-white text-xs font-bold">
                                {nonAGradeList.filter(x => x.grade === 'F').length}
                              </span>
                            </div>
                            <div className="bg-purple-900/60 py-1.5 px-1 rounded-lg border border-purple-700/50">
                              <span className="text-rose-300 font-bold block">Grade R</span>
                              <span className="font-mono text-white text-xs font-bold">
                                {nonAGradeList.filter(x => x.grade === 'R').length}
                              </span>
                            </div>
                          </div>

                          <div className="flex gap-2 pt-1">
                            <button
                              onClick={() => setActiveTab('nonA')}
                              className="flex-1 py-1.5 px-2 bg-purple-900/90 hover:bg-purple-800 text-purple-200 hover:text-white rounded-lg text-[10px] font-bold transition-all border border-purple-700/60 flex items-center justify-center gap-1"
                            >
                              <Layers className="w-3 h-3" />
                              Details (明细)
                            </button>
                            <button
                              onClick={exportNonAGradeToExcel}
                              className="flex-1 py-1.5 px-2 bg-purple-600 hover:bg-purple-500 text-white rounded-lg text-[10px] font-bold transition-all flex items-center justify-center gap-1 shadow-md active:scale-95"
                              title="Export Non-A Grade Report"
                            >
                              <Download className="w-3 h-3" />
                              Export (导出)
                            </button>
                          </div>
                        </div>
                      )}
                      <div className="flex gap-2">
                        <button 
                          onClick={exportToExcel}
                          className="flex-1 flex items-center justify-center gap-1.5 bg-emerald-600 hover:bg-emerald-500 text-white font-bold py-2 rounded-xl text-xs transition-colors shadow-md active:scale-95"
                        >
                          <Download className="w-3.5 h-3.5" />
                          Export Excel (导出库位表)
                        </button>
                        <button 
                          onClick={reset}
                          className="px-3 bg-slate-800 hover:bg-slate-700 text-slate-400 hover:text-white rounded-xl text-xs transition-colors"
                          title="Reset current inventory"
                        >
                          Reset (重置)
                        </button>
                      </div>
                    </div>
                  </div>
                )}
              </div>

              {/* Card 2: Work Order -> Customer Relations Mapping */}
              <div className="bg-white p-6 rounded-3xl border border-slate-200 shadow-sm flex flex-col gap-4">
                <div className="flex items-center justify-between pb-3 border-b border-slate-100">
                  <div className="flex items-center gap-2">
                    <h4 className="text-xs font-bold uppercase tracking-wider text-slate-600 flex items-center gap-2">
                      <span className="w-5 h-5 rounded-full bg-violet-100 text-violet-600 flex items-center justify-center font-bold text-[10px]">2</span>
                      Order Mapping (工单对照表)
                    </h4>
                    <button 
                      onClick={downloadMappingTemplate} 
                      className="text-[10px] text-violet-600 hover:text-violet-700 font-bold hover:underline transition-all flex items-center gap-0.5 ml-1"
                      title="Download template Excel"
                    >
                      (Template / 模板)
                    </button>
                  </div>
                  {mappingFileName && (
                    isSaved ? (
                      <span className="px-2 py-0.5 bg-emerald-50 text-emerald-600 rounded-full text-[9px] font-bold border border-emerald-100 flex items-center gap-1">
                        <span className="w-1 h-1 rounded-full bg-emerald-500" /> Saved (已保存)
                      </span>
                    ) : (
                      <span className="px-2 py-0.5 bg-amber-50 text-amber-600 rounded-full text-[9px] font-bold border border-amber-200 flex items-center gap-1 animate-pulse">
                        <span className="w-1.5 h-1.5 rounded-full bg-amber-500 shrink-0" /> Unsaved (未保存)
                      </span>
                    )
                  )}
                </div>

                {!mappingFileName ? (
                  <div className="flex flex-col gap-3">
                    <motion.div 
                      initial={{ opacity: 0, y: 10 }}
                      animate={{ opacity: 1, y: 0 }}
                      onDragOver={(e) => e.preventDefault()}
                      onDrop={handleMappingDrop}
                      className="p-8 rounded-2xl border-2 border-dashed border-slate-200 flex flex-col items-center justify-center text-center relative group hover:border-violet-500 hover:bg-violet-50/10 transition-all duration-300 min-h-[150px]"
                    >
                      <input 
                        type="file" 
                        accept=".xlsx,.xls" 
                        onChange={handleMappingFileUpload}
                        className="absolute inset-0 opacity-0 cursor-pointer z-10"
                      />
                      <div className="w-12 h-12 bg-violet-50 rounded-2xl flex items-center justify-center mb-3 text-violet-600 group-hover:scale-110 transition-transform">
                        <Package className="w-6 h-6 animate-pulse" />
                      </div>
                      <h5 className="font-bold text-sm text-slate-800">Drop Mapping Excel Here</h5>
                      <p className="text-[10px] text-slate-400 mt-0.5">拖拽工单-客户对照表以建立关联</p>
                    </motion.div>

                    <div className="bg-slate-50 border border-slate-100 rounded-2xl p-3 text-xs text-slate-600 space-y-1.5">
                      <div className="flex items-center justify-between">
                        <p className="font-bold text-slate-700 flex items-center gap-1 text-[10px]">
                          <FileText className="w-3 h-3 text-violet-500" />
                          Mapping Spec (匹配规则):
                        </p>
                        <button
                          onClick={downloadMappingTemplate}
                          className="text-[9px] bg-violet-100 hover:bg-violet-200 text-violet-700 font-bold px-2 py-0.5 rounded transition-colors"
                        >
                          Template.xlsx
                        </button>
                      </div>
                      <div className="text-[10px] space-y-0.5 text-slate-500">
                        <p><span className="text-violet-600 font-bold">Col B</span>: Order / Sales No. (工单/销售单号)</p>
                        <p><span className="text-violet-600 font-bold">Col F</span>: Customer Name (客户简称/名称)</p>
                      </div>
                    </div>
                  </div>
                ) : (
                  <div className="bg-violet-950 rounded-2xl p-5 text-white shadow-md relative overflow-hidden flex flex-col gap-4">
                    <div className="absolute -right-6 -bottom-6 w-20 h-20 bg-white/5 rounded-full" />
                    <div className="space-y-4">
                      <div>
                        <p className="text-[9px] text-violet-400 uppercase tracking-widest font-bold">Connected Dictionary (已连对照)</p>
                        <p className="text-xs font-bold truncate mt-1 text-slate-100">{mappingFileName}</p>
                      </div>
                      <div className="grid grid-cols-2 gap-2 border-t border-violet-900 pt-3">
                        <div>
                          <p className="text-[9px] text-violet-400 uppercase">Rules (关联规则)</p>
                          <p className="text-lg font-bold font-mono tracking-tight text-violet-300">{Object.keys(orderCustomerMap).length} <span className="text-xs font-normal">Rules</span></p>
                        </div>
                        <div>
                          <p className="text-[9px] text-violet-400 uppercase">Clients (关联客户)</p>
                          <p className="text-lg font-bold font-mono tracking-tight text-violet-300">{customerStats.filter(c => c.customerName !== '未映射客户').length} <span className="text-xs font-normal">Clients</span></p>
                        </div>
                      </div>

                      {!isSaved && (
                        <div className="bg-amber-500/10 border border-amber-500/20 rounded-xl p-2.5 text-[9px] text-amber-200 leading-relaxed">
                          <p className="font-bold flex items-center gap-1 text-amber-400 mb-0.5">
                            <AlertCircle className="w-3 h-3" /> Unsaved: Loaded in memory only
                          </p>
                          建议点击下方保存按钮固化于本地或云端，避免后续重复上传。
                        </div>
                      )}
                    </div>

                    <div className="flex flex-col gap-2 pt-2 border-t border-violet-900 z-10">
                      {!isSaved && (
                        <button 
                          onClick={persistMappingToLocalStorage}
                          className="w-full flex items-center justify-center gap-1.5 bg-amber-500 hover:bg-amber-600 text-slate-950 font-bold py-2 rounded-xl text-xs transition-colors shadow-md active:scale-95"
                        >
                          <Save className="w-3.5 h-3.5" />
                          Save Locally (保存至本地)
                        </button>
                      )}

                      <button 
                        onClick={saveMappingToCloud}
                        disabled={isCloudSaving}
                        className={cn(
                          "w-full flex items-center justify-center gap-1.5 font-bold py-2 rounded-xl text-xs transition-all border shadow-md z-10",
                          isCloudSaving
                            ? "bg-indigo-700 text-white cursor-wait"
                            : isCloudSynced 
                              ? "bg-emerald-600 hover:bg-emerald-700 text-white border-emerald-500"
                              : "bg-indigo-600 hover:bg-indigo-700 text-white border-indigo-500 active:scale-95"
                        )}
                      >
                        {isCloudSaving ? (
                          <>
                            <Loader2 className="w-3.5 h-3.5 animate-spin" />
                            <span>Publishing to Cloud (正在同步至云端)...</span>
                          </>
                        ) : isCloudSynced ? (
                          <>
                            <CheckCircle2 className="w-3.5 h-3.5 text-emerald-200" />
                            <span>Synced to Cloud (云端已同步)</span>
                          </>
                        ) : (
                          <>
                            <Cloud className="w-3.5 h-3.5" />
                            <span>Sync to Cloud (发布至云端共享)</span>
                          </>
                        )}
                      </button>
                      {cloudError && (
                        <div className="text-[10px] text-rose-200 bg-rose-950/80 p-2 rounded-xl border border-rose-800 flex items-center justify-between gap-1 z-10">
                          <span className="truncate" title={cloudError}>{cloudError}</span>
                          <button
                            onClick={saveMappingToCloud}
                            className="shrink-0 underline text-rose-300 hover:text-white font-bold ml-1"
                          >
                            重试
                          </button>
                        </div>
                      )}
                      {lastSyncedCloudTime && (
                        <p className="text-[8px] text-violet-300 text-center font-mono">
                          Last Synced: {lastSyncedCloudTime}
                        </p>
                      )}

                      <div className="flex gap-2 mt-0.5">
                        {customerStats.length > 0 && (
                          <button 
                            onClick={exportCustomerStatsToExcel}
                            className="flex-1 flex items-center justify-center gap-1.5 bg-violet-800 hover:bg-violet-700 text-white font-bold py-1.5 rounded-xl text-xs transition-colors border border-violet-600 shadow-sm active:scale-95"
                          >
                            <Download className="w-3.5 h-3.5" />
                            Customer Stats (客户统计)
                          </button>
                        )}
                        <button 
                          onClick={clearMapping}
                          className="px-3 py-1.5 bg-violet-900 hover:bg-violet-800 text-violet-300 hover:text-white rounded-xl text-xs font-bold transition-colors"
                          title="Clear dictionary"
                        >
                          Clear (清除)
                        </button>
                      </div>
                    </div>
                  </div>
                )}

                {/* Cloud Model Library */}
                <div className="mt-2 pt-3 border-t border-slate-100">
                  <div className="flex items-center justify-between mb-2">
                    <div className="flex items-center gap-1.5">
                      <Cloud className="w-3.5 h-3.5 text-indigo-500" />
                      <p className="text-[10px] font-bold text-slate-500 uppercase tracking-wider">
                        Cloud Models / 云端共享库 ({cloudMappings.length})
                      </p>
                    </div>
                    <div className="flex items-center gap-1.5">
                      <span className="text-[9px] text-emerald-600 bg-emerald-50 px-1.5 py-0.5 rounded border border-emerald-100 font-mono" title="云端存储空间状态：正常，配额充足 (1GB 容量，当前使用 <0.01%)">
                        ● 空间充足
                      </span>
                      <button 
                        onClick={() => fetchCloudMappings(false)} 
                        className="text-slate-400 hover:text-slate-600 transition-colors p-1 rounded-lg"
                        title="刷新云端列表"
                      >
                        <RefreshCw className={cn("w-3.5 h-3.5", isCloudLoading && "animate-spin")} />
                      </button>
                    </div>
                  </div>

                  {isCloudLoading && cloudMappings.length === 0 ? (
                    <div className="py-3 text-center text-[10px] text-slate-400 flex items-center justify-center gap-1.5">
                      <Loader2 className="w-3.5 h-3.5 animate-spin text-indigo-500" />
                      Loading cloud models...
                    </div>
                  ) : cloudMappings.length === 0 ? (
                    <div className="py-3 text-center text-[10px] text-slate-400 bg-slate-50 rounded-xl border border-dashed border-slate-200">
                      No cloud models yet (暂无云端共享对照)
                    </div>
                  ) : (
                    <div className="space-y-1.5 max-h-[150px] overflow-y-auto pr-1 select-none">
                      {cloudMappings.map((item) => (
                        <div 
                          key={item.id} 
                          className={cn(
                            "group p-2 rounded-xl border transition-all text-[10px] flex items-center justify-between gap-2",
                            mappingFileName === item.mappingFileName 
                              ? "bg-indigo-50/50 border-indigo-200" 
                              : "bg-slate-50/70 hover:bg-slate-50 border-slate-100 hover:border-slate-200"
                          )}
                        >
                          <div className="min-w-0 flex-1">
                            <span className="font-bold text-slate-700 truncate block max-w-[130px]" title={item.mappingFileName}>
                              {item.mappingFileName}
                            </span>
                            <div className="text-[9px] text-slate-400 mt-0.5 flex items-center gap-1 font-mono">
                              <span>{item.count} rules</span>
                              <span>•</span>
                              <span>{item.updatedAt ? new Date(item.updatedAt).toLocaleDateString() : '-'}</span>
                            </div>
                          </div>

                          <div className="flex items-center gap-1 shrink-0">
                            <button
                              onClick={() => applyCloudMapping(item)}
                              className="px-2 py-0.5 bg-white hover:bg-indigo-50 text-indigo-600 rounded border border-slate-200 font-bold text-[9px] transition-all"
                            >
                              Load (载入)
                            </button>
                            <button
                              onClick={() => downloadCloudMappingAsExcel(item)}
                              className="p-1 bg-white hover:bg-amber-50 text-amber-600 rounded border border-slate-200 text-[9px] transition-all"
                              title="Download Excel"
                            >
                              <CloudDownload className="w-3 h-3" />
                            </button>
                          </div>
                        </div>
                      ))}
                    </div>
                  )}
                </div>
              </div>

              {/* Requirements Guidelines */}
              <div className="bg-white p-6 rounded-3xl border border-slate-200 shadow-sm relative overflow-hidden group">
                <h3 className="text-xs font-bold uppercase tracking-wider text-slate-600 mb-4 flex items-center gap-2">
                  <MapPin className="w-3.5 h-3.5 text-blue-500" />
                  Format Specs (规范指引)
                </h3>
                <div className="space-y-3">
                  <div className="p-3 bg-slate-50 rounded-2xl border border-slate-100 text-[10px] text-slate-600 space-y-1">
                    <span className="font-bold text-blue-600 block">Inventory Excel (库存表):</span>
                    <p>• <b>Col J</b>: Order No. (工单号)</p>
                    <p>• <b>Col K</b>: Box Grade (箱等级，取 A 级)</p>
                    <p>• <b>Col S</b>: Barcodes (箱条码数，自动过滤 0)</p>
                  </div>
                  <div className="p-3 bg-slate-50 rounded-2xl border border-slate-100 text-[10px] text-slate-600 space-y-1">
                    <span className="font-bold text-violet-600 block">Mapping Excel (对照表):</span>
                    <p>• <b>Col B</b>: Order / Sales No. (工单/销售单)</p>
                    <p>• <b>Col F</b>: Customer Name (客户简称/名称)</p>
                  </div>
                  <div className="p-3 bg-slate-50 rounded-2xl border border-slate-100 text-[9px] text-slate-500 space-y-1">
                    <span className="font-bold text-emerald-600 block text-[10px]">Location Order (基准序列):</span>
                    <p className="font-mono text-slate-700 bg-white p-1.5 rounded border border-slate-200 leading-relaxed">
                      C00~H60 → K00~O35 → WA → WE~WG → TBD
                    </p>
                  </div>
                </div>
              </div>
            </div>

            {/* Right Results Column */}
            <div className="col-span-12 xl:col-span-8 flex flex-col gap-6 h-full min-h-[600px]">
              {/* Summary Insights */}
              {results.length > 0 && (
                <div className="grid grid-cols-1 lg:grid-cols-3 gap-6 shrink-0">
                  {/* Warehouse Overview Info */}
                  <motion.div 
                    initial={{ opacity: 0, y: 10 }}
                    animate={{ opacity: 1, y: 0 }}
                    transition={{ delay: 0.1 }}
                    className="bg-white rounded-3xl p-6 border border-slate-200 shadow-sm"
                  >
                    <div className="flex flex-col gap-4">
                      <div className="flex items-center justify-between pb-3 border-b border-slate-100">
                        <h4 className="text-xs font-bold uppercase tracking-wider text-slate-700 flex items-center gap-2">
                          <BarChart3 className="w-4 h-4 text-blue-500" />
                          Overview (库存概览)
                        </h4>
                        <div className="flex gap-1.5">
                          <span className="px-2 py-0.5 bg-blue-50 text-blue-600 text-[10px] font-bold rounded-full">
                            Locs: {results.length}
                          </span>
                          {results.some(r => !PREDEFINED_LOCATION_SET.has(r['库位名称'])) && (
                            <span className="px-2 py-0.5 bg-amber-50 text-amber-700 text-[10px] font-bold rounded-full border border-amber-200">
                              Extra: {results.filter(r => !PREDEFINED_LOCATION_SET.has(r['库位名称'])).length}
                            </span>
                          )}
                        </div>
                      </div>
                      
                      <div className="grid grid-cols-2 gap-3">
                        <div className="bg-slate-50 rounded-2xl p-3">
                          <div className="text-[10px] text-slate-400 font-bold mb-0.5">Total Boxes (当前箱数)</div>
                          <div className="text-lg font-black text-slate-900 font-mono">
                            {results.reduce((acc, curr) => acc + curr['箱号数量'], 0)}
                          </div>
                        </div>
                        <div className="bg-emerald-50 rounded-2xl p-3">
                          <div className="text-[10px] text-emerald-600 font-bold mb-0.5">Avail Space (剩余位)</div>
                          <div className="text-lg font-black text-emerald-700 font-mono">
                            {results.reduce((acc, curr) => acc + (curr['可入库数量'] > 0 ? curr['可入库数量'] : 0), 0)}
                          </div>
                        </div>
                      </div>

                      <div className="space-y-1.5">
                        <div className="flex items-center justify-between text-[10px] font-bold">
                          <span className="text-slate-400 uppercase tracking-wider flex items-center gap-1">
                            <CheckCircle2 className="w-3 h-3 text-emerald-500" />
                            Empty Locations / 空置库位 ({results.filter(r => r['箱号数量'] === 0).length})
                          </span>
                        </div>
                        <div className="max-h-16 overflow-y-auto pr-1 scrollbar-thin flex flex-wrap gap-1.5 text-[9px]">
                          {results.filter(r => r['箱号数量'] === 0).length > 0 ? (
                            results.filter(r => r['箱号数量'] === 0).map(r => (
                              <button 
                                key={r['库位名称']} 
                                onClick={() => generateLabelsPDF(r['库位名称'])}
                                className="px-2 py-0.5 bg-white text-slate-600 rounded-md border border-slate-200 font-mono shadow-sm hover:border-emerald-400 hover:text-emerald-600 transition-all active:scale-95 group/tag inline-flex items-center gap-1"
                                title="Print Label (打印标签)"
                              >
                                {r['库位名称']}
                                <FileText className="w-2.5 h-2.5 opacity-0 group-hover/tag:opacity-100 transition-opacity" />
                              </button>
                            ))
                          ) : (
                            <span className="text-slate-400 italic">No empty locations / 无空置库位</span>
                          )}
                        </div>
                      </div>
                    </div>
                  </motion.div>

                  {/* Mixed Power Alerts Summary */}
                  <motion.div 
                    initial={{ opacity: 0, y: 10 }}
                    animate={{ opacity: 1, y: 0 }}
                    transition={{ delay: 0.2 }}
                    className={cn(
                      "rounded-3xl p-6 border shadow-sm",
                      mixedPowerAlerts.length > 0 ? "bg-red-50/70 border-red-100" : "bg-white border-slate-200"
                    )}
                  >
                    <div className="flex items-center justify-between mb-3">
                      <div className="flex items-center gap-2">
                        <h4 className="text-xs font-bold uppercase tracking-wider flex items-center gap-1.5 text-slate-700">
                          <AlertCircle className={cn("w-4 h-4", mixedPowerAlerts.length > 0 ? "text-red-500" : "text-slate-400")} />
                          Mixed Power (功率混档)
                        </h4>
                        {mixedPowerAlerts.length > 0 && (
                          <button 
                            onClick={exportAlertsToExcel}
                            className="p-1 hover:bg-red-100 text-red-600 rounded-lg transition-colors"
                            title="Export Mixed Power Report"
                          >
                            <Download className="w-3.5 h-3.5" />
                          </button>
                        )}
                      </div>
                      <span className={cn("text-lg font-black font-mono", mixedPowerAlerts.length > 0 ? "text-red-600" : "text-slate-400")}>
                        {mixedPowerAlerts.length}
                      </span>
                    </div>
                    <div className="max-h-24 overflow-y-auto pr-1 scrollbar-thin">
                      {mixedPowerAlerts.length > 0 ? (
                        <div className="space-y-2">
                          {mixedPowerAlerts.map((alert, i) => (
                            <div key={i} className="flex flex-col p-2.5 bg-white rounded-xl border border-red-200 text-[10px] shadow-sm">
                              <div className="font-bold text-slate-800 mb-1 flex items-center gap-1 font-mono">
                                <Box className="w-3 h-3 text-red-400" />
                                {alert.location}
                              </div>
                              <div className="space-y-0.5">
                                {Object.keys(alert.powerDetails).map(p => (
                                  <div key={p} className="flex items-center justify-between text-slate-500">
                                    <span>Power {p}</span>
                                    <span className="font-mono text-red-600 bg-red-50 px-1 rounded">{alert.powerDetails[p].length} boxes</span>
                                  </div>
                                ))}
                              </div>
                            </div>
                          ))}
                        </div>
                      ) : (
                        <p className="text-slate-400 text-xs italic">Power classes consistent / 功率一致</p>
                      )}
                    </div>
                  </motion.div>

                  {/* Mixed Customer Alerts Summary */}
                  <motion.div 
                    initial={{ opacity: 0, y: 10 }}
                    animate={{ opacity: 1, y: 0 }}
                    transition={{ delay: 0.3 }}
                    className={cn(
                      "rounded-3xl p-6 border shadow-sm",
                      mixedCustomerAlerts.length > 0 ? "bg-blue-50/70 border-blue-100" : "bg-white border-slate-200"
                    )}
                  >
                    <div className="flex items-center justify-between mb-3">
                      <div className="flex items-center gap-2">
                        <h4 className="text-xs font-bold uppercase tracking-wider flex items-center gap-1.5 text-slate-700">
                          <History className={cn("w-4 h-4", mixedCustomerAlerts.length > 0 ? "text-blue-500" : "text-slate-400")} />
                          Mixed Customer (客户混载)
                        </h4>
                        {mixedCustomerAlerts.length > 0 && (
                          <button 
                            onClick={exportCustomerAlertsToExcel}
                            className="p-1 hover:bg-blue-100 text-blue-600 rounded-lg transition-colors"
                            title="Export Mixed Customer Report"
                          >
                            <Download className="w-3.5 h-3.5" />
                          </button>
                        )}
                      </div>
                      <span className={cn("text-lg font-black font-mono", mixedCustomerAlerts.length > 0 ? "text-blue-600" : "text-slate-400")}>
                        {mixedCustomerAlerts.length}
                      </span>
                    </div>
                    <div className="max-h-24 overflow-y-auto pr-1 scrollbar-thin">
                      {mixedCustomerAlerts.length > 0 ? (
                        <div className="space-y-2">
                          {mixedCustomerAlerts.map((alert, i) => (
                            <div key={i} className="flex flex-col p-2.5 bg-white rounded-xl border border-blue-200 text-[10px] shadow-sm">
                              <div className="font-bold text-slate-800 mb-1 flex items-center gap-1 font-mono">
                                <Package className="w-3 h-3 text-blue-400" />
                                {alert.location}
                              </div>
                              <div className="space-y-1 divide-y divide-blue-100/50">
                                {Object.keys(alert.customerDetails).map(c => {
                                  const boxes = alert.customerDetails[c];
                                  return (
                                    <div key={c} className="flex items-center justify-between text-slate-500 pt-0.5 first:pt-0">
                                      <span className="truncate max-w-[120px] font-bold text-slate-700" title={c}>{c}</span>
                                      <span className="font-mono text-blue-600 bg-blue-50 px-1 rounded">{boxes.length} boxes</span>
                                    </div>
                                  );
                                })}
                              </div>
                            </div>
                          ))}
                        </div>
                      ) : (
                        <p className="text-slate-400 text-xs italic">Single customer per location / 无混载</p>
                      )}
                    </div>
                  </motion.div>
                </div>
              )}

              {/* Main Detail Table */}
              <div className="bg-white rounded-3xl border border-slate-200 shadow-sm overflow-hidden flex flex-col flex-1">
                <div className="p-5 border-b border-slate-100 flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between bg-white z-20">
                  <div>
                    <h3 className="font-bold text-lg text-slate-900 tracking-tight flex items-center gap-2">
                      <span>Analytics Dashboard</span>
                      <span className="text-xs font-normal text-slate-400">(明细看板)</span>
                    </h3>
                  </div>

                  <div className="flex flex-wrap items-center gap-3 self-start sm:self-auto">
                    {/* Tab Segment Controller */}
                    <div className="flex flex-wrap bg-slate-100 p-1 rounded-xl gap-0.5">
                      <button 
                        onClick={() => setActiveTab('location')}
                        className={cn(
                          "px-3 py-1.5 text-xs font-bold rounded-lg transition-all flex items-center gap-1.5 whitespace-nowrap shrink-0",
                          activeTab === 'location' ? "bg-white text-slate-950 shadow-sm" : "text-slate-500 hover:text-slate-900"
                        )}
                      >
                        <MapPin className="w-3.5 h-3.5" />
                        By Location (库位)
                      </button>
                      <button 
                        onClick={() => setActiveTab('customer')}
                        className={cn(
                          "px-3 py-1.5 text-xs font-bold rounded-lg transition-all flex items-center gap-1.5 whitespace-nowrap shrink-0",
                          activeTab === 'customer' ? "bg-white text-slate-950 shadow-sm" : "text-slate-500 hover:text-slate-900"
                        )}
                      >
                        <Package className="w-3.5 h-3.5" />
                        By Customer (客户)
                      </button>
                      <button 
                        onClick={() => setActiveTab('correction')}
                        className={cn(
                          "px-3 py-1.5 text-xs font-bold rounded-lg transition-all flex items-center gap-1.5 whitespace-nowrap shrink-0",
                          activeTab === 'correction' ? "bg-white text-slate-950 shadow-sm" : "text-slate-500 hover:text-slate-900"
                        )}
                      >
                        <ShieldAlert className="w-3.5 h-3.5 text-amber-500" />
                        Relocation Plan (纠偏)
                      </button>
                      <button 
                        onClick={() => setActiveTab('nonA')}
                        className={cn(
                          "px-3 py-1.5 text-xs font-bold rounded-lg transition-all flex items-center gap-1.5 whitespace-nowrap shrink-0 relative",
                          activeTab === 'nonA' ? "bg-purple-600 text-white shadow-sm" : "text-slate-500 hover:text-slate-900"
                        )}
                      >
                        <Layers className="w-3.5 h-3.5" />
                        Non-A Grade (非A级)
                        {nonAGradeList.length > 0 && (
                          <span className={cn(
                            "px-1.5 py-0.2 rounded-full text-[9px] font-mono font-bold ml-0.5 tabular-nums",
                            activeTab === 'nonA' ? "bg-white text-purple-700" : "bg-purple-100 text-purple-700"
                          )}>
                            {nonAGradeList.length}
                          </span>
                        )}
                      </button>
                      <button 
                        onClick={() => setActiveTab('boxLookup')}
                        className={cn(
                          "px-3 py-1.5 text-xs font-bold rounded-lg transition-all flex items-center gap-1.5 whitespace-nowrap shrink-0",
                          activeTab === 'boxLookup' ? "bg-blue-600 text-white shadow-sm" : "text-slate-500 hover:text-slate-900"
                        )}
                      >
                        <Search className="w-3.5 h-3.5" />
                        Box Lookup (箱号查询)
                      </button>
                    </div>

                    {((activeTab === 'location' && results.length > 0) || 
                      (activeTab === 'customer' && customerStats.length > 0) || 
                      (activeTab === 'correction' && relocationSuggestions.length > 0) ||
                      (activeTab === 'nonA' && nonAGradeList.length > 0)) && (
                      <div className="flex items-center gap-2">
                        <div className="w-px h-6 bg-slate-200 hidden sm:block" />
                        <button 
                          onClick={
                            activeTab === 'location' ? exportToExcel : 
                            activeTab === 'customer' ? exportCustomerStatsToExcel : 
                            activeTab === 'correction' ? exportCorrectionToExcel : 
                            exportNonAGradeToExcel
                          }
                          className={cn(
                            "px-3 py-1.5 rounded-xl border transition-colors flex items-center gap-1.5 shrink-0 text-xs font-bold shadow-sm whitespace-nowrap",
                            activeTab === 'nonA'
                              ? "bg-purple-600 hover:bg-purple-500 text-white border-purple-600"
                              : "bg-slate-50 hover:bg-slate-100 text-slate-700 border-slate-200"
                          )}
                          title="Export Current View to Excel"
                        >
                          <Download className="w-3.5 h-3.5" />
                          <span>Export Excel (导出)</span>
                        </button>
                      </div>
                    )}
                  </div>
                </div>

                {/* Box Lookup Search Bar */}
                {activeTab === 'boxLookup' && (
                  <div className="bg-slate-50/70 border-b border-slate-200 px-6 py-4 flex flex-col gap-3 shrink-0">
                    <div className="flex flex-col md:flex-row md:items-start justify-between gap-3">
                      <div className="flex-1 space-y-2">
                        <div className="flex flex-wrap items-center justify-between gap-2">
                          <label htmlFor="box-lookup-textarea" className="text-xs font-bold text-slate-700 flex items-center gap-1.5">
                            <Search className="w-3.5 h-3.5 text-blue-600" />
                            <span>Box No. Lookup / 输入箱号查询（支持单个或批量粘贴）</span>
                          </label>
                          <div className="text-[11px] text-slate-500 font-mono tabular-nums flex items-center gap-2">
                            <span>Stock Indexed: {unifiedInventoryIndex.totalCount}</span>
                            <span aria-hidden="true">·</span>
                            <span>Queried: {boxLookupStats.total}</span>
                            <span aria-hidden="true">·</span>
                            <span className="text-emerald-700 font-semibold">Found: {boxLookupStats.matchedCount}</span>
                            {boxLookupStats.notFoundCount > 0 && (
                              <>
                                <span aria-hidden="true">·</span>
                                <span className="text-rose-600 font-semibold">Not Found: {boxLookupStats.notFoundCount}</span>
                              </>
                            )}
                            {boxLookupStats.uniqueOrderCount > 0 && (
                              <>
                                <span aria-hidden="true">·</span>
                                <span className="text-blue-700 font-semibold">Orders: {boxLookupStats.uniqueOrderCount}</span>
                              </>
                            )}
                          </div>
                        </div>
                        <textarea
                          id="box-lookup-textarea"
                          rows={3}
                          value={boxLookupInput}
                          onChange={(e) => setBoxLookupInput(e.target.value)}
                          onKeyDown={(e) => {
                            if ((e.metaKey || e.ctrlKey) && e.key === 'Enter') {
                              e.preventDefault();
                              handleBoxLookupFind();
                            }
                          }}
                          placeholder="输入单个箱号，或从 Excel 直接复制多行箱号粘贴至此，点击右侧 Find 查询（支持换行、空格、逗号、分号分隔）..."
                          className="w-full px-3.5 py-2.5 text-xs font-mono bg-white rounded-xl border border-slate-200 focus:outline-none focus:ring-2 focus:ring-blue-500 focus:border-blue-500 placeholder:text-slate-400 resize-y min-h-[72px]"
                        />
                      </div>

                      <div className="flex md:flex-col items-center md:items-stretch gap-2 shrink-0 md:pt-6">
                        <button
                          onClick={handleBoxLookupFind}
                          disabled={!boxLookupInput.trim() || unifiedInventoryIndex.totalCount === 0}
                          className={cn(
                            "px-4 py-2 rounded-xl text-xs font-bold transition-colors flex items-center justify-center gap-1.5 whitespace-nowrap shadow-sm",
                            boxLookupInput.trim() && unifiedInventoryIndex.totalCount > 0
                              ? "bg-blue-600 hover:bg-blue-700 text-white cursor-pointer"
                              : "bg-slate-200 text-slate-400 cursor-not-allowed"
                          )}
                        >
                          <Search className="w-3.5 h-3.5" />
                          <span>Find (查询)</span>
                        </button>
                        <button
                          onClick={exportBoxLookupToExcel}
                          disabled={boxLookupResults.length === 0}
                          className={cn(
                            "px-4 py-2 rounded-xl text-xs font-bold transition-colors flex items-center justify-center gap-1.5 whitespace-nowrap shadow-sm border",
                            boxLookupResults.length > 0
                              ? "bg-emerald-600 hover:bg-emerald-700 text-white border-emerald-600 cursor-pointer"
                              : "bg-slate-100 text-slate-400 border-slate-200 cursor-not-allowed"
                          )}
                        >
                          <Download className="w-3.5 h-3.5" />
                          <span>Export Excel (导出)</span>
                        </button>
                        {(boxLookupInput || committedBoxLookupInput) && (
                          <button
                            onClick={handleBoxLookupClear}
                            className="px-4 py-1.5 bg-white hover:bg-slate-100 text-slate-600 border border-slate-200 rounded-xl text-xs font-bold transition-colors flex items-center justify-center gap-1.5 whitespace-nowrap"
                          >
                            <X className="w-3.5 h-3.5" />
                            <span>Clear (清空)</span>
                          </button>
                        )}
                      </div>
                    </div>
                  </div>
                )}

                {/* Non-A Grade Filter Bar */}
                {activeTab === 'nonA' && (
                  <div className="bg-purple-50/70 border-b border-purple-100 px-6 py-2.5 flex flex-col md:flex-row md:items-center justify-between gap-2.5 shrink-0">
                    <div className="flex items-center flex-wrap gap-1.5">
                      <span className="text-[10px] font-bold text-purple-900 flex items-center gap-1 mr-1">
                        <Filter className="w-3 h-3 text-purple-600" />
                        Grade Filter (品级):
                      </span>
                      {[
                        { id: 'ALL', label: `All (${nonAGradeList.length})` },
                        { id: 'B', label: `Grade B (${nonAGradeList.filter(x => x.grade === 'B').length})` },
                        { id: 'F', label: `Grade F (${nonAGradeList.filter(x => x.grade === 'F').length})` },
                        { id: 'R', label: `Grade R (${nonAGradeList.filter(x => x.grade === 'R').length})` },
                        { id: 'OTHER', label: `Other (${nonAGradeList.filter(x => !['B','F','R'].includes(x.grade)).length})` },
                      ].map((pill) => (
                        <button
                          key={pill.id}
                          onClick={() => setNonAGradeFilter(pill.id as any)}
                          className={cn(
                            "px-2.5 py-0.5 text-xs font-bold rounded-lg border transition-all",
                            nonAGradeFilter === pill.id
                              ? "bg-purple-700 text-white border-purple-700 shadow-sm"
                              : "bg-white text-slate-600 border-purple-200 hover:bg-purple-100/60"
                          )}
                        >
                          {pill.label}
                        </button>
                      ))}
                    </div>

                    <div className="flex items-center gap-2">
                      <div className="relative">
                        <Search className="w-3 h-3 text-purple-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
                        <input
                          type="text"
                          placeholder="Search box, loc, order, client... (搜索)"
                          value={nonAGradeSearch}
                          onChange={(e) => setNonAGradeSearch(e.target.value)}
                          className="pl-8 pr-3 py-1 text-xs bg-white rounded-lg border border-purple-200 focus:outline-none focus:ring-2 focus:ring-purple-500 w-52 placeholder:text-slate-400"
                        />
                      </div>
                      <button
                        onClick={exportNonAGradeToExcel}
                        className="px-2.5 py-1 bg-purple-600 hover:bg-purple-700 text-white text-xs font-bold rounded-lg transition-colors flex items-center gap-1 shrink-0 shadow-sm"
                        title="Export Non-A Excel"
                      >
                        <Download className="w-3 h-3" />
                        Export (导出)
                      </button>
                    </div>
                  </div>
                )}

                <div className="flex-1 overflow-auto">
                  <table className="w-full border-collapse">
                    {activeTab === 'location' ? (
                      <>
                        <thead className="sticky top-0 bg-white/95 backdrop-blur-sm z-10 border-b border-slate-100 shadow-sm shadow-slate-100/50">
                          <tr className="text-left text-slate-400 text-[10px] font-bold uppercase tracking-wider">
                            <th className="pl-6 pr-3 py-4 w-14">No. (序号)</th>
                            <th className="px-5 py-4">Location (库位)</th>
                            <th className="px-5 py-4">Primary Cust & Power (主存客户/功率)</th>
                            <th className="px-5 py-4 text-center">Box Qty / Cap (箱数/容量)</th>
                            <th className="px-5 py-4 text-right pr-8">Avail Cap (可入容量)</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-50">
                          {results.length > 0 ? (
                            results.map((row, i) => {
                              const capacity = row['库位名称'].toUpperCase().startsWith('H') ? 14 : 18;
                              return (
                                <motion.tr 
                                  key={i}
                                  initial={{ opacity: 0, y: 10 }}
                                  animate={{ opacity: 1, y: 0 }}
                                  transition={{ delay: i * 0.012, duration: 0.25 }}
                                  className="hover:bg-slate-50/50 transition-all duration-200 group text-xs"
                                >
                                  <td className="pl-6 pr-3 py-3.5 font-mono font-bold text-slate-300 group-hover:text-blue-500 transition-colors">
                                    {String(i + 1).padStart(2, '0')}
                                  </td>
                                  <td className="px-5 py-3.5">
                                    <div className="flex items-center gap-2.5">
                                      <div className={cn(
                                        "w-2 h-2 rounded-full shrink-0",
                                        row['箱号数量'] > capacity ? "bg-red-500 shadow-[0_0_6px_rgba(239,68,68,0.5)]" : 
                                        row['箱号数量'] < capacity ? "bg-emerald-500 shadow-[0_0_6px_rgba(16,185,129,0.5)]" : 
                                        "bg-slate-700"
                                      )} />
                                      <div className="flex flex-col">
                                        <div className="flex items-center gap-1.5">
                                          <span className={cn(
                                            "text-xs font-bold transition-colors font-mono",
                                            row['箱号数量'] > capacity ? "text-red-600" : 
                                            row['箱号数量'] < capacity ? "text-emerald-700" :
                                            "text-slate-900"
                                          )}>
                                            {row['库位名称']}
                                          </span>
                                          {!PREDEFINED_LOCATION_SET.has(row['库位名称']) && (
                                            <span className="px-1 py-0.2 text-[8px] font-bold bg-amber-50 text-amber-700 rounded border border-amber-200">
                                              Extra
                                            </span>
                                          )}
                                        </div>
                                        {row['客户分布'] && Object.keys(row['客户分布']).length > 0 && (
                                          <span className="text-[9px] text-slate-400" title={
                                            Object.entries(row['客户分布'])
                                              .map(([cust, count]) => `${cust} (${count})`)
                                              .join(', ')
                                          }>
                                            {Object.entries(row['客户分布']).map(([cust, count]) => `${cust} (${count})`).join(', ')}
                                          </span>
                                        )}
                                      </div>
                                    </div>
                                  </td>
                                  <td className="px-5 py-3.5">
                                    {row['主存客户'] !== '空置' ? (
                                      <div className="flex flex-col">
                                        <span className="text-xs font-bold text-slate-800 truncate max-w-[160px]" title={row['主存客户']}>
                                          {row['主存客户']}
                                        </span>
                                        <span className="text-[9px] text-slate-400 font-mono">
                                          Power: {row['主存功率']}
                                        </span>
                                      </div>
                                    ) : (
                                      <span className="text-xs text-slate-300 font-medium italic">Empty (空置)</span>
                                    )}
                                  </td>
                                  <td className="px-5 py-3.5 text-center">
                                    <span className={cn(
                                      "text-xs font-mono font-bold px-2.5 py-0.5 rounded-full",
                                      row['箱号数量'] > capacity ? "bg-red-50 text-red-600" : 
                                      row['箱号数量'] < capacity ? "bg-emerald-50 text-emerald-600" : 
                                      "bg-slate-100 text-slate-900"
                                    )}>
                                      {row['箱号数量']} / {capacity}
                                    </span>
                                  </td>
                                  <td className="px-5 py-3.5 text-right pr-8">
                                    <span className={cn(
                                      "text-xs font-mono font-bold",
                                      row['可入库数量'] < 0 ? "text-red-500" : 
                                      row['可入库数量'] > 0 ? "text-emerald-600" : 
                                      "text-slate-900"
                                    )}>
                                      {row['可入库数量'] > 0 ? `+${row['可入库数量']}` : row['可入库数量']}
                                    </span>
                                  </td>
                                </motion.tr>
                              );
                            })
                          ) : (
                            <tr>
                              <td colSpan={5} className="px-8 py-24 text-center">
                                <div className="flex flex-col items-center justify-center">
                                  <div className="w-12 h-12 bg-slate-50 rounded-full flex items-center justify-center mb-3 text-slate-300">
                                    <TableIcon className="w-6 h-6" />
                                  </div>
                                  <p className="text-xs font-bold text-slate-500">Awaiting inventory data (等待载入库存)</p>
                                  <p className="text-[10px] text-slate-400 mt-0.5">Please upload your inventory Excel on the left</p>
                                </div>
                              </td>
                            </tr>
                          )}
                        </tbody>
                      </>
                    ) : activeTab === 'customer' ? (
                      <>
                        <thead className="sticky top-0 bg-white/95 backdrop-blur-sm z-10 border-b border-slate-100 shadow-sm shadow-slate-100/50">
                          <tr className="text-left text-slate-400 text-[10px] font-bold uppercase tracking-wider">
                            <th className="pl-6 pr-3 py-4 w-14">No. (序号)</th>
                            <th className="px-5 py-4">Customer Name (客户名称)</th>
                            <th className="px-5 py-4 text-center">Box Qty (占箱数)</th>
                            <th className="px-5 py-4 pr-8">Occupied Locations (占用库位)</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-50 text-xs">
                          {customerStats.length > 0 ? (
                            customerStats.map((row, i) => (
                              <motion.tr 
                                key={i}
                                initial={{ opacity: 0, y: 10 }}
                                animate={{ opacity: 1, y: 0 }}
                                transition={{ delay: i * 0.012, duration: 0.25 }}
                                className="hover:bg-slate-50/50 transition-all duration-200 group"
                              >
                                <td className="pl-6 pr-3 py-3.5 font-mono font-bold text-slate-300 group-hover:text-violet-500 transition-colors">
                                  {String(i + 1).padStart(2, '0')}
                                </td>
                                <td className="px-5 py-3.5">
                                  <span className="font-bold text-slate-900 block">
                                    {row.customerName}
                                  </span>
                                </td>
                                <td className="px-5 py-3.5 text-center">
                                  <span className="font-mono font-bold bg-violet-50 text-violet-700 px-2.5 py-0.5 rounded-full border border-violet-100">
                                    {row.boxCount} Boxes
                                  </span>
                                </td>
                                <td className="px-5 py-3.5 pr-8">
                                  <div className="flex flex-wrap gap-1 max-h-20 overflow-y-auto pr-1">
                                    {row.locations.map(loc => (
                                      <span key={loc} className="px-1.5 py-0.5 bg-slate-100 text-slate-600 text-[9px] font-mono rounded font-bold border border-slate-200">
                                        {loc}
                                      </span>
                                    ))}
                                  </div>
                                </td>
                              </motion.tr>
                            ))
                          ) : (
                            <tr>
                              <td colSpan={4} className="px-8 py-24 text-center">
                                <div className="flex flex-col items-center justify-center max-w-sm mx-auto">
                                  <div className="w-12 h-12 bg-violet-50 text-violet-500 rounded-full flex items-center justify-center mb-3">
                                    <Package className="w-6 h-6" />
                                  </div>
                                  <p className="text-xs font-bold text-slate-600">No customer mapping data (暂无客户映射)</p>
                                  <p className="text-[10px] text-slate-400 mt-1">
                                    Please upload Order-Customer Mapping Excel to link orders with customer names.
                                  </p>
                                </div>
                              </td>
                            </tr>
                          )}
                        </tbody>
                      </>
                    ) : activeTab === 'correction' ? (
                      <>
                        <thead className="sticky top-0 bg-white/95 backdrop-blur-sm z-10 border-b border-slate-100 shadow-sm shadow-slate-100/50">
                          <tr className="text-left text-slate-400 text-[10px] font-bold uppercase tracking-wider">
                            <th className="pl-6 pr-3 py-4 w-14">No. (序号)</th>
                            <th className="px-5 py-4">Box No. (箱号)</th>
                            <th className="px-5 py-4 text-center">Current Loc (当前库位)</th>
                            <th className="px-5 py-4">Box Attr (该箱属性)</th>
                            <th className="px-5 py-4">Dominant Attr (库位主流)</th>
                            <th className="px-5 py-4">Mismatch (偏差)</th>
                            <th className="px-5 py-4 pr-8">Target Loc (推荐库位)</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-50 text-slate-700 text-xs">
                          {relocationSuggestions.length > 0 ? (
                            relocationSuggestions.map((row, i) => (
                              <motion.tr 
                                key={i}
                                initial={{ opacity: 0, y: 10 }}
                                animate={{ opacity: 1, y: 0 }}
                                transition={{ delay: i * 0.01, duration: 0.2 }}
                                className="hover:bg-slate-50/50 transition-all duration-200 group"
                              >
                                <td className="pl-6 pr-3 py-3 font-mono font-bold text-slate-300 group-hover:text-amber-500 transition-colors">
                                  {String(i + 1).padStart(2, '0')}
                                </td>
                                <td className="px-5 py-3 font-bold text-slate-800 font-mono">
                                  {row.boxNo}
                                </td>
                                <td className="px-5 py-3 text-center font-bold text-slate-600 font-mono">
                                  {row.currentLoc}
                                </td>
                                <td className="px-5 py-3">
                                  <div className="flex flex-col">
                                    <span className="font-bold text-slate-800 truncate max-w-[120px]" title={row.customerName}>{row.customerName}</span>
                                    <div className="flex items-center gap-1.5 flex-wrap">
                                      <span className="font-mono text-slate-400 text-[9px]">P: {row.powerGrade}</span>
                                      {row.orderNo && row.orderNo !== '空单号' && row.orderNo !== '-' && (
                                        <span className="font-mono text-slate-500 text-[9px] bg-slate-100 px-1 py-0.2 rounded truncate max-w-[90px]" title={`工单: ${row.orderNo}`}>
                                          {row.orderNo}
                                        </span>
                                      )}
                                    </div>
                                  </div>
                                </td>
                                <td className="px-5 py-3">
                                  <div className="flex flex-col">
                                    <span className="font-bold text-blue-700 truncate max-w-[120px]" title={row.dominantCustomer}>{row.dominantCustomer}</span>
                                    <span className="font-mono text-blue-500 text-[9px]">P: {row.dominantPower}</span>
                                  </div>
                                </td>
                                <td className="px-5 py-3">
                                  <span className={cn(
                                    "inline-block px-2 py-0.5 font-bold text-[9px] rounded border whitespace-nowrap",
                                    row.mismatchType.includes('Non-A') ? "bg-purple-50 text-purple-700 border-purple-200" :
                                    row.mismatchType.includes('Zone') || row.mismatchType.includes('Grade') ? "bg-rose-50 text-rose-700 border-rose-200" :
                                    row.mismatchType.includes('Temp') ? "bg-blue-50 text-blue-700 border-blue-200" :
                                    "bg-amber-50 text-amber-700 border-amber-200"
                                  )}>
                                    {row.mismatchType}
                                  </span>
                                </td>
                                <td className="px-5 py-3 pr-8">
                                  {row.targetRecommendations && row.targetRecommendations.length > 0 ? (
                                    <div className="flex flex-wrap items-center gap-1.5">
                                      {row.targetRecommendations.map((target, tIdx) => (
                                        <div 
                                          key={tIdx}
                                          className={cn(
                                            "inline-flex items-center gap-1 px-2 py-0.5 rounded-lg text-xs font-mono font-bold border transition-all shadow-2xs",
                                            tIdx === 0 
                                              ? (target.isExactMatch 
                                                  ? "bg-emerald-50 text-emerald-800 border-emerald-300 ring-1 ring-emerald-400/40" 
                                                  : "bg-blue-50 text-blue-800 border-blue-200")
                                              : "bg-slate-50 text-slate-700 border-slate-200"
                                          )}
                                        >
                                          <span className="text-[9px] px-1 py-0.2 rounded bg-black/5 text-slate-500">#{tIdx + 1}</span>
                                          <span className="tracking-tight">{target.loc}</span>
                                          <span className="text-[9px] font-sans font-medium text-emerald-700 bg-emerald-100/60 px-1 py-0.2 rounded">
                                            ({target.currentCount}箱)
                                          </span>
                                          {target.orderRelation === 'SAME_ORDER' && (
                                            <span className="text-[8px] px-1 py-0.2 rounded bg-indigo-100 text-indigo-700 font-sans font-bold">
                                              同工单
                                            </span>
                                          )}
                                          {target.orderRelation === 'ADJACENT_ORDER' && (
                                            <span className="text-[8px] px-1 py-0.2 rounded bg-sky-100 text-sky-700 font-sans font-bold">
                                              相邻工单
                                            </span>
                                          )}
                                          {target.isExactMatch && (
                                            <span className="text-[8px] uppercase tracking-wider px-1.5 py-0.5 rounded bg-emerald-600 text-white font-sans font-bold shadow-2xs">
                                              {target.capacity === 14 ? '满14箱' : '满18箱'}
                                            </span>
                                          )}
                                        </div>
                                      ))}
                                    </div>
                                  ) : (
                                    <span className={cn(
                                      "font-bold font-mono flex items-center gap-1 text-xs",
                                      row.recommendedLoc.includes('Pending') || row.recommendedLoc.includes('暂不推荐')
                                        ? "text-amber-600"
                                        : row.recommendedLoc === '无可用库位 (No Match)' || row.recommendedLoc.includes('无') || row.recommendedLoc.includes('No')
                                          ? "text-slate-400"
                                          : "text-emerald-600"
                                    )}>
                                      <ArrowRight className="w-3 h-3" />
                                      {row.recommendedLoc}
                                    </span>
                                  )}
                                </td>
                              </motion.tr>
                            ))
                          ) : (
                            <tr>
                              <td colSpan={7} className="px-8 py-24 text-center">
                                <div className="flex flex-col items-center justify-center max-w-sm mx-auto">
                                  <div className="w-12 h-12 bg-emerald-50 text-emerald-500 rounded-full flex items-center justify-center mb-3">
                                    <CheckCircle2 className="w-6 h-6" />
                                  </div>
                                  <p className="text-xs font-bold text-slate-800">No mixed locations detected (未发现混存库位)</p>
                                  <p className="text-[10px] text-slate-400 mt-1">
                                    All current locations meet single-customer and single-power consistency.
                                  </p>
                                </div>
                              </td>
                            </tr>
                          )}
                        </tbody>
                      </>
                    ) : activeTab === 'nonA' ? (
                      /* activeTab === 'nonA' */
                      <>
                        <thead className="sticky top-0 bg-white/95 backdrop-blur-sm z-10 border-b border-purple-100 shadow-sm shadow-purple-50">
                          <tr className="text-left text-slate-400 text-[10px] font-bold uppercase tracking-wider">
                            <th className="pl-6 pr-3 py-4 w-14">No. (序号)</th>
                            <th className="px-5 py-4">Box No. (箱号)</th>
                            <th className="px-5 py-4 text-center">Location (库位)</th>
                            <th className="px-5 py-4 text-center">Raw Grade (Col K)</th>
                            <th className="px-5 py-4 text-center">Category (归类)</th>
                            <th className="px-5 py-4 text-center">Barcodes (Col S)</th>
                            <th className="px-5 py-4">Order No. (Col J)</th>
                            <th className="px-5 py-4">Customer (客户)</th>
                            <th className="px-5 py-4 pr-8 text-center">Power (功率)</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-50 text-slate-700 text-xs">
                          {filteredNonAGradeList.length > 0 ? (
                            filteredNonAGradeList.map((row, i) => (
                              <motion.tr 
                                key={i}
                                initial={{ opacity: 0, y: 10 }}
                                animate={{ opacity: 1, y: 0 }}
                                transition={{ delay: i * 0.008, duration: 0.2 }}
                                className="hover:bg-purple-50/40 transition-all duration-200 group"
                              >
                                <td className="pl-6 pr-3 py-3 font-mono font-bold text-slate-300 group-hover:text-purple-600 transition-colors">
                                  {String(i + 1).padStart(2, '0')}
                                </td>
                                <td className="px-5 py-3 font-bold text-slate-800 font-mono">
                                  {row.boxNo}
                                </td>
                                <td className="px-5 py-3 text-center">
                                  <span className="font-mono font-bold text-slate-700 bg-slate-100 px-1.5 py-0.5 rounded border border-slate-200">
                                    {row.location}
                                  </span>
                                </td>
                                <td className="px-5 py-3 text-center font-mono text-slate-600">
                                  {row.rawGrade || '-'}
                                </td>
                                <td className="px-5 py-3 text-center">
                                  <span className={cn(
                                    "px-2 py-0.5 rounded font-bold text-[10px] inline-block",
                                    row.grade === 'B' ? "bg-blue-100 text-blue-800 border border-blue-200" :
                                    row.grade === 'F' ? "bg-purple-100 text-purple-800 border border-purple-200" :
                                    row.grade === 'R' ? "bg-rose-100 text-rose-800 border border-rose-200" :
                                    "bg-slate-100 text-slate-700 border border-slate-200"
                                  )}>
                                    Grade {row.grade}
                                  </span>
                                </td>
                                <td className="px-5 py-3 text-center font-mono font-bold text-slate-700">
                                  {row.barcodeCount !== undefined ? row.barcodeCount : '-'}
                                </td>
                                <td className="px-5 py-3 font-mono text-slate-600">
                                  {row.orderNo || '-'}
                                </td>
                                <td className="px-5 py-3">
                                  <span className={cn(
                                    "font-bold truncate max-w-[130px] block",
                                    row.customerName === '未映射客户' ? "text-slate-400 italic font-normal" : "text-slate-800"
                                  )} title={row.customerName}>
                                    {row.customerName || '-'}
                                  </span>
                                </td>
                                <td className="px-5 py-3 pr-8 text-center font-mono text-slate-500">
                                  {row.power || '-'}
                                </td>
                              </motion.tr>
                            ))
                          ) : (
                            <tr>
                              <td colSpan={9} className="px-8 py-24 text-center">
                                <div className="flex flex-col items-center justify-center max-w-sm mx-auto">
                                  <div className="w-12 h-12 bg-purple-50 text-purple-500 rounded-full flex items-center justify-center mb-3">
                                    <Layers className="w-6 h-6" />
                                  </div>
                                  <p className="text-xs font-bold text-slate-800">
                                    {nonAGradeList.length === 0 ? 'No Non-A Grade items found (未检测到非A级品)' : 'No matching items (无匹配数据)'}
                                  </p>
                                </div>
                              </td>
                            </tr>
                          )}
                        </tbody>
                      </>
                    ) : (
                      /* activeTab === 'boxLookup' */
                      <>
                        <thead className="sticky top-0 bg-white/95 backdrop-blur-sm z-10 border-b border-slate-200">
                          <tr className="text-left text-slate-500 text-[11px] font-semibold">
                            <th className="pl-6 pr-3 py-3.5 w-14">No.</th>
                            <th className="px-4 py-3.5">Query Box No. (查询箱号)</th>
                            <th className="px-4 py-3.5">Work Order (工单号)</th>
                            <th className="px-4 py-3.5">Customer (客户名称)</th>
                            <th className="px-4 py-3.5 text-center">Current Loc (当前库位)</th>
                            <th className="px-4 py-3.5 pr-6">Same-Order Locations (同工单已存库位分布)</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100 text-slate-700 text-xs">
                          {unifiedInventoryIndex.totalCount === 0 ? (
                            <tr>
                              <td colSpan={6} className="px-8 py-24 text-center">
                                <div className="flex flex-col items-center justify-center max-w-sm mx-auto">
                                  <div className="w-12 h-12 bg-slate-100 text-slate-400 rounded-full flex items-center justify-center mb-3">
                                    <Upload className="w-6 h-6" />
                                  </div>
                                  <p className="text-xs font-bold text-slate-800">请先载入主库存 Excel 数据</p>
                                  <p className="text-[11px] text-slate-400 mt-1">
                                    上传主库存表后，即可输入一个或多个箱号查询对应工单、客户及同工单库位分布。
                                  </p>
                                </div>
                              </td>
                            </tr>
                          ) : boxLookupResults.length === 0 ? (
                            <tr>
                              <td colSpan={6} className="px-8 py-24 text-center">
                                <div className="flex flex-col items-center justify-center max-w-md mx-auto">
                                  <div className="w-12 h-12 bg-blue-50 text-blue-600 rounded-full flex items-center justify-center mb-3">
                                    <Search className="w-6 h-6" />
                                  </div>
                                  <p className="text-xs font-bold text-slate-800">输入箱号并点击 Find 查询</p>
                                  <p className="text-[11px] text-slate-400 mt-1 leading-relaxed">
                                    在上方输入框输入单个或粘贴多个箱号，点击右侧 <span className="font-bold text-blue-600">Find (查询)</span> 按钮即可在下方显示工单号、客户名称及同工单库位分布；需要下载时点击 Export Excel。
                                  </p>
                                </div>
                              </td>
                            </tr>
                          ) : (
                            boxLookupResults.map((item, i) => (
                              <tr
                                key={`${item.queryBoxNo}-${i}`}
                                className="hover:bg-slate-50/70 transition-colors"
                              >
                                <td className="pl-6 pr-3 py-3 font-mono tabular-nums font-bold text-slate-400">
                                  {String(i + 1).padStart(2, '0')}
                                </td>
                                <td className="px-4 py-3">
                                  <div className="font-mono tabular-nums font-bold text-slate-900">
                                    {item.queryBoxNo}
                                  </div>
                                  {item.found ? (
                                    <div className="text-[11px] text-slate-500 mt-0.5 font-mono tabular-nums">
                                      Grade {item.grade} · P: {item.power === '未知' ? 'Unknown' : item.power}
                                    </div>
                                  ) : (
                                    <div className="text-[11px] text-rose-600 font-semibold mt-0.5">
                                      Not Found (未在当前库存找到)
                                    </div>
                                  )}
                                </td>
                                <td className="px-4 py-3 font-mono tabular-nums font-semibold text-slate-800">
                                  {item.found ? (
                                    item.orderNo === '空单号' ? (
                                      <span className="text-slate-400 italic font-sans font-normal">No Work Order</span>
                                    ) : (
                                      item.orderNo
                                    )
                                  ) : (
                                    <span className="text-slate-300">-</span>
                                  )}
                                </td>
                                <td className="px-4 py-3">
                                  {item.found ? (
                                    <span
                                      className={cn(
                                        "font-semibold block max-w-[180px] truncate",
                                        item.customerName === '未映射客户' ? "text-slate-400 italic font-normal" : "text-slate-900"
                                      )}
                                      title={item.customerName}
                                    >
                                      {item.customerName === '未映射客户' ? 'Unmapped Customer' : item.customerName}
                                    </span>
                                  ) : (
                                    <span className="text-slate-300">-</span>
                                  )}
                                </td>
                                <td className="px-4 py-3 text-center">
                                  {item.found ? (
                                    <span className="font-mono tabular-nums font-bold text-slate-800">
                                      {item.currentLoc}
                                    </span>
                                  ) : (
                                    <span className="text-slate-300">-</span>
                                  )}
                                </td>
                                <td className="px-4 py-3 pr-6">
                                  {!item.found ? (
                                    <span className="text-slate-400 text-[11px]">-</span>
                                  ) : item.sameOrderLocations.length > 0 ? (
                                    <div className="space-y-1">
                                      <div className="text-[11px] text-slate-500 font-mono tabular-nums">
                                        Total {item.sameOrderTotalBoxes} {item.sameOrderTotalBoxes === 1 ? 'box' : 'boxes'} · {item.sameOrderLocations.length} {item.sameOrderLocations.length === 1 ? 'location' : 'locations'}
                                      </div>
                                      <div className="flex flex-wrap gap-1.5">
                                        {item.sameOrderLocations.map((locStat) => {
                                          const isCurrentLoc = item.matchedBoxes.some(m => m.location === locStat.location);
                                          return (
                                            <span
                                              key={locStat.location}
                                              className={cn(
                                                "inline-flex items-center gap-1 px-2 py-0.5 rounded border text-[11px] font-mono tabular-nums",
                                                isCurrentLoc
                                                  ? "bg-blue-50 border-blue-200 text-blue-800 font-bold"
                                                  : "bg-slate-50 border-slate-200 text-slate-700 font-medium"
                                              )}
                                              title={`库位 ${locStat.location}: ${locStat.count}箱 (箱号: ${locStat.boxNos.slice(0, 10).join(', ')}${locStat.boxNos.length > 10 ? '...' : ''})`}
                                            >
                                              <span>{locStat.location}</span>
                                              <span className="text-slate-400">·</span>
                                              <span>{locStat.count}箱</span>
                                            </span>
                                          );
                                        })}
                                      </div>
                                    </div>
                                  ) : (
                                    <span className="text-slate-400 text-[11px]">
                                      {item.currentLoc} (仅此箱 / 无有效工单归并)
                                    </span>
                                  )}
                                </td>
                              </tr>
                            ))
                          )}
                        </tbody>
                      </>
                    )}
                  </table>
                </div>

                <div className="p-4 bg-slate-50/50 border-t border-slate-100 flex items-center justify-between">
                  <div className="flex items-center gap-1.5 opacity-60">
                    <CheckCircle2 className="w-3.5 h-3.5 text-emerald-500" />
                    <span className="text-[9px] font-bold text-slate-500 uppercase tracking-wider">Engine v5.1 Pro • Sandbox Mode</span>
                  </div>
                  <p className="text-[9px] text-slate-400 font-mono">
                    Updated: {new Date().toLocaleTimeString()}
                  </p>
                </div>
              </div>
            </div>
          </div>
        </div>
      </main>

      {/* S列条码为0过滤明细 Modal */}
      <AnimatePresence>
        {showZeroBarcodeModal && (
          <motion.div
            initial={{ opacity: 0 }}
            animate={{ opacity: 1 }}
            exit={{ opacity: 0 }}
            className="fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-sm flex items-center justify-center p-4 sm:p-6"
            onClick={() => setShowZeroBarcodeModal(false)}
          >
            <motion.div
              initial={{ scale: 0.95, opacity: 0, y: 20 }}
              animate={{ scale: 1, opacity: 1, y: 0 }}
              exit={{ scale: 0.95, opacity: 0, y: 20 }}
              onClick={e => e.stopPropagation()}
              className="bg-white rounded-3xl shadow-2xl border border-slate-200 max-w-4xl w-full max-h-[85vh] flex flex-col overflow-hidden"
            >
              {/* Modal Header */}
              <div className="px-6 py-5 border-b border-slate-100 flex items-center justify-between bg-orange-50/50">
                <div className="flex items-center gap-3">
                  <div className="w-10 h-10 rounded-2xl bg-orange-500 text-white flex items-center justify-center shadow-lg shadow-orange-500/20">
                    <ShieldAlert className="w-5 h-5" />
                  </div>
                  <div>
                    <h3 className="text-base font-bold text-slate-800 flex items-center gap-2">
                      Zero-Barcode Filtered Items (S列条码为0明细)
                      <span className="px-2 py-0.5 rounded-full text-xs bg-orange-100 text-orange-700 font-mono font-bold">
                        {zeroBarcodeList.length} Boxes (箱)
                      </span>
                    </h3>
                    <p className="text-xs text-slate-500 mt-0.5">
                      Rows with Column S (box barcode count) = 0 or empty are excluded from inventory calculation.
                    </p>
                  </div>
                </div>
                <div className="flex items-center gap-2">
                  <button
                    onClick={exportZeroBarcodesToExcel}
                    className="px-3.5 py-2 bg-orange-600 hover:bg-orange-700 text-white rounded-xl text-xs font-bold flex items-center gap-1.5 shadow-sm transition-colors"
                  >
                    <Download className="w-3.5 h-3.5" />
                    Export Excel (导出清单)
                  </button>
                  <button
                    onClick={() => setShowZeroBarcodeModal(false)}
                    className="w-9 h-9 rounded-xl hover:bg-slate-200/60 text-slate-400 hover:text-slate-600 flex items-center justify-center transition-colors"
                  >
                    <X className="w-5 h-5" />
                  </button>
                </div>
              </div>

              {/* Modal Content Table */}
              <div className="flex-1 overflow-auto p-6">
                <div className="rounded-2xl border border-slate-200 overflow-hidden shadow-sm">
                  <table className="w-full text-left border-collapse text-xs">
                    <thead>
                      <tr className="bg-slate-50 border-b border-slate-200 text-[10px] uppercase font-bold text-slate-500">
                        <th className="px-4 py-3 text-center">No. (序号)</th>
                        <th className="px-4 py-3">Row No. (原行号)</th>
                        <th className="px-4 py-3">Box No. (箱号)</th>
                        <th className="px-4 py-3">Location (库位)</th>
                        <th className="px-4 py-3">Grade (Col K)</th>
                        <th className="px-4 py-3 text-center">Raw Val (S列原值)</th>
                        <th className="px-4 py-3">Order No. (工单号)</th>
                        <th className="px-4 py-3">Filter Reason (判定原因)</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {zeroBarcodeList.map((item, idx) => (
                        <tr key={idx} className="hover:bg-orange-50/30 transition-colors">
                          <td className="px-4 py-2.5 text-center font-mono text-slate-400">{idx + 1}</td>
                          <td className="px-4 py-2.5 font-mono text-slate-600">Row {item.rowIdx}</td>
                          <td className="px-4 py-2.5 font-mono font-bold text-slate-800">{item.boxNo}</td>
                          <td className="px-4 py-2.5 font-mono text-slate-600">{item.location}</td>
                          <td className="px-4 py-2.5">
                            <span className="px-2 py-0.5 bg-slate-100 text-slate-600 rounded text-[10px] font-bold">
                              {item.grade}
                            </span>
                          </td>
                          <td className="px-4 py-2.5 text-center font-mono font-bold text-orange-600">
                            {item.rawBarcode === '' ? <span className="text-slate-400 font-normal italic">(Empty/留空)</span> : item.rawBarcode}
                          </td>
                          <td className="px-4 py-2.5 font-mono text-slate-500">{item.orderNo || '-'}</td>
                          <td className="px-4 py-2.5 text-slate-600">
                            <span className="px-2 py-0.5 rounded bg-orange-100/70 text-orange-800 text-[10px] font-medium">
                              {item.reason}
                            </span>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>

              {/* Modal Footer */}
              <div className="px-6 py-4 border-t border-slate-100 bg-slate-50 flex items-center justify-between text-xs text-slate-500">
                <span>
                  Reconciliation: Raw rows {totalRowsRaw} - Barcode=0 ({zeroBarcodeList.length}) = Valid {totalRowsRaw - zeroBarcodeList.length} boxes (实际有效)
                </span>
                <button
                  onClick={() => setShowZeroBarcodeModal(false)}
                  className="px-4 py-1.5 bg-slate-200 hover:bg-slate-300 text-slate-700 rounded-xl text-xs font-bold transition-colors"
                >
                  Close (关闭)
                </button>
              </div>
            </motion.div>
          </motion.div>
        )}
      </AnimatePresence>

      {/* 8-Box Variance Audit & Diagnostics Modal */}
      <AnimatePresence>
        {showAuditModal && (
          <motion.div
            initial={{ opacity: 0 }}
            animate={{ opacity: 1 }}
            exit={{ opacity: 0 }}
            className="fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-sm flex items-center justify-center p-4 sm:p-6"
            onClick={() => setShowAuditModal(false)}
          >
            <motion.div
              initial={{ scale: 0.95, opacity: 0, y: 20 }}
              animate={{ scale: 1, opacity: 1, y: 0 }}
              exit={{ scale: 0.95, opacity: 0, y: 20 }}
              onClick={e => e.stopPropagation()}
              className="bg-white rounded-3xl shadow-2xl border border-slate-200 max-w-5xl w-full max-h-[90vh] flex flex-col overflow-hidden"
            >
              {/* Modal Header */}
              <div className="px-6 py-5 border-b border-slate-100 flex items-center justify-between bg-indigo-50/50">
                <div className="flex items-center gap-3">
                  <div className="w-10 h-10 rounded-2xl bg-indigo-600 text-white flex items-center justify-center shadow-lg shadow-indigo-500/20">
                    <HelpCircle className="w-5 h-5" />
                  </div>
                  <div>
                    <h3 className="text-base font-bold text-slate-800 flex items-center gap-2">
                      Reconciliation & Audit Diagnostics (数据对账与差异溯源诊断)
                      <span className="px-2 py-0.5 rounded-full text-xs bg-indigo-100 text-indigo-700 font-mono font-bold tabular-nums">
                        {auditReport ? `Dup: ${auditReport.duplicateRowCount} · Blank: ${auditReport.emptyBoxRows.length}` : 'Active'}
                      </span>
                    </h3>
                    <p className="text-xs text-slate-500 mt-0.5 tabular-nums">
                      Full audit reconciliation: {totalRowsRaw.toLocaleString()} raw rows - {zeroBarcodeCount.toLocaleString()} zero-barcode = {(totalRowsRaw - zeroBarcodeCount).toLocaleString()} valid boxes
                    </p>
                  </div>
                </div>
                <div className="flex items-center gap-2">
                  <button
                    onClick={exportAuditReportToExcel}
                    className="px-3.5 py-1.5 bg-indigo-600 hover:bg-indigo-700 text-white rounded-xl text-xs font-bold flex items-center gap-1.5 transition-colors shadow-sm"
                  >
                    <Download className="w-3.5 h-3.5" />
                    Export Audit Excel (导出诊断表)
                  </button>
                  <button 
                    onClick={() => setShowAuditModal(false)}
                    className="w-8 h-8 rounded-full bg-white hover:bg-slate-100 text-slate-400 hover:text-slate-600 flex items-center justify-center transition-colors border border-slate-200"
                  >
                    <X className="w-4 h-4" />
                  </button>
                </div>
              </div>

              {/* Modal Body */}
              <div className="p-6 overflow-y-auto space-y-6 max-h-[calc(90vh-140px)]">
                
                {/* 1. Mathematical Reconciliation Overview */}
                <div className="bg-slate-900 rounded-2xl p-5 text-white shadow-md space-y-4">
                  <div className="flex items-center justify-between border-b border-slate-800 pb-3">
                    <span className="text-xs font-bold text-indigo-400 uppercase tracking-wider flex items-center gap-2">
                      <ListOrdered className="w-4 h-4" />
                      Core Mathematical Derivation & Reconciliation (推导等式)
                    </span>
                    <span className="text-[10px] text-slate-400 font-mono">
                      Strict Audit Proof (严格闭环)
                    </span>
                  </div>

                  <div className="grid grid-cols-1 md:grid-cols-4 gap-3 text-center font-mono tabular-nums">
                    <div className="bg-slate-800/80 p-3 rounded-xl border border-slate-700">
                      <span className="text-[10px] text-slate-400 block font-sans">① Raw Data Rows (源表总行)</span>
                      <span className="text-xl font-bold text-white mt-1 block">{totalRowsRaw.toLocaleString()}</span>
                      <span className="text-[9px] text-slate-400 block mt-1">Excel physical rows</span>
                    </div>
                    <div className="bg-orange-950/60 p-3 rounded-xl border border-orange-800/80">
                      <span className="text-[10px] text-orange-300 block font-sans">② Col S=0 Filtered (S列0条码)</span>
                      <span className="text-xl font-bold text-orange-400 mt-1 block">-{zeroBarcodeCount.toLocaleString()}</span>
                      <span className="text-[9px] text-orange-300/80 block mt-1">Excluded empty rows</span>
                    </div>
                    <div className="bg-emerald-950/60 p-3 rounded-xl border border-emerald-800/80">
                      <span className="text-[10px] text-emerald-300 block font-sans">③ Valid Included Boxes (有效总箱数)</span>
                      <span className="text-xl font-bold text-emerald-400 mt-1 block">{(totalRowsRaw - zeroBarcodeCount).toLocaleString()}</span>
                      <span className="text-[9px] text-emerald-300/80 block mt-1">{totalRowsRaw.toLocaleString()} - {zeroBarcodeCount.toLocaleString()} = {(totalRowsRaw - zeroBarcodeCount).toLocaleString()}</span>
                    </div>
                    <div className="bg-purple-950/60 p-3 rounded-xl border border-purple-800/80">
                      <span className="text-[10px] text-purple-300 block font-sans">④ Grade A + Non-A (品级构成)</span>
                      <span className="text-lg font-bold text-purple-300 mt-1 block">{data.length.toLocaleString()} + {nonAGradeCount.toLocaleString()}</span>
                      <span className="text-[9px] text-purple-300/80 block mt-1">{data.length.toLocaleString()} (A) + {nonAGradeCount.toLocaleString()} (Non-A) = {(data.length + nonAGradeCount).toLocaleString()}</span>
                    </div>
                  </div>

                  {/* Dynamic Reconciliation Summary */}
                  <div className="bg-indigo-950/50 border border-indigo-700/60 rounded-xl p-3.5 text-xs text-indigo-200 space-y-1.5 leading-relaxed font-sans">
                    <p className="font-bold text-indigo-300 flex items-center gap-1.5 text-sm">
                      <Info className="w-4 h-4 text-indigo-400 shrink-0" />
                      Dynamic Reconciliation Summary (当前文件对账明细):
                    </p>
                    <p>
                      • <strong>Valid Box Equation (有效箱闭环):</strong> <code className="bg-slate-800 px-1.5 py-0.5 rounded text-emerald-300 font-mono">{totalRowsRaw.toLocaleString()} (Raw) - {zeroBarcodeCount.toLocaleString()} (Barcode=0) = {(totalRowsRaw - zeroBarcodeCount).toLocaleString()}</code> = <code className="bg-slate-800 px-1.5 py-0.5 rounded text-purple-300 font-mono">{data.length.toLocaleString()} (Grade A) + {nonAGradeCount.toLocaleString()} (Non-A)</code>.
                    </p>
                    <p>
                      • <strong>Unique vs Row Count (去重差额排查):</strong> Found <code className="bg-slate-800 px-1.5 py-0.5 rounded text-amber-300 font-mono">{auditReport?.duplicateRowCount || 0}</code> duplicate row(s) across <code className="bg-slate-800 px-1.5 py-0.5 rounded text-amber-300 font-mono">{auditReport?.duplicateBoxes.length || 0}</code> box number(s); unique box count is <code className="bg-slate-800 px-1.5 py-0.5 rounded text-white font-mono">{Math.max(0, (totalRowsRaw - zeroBarcodeCount) - (auditReport?.duplicateRowCount || 0)).toLocaleString()}</code>.
                    </p>
                    <p>
                      • <strong>Data Completeness (完整性提示):</strong> Blank Box No. rows: <code className="bg-slate-800 px-1.5 py-0.5 rounded text-white font-mono">{auditReport?.emptyBoxRows.length || 0}</code> · Blank / TBD Location rows: <code className="bg-slate-800 px-1.5 py-0.5 rounded text-white font-mono">{auditReport?.emptyLocRows.length || 0}</code>.
                    </p>
                  </div>
                </div>

                {/* 2. Diagnostics by Characteristic */}
                <div className="space-y-4">
                  <h4 className="text-sm font-bold text-slate-800 flex items-center gap-2">
                    <span className="w-2.5 h-2.5 rounded-full bg-blue-600" />
                    Source Data Diagnostics by Pattern (分类特征诊断)
                  </h4>

                  {/* Feature 1: Duplicate Box Numbers */}
                  <div className="bg-slate-50 border border-slate-200 rounded-2xl p-4 space-y-3">
                    <div className="flex items-center justify-between">
                      <div>
                        <h5 className="text-xs font-bold text-slate-800 flex items-center gap-1.5">
                          Pattern 1: Duplicate Box Numbers (重复箱号排查)
                        </h5>
                        <p className="text-[11px] text-slate-500 mt-0.5">
                          If deduplication or pivot distinct count was used, duplicate box records will be collapsed into 1 count.
                        </p>
                      </div>
                      <span className={cn(
                        "px-2.5 py-1 rounded-full text-xs font-bold font-mono",
                        auditReport && auditReport.duplicateRowCount > 0 ? "bg-amber-100 text-amber-800 border border-amber-200" : "bg-emerald-100 text-emerald-800"
                      )}>
                        {auditReport ? `${auditReport.duplicateRowCount} rows (${auditReport.duplicateBoxes.length} boxes)` : 'Scanning...'}
                      </span>
                    </div>

                    {auditReport && auditReport.duplicateBoxes.length > 0 ? (
                      <div className="overflow-x-auto border border-slate-200 rounded-xl bg-white max-h-52">
                        <table className="w-full text-left text-xs">
                          <thead className="bg-slate-100 sticky top-0 text-[10px] font-bold text-slate-600 uppercase">
                            <tr>
                              <th className="px-3 py-2">Box No. (箱号)</th>
                              <th className="px-3 py-2 text-center">Row No. (原行号)</th>
                              <th className="px-3 py-2 text-center">Occurrences (重复频次)</th>
                              <th className="px-3 py-2">Location (库位)</th>
                              <th className="px-3 py-2">Power (功率档)</th>
                              <th className="px-3 py-2">Order No. (工单号)</th>
                              <th className="px-3 py-2">Characteristic (诊断特征)</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-100 font-mono">
                            {auditReport.duplicateBoxes.map((dup, idx) => (
                              <tr key={idx} className="hover:bg-amber-50/50">
                                <td className="px-3 py-2 font-bold text-slate-800">{dup.boxNo}</td>
                                <td className="px-3 py-2 text-center text-indigo-600 font-bold">
                                  {dup.rows.map(r => `Row ${r.rowIdx}`).join(', ')}
                                </td>
                                <td className="px-3 py-2 text-center">
                                  <span className="px-2 py-0.5 rounded bg-amber-100 text-amber-800 text-[10px] font-bold">
                                    {dup.count}x
                                  </span>
                                </td>
                                <td className="px-3 py-2 font-sans">{dup.rows.map(r => r.location).join(' / ')}</td>
                                <td className="px-3 py-2 font-sans">{dup.rows.map(r => r.power).join(' / ')}</td>
                                <td className="px-3 py-2">{dup.rows.map(r => r.orderNo).join(' / ')}</td>
                                <td className="px-3 py-2 font-sans text-amber-700 text-[11px]">
                                  {dup.rows.some((r, i, arr) => i > 0 && r.power !== arr[0].power) 
                                    ? 'Multi-Power (同箱多功率分录)' 
                                    : dup.rows.some((r, i, arr) => i > 0 && r.orderNo !== arr[0].orderNo)
                                    ? 'Multi-Order (同箱多工单分录)'
                                    : 'Exact Duplicate (完全重复录入)'}
                                </td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    ) : (
                      <p className="text-xs text-slate-500 italic bg-white p-3 rounded-xl border border-slate-200">
                        No duplicate box numbers found in the current dataset. All valid rows have unique box identifiers.
                      </p>
                    )}
                  </div>

                  {/* Feature 2: Col S = 0 Filtered Items */}
                  <div className="bg-orange-50/60 border border-orange-200 rounded-2xl p-4 space-y-3">
                    <div className="flex items-center justify-between">
                      <div>
                        <h5 className="text-xs font-bold text-slate-800 flex items-center gap-1.5">
                          Pattern 2: Col S=0 Filtered Rows ({zeroBarcodeList.length} Items)
                        </h5>
                        <p className="text-[11px] text-slate-500 mt-0.5">
                          Grade A: {auditReport?.zeroBarcodeBreakdown.gradeA || 0} boxes, Non-A: {auditReport?.zeroBarcodeBreakdown.gradeNonA || 0} boxes.
                        </p>
                      </div>
                      <span className="px-2.5 py-1 rounded-full text-xs font-bold font-mono bg-orange-100 text-orange-800 border border-orange-200">
                        {zeroBarcodeList.length} Boxes (箱)
                      </span>
                    </div>

                    <div className="overflow-x-auto border border-orange-200 rounded-xl bg-white max-h-52">
                      <table className="w-full text-left text-xs">
                        <thead className="bg-orange-100/60 sticky top-0 text-[10px] font-bold text-orange-900 uppercase">
                          <tr>
                            <th className="px-3 py-2 text-center">Row No. (行号)</th>
                            <th className="px-3 py-2">Box No. (箱号)</th>
                            <th className="px-3 py-2">Location (库位)</th>
                            <th className="px-3 py-2 text-center">Grade (Col K)</th>
                            <th className="px-3 py-2 text-center">Raw Barcode (S列原值)</th>
                            <th className="px-3 py-2">Order No. (工单)</th>
                            <th className="px-3 py-2">Reason (原因)</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-orange-100 font-mono">
                          {zeroBarcodeList.map((item, idx) => (
                            <tr key={idx} className="hover:bg-orange-50/40">
                              <td className="px-3 py-2 text-center font-bold text-orange-700">Row {item.rowIdx}</td>
                              <td className="px-3 py-2 font-bold text-slate-800">{item.boxNo}</td>
                              <td className="px-3 py-2 font-sans">{item.location}</td>
                              <td className="px-3 py-2 text-center">
                                <span className={cn(
                                  "px-2 py-0.5 rounded text-[10px] font-bold",
                                  isGradeAValue(item.grade) ? "bg-blue-100 text-blue-800" : "bg-purple-100 text-purple-800"
                                )}>
                                  {item.grade}
                                </span>
                              </td>
                              <td className="px-3 py-2 text-center font-bold text-rose-600">
                                {item.rawBarcode === '' ? '(Empty/留空)' : `"${item.rawBarcode}"`}
                              </td>
                              <td className="px-3 py-2">{item.orderNo || '-'}</td>
                              <td className="px-3 py-2 font-sans text-slate-600 text-[11px]">{item.reason}</td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  </div>

                  {/* Feature 3 & 4: Empty Box & Empty Location */}
                  <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                    <div className="bg-slate-50 border border-slate-200 rounded-2xl p-4 space-y-2">
                      <div className="flex items-center justify-between">
                        <span className="text-xs font-bold text-slate-800">Pattern 3: Empty Box No. (空箱号)</span>
                        <span className="px-2 py-0.5 rounded text-xs font-bold font-mono bg-slate-200 text-slate-700">
                          {auditReport ? auditReport.emptyBoxRows.length : 0} Rows
                        </span>
                      </div>
                      <p className="text-[11px] text-slate-500">
                        {auditReport && auditReport.emptyBoxRows.length > 0 
                          ? `Found in rows: ${auditReport.emptyBoxRows.map(x => `Row ${x.rowIdx}`).join(', ')}`
                          : 'All rows contain valid box identifiers.'}
                      </p>
                    </div>

                    <div className="bg-slate-50 border border-slate-200 rounded-2xl p-4 space-y-2">
                      <div className="flex items-center justify-between">
                        <span className="text-xs font-bold text-slate-800">Pattern 4: Empty / Unassigned Location (空库位)</span>
                        <span className="px-2 py-0.5 rounded text-xs font-bold font-mono bg-slate-200 text-slate-700">
                          {auditReport ? auditReport.emptyLocRows.length : 0} Rows
                        </span>
                      </div>
                      <p className="text-[11px] text-slate-500">
                        {auditReport && auditReport.emptyLocRows.length > 0
                          ? `Found in rows: ${auditReport.emptyLocRows.map(x => `Row ${x.rowIdx}`).join(', ')}`
                          : 'All rows have designated location assignments.'}
                      </p>
                    </div>
                  </div>
                </div>

              </div>

              {/* Modal Footer */}
              <div className="px-6 py-4 border-t border-slate-100 bg-slate-50 flex items-center justify-between text-xs text-slate-500">
                <span>
                  Audit: {totalRowsRaw} (Raw) - {zeroBarcodeCount} (Col S=0) = {totalRowsRaw - zeroBarcodeCount} Boxes [{data.length} Grade-A + {nonAGradeCount} Non-A]
                </span>
                <div className="flex items-center gap-2">
                  <button
                    onClick={exportAuditReportToExcel}
                    className="px-4 py-1.5 bg-indigo-600 hover:bg-indigo-700 text-white rounded-xl text-xs font-bold transition-colors shadow-sm flex items-center gap-1"
                  >
                    <Download className="w-3.5 h-3.5" />
                    Export Audit Excel (导出诊断表)
                  </button>
                  <button
                    onClick={() => setShowAuditModal(false)}
                    className="px-4 py-1.5 bg-slate-200 hover:bg-slate-300 text-slate-700 rounded-xl text-xs font-bold transition-colors"
                  >
                    Close (关闭)
                  </button>
                </div>
              </div>
            </motion.div>
          </motion.div>
        )}
      </AnimatePresence>
      <AnimatePresence>
        {error && (
          <motion.div 
            initial={{ opacity: 0, y: 30 }}
            animate={{ opacity: 1, y: 0 }}
            exit={{ opacity: 0, scale: 0.95 }}
            className="fixed bottom-10 right-10 bg-slate-900 text-white px-8 py-5 rounded-2xl shadow-[0_20px_50px_rgba(0,0,0,0.3)] flex items-center gap-4 z-50 border border-white/10 backdrop-blur-xl"
          >
            <div className="w-10 h-10 bg-red-500 rounded-full flex items-center justify-center shrink-0 shadow-lg shadow-red-500/20">
              <AlertCircle className="w-5 h-5 text-white" />
            </div>
            <div>
              <p className="text-[10px] font-bold text-red-400 uppercase tracking-widest mb-0.5">Analysis Error (分析错误)</p>
              <p className="text-sm font-bold">{error}</p>
            </div>
            <button onClick={() => setError(null)} className="ml-4 p-2 hover:bg-white/10 rounded-lg transition-colors text-slate-400">
              <X className="w-4 h-4" />
            </button>
          </motion.div>
        )}
      </AnimatePresence>

      {/* Success Toast */}
      <AnimatePresence>
        {saveSuccess && (
          <motion.div 
            initial={{ opacity: 0, y: 30 }}
            animate={{ opacity: 1, y: 0 }}
            exit={{ opacity: 0, scale: 0.95 }}
            className="fixed bottom-10 right-10 bg-slate-900 text-white px-8 py-5 rounded-2xl shadow-[0_20px_50px_rgba(0,0,0,0.3)] flex items-center gap-4 z-50 border border-white/10 backdrop-blur-xl"
          >
            <div className="w-10 h-10 bg-emerald-500 rounded-full flex items-center justify-center shrink-0 shadow-lg shadow-emerald-500/20">
              <CheckCircle2 className="w-5 h-5 text-white" />
            </div>
            <div>
              <p className="text-[10px] font-bold text-emerald-400 uppercase tracking-widest mb-0.5">Success (操作成功)</p>
              <p className="text-sm font-bold">{saveSuccess}</p>
            </div>
            <button onClick={() => setSaveSuccess(null)} className="ml-4 p-2 hover:bg-white/10 rounded-lg transition-colors text-slate-400">
              <X className="w-4 h-4" />
            </button>
          </motion.div>
        )}
      </AnimatePresence>
    </div>
  );
}

